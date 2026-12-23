// What a Word text box shows of its text. Word cuts a box's words at its
// insets above and below and at the edges of its text rectangle at the sides,
// and draws nothing of what stands past them.
import type { ImageItem, Line, PageItem, PageWindow, TextLineItem } from '@/layout/page-doc';
import { pageItemBounds } from '@/layout/page-doc';
import { cutOutline } from '@/layout/turned-cell';
import { rectPath } from '@/core/drawingml/preset-geometry';
import { pt } from '@/core/ir';

/** The part of the page a box shows its text in, in the box's own level frame (top-left origin). */
export interface BoxCut {
  readonly x0: number;
  readonly y0: number;
  readonly x1: number;
  readonly y1: number;
  /** Where a picture wider than the text ends: Word stops it at the right inset. */
  readonly pictureX1: number;
  /** What cuts it: the text box, unless it says a table row. */
  readonly of?: 'row';
  /** How far the box's words are turned with it about its centre, counter-clockwise. */
  readonly turnDeg: number;
  readonly centreX: number;
  readonly centreY: number;
}

/** How far a line's letters reach over and under its baseline. */
export interface LineReach {
  readonly above: number;
  readonly below: number;
}

type Box = Pick<BoxCut, 'x0' | 'y0' | 'x1' | 'y1'>;

const EPS_PT = 0.01;

const within = (b: Box, shown: Box): boolean =>
  b.x0 >= shown.x0 - EPS_PT &&
  b.y0 >= shown.y0 - EPS_PT &&
  b.x1 <= shown.x1 + EPS_PT &&
  b.y1 <= shown.y1 + EPS_PT;

const windowOf = (b: Box): PageWindow => ({
  x: pt(b.x0),
  y: pt(b.y0),
  width: pt(Math.max(0, b.x1 - b.x0)),
  height: pt(Math.max(0, b.y1 - b.y0)),
});

/**
 * Cuts what a box's text drew to the part of the box that shows it. What fits
 * is left as it is. A line that does not is kept whole behind its cut, as
 * Word's own PDF keeps it, so that its words are still found and read out; one
 * no reader could make out is marked {@link PageItem.cutAway}, for the loss.
 *
 * @param items   What the box was drawn into; the items from `from` on are its text's.
 * @param from    The first of them.
 * @param cut     What the box shows.
 * @param reachOf How far a line's letters reach from its baseline.
 */
export function cutToBox(
  items: Array<PageItem>,
  from: number,
  cut: BoxCut,
  reachOf: (line: Line) => LineReach,
): void {
  const kept: Array<PageItem> = [];
  for (const item of items.slice(from)) {
    if (item.type === 'line') {
      kept.push(cutLine(item, cut, reachOf(item.line)));
      continue;
    }
    // Only words turn with a box; the shading and rules of a table in one that
    // turns are laid level (see emitShapeText).
    const drawn = cut.turnDeg === 0 ? cutDrawing(item, cut) : item;
    if (drawn) kept.push(drawn);
  }
  items.splice(from, items.length - from, ...kept);
}

/** What two windows both show. */
const shared = (a: PageWindow, b: PageWindow): PageWindow =>
  windowOf({
    x0: Math.max(a.x, b.x),
    y0: Math.max(a.y, b.y),
    x1: Math.min(a.x + a.width, b.x + b.width),
    y1: Math.min(a.y + a.height, b.y + b.height),
  });

/** A point turned counter-clockwise about another, y running down. */
function turned(
  x: number,
  y: number,
  about: { readonly centreX: number; readonly centreY: number },
  deg: number,
): { readonly x: number; readonly y: number } {
  if (deg === 0) return { x, y };
  const rad = (deg * Math.PI) / 180;
  const dx = x - about.centreX;
  const dy = y - about.centreY;
  return {
    x: about.centreX + dx * Math.cos(rad) + dy * Math.sin(rad),
    y: about.centreY - dx * Math.sin(rad) + dy * Math.cos(rad),
  };
}

/** The clip that shows `shown` on the page once the box is turned. */
function clipOf(shown: Box, cut: BoxCut): NonNullable<TextLineItem['clip']> {
  if (cut.turnDeg === 0) return windowOf(shown);
  const w = Math.max(0, shown.x1 - shown.x0);
  const h = Math.max(0, shown.y1 - shown.y0);
  const at = turned((shown.x0 + shown.x1) / 2, (shown.y0 + shown.y1) / 2, cut, cut.turnDeg);
  const quarters = cut.turnDeg / 90;
  const [width, height] = Number.isInteger(quarters) && quarters % 2 !== 0 ? [h, w] : [w, h];
  return {
    x: pt(at.x - width / 2),
    y: pt(at.y - height / 2),
    width: pt(width),
    height: pt(height),
    ...(Number.isInteger(quarters) ? {} : { turnDeg: cut.turnDeg }),
  };
}

/**
 * §20.1.8.55 `a:srcRect` — what is seen of a picture made of lines and words when
 * it is cropped: what stands past the crop is left out, and what reaches over it
 * is cut there.
 *
 * @param items   What the whole picture was drawn into.
 * @param frame   The picture's frame before it is turned, y running down, and how
 *                far it is turned about its middle, clockwise.
 * @param reachOf How far a line's letters reach from its baseline.
 * @returns What is left of it.
 */
export function cropDrawing(
  items: ReadonlyArray<PageItem>,
  frame: {
    readonly x: number;
    readonly y: number;
    readonly width: number;
    readonly height: number;
    readonly turnDeg: number;
  },
  reachOf: (line: Line) => LineReach,
): Array<PageItem> {
  const [x1, y1] = [frame.x + frame.width, frame.y + frame.height];
  const cut: BoxCut = {
    x0: frame.x,
    y0: frame.y,
    x1,
    y1,
    pictureX1: x1,
    turnDeg: -frame.turnDeg,
    centreX: (frame.x + x1) / 2,
    centreY: (frame.y + y1) / 2,
  };
  const clip = clipOf(cut, cut);
  return items.flatMap((item): Array<PageItem> => {
    const box =
      item.type === 'line'
        ? lineBox(item, cut, reachOf(item.line))?.drawn
        : cut.turnDeg === 0
          ? pageItemBounds(item)
          : undefined;
    if (box && within(box, cut)) return [item];
    if (box && (box.x1 < cut.x0 || box.x0 > cut.x1 || box.y1 < cut.y0 || box.y0 > cut.y1)) {
      return [];
    }
    if (item.type === 'image') return [{ ...item, clip: outlineClip(cut) }];
    return item.type === 'line' || item.type === 'shape' ? [{ ...item, clip }] : [item];
  });
}

/** A box, turned as it is, as the outline a picture is clipped to. */
function outlineClip(cut: BoxCut): NonNullable<ImageItem['clip']> {
  const [w, h] = [cut.x1 - cut.x0, cut.y1 - cut.y0];
  const rad = (cut.turnDeg * Math.PI) / 180;
  const [cos, sin] = [Math.cos(rad), Math.sin(rad)];
  return {
    paths: [rectPath(w, h)],
    transform: [
      cos,
      -sin,
      -sin,
      -cos,
      cut.centreX - (cos * w) / 2 + (sin * h) / 2,
      cut.centreY + (sin * w) / 2 + (cos * h) / 2,
    ],
  };
}

/** A line in the box's own frame: where it begins, which way it reads and what it covers. */
interface LineBox {
  readonly at: { readonly x: number; readonly y: number };
  /** Across the box (0), up it (90) or down it (-90). */
  readonly reads: 0 | 90 | -90;
  readonly drawn: Box;
}

/** @returns `undefined` for a line that stands askew in its box, or is bent. */
function lineBox(item: TextLineItem, cut: BoxCut, reach: LineReach): LineBox | undefined {
  const { line } = item;
  const at = turned(item.originX, item.baselineY, cut, -cut.turnDeg);
  const own = Math.round((item.rotationDeg ?? 0) - cut.turnDeg);
  const reads = (((own % 360) + 540) % 360) - 180;
  if (item.warp || (reads !== 0 && reads !== 90 && reads !== -90)) return undefined;
  const spread =
    line.resolved.alignment === 'both' || line.resolved.alignment === 'distribute'
      ? line.availableWidthPt
      : 0;
  const width = Math.max(line.contentWidthPt, spread);
  const { above, below } = reach;
  const drawn: Box =
    reads === 0
      ? { x0: at.x, x1: at.x + width, y0: at.y - above, y1: at.y + below }
      : reads === 90
        ? { x0: at.x - above, x1: at.x + below, y0: at.y - width, y1: at.y }
        : { x0: at.x - below, x1: at.x + above, y0: at.y, y1: at.y + width };
  return { at, reads, drawn };
}

function cutLine(item: TextLineItem, cut: BoxCut, reach: LineReach): TextLineItem {
  const { line } = item;
  const box = lineBox(item, cut, reach);
  if (!box) return item.clip ? item : { ...item, clip: clipOf(cut, cut) };
  const { at, reads, drawn } = box;
  const room = cut.pictureX1 - at.x;
  const wide =
    reads === 0 && line.tokens.some((t) => t.kind === 'image' && t.widthPt > room + EPS_PT);
  const shown: Box = wide ? { ...cut, x1: Math.min(cut.x1, cut.pictureX1) } : cut;
  if (within(drawn, shown)) return item;
  const cutAway = item.cutAway ?? (isLost(line, reads, at, shown) ? (cut.of ?? 'box') : undefined);
  let clip = clipOf(shown, cut);
  if (item.clip) {
    // A box in this one, or a row of an exact height, has cut the line already.
    clip =
      cut.turnDeg === 0 && item.clip.turnDeg === undefined ? shared(clip, item.clip) : item.clip;
  }
  return { ...item, clip, ...(cutAway ? { cutAway } : {}) };
}

/**
 * Whether a cut leaves words of a line that cannot be read: its letters' feet, a
 * tenth of their size over the baseline, or the most of their height stand past
 * the cut, or the middle of a word does. A line that only loses its tails is
 * still read.
 */
function isLost(
  line: Line,
  reads: number,
  at: { readonly x: number; readonly y: number },
  shown: Box,
): boolean {
  const says = line.tokens.some((t) => (t.kind === 'text' ? t.text.trim() !== '' : !t.isSpace));
  if (!says) return false;
  const body = line.maxFontSizePt / 4;
  const [foot, head] =
    reads === 0
      ? [shown.y1 - at.y, at.y - body - shown.y0]
      : reads === 90
        ? [shown.x1 - at.x, at.x - body - shown.x0]
        : [at.x - shown.x0, shown.x1 - at.x - body];
  if (foot < -line.maxFontSizePt / 10 || head < 0) return true;
  let along = 0;
  return line.tokens.some((t) => {
    const mid = along + t.widthPt / 2;
    along += t.widthPt;
    if (t.kind === 'text' ? t.text.trim() === '' : t.isSpace) return false;
    return reads === 0
      ? at.x + mid < shown.x0 || at.x + mid > shown.x1
      : reads === 90
        ? at.y - mid < shown.y0 || at.y - mid > shown.y1
        : at.y + mid < shown.y0 || at.y + mid > shown.y1;
  });
}

function cutDrawing(item: Exclude<PageItem, TextLineItem>, cut: BoxCut): PageItem | undefined {
  const box = pageItemBounds(item);
  if (within(box, cut)) return item;
  const x0 = Math.max(item.type === 'shape' ? box.x0 : item.x, cut.x0);
  const y0 = Math.max(item.type === 'shape' ? box.y0 : item.y, cut.y0);
  const x1 = Math.min(item.type === 'shape' ? box.x1 : item.x + item.width, cut.x1);
  const y1 = Math.min(item.type === 'shape' ? box.y1 : item.y + item.height, cut.y1);
  switch (item.type) {
    case 'fill':
      if (x1 <= x0 || y1 <= y0) return undefined;
      return {
        ...item,
        ...windowOf({ x0, y0, x1, y1 }),
        ...(item.outline
          ? {
              outline: cutOutline(item.outline, { x0, y0, x1, y1 }).map((p) => ({
                x: pt(p.x),
                y: pt(p.y),
              })),
            }
          : {}),
      };
    case 'border': {
      // A rule lies on one side of its box and is cut along itself; one whose
      // side stands past the cut is not drawn.
      if (item.side === 'top' || item.side === 'bottom') {
        const y = item.side === 'top' ? item.y : item.y + item.height;
        if (x1 <= x0 || y < cut.y0 || y > cut.y1) return undefined;
        return { ...item, x: pt(x0), width: pt(x1 - x0), exactEnds: true };
      }
      const x = item.side === 'left' ? item.x : item.x + item.width;
      if (y1 <= y0 || x < cut.x0 || x > cut.x1) return undefined;
      return { ...item, y: pt(y0), height: pt(y1 - y0), exactEnds: true };
    }
    case 'image':
    case 'shape': {
      const midX = (box.x0 + box.x1) / 2;
      const midY = (box.y0 + box.y1) / 2;
      const past = midX < cut.x0 || midX > cut.x1 || midY < cut.y0 || midY > cut.y1;
      const cutAway = item.cutAway ?? (past ? (cut.of ?? 'box') : undefined);
      const lost = cutAway ? { cutAway } : {};
      const w = windowOf(cut);
      if (item.type === 'shape')
        return { ...item, clip: item.clip ? shared(item.clip, w) : w, ...lost };
      return {
        ...item,
        clip: item.clip ?? {
          paths: [rectPath(w.width, w.height)],
          transform: [1, 0, 0, -1, w.x, w.y + w.height],
        },
        ...lost,
      };
    }
  }
}
