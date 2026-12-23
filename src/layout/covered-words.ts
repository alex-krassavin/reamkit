// The words a page holds that no reader sees: under a drawing in front of them,
// or past the edge of the paper.
//
// A picture or a filled shape in front of a document's text covers it, on Ream's
// page as on Word's, and so does one that comes after a text box on a slide or a
// sheet; and a box or a table placed over the paper's edge has the rest of its
// words off it. They stay in the PDF's text layer, as Word's own PDF keeps them,
// but cannot be read, so the conversion says so.

import type { Loss } from '@/core/ir';
import type { PathSegment } from '@/core/vector';
import type { LaidOutPage, PageItem, TextLineItem, Token } from '@/layout/page-doc';
import { clipBounds, paintedInOrder } from '@/layout/page-doc';

/** How many letters of the first covered line a loss quotes. */
const QUOTED = 40;

/** A token with nothing to see: blanks, and marks such as the zero-width space an empty slide holds. */
const UNSEEN = /^[\s\p{Cc}\p{Default_Ignorable_Code_Point}]*$/u;

interface Point {
  readonly x: number;
  readonly y: number;
}

/**
 * The losses for the words the pages' drawings cover. A word counts when its
 * middle lies under something no light comes through: not under a clear fill, a
 * picture with an alpha channel, or outside the outline of a shape that is no
 * rectangle.
 *
 * @param pages   The laid-out pages.
 * @param isClear Whether a picture, by its resource name, lets light through.
 * @returns One loss for each page with covered words, which counts them and
 *   quotes the first line.
 */
export function coveredLosses(
  pages: ReadonlyArray<LaidOutPage>,
  isClear: (resourceName: string) => boolean,
): Array<Loss> {
  return pages.flatMap((page, i) => {
    const painted = paintedInOrder(page.commands);
    const covers = painted.flatMap((item, at) => {
      const hides = isDrawing(item) ? hidesPoint(item, isClear) : undefined;
      if (!hides) return [];
      // Of a drawing cut over the rows of a sheet, a piece hides in its own row.
      const { window } = item;
      return [{ item, at, hides: window ? (p: Point) => inBox(p, window) && hides(p) : hides }];
    });
    if (covers.length === 0) return [];
    let count = 0;
    let first: string | undefined;
    for (const [at, line] of painted.entries()) {
      if (line.type !== 'line' || line.warp) continue;
      // What a picture draws over its own words is the picture's.
      const over = covers.filter(
        (c) => c.at > at && (line.pictureId === undefined || c.item.pictureId !== line.pictureId),
      );
      if (over.length === 0) continue;
      const hidden = shownWords(line).filter((p) => over.some((c) => c.hides(p))).length;
      if (hidden === 0) continue;
      count += hidden;
      first ??= line.line.tokens.map(tokenText).join('').trim().slice(0, QUOTED);
    }
    if (first === undefined) return [];
    const [lie, they] = count === 1 ? ['word lies', 'it stays'] : ['words lie', 'they stay'];
    return [
      {
        severity: 'dropped' as const,
        feature: 'covered text',
        detail:
          `${count} ${lie} under a drawing in front of the text and cannot be read; ${they} in ` +
          `the text layer, where a search finds ${count === 1 ? 'it' : 'them'}; the first line ` +
          `is "${first}"`,
        where: `page ${i + 1}`,
      },
    ];
  });
}

/**
 * The losses for the words that stand off the paper: those whose middle does. A
 * line a text box or a table row cuts off is told by that (see cutAwayLosses).
 *
 * @param pages The laid-out pages.
 * @returns One loss for each page with such words, which counts them and quotes
 *   the first line.
 */
export function offPaperLosses(pages: ReadonlyArray<LaidOutPage>): Array<Loss> {
  return pages.flatMap((page, i) => {
    const paper = { x: 0, y: 0, width: page.width, height: page.height };
    let count = 0;
    let first: string | undefined;
    for (const line of page.commands) {
      if (line.type !== 'line' || line.warp || line.cutAway !== undefined) continue;
      const off = shownWords(line).filter((p) => !inBox(p, paper)).length;
      if (off === 0) continue;
      count += off;
      first ??= line.line.tokens.map(tokenText).join('').trim().slice(0, QUOTED);
    }
    if (first === undefined) return [];
    const [stand, they] = count === 1 ? ['word stands', 'it stays'] : ['words stand', 'they stay'];
    return [
      {
        severity: 'dropped' as const,
        feature: 'text off the page',
        detail:
          `${count} ${stand} past the edge of the paper and cannot be read; ${they} in the ` +
          `text layer, where a search finds ${count === 1 ? 'it' : 'them'}; the first line is ` +
          `"${first}"`,
        where: `page ${i + 1}`,
      },
    ];
  });
}

/** Whether an item is of a drawing, and not the page's own shading or a rule of it. */
function isDrawing(item: PageItem): boolean {
  if (item.type === 'line' || item.type === 'border') return false;
  if (item.type !== 'fill') return true;
  return item.over === true || item.behind === true || item.pictureId !== undefined;
}

/**
 * The middles of the words of a line that its own cut lets through: that of a
 * cell, or of the piece of a sheet's drawing a page has.
 */
function shownWords(line: TextLineItem): Array<Point> {
  if (line.unseen) return [];
  const { window } = line;
  const clip = line.clip ? clipBounds(line.clip) : undefined;
  return wordMiddles(line).filter(
    (p) =>
      (!window || inBox(p, window)) &&
      (!clip || (p.x > clip.x0 && p.x < clip.x1 && p.y > clip.y0 && p.y < clip.y1)),
  );
}

/** What a token of a line reads as: a formula its signs, a picture in the line nothing. */
function tokenText(t: Token): string {
  if (t.kind === 'text') return t.text;
  if (t.kind === 'image') return '';
  return t.items.map((item) => (item.kind === 'glyph' ? item.text : '')).join('');
}

/** The middle of each word of a line, a quarter of its size over the baseline. */
function wordMiddles({ line, originX, baselineY, rotationDeg = 0 }: TextLineItem): Array<Point> {
  const rad = (rotationDeg * Math.PI) / 180;
  const [cos, sin] = [Math.cos(rad), Math.sin(rad)];
  const up = line.maxFontSizePt / 4;
  const out: Array<Point> = [];
  let along = 0;
  for (const t of line.tokens) {
    const mid = along + t.widthPt / 2;
    along += t.widthPt;
    if (UNSEEN.test(tokenText(t))) continue;
    out.push({ x: originX + mid * cos - up * sin, y: baselineY - mid * sin - up * cos });
  }
  return out;
}

/** What tells whether an item hides a point of the page, or `undefined` for one that hides none. */
function hidesPoint(
  item: PageItem,
  isClear: (resourceName: string) => boolean,
): ((p: Point) => boolean) | undefined {
  if (item.type === 'fill') {
    const { outline } = item;
    if (!outline) return (p) => inBox(p, item);
    const ring = outline.map((q, i) => ({
      op: i === 0 ? ('move' as const) : ('line' as const),
      ...q,
    }));
    return (p) => inPath(p, [...ring, { op: 'close' }], [1, 0, 0, 1, 0, 0]);
  }
  if (item.type === 'image') {
    if ((item.alpha ?? 1) < 1 || item.imageResourceName === '' || isClear(item.imageResourceName)) {
      return undefined;
    }
    const cx = item.x + item.width / 2;
    const cy = item.y + item.height / 2;
    const rad = ((item.rotationDeg ?? 0) * Math.PI) / 180;
    const { clip } = item;
    return (p) => {
      const [dx, dy] = [p.x - cx, p.y - cy];
      const level = {
        x: cx + dx * Math.cos(rad) + dy * Math.sin(rad),
        y: cy - dx * Math.sin(rad) + dy * Math.cos(rad),
      };
      return (
        inBox(level, item) &&
        (!clip || clip.paths.some((path) => inPath(p, path.segments, clip.transform)))
      );
    };
  }
  if (item.type !== 'shape') return undefined;
  const { shape, clip } = item;
  const solid = shape.fillGradient
    ? shape.fillGradient.stops.every((s) => (s.alpha ?? 1) >= 1)
    : shape.fillColorHex !== undefined;
  if (!solid || (shape.fillAlpha ?? 1) < 1) return undefined;
  return (p) =>
    (!clip || inBox(p, clip)) &&
    shape.paths.some((path) => inPath(p, path.segments, shape.transform));
}

function inBox(
  p: Point,
  box: { readonly x: number; readonly y: number; readonly width: number; readonly height: number },
): boolean {
  return p.x > box.x && p.x < box.x + box.width && p.y > box.y && p.y < box.y + box.height;
}

/** How many straight pieces a curve is tested as. */
const CURVE_STEPS = 8;

/** Whether a point of the page lies inside a path, its transform mapping it onto the page. */
function inPath(
  p: Point,
  segments: ReadonlyArray<PathSegment>,
  [a, b, c, d, e, f]: readonly [number, number, number, number, number, number],
): boolean {
  let inside = false;
  let start: Point = { x: 0, y: 0 };
  let last = start;
  const at = (x: number, y: number): Point => ({ x: a * x + c * y + e, y: b * x + d * y + f });
  const to = (next: Point): void => {
    if (last.y > p.y !== next.y > p.y) {
      const x = last.x + ((p.y - last.y) / (next.y - last.y)) * (next.x - last.x);
      if (x > p.x) inside = !inside;
    }
    last = next;
  };
  for (const s of segments) {
    if (s.op === 'close') to(start);
    else if (s.op === 'move') {
      to(start);
      start = last = at(s.x, s.y);
    } else if (s.op === 'line') to(at(s.x, s.y));
    else {
      const [p0, p1, p2, p3] = [last, at(s.x1, s.y1), at(s.x2, s.y2), at(s.x, s.y)];
      for (let k = 1; k <= CURVE_STEPS; k++) {
        const t = k / CURVE_STEPS;
        const u = 1 - t;
        const mix = (q0: number, q1: number, q2: number, q3: number): number =>
          u * u * u * q0 + 3 * u * u * t * q1 + 3 * u * t * t * q2 + t * t * t * q3;
        to({ x: mix(p0.x, p1.x, p2.x, p3.x), y: mix(p0.y, p1.y, p2.y, p3.y) });
      }
    }
  }
  to(start);
  return inside;
}
