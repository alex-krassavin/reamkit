// The sweeps of colours a line's letters are filled with (§20.1.8.33 in an
// `a:rPr`), and the box each is laid in: one owner for the page writers that
// draw them, the PDF emitter and the SVG writer.

import type { TextLineItem, TextToken } from '@/layout/page-doc';
import type { PathBox, ShapeGradient, VectorShape } from '@/core/vector';
import { drawnGradient } from '@/core/drawingml/office-shade';
import { warpDrop, warpLetters } from '@/core/drawingml/text-warp';
import { tokenPlaces } from '@/layout/line-paint';
import { tokenStretch } from '@/layout/page-doc';

/** One sweep of colours under letters of a line, laid in a frame of its own, y up. */
export interface TextSweep {
  /** The gradient, as it is drawn. */
  readonly gradient: ShapeGradient;
  readonly box: PathBox;
  /** How that frame stands on the page, y down. */
  readonly placed: VectorShape['transform'];
}

const NONE: ReadonlyMap<TextToken, TextSweep> = new Map();
const EMPTY: PathBox = { minX: 0, minY: 0, maxX: 0, maxY: 0 };

/**
 * The sweeps of colours that fill a line's letters, by the token they fill.
 *
 * Every line shows the whole of it, over all of its words, the plain ones too, but
 * for the blanks at its end, and as high as the line of the tallest face on it, its
 * gap over the letters included. So Excel for Mac prints our probe dml1: a word with
 * a gradient between two plain ones has the middle of it, and one over a line of
 * larger plain letters the middle of theirs. Letters along a path have it over the
 * box of their ink (the same print), and warped ones over that of their shape.
 *
 * @param item The line, where it stands on the page.
 * @returns The sweep of each token that has one.
 */
export function textSweeps(item: TextLineItem): ReadonlyMap<TextToken, TextSweep> {
  const { line } = item;
  if (!line.tokens.some((tok) => tok.kind === 'text' && tok.resolvedRun.textGradient)) return NONE;
  const placed = placementOf(item);
  const out = new Map<TextToken, TextSweep>();
  const box = lineBox(item, placed);
  if (box.maxX <= box.minX || box.maxY <= box.minY) return NONE;
  const sweeps = new Map<string, TextSweep>();
  for (const tok of line.tokens) {
    const gradient = tok.kind === 'text' ? tok.resolvedRun.textGradient : undefined;
    if (tok.kind !== 'text' || !gradient) continue;
    const key = JSON.stringify(gradient);
    const sweep = sweeps.get(key) ?? { gradient: drawnGradient(gradient), box, placed };
    sweeps.set(key, sweep);
    out.set(tok, sweep);
  }
  return out;
}

/** The box a gradient of a line's letters is laid in, in the line's own frame. */
function lineBox(item: TextLineItem, placed: TextSweep['placed']): PathBox {
  const { line, warp } = item;
  if (warp?.path) return lettersBox(item, warp, placed);
  const [xs, words]: [Array<number>, Array<TextToken>] = [[], []];
  const places = tokenPlaces(line);
  line.tokens.forEach((tok, i) => {
    if (tok.kind !== 'text' || tok.isSpace || tok.listMarker === true) return;
    words.push(tok);
    xs.push(places[i]!, places[i]! + tok.widthPt);
  });
  if (words.length === 0) return EMPTY;
  const heights = words.map(heightOf);
  const ascent = Math.max(...heights.map((h) => h.ascent));
  const descent = Math.max(...heights.map((h) => h.descent));
  if (warp) return warpedBox(item, warp, ascent, descent);
  return { minX: Math.min(...xs), minY: -descent, maxX: Math.max(...xs), maxY: ascent };
}

function heightOf(tok: TextToken): { readonly ascent: number; readonly descent: number } {
  const { ascender, descender, lineGap, unitsPerEm } = tok.font.parsed;
  const scale = tok.fontSizePt / unitsPerEm;
  return { ascent: (ascender + lineGap) * scale, descent: -descender * scale };
}

type Warp = NonNullable<TextLineItem['warp']>;

/** The band of the shape's box that a warped line is bent into. */
function warpedBox(item: TextLineItem, warp: Warp, ascent: number, descent: number): PathBox {
  const share = (y: number): number =>
    Math.min(1, Math.max(0, (y - warp.srcTop) / (warp.srcHeight || 1)));
  const at = (y: number): number => item.baselineY - (warp.boxY + share(y) * warp.boxHeight);
  const minX = warp.boxX - item.originX;
  return {
    minX,
    minY: at(item.baselineY + descent),
    maxX: minX + warp.boxWidth,
    maxY: at(item.baselineY - ascent),
  };
}

/** The box of the ink of letters set one by one along a path, in the line's own frame. */
function lettersBox(
  item: TextLineItem,
  warp: Warp,
  [a, b, c, d, e, f]: TextSweep['placed'],
): PathBox {
  const [xs, ys]: [Array<number>, Array<number>] = [[], []];
  let cursor: number = item.originX;
  for (const tok of item.line.tokens) {
    const from = cursor;
    cursor += tok.widthPt;
    if (tok.kind !== 'text' || tok.isSpace) continue;
    const letters = [...tok.text];
    const wide = letters.map((ch) => tok.font.measure.textWidthPt(ch, tok.fontSizePt));
    const stretch = tokenStretch(tok);
    const baseline = item.baselineY + warpDrop(warp, tok.font.parsed, tok.fontSizePt);
    warpLetters(warp, wide, stretch, from, tok.widthPt, baseline).forEach((m, i) => {
      if (!m || letters[i]!.trim() === '') return;
      const ink = tok.font.measure.textInkPt(letters[i]!, tok.fontSizePt);
      for (const x of [ink.left * stretch, (wide[i]! - ink.right) * stretch]) {
        for (const y of [-ink.below, ink.above]) {
          const [px, py] = [m[0] * x + m[2] * y + m[4] - e, m[1] * x + m[3] * y + m[5] - f];
          // The frame is only turned and moved: what undoes it is its transpose.
          xs.push(px * a + py * b);
          ys.push(px * c + py * d);
        }
      }
    });
  }
  return {
    minX: Math.min(...xs),
    minY: Math.min(...ys),
    maxX: Math.max(...xs),
    maxY: Math.max(...ys),
  };
}

/** The frame a line is set in: from its origin, y up, turned as it or its shape is. */
function placementOf({ originX, baselineY, rotationDeg, warp }: TextLineItem): TextSweep['placed'] {
  const turn = warp?.turn ?? { deg: -(rotationDeg ?? 0), x: originX, y: baselineY };
  const [cos, sin] = [Math.cos, Math.sin].map((f) => f((turn.deg * Math.PI) / 180)) as [
    number,
    number,
  ];
  const [dx, dy] = [originX - turn.x, baselineY - turn.y];
  return [cos, sin, sin, -cos, turn.x + dx * cos - dy * sin, turn.y + dx * sin + dy * cos];
}
