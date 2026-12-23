// The sweeps of colours a line's letters are filled with (§20.1.8.33 in an
// `a:rPr`), and the box each is laid in: one owner for the page writers that
// draw them, the PDF emitter and the SVG writer.

import type { Line, TextLineItem, TextToken } from '@/layout/page-doc';
import type { PathBox, ShapeGradient, VectorShape } from '@/core/vector';
import { drawnGradient } from '@/core/drawingml/office-shade';
import { warpDrop, warpLetters } from '@/core/drawingml/text-warp';
import { lineReorders, lineVisualOrder, tokenPlaces } from '@/layout/line-paint';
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

/**
 * The sweeps of colours that fill a line's letters, by the token they fill.
 *
 * Letters standing side by side in the same gradient share one, and every line
 * shows the whole of it, from the top of its letters to their foot: so
 * PowerPoint draws the title of tdf114848.pptx, whose two lines both run from
 * light to dark, and the warped lines of tdf125573_FontWorkScaleX.pptx, by the
 * thumbnails the two files carry. That the box is as high as the face's ascent
 * and descent, and as wide as the letters, is inferred.
 *
 * @param item The line, where it stands on the page.
 * @returns The sweep of each token that has one.
 */
export function textSweeps(item: TextLineItem): ReadonlyMap<TextToken, TextSweep> {
  const { line } = item;
  if (!line.tokens.some((tok) => tok.kind === 'text' && tok.resolvedRun.textGradient)) return NONE;
  const placed = placementOf(item);
  const out = new Map<TextToken, TextSweep>();
  for (const { gradient, tokens, from, to } of stretchesOf(line)) {
    const heights = tokens.map(heightOf);
    const ascent = Math.max(...heights.map((h) => h.ascent));
    const descent = Math.max(...heights.map((h) => h.descent));
    const box = item.warp?.path
      ? lettersBox(item, item.warp, new Set(tokens), placed)
      : item.warp
        ? warpedBox(item, item.warp, ascent, descent)
        : { minX: from, minY: -descent, maxX: to, maxY: ascent };
    if (box.maxX <= box.minX || box.maxY <= box.minY) continue;
    for (const tok of tokens) out.set(tok, { gradient, box, placed });
  }
  return out;
}

function heightOf(tok: TextToken): { readonly ascent: number; readonly descent: number } {
  const { ascender, descender, unitsPerEm } = tok.font.parsed;
  const scale = tok.fontSizePt / unitsPerEm;
  return { ascent: ascender * scale, descent: -descender * scale };
}

interface Stretch {
  readonly gradient: ShapeGradient;
  readonly tokens: Array<TextToken>;
  readonly from: number;
  to: number;
}

/** Letters side by side on the page, as drawn, that are filled alike. */
function stretchesOf(line: Line): Array<Stretch> {
  const places = tokenPlaces(line);
  const out: Array<Stretch> = [];
  let open: Stretch | undefined;
  let key = '';
  for (const i of lineReorders(line) ? lineVisualOrder(line) : line.tokens.keys()) {
    const tok = line.tokens[i]!;
    const gradient = tok.kind === 'text' ? tok.resolvedRun.textGradient : undefined;
    if (tok.kind !== 'text' || !gradient) {
      open = undefined;
      continue;
    }
    const own = JSON.stringify(gradient);
    const [from, to] = [places[i]!, places[i]! + tok.widthPt];
    if (open && own === key) {
      open.tokens.push(tok);
      open.to = to;
    } else {
      open = { gradient: drawnGradient(gradient), tokens: [tok], from, to };
      out.push(open);
      key = own;
    }
  }
  return out;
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

/** The box of letters set one by one along a path, in the line's own frame. */
function lettersBox(
  item: TextLineItem,
  warp: Warp,
  filled: ReadonlySet<TextToken>,
  [a, b, c, d, e, f]: TextSweep['placed'],
): PathBox {
  const [xs, ys]: [Array<number>, Array<number>] = [[], []];
  let cursor: number = item.originX;
  for (const tok of item.line.tokens) {
    const from = cursor;
    cursor += tok.widthPt;
    if (tok.kind !== 'text' || tok.isSpace || !filled.has(tok)) continue;
    const wide = [...tok.text].map((ch) => tok.font.measure.textWidthPt(ch, tok.fontSizePt));
    const stretch = tokenStretch(tok);
    const baseline = item.baselineY + warpDrop(warp, tok.font.parsed, tok.fontSizePt);
    const { ascent, descent } = heightOf(tok);
    warpLetters(warp, wide, stretch, from, tok.widthPt, baseline).forEach((m, i) => {
      if (!m) return;
      for (const x of [0, wide[i]! * stretch]) {
        for (const y of [-descent, ascent]) {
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
