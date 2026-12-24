// §20.1.8.45 `a:outerShdw` of letters: one a run states for its own, and one of a
// shape that has nothing else to be seen than its words. Either is laid on the page
// as a shape that paints nothing but its shadow, under the words, for every writer
// that draws a page.

import type { ShapeShadow } from '@/core/document-model';
import type { PathSegment, StrokeStyle, VectorShape } from '@/core/vector';
import type { PageItem, ShapeItem, TextLineItem, TextToken } from '@/layout/page-doc';
import type { GlyphGroup } from '@/layout/placed-glyphs';
import { castShadow, shadowParts } from '@/core/drawingml/shape-shadow';
import { letterRules, ruleOutlines, ruledStretches } from '@/layout/letter-rules';
import { computeJustifyExtra, lineReorders, lineVisualOrder } from '@/layout/line-paint';
import { flatGlyphs, glyphOutline, placedSegment, warpedGlyphs } from '@/layout/placed-glyphs';

/** The shape the words are in: how it is turned, and its shadow where they cast it. */
export interface CastingBox {
  readonly rotation60k?: number;
  readonly flipH?: boolean;
  readonly flipV?: boolean;
  readonly shadow?: ShapeShadow;
}

/** A piece of a line whose letters cast one shadow: their outlines, and how they are painted. */
interface Piece {
  readonly shadow: ShapeShadow;
  readonly isOwn: boolean;
  readonly fillAlpha: number;
  readonly line?: StrokeStyle;
  readonly segments: Array<PathSegment>;
}

/**
 * The shadows the words of a box cast. Letters whose run has a shadow cast that, and
 * the others the box's, where the box has one for them. All that cast the same are one
 * shadow, whatever lines they are on: no darker where they lie over each other, and
 * scaled and skewed about one point.
 *
 * @param items What is painted of the box, its lines of words among it.
 * @param box   The box.
 * @returns Shapes of nothing but a shadow, each to be painted before the first of the lines.
 */
export function letterShadows(
  items: ReadonlyArray<PageItem>,
  box: CastingBox,
): ReadonlyArray<ShapeItem> {
  const lines = items.filter(
    (item): item is TextLineItem => item.type === 'line' && item.unseen !== true,
  );
  if (!lines.some((item) => item.line.tokens.some((tok) => shadowOf(tok, box) !== undefined))) {
    return [];
  }
  // A line that is cut casts no more than is seen of it, so its shadow is cut the same.
  const casts = new Map<string, { readonly piece: Piece; readonly item: TextLineItem }>();
  for (const item of lines) {
    for (const piece of piecesOf(item, box)) {
      const { shadow, isOwn, fillAlpha, line } = piece;
      const { clip, window, cutAway, pictureId } = item;
      const key = JSON.stringify([
        shadow,
        isOwn,
        fillAlpha,
        line,
        clip,
        window,
        cutAway,
        pictureId,
      ]);
      const same = casts.get(key);
      if (same) same.piece.segments.push(...piece.segments);
      else casts.set(key, { piece, item });
    }
  }
  return [...casts.values()].flatMap(({ piece, item }) => {
    const { type: _type, line: _line, originX, baselineY, ...rest } = item;
    const { rotationDeg: _turn, warp: _warp, structId: _node, link: _link, ...base } = rest;
    return castOf(piece, [originX, baselineY], box).map(
      (shape): ShapeItem => ({ ...base, type: 'shape', shape }),
    );
  });
}

const shadowOf = (tok: TextLineItem['line']['tokens'][number], box: CastingBox) =>
  tok.kind === 'text' && tok.text.trim() !== ''
    ? (tok.resolvedRun.letterShadow ?? box.shadow)
    : undefined;

/** The shadow of a piece as a shape, in a frame that begins at `[x, y]` of the page. */
function castOf(
  piece: Piece,
  [x, y]: readonly [number, number],
  box: CastingBox,
): ReadonlyArray<VectorShape> {
  const { shadow, isOwn, fillAlpha, line, segments } = piece;
  const shape: VectorShape = {
    paths: [{ segments: segments.map((seg) => placedSegment(seg, [1, 0, 0, 1, -x, -y])) }],
    transform: [1, 0, 0, 1, x, y],
    fillAlpha,
    ...(line ? { stroke: line } : {}),
  };
  // Words are not mirrored with their shape, so neither is a shadow of their own.
  const turn = isOwn ? { rotation60k: box.rotation60k ?? 0 } : box;
  return shadowParts({ ...shape, shadow: castShadow(shadow, shape, turn) }, true);
}

/** What of a line casts a shadow. */
function piecesOf(item: TextLineItem, box: CastingBox): Array<Piece> {
  const { line, warp, rotationDeg = 0 } = item;
  const [x0, y0]: [number, number] = [item.originX, item.baselineY];
  const out: Array<Piece> = [];
  const add = (tok: TextToken, segments: Array<PathSegment>, isGlyph: boolean): void => {
    const shadow = shadowOf(tok, box);
    if (!shadow || segments.length === 0) return;
    const { textOutline, textAlpha = 1, letterShadow } = tok.resolvedRun;
    const pen: StrokeStyle | undefined = textOutline ?? boldPen(tok);
    out.push({
      shadow,
      isOwn: letterShadow !== undefined,
      fillAlpha: Math.max(0, textAlpha),
      ...(pen && isGlyph ? { line: pen } : {}),
      segments,
    });
  };
  const inked = (tok: TextToken, groups: ReadonlyArray<GlyphGroup>): Array<PathSegment> =>
    groups.flatMap(({ matrix: [a, b, c, d, e, f], glyphs }) =>
      glyphs.flatMap(({ gid, x, y }) =>
        glyphOutline(tok.font, gid).map((seg) =>
          placedSegment(seg, [a, b, c, d, a * x + c * y + e, b * x + d * y + f]),
        ),
      ),
    );
  if (warp) {
    let cursor = x0;
    for (const tok of line.tokens) {
      if (tok.kind === 'text' && !tok.isSpace && shadowOf(tok, box)) {
        add(tok, inked(tok, warpedGlyphs(tok, item, cursor)), true);
      }
      cursor += tok.widthPt;
    }
    return out;
  }
  // SVG's way round: a counter-clockwise turn on the page, whose y runs down.
  const rad = (-rotationDeg * Math.PI) / 180;
  const [cos, sin] = [Math.cos(rad), Math.sin(rad)];
  const turned = (segments: ReadonlyArray<PathSegment>): Array<PathSegment> =>
    segments.map((seg) => placedSegment(seg, [cos, sin, -sin, cos, x0, y0]));
  const extraPerSpace = computeJustifyExtra(line);
  const order = lineReorders(line) ? lineVisualOrder(line) : [...line.tokens.keys()];
  const drawn = order.map((i) => line.tokens[i]!);
  const advance = (tok: (typeof drawn)[number]): number =>
    tok.widthPt + (tok.kind === 'text' && tok.isSpace ? extraPerSpace : 0);
  let x = 0;
  for (const tok of drawn) {
    if (tok.kind === 'text' && !tok.isSpace && shadowOf(tok, box)) {
      add(tok, turned(inked(tok, [flatGlyphs(tok, x, 0)])), true);
    }
    x += advance(tok);
  }
  // The lines under them and through them cast with them.
  for (const { tok, x: from, widthPt } of ruledStretches(line, drawn, advance, 0)) {
    if (!shadowOf(tok, box)) continue;
    const { under, through } = letterRules(line, tok);
    const corners = [...under, ...through].flatMap((rule) => ruleOutlines(rule, from, widthPt));
    add(tok, turned(corners.flatMap(polygon)), false);
  }
  return out;
}

/** The stroke a faked bold thickens its letters by (ISO 32000-1 §9.3.6). */
const boldPen = ({ synthetic, fontSizePt, resolvedRun }: TextToken): StrokeStyle | undefined =>
  synthetic?.bold === true
    ? { colorHex: resolvedRun.colorHex, widthPt: fontSizePt * 0.03 }
    : undefined;

const polygon = (corners: ReadonlyArray<readonly [number, number]>): Array<PathSegment> => [
  ...corners.map(([x, y], i): PathSegment => ({ op: i === 0 ? 'move' : 'line', x, y })),
  { op: 'close' },
];
