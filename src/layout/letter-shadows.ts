// §20.1.8.45 `a:outerShdw` of letters: one a run states for its own, and one of a
// shape that is not filled. Either is laid on the page as a shape that paints nothing
// but its shadow, under the words, for every writer that draws a page.

import type { ShapeShadow } from '@/core/document-model';
import type { PathSegment, StrokeStyle, VectorShape } from '@/core/vector';
import type { PageItem, ShapeItem, TextLineItem, TextToken } from '@/layout/page-doc';
import type { GlyphGroup } from '@/layout/placed-glyphs';
import { castShadow, shadowOfLetters, shadowParts } from '@/core/drawingml/shape-shadow';
import { letterRules, ruleOutlines, ruledStretches } from '@/layout/letter-rules';
import { computeJustifyExtra, lineReorders, lineVisualOrder } from '@/layout/line-paint';
import { flatGlyphs, glyphOutline, placedSegment, warpedGlyphs } from '@/layout/placed-glyphs';

/** The shape the words are in: how it is turned, and its shadow where they cast it too. */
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
  /** The box of the line they are on, which a run's shadow of another size is held in. */
  readonly heldIn?: ReadonlyArray<PathSegment>;
  readonly segments: Array<PathSegment>;
}

/** How far a line's box reaches above its baseline and under it, in points. */
export type LineReach = (line: TextLineItem['line']) => {
  readonly above: number;
  readonly below: number;
};

/**
 * The shadows the words of a box cast: the box's, where it has one for them, and that of
 * their run, which casts the box's with them (Excel's print of our probe dml2). All that
 * cast the same are one shadow, whatever lines they are on, no darker where they lie over
 * each other; but a run's that is scaled or skewed is so on each line by itself, about a
 * point of that line's box. One of the box's is so about a point of all its words.
 *
 * @param items   What is painted of the box, its lines of words among it.
 * @param box     The box.
 * @param reachOf How high a line's box is.
 * @returns Shapes of nothing but a shadow, to be painted before the first of the lines.
 */
export function letterShadows(
  items: ReadonlyArray<PageItem>,
  box: CastingBox,
  reachOf: LineReach,
): ReadonlyArray<ShapeItem> {
  const lines = items.filter(
    (item): item is TextLineItem => item.type === 'line' && item.unseen !== true,
  );
  if (!lines.some((item) => item.line.tokens.some((tok) => casts(tok, box)))) return [];
  // A line that is cut casts no more than is seen of it, so its shadow is cut the same.
  const cast = new Map<string, { readonly piece: Piece; readonly item: TextLineItem }>();
  for (const item of lines) {
    for (const piece of piecesOf(item, box, reachOf)) {
      const { shadow, isOwn, fillAlpha, line, heldIn } = piece;
      const { clip, window, cutAway, pictureId } = item;
      const key = JSON.stringify([
        shadow,
        isOwn,
        fillAlpha,
        line,
        heldIn,
        clip,
        window,
        cutAway,
        pictureId,
      ]);
      const same = cast.get(key);
      if (same) same.piece.segments.push(...piece.segments);
      else cast.set(key, { piece, item });
    }
  }
  const laid = [...cast.values()].map(({ piece, item }) => {
    const { type: _type, line: _line, originX, baselineY, ...rest } = item;
    const { rotationDeg: _turn, warp: _warp, structId: _node, link: _link, ...base } = rest;
    const asItem = (shape: VectorShape): ShapeItem => ({ ...base, type: 'shape', shape });
    const shapes = castOf(piece, [originX, baselineY], box);
    return {
      isOwn: piece.isOwn,
      shapes: shapes.map(asItem),
      again: piece.isOwn ? shapes.flatMap((shape) => shadowOfShadow(shape, box)).map(asItem) : [],
    };
  });
  // The box's lies under those of the runs, and what it is of them under what it is of the letters.
  return [
    ...laid.flatMap(({ again }) => again),
    ...laid.flatMap(({ isOwn, shapes }) => (isOwn ? [] : shapes)),
    ...laid.flatMap(({ isOwn, shapes }) => (isOwn ? shapes : [])),
  ];
}

const casts = (tok: TextLineItem['line']['tokens'][number], box: CastingBox): boolean =>
  tok.kind === 'text' &&
  tok.text.trim() !== '' &&
  (tok.resolvedRun.letterShadow ?? box.shadow) !== undefined;

/** The box's shadow of a run's shadow: two soft edges make one, softer than either. */
function shadowOfShadow(shape: VectorShape, box: CastingBox): ReadonlyArray<VectorShape> {
  if (!box.shadow || box.shadow.warp || !shape.shadow) return [];
  const own = shape.shadow;
  const { dxPt, dyPt, blurPt, alpha, colorHex } = castShadow(box.shadow, shape, box);
  return [
    {
      ...shape,
      shadow: {
        ...own,
        dxPt: own.dxPt + dxPt,
        dyPt: own.dyPt + dyPt,
        blurPt: Math.hypot(own.blurPt, blurPt),
        alpha: own.alpha * alpha,
        colorHex,
      },
    },
  ];
}

/** The shadow of a piece as a shape, in a frame that begins at `[x, y]` of the page. */
function castOf(
  piece: Piece,
  [x, y]: readonly [number, number],
  box: CastingBox,
): ReadonlyArray<VectorShape> {
  const { shadow, isOwn, fillAlpha, line, segments, heldIn } = piece;
  const transform: VectorShape['transform'] = [1, 0, 0, 1, x, y];
  const placed = (all: ReadonlyArray<PathSegment>): VectorShape['paths'] => [
    { segments: all.map((seg) => placedSegment(seg, [1, 0, 0, 1, -x, -y])) },
  ];
  const shape: VectorShape = {
    paths: placed(segments),
    transform,
    fillAlpha,
    ...(line ? { stroke: line } : {}),
  };
  // Words are not mirrored with their shape, so neither is a shadow of their own.
  const turn = isOwn ? { rotation60k: box.rotation60k ?? 0 } : box;
  const about = heldIn ? { paths: placed(heldIn), transform } : shape;
  return shadowParts({ ...shape, shadow: castShadow(shadow, about, turn) }, true);
}

/** What of a line casts a shadow. */
function piecesOf(item: TextLineItem, box: CastingBox, reachOf: LineReach): Array<Piece> {
  const { line, warp, rotationDeg = 0 } = item;
  const [x0, y0]: [number, number] = [item.originX, item.baselineY];
  const out: Array<Piece> = [];
  // SVG's way round: a counter-clockwise turn on the page, whose y runs down.
  const rad = (-rotationDeg * Math.PI) / 180;
  const [cos, sin] = [Math.cos(rad), Math.sin(rad)];
  const turned = (segments: ReadonlyArray<PathSegment>): Array<PathSegment> =>
    segments.map((seg) => placedSegment(seg, [cos, sin, -sin, cos, x0, y0]));
  const { above, below } = reachOf(line);
  const right = line.contentWidthPt;
  const corners = polygon([
    [0, -above],
    [right, -above],
    [right, below],
    [0, below],
  ]);
  // Letters on a path have no line's box.
  const lineBox = warp ? undefined : turned(corners);
  // Small letters beside large ones cast theirs as far as those do.
  const sizePt = Math.max(
    0,
    ...line.tokens.map((tok) =>
      tok.kind === 'text' && tok.resolvedRun.letterShadow ? tok.resolvedRun.fontSizePt : 0,
    ),
  );
  const add = (tok: TextToken, segments: Array<PathSegment>, isGlyph: boolean): void => {
    if (segments.length === 0) return;
    const { textOutline, textAlpha = 1, letterShadow } = tok.resolvedRun;
    const pen: StrokeStyle | undefined = textOutline ?? boldPen(tok);
    const look = {
      fillAlpha: Math.max(0, textAlpha),
      ...(pen && isGlyph ? { line: pen } : {}),
    };
    if (box.shadow)
      out.push({ ...look, shadow: box.shadow, isOwn: false, segments: [...segments] });
    if (letterShadow) {
      const held = letterShadow.warp && lineBox ? { heldIn: lineBox } : {};
      const shadow = shadowOfLetters(letterShadow, sizePt);
      out.push({ ...look, ...held, shadow, isOwn: true, segments });
    }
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
      if (tok.kind === 'text' && !tok.isSpace && casts(tok, box)) {
        add(tok, inked(tok, warpedGlyphs(tok, item, cursor)), true);
      }
      cursor += tok.widthPt;
    }
    return out;
  }
  const extraPerSpace = computeJustifyExtra(line);
  const order = lineReorders(line) ? lineVisualOrder(line) : [...line.tokens.keys()];
  const drawn = order.map((i) => line.tokens[i]!);
  const advance = (tok: (typeof drawn)[number]): number =>
    tok.widthPt + (tok.kind === 'text' && tok.isSpace ? extraPerSpace : 0);
  let x = 0;
  for (const tok of drawn) {
    if (tok.kind === 'text' && !tok.isSpace && casts(tok, box)) {
      add(tok, turned(inked(tok, [flatGlyphs(tok, x, 0)])), true);
    }
    x += advance(tok);
  }
  // The lines under them and through them cast with them.
  for (const { tok, x: from, widthPt } of ruledStretches(line, drawn, advance, 0)) {
    if (!casts(tok, box)) continue;
    const { under, through } = letterRules(line, tok);
    const rules = [...under, ...through].flatMap((rule) => ruleOutlines(rule, from, widthPt));
    add(tok, turned(rules.flatMap(polygon)), false);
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
