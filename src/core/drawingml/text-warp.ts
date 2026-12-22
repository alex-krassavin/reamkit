// §20.1.9.10 `a:prstTxWarp` — the preset warp a text body is bent through.
//
// A warp is TWO curves over the shape's box: the top edge the text hangs from
// and the bottom edge it stands on. A glyph at horizontal position `u` is set
// between the two, so where the pair spreads the text is tall, where it pinches
// the text is short, and where the pair rises together the text rises with it.
// The whole warped block then FILLS the box — the size the runs state stops
// mattering, which is why a piece of WordArt keeps its proportions and not its
// point size when its shape is resized.
//
// The envelopes below are stated in the box's own normalised frame: `u` runs
// 0…1 left to right, and the returned `top`/`bottom` run 0…1 top to bottom.
// Every one of them is normalised so the block exactly fills the box —
// `min top = 0`, `max bottom = 1` — which is what both references draw.
//
// Where a curve carries a shape constant it was read off the rendered envelope
// of a box of capitals: the spec states these as Bézier pairs whose control
// points are not public in a form this file could cite, so each preset is the
// closed form that reproduces the drawn edge. The families that are exact —
// the straight tapers, the sinusoids, the linear slants — say so by having
// round constants.

import type { PoNode } from '@/core/po-helpers';
import type { ShapeTextBody } from '@/core/document-model';
import { poAttr, poChildren, poIs } from '@/core/po-helpers';

/** The two edges of a warp at one horizontal position, `0`…`1` down the box. */
export interface WarpEdges {
  readonly top: number;
  readonly bottom: number;
}

/** A warp: the pair of edges at any `u`, in the band of the stack that is asked for. */
type Envelope = (u: number, adj: number, band: number) => WarpEdges;

/** Distance from the box's centre line, `0` at the middle and `1` at either edge. */
const fromCentre = (u: number): number => Math.abs(2 * u - 1);

/** A band of constant height `1 - drop` whose top edge is `top`. */
const band = (top: number, drop: number): WarpEdges => ({ top, bottom: top + (1 - drop) });

/**
 * §20.1.10.76 ST_TextShapeType — the warp each preset applies, keyed by its
 * name. `adj` arrives as the `a:avLst` adjustment in hundred-thousandths, or
 * the preset's own default when the file states none.
 */
const ENVELOPES = new Map<
  string,
  {
    readonly defaultAdj: number;
    readonly at: Envelope;
    /** How many bands one over the other the preset's text stands in, where it is not one. */
    readonly bands?: number;
  }
>([
  // The text simply fills the box: no bend, but still the WordArt stretch.
  ['textPlain', { defaultAdj: 0, at: () => ({ top: 0, bottom: 1 }) }],
  // Square in the middle, chamfered over the outer third at each end.
  [
    'textStop',
    {
      defaultAdj: 12500,
      at: (u, adj) => {
        const t = adj * Math.max(0, (fromCentre(u) - 0.375) / 0.625);
        return { top: t, bottom: 1 - t };
      },
    },
  ],
  // A triangle: the baseline is flat and the top rises to a point at the centre.
  [
    'textTriangle',
    { defaultAdj: 50000, at: (u, adj) => ({ top: adj * fromCentre(u), bottom: 1 }) },
  ],
  [
    'textTriangleInverted',
    { defaultAdj: 50000, at: (u, adj) => ({ top: 0, bottom: 1 - adj * fromCentre(u) }) },
  ],
  // A chevron: the band keeps its height and both edges peak at the centre.
  ['textChevron', { defaultAdj: 25000, at: (u, adj) => band(adj * fromCentre(u), adj) }],
  [
    'textChevronInverted',
    { defaultAdj: 25000, at: (u, adj) => band(adj * (1 - fromCentre(u)), adj) },
  ],
  // A can: the band keeps its height and both edges swell away from the centre.
  ['textCanUp', { defaultAdj: 14000, at: (u, adj) => band(adj * fromCentre(u) ** 4, adj) }],
  ['textCanDown', { defaultAdj: 14000, at: (u, adj) => band(adj * (1 - fromCentre(u) ** 4), adj) }],
  // One sine period across the box, the band riding it at constant height.
  [
    'textWave1',
    { defaultAdj: 6250, at: (u, adj) => band(adj * (1 - Math.sin(2 * Math.PI * u)), 2 * adj) },
  ],
  [
    'textWave2',
    { defaultAdj: 6250, at: (u, adj) => band(adj * (1 + Math.sin(2 * Math.PI * u)), 2 * adj) },
  ],
  // Two periods — `textWave4` is the second of them read the other way up.
  [
    'textDoubleWave1',
    { defaultAdj: 6250, at: (u, adj) => band(adj * (1 - Math.sin(4 * Math.PI * u)), 2 * adj) },
  ],
  [
    'textWave4',
    { defaultAdj: 6250, at: (u, adj) => band(adj * (1 + Math.sin(4 * Math.PI * u)), 2 * adj) },
  ],
  // Inflate/deflate: the band's height alone changes, about a fixed centre line.
  [
    'textInflate',
    {
      defaultAdj: 13600,
      at: (u, adj) => {
        const t = adj * fromCentre(u) ** 2;
        return { top: t, bottom: 1 - t };
      },
    },
  ],
  [
    'textDeflate',
    {
      defaultAdj: 37500,
      at: (u, adj) => {
        const t = adj * (1 - fromCentre(u) ** 2.23);
        return { top: t, bottom: 1 - t };
      },
    },
  ],
  // …and the one-sided pairs, which hold one edge flat and bend the other.
  [
    'textInflateTop',
    { defaultAdj: 31800, at: (u, adj) => ({ top: adj * fromCentre(u) ** 2, bottom: 1 }) },
  ],
  [
    'textDeflateTop',
    { defaultAdj: 47000, at: (u, adj) => ({ top: adj * (1 - fromCentre(u) ** 2), bottom: 1 }) },
  ],
  [
    'textInflateBottom',
    { defaultAdj: 31800, at: (u, adj) => ({ top: 0, bottom: 1 - adj * fromCentre(u) ** 2 }) },
  ],
  [
    'textDeflateBottom',
    { defaultAdj: 47000, at: (u, adj) => ({ top: 0, bottom: 1 - adj * (1 - fromCentre(u) ** 2) }) },
  ],
  // The two stacks of bands, with a gap between each and the next. The gap's
  // middle is the adjustment in the centre of the box, and a set height at its
  // sides; Word for Mac draws them so to half a point (our probe wag).
  [
    'textDeflateInflate',
    {
      defaultAdj: 35000,
      bands: 2,
      at: (u, adj, nth) => {
        const gap = 0.5 - (0.5 - adj) * (1 - fromCentre(u) ** 2);
        return nth === 0 ? { top: 0, bottom: gap - 0.05 } : { top: gap + 0.05, bottom: 1 };
      },
    },
  ],
  [
    'textDeflateInflateDeflate',
    {
      defaultAdj: 25000,
      bands: 3,
      at: (u, adj, nth) => {
        const gap = 0.33 - (0.33 - adj) * (1 - fromCentre(u) ** 2);
        if (nth === 0) return { top: 0, bottom: gap - 0.03 };
        return nth === 1
          ? { top: gap + 0.03, bottom: 1 - gap - 0.03 }
          : { top: 1 - gap + 0.03, bottom: 1 };
      },
    },
  ],
  // Fades: the band closes towards one side of the box, or towards both ends.
  [
    'textFadeRight',
    {
      defaultAdj: 33333,
      at: (u, adj) => ({ top: adj * u, bottom: 1 - adj * u }),
    },
  ],
  [
    'textFadeLeft',
    {
      defaultAdj: 33333,
      at: (u, adj) => ({ top: adj * (1 - u), bottom: 1 - adj * (1 - u) }),
    },
  ],
  [
    'textFadeUp',
    { defaultAdj: 100000, at: (u, adj) => ({ top: adj * fromCentre(u) ** 2, bottom: 1 }) },
  ],
  [
    'textFadeDown',
    { defaultAdj: 100000, at: (u, adj) => ({ top: 0, bottom: 1 - adj * fromCentre(u) ** 2 }) },
  ],
  // Slants: the band keeps its height and slides along one diagonal.
  ['textSlantUp', { defaultAdj: 55500, at: (u, adj) => band(adj * (1 - u), adj) }],
  ['textSlantDown', { defaultAdj: 44400, at: (u, adj) => band(adj * u, adj) }],
  // Cascades: the band both slides and tapers, so the words step down in size.
  [
    'textCascadeUp',
    {
      defaultAdj: 55500,
      at: (u, adj) => ({ top: 0.138 * (1 - u), bottom: 1 - adj + adj * (1 - u) }),
    },
  ],
  [
    'textCascadeDown',
    { defaultAdj: 55500, at: (u, adj) => ({ top: 0.138 * u, bottom: 1 - adj + adj * u }) },
  ],
  // Curves: an arc across the box that also tapers towards the far end.
  ['textCurveUp', { defaultAdj: 45600, at: (u, adj) => curve(1 - u, adj) }],
  ['textCurveDown', { defaultAdj: 45600, at: (u, adj) => curve(u, adj) }],
]);

/**
 * The ring presets, which do not hang text between two edges at all: they wind
 * it once round an ellipse inscribed in the box. Both start at the box's left
 * edge; `Inside` climbs over the top with each letter's head pointing out of
 * the ring, `Outside` dips under the bottom with each letter's head pointing
 * into it — which is why half of either one reads upside down.
 *
 * The band the letters occupy is a fixed share of the ring whatever the text:
 * eight letters and thirty-two fill exactly the same annulus, so it is the
 * preset and not the string that fixes the inner radius.
 */
const RING_INNER = 0.34;
const RINGS = new Map<string, { readonly clockwise: boolean; readonly headOut: boolean }>([
  ['textRingInside', { clockwise: true, headOut: true }],
  ['textRingOutside', { clockwise: false, headOut: false }],
]);

/**
 * The `textCurve*` pair: the baseline is an arc over the box and the band
 * narrows towards the end the text runs to.
 *
 * @param u   Position across the box, already turned the way the preset runs.
 * @param adj How much of the band's height the taper takes by the far end.
 * @returns   The two edges at `u`.
 */
function curve(u: number, adj: number): WarpEdges {
  const bottom = 1 - 0.24 * (2 * u - 1) ** 2;
  return { top: bottom - (0.758 - adj * u ** 1.7), bottom };
}

/**
 * Whether a preset bends text at all. `textNoShape` is the "no warp" member of
 * the enumeration and by far its most common value — two thirds of the decks
 * that mention a warp state only this one — and a body carrying it is an
 * ordinary text box, NOT WordArt stretched to its shape.
 *
 * @param preset The `a:prstTxWarp @prst` value.
 * @returns Whether {@link textWarpEdges} can bend text through this preset.
 */
export function isTextWarp(preset: string): boolean {
  return ENVELOPES.has(preset) || RINGS.has(preset);
}

/**
 * Where a warped body's two frames sit on the page: the shape's box, which the
 * warped text is stretched onto, and the box the UN-warped block occupies.
 * Both are in the page's top-left frame, y growing down.
 */
export interface WarpFrame {
  readonly preset: string;
  readonly adjust?: number;
  readonly boxX: number;
  readonly boxY: number;
  readonly boxWidth: number;
  readonly boxHeight: number;
  readonly srcX: number;
  readonly srcWidth: number;
  readonly srcTop: number;
  readonly srcHeight: number;
  /** Which band of a stack the line stands in, from the top; see {@link textWarpBands}. */
  readonly band?: number;
  /** How far the shape is turned, in degrees clockwise, and the point it turns about. */
  readonly turn?: { readonly deg: number; readonly x: number; readonly y: number };
}

/**
 * The matrix that places one glyph of a warped body.
 *
 * Maps the glyph's own text space — x along its advance, y UP from its
 * baseline — into the page's top-left frame, as `[a, b, c, d, e, f]` with
 * `px = a·x + c·y + e` and `py = b·x + d·y + f`. Upright text therefore has a
 * negative `d`: the glyph's y runs against the page's.
 *
 * @param frame     The two frames, from the laid-out line.
 * @param glyphX    The glyph's left edge in the un-warped block.
 * @param advance   How wide the glyph is there.
 * @param baselineY The line's baseline in the un-warped block.
 * @returns The six numbers, or `undefined` where the warp leaves no room to
 *          draw — the pinched end of a fade, or a preset this file cannot bend.
 */
export function warpGlyphMatrix(
  frame: WarpFrame,
  glyphX: number,
  advance: number,
  baselineY: number,
): readonly [number, number, number, number, number, number] | undefined {
  const u = (glyphX + advance / 2 - frame.srcX) / frame.srcWidth;
  const v = (baselineY - frame.srcTop) / frame.srcHeight;
  const ring = RINGS.get(frame.preset);
  const m = ring
    ? ringMatrix(frame, ring, u, v, glyphX)
    : envelopeMatrix(frame, u, v, glyphX, advance);
  if (!m || !frame.turn) return m;
  const { deg, x, y } = frame.turn;
  const cos = Math.cos((deg * Math.PI) / 180);
  const sin = Math.sin((deg * Math.PI) / 180);
  const [a, b, c, d, e, f] = m;
  return [
    cos * a - sin * b,
    sin * a + cos * b,
    cos * c - sin * d,
    sin * c + cos * d,
    x + cos * (e - x) - sin * (f - y),
    y + sin * (e - x) + cos * (f - y),
  ];
}

/** One glyph of a shaped run, set on a warp's curve: its id and its {@link warpGlyphMatrix}. */
export interface WarpedGlyph {
  readonly gid: number;
  /** Where the glyph stands in the run it came from. */
  readonly index: number;
  readonly matrix: readonly [number, number, number, number, number, number];
}

/**
 * The glyphs of a run the Indic shaper set, each placed on the warp's curve.
 *
 * Such a run cannot be set character by character the way other text on a
 * curve is: its glyphs stand in an order of their own (the short i of हि
 * before the ha), one glyph may stand for several characters, and a mark is
 * set off its pen position by the face's anchors. So the curve takes the
 * shaper's glyphs. Each advances by its shaped advance, the run rescaled to
 * the width the layout measured it at. A glyph's x offset moves it along the
 * line before the warp maps it, and its y offset lifts it off the baseline in
 * its own frame, so a mark rises and leans with the letter it sits on.
 *
 * @param frame     The two frames, from the laid-out line.
 * @param run       The run's glyphs, advances and offsets, in font units.
 * @param x         Where the run starts in the un-warped block.
 * @param widthPt   The width the layout measured the run at.
 * @param emPt      Points per font unit at the run's size: the size over the em.
 * @param baselineY The line's baseline in the un-warped block.
 * @returns Each glyph and its matrix, in the shaper's order; a glyph the warp
 *          leaves no room for is left out.
 */
export function warpGlyphRun(
  frame: WarpFrame,
  run: {
    readonly gids: ReadonlyArray<number>;
    readonly advances: ReadonlyArray<number>;
    readonly xOffsets?: ReadonlyArray<number>;
    readonly yOffsets?: ReadonlyArray<number>;
  },
  x: number,
  widthPt: number,
  emPt: number,
  baselineY: number,
): Array<WarpedGlyph> {
  let total = 0;
  for (const a of run.advances) total += a;
  const along = total > 0 ? widthPt / total : emPt;
  const out: Array<WarpedGlyph> = [];
  let pen = x;
  for (let i = 0; i < run.gids.length; i++) {
    const adv = (run.advances[i] ?? 0) * along;
    const m = warpGlyphMatrix(frame, pen + (run.xOffsets?.[i] ?? 0) * along, adv, baselineY);
    pen += adv;
    if (!m) continue;
    const dy = (run.yOffsets?.[i] ?? 0) * emPt;
    out.push({
      gid: run.gids[i]!,
      index: i,
      matrix: [m[0], m[1], m[2], m[3], m[4] + m[2] * dy, m[5] + m[3] * dy],
    });
  }
  return out;
}

/** The glyph matrix for a warp that hangs text between a top and a bottom edge. */
function envelopeMatrix(
  frame: WarpFrame,
  u: number,
  v: number,
  glyphX: number,
  advance: number,
): readonly [number, number, number, number, number, number] | undefined {
  const edges = textWarpEdges(frame.preset, u, frame.adjust, frame.band);
  if (!edges) return undefined;
  const height = edges.bottom - edges.top;
  if (!(height > 0)) return undefined;
  const sx = frame.boxWidth / frame.srcWidth;
  const sy = (height * frame.boxHeight) / frame.srcHeight;
  // The slope the baseline runs at here, as page-y over page-x: the shear that
  // leans each glyph along the curve instead of leaving a rising wave as a
  // staircase of upright letters. Read off the curve either side of the glyph,
  // since a preset states its edges and not their derivative.
  const step = 0.004;
  const lo = Math.max(0, u - step);
  const hi = Math.min(1, u + step);
  const at = (q: number): number | undefined => {
    const e = textWarpEdges(frame.preset, q, frame.adjust, frame.band);
    return e ? e.top + v * (e.bottom - e.top) : undefined;
  };
  const before = at(lo);
  const after = at(hi);
  const slope =
    before !== undefined && after !== undefined && hi > lo
      ? ((after - before) * frame.boxHeight) / ((hi - lo) * frame.boxWidth)
      : 0;
  const x0 = frame.boxX + ((glyphX - frame.srcX) / frame.srcWidth) * frame.boxWidth;
  const mid = edges.top + v * height;
  const y0 = frame.boxY + mid * frame.boxHeight - (slope * advance * sx) / 2;
  return [sx, slope * sx, 0, -sy, x0, y0];
}

/**
 * The glyph matrix for a ring: one turn round the ellipse inscribed in the box.
 *
 * The band is a CONSTANT inset from that ellipse, not a scaled copy of it. A
 * scaled copy would be the natural reading — a circular annulus squashed to the
 * box's proportions — but it makes the band four times deeper at the ring's
 * sides than at its top on a box four times wider than tall, and the letters
 * there come out as spikes radiating from the centre. Held at a constant depth
 * the ring's outer edge still touches the box all the way round, which is what
 * both references draw and what a box of capitals measures.
 */
function ringMatrix(
  frame: WarpFrame,
  ring: { readonly clockwise: boolean; readonly headOut: boolean },
  _u: number,
  v: number,
  glyphX: number,
): readonly [number, number, number, number, number, number] | undefined {
  const a = frame.boxWidth / 2;
  const b = frame.boxHeight / 2;
  if (!(a > 0 && b > 0 && frame.srcWidth > 0 && frame.srcHeight > 0)) return undefined;
  // Both rings open at the box's left edge; the turn runs one way or the other
  // from there. The glyph's left edge decides where it starts, so a letter is
  // set from its own corner exactly as a flat one is.
  const uLeft = (glyphX - frame.srcX) / frame.srcWidth;
  const turn = ring.clockwise ? -1 : 1;
  const psi = Math.PI + turn * 2 * Math.PI * uLeft;
  const cos = Math.cos(psi);
  const sin = Math.sin(psi);
  // The tangent the letter is set along, and how fast the ellipse runs there:
  // the letters crowd where the curve is tight and spread where it is flat, so
  // the line's own width still goes exactly once round.
  const rawX = -turn * a * sin;
  const rawY = -turn * b * cos;
  const speed = Math.hypot(rawX, rawY);
  if (!(speed > 0)) return undefined;
  const tx = rawX / speed;
  const ty = rawY / speed;
  // Inward, and then the way the letter's head points: out of the ring for
  // `Inside`, into it for `Outside`, which is why half of either reads upside
  // down.
  const inX = -turn * -ty;
  const inY = -turn * tx;
  const head = ring.headOut ? -1 : 1;
  const depth = (1 - RING_INNER) * b;
  const sT = (2 * Math.PI * speed) / frame.srcWidth;
  const sN = depth / frame.srcHeight;
  // How far in from the outer edge this line's baseline sits.
  const inset = (ring.headOut ? v : 1 - v) * depth;
  return [
    sT * tx,
    sT * ty,
    sN * head * inX,
    sN * head * inY,
    frame.boxX + a + a * cos + inX * inset,
    frame.boxY + b - b * sin + inY * inset,
  ];
}

/**
 * The two edges of a warp at one position across its box.
 *
 * @param preset The `a:prstTxWarp @prst` value.
 * @param u      Position across the box, `0` at its left edge and `1` at its right.
 * @param adj    The `a:avLst` `adj` guide in hundred-thousandths, when the file states one.
 * @param nth    The band of a stack, from the top; the first where it is not said.
 * @returns The top and bottom edges, `0`…`1` down the box, or `undefined` for a
 *          preset this file does not bend (an unknown name, or `textNoShape`).
 */
export function textWarpEdges(
  preset: string,
  u: number,
  adj?: number,
  nth = 0,
): WarpEdges | undefined {
  const env = ENVELOPES.get(preset);
  if (!env) return undefined;
  const a = (adj ?? env.defaultAdj) / 100000;
  return env.at(Math.min(1, Math.max(0, u)), a, nth);
}

/**
 * The band of a warp's stack each line of a text stands in. The lines are dealt
 * out in order and evenly, and those left over go one each to the first bands:
 * Word for Mac sets three lines in two bands as two and one, and four in three
 * as two, one and one (our probe wag).
 *
 * @param preset The `a:prstTxWarp @prst` value.
 * @param lines  How many lines the text has.
 * @returns The band of each line, from the top; all `0` for a warp of one band.
 */
export function textWarpBands(preset: string, lines: number): ReadonlyArray<number> {
  const bands = ENVELOPES.get(preset)?.bands ?? 1;
  const even = Math.floor(lines / bands);
  const over = lines % bands;
  return Array.from({ length: bands }, (_, nth) =>
    Array.from({ length: even + (nth < over ? 1 : 0) }, () => nth),
  ).flat();
}

/**
 * §20.1.9.10 `a:prstTxWarp` — the WordArt curve a body's text is bent through,
 * with the `a:avLst` `adj` guide when it states one. Unread, tdf114848's eight
 * pieces of WordArt were set as eight ordinary paragraphs, each wrapped onto
 * three lines of upright type where both references draw one bent line.
 *
 * @param bodyPr The body's `a:bodyPr`.
 * @returns The preset and its adjustment, or `undefined` when the body states
 *          no warp or states the enumeration's `textNoShape`.
 */
export function textWarp(bodyPr: PoNode): ShapeTextBody['warp'] {
  const node = poChildren(bodyPr).find((c) => poIs(c, 'a:prstTxWarp'));
  const preset = node ? poAttr(node, 'prst') : undefined;
  if (node === undefined || preset === undefined || !isTextWarp(preset)) return undefined;
  const avLst = poChildren(node).find((c) => poIs(c, 'a:avLst'));
  const adj = avLst
    ? poChildren(avLst).find((c) => poIs(c, 'a:gd') && poAttr(c, 'name') === 'adj')
    : undefined;
  const value = adj ? /^val\s+(-?\d+)$/u.exec(poAttr(adj, 'fmla') ?? '')?.[1] : undefined;
  return {
    preset,
    ...(value !== undefined ? { adjust: Number(value) } : {}),
  };
}
