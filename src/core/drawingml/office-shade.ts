// The gradient of the formats before DrawingML: MS-ODRAW's shaded fill (.ppt,
// .doc) and VML's `v:fill type="gradient"`, which is the same one written out.
// Both state two colours, an angle and a focus, and leave it to the reader what
// that looks like.
//
// Every rule here is measured in Word for Mac's PDF of two grids of VML boxes
// (probes grd15 and grd15b), and a .doc of the second prints like it. The shapes
// Word wrote twice into fdo65295.docx, as DrawingML and as VML, agree, and the
// pictures PowerPoint saved of the first slides of 41246-2.ppt and 2cade576….ppt
// run the same way, though the older of its versions mixed the light of the two
// colours and not each channel.

import type { GradientStop, ShapeGradient } from '@/core/vector';
import { toSrgb } from '@/core/drawingml/colors';
import { meanOfStops } from '@/core/drawingml/flat-fill';

/** A shaded fill as its file states it. */
export interface OfficeShade {
  /** The first colour, 6-hex: `fillColor`, `@fillcolor`. */
  readonly fromHex: string;
  /** The last colour, 6-hex: `fillBackColor`, `@color2`. */
  readonly toHex: string;
  /** VML's `@colors`: the whole way from the first colour to the last, in place of both. */
  readonly colors?: ReadonlyArray<GradientStop>;
  /** `fillAngle`, `@angle` as stated, sign and all; 0 where nothing is. */
  readonly angleDeg: number;
  /** `fillFocus`, `@focus`: where along the way the last colour stands, -100…100. */
  readonly focusPct: number;
  /** A sweep out of a point of the box, in fractions of it, and not along a line. */
  readonly centre?: { readonly x: number; readonly y: number };
  /** The outlines a sweep out of a point grows in: the box's, or a round shape's own. */
  readonly contour?: 'rect' | 'oval';
  /** The shade turns and mirrors with its shape; else it is held against the page. */
  readonly turnsWithShape: boolean;
}

/** How a shape stands on its page: turned clockwise, after it is mirrored. */
export interface ShapeTurn {
  readonly rotationDeg?: number | undefined;
  readonly flipH?: boolean | undefined;
  readonly flipV?: boolean | undefined;
}

/**
 * The gradient a shaded fill is drawn as.
 *
 * Its angle is counted from downwards, against the clock: 0 runs down the page,
 * 90 to the right, 45 to the lower right. Along it the last colour stands at
 * `focus` and the first at both ends, so that a shade whose focus is 0 begins
 * with its LAST colour, and one of 100, which is what Word writes for a gradient
 * from its first colour to its last, begins with the first. Under a negative
 * focus the first colour stands at `1 + focus` and the last at the ends; under a
 * negative angle the two change places. A sweep out of a point is folded the
 * same way from the point to the box's edge, whatever its angle.
 *
 * A focus other than 0, ±50 and ±100 goes by the standard's words ([MS-ODRAW]
 * §2.3.7.15): Word for Mac draws such a shade in bands that follow neither them
 * nor each other.
 *
 * @param shade The fill as the file states it.
 * @param turn  How the shape stands, for a renderer that turns it fill and all.
 * @returns The gradient, its stops in order; two colours are to be mixed on
 *          Office's curve ({@link drawnGradient}), a list of them evenly.
 */
export function officeGradient(shade: OfficeShade, turn: ShapeTurn = {}): ShapeGradient {
  const way = shade.colors ?? [
    { offset: 0, colorHex: shade.fromHex },
    { offset: 1, colorHex: shade.toHex },
  ];
  const mix = shade.colors ? {} : { mix: 'office' as const };
  if (shade.centre) {
    const { x, y } = shade.centre;
    return {
      kind: 'radial',
      sweep: shade.contour ?? 'rect',
      ...(x !== 0.5 || y !== 0.5 ? { center: { x, y } } : {}),
      ...mix,
      stops: foldedWay(way, shade.focusPct),
    };
  }
  const pageDeg = 90 - shade.angleDeg;
  return {
    kind: 'linear',
    angle: shade.turnsWithShape ? wholeTurn(pageDeg) : angleInShape(pageDeg, turn),
    ...mix,
    stops: foldedWay(shade.angleDeg < 0 ? backwards(way) : way, shade.focusPct),
  };
}

/**
 * The angle to draw a shaded fill at in a shape's own box, so that on the page
 * it runs the way the file says.
 *
 * 41246-2.ppt's frame is four bars stood on end and turned a quarter, each
 * fading along its length, and with the shade turned with them every bar faded
 * across its width instead. A renderer that turns and mirrors the whole shape,
 * fill and all, needs the angle turned back: by the rotation, then through the
 * flips.
 *
 * @param pageDeg The shade's direction on the page, clockwise from left-to-right.
 * @param turn    How the shape stands.
 * @returns The direction in the shape's own box, clockwise from left-to-right,
 *          in [0, 360).
 */
function angleInShape(pageDeg: number, turn: ShapeTurn): number {
  let a = pageDeg - (turn.rotationDeg ?? 0);
  if (turn.flipH === true) a = 180 - a;
  if (turn.flipV === true) a = -a;
  return wholeTurn(a);
}

const wholeTurn = (deg: number): number => ((deg % 360) + 360) % 360;

/** The stops of a way walked from its end. */
const backwards = (way: ReadonlyArray<GradientStop>): Array<GradientStop> =>
  way.map((s) => ({ ...s, offset: 1 - s.offset })).reverse();

/**
 * A way from the first colour to the last laid out along the shade: out to the
 * last colour and back, or for a negative focus in to the first and out again.
 *
 * @param way      The colours from the first (0) to the last (1).
 * @param focusPct Where the last colour stands, -100…100.
 * @returns The stops, one where the two halves meet.
 */
function foldedWay(way: ReadonlyArray<GradientStop>, focusPct: number): Array<GradientStop> {
  const focus = Math.max(-1, Math.min(1, focusPct / 100));
  const at = focus < 0 ? 1 + focus : focus;
  const [out, back] = focus < 0 ? [backwards(way), way] : [way, backwards(way)];
  if (at <= 0) return [...back];
  if (at >= 1) return [...out];
  return [
    ...out.map((s) => ({ ...s, offset: s.offset * at })),
    ...back.slice(1).map((s) => ({ ...s, offset: at + s.offset * (1 - at) })),
  ];
}

/**
 * Whether Office mixes the stops of an `a:gradFill` (§20.1.8.33) on its curve,
 * and not evenly: two of them, at the very ends, or three whose first and last
 * are the same, at the ends as well, wherever the one between them stands.
 * Excel for Mac prints them so (probe grd17: 0 and 99 %, 10 and 100 %, three
 * colours, four and five stops, and one stated twice are all mixed evenly).
 *
 * @param stops The gradient's stops, in order.
 */
export function mixesOnCurve(stops: ReadonlyArray<GradientStop>): boolean {
  const [first, second, third] = stops;
  if (first?.offset !== 0 || !second) return false;
  if (stops.length === 2) return second.offset === 1;
  return (
    stops.length === 3 &&
    third?.offset === 1 &&
    second.offset > 0 &&
    second.offset < 1 &&
    third.colorHex === first.colorHex &&
    third.alpha === first.alpha
  );
}

/**
 * How many straight pieces the curve between two colours is drawn in. In eight
 * no colour between black and white is off by more than a step of 255, but in
 * the first piece, where it is six.
 */
const MIX_PIECES = 8;

/**
 * A gradient as it is drawn, its stops mixed evenly between each other: what a
 * PDF, an SVG and a browser do. Where Office mixes on its curve, more stops
 * follow the curve; a stop's transparency runs evenly all the same.
 *
 * Each channel rises from its lower end to its higher one along the light of a
 * sine: slowly at the high end and fast at the low one, so that halfway from
 * black to white they stand at BC and not at 80. VML's `@method` and MS-ODRAW's
 * `fillShadeType` name other ways to mix, and Word draws this one whatever they
 * say. LibreOffice mixes evenly.
 *
 * @param gradient The gradient, its stops as the file has them.
 * @param evenly   Mixed evenly whatever it says, as LibreOffice does.
 * @returns The gradient to draw, with no `mix`.
 */
export function drawnGradient(gradient: ShapeGradient, evenly = false): ShapeGradient {
  const { mix, ...plain } = gradient;
  if (mix === undefined || evenly) return plain;
  const [first, ...rest] = plain.stops;
  if (!first) return plain;
  let from = first;
  const stops = [first];
  for (const to of rest) {
    stops.push(...curveBetween(from, to));
    from = to;
  }
  return { ...plain, stops };
}

/** The stops after one up to the next, along the curve between their colours. */
function curveBetween(from: GradientStop, to: GradientStop): Array<GradientStop> {
  if (from.colorHex === to.colorHex) return [to];
  const [a, b] = [bytesOf(from.colorHex), bytesOf(to.colorHex)];
  const risen = (t: number): number => toSrgb(Math.sin((t * Math.PI) / 2) ** 2);
  const between = Array.from({ length: MIX_PIECES - 1 }, (_, i) => {
    const t = (i + 1) / MIX_PIECES;
    const channel = (lo: number, hi: number): number =>
      hi >= lo ? lo + (hi - lo) * risen(t) : hi + (lo - hi) * risen(1 - t);
    const alpha = (from.alpha ?? 1) + ((to.alpha ?? 1) - (from.alpha ?? 1)) * t;
    return {
      offset: from.offset + (to.offset - from.offset) * t,
      colorHex: hexOf(a.map((c, k) => channel(c, b[k]!))),
      ...(alpha < 1 ? { alpha } : {}),
    };
  });
  return [...between, to];
}

/**
 * A gradient's stops as an `a:gsLst` states them. Office mixes some lists on
 * its curve ({@link mixesOnCurve}), so one of these that is to be mixed evenly
 * says so with a stop more, halfway to its second; any other is listed as it is
 * drawn.
 *
 * @param gradient The gradient, its stops as the model has them.
 * @returns The stops to write.
 */
export function statedStops(gradient: ShapeGradient): ReadonlyArray<GradientStop> {
  const { stops } = gradient;
  if (mixesOnCurve(stops) === (gradient.mix !== undefined)) return stops;
  if (gradient.mix !== undefined) return drawnGradient(gradient).stops;
  const [first, second, ...rest] = stops;
  if (!first || !second || first.colorHex === second.colorHex) return stops;
  const [a, b] = [bytesOf(first.colorHex), bytesOf(second.colorHex)];
  const alpha = ((first.alpha ?? 1) + (second.alpha ?? 1)) / 2;
  const halfway = {
    offset: (first.offset + second.offset) / 2,
    colorHex: hexOf(a.map((c, k) => (c + b[k]!) / 2)),
    ...(alpha < 1 ? { alpha } : {}),
  };
  return [first, halfway, second, ...rest];
}

/** The mean colour of a gradient as it is drawn, for what wears one colour. */
export const meanOfGradient = (gradient: ShapeGradient): string | undefined =>
  meanOfStops(drawnGradient(gradient).stops.map((s) => ({ at: s.offset, colorHex: s.colorHex })));

const bytesOf = (hex: string): ReadonlyArray<number> =>
  [0, 2, 4].map((i) => Number.parseInt(hex.slice(i, i + 2), 16));

const hexOf = (bytes: ReadonlyArray<number>): string =>
  bytes
    .map((c) =>
      Math.max(0, Math.min(255, Math.round(c)))
        .toString(16)
        .padStart(2, '0'),
    )
    .join('')
    .toUpperCase();

/** What a colour given by another one does to it ({@link changedColor}). */
export type ColorChange =
  | 'darken'
  | 'lighten'
  | 'add'
  | 'subtract'
  | 'reversesubtract'
  | 'blackwhite'
  | 'invert';

/**
 * A colour made from another: [MS-ODRAW] §2.2.2's procedural colours, VML's
 * `fill darken(118)`.
 *
 * @param hex    The colour to change.
 * @param change Darkened or lightened to the value's share of 255, which leaves
 *               it as it is; the grey of that level added, taken away, or the
 *               colour taken away from it; each channel sent to one of its ends,
 *               parted at the value; or the colour's negative.
 * @param value  How much, 0…255.
 * @returns The colour it makes.
 */
export function changedColor(hex: string, change: ColorChange, value: number): string {
  const share = value / 255;
  const by: Readonly<Record<ColorChange, (c: number) => number>> = {
    darken: (c) => c * share,
    lighten: (c) => 255 - (255 - c) * share,
    add: (c) => c + value,
    subtract: (c) => c - value,
    reversesubtract: (c) => value - c,
    blackwhite: (c) => (c < value ? 0 : 255),
    invert: (c) => 255 - c,
  };
  return hexOf(bytesOf(hex).map(by[change]));
}
