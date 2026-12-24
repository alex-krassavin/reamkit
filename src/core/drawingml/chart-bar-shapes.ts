// The bars of a 3-D chart that are no boxes (§21.2.2.177 `c:shape`): cylinders, cones
// and pyramids, whole or cut off. Each is seen the way the chart's box is: square on,
// what lies behind shifted by the box's depth. The shades are off Excel for Mac 16.118's
// print of our probe ch7b.

import type { ChartBarShape } from '@/core/document-model';

type Point = readonly [number, number];

/** One bar as it is seen: the box it would be, and how wide it is at its two ends. */
export interface BarSolid {
  /** The front of the box: its corner and sizes, y up. */
  readonly front: {
    readonly x: number;
    readonly y: number;
    readonly w: number;
    readonly h: number;
  };
  /** Whether it lies along x. */
  readonly lying: boolean;
  /** How far the box's back stands from its front on the page. */
  readonly back: { readonly dx: number; readonly dy: number };
  /** …and in the room the bars stand in, in points. */
  readonly deepPt: number;
  readonly round: boolean;
  /** How wide it is, of the box's width, at its left or lower end and at the other. */
  readonly ends: readonly [number, number];
}

/** A piece of a bar's surface. */
export interface BarFace {
  readonly points: ReadonlyArray<Point>;
  /** Its share of the bar's own brightness; absent, it is an outline and nothing more. */
  readonly share?: number;
  /** Whether it is one of the outlines a rule round the bar follows. */
  readonly edge?: true;
}

/** Whether a shape stands on a round base. */
export const isRound = (shape: ChartBarShape): boolean =>
  shape === 'cylinder' || shape === 'cone' || shape === 'coneToMax';

/**
 * How wide a bar is at a value, of its base: a cone or a pyramid runs to a point at
 * its own value, or its stack's, and one `ToMax` at the greatest of the chart.
 */
export function widthAt(shape: ChartBarShape, at: number, own: number, most: number): number {
  if (shape === 'box' || shape === 'cylinder') return 1;
  const tip = Math.abs(shape === 'coneToMax' || shape === 'pyramidToMax' ? most : own);
  return tip > 0 ? Math.min(1, Math.max(0, 1 - Math.abs(at) / tip)) : 1;
}

/** The surfaces of a bar a viewer sees, those behind first. */
export const facesOf = (solid: BarSolid): Array<BarFace> =>
  solid.round ? roundFaces(solid) : flatFaces(solid);

// How bright a side is that is turned from the light, of its front.
const TOP = 0.76;
const RIGHT = 0.635;
const UNLIT = 0.4;

/** What of a cap is seen, at which end, and how bright. */
function capOf({ lying, back }: BarSolid): { readonly end: 0 | 1; readonly share: number } {
  const beyond = lying ? back.dx : back.dy;
  return beyond > 0 ? { end: 1, share: lying ? RIGHT : TOP } : { end: 0, share: UNLIT };
}

/**
 * How far a side leans back, as the tangent of its angle. A front that leans back
 * catches more light: a pyramid's by {@link LEANING_LIGHT} of it, one that lies none.
 */
function leanOf({ front, lying, deepPt, ends }: BarSolid): number {
  const length = lying ? front.w : front.h;
  return lying || length <= 0 ? 0 : ((ends[0] - ends[1]) * deepPt) / 2 / length;
}
const LEANING_LIGHT = 0.45;

/** A place on the page `along` the bar (0 to 1), and as far `across` and `behind` as a share of the box's halves. */
function placeOf(solid: BarSolid): (end: 0 | 1, across: number, behind: number) => Point {
  const { front, lying, back, ends } = solid;
  const { x, y, w, h } = front;
  const half = (lying ? h : w) / 2;
  const mid = [x + (lying ? 0 : half) + back.dx / 2, y + (lying ? half : 0) + back.dy / 2] as const;
  return (end, across, behind) => {
    const wide = ends[end];
    const along = end === 1 ? (lying ? w : h) : 0;
    const side = across * half * wide;
    return [
      mid[0] + (lying ? along : side) + (behind * wide * back.dx) / 2,
      mid[1] + (lying ? side : along) + (behind * wide * back.dy) / 2,
    ];
  };
}

/** A box, a pyramid, or one cut off: of its sides those turned to the viewer, and its cap. */
function flatFaces(solid: BarSolid): Array<BarFace> {
  const { front, lying, back, deepPt, ends } = solid;
  const at = placeOf(solid);
  const length = lying ? front.w : front.h;
  const halfAcross = (lying ? front.h : front.w) / 2;
  const deep = deepPt || 1;
  const [toAcross, toAlong] = lying ? [back.dy, back.dx] : [back.dx, back.dy];
  const narrows = ends[0] - ends[1];
  // A side is seen where its normal, which leans along the bar as the bar narrows, has a part towards the viewer.
  const isSeen = (outwards: number, half: number): boolean =>
    outwards * length + (half * narrows * toAlong) / deep > 1e-9;
  const side = (a: Point, b: Point, share: number): BarFace => ({
    points: [at(0, a[0], a[1]), at(0, b[0], b[1]), at(1, b[0], b[1]), at(1, a[0], a[1])],
    share,
    edge: true,
  });
  const cap = capOf(solid);
  const faces: Array<BarFace> = [];
  if (isSeen(-1, deep / 2)) faces.push(side([1, 1], [-1, 1], lying ? RIGHT : TOP));
  if (isSeen(-toAcross / deep, halfAcross)) faces.push(side([-1, 1], [-1, -1], UNLIT));
  if (isSeen(toAcross / deep, halfAcross)) {
    faces.push(side([1, -1], [1, 1], lying ? TOP : RIGHT));
  }
  if (isSeen(1, deep / 2)) faces.push(side([-1, -1], [1, -1], 1 + LEANING_LIGHT * leanOf(solid)));
  if (toAlong !== 0 && ends[cap.end] > 0) {
    const { end } = cap;
    const corners = [at(end, -1, -1), at(end, 1, -1), at(end, 1, 1), at(end, -1, 1)];
    faces.push({ points: corners, share: cap.share, edge: true });
  }
  return faces;
}

/**
 * How bright a round bar is across what is seen of it, 0 to 1 from its left or its
 * foot: brightest at `at`, and less by `falls` times the square of the way from there.
 */
const LIGHT = {
  upright: { peak: 1.06, at: 0.5, falls: 1.6 },
  lying: { peak: 1.12, at: 0.65, falls: 1.09 },
} as const;
/** How much more of the light a cone catches, for each part of the way it leans back. */
const CONE_LIGHT = 2.44;
/** In how many steps the light falls. */
const SHADES = 8;
/** Straight pieces a whole outline is drawn in. */
const PIECES = 32;

/** A cylinder, a cone, or one cut off: strips along it, the brighter over the darker, and its cap. */
function roundFaces(solid: BarSolid): Array<BarFace> {
  const { front, lying, back, ends } = solid;
  const at = placeOf(solid);
  const half = (lying ? front.h : front.w) / 2;
  // The round end is seen as an ellipse; `turn` is where on it lies its farthest to the right, or up.
  const turn = Math.atan2((lying ? back.dy : back.dx) / 2, half);
  const round = (end: 0 | 1, angle: number): Point => at(end, Math.cos(angle), Math.sin(angle));
  const whole = (end: 0 | 1): Array<Point> =>
    Array.from({ length: PIECES }, (_, i) => round(end, (2 * Math.PI * i) / PIECES));
  // The near half of it, by how far across what is seen.
  const near = (end: 0 | 1, from: number, to: number): Array<Point> => {
    if (ends[end] === 0) return [round(end, 0)];
    const angleAt = (share: number): number => turn - Math.acos(2 * share - 1);
    const [a, b] = [angleAt(from), angleAt(to)];
    const pieces = Math.max(1, Math.ceil(((b - a) / (2 * Math.PI)) * PIECES));
    return Array.from({ length: pieces + 1 }, (_, i) => round(end, a + ((b - a) * i) / pieces));
  };
  const { peak, at: middle, falls } = lying ? LIGHT.lying : LIGHT.upright;
  const least = peak - falls * Math.max(middle, 1 - middle) ** 2;
  const raise = 1 + CONE_LIGHT * leanOf(solid);
  const shareOf = (light: number): number => Math.max(0, least + (light - least) * raise);
  const outline = hullOf([...whole(0), ...whole(1)]);
  const step = (peak - least) / SHADES;
  const faces: Array<BarFace> = [{ points: outline, share: shareOf(least + step / 2) }];
  for (let i = 1; i < SHADES; i++) {
    const reach = Math.sqrt((peak - (least + i * step)) / falls);
    const [from, to] = [Math.max(0, middle - reach), Math.min(1, middle + reach)];
    faces.push({
      points: [...near(0, from, to), ...near(1, from, to).reverse()],
      share: shareOf(least + (i + 0.5) * step),
    });
  }
  const { end, share } = capOf(solid);
  if ((lying ? back.dx : back.dy) !== 0 && ends[end] > 0) {
    faces.push({ points: whole(end), share, edge: true });
  }
  faces.push({ points: outline, edge: true });
  return faces;
}

/** The least outline without a dent round all of `points`. */
export function hullOf(points: ReadonlyArray<Point>): Array<Point> {
  const sorted = [...points].sort((a, b) => a[0] - b[0] || a[1] - b[1]);
  const turnsLeft = (a: Point, b: Point, c: Point): boolean =>
    (b[0] - a[0]) * (c[1] - a[1]) - (b[1] - a[1]) * (c[0] - a[0]) > 1e-12;
  const chain = (run: ReadonlyArray<Point>): Array<Point> => {
    const out: Array<Point> = [];
    for (const p of run) {
      while (out.length > 1 && !turnsLeft(out.at(-2)!, out.at(-1)!, p)) out.pop();
      out.push(p);
    }
    return out.slice(0, -1);
  };
  return [...chain(sorted), ...chain(sorted.reverse())];
}
