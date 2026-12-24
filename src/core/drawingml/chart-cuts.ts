// What of a chart's series its plot holds, where an author's own ends of an axis
// (§21.2.2.157) leave some of its values out.

import type { CurveArms } from '@/core/drawingml/chart-curves';

type Point = readonly [number, number];
/** Its left side, foot, right side and head. */
export type PlotSquare = readonly [number, number, number, number];

/** What a place may lie off a side and still count as on it. */
const ON_SIDE_PT = 1e-6;
/** How many straight strokes stand for a curve between two points, where it is cut. */
const CURVE_STROKES = 24;

/**
 * What of a line lies inside a box: Excel for Mac runs a radar's line on to a
 * value past the axis' end, and cuts it at the square round the circle.
 */
export function cutToBox(
  points: ReadonlyArray<Point>,
  [x0, y0, x1, y1]: PlotSquare,
): Array<Array<Point>> {
  const runs: Array<Array<Point>> = [];
  for (let i = 1; i < points.length; i++) {
    const [[ax, ay], [bx, by]] = [points[i - 1]!, points[i]!];
    let [from, to] = [0, 1];
    for (const [step, room] of [
      [ax - bx, ax - x0],
      [bx - ax, x1 - ax],
      [ay - by, ay - y0],
      [by - ay, y1 - ay],
    ] as const) {
      if (step === 0 ? room < 0 : false) to = -1;
      else if (step < 0) from = Math.max(from, room / step);
      else if (step > 0) to = Math.min(to, room / step);
    }
    if (from > to) continue;
    const at = (t: number): Point => [ax + (bx - ax) * t, ay + (by - ay) * t];
    const run = runs.at(-1);
    if (from === 0 && run?.at(-1) === points[i - 1]) run!.push(to === 1 ? points[i]! : at(to));
    else runs.push([from === 0 ? points[i - 1]! : at(from), to === 1 ? points[i]! : at(to)]);
  }
  return runs;
}

/** Whether a point stands inside a box or on its sides. */
export const isInBox = ([x, y]: Point, [x0, y0, x1, y1]: PlotSquare): boolean =>
  x >= x0 - ON_SIDE_PT && x <= x1 + ON_SIDE_PT && y >= y0 - ON_SIDE_PT && y <= y1 + ON_SIDE_PT;

/**
 * What of a stretch along an axis of a length the axis holds, its ends in their own order,
 * or undefined where nothing of it does.
 */
export function heldOnAxis(
  from: number,
  to: number,
  length: number,
): readonly [number, number] | undefined {
  const [low, high] = [Math.min(from, to), Math.max(from, to)];
  // One that has no length is held where it stands on an end, any other is not.
  const slack = high - low > ON_SIDE_PT ? -ON_SIDE_PT : ON_SIDE_PT;
  if (high < -slack || low > length + slack) return undefined;
  const held = (at: number): number => Math.min(length, Math.max(0, at));
  return [held(from), held(to)];
}

/** A line of curves as one of straight strokes, near enough to be cut anywhere. */
export function straightened(
  points: ReadonlyArray<Point>,
  curves: ReadonlyArray<CurveArms>,
): ReadonlyArray<Point> {
  const [first, ...others] = points;
  if (!first) return points;
  return [
    first,
    ...others.flatMap((to, i) => {
      const [from, [a, b]] = [points[i]!, curves[i]!];
      return Array.from({ length: CURVE_STROKES }, (_, k): Point => {
        const t = (k + 1) / CURVE_STROKES;
        const u = 1 - t;
        const along = (axis: 0 | 1): number =>
          u ** 3 * from[axis] +
          3 * u * u * t * a[axis] +
          3 * u * t * t * b[axis] +
          t ** 3 * to[axis];
        return [along(0), along(1)];
      });
    }),
  ];
}

/** What of a filled shape lies inside a box: none of it where fewer than three corners are left. */
export function cutShape(
  points: ReadonlyArray<Point>,
  [x0, y0, x1, y1]: PlotSquare,
): ReadonlyArray<Point> {
  const sides: ReadonlyArray<readonly [0 | 1, 1 | -1, number]> = [
    [0, 1, x0],
    [1, 1, y0],
    [0, -1, x1],
    [1, -1, y1],
  ];
  let left = points;
  for (const [axis, way, side] of sides) {
    const past = (p: Point): number => (p[axis] - side) * way;
    left = left.flatMap((to, i) => {
      const from = left.at(i - 1)!;
      const [before, after] = [past(from), past(to)];
      const isCrossed = before < 0 !== after < 0;
      const t = before / (before - after);
      const crossed: ReadonlyArray<Point> = isCrossed
        ? [[from[0] + (to[0] - from[0]) * t, from[1] + (to[1] - from[1]) * t]]
        : [];
      return after < 0 ? crossed : [...crossed, to];
    });
  }
  return left.length < 3 ? [] : left;
}
