// §21.2.2.194 `c:smooth` — the curve a line of a chart takes through its points,
// as cubic Béziers: the way Excel draws it, and the way LibreOffice does.

type Point = readonly [number, number];
/** The two control points of the curve that leads to a point from the one before it. */
export type CurveArms = readonly [Point, Point];

const lerp = ([ax, ay]: Point, [bx, by]: Point, t: number): Point => [
  ax + (bx - ax) * t,
  ay + (by - ay) * t,
];
const farFrom = ([ax, ay]: Point, [bx, by]: Point): number => Math.hypot(bx - ax, by - ay);

/**
 * Excel's curve: at each point it runs the way its neighbours lie from one
 * another, and its arms are a sixth of that way long, or at an end of the line a
 * third of the way to the next point. Where an arm is longer than half the way
 * between its two points, both are cut in the measure that leaves it that half.
 *
 * Read from Excel for Mac's print of our probe ch7a, 22 lines, to 0.004 pt. What it
 * does where both arms are too long none of them shows.
 *
 * @param points Where the points stand, on the page.
 * @returns The arms of the curve to each point after the first.
 */
export function excelCurve(points: ReadonlyArray<Point>): ReadonlyArray<CurveArms> {
  return points.slice(1).map((to, i): CurveArms => {
    const from = points[i]!;
    const [before, after] = [points[i - 1], points[i + 2]];
    const arm = (at: Point, [ax, ay]: Point, [bx, by]: Point): Point => [
      at[0] + (bx - ax) / 6,
      at[1] + (by - ay) / 6,
    ];
    const first = before ? arm(from, before, to) : lerp(from, to, 1 / 3);
    const second = after ? arm(to, after, from) : lerp(to, from, 1 / 3);
    const longest = Math.max(farFrom(from, first), farFrom(to, second));
    const cut = longest === 0 ? 1 : Math.min(1, farFrom(from, to) / 2 / longest);
    return [lerp(from, first, cut), lerp(to, second, cut)];
  });
}

/**
 * LibreOffice's: a natural cubic spline in which every point is one step from the
 * last, however far apart they stand (its print of our smooth-look.xlsx, to 0.05 pt).
 *
 * @param points Where the points stand, on the page.
 * @returns The arms of the curve to each point after the first.
 */
export function naturalSpline(points: ReadonlyArray<Point>): ReadonlyArray<CurveArms> {
  const xs = slopes(points.map(([x]) => x));
  const ys = slopes(points.map(([, y]) => y));
  return points.slice(1).map((to, i): CurveArms => {
    const from = points[i]!;
    return [
      [from[0] + xs[i]! / 3, from[1] + ys[i]! / 3],
      [to[0] - xs[i + 1]! / 3, to[1] - ys[i + 1]! / 3],
    ];
  });
}

/** How steep a natural spline through `values`, one step apart, is at each of them. */
function slopes(values: ReadonlyArray<number>): ReadonlyArray<number> {
  const last = values.length - 1;
  if (last < 1) return values.map(() => 0);
  // The rows of its system, solved from the first down and back up: 2 1 at either
  // end, 1 4 1 between.
  const above: Array<number> = [];
  const right: Array<number> = [];
  for (let i = 0; i <= last; i++) {
    const own = i === 0 || i === last ? 2 : 4;
    const rise = 3 * (values[Math.min(last, i + 1)]! - values[Math.max(0, i - 1)]!);
    const pivot = own - (above[i - 1] ?? 0);
    above.push(1 / pivot);
    right.push((rise - (right[i - 1] ?? 0)) / pivot);
  }
  const out = [...right];
  for (let i = last - 1; i >= 0; i--) out[i] = right[i]! - above[i]! * out[i + 1]!;
  return out;
}
