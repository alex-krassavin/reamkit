// §20.1.8.46 `a:path path="circle"` — the circles a gradient grows in.

import type { PathBox, ShapeGradient } from '@/core/vector';

/** The circles of a sweep, in a frame whose y runs up. */
export interface SweepCircles {
  /** Where it starts: a circle of no size. */
  readonly focus: { readonly x: number; readonly y: number };
  /** Where it has come to its last colour. */
  readonly outer: { readonly x: number; readonly y: number; readonly r: number };
}

/**
 * How far past its focus the outer circle reaches where that lies as far out as the corners:
 * Excel for Mac's print of our probe dml1 has a circle of 1.0235 half diagonals.
 */
const PAST_FOCUS = 1.0235;

const clampUnit = (share: number): number => Math.max(0, Math.min(1, share));

/**
 * The circles a sweep runs through. In Office they grow from the focus the file names (its
 * `a:fillToRect`) into one through the corners of the box the gradient is laid in, whose middle
 * is that box's: a sweep out of a corner has its last colour in the corner across. The box is
 * the shape's, or the one `a:tileRect` makes of it. In LibreOffice they all have the focus in
 * the middle, which it moves into the shape's box, and there is no other box.
 *
 * @param gradient A radial gradient.
 * @param box      The box it is laid in, y up.
 * @returns The first circle and the last.
 */
export function sweepCircles(
  { center = { x: 0.5, y: 0.5 }, tile, aboutFocus }: ShapeGradient,
  { minX, minY, maxX, maxY }: PathBox,
): SweepCircles {
  const [width, height] = [maxX - minX, maxY - minY];
  // The focus is in shares of the box and counts down from its top.
  const at = (x: number, y: number): SweepCircles['focus'] => ({
    x: minX + x * width,
    y: maxY - y * height,
  });
  if (aboutFocus) {
    const focus = at(clampUnit(center.x), clampUnit(center.y));
    return { focus, outer: { ...focus, r: Math.hypot(width, height) / 2 } };
  }
  const focus = at(center.x, center.y);
  const { left, top, right, bottom } = tile ?? { left: 0, top: 0, right: 0, bottom: 0 };
  const middle = at((left + 1 - right) / 2, (top + 1 - bottom) / 2);
  const half = Math.hypot(width * (1 - left - right), height * (1 - top - bottom)) / 2;
  const out = Math.hypot(focus.x - middle.x, focus.y - middle.y);
  return { focus, outer: { ...middle, r: Math.max(half, PAST_FOCUS * out) } };
}

/**
 * How far along a sweep a point is: 0 at its focus, 1 on its last circle, more outside of it.
 *
 * @param circles The sweep's circles, the focus inside the last of them.
 * @returns The place of a point of their frame.
 */
export function placeInSweep({ focus, outer }: SweepCircles): (x: number, y: number) => number {
  // The circle at `t` is about focus + t · d and t · r wide; the point is on the one it solves.
  const [dx, dy] = [outer.x - focus.x, outer.y - focus.y];
  const a = dx * dx + dy * dy - outer.r * outer.r;
  return (x, y) => {
    const [px, py] = [x - focus.x, y - focus.y];
    const b = px * dx + py * dy;
    return a < 0 ? (b - Math.sqrt(b * b - a * (px * px + py * py))) / a : 0;
  };
}
