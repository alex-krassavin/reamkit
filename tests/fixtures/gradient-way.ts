// Which way a gradient runs on its page, and where its colours stand in its box:
// the two things our probes were read for in Word's and Excel's prints.

import type { ShapeGradient } from '@/core/vector';
import { flipTransform } from '@/core/vector';
import { gradientAxis } from '@/core/drawingml/gradient-axis';
import { buildShapeTransform } from '@/core/drawingml/shape-render';

export interface StandingBox {
  readonly width: number;
  readonly height: number;
  readonly rotationDeg?: number;
  readonly flipH?: boolean;
  readonly flipV?: boolean;
}

/**
 * How a gradient runs in a box that stands on a page.
 *
 * @param gradient The gradient, as a reader gives it.
 * @param box      The box, turned after it is mirrored.
 * @returns Its direction on the page, in degrees clockwise from rightwards, and
 *   how far along its colours the box's four corners are, turned with it but not
 *   mirrored: the top left one, the top right, the bottom right and the bottom
 *   left.
 */
export function gradientWay(
  gradient: ShapeGradient | undefined,
  box: StandingBox,
): { readonly degrees: number; readonly corners: ReadonlyArray<number> } {
  if (gradient?.kind !== 'linear') throw new Error('not a gradient along a line');
  const { width, height, rotationDeg = 0, flipH = false, flipV = false } = box;
  const placed = flipTransform(
    buildShapeTransform(0, 0, width, height, rotationDeg * 60000, flipH, flipV),
    height,
  );
  const { from, to } = gradientAxis(
    gradient,
    { minX: 0, minY: 0, maxX: width, maxY: height },
    placed,
  );
  const [dx, dy] = [to.x - from.x, to.y - from.y];
  const [a, b, c, d] = placed;
  const along = (right: boolean, top: boolean): number => {
    const [x, y] = [right !== flipH ? width : 0, top !== flipV ? height : 0];
    return ((x - from.x) * dx + (y - from.y) * dy) / (dx * dx + dy * dy);
  };
  const round = (v: number): number => Math.round(v * 100) / 100 + 0;
  const degrees = (Math.atan2(b * dx + d * dy, a * dx + c * dy) * 180) / Math.PI;
  return {
    degrees: Math.round(((degrees + 360) % 360) * 10) / 10,
    corners: [along(false, true), along(true, true), along(true, false), along(false, false)].map(
      round,
    ),
  };
}
