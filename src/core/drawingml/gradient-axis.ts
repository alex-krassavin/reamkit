// Where a linear gradient runs in the box it fills. One place says it for every
// renderer: a PDF's shading, an SVG's and a page's gradient, and the dots a
// see-through one is painted as in PDF/A-1.

import type { PathBox, ShapeGradient, VectorPath, VectorShape } from '@/core/vector';

/** The line a gradient runs along, in the shape's own frame: its first stop stands at `from`, its last at `to`. */
export interface GradientAxis {
  readonly from: { readonly x: number; readonly y: number };
  readonly to: { readonly x: number; readonly y: number };
}

/** A matrix that takes a shape's own frame (y up) to its page (y down). */
type Placement = readonly [number, number, number, number, number, number];

/**
 * The box a shape's paths take in their own frame.
 *
 * @param paths The paths.
 * @returns The box, or `undefined` where there is none to lay a gradient in.
 */
export function pathsBox(paths: ReadonlyArray<VectorPath>): PathBox | undefined {
  let [minX, minY, maxX, maxY] = [Infinity, Infinity, -Infinity, -Infinity];
  const add = (x: number, y: number): void => {
    minX = Math.min(minX, x);
    minY = Math.min(minY, y);
    maxX = Math.max(maxX, x);
    maxY = Math.max(maxY, y);
  };
  for (const { segments } of paths) {
    for (const seg of segments) {
      if (seg.op === 'close') continue;
      if (seg.op === 'cubic') {
        add(seg.x1, seg.y1);
        add(seg.x2, seg.y2);
      }
      add(seg.x, seg.y);
    }
  }
  return Number.isFinite(minX) && maxX > minX && maxY > minY
    ? { minX, minY, maxX, maxY }
    : undefined;
}

/**
 * Whether a gradient's stops state a transparency of their own. The fill's one
 * alpha is then only the strongest of them, and does not count beside them.
 */
export const hasFadingStops = (gradient: ShapeGradient | undefined): boolean =>
  gradient?.stops.some((s) => (s.alpha ?? 1) < 1) === true;

/** The box a shape's gradient is laid in, `undefined` where the shape takes no room. */
export function gradientBoxOf(shape: VectorShape): PathBox | undefined {
  return shape.gradientBox ?? pathsBox(shape.paths);
}

/**
 * The line a linear gradient runs along.
 *
 * Its first and last colours stand in two opposite corners of the box, and the
 * colours between them in lines square to the angle. Where the angle is
 * `scaled`, it is that of the box pressed into a square, so that at 45° the
 * middle colour runs through the other two corners, whatever the box measures.
 * One `heldToPage` is laid in the upright box the shape takes on its page, and
 * neither turns nor mirrors with it.
 *
 * Measured in Word and Excel for Mac, which draw the 80 boxes of our probe
 * grd18 alike: wide and tall ones, at 30, 45 and 60 degrees and in every
 * quarter, `scaled` 1, 0 and left out (which is 0), turned and mirrored.
 *
 * @param gradient The gradient.
 * @param box      The box it fills, in the shape's own frame.
 * @param placed   How that frame stands on the page.
 * @returns The line, in the shape's own frame.
 */
export function gradientAxis(
  gradient: Pick<ShapeGradient, 'angle' | 'scaled' | 'heldToPage'>,
  box: PathBox,
  placed: Placement,
): GradientAxis {
  const rad = ((gradient.angle ?? 0) * Math.PI) / 180;
  const [cos, sin] = [Math.cos(rad), Math.sin(rad)];
  // The frame its angle is counted in, y down: the page's, or the shape's own.
  const [xx, xy, yx, yy] = gradient.heldToPage === true ? placed : [1, 0, 0, -1];
  const [width, height] = [box.maxX - box.minX, box.maxY - box.minY];
  const wide = Math.abs(xx) * width + Math.abs(yx) * height;
  const high = Math.abs(xy) * width + Math.abs(yy) * height;
  const [dx, dy] = gradient.scaled === true ? [cos / wide, sin / high] : [cos, sin];
  // From corner to corner it goes from 0 to 1.
  const reach = Math.abs(dx) * wide + Math.abs(dy) * high;
  const rise = { x: (xx * dx + xy * dy) / reach, y: (yx * dx + yy * dy) / reach };
  const half = 0.5 / (rise.x ** 2 + rise.y ** 2);
  const [cx, cy] = [(box.minX + box.maxX) / 2, (box.minY + box.maxY) / 2];
  return {
    from: { x: cx - rise.x * half, y: cy - rise.y * half },
    to: { x: cx + rise.x * half, y: cy + rise.y * half },
  };
}
