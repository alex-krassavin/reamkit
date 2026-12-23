// The pieces of a chart's scene as outlines, for whoever paints one: the page
// layout, and HTML, for the shadows a piece casts.

import type {
  ChartPolygon,
  ChartPolyline,
  ChartRect,
  ChartWedge,
} from '@/core/drawingml/chart-geometry';
import type { VectorPath } from '@/core/vector';
import { arcPoint, arcToBeziers } from '@/core/arc-to-bezier';
import { PathBuilder } from '@/core/vector';

type Points = ChartPolyline['points'];

/** The four sides of a rectangle, from its bottom left corner. */
export const rectOutline = ({ x, y, w, h }: Pick<ChartRect, 'x' | 'y' | 'w' | 'h'>): VectorPath =>
  new PathBuilder()
    .moveTo(x, y)
    .lineTo(x + w, y)
    .lineTo(x + w, y + h)
    .lineTo(x, y + h)
    .close()
    .build();

/** An open line through its points. */
export const polylineOutline = ({ points }: Pick<ChartPolyline, 'points'>): VectorPath =>
  through(new PathBuilder(), points).build();

/** Each ring of a polygon, closed. */
export function polygonOutline({
  points,
  others = [],
}: Pick<ChartPolygon, 'points' | 'others'>): VectorPath {
  const b = new PathBuilder();
  for (const ring of [points, ...others]) through(b, ring).close();
  return b.build();
}

/** A slice from the centre round and back; a whole disc is its rim alone, where a rule out from its centre would show. */
export function wedgeOutline({
  cx,
  cy,
  r,
  startRad,
  sweepRad,
}: Pick<ChartWedge, 'cx' | 'cy' | 'r' | 'startRad' | 'sweepRad'>): VectorPath {
  const [x, y] = arcPoint(cx, cy, r, r, startRad);
  const b = new PathBuilder();
  if (Math.abs(sweepRad) >= 2 * Math.PI) b.moveTo(x, y);
  else b.moveTo(cx, cy).lineTo(x, y);
  return b
    .append(arcToBeziers(cx, cy, r, r, startRad, sweepRad))
    .close()
    .build();
}

function through(b: PathBuilder, points: Points): PathBuilder {
  points.forEach(([x, y], i) => (i === 0 ? b.moveTo(x, y) : b.lineTo(x, y)));
  return b;
}
