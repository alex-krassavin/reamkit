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

/** The four sides of a rectangle, from its bottom left corner; of a rounded one, from past it. */
export function rectOutline({
  x,
  y,
  w,
  h,
  cornerPt: r = 0,
}: Pick<ChartRect, 'x' | 'y' | 'w' | 'h' | 'cornerPt'>): VectorPath {
  const b = new PathBuilder().moveTo(x + r, y);
  const turn = (cx: number, cy: number, quarter: number): PathBuilder =>
    b.append(arcToBeziers(cx, cy, r, r, (quarter * Math.PI) / 2, Math.PI / 2));
  b.lineTo(x + w - r, y);
  turn(x + w - r, y + r, 3).lineTo(x + w, y + h - r);
  turn(x + w - r, y + h - r, 0).lineTo(x + r, y + h);
  turn(x + r, y + h - r, 1);
  if (r > 0) b.lineTo(x, y + r);
  return turn(x + r, y + r, 2)
    .close()
    .build();
}

/** An open line through its points, straight from one to the next or along its curves. */
export function polylineOutline({
  points,
  curves,
}: Pick<ChartPolyline, 'points' | 'curves'>): VectorPath {
  if (!curves) return through(new PathBuilder(), points).build();
  const b = new PathBuilder().moveTo(...points[0]!);
  curves.forEach(([[ax, ay], [bx, by]], i) => b.cubicTo(ax, ay, bx, by, ...points[i + 1]!));
  return b.build();
}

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
