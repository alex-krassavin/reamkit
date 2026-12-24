// A chart's scene at the scale its sheet is printed at.

import type { Chart, ShapeFill, ShapeShadow } from '@/core/document-model';
import type { CurveArms } from '@/core/drawingml/chart-curves';
import type {
  ChartLabel,
  ChartPolygon,
  ChartPolyline,
  ChartRect,
  ChartScene,
  ChartWedge,
  ScenePieces,
} from '@/core/drawingml/chart-geometry';

type Points = ChartPolyline['points'];

/**
 * All a chart draws, smaller or larger: where each piece stands and how large it
 * is, how thick its rules are, how far its shadows fall, and how high its words.
 *
 * @param scene The chart, laid out at its own size.
 * @param k     The scale, 1 the same.
 * @returns The scene at it.
 */
export function sceneAtScale(scene: ChartScene, k: number): ChartScene {
  if (k === 1) return scene;
  // A rule whose width nobody states is a point wide wherever it is painted.
  const rule = (strokeHex: string | undefined, widthPt: number | undefined): number | undefined =>
    strokeHex ? (widthPt ?? 1) * k : undefined;
  const points = (at: Points): Points => at.map(([x, y]) => [x * k, y * k] as const);
  const looks = (part: { readonly fill?: ShapeFill; readonly shadow?: ShapeShadow }) => ({
    ...(part.fill ? { fill: fillAtScale(part.fill, k) } : {}),
    ...(part.shadow ? { shadow: shadowAtScale(part.shadow, k) } : {}),
  });
  const rect = (r: ChartRect): ChartRect => {
    const strokeWidthPt = rule(r.strokeHex, r.strokeWidthPt);
    return {
      ...r,
      ...looks(r),
      x: r.x * k,
      y: r.y * k,
      w: r.w * k,
      h: r.h * k,
      ...(strokeWidthPt === undefined ? {} : { strokeWidthPt }),
      ...(r.cornerPt === undefined ? {} : { cornerPt: r.cornerPt * k }),
    };
  };
  const line = (p: ChartPolyline): ChartPolyline => ({
    ...p,
    ...looks(p),
    points: points(p.points),
    ...(p.curves ? { curves: p.curves.map(([a, b]) => points([a, b]) as CurveArms) } : {}),
    widthPt: p.widthPt * k,
  });
  const polygon = (p: ChartPolygon): ChartPolygon => {
    const widthPt = rule(p.strokeHex, p.widthPt);
    return {
      ...p,
      ...looks(p),
      points: points(p.points),
      ...(widthPt === undefined ? {} : { widthPt }),
    };
  };
  const wedge = (w: ChartWedge): ChartWedge => {
    const strokeWidthPt = rule(w.strokeHex, w.strokeWidthPt);
    return {
      ...w,
      ...looks(w),
      cx: w.cx * k,
      cy: w.cy * k,
      r: w.r * k,
      ...(w.innerR === undefined ? {} : { innerR: w.innerR * k }),
      ...(strokeWidthPt === undefined ? {} : { strokeWidthPt }),
    };
  };
  const pieces = <TPieces extends ScenePieces>(own: TPieces): TPieces => ({
    ...own,
    rects: own.rects.map(rect),
    polylines: own.polylines.map(line),
    wedges: own.wedges.map(wedge),
    ...(own.polygons ? { polygons: own.polygons.map(polygon) } : {}),
    ...(own.marks ? { marks: own.marks.map(polygon) } : {}),
  });
  const label = (l: ChartLabel): ChartLabel => ({
    ...l,
    x: l.x * k,
    y: l.y * k,
    sizePt: l.sizePt * k,
    ...(l.ground ? { ground: pieces(l.ground) } : {}),
  });
  return {
    ...pieces(scene),
    ...(scene.over ? { over: scene.over.map(pieces) } : {}),
    labels: scene.labels.map(label),
    ...(scene.background ? { background: rect(scene.background) } : {}),
    ...(scene.plotBackground ? { plotBackground: rect(scene.plotBackground) } : {}),
    ...(scene.walls ? { walls: scene.walls.map(polygon) } : {}),
    ...(scene.gridlines ? { gridlines: scene.gridlines.map(line) } : {}),
  };
}

/** A picture that repeats does so at the scale; any other fill goes by the box it fills. */
function fillAtScale(fill: ShapeFill, k: number): ShapeFill {
  if (!fill.tiled) return fill;
  const { tileSizePt: size, tileScale: { sx, sy } = { sx: 1, sy: 1 } } = fill;
  return {
    ...fill,
    tileScale: { sx: sx * k, sy: sy * k },
    ...(size ? { tileSizePt: { widthPt: size.widthPt * k, heightPt: size.heightPt * k } } : {}),
  };
}

const shadowAtScale = (shadow: ShapeShadow, k: number): ShapeShadow => ({
  ...shadow,
  dxPt: shadow.dxPt * k,
  dyPt: shadow.dyPt * k,
  blurPt: shadow.blurPt * k,
});

/** The fields of a chart that hold a length on the page, whatever part holds them. */
const LENGTHS: ReadonlySet<string> = new Set([
  'sizePt',
  'widthPt',
  'frameLineWidthPt',
  'autoLinePt',
  'autoSeriesLinePt',
  'dxPt',
  'dyPt',
  'blurPt',
]);

/**
 * A chart whose text, rules, markers and shadows are at a scale: what a file is to
 * say that has no scale of its own to draw a chart at, as a `.docx` made from a
 * sheet that is fitted to its pages.
 *
 * @param chart The chart.
 * @param k     The scale, 1 the same.
 * @returns The chart with every length in points at it; its data and places as they were.
 */
export function chartAtScale(chart: Chart, k: number): Chart {
  if (k === 1) return chart;
  const at = (value: unknown, key = ''): unknown => {
    if (typeof value === 'number') return LENGTHS.has(key) ? value * k : value;
    if (Array.isArray(value)) return value.map((item) => at(item));
    if (typeof value !== 'object' || value === null || ArrayBuffer.isView(value)) return value;
    return Object.fromEntries(Object.entries(value).map(([name, v]) => [name, at(v, name)]));
  };
  // The walk keeps every field, so what comes out has the type of what went in.
  return at(chart) as Chart;
}
