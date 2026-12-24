// Pure chart geometry: a Chart + box (w×h points) → a ChartScene of rectangles,
// polylines, wedges and labels in a LOCAL y-up frame (origin bottom-left). No
// PDF or font dependency — text widths come through an injected measure fn, so
// this module is unit-testable in isolation. The renderer converts the scene
// to draw commands (rects/polylines/wedges via the vector layer, labels via the
// text pass).

import type {
  Chart,
  ChartAxisMarks,
  ChartBarShape,
  ChartBox,
  ChartDataLabels,
  ChartLabelField,
  ChartLabelPosition,
  ChartLineGroup,
  ChartLineStyle,
  ChartMarker,
  ChartMarkerSymbol,
  ChartOfPie,
  ChartPlacement,
  ChartSeries,
  ChartSeriesAxis,
  ChartSurface,
  ChartTextStyle,
  ChartTextStyles,
  ChartTickMark,
  ChartTrendline,
  ChartType,
  ChartView3D,
  ShapeDash,
  ShapeFill,
  ShapeShadow,
} from '@/core/document-model';

import type { FittedNames, NameStep } from '@/core/drawingml/chart-axis-labels';
import type { BarSolid } from '@/core/drawingml/chart-bar-shapes';
import type { BoxShape, PlotRoom, SeenBox } from '@/core/drawingml/chart-box';
import type { LabelKeyRoom } from '@/core/drawingml/chart-label-keys';
import type { InsideSpot } from '@/core/drawingml/chart-pie-labels';
import type { BoxPoint, SolidBar, SolidFace, SolidSight } from '@/core/drawingml/chart-solids';
import type { PlacedBox } from '@/core/drawingml/chart-placement';
import type { SheetPoint } from '@/core/drawingml/chart-surface';
import type { CurveArms } from '@/core/drawingml/chart-curves';
import type { PlotSquare } from '@/core/drawingml/chart-cuts';
import type {
  DataTableAsk,
  DataTablePlace,
  DataTableRoom,
  DataTableRow,
} from '@/core/drawingml/chart-data-table';
import type {
  AxisData,
  DrawnTrend,
  ErrorSpan,
  PlotGroup,
  StoodSeries,
} from '@/core/drawingml/chart-groups';
import type { EquationPiece } from '@/core/drawingml/chart-trends';
import { cutShape, cutToBox, heldOnAxis, isInBox, straightened } from '@/core/drawingml/chart-cuts';
import { applyColorMods } from '@/core/drawingml/colors';
import {
  AXIS_TITLE_MARGIN_PT,
  LABEL_MARGIN_PT,
  PLOT_MARGIN_PT,
  TITLE_END_PT,
  TITLE_PAD_PT,
  baselineOffset,
  cutToLines,
  faceLine,
  fitAxisNames,
  lineAscent,
  lineDepth,
  lineHeight,
  placeName,
  roomForNames,
  sideDrop,
  sideGap,
  sideMargin,
  titleLine,
  wrapAtSpaces,
  wrapWithin,
} from '@/core/drawingml/chart-axis-labels';
import { excelCurve, naturalSpline } from '@/core/drawingml/chart-curves';
import {
  baselineIn,
  dataTableRoom,
  dataTableRules,
  nameRoom,
  tableStroke,
} from '@/core/drawingml/chart-data-table';
import { dateScale } from '@/core/drawingml/chart-date-axis';
import { shadedFill, withFill } from '@/core/drawingml/chart-fill';
import { withShadow } from '@/core/drawingml/chart-effects';
import {
  axisData,
  catCount,
  drawnTrends,
  errorSpansOf,
  extentOf,
  listedOrder,
  placesAhead,
  plotGroups,
  plottedValues,
  pointPlots,
  runsBackIn,
  sharesItsPlot,
  spansAlong,
  stoodSeries,
  xOf,
} from '@/core/drawingml/chart-groups';
import { facesOf, hullOf, isRound, widthAt } from '@/core/drawingml/chart-bar-shapes';
import {
  boundsOf,
  boxInRoom,
  boxShape,
  depthDrawn,
  lightOn,
  outlineOf,
  sinesOf,
  standsBehind,
} from '@/core/drawingml/chart-box';
import {
  LABEL_INSET_PT,
  insideEnd,
  insideSlice,
  labelledSide,
  outsideOffset,
  placeRound,
  widestLabelLine,
} from '@/core/drawingml/chart-pie-labels';
import {
  LABEL_BOX_PT,
  LABEL_GAP_PT,
  UNMARKED_PT,
  labelRows,
} from '@/core/drawingml/chart-label-box';
import { labelKeyRoom } from '@/core/drawingml/chart-label-keys';
import { moveOf, titleTurn } from '@/core/drawingml/chart-placement';
import {
  FACES,
  barsBackToFront,
  facesOfBar,
  facesOfRibbon,
  facesOfSlabs,
} from '@/core/drawingml/chart-solids';
import { backToFront, cutByBand, meshLines, sheetCells } from '@/core/drawingml/chart-surface';
import {
  equationNumber,
  equationOf,
  plainEquationOf,
  trendName,
} from '@/core/drawingml/chart-trends';
import { applyNumberFormat, generalRenderings, generalToWidth } from '@/core/number-format';

/**
 * An axis-aligned rectangle in the scene's local y-up frame: bars, scatter
 * point markers, legend swatches. Position is the bottom-left corner.
 */
export interface ChartRect {
  readonly x: number;
  readonly y: number;
  readonly w: number;
  readonly h: number;
  readonly fillHex?: string;
  /** What fills it where that is more than one opaque colour, which `fillHex` then stands in for. */
  readonly fill?: ShapeFill;
  /** The shadow it casts. */
  readonly shadow?: ShapeShadow;
  readonly strokeHex?: string;
  readonly strokeWidthPt?: number;
  /** §20.1.10.49 — the outline's preset dash, when it names one. */
  readonly strokeDash?: ShapeDash;
  /** The radius of its corners, where they are rounded. */
  readonly cornerPt?: number;
}
/** An open stroked polyline: line-chart series, gridlines and axis lines. */
export interface ChartPolyline {
  readonly points: ReadonlyArray<readonly [number, number]>;
  /** The arms of the curve to each point after the first; absent, they are joined by straight lines. */
  readonly curves?: ReadonlyArray<CurveArms>;
  readonly strokeHex: string;
  readonly widthPt: number;
  /** §20.1.10.49 — the line's preset dash, when it names one. */
  readonly strokeDash?: ShapeDash;
  /** The shadow it casts. */
  readonly shadow?: ShapeShadow;
}
/**
 * A closed polygon: area-chart bands, the faces of 3-D bars, a 3-D chart's
 * walls. Drawn before rectangles, strokes and labels; one without a fill is
 * its outline alone.
 */
export interface ChartPolygon {
  readonly points: ReadonlyArray<readonly [number, number]>;
  readonly fillHex?: string;
  /** As a {@link ChartRect}'s. */
  readonly fill?: ShapeFill;
  readonly shadow?: ShapeShadow;
  readonly strokeHex?: string;
  readonly widthPt?: number;
  /** §20.1.10.49 — the rule's preset dash, when it names one. */
  readonly strokeDash?: ShapeDash;
  /** How its rule turns a corner; absent, to a point. */
  readonly join?: 'round';
}
/**
 * A circular sector (pie/doughnut slice), centred at `(cx, cy)` with radius `r`.
 * `startRad`/`sweepRad` are radians in the y-up frame; sweeps are negative for
 * Excel's clockwise winding.
 */
export interface ChartWedge {
  readonly cx: number;
  readonly cy: number;
  readonly r: number;
  /** A ring's is open within this radius; absent, it runs to the centre. */
  readonly innerR?: number;
  readonly startRad: number;
  readonly sweepRad: number;
  readonly fillHex?: string;
  /** As a {@link ChartRect}'s. */
  readonly fill?: ShapeFill;
  readonly shadow?: ShapeShadow;
  readonly strokeHex?: string;
  /** The outline's width; absent, 1 pt. */
  readonly strokeWidthPt?: number;
  /** It runs past the chart's frame, which shows nothing of it there. */
  readonly cut?: boolean;
}
/** How a {@link ChartLabel} sits horizontally relative to its anchor point. */
export type LabelAlign = 'left' | 'center' | 'right';
/** A text label (title, axis tick, category, data value, legend entry). */
export interface ChartLabel extends ChartFont {
  readonly text: string;
  /** Anchor point; `align` says how text sits relative to it. */
  readonly x: number;
  /** Text baseline. */
  readonly y: number;
  readonly sizePt: number;
  readonly colorHex: string;
  readonly align: LabelAlign;
  /**
   * §21.2.2.216 `c:title/c:txPr/a:bodyPr@rot` — a value-axis title reads
   * bottom-to-top (`rot="-5400000"`, the default every reader applies). Degrees
   * counter-clockwise about the anchor; `align` then runs along the ROTATED
   * reading direction.
   */
  readonly rotationDeg?: number;
  /**
   * What lies under it and over the plot and its data: the box a title stands
   * in; and, with a legend's first name, the legend's box and its keys, where it
   * has a box or lies over the plot.
   */
  readonly ground?: ChartGround;
  /** It goes on with the line of the label before it: an exponent, or what stands after one. */
  readonly goesOn?: true;
}
/** Pieces of a chart that are drawn together, in this order: as a {@link ChartScene}'s. */
export interface ChartGround {
  readonly polygons: ReadonlyArray<ChartPolygon>;
  readonly rects: ReadonlyArray<ChartRect>;
  readonly polylines: ReadonlyArray<ChartPolyline>;
  readonly marks: ReadonlyArray<ChartPolygon>;
  readonly wedges: ReadonlyArray<ChartWedge>;
}
/** What of a {@link ChartScene} or a {@link ChartGround} is drawn piece by piece, in one order for both. */
export type ScenePieces = Pick<ChartScene, 'polygons' | 'rects' | 'polylines' | 'marks' | 'wedges'>;
/**
 * The fully laid-out chart: rectangles, polylines, wedges and labels (plus
 * optional filled polygons) in a local y-up frame, origin bottom-left. The
 * renderer maps these to draw commands — rects/polylines/wedges/polygons via the
 * vector layer, labels via the text pass.
 */
export interface ChartScene {
  readonly rects: ReadonlyArray<ChartRect>;
  readonly polylines: ReadonlyArray<ChartPolyline>;
  readonly wedges: ReadonlyArray<ChartWedge>;
  readonly labels: ReadonlyArray<ChartLabel>;
  readonly polygons?: ReadonlyArray<ChartPolygon>;
  /** §21.2.2.106 the points' markers but the round ones, drawn over the lines. */
  readonly marks?: ReadonlyArray<ChartPolygon>;
  /** §21.2.2.198 chart-space fill + outline: drawn under everything else. */
  readonly background?: ChartRect;
  /**
   * §21.2.2.145 the PLOT rectangle's own fill + outline, drawn over the chart
   * frame and under the gridlines.
   */
  readonly plotBackground?: ChartRect;
  /**
   * §21.2.2.69/§21.2.2.11/§21.2.2.191 — a 3-D chart's floor and walls, drawn
   * over the plot's own fill and under its gridlines.
   */
  readonly walls?: ReadonlyArray<ChartPolygon>;
  /** What is painted over all of these, one after another: up and down bars, and the lines over them. */
  readonly over?: ReadonlyArray<ScenePieces>;
  /**
   * Major gridlines, drawn UNDER the plotted data. Kept apart from the other
   * polylines because z-order is the whole point: gridlines over the bars strip
   * every one of them with the axis's own ruling, which is not what any
   * spreadsheet draws.
   */
  readonly gridlines?: ReadonlyArray<ChartPolyline>;
}

/**
 * The face a chart's text is set in beyond its size: the family the chart
 * names (absent — the document's own), its weight and slant, and what it says
 * of its East Asian letters.
 */
export interface ChartFont {
  readonly family?: string;
  readonly eastAsia?: string;
  readonly eastAsianLang?: string;
  readonly bold?: boolean;
  readonly italic?: boolean;
}

/**
 * Injected text-width measurer: the rendered advance width (points) of `text` at
 * `sizePt`, in `font` when the chart names one. Keeps this module free of any
 * font/PDF dependency, so it is unit-testable in isolation.
 */
export type MeasureText = (text: string, sizePt: number, font?: ChartFont) => number;

/** Font size (points) for axis ticks, category/data labels and legend text. */
export const CHART_LABEL_PT = 9;
/** Font size (points) for the chart title. */
export const CHART_TITLE_PT = 13;
const AXIS_COLOR = '595959';
const GRID_COLOR = 'D9D9D9';
/** The rule of an axis that states none, and of its gridlines. */
export const AXIS_RULE = { colorHex: AXIS_COLOR, widthPt: 1 } as const;
export const GRID_RULE = { colorHex: GRID_COLOR, widthPt: 0.75 } as const;
export const MINOR_GRID_RULE = { colorHex: 'BCBCBC', widthPt: 0.75 } as const;
const LABEL_COLOR = '595959';
const TITLE_COLOR = '404040';

/** How one kind of a chart's text is set: its size and colour, and its face. */
interface TextFace extends ChartFont {
  readonly sizePt: number;
  readonly colorHex: string;
}

/**
 * The face one role of the chart's text is set in: the chart's own
 * ({@link Chart.text}) where the reader resolved it, and otherwise the sizes
 * and greys this module has always drawn in, in the document's face.
 */
function faceOf(chart: Chart, role: keyof ChartTextStyles): TextFace {
  const title = role === 'title';
  return faceIn(
    chart.text?.[role],
    title ? CHART_TITLE_PT : CHART_LABEL_PT,
    title ? TITLE_COLOR : LABEL_COLOR,
  );
}

/** The face a point's data label is set in: its own, its series' or the chart's. */
const labelFace = (chart: Chart, series: ChartSeries, idx: number): TextFace =>
  faceIn(labelTextOf(chart, series, idx), CHART_LABEL_PT, LABEL_COLOR);

/** What a point's data label is set in, as the file has it. */
export const labelTextOf = (
  chart: Chart,
  series: ChartSeries,
  idx: number,
): ChartTextStyle | undefined =>
  atPoint(series.pointLabelText, idx) ?? series.labelText ?? chart.text?.dataLabels;

function faceIn(own: ChartTextStyle | undefined, sizePt: number, colorHex: string): TextFace {
  return {
    sizePt: own?.sizePt ?? sizePt,
    colorHex: own?.colorHex ?? colorHex,
    ...(own?.family ? { family: own.family } : {}),
    ...(own?.eastAsia ? { eastAsia: own.eastAsia } : {}),
    ...(own?.eastAsianLang ? { eastAsianLang: own.eastAsianLang } : {}),
    ...(own?.bold ? { bold: true } : {}),
    ...(own?.italic ? { italic: true } : {}),
  };
}

/** The width of `text` set in `face`. */
const widthIn = (measure: MeasureText, text: string, face: TextFace): number =>
  measure(text, face.sizePt, face);

/** The Office accent cycle (RRGGBB) for series without an explicit colour. */
export const SERIES_COLORS = ['4472C4', 'ED7D31', 'A5A5A5', 'FFC000', '5B9BD5', '70AD47'];

/**
 * The colour of turn `turn` of `turns`: the cycle's, and once the turns fill the
 * cycle, each round of it darker or lighter than the next, from dark to light. Excel
 * for Mac prints seven slices as six at a shade of 76.7% and one at a tint of it
 * (probe ch2, §20.1.2.3.31 and .34), and six at that shade too, a round more than they
 * take; twelve stand as the first two rounds of three (probes ch5 and ch15b). A cycle
 * of one colour has as many rounds as turns, and one of another length than the
 * accents', of a chart's own colour part, no round more than it needs. LibreOffice begins a round with its first
 * turn, and has six in the plain colours.
 *
 * @param turn          The turn, from 0.
 * @param turns         How many turns the chart takes; the plain colours where they do not fill the cycle.
 * @param cycle         The chart's colour cycle; {@link SERIES_COLORS} where it has none.
 * @param byLibreOffice Whether the colours are LibreOffice's.
 * @returns An RRGGBB hex string.
 */
export function turnColor(
  turn: number,
  turns: number,
  cycle?: ReadonlyArray<string>,
  byLibreOffice = false,
): string {
  const colors = cycle && cycle.length > 0 ? cycle : SERIES_COLORS;
  const color = colors[turn % colors.length]!;
  const rounds =
    colors.length === SERIES_COLORS.length && !byLibreOffice
      ? Math.floor(turns / colors.length) + 1
      : Math.ceil(turns / colors.length);
  if (rounds < 2) return color;
  const light = ((Math.floor(turn / colors.length) + 1) / (rounds + 1)) * 1.4 - 0.7;
  return applyColorMods(color, [
    light < 0 ? { kind: 'shade', val: 1 + light } : { kind: 'tint', val: 1 - light },
  ]);
}

/** A series' turn of the automatic colours and markers: the one it states, or its place. */
export const turnOf = (series: ChartSeries, place: number): number => series.turn ?? place;

const turnsTaken = new WeakMap<ReadonlyArray<ChartSeries>, number>();

/** How many turns a chart's series take between them: one past the last. */
function turnsOf({ series }: Pick<Chart, 'series'>): number {
  let turns = turnsTaken.get(series);
  if (turns === undefined) {
    turns = series.reduce((most, s, i) => Math.max(most, turnOf(s, i) + 1), 0);
    turnsTaken.set(series, turns);
  }
  return turns;
}

/**
 * A series' colour: its own `colorHex` if set, else its turn's ({@link turnColor}).
 *
 * @param chart The chart, for its colour cycle and how many turns its series take.
 * @param s     The series.
 * @param i     Its place in the chart.
 * @returns An RRGGBB hex string.
 */
export const seriesColor = (
  chart: Pick<LaidChart, 'series' | 'seriesColorCycle' | 'byLibreOffice'>,
  s: ChartSeries,
  i: number,
): string =>
  s.colorHex ??
  turnColor(turnOf(s, i), turnsOf(chart), chart.seriesColorCycle, chart.byLibreOffice);

/** A value-axis scale: the rounded `min`/`max` extent and the tick `step`. */
export interface Scale {
  readonly min: number;
  readonly max: number;
  readonly step: number;
  /** §21.2.2.98 — of a logarithmic axis, whose `step` counts in powers of it. */
  readonly base?: number;
}

/**
 * The scale Excel gives a value axis it is left to choose, measured against
 * Excel's own PDF of its column charts (2026-10-01 and -02):
 *
 *  - the ends: values all of one sign put the axis's near end at zero —
 *    unless their spread is under a sixth of the largest of them, when it
 *    stops half a spread short of the nearest (93…97 runs from 91) — and the
 *    far end takes 5% of its reach from that near end before it is rounded
 *    out to the step. 70…96 reaches 100.8 and runs 0…120 by 20, where 5% of
 *    the data's own spread stopped at 97.3 and ran it 0…100 by 10. Both ends
 *    of a range across zero take 5% of the spread;
 *  - the step: the smallest 1, 2 or 5 × 10ⁿ that leaves at most ten intervals
 *    (`maxIntervals`), whatever the chart's height — 3 750 runs 0…4 000 by 500
 *    on a 150pt chart as on a 400pt one. Only an axis too short to hold the
 *    labels asks for fewer, and the caller says so.
 *
 * Every case of the probes lands where Excel puts it: −1…1.2 on −1.5…1.5 by
 * 0.5, 0.3…4.7 on 0…5 by 0.5, 120…950 on 0…1 000 by 100, 0.012…0.047 on
 * 0…0.05 by 0.005, 1E-150…3E-150 on 0…3.5E-150. Heckbert's nice numbers with
 * a budget of ticks by height stepped the budget chart by 1 000 and started
 * 93…97 at zero.
 *
 * @param dataMin      The smallest value to cover.
 * @param dataMax      The largest value to cover.
 * @param maxIntervals At most this many steps between the ends (default 10).
 * @returns The rounded min/max and tick step.
 */
export function niceScale(dataMin: number, dataMax: number, maxIntervals = 10): Scale {
  const end = paddedEnds(dataMin, dataMax);
  const step = stepFor(end.lo, end.hi, maxIntervals);
  return { min: below(end.lo, step), max: above(end.hi, step), step };
}

/**
 * The ends {@link niceScale} rounds out to its step: the data's, padded as
 * Excel pads them — by `pad` of their reach, 5%, which a 3-D chart's axis
 * does without: Excel's PDF runs 3-D columns of 70…96 on 0…100 by 10 and of
 * −5…15 on −6…16 by 2, where flat ones run 0…120 by 20 and −10…20 by 5
 * (2026-10-02). Never past the largest double, which the padding of values
 * out at ±1.7E+308 would run them to.
 */
function paddedEnds(dataMin: number, dataMax: number, pad = 0.05): { lo: number; hi: number } {
  let lo = Math.min(dataMin, dataMax);
  let hi = Math.max(dataMin, dataMax);
  // One value is a spread from zero to it.
  if (lo === hi) {
    if (hi > 0) lo = 0;
    else if (lo < 0) hi = 0;
    else hi = 1;
  }
  const spread = hi - lo;
  if (lo >= 0) {
    const from = spread < hi / 6 ? lo - spread / 2 : 0;
    return { lo: from, hi: finite(hi + (hi - from) * pad) };
  }
  if (hi <= 0) {
    const to = spread < -lo / 6 ? hi + spread / 2 : 0;
    return { lo: finite(lo - (to - lo) * pad), hi: to };
  }
  return { lo: finite(lo - spread * pad), hi: finite(hi + spread * pad) };
}

/** `v`, or the largest double of its sign where it ran past it. */
const finite = (v: number): number => Math.min(Number.MAX_VALUE, Math.max(-Number.MAX_VALUE, v));

/** `v` rounded down to a multiple of `step`, short of the largest double. */
const below = (v: number, step: number): number => finite(Math.floor(v / step + 1e-9) * step);

/** `v` rounded up to a multiple of `step`, short of the largest double. */
const above = (v: number, step: number): number => finite(Math.ceil(v / step - 1e-9) * step);

/**
 * The smallest 1, 2 or 5 × 10ⁿ that cuts `lo`…`hi` into at most
 * `maxIntervals` steps. The share of the span each interval takes is reckoned
 * so that a span past the largest double has one: −1.7E+308…1.7E+308 spans
 * Infinity, and the search for its step never ended.
 */
function stepFor(lo: number, hi: number, maxIntervals: number): number {
  const most = Math.max(1, maxIntervals);
  const span = hi - lo;
  const share = Math.abs(Number.isFinite(span) ? span / most : hi / most - lo / most);
  // Nothing to divide: an axis whose ends the author made one.
  if (!(share > 0 && share < Infinity)) return 1;
  // The power of ten at or under the share — and over zero, as 1E-324 is not.
  let base = Math.max(Number.MIN_VALUE, 10 ** Math.floor(Math.log10(share)));
  for (;;) {
    for (const m of [1, 2, 5]) {
      if (share <= m * base * (1 + 1e-9)) return Math.min(m * base, Number.MAX_VALUE);
    }
    base *= 10;
  }
}

/** How many steps lie between a scale's ends — in halves where the span overflows. */
function intervalsOf(s: Scale): number {
  if (s.base) return powersIn(s.min, s.max, s.base) / s.step;
  const span = s.max - s.min;
  return Number.isFinite(span) ? span / s.step : (s.max / 2 - s.min / 2) / (s.step / 2);
}

/**
 * How far along `s` the value `v` stands: 0 at its min, 1 at its max —
 * reckoned in halves where a difference overflows, as it does between ends
 * out at ±1.7E+308.
 */
function fractionOf(v: number, s: Scale): number {
  if (s.base) return v > 0 ? powersIn(s.min, v, s.base) / powersIn(s.min, s.max, s.base) : 0;
  const span = s.max - s.min;
  const from = v - s.min;
  return Number.isFinite(span) && Number.isFinite(from)
    ? from / span
    : (v / 2 - s.min / 2) / (s.max / 2 - s.min / 2);
}

/** …and how far along the axis it stands, whose least value is at its far end where it runs backwards. */
const placeOf = (v: number, s: Scale, back: boolean | undefined): number =>
  back ? 1 - fractionOf(v, s) : fractionOf(v, s);

/**
 * The most intervals Excel cuts a value axis into. A finer step than that is
 * widened to a 500th of the axis: its own PDF ran 0…26.25 by 0.0525 for steps
 * of 0.05, 0.01 and 0.001 alike, and kept 0.0525 itself (2026-10-02).
 */
const MOST_INTERVALS = 500;

/** The most characters Excel gives a value-axis label under General, its sign among them. */
const AXIS_LABEL_CHARS = 9;

/**
 * A value-axis tick as Excel labels it under General. An axis is not a cell:
 * its General gives every label nine characters, the sign among them, on an
 * axis 150pt or 500pt long, upright or lying alike — Excel's own PDF of 44
 * axes (2026-10-01 and -02). Within them it is the cells' rule
 * ({@link generalRenderings}): the number as it is where it fits (0.25 — we
 * wrote 0.3 on an axis stepped by 0.25 — 500000000, −50000000, 0.0000003),
 * else the finest of it rounded or in scientific notation (0.1234568,
 * −0.123457, 123456771, 1E+09, 1.235E+09, −1.23E+09, 1.235E-05, 5E-151).
 * Places counted from the step and written by `toFixed` threw past a hundred
 * of them, which a step of 1E-150 asked for.
 *
 * @param v The tick value.
 * @returns The label text.
 */
export function formatTick(v: number): string {
  return generalRenderings(v, AXIS_LABEL_CHARS, true).next().value ?? String(v);
}

/**
 * The values a scale labels: its min and every step up to its max. Counted,
 * not summed: the sum drifted, and its tolerance was absolute, so a scale of
 * 1E-150 ran on until it passed 1E-9 and asked for more ticks than an array
 * holds. Never more than Excel's most intervals and one past them — rounding
 * the ends out to a widened step can add that one.
 */
const ticks = (s: Scale): Array<number> => {
  const count = Math.min(Math.floor(intervalsOf(s) + 1e-9), MOST_INTERVALS + 1);
  if (s.base) return Array.from({ length: count + 1 }, (_, i) => raised(s, i * s.step));
  const out: Array<number> = [];
  for (let i = 0; i <= count; i++) {
    const sum = s.min + i * s.step;
    // In halves where the product runs past the largest double — on an axis
    // out at ±1.7E+308 the fifth tick read Infinity.
    const v = Number.isFinite(sum) ? sum : 2 * (s.min / 2 + i * (s.step / 2));
    // A tick a rounding error off zero is zero, or General writes 1.776E-15.
    out.push(Math.abs(v) < s.step * 1e-9 ? 0 : v);
  }
  return out;
};

/**
 * The values whose labels a value axis keeps room for: those it is labelled at, and of a
 * logarithmic one what lies a major unit over its foot, 10.01 over 0.01, and its end, as
 * the room beside Excel's print of our probe ch15a says. Excel cuts the labels wider than
 * these off at the chart's edge (100000000 below 1E+12); they have their room here.
 */
const valuesRoomed = (s: Scale): ReadonlyArray<number> =>
  s.base ? [...ticks(s), s.min + powerOf(s.base, s.step), s.max] : ticks(s);

/** How many powers of `base` lie between two values, a rounding error off a whole number none. */
function powersIn(from: number, to: number, base: number): number {
  const powers = (Math.log(to) - Math.log(from)) / Math.log(base);
  const whole = Math.round(powers);
  return Math.abs(powers - whole) < 1e-9 ? whole : powers;
}

/** A power of a base, within what a double holds. */
const powerOf = (base: number, n: number): number =>
  Math.min(
    Number.MAX_VALUE,
    Math.max(Number.MIN_VALUE, base === 10 && Number.isInteger(n) ? Number(`1e${n}`) : base ** n),
  );

/** The value `n` powers above the foot of a logarithmic scale. */
function raised({ min, base = 10 }: Scale, n: number): number {
  const foot = powersIn(1, min, base);
  return Number.isInteger(foot) ? powerOf(base, foot + n) : min * powerOf(base, n);
}

/**
 * The powers a logarithmic axis runs between over data from the power `lo` to `hi`.
 * Excel's are its own rule for plain numbers ({@link paddedEnds}) put to the powers,
 * without the padding: from 1 for data above it, and to 1 for data under it, unless
 * they lie closer together than a sixth of the farther. 1…50000 runs 1…100000 and
 * 0.01…90 runs 0.01…100 (our probe ch7b), 8…12 runs 1…100. A line over so near data runs
 * from half a power under the one they begin over: from 1.0 to 1.3 million on 10^5.5…10^7
 * (our probe ch15a), from 500000 to 600000 on 10^4.5…10^6 (ch23).
 */
function powersOverData(lo: number, hi: number): readonly [number, number] {
  const near = hi > lo && hi - lo < Math.max(hi, -lo) / 6;
  if (lo >= 0) return [near ? Math.floor(lo) - 0.5 : 0, Math.ceil(hi)];
  if (hi <= 0) return [Math.floor(lo), near ? Math.ceil(hi + (hi - lo) / 2) : 0];
  return [Math.floor(lo), Math.ceil(hi)];
}

/** …and LibreOffice's: from the power below the data, one lower where they begin on one over 1. */
function powersByLibreOffice(lo: number, hi: number): readonly [number, number] {
  const from = Math.floor(lo);
  return [hi === lo || (from === lo && lo > 0) ? from - 1 : from, Math.ceil(hi)];
}

/**
 * A logarithmic axis' {@link Scale} (§21.2.2.98): the author's ends where they fixed
 * them above zero, powers of its base elsewhere, labelled every power, or as many as
 * its major unit is the power of: 100 is two of 10. Too many for the axis are labelled
 * every second, third and so on, as many as it has room for: every third of thirty in
 * Excel's print of our probe ch21. LibreOffice has every second, fifth or tenth.
 */
function logScale(axis: AxisEnds, base: number, lo: number, hi: number, most: number): Scale {
  const powers = axis.byLibreOffice ? powersByLibreOffice : powersOverData;
  const [from, to] =
    lo > 0 && hi > 0 ? powers(powersIn(1, lo, base), powersIn(1, hi, base)) : [0, 1];
  const fixed = (end: number | undefined): number | undefined =>
    end !== undefined && end > 0 ? end : undefined;
  let min = fixed(axis.valAxisMin) ?? powerOf(base, from);
  let max = fixed(axis.valAxisMax) ?? powerOf(base, Math.max(to, from + 1));
  if (max <= min) {
    if (fixed(axis.valAxisMax) === undefined) max = min * base;
    else min = max / base;
  }
  const unit = axis.valAxisMajorUnit ?? 0;
  const span = powersIn(min, max, base);
  const everyFew = axis.byLibreOffice ? stepFor(0, span, most) : Math.ceil(span / most);
  const step = unit > 1 ? Math.round(powersIn(1, unit, base)) : everyFew;
  return { min, max, step: Math.max(1, step), base };
}

/** The ends and step an author fixed on a value axis, each absent where not. */
type AxisEnds = Pick<
  LaidChart,
  'valAxisMin' | 'valAxisMax' | 'valAxisMajorUnit' | 'valAxisLogBase' | 'byLibreOffice'
>;

/** The secondary value axis's, as {@link axisScale} reads a primary one's. */
const secondaryEnds = (chart: LaidChart): AxisEnds => ({
  ...(chart.byLibreOffice ? { byLibreOffice: true } : {}),
  ...(chart.secondaryValAxisLogBase !== undefined
    ? { valAxisLogBase: chart.secondaryValAxisLogBase }
    : {}),
  ...(chart.secondaryValAxisMin !== undefined ? { valAxisMin: chart.secondaryValAxisMin } : {}),
  ...(chart.secondaryValAxisMax !== undefined ? { valAxisMax: chart.secondaryValAxisMax } : {}),
  ...(chart.secondaryValAxisMajorUnit !== undefined
    ? { valAxisMajorUnit: chart.secondaryValAxisMajorUnit }
    : {}),
});

/**
 * The value axis's {@link Scale}: the ends the author fixed where they fixed
 * them (§21.2.2.157 `c:scaling/c:min|c:max`), the data's, padded as
 * {@link niceScale} pads them, where they did not. A fixed end is exact —
 * nice-rounding it would move a number the author chose.
 *
 * The step is the author's (§21.2.2.103 `c:majorUnit`), else the 1-2-5 step
 * of the span between the ends — with both fixed, of the span they fix:
 * −1E+300…1E+300 runs by 2E+299 in Excel, where padding the ends first
 * stepped it by 5E+299. The automatic ends round out to an author's step
 * from where the padding left them, not from where a step of our own would
 * have: 10…25 by 0.1 runs 0…26.3, as in Excel, not 0…30. And no step cuts
 * the axis finer than {@link MOST_INTERVALS}: Excel widens one that would to
 * a 500th of the span and rounds the automatic ends out to the widened step
 * (−10…25 by 0.01 runs −11.781…26.796 by 0.077). A step of 0.00001 asked for
 * three million labels and ran out of stack.
 *
 * @param chart      The chart, or the axis's own fixed ends and step.
 * @param dataMin    The smallest value to cover.
 * @param dataMax    The largest value to cover.
 * @param intervals  How many intervals it has room for ({@link intervalsThatFit}).
 * @param pad        How far past the data the automatic ends reach, as a
 *                   share of its reach ({@link paddedEnds}).
 * @returns The axis min/max and tick step.
 */
function axisScale(
  chart: AxisEnds,
  dataMin: number,
  dataMax: number,
  intervals: number,
  pad = 0.05,
): Scale {
  const { valAxisLogBase: base } = chart;
  if (base !== undefined) return logScale(chart, base, dataMin, dataMax, intervals);
  const fixedMin = chart.valAxisMin;
  const fixedMax = chart.valAxisMax;
  const padded = paddedEnds(fixedMin ?? dataMin, fixedMax ?? dataMax, pad);
  const lo = fixedMin ?? padded.lo;
  const hi = fixedMax ?? padded.hi;
  const rounded = (step: number): Scale => ({
    min: fixedMin ?? below(lo, step),
    max: fixedMax ?? above(hi, step),
    step,
  });
  const scale = rounded(chart.valAxisMajorUnit ?? stepFor(lo, hi, intervals));
  if (intervalsOf(scale) <= MOST_INTERVALS) return scale;
  // A 500th of the span between the ends as they stood before rounding: a
  // step of 1E-320 rounds them out past the largest double.
  const span = hi - lo;
  return rounded(
    Number.isFinite(span) ? span / MOST_INTERVALS : hi / MOST_INTERVALS - lo / MOST_INTERVALS,
  );
}

/**
 * §21.2.2.104 — the plot's own rectangle where its author sized it (an
 * `inner` manual layout), in the scene's y-up frame: the axes' labels and
 * titles stand outside it, where the chart sets them.
 */
function innerPlot(
  chart: Chart,
  wPt: number,
  hPt: number,
): { x0: number; y0: number; plotW: number; plotH: number } | undefined {
  const box = chart.plotBox;
  if (!box?.inner) return undefined;
  return {
    x0: box.x * wPt,
    y0: hPt - (box.y + box.h) * hPt,
    plotW: Math.max(1, box.w * wPt),
    plotH: Math.max(1, box.h * hPt),
  };
}

/** What stands on each side between the chart's edge and its plot with the axes' labels. */
interface PlotSides {
  readonly left: number;
  readonly right: number;
  readonly top: number;
  readonly foot: number;
}

/**
 * How far outside the box of an `outer` manual layout the edge lies that a plot of
 * its own accord would keep its distances from: labels and tables stand from the one
 * as from the other, a bare plot fills the box. Of our probe ch17, in Excel, and in
 * LibreOffice, whose labels touch the box.
 */
const plotBoxInset = (chart: LaidChart): number => (chart.byLibreOffice ? LABEL_MARGIN_PT : 5);

/**
 * §21.2.2.104 — the sides of a plot whose author sized it with the labels
 * of its axes (a manual layout that is not `inner`). The titles of the axes stand
 * outside that box.
 */
function outerSides(chart: LaidChart, wPt: number, hPt: number): PlotSides | undefined {
  const box = chart.plotBox;
  if (!box || box.inner) return undefined;
  const inset = plotBoxInset(chart);
  return {
    left: box.x * wPt - inset,
    right: wPt - (box.x + box.w) * wPt - inset,
    top: box.y * hPt - inset,
    foot: hPt - (box.y + box.h) * hPt - inset,
  };
}

/**
 * What stands between the chart's edge and the room of an axis' title, where the
 * author sized the plot: the title is as far from its labels as it would be of its own
 * accord. LibreOffice keeps a fiftieth of the chart between them (our probe ch17).
 *
 * @param at The side; how far the plot stands from the chart's edge there; how far it
 *   would, with labels and a title of so many points; the title's band; the chart's
 *   own extent across that side.
 */
function besideSizedPlot(
  chart: LaidChart,
  role: AxisTitleRole,
  at: {
    readonly side: AxisTitleSide;
    readonly plotPt: number;
    readonly margin: (bandPt: number, titlePt: number) => number;
    readonly titlePt: number;
    readonly chartPt: number;
  },
  measure: MeasureText,
): number {
  if (!chart.byLibreOffice) return at.plotPt - at.margin(0, at.titlePt);
  const face = faceOf(chart, role);
  const labelsPt = Math.max(0, at.margin(0, 0) - LABEL_MARGIN_PT);
  const end = at.plotPt - labelsPt - 0.02 * at.chartPt;
  if (at.side === 'foot' || at.side === 'head') return end - 1.107 * face.sizePt - PLAIN_FOOT_PT;
  const across = isLevel(chart, role, true)
    ? widthIn(measure, axisTitleOf(chart, role) ?? '', face)
    : (at.side === 'left' ? 1.48 : 1.107) * face.sizePt;
  return end - across - PLAIN_EDGE_PT;
}

/** The ends and step an author fixed on one axis, each absent where not. */
interface AxisFix {
  readonly min: number | undefined;
  readonly max: number | undefined;
  readonly unit: number | undefined;
  readonly base: number | undefined;
  readonly byLibreOffice: true | undefined;
}

/**
 * A scatter axis's {@link Scale}: {@link niceScale}'s where its author fixed
 * nothing, and where they did, their ends exactly and their step, the ends
 * they left to the data rounded out to it — never cut into more than
 * {@link MOST_INTERVALS}, as a frame chart's value axis is not.
 */
function scatterScale(lo: number, hi: number, maxIntervals: number, fix: AxisFix): Scale {
  if (fix.base !== undefined) {
    const axis: AxisEnds = {
      ...(fix.min !== undefined ? { valAxisMin: fix.min } : {}),
      ...(fix.max !== undefined ? { valAxisMax: fix.max } : {}),
      ...(fix.unit !== undefined ? { valAxisMajorUnit: fix.unit } : {}),
      ...(fix.byLibreOffice ? { byLibreOffice: true } : {}),
    };
    return logScale(axis, fix.base, lo, hi, maxIntervals);
  }
  if (fix.min === undefined && fix.max === undefined && fix.unit === undefined) {
    return niceScale(lo, hi, maxIntervals);
  }
  const auto = niceScale(fix.min ?? lo, fix.max ?? hi, maxIntervals);
  const step =
    fix.unit ??
    (fix.min !== undefined && fix.max !== undefined
      ? stepFor(fix.min, fix.max, maxIntervals)
      : auto.step);
  const scale: Scale = {
    min: fix.min ?? below(auto.min, step),
    max: fix.max ?? above(auto.max, step),
    step,
  };
  if (intervalsOf(scale) <= MOST_INTERVALS) return scale;
  const span = scale.max - scale.min;
  return {
    ...scale,
    step: Number.isFinite(span)
      ? span / MOST_INTERVALS
      : scale.max / MOST_INTERVALS - scale.min / MOST_INTERVALS,
  };
}

// ─── shared cartesian frame (scale, plot area, axes, gridlines, labels) ──────
/** Distances along a value axis from its least end. */
interface ValueRun {
  /** A value's. */
  readonly at: (v: number) => number;
  /** That of what bars and areas grow from: where the category axis crosses. */
  readonly zero: number;
  /** The value under which a bar is turned round ({@link turningPoint}). */
  readonly turnsUnder: number;
  /** …and one of a stack: the same, but where it is a share of a whole. */
  readonly stackTurnsUnder: number;
}

interface CartesianFrame {
  readonly x0: number;
  readonly y0: number;
  readonly plotW: number;
  readonly plotH: number;
  readonly nCats: number;
  readonly slot: number; // category slot size along the category axis
  /** Its categories that have a place on the axis, in the order they stand in. */
  readonly inOrder: ReadonlyArray<number>;
  /** How far along the category axis the middle of a category's slot is from the plot's start. */
  readonly alongOf: (category: number) => number;
  /** …and a place of a curve through a series of the first group, or of the second. */
  readonly curveAt: (x: number, second: boolean) => number;
  readonly horizontal: boolean;
  readonly first: ValueRun;
  /** §21.2.2.9 — the same for the SECONDARY value axis, when the chart has one. */
  readonly second?: ValueRun;
  // mutable scene chrome the caller appends series geometry to:
  readonly rects: Array<ChartRect>;
  readonly polylines: Array<ChartPolyline>;
  /** Gridlines, kept apart so they draw UNDER the plotted data. */
  readonly gridlines: Array<ChartPolyline>;
  /** §21.2.2.145 — the plot rectangle's own fill/rule, drawn under both. */
  readonly plotBackground?: ChartRect;
  readonly labels: Array<ChartLabel>;
  /** The points' markers, the legend keys' among them. */
  readonly sink: MarkerSink;
  /**
   * §21.2.2.15 — a 3-D chart's box: the offset from its front plane, which
   * `x0`…`plotH` are, to its back wall.
   */
  readonly depth?: BoxDepth;
  /** Its floor and walls, under the gridlines. */
  readonly walls?: ReadonlyArray<ChartPolygon>;
}

/** Where a 3-D box's back stands from its front, in the scene's frame. */
interface BoxDepth {
  readonly dx: number;
  readonly dy: number;
}

// Build the plot frame and emit its chrome (title, gridlines, tick + category
// labels, axis lines, legend). The value axis always spans 0 so bar/line
// baselines are meaningful. `horizontal` puts the value axis along x (bar
// charts); line/column keep it along y.
interface FrameOpts {
  /** What stands over its value axis, and over the secondary one. */
  readonly data: AxisData | undefined;
  readonly second?: AxisData | undefined;
  /** §21.2.2.15 — the plot is a 3-D box, seen as this says. */
  readonly depth?: FrameDepth;
  /** The value axis runs to the data's ends rounded out, and no further (a 3-D chart's). */
  readonly unpadded?: boolean;
  /** How long the value axis came out, where that cuts it otherwise than the chart's size did. */
  readonly axisPt?: number;
}

/** How a 3-D bar chart's box is seen, square to its axes, and how deep its bars and the room round them are, as a share of a category's slot. */
interface FrameDepth {
  readonly view: ChartView3D;
  readonly thick: number;
}

// ── shared axis chrome (C10) ─────────────────────────────────────────────────
// These helpers deduplicate the cartesian chrome between buildFrame and
// buildScatterScene. They PUSH into the caller's buffers — the call order in
// each builder is the z-order of the emitted PDF operators, so callers invoke
// them at exactly the points the inlined code used to occupy.

/**
 * The chart title's lines. A title longer than the chart is wide wraps at its
 * spaces, as Excel's and Calc's do, rather than running out past both sides
 * of the frame: dataValidationTableRange.xlsx's "Ranking of Washington
 * Counties on Days per Patient (ALOS) in 2015" crossed the cells beside its
 * chart. A line holds at most four fifths of the chart's width.
 *
 * @param chart   The chart.
 * @param wPt     The chart's width.
 * @param measure The text measurer.
 * @returns The lines, top first; none for a chart without a title.
 */
function titleLines(chart: Chart, wPt: number, measure: MeasureText): Array<string> {
  if (!chart.title) return [];
  const face = faceOf(chart, 'title');
  const room = wPt * 0.8;
  const lines: Array<string> = [];
  let line = '';
  for (const word of chart.title.split(/\s+/).filter((w) => w.length > 0)) {
    const longer = line ? `${line} ${word}` : word;
    if (line && widthIn(measure, longer, face) > room) {
      lines.push(line);
      line = word;
    } else {
      line = longer;
    }
  }
  if (line) lines.push(line);
  return lines;
}

/**
 * A chart as it is laid out. Under layoutProfile `'libreoffice'` its title, its
 * legend and the room both leave the plot are not those measured in Excel, and a
 * legend lists every entry. One whose categories run backwards has its points in
 * that order (see {@link withReversedCategories}).
 */
export type LaidChart = Chart & {
  readonly byLibreOffice?: true;
  readonly runsBack?: true;
  /** …and whether the points of the series over the secondary axes are; absent, as the others'. */
  readonly secondRunsBack?: boolean;
  /** How many places its category axis has past the last category ({@link placesAhead}). */
  readonly ahead?: number;
};

/**
 * …and what LibreOffice reads otherwise: bars below zero are as the others
 * whatever the chart says of them, a logarithmic axis is one of 10 and crossed at
 * its foot, one smoothed line smooths all of its kind, no frame is rounded, a title
 * has a size of its own, and where the chart says nothing its title and its legend are
 * beside the plot, its points are of one colour and its axes are there.
 */
function asLibreOfficeReads(chart: Chart): LaidChart {
  const {
    titleOver,
    legendOver,
    varied = [],
    titlesByLibreOffice,
    axes = {},
    viewByLibreOffice,
  } = chart.automatic ?? {};
  const inOne = ({ varyColors, ...series }: ChartSeries): ChartSeries =>
    varyColors === undefined ? { ...series, varyColors: false } : series;
  const upright = (series: ChartSeries): ChartSeries => {
    if (!series.invertsNegative && !series.pointInverts) return series;
    const { invertsNegative: _all, pointInverts: _points, ...plain } = series;
    return plain;
  };
  const smoothed = new Set(chart.series.map((s) => s.smooth && (s.type ?? chart.type)));
  const { title, legend } = chart.overlaid ?? {};
  const { roundedCorners: _rounded, ...square } = chart;
  const { pie3D, bar3D, layers3D, surface } = chart;
  return {
    ...square,
    ...(viewByLibreOffice && pie3D ? { pie3D: { ...pie3D, ...viewByLibreOffice } } : {}),
    ...(viewByLibreOffice && bar3D ? { bar3D: { ...bar3D, ...viewByLibreOffice } } : {}),
    ...(viewByLibreOffice && layers3D ? { layers3D: { ...layers3D, ...viewByLibreOffice } } : {}),
    ...(chart.valAxisLogBase !== undefined
      ? { valAxisLogBase: 10, catAxisCrosses: chart.catAxisCrosses ?? 'min' }
      : {}),
    ...(chart.xAxisLogBase !== undefined
      ? { xAxisLogBase: 10, valAxisCrosses: chart.valAxisCrosses ?? 'min' }
      : {}),
    ...(chart.secondaryValAxisLogBase !== undefined ? { secondaryValAxisLogBase: 10 } : {}),
    ...(chart.text && titlesByLibreOffice
      ? { text: { ...chart.text, ...titlesByLibreOffice } }
      : {}),
    ...(axes.catAxis
      ? { catAxisDeleted: false, catAxisLine: axes.catAxis.line, catAxisMarks: axes.catAxis.marks }
      : {}),
    ...(axes.valAxis
      ? { valAxisDeleted: false, valAxisLine: axes.valAxis.line, valAxisMarks: axes.valAxis.marks }
      : {}),
    ...(axes.secondaryValAxis
      ? {
          secondaryValAxisDeleted: false,
          secondaryValAxisLine: axes.secondaryValAxis.line,
          secondaryValAxisMarks: axes.secondaryValAxis.marks,
        }
      : {}),
    ...(viewByLibreOffice && surface?.view
      ? { surface: { ...surface, view: { ...surface.view, ...viewByLibreOffice } } }
      : {}),
    ...(axes.seriesAxis ? { seriesAxis: axes.seriesAxis } : {}),
    // A title of an axis stands beside the plot there whatever it says.
    overlaid: {
      ...(title && !titleOver ? { title } : {}),
      ...(legend && !legendOver ? { legend } : {}),
    },
    series: chart.series
      .map((s, i) => upright(varied.includes(i) ? inOne(s) : s))
      .map((s) => (smoothed.has(s.type ?? chart.type) ? { ...s, smooth: true } : s)),
    byLibreOffice: true,
  };
}

/** How far the plot stands from the chart's edge on a side (see {@link sideMargin}). */
const marginOf = (chart: LaidChart): typeof sideMargin =>
  chart.byLibreOffice
    ? (bandPt, labelsPt, leastPt = PLOT_MARGIN_PT, titlePt = 0) => {
        const band = bandPt + titlePt;
        return band > 0 ? PLAIN_EDGE_PT + band + labelsPt : sideMargin(0, labelsPt, leastPt);
      }
    : sideMargin;
/** …and any part from it, under that profile. */
const PLAIN_EDGE_PT = 4;
/** …and the baseline of a title under the plot. */
const PLAIN_FOOT_PT = 2;

/**
 * The band a title of `lines` stands in at the top of the chart: its box, 6 pt from
 * the edge, and in it the lines (our probe ch6: 25.1 pt for one of Arial at 14).
 */
function titleBand(lines: ReadonlyArray<string>, chart: LaidChart): number {
  if (lines.length === 0) return 0;
  const face = faceOf(chart, 'title');
  if (chart.byLibreOffice) return face.sizePt * (1.6 + 1.2 * (lines.length - 1));
  const { over, under } = titleLine(face);
  return EDGE_TO_BOX_PT + 2 * TITLE_PAD_PT + lines.length * (over + under);
}

/** …and what of it the rest leaves it: nothing where it lies over the plot. */
const titleHeight = (lines: ReadonlyArray<string>, chart: LaidChart): number =>
  chart.overlaid?.title ? 0 : titleBand(lines, chart);

function pushChartTitle(
  labels: Array<ChartLabel>,
  lines: ReadonlyArray<string>,
  wPt: number,
  hPt: number,
  chart: LaidChart,
  measure: MeasureText,
): void {
  const face = faceOf(chart, 'title');
  const { over, under } = titleLine(face);
  const [first, pitch] = chart.byLibreOffice
    ? [4 + face.sizePt, 1.2 * face.sizePt]
    : [EDGE_TO_BOX_PT + TITLE_PAD_PT + over, over + under];
  const title = lines.map(
    (text, i): ChartLabel => ({
      text,
      x: wPt / 2,
      y: hPt - first - pitch * i,
      ...face,
      align: 'center',
    }),
  );
  const { moved, drawn } = titleBoxes(chart);
  const placed = movedText(title, chart.placements?.title, wPt, hPt, measure, moved);
  labels.push(...grounded(placed, chart.boxes?.title, measure, drawn));
}

/** How far the box of a title or a legend stands from the chart's edge. */
const EDGE_TO_BOX_PT = 6;

/** How far a box stands off the text in it: at the ends of its lines, and over and under them. */
interface BoxPads {
  readonly ends: number;
  readonly over: number;
  /** Whether its lines are those of a title. */
  readonly ofTitle?: true;
}

/** …the box of a data label, and any where LibreOffice is followed. */
const LABEL_PADS: BoxPads = { ends: 1.35, over: 1.35 };
/** What a data label keeps between its text and the chart's edge: its box's room and half a point. */
const POINT_LABEL_PADS: BoxPads = { ends: LABEL_INSET_PT[0] + 0.5, over: LABEL_INSET_PT[1] + 0.5 };
/** …the one drawn round a title: 3 and 1.5 pt (our probes ch10a and ch17). */
const TITLE_PADS: BoxPads = { ends: TITLE_END_PT, over: TITLE_PAD_PT, ofTitle: true };
/**
 * …and the one whose corner a file states. Its text begins 1.3 and 1.4 pt inside in 45544.xlsx,
 * whose titles Excel for Windows centred and then wrote down where they stood; Excel
 * for Mac draws it 3 pt inside.
 */
const MOVED_TITLE_PADS: BoxPads = { ...TITLE_PADS, ends: LABEL_PADS.ends };

/** The boxes of a chart's titles: the one its author moved, and the one drawn. */
const titleBoxes = (chart: LaidChart): { readonly moved: BoxPads; readonly drawn: BoxPads } =>
  chart.byLibreOffice
    ? { moved: LABEL_PADS, drawn: LABEL_PADS }
    : { moved: MOVED_TITLE_PADS, drawn: TITLE_PADS };

/** The box the lines of a title or a label stand in, turned as they are. */
function textBox(
  lines: ReadonlyArray<ChartLabel>,
  measure: MeasureText,
  { ends, over, ofTitle }: BoxPads = LABEL_PADS,
): PlacedBox {
  const [xs, ys]: [Array<number>, Array<number>] = [[], []];
  for (const line of lines) {
    const width = widthIn(measure, line.text, line);
    const start = line.align === 'left' ? 0 : line.align === 'right' ? -width : -width / 2;
    const turn = ((line.rotationDeg ?? 0) * Math.PI) / 180;
    const ascent = lineAscent(line.sizePt);
    const own = ofTitle
      ? titleLine(line)
      : { over: ascent, under: lineHeight(line.sizePt) - ascent };
    for (const along of [start - ends, start + width + ends]) {
      for (const up of [own.over + over, -own.under - over]) {
        xs.push(line.x + along * Math.cos(turn) - up * Math.sin(turn));
        ys.push(line.y + along * Math.sin(turn) + up * Math.cos(turn));
      }
    }
  }
  const [left, top] = [Math.min(...xs), Math.max(...ys)];
  return { left, top, width: Math.max(...xs) - left, height: top - Math.min(...ys) };
}

/** A title's lines where its author put them, or else where they stand. */
function movedText(
  lines: ReadonlyArray<ChartLabel>,
  place: ChartPlacement | undefined,
  wPt: number,
  hPt: number,
  measure: MeasureText,
  pads?: BoxPads,
): ReadonlyArray<ChartLabel> {
  if (!place || lines.length === 0) return lines;
  const { dx, dy } = moveOf(place, textBox(lines, measure, pads), wPt, hPt);
  return lines.map((line) => ({ ...line, x: line.x + dx, y: line.y + dy }));
}

type AxisTitleRole = 'catAxisTitle' | 'valAxisTitle' | 'secondaryValAxisTitle' | 'seriesAxisTitle';

/** Which side of the plot an axis' title stands on. */
type AxisTitleSide = 'left' | 'right' | 'foot' | 'head';

/** What an axis' title says, where it has one. */
const axisTitleOf = (chart: Chart, role: AxisTitleRole): string | undefined =>
  role === 'seriesAxisTitle' ? chart.seriesAxis?.title : chart[role];

/** Which way an axis' title reads: as its author said, or upwards beside an upright axis, but level beside a series axis. */
const titleTurnOf = (chart: Chart, role: AxisTitleRole, upright: boolean): number =>
  chart.placements?.[role]?.rotationDeg ?? titleTurn(upright && role !== 'seriesAxisTitle');

/** Whether an axis' title stands level beside an axis that stands upright. */
const isLevel = (chart: Chart, role: AxisTitleRole, upright: boolean): boolean =>
  upright && titleTurnOf(chart, role, upright) === 0;

/**
 * The band an axis' title takes beside its labels: the box of its line and the
 * distance to them, or that of the title's width where it stands level beside an
 * upright axis. Nothing where it lies over the plot. A title moved away keeps the
 * band it would have had turned, as LibreOffice keeps one.
 */
function axisTitleBand(
  chart: LaidChart,
  role: AxisTitleRole,
  upright: boolean,
  measure: MeasureText,
): number {
  const text = axisTitleOf(chart, role);
  if (!text || chart.overlaid?.[role]) return 0;
  const face = faceOf(chart, role);
  const place = chart.placements?.[role];
  const moved = place?.x !== undefined || place?.y !== undefined;
  const level = isLevel(chart, role, upright) && !moved;
  if (chart.byLibreOffice)
    return level ? widthIn(measure, text, face) + face.sizePt * 0.5 : face.sizePt * 1.5;
  const { over, under } = titleLine(face);
  const across = level
    ? widthIn(measure, text, face) + 2 * TITLE_END_PT
    : over + under + 2 * TITLE_PAD_PT;
  return across + TITLE_PAD_PT;
}

/** How far from the chart's edge, and what stands there before it, an axis' title begins. */
const axisTitleEdge = (chart: LaidChart): number =>
  chart.byLibreOffice ? PLAIN_EDGE_PT : AXIS_TITLE_MARGIN_PT;

/**
 * An axis' title: reading upwards in the gutter outside an upright axis' labels,
 * level and centred under a lying one's; or turned and put as its author said.
 *
 * @param at Which gutter, what the legend takes of it, and the middle of the axis and its length.
 */
function pushAxisTitle(
  labels: Array<ChartLabel>,
  chart: LaidChart,
  role: AxisTitleRole,
  at: {
    readonly side: AxisTitleSide;
    readonly beside: number;
    readonly middle: number;
    readonly length: number;
  },
  [wPt, hPt]: readonly [number, number],
  measure: MeasureText,
): void {
  const text = axisTitleOf(chart, role);
  if (!text) return;
  const face = faceOf(chart, role);
  const place = chart.placements?.[role];
  const upright = at.side === 'left' || at.side === 'right';
  const angle = titleTurnOf(chart, role, upright);
  const half = widthIn(measure, text, face) / 2;
  const along = place?.alongAxis;
  const middle = at.middle + (along ?? 0) * at.length;
  const plain = chart.byLibreOffice === true;
  const out = axisTitleEdge(chart) + at.beside;
  const { over, under } = titleLine(face);
  const placed = (): readonly [number, number] => {
    if (at.side === 'head')
      return [
        middle,
        hPt - (plain ? at.beside + face.sizePt + PLAIN_FOOT_PT : out + TITLE_PAD_PT + over),
      ];
    if (!upright) return [middle, plain ? at.beside + PLAIN_FOOT_PT : out + TITLE_PAD_PT + under];
    if (angle === 0) {
      const reach = out + half + (plain ? 0 : TITLE_END_PT);
      const down = plain ? face.sizePt / 3 : (over - under) / 2;
      return [at.side === 'left' ? reach : wPt - reach, middle - down];
    }
    if (plain) return [at.side === 'left' ? out + face.sizePt * 0.9 : wPt - out, middle];
    // What is over the line is on the left where it reads upwards, on the right downwards.
    const [before, after] = angle < 0 ? [under, over] : [over, under];
    const pad = out + TITLE_PAD_PT;
    return [at.side === 'left' ? pad + before : wPt - pad - after, middle];
  };
  const [x, y] = placed();
  const title: ChartLabel = {
    text,
    x,
    y,
    ...face,
    align: 'center',
    ...(angle !== 0 ? { rotationDeg: angle } : {}),
  };
  const { moved: pads, drawn } = titleBoxes(chart);
  const moved = (lines: ReadonlyArray<ChartLabel>, to: ChartPlacement | undefined) =>
    movedText(lines, to, wPt, hPt, measure, pads);
  if (!place || along === undefined) {
    labels.push(...grounded(moved([title], place), chart.boxes?.[role], measure, drawn));
    return;
  }
  // Moved along its axis it is kept inside the chart, and across it stands where
  // its corner says.
  const { x: left, y: top, edge } = place;
  const across: ChartPlacement = {
    ...(upright && left !== undefined ? { x: left } : {}),
    ...(!upright && top !== undefined ? { y: top } : {}),
    ...(edge ? { edge } : {}),
  };
  const inside = moved(moved([title], { x: 0, y: 0 }), across);
  labels.push(...grounded(inside, chart.boxes?.[role], measure, drawn));
}

/** What a box paints; undefined where that is nothing. */
function boxPaint(box: ChartBox | undefined): Omit<ChartPolygon, 'points'> | undefined {
  if (!box) return undefined;
  const { fillHex, fill, line, shadow } = box;
  return {
    ...(fillHex ? { fillHex } : {}),
    ...withFill(fill),
    ...withShadow(shadow),
    ...(line?.colorHex
      ? {
          strokeHex: line.colorHex,
          widthPt: line.widthPt ?? 0.75,
          ...(line.dash ? { strokeDash: line.dash } : {}),
        }
      : {}),
  };
}

/** The lines of a title on the box it states, which is turned as they are. */
function grounded(
  lines: ReadonlyArray<ChartLabel>,
  box: ChartBox | undefined,
  measure: MeasureText,
  pads: BoxPads,
): ReadonlyArray<ChartLabel> {
  const [first, ...others] = lines;
  const paint = boxPaint(box);
  if (!first || !paint) return lines;
  // Measured about the first line's own point and level, then turned with it.
  const turn = ((first.rotationDeg ?? 0) * Math.PI) / 180;
  const [cos, sin] = [Math.cos(turn), Math.sin(turn)];
  const level = lines.map((line): ChartLabel => {
    const [dx, dy] = [line.x - first.x, line.y - first.y];
    return { ...line, x: dx * cos + dy * sin, y: dy * cos - dx * sin, rotationDeg: 0 };
  });
  const points = cornersOf(textBox(level, measure, pads)).map(
    ([x, y]) => [first.x + x * cos - y * sin, first.y + x * sin + y * cos] as const,
  );
  const ground = { ...NO_GROUND, polygons: [{ points, ...paint }] };
  return [{ ...first, ground }, ...others];
}

const NO_GROUND: ChartGround = { polygons: [], rects: [], polylines: [], marks: [], wedges: [] };

/** The corners of a box, from its top left. */
const cornersOf = ({ left, top, width, height }: PlacedBox): ChartPolygon['points'] => [
  [left, top],
  [left + width, top],
  [left + width, top - height],
  [left, top - height],
];

/** The key of a series in the legend. */
function seriesKey(chart: Chart, s: ChartSeries, i: number): LegendEntry {
  const colorHex = seriesColor(chart, s, i);
  const type = s.type ?? chart.type;
  const name = legendSeriesName(s, i);
  if (!drawsLines(chart, type))
    return { name, colorHex, ...withFill(s.fill), ...withShadow(s.shadow), outline: barOutline(s) };
  // The key stands for what the series LOOKS like: its line at its own width
  // and dash, its marker in the middle, or the marker alone where the line
  // draws nothing (SimpleScatterChart.xlsx) — as Excel's PDF of our probe
  // x9h draws them.
  const marks = type === 'scatter' ? scatterMarks(chart) : chart.lineMarkers;
  if (chart.bubbles) {
    const disc = (sink: MarkerSink, cx: number, cy: number, mostPt: number): void => {
      sink.wedges.push(bubbleDisc(s, undefined, [cx, cy], mostPt / 2, areaPaint(chart, s, i)));
    };
    return { name, colorHex, line: 'none' as const, mark: disc };
  }
  return {
    name,
    colorHex,
    ...(joinsPoints(chart, s) ? { line: seriesStroke(chart, s) } : { line: 'none' as const }),
    ...withShadow(s.shadow),
    ...(marks
      ? {
          mark: (sink: MarkerSink, x: number, y: number, mostPt: number): void =>
            pushMarker(sink, chart, s, i, x, y, colorHex, mostPt),
        }
      : {}),
  };
}

/** …and of each point of one whose points vary their colours: named as its category, or its x. */
function pointKeys(chart: LaidChart, s: ChartSeries): Array<LegendEntry> {
  const write = formatterOf(chart.xNumberFormat) ?? formatTick;
  return s.values.map((_, turn) => {
    const idx = turnOfPoint(chart, s, turn);
    const name = chart.bubbles ? write(xOf(s, idx)) : (chart.categories[idx] ?? String(idx + 1));
    return { name, ...pointKey(chart, { series: s, order: 0, idx }) };
  });
}

/** The key of a bar, a slice, an area or a bubble by itself, in its own paint. */
function pointKey(
  chart: LaidChart,
  { series, order, idx }: LabelledPoint,
): Omit<LegendEntry, 'name'> {
  const paint =
    chart.type === 'pie' ? slicePaint(chart, series, idx) : areaPaint(chart, series, order, idx);
  const { fillHex: colorHex = 'FFFFFF', ...more } = paint;
  const key = { colorHex, ...more };
  if (!chart.bubbles) return { ...key, outline: barOutline(series, idx) };
  const mark = (sink: MarkerSink, cx: number, cy: number, mostPt: number): void => {
    sink.wedges.push(bubbleDisc(series, undefined, [cx, cy], mostPt / 2, paint));
  };
  return { ...key, line: 'none', mark };
}

/** What stands for a point beside its label: the key of its line, or of itself. */
const labelKey = (chart: LaidChart, point: LabelledPoint): Omit<LegendEntry, 'name'> =>
  drawsLines(chart, point.series.type ?? chart.type) && !chart.bubbles
    ? seriesKey(chart, point.series, point.order)
    : pointKey(chart, point);

/** A label with its key before the first of its lines, which begins at `from`. */
function keyedLines(
  lines: ReadonlyArray<ChartLabel>,
  key: Omit<LegendEntry, 'name'>,
  { roomPt, atPt, widthPt: w, heightPt: h, risePt }: LabelKeyRoom,
  from: number,
): ReadonlyArray<ChartLabel> {
  const [first, ...others] = lines;
  if (!first) return lines;
  const ink: LegendInk = { rects: [], polylines: [], marks: [], wedges: [], labels: [] };
  const mid = first.y + risePt;
  pushKey(ink, key, { x: from - roomPt + atPt, y: mid - h / 2, w, h, mid }, first.sizePt);
  const { labels: _none, ...ground } = ink;
  return [{ ...first, ground: { polygons: [], ...ground } }, ...others];
}

/** Whether a chart's series stand on each other, the last on top. */
function standsStacked(chart: Chart): boolean {
  const upright =
    chart.type === 'area' || (chart.type === 'bar' && (chart.barDir ?? 'col') === 'col');
  const stacked = chart.grouping === 'stacked' || chart.grouping === 'percentStacked';
  return upright && stacked && chart.series.every((s) => s.type === undefined);
}

function buildLegendBlock(
  chart: LaidChart,
  wPt: number,
  hPt: number,
  measure: MeasureText,
): ReturnType<typeof layoutLegend> {
  // A series with no <c:tx> still needs a legend key when the chart declares a
  // legend — otherwise a chart whose series are all unnamed shows none at all,
  // and nothing on the page says which colour is which. Excel labels them
  // Series1, Series2… and so do we. chart_hyperlink.xlsx is two unnamed series
  // under a <c:legend legendPos="b">, and we drew no legend for it.
  const [only, ...others] = chart.series;
  const pos = chart.legendPos ?? 'b';
  const inColumn = pos !== 't' && pos !== 'b';
  const byPoints = only?.varyColors === true && others.length === 0;
  const own: ReadonlyArray<LegendEntry> = byPoints
    ? pointKeys(chart, only)
    : chart.series.map((s, i) => seriesKey(chart, s, i));
  const listed = byPoints ? [...own.keys()] : listedOrder(chart, inColumn);
  // Excel lists the curves after all the series (our probe ch7a), LibreOffice each after its own.
  const curves = drawnTrends(chart);
  const order = chart.byLibreOffice
    ? listed.flatMap((s) => [
        s,
        ...curves.filter((c) => c.order === s).map((c) => own.length + c.nth),
      ])
    : [...listed, ...curves.map((c) => own.length + c.nth)];
  return layoutLegend(
    [...own, ...chart.series.flatMap((s, i) => (s.trendlines ?? []).map(trendKeyOf(chart, s, i)))],
    chart,
    {
      pos,
      order,
      // Excel puts one at the top where it would stand without a title that lies over the plot
      // (our probe ch10a); LibreOffice puts it below any.
      under: (chart.byLibreOffice ? titleBand : titleHeight)(
        titleLines(chart, wPt, measure),
        chart,
      ),
    },
    wPt,
    hPt,
    measure,
  );
}

/** The key of a curve through a series: its line, and its name. */
const trendKeyOf =
  (chart: LaidChart, series: ChartSeries, order: number) =>
  (line: ChartTrendline): LegendEntry => {
    const stroke = besideStroke(chart, line.line);
    return {
      name: trendName(line, legendSeriesName(series, order), chart.byLibreOffice),
      colorHex: stroke?.strokeHex ?? '000000',
      line: stroke ?? 'none',
    };
  };

/** Where a run of labels stands: its axis' end nearest the origin, and on which side of it. */
interface LabelsAt {
  readonly x: number;
  readonly y: number;
  /** To the right of the axis, or above it. */
  readonly atEnd: boolean;
  /** Whether it is an axis of a 3-D box. */
  readonly inBox?: boolean;
  /** Whether LibreOffice is followed. */
  readonly plain: boolean;
}

/** The labels of an upright value axis, one beside each of its places. */
function pushUprightLabels(
  labels: Array<ChartLabel>,
  texts: ReadonlyArray<string>,
  offsets: ReadonlyArray<number>,
  face: TextFace,
  { x, y, atEnd, inBox = false, plain }: LabelsAt,
): void {
  const gap = sideGap(face.sizePt);
  const drop = sideDrop(face.sizePt, { inBox, plain });
  texts.forEach((text, i) => {
    labels.push({
      text,
      x: atEnd ? x + gap : x - gap,
      y: y + offsets[i]! - drop,
      ...face,
      align: atEnd ? 'left' : 'right',
    });
  });
}

/** The labels of a value axis that lies, one centred under or over each of its places. */
function pushLyingLabels(
  labels: Array<ChartLabel>,
  texts: ReadonlyArray<string>,
  offsets: ReadonlyArray<number>,
  face: TextFace,
  { x, y, atEnd, inBox = false, plain }: LabelsAt,
): void {
  texts.forEach((text, i) => {
    labels.push({
      text,
      x: x + offsets[i]!,
      y: y + baselineOffset(face.sizePt, atEnd, { inBox, plain }),
      ...face,
      align: 'center',
    });
  });
}

/**
 * §21.2.2.196 — an axis draws the rule its `c:spPr/a:ln` asks for. `<a:noFill/>`
 * draws none at all, and both references honour it: 57362.xlsx gives its value
 * axis a 0.75pt #D9D9D9 hairline where we drew a 1pt #595959 one, and hides its
 * secondary axis's line entirely while keeping its labels.
 */
function axisStroke(style: ChartLineStyle | undefined): Omit<ChartPolyline, 'points'> | null {
  if (style?.none) return null;
  return ruleStroke({ ...AXIS_RULE, ...style });
}

/** A gridline's rule, light and 0.75 pt wide where it states none. */
function gridStroke(style: ChartLineStyle | undefined): Omit<ChartPolyline, 'points'> {
  return ruleStroke({ ...GRID_RULE, ...style });
}

function ruleStroke(
  style: ChartLineStyle & Required<Pick<ChartLineStyle, 'colorHex' | 'widthPt'>>,
): Omit<ChartPolyline, 'points'> {
  return {
    strokeHex: style.colorHex,
    widthPt: style.widthPt,
    ...(style.dash && style.dash !== 'solid' ? { strokeDash: style.dash } : {}),
  };
}

/** A tick mark's length for each point of its axis' labels, and a minor one's share of that. */
const MARK_LENGTH = 0.3175;
const MINOR_MARK_SHARE = 0.75;
/** The most minor units an axis is cut into: more would lie one over another. */
const MOST_MINOR_UNITS = MOST_INTERVALS * 5;

/** Where an axis is marked, in points along it from the plot's edge. */
interface AxisUnits {
  readonly major: ReadonlyArray<number>;
  readonly minor: ReadonlyArray<number>;
}

/** An axis in its place. */
interface PlacedAxis {
  /** Its end nearest the origin, its length, and whether it stands upright. */
  readonly x: number;
  readonly y: number;
  readonly lengthPt: number;
  readonly upright: boolean;
  /** The side its labels stand on where they are beside it: to the right or above, or to the left or below. */
  readonly out: 1 | -1;
  readonly line: ChartLineStyle | undefined;
  readonly marks: ChartAxisMarks | undefined;
  readonly units: AxisUnits;
  /** The size of its labels, which the marks' length follows. */
  readonly sizePt: number;
}

/**
 * An axis' line and its tick marks (§21.2.2.101, §21.2.2.110), in the line's own
 * rule and none where that is hidden, as Excel for Mac prints our probes x9s and
 * x9t: a mark is 0.3175 of the labels' size long, a minor one three quarters of
 * that, on the labels' side of the axis (`out`), the other or both. Labels that stand at an
 * end of the other axis (`low`, `high`) leave the marks where they were (our probe ch23).
 */
function pushAxis(polylines: Array<ChartPolyline>, axis: PlacedAxis): void {
  const stroke = axisStroke(axis.line);
  if (!stroke) return;
  const { x, y, upright } = axis;
  // A point so far along the axis and so far beside it.
  const at = (along: number, beside: number): readonly [number, number] =>
    upright ? [x + beside, y + along] : [x + along, y + beside];
  polylines.push({ points: [at(0, 0), at(axis.lengthPt, 0)], ...stroke });
  const mark = (side: ChartTickMark | undefined, lengthPt: number, places: AxisUnits['major']) => {
    if (!side) return;
    const out = side === 'in' ? 0 : axis.out * lengthPt;
    const into = side === 'out' ? 0 : -axis.out * lengthPt;
    for (const along of places)
      polylines.push({ points: [at(along, out), at(along, into)], ...stroke });
  };
  const major = MARK_LENGTH * axis.sizePt;
  mark(axis.marks?.minor, major * MINOR_MARK_SHARE, axis.units.minor);
  mark(axis.marks?.major, major, axis.units.major);
}

/** Those of an axis' minor places that no major one stands at: where its minor gridlines are. */
const betweenMajors = ({ major, minor }: AxisUnits): Array<number> => {
  const taken = new Set(major.map((at) => at.toFixed(3)));
  return minor.filter((at) => !taken.has(at.toFixed(3)));
};

/**
 * Where a value axis is marked: at its labelled values and at its minor unit's,
 * a fifth of the major one where its author stated none (our probe x9s).
 */
function valueUnits(
  scale: Scale,
  marks: ChartAxisMarks | undefined,
  offset: (v: number) => number,
): AxisUnits {
  const step = marks?.minorUnit ?? scale.step / 5;
  const fine: Scale = { ...scale, step };
  const drawn = marks?.minor !== undefined || marks?.minorGridLine !== undefined;
  if (scale.base) {
    const major = ticks(scale).map(offset);
    return { major, minor: drawn ? betweenPowers(scale).map(offset) : [] };
  }
  const minor = drawn && intervalsOf(fine) <= MOST_MINOR_UNITS ? ticks(fine) : [];
  return { major: ticks(scale).map(offset), minor: minor.map(offset) };
}

/**
 * Where a logarithmic axis has its minor marks, whatever minor unit it states: between
 * two of its labels at every multiple of the last power under the higher one, 2, 3 … 9
 * between 1 and 10, and 10, 20 … 90 between 1 and 100 (our probe ch15a).
 */
function betweenPowers(scale: Scale): Array<number> {
  const { base = 10 } = scale;
  const out: Array<number> = [];
  for (const [k, major] of ticks(scale).entries()) {
    out.push(major);
    const power = raised(scale, (k + 1) * scale.step - 1);
    for (let times = 1; times < base && out.length <= MOST_MINOR_UNITS; times++) {
      const at = power * times;
      if (at > major && at <= scale.max * (1 + 1e-9)) out.push(at);
    }
  }
  return out;
}

/** The gridlines of one axis: a line across the plot from each of its places. */
function pushGridlines(
  gridlines: Array<ChartPolyline>,
  rule: Omit<ChartPolyline, 'points'>,
  offsets: ReadonlyArray<number>,
  plot: FrontPlane,
  acrossFrom: 'x' | 'y',
): void {
  const { x0, y0, plotW, plotH } = plot;
  for (const off of offsets) {
    gridlines.push({
      points:
        acrossFrom === 'x'
          ? [
              [x0 + off, y0],
              [x0 + off, y0 + plotH],
            ]
          : [
              [x0, y0 + off],
              [x0 + plotW, y0 + off],
            ],
      ...rule,
    });
  }
}

/** A minor gridline's rule, in Office's lighter grey where it states none. */
const minorGridStroke = (style: ChartLineStyle): Omit<ChartPolyline, 'points'> =>
  ruleStroke({ ...MINOR_GRID_RULE, ...style });

/** A 3-D chart's front plane: where its axes measure from. */
interface FrontPlane {
  readonly x0: number;
  readonly y0: number;
  readonly plotW: number;
  readonly plotH: number;
}

/** The front plane of a 3-D box seen square to its axes, and where its back stands from it. */
interface BoxPlane {
  readonly front: FrontPlane;
  readonly depth: BoxDepth;
}

/**
 * The box of 3-D bars seen square to their axes, in the room a flat plot would have:
 * by the rules of `chart-box.ts`, or, as LibreOffice's was measured (2026-10-02), as
 * wide and as high as that room, front plane and depth between them. Each point of depth
 * moves `sin rotY` across and `sin rotX` up either way.
 *
 */
function boxPlane(
  { view, thick }: FrameDepth,
  room: FrontPlane,
  nCats: number,
  horizontal: boolean,
  byLibreOffice?: boolean,
): BoxPlane {
  const { x0: left, y0: foot, plotW: boxW, plotH: boxH } = room;
  if (!byLibreOffice) {
    const sides: PlotRoom = { left, right: left + boxW, foot, top: foot + boxH };
    const shape = boxShape(view, sides, { columns: nCats, thick, lying: horizontal });
    const { at } = boxInRoom(view, sides, shape);
    const [[x0, y0], [x1, y1], [backX, backY]] = [at(0, 0, 0), at(1, 1, 0), at(0, 0, 1)];
    return {
      front: { x0, y0, plotW: x1 - x0, plotH: y1 - y0 },
      depth: { dx: backX - x0, dy: backY - y0 },
    };
  }
  const { sinX, sinY } = sinesOf(view);
  const k = (thick * view.depthPercent) / 100 / Math.max(1, nCats);
  const along = horizontal ? boxH / (1 + k * Math.abs(sinX)) : boxW / (1 + k * Math.abs(sinY));
  // Never so deep that the front plane is left with no height, or width, across.
  const across = Math.abs(horizontal ? sinY : sinX);
  const most = (horizontal ? boxW : boxH) * 0.9;
  const t = across > 0 ? Math.min(k * along, most / across) : k * along;
  const depth = { dx: t * sinY, dy: t * sinX };
  return {
    front: {
      x0: left + Math.max(0, -depth.dx),
      y0: foot + Math.max(0, -depth.dy),
      plotW: Math.max(1, boxW - Math.abs(depth.dx)),
      plotH: Math.max(1, boxH - Math.abs(depth.dy)),
    },
    depth,
  };
}

/** The light grey Excel rules a 3-D chart's floor in where it states none. */
const FLOOR_RULE: ChartLineStyle = GRID_RULE;

/**
 * §21.2.2.69/§21.2.2.11/§21.2.2.191 — a 3-D box's floor, back wall and side
 * wall, as the chart fills and rules them; the floor ruled in light grey
 * unless the chart says otherwise, the walls drawn only as stated. Which wall
 * is which is as Excel's PDF draws them (2026-10-02): columns stand on the
 * bottom, which a view from below does not show, and their side wall is the
 * one the view looks into — the left, turned right; bars stand on the side
 * the view looks into — the left, turned right — and their side wall is the
 * bottom, whatever the view.
 */
function pushBoxWalls(
  walls: Array<ChartPolygon>,
  chart: Chart,
  f: FrontPlane,
  d: BoxDepth,
  horizontal: boolean,
): void {
  const back = sideOf(f, d, 'back');
  // One the eye is level with is not seen.
  const beside = d.dx === 0 ? undefined : sideOf(f, d, d.dx > 0 ? 'left' : 'right');
  const under = d.dy === 0 ? undefined : sideOf(f, d, 'bottom');
  const floor = horizontal ? beside : d.dy > 0 ? under : undefined;
  const side = horizontal ? under : beside;
  pushWall(walls, back, chart.backWall, chart.backWall?.line);
  const light = (wall: typeof beside): number =>
    wallLight(chart, { rightAngles: true, rotY: d.dx }, wall === beside ? 'side' : 'floor');
  pushWall(walls, side, chart.sideWall, chart.sideWall?.line, light(side));
  pushWall(walls, floor, chart.floor, chart.floor ? chart.floor.line : FLOOR_RULE, light(floor));
}

/** How much further than to a square a box is taken to be turned, in degrees. */
const HAIR = 1e-4;

/**
 * A view turned by just 90, 180 or 270 degrees as Excel prints it (our probe ch21): as if by a
 * hair more, so that the wall at the side stands on the left and the names along the depth on
 * the right. LibreOffice has it so at 180 only.
 */
function turnedPast(view: ChartView3D, { byLibreOffice }: LaidChart): ChartView3D {
  const { rotX, rotY, rightAngles } = view;
  const isSquare = byLibreOffice ? rotY === 180 : rotY > 0 && rotY < 360 && rotY % 90 === 0;
  return isSquare && !rightAngles && Math.abs(rotX) < 90 ? { ...view, rotY: rotY + HAIR } : view;
}

/** How bright the wall beside a 3-D box or its floor is, of its fill: as a bar's side or top is that is turned the same way. */
const wallLight = (
  chart: LaidChart,
  { rightAngles, rotY }: Pick<ChartView3D, 'rightAngles' | 'rotY'>,
  which: 'side' | 'floor',
): number =>
  chart.byLibreOffice
    ? 1
    : which === 'floor'
      ? FACES.top
      : rightAngles && Math.sin((rotY * Math.PI) / 180) < 0
        ? FACES.squareLeft
        : FACES.side;

/** A wall of a 3-D chart, where it is there and has a fill or a rule. */
function pushWall(
  walls: Array<ChartPolygon>,
  points: ReadonlyArray<readonly [number, number]> | undefined,
  { fillHex, fill }: Pick<ChartSurface, 'fillHex' | 'fill'> = {},
  rule: ChartLineStyle | undefined,
  light = 1,
): void {
  const stroke = rule && !rule.none && rule.colorHex ? rule : undefined;
  if (!points || (!fillHex && !fill && !stroke)) return;
  walls.push({
    points,
    ...shadedPaint({ ...(fillHex ? { fillHex } : {}), ...withFill(fill) }, light),
    ...(stroke ? { strokeHex: stroke.colorHex, widthPt: stroke.widthPt ?? 0.75 } : {}),
  });
}

/** One face of a 3-D box: its back wall, or the wall along one side of its front. */
function sideOf(
  f: FrontPlane,
  d: BoxDepth,
  which: 'back' | 'left' | 'right' | 'bottom',
): Array<readonly [number, number]> {
  const { x0, y0, plotW, plotH } = f;
  if (which === 'back') {
    return [
      [x0 + d.dx, y0 + d.dy],
      [x0 + plotW + d.dx, y0 + d.dy],
      [x0 + plotW + d.dx, y0 + plotH + d.dy],
      [x0 + d.dx, y0 + plotH + d.dy],
    ];
  }
  if (which === 'bottom') {
    return [
      [x0, y0],
      [x0 + plotW, y0],
      [x0 + plotW + d.dx, y0 + d.dy],
      [x0 + d.dx, y0 + d.dy],
    ];
  }
  const x = which === 'left' ? x0 : x0 + plotW;
  return [
    [x, y0],
    [x + d.dx, y0 + d.dy],
    [x + d.dx, y0 + plotH + d.dy],
    [x, y0 + plotH],
  ];
}

/**
 * A 3-D box's gridlines: each value's line across the side wall from
 * the front plane and on along the back wall, as Excel rules them — a bar
 * chart's across its bottom whatever the view.
 *
 * @param offsets Each line's distance along the value axis from its start.
 */
function pushBoxGridlines(
  gridlines: Array<ChartPolyline>,
  rule: Omit<ChartPolyline, 'points'>,
  offsets: ReadonlyArray<number>,
  f: FrontPlane,
  d: BoxDepth,
  horizontal: boolean,
): void {
  const { x0, y0, plotW, plotH } = f;
  for (const off of offsets) {
    if (horizontal) {
      const gx = x0 + off;
      gridlines.push({
        points: [
          [gx, y0],
          [gx + d.dx, y0 + d.dy],
          [gx + d.dx, y0 + plotH + d.dy],
        ],
        ...rule,
      });
    } else {
      const gy = y0 + off;
      gridlines.push({
        points:
          d.dx >= 0
            ? [
                [x0, gy],
                [x0 + d.dx, gy + d.dy],
                [x0 + plotW + d.dx, gy + d.dy],
              ]
            : [
                [x0 + d.dx, gy + d.dy],
                [x0 + plotW + d.dx, gy + d.dy],
                [x0 + plotW, gy],
              ],
        ...rule,
      });
    }
  }
}

/** The scale of a value axis over its data, cut into so many intervals at the most: shares of a whole have no room past them. */
function valueScale(
  axis: AxisEnds,
  { low, high, least, percent }: AxisData,
  unpadded: boolean | undefined,
  intervals: number,
): Scale {
  const from = axis.valAxisLogBase === undefined ? low : least;
  return axisScale(axis, from, high, intervals, unpadded || percent ? 0 : 0.05);
}

/** What writes the numbers of a value axis: percentages where it measures shares of a whole. */
function valueWriter(
  data: AxisData | undefined,
  formatCode: string | undefined,
): (v: number) => string {
  if (data?.percent && !formatCode?.includes('%')) return pctLabel;
  return formatterOf(formatCode) ?? formatTick;
}

/** The value at which the category axis crosses the value axis: 0 where it does not say, or a logarithmic one's 1. */
function crossedAt(
  chart: Pick<Chart, 'catAxisCrosses' | 'valAxisLogBase'>,
  { min, max }: Scale,
): number {
  const at = chart.catAxisCrosses;
  if (at === 'min') return min;
  if (at === 'max') return max;
  const unsaid = chart.valAxisLogBase === undefined ? 0 : 1;
  return Math.min(Math.max(at ?? unsaid, min), max);
}

/**
 * The value under which a bar is turned round (§21.2.2.86): where the category axis is said
 * to cross, on a plain axis as on a logarithmic one, so that a bar of -2 that stands on -6 is
 * not and one of 3 that hangs from 5 is (Excel's print of our probe ch21), nor a piece of 5
 * in a stack crossed at 5 while its pieces of 4 are (`stackCross5` of ch23); unsaid zero, or 1.
 */
function turningPoint(chart: Parameters<typeof crossedAt>[0], scale: Scale): number {
  const at = chart.catAxisCrosses ?? (chart.valAxisLogBase === undefined ? 0 : 1);
  return typeof at === 'number' ? at : crossedAt(chart, scale);
}

/** §21.2.2.145 — the plot rectangle's own fill and rule; undefined where it has neither. */
function plotGround(
  { plotFillHex, plotFill, plotLine, plotShadow }: Chart,
  box: Pick<ChartRect, 'x' | 'y' | 'w' | 'h'>,
): ChartRect | undefined {
  if (!plotFillHex && !plotFill && !plotLine?.colorHex) return undefined;
  return {
    ...box,
    ...(plotFillHex ? { fillHex: plotFillHex } : {}),
    ...withFill(plotFill),
    ...withShadow(plotShadow),
    ...(plotLine?.colorHex
      ? {
          strokeHex: plotLine.colorHex,
          strokeWidthPt: plotLine.widthPt ?? 0.75,
          ...(plotLine.dash ? { strokeDash: plotLine.dash } : {}),
        }
      : {}),
  };
}

/** Between the labels of the first value axis and the secondary one outside them, across or up. */
const AXES_APART_PT = 1.5;

function buildFrame(
  chart: LaidChart,
  wPt: number,
  hPt: number,
  measure: MeasureText,
  horizontal: boolean,
  opts: FrameOpts,
): CartesianFrame {
  const rects: Array<ChartRect> = [];
  const polylines: Array<ChartPolyline> = [];
  const gridlines: Array<ChartPolyline> = [];
  const labels: Array<ChartLabel> = [];

  const nCats = catCount(chart);
  const places = categoryPlaces(chart, nCats, opts.depth !== undefined);
  // §21.2.2.9 — a series on the secondary axis is measured against ITS axis, so
  // it is no part of the primary's range and the primary is no part of its.
  const data = opts.data ?? { low: 0, high: 1, least: 1, percent: false };
  const logged = chart.valAxisLogBase !== undefined;
  const valFace = faceOf(chart, 'valAxis');
  const val2Face = faceOf(chart, 'secondaryValAxis');
  const scaleOver = (axisPt: number): Scale =>
    valueScale(
      chart,
      data,
      opts.unpadded,
      intervalsThatFit(axisPt, valFace.sizePt, horizontal, chart),
    );
  const extentPt = opts.axisPt ?? (horizontal ? wPt : hPt);
  const scale = scaleOver(extentPt);
  const fmtVal = valueWriter(data, chart.numberFormat);
  const tickVals = ticks(scale);
  const ends2 = secondaryEnds(chart);
  const scale2Over = (axisPt: number): Scale | undefined =>
    opts.second &&
    valueScale(
      ends2,
      opts.second,
      false,
      intervalsThatFit(axisPt, val2Face.sizePt, horizontal, ends2),
    );
  const scale2 = scale2Over(extentPt);
  const fmtVal2 = valueWriter(opts.second, chart.secondaryNumberFormat);
  const tickVals2 = scale2 && !chart.secondaryValAxisDeleted ? ticks(scale2) : [];

  // §21.2.2.33/§21.2.2.207 — where the category axis crosses the value axis
  // (at zero, unless the file says its minimum, its maximum or a value), and
  // so where its labels stand: beside it there (`nextTo`), or at the low or
  // high end of the value axis. A chart with values below zero has them on
  // its zero line, as Excel and Calc draw it — 47813.xlsx labels its sine and
  // cosine along the middle, where we put them under the plot. They are under the
  // line, over the plot, where it is the plot's top as well: so Excel prints our probe
  // ch15a and Calc our probe ch21. Only an axis said to cross at the maximum has them
  // past the plot.
  const crossValue = crossedAt(chart, scale);
  // A 3-D box seen from below shows no axis along its foot: Excel's PDF draws
  // neither its rule nor its labels, of columns' categories or of bars' values
  // (2026-10-02).
  const fromBelow = (opts.depth?.view.rotX ?? 0) < 0;
  // The head of a table under upright columns names them in the axis' place.
  const table = chart.dataTable && planTable(chart, nCats, horizontal, measure, wPt);
  // §21.2.2.130 — a value axis that runs backwards has its least end over, or right of,
  // the plot, and the names on that side of the axis they stand at (our probe ch15a).
  const back = chart.valAxisReversed === true;
  const [atLeast, atMost] = back ? (['end', 'start'] as const) : (['start', 'end'] as const);
  const labelsAt: 'start' | 'cross' | 'end' | 'none' =
    chart.catAxisDeleted === true ||
    chart.catTickLabelPos === 'none' ||
    (fromBelow && !horizontal) ||
    (table && !horizontal)
      ? 'none'
      : chart.catTickLabelPos === 'low'
        ? atLeast
        : chart.catTickLabelPos === 'high'
          ? atMost
          : crossValue <= scale.min
            ? atLeast
            : chart.catAxisCrosses === 'max'
              ? atMost
              : 'cross';
  const namesPast = labelsAt === 'end' || (labelsAt === 'cross' && back);
  // No <c:cat> means the categories are the point indices, which is what
  // Excel and Calc both label the axis with — an unlabelled category axis
  // leaves the bars standing on nothing.
  // Categories are numbered only where the chart has none: one past the last of
  // them is blank (our probe x9x, three labels under five columns).
  // An axis of dates labels its days, months or years, not its categories.
  const catText =
    places.nameAt ??
    ((c: number): string =>
      chart.categories.length > 0 ? (chart.categories[c] ?? '') : String(c + 1));
  const catFace = faceOf(chart, 'catAxis');
  let widestCat = 0;
  for (const place of places.steps?.[0]?.at ?? places.inOrder)
    widestCat = Math.max(widestCat, widthIn(measure, catText(place), catFace));
  // §21.2.2.115 — the outer levels of a category axis labelled on several,
  // each a row of its own under the categories' labels (a column chart's).
  const groupLevels = horizontal ? [] : (chart.categoryGroups ?? []);

  // §21.2.2.33 — the value axis lies where it crosses the category axis: at
  // the first category, unless the file says the last — and the first is at
  // the far end of an axis that runs backwards. dataValidationTableRange.xlsx
  // ranks its counties top down and reads their values along the top, as
  // Excel and Calc draw it; we drew them along the foot.
  const valAtEnd =
    chart.catAxisReversed === true
      ? chart.valAxisCrosses !== 'max'
      : chart.valAxisCrosses === 'max';
  // §21.2.2.40 — a deleted value axis labels nothing, and keeps no room to.
  // §21.2.2.207 — nor does one whose labels stand nowhere; `low` and `high` put
  // them beside the first category and the last, wherever the axis lies.
  const valLabelled =
    chart.valAxisDeleted !== true && chart.valTickLabelPos !== 'none' && !(fromBelow && horizontal);
  const valLabelsAtEnd =
    chart.valTickLabelPos === 'low'
      ? chart.catAxisReversed === true
      : chart.valTickLabelPos === 'high'
        ? chart.catAxisReversed !== true
        : valAtEnd;
  const title = titleLines(chart, wPt, measure);
  const legend = buildLegendBlock(chart, wPt, hPt, measure);
  const has2 = scale2 !== undefined && !chart.secondaryValAxisDeleted;
  const title2Pt = has2 ? axisTitleBand(chart, 'secondaryValAxisTitle', !horizontal, measure) : 0;
  // It crosses the category axis of its own series: at the last of them, across the plot
  // from the primary one, or at the first; and its labels stand beside it or, as it says, at
  // the first or the last category (our probe ch23). LibreOffice runs both groups one way.
  const back2 = chart.byLibreOffice ? chart.catAxisReversed === true : isSecondReversed(chart);
  const far2 = (chart.secondaryValAxisCrosses === undefined) !== back2;
  const labels2At = chart.secondaryValTickLabelPos;
  const labelled2 = has2 && labels2At !== 'none';
  const labels2Far = labels2At === 'low' ? back2 : labels2At === 'high' ? !back2 : far2;
  const tick2H = labelled2 && horizontal ? lineDepth(val2Face.sizePt) : 0;
  const roomed = chart.byLibreOffice ? ticks : valuesRoomed;
  const tick2W =
    labelled2 && !horizontal
      ? Math.max(0, ...roomed(scale2).map((v) => widthIn(measure, fmtVal2(v), val2Face))) +
        sideGap(val2Face.sizePt)
      : 0;
  // A bar chart's value labels stand centred under their ticks along the
  // foot, so the last one reaches half its width past the plot's end: room is
  // kept for it inside the frame, or "80" is cut in two by the frame's edge.
  const tickHalf = (v: number | undefined): number =>
    horizontal && valLabelled && v !== undefined ? widthIn(measure, fmtVal(v), valFace) / 2 : 0;
  const [firstTick, lastTick] = back
    ? [tickVals.at(-1), tickVals[0]]
    : [tickVals[0], tickVals.at(-1)];
  const lastTickHalf = tickHalf(lastTick);
  const catLabelW = Math.min(wPt * 0.4, widestCat + sideGap(catFace.sizePt));
  const tickLabelW = valLabelled
    ? Math.max(0, ...roomed(scale).map((v) => widthIn(measure, fmtVal(v), valFace))) +
      sideGap(valFace.sizePt)
    : 0;
  // Two axes on one side stand one outside the other, the secondary one with its labels past
  // the labels of the first. LibreOffice prints them over each other.
  const isBesideFirst = (far: boolean): boolean =>
    !chart.byLibreOffice && valLabelled && valLabelsAtEnd === far;
  const together = (first: number, second: number): number =>
    chart.byLibreOffice || first === 0 || second === 0
      ? Math.max(first, second)
      : first + AXES_APART_PT + second;
  // The left of the plot holds the axis that stands upright, the foot of it
  // the one that lies along — the value axis in a column chart, the category
  // axis in a bar chart, each with its labels and its title. Sizing the left
  // by the value ticks whatever the direction ran a bar chart's category names
  // out past the frame (dataValidationTableRange.xlsx's "Grays Harbor" beside
  // ticks no wider than "80"). A name is given at most two fifths of the width.
  // The category labels take room only where they stand at the plot's edge;
  // on the zero line they stand inside it.
  const leftTitle = horizontal ? 'catAxisTitle' : 'valAxisTitle';
  const footTitle = horizontal ? 'valAxisTitle' : 'catAxisTitle';
  const own = innerPlot(chart, wPt, hPt);
  const outer = outerSides(chart, wPt, hPt);
  const sides: PlotSides = outer ?? {
    left: legend.leftWidth,
    right: legend.rightWidth,
    top: titleHeight(title, chart) + legend.topHeight,
    foot: legend.bottomHeight,
  };
  // A side holds the legend or a title, and then labels, or labels alone, or
  // nothing: a chart keeps the least room round its labels, more round a bare
  // plot, and half a line where the last of the value labels stands at its end.
  const barePt = outer ? plotBoxInset(chart) : PLOT_MARGIN_PT;
  const upLabel = 5 + 0.61 * valFace.sizePt;
  const upValues = !horizontal && valLabelled ? upLabel : 0;
  const margin = outer ? sideMargin : marginOf(chart);
  const leftTitleBand = axisTitleBand(chart, leftTitle, true, measure);
  const leftTitlePt = outer ? 0 : leftTitleBand;
  const tableEdge = tableMargins(chart, horizontal);
  const leftMargin = (bandPt: number, titlePt: number): number => {
    const firstHalf = horizontal && labelsAt !== 'start' ? tickHalf(firstTick) : 0;
    const labelsPt = horizontal
      ? labelsAt === 'start'
        ? catLabelW
        : 0
      : together(valLabelsAtEnd ? 0 : tickLabelW, labels2Far ? 0 : tick2W);
    return Math.max(
      margin(bandPt, labelsPt, firstHalf > 0 ? PLOT_MARGIN_PT : barePt, titlePt) + firstHalf,
      table ? margin(bandPt, table.namesPt, 0, titlePt) + tableEdge.left - LABEL_MARGIN_PT : 0,
    );
  };
  // LibreOffice leaves the title of the secondary axis where it is.
  const title2Far = chart.byLibreOffice === true || far2;
  const title2Room = chart.byLibreOffice || outer || horizontal ? 0 : title2Pt;
  const left = leftMargin(sides.left, leftTitlePt + (title2Far ? 0 : title2Room));
  const lastHalf = horizontal && labelsAt === 'end' ? 0 : lastTickHalf;
  const rightMargin = (bandPt: number, titlePt: number): number =>
    margin(
      bandPt,
      horizontal
        ? labelsAt === 'end'
          ? catLabelW
          : 0
        : together(valLabelsAtEnd ? tickLabelW : 0, labels2Far ? tick2W : 0) +
            (chart.byLibreOffice ? title2Pt : 0),
      lastHalf > 0 ? PLOT_MARGIN_PT : barePt,
      titlePt,
    ) + lastHalf;
  const right = wPt - rightMargin(sides.right, title2Far ? title2Room : 0);
  const valDepth = horizontal && valLabelled ? lineDepth(valFace.sizePt) : 0;
  const footTitleBand = axisTitleBand(chart, footTitle, false, measure);
  const footTitlePt = outer ? 0 : footTitleBand;
  const upLeast = Math.max(barePt, upValues);

  // §21.2.2.25 — the names along a column chart's foot, fitted to its columns;
  // and its columns to them, where the first of them, turned, would run out of
  // the chart: the plot begins further in.
  const fitNames = (width: number): FittedNames =>
    fitAxisNames({
      text: catText,
      count: places.count,
      steps: places.steps,
      sizePt: catFace.sizePt,
      width: (t) => widthIn(measure, t, catFace),
      slot: width * places.slot,
      angleDeg: chart.catLabelAngleDeg,
      step: chart.catLabelStep,
      fromEnd: chart.catAxisReversed === true,
      roomPt:
        own && labelsAt === 'start'
          ? Math.max(own.y0 - legend.bottomHeight - footTitlePt, lineDepth(catFace.sizePt))
          : hPt / 2,
    });
  const planeIn = (room: FrontPlane): BoxPlane | undefined =>
    opts.depth && boxPlane(opts.depth, room, places.count, horizontal, chart.byLibreOffice);
  const frontW = (width: number): number => {
    const height = Math.max(1, hPt - sides.top - sides.foot - footTitlePt);
    return planeIn({ x0: 0, y0: 0, plotW: width, plotH: height })?.front.plotW ?? width;
  };
  let names: FittedNames | undefined;
  let [nameX0, nameX1] = [left, right];
  // Where the first and the last category stand on the plot's edges, a side
  // without the values' labels keeps room for half of the name there too: 13.6pt
  // for a "d" (our probe x9u).
  const overEdge = (side: 0 | 1): number => {
    const bare =
      side === 0
        ? (tick2W === 0 || labels2Far) && (valLabelsAtEnd || !valLabelled)
        : (tick2W === 0 || !labels2Far) && !(valLabelsAtEnd && valLabelled);
    if (!bare || !places.edges || names?.angleDeg !== 0) return 0;
    const lines = names.shown.find((s) => s.index === places.edges![side])?.lines ?? [];
    const half = lines.reduce((m, l) => Math.max(m, widthIn(measure, l, catFace)), 0) / 2;
    return half > 0 ? half + PLOT_MARGIN_PT - barePt : 0;
  };
  if (!horizontal && labelsAt !== 'none') {
    names = fitNames(own?.plotW ?? frontW(Math.max(1, right - left)));
    for (let pass = 0; pass < 3 && !own; pass++) {
      const [clearFrom, clearTo] = roomForNames(
        names,
        (t) => widthIn(measure, t, catFace),
        catFace.sizePt,
        namesPast,
        places.shareOf,
        [nameX0, nameX1],
        [
          margin(sides.left, 0, LABEL_MARGIN_PT, leftTitlePt),
          wPt - margin(sides.right, 0, LABEL_MARGIN_PT),
        ],
      );
      const from = Math.max(clearFrom, left + overEdge(0));
      const to = Math.min(clearTo, right - overEdge(1));
      if (from <= nameX0 + 0.01 && to >= nameX1 - 0.01) break;
      [nameX0, nameX1] = [Math.max(nameX0, from), Math.min(nameX1, to)];
      names = fitNames(frontW(Math.max(1, nameX1 - nameX0)));
    }
  }
  const nameDepth = names?.depthPt ?? 0;
  // The table takes its room under the plot, or under the values' labels there.
  const tabled = table?.fit((own ? own.plotW : right - left) + lastTickHalf);
  const tableDrop = tabled && horizontal ? (valLabelsAtEnd ? 0 : valDepth) + tableEdge.apart : 0;
  const topMargin = (bandPt: number, titlePt: number): number =>
    margin(
      bandPt,
      horizontal
        ? together(valLabelsAtEnd ? valDepth : 0, labels2Far ? tick2H : 0)
        : labelsAt === 'end'
          ? nameDepth + groupLevels.length * lineHeight(catFace.sizePt)
          : 0,
      upLeast,
      titlePt,
    );
  const lyingTitle2Pt = horizontal && !outer ? title2Pt : 0;
  const top = topMargin(sides.top, title2Far ? lyingTitle2Pt : 0);
  const footMargin = (bandPt: number, titlePt: number): number =>
    tabled
      ? margin(bandPt, tableDrop + tabled.room.heightPt, upLeast, titlePt) +
        tableEdge.foot -
        LABEL_MARGIN_PT
      : margin(
          bandPt,
          horizontal
            ? together(valLabelsAtEnd ? 0 : valDepth, labels2Far ? 0 : tick2H)
            : labelsAt === 'start'
              ? nameDepth + groupLevels.length * lineHeight(catFace.sizePt)
              : 0,
          upLeast,
          titlePt,
        );
  const foot = footMargin(sides.foot, footTitlePt + (title2Far ? 0 : lyingTitle2Pt));
  const room: FrontPlane = own ?? {
    x0: nameX0,
    y0: foot,
    plotW: Math.max(1, nameX1 - nameX0),
    plotH: Math.max(1, hPt - top - foot),
  };
  // §21.2.2.15 — a 3-D chart's plot is a box reaching back from its front
  // plane, and the front plane is what its axes measure.
  const { front = room, depth } = planeIn(room) ?? {};
  const { x0, y0, plotW, plotH } = front;
  const [boxX0, boxY0] = [x0 + Math.min(0, depth?.dx ?? 0), y0 + Math.min(0, depth?.dy ?? 0)];
  const [boxW, boxH] = [plotW + Math.abs(depth?.dx ?? 0), plotH + Math.abs(depth?.dy ?? 0)];
  // How finely the axis is cut goes by its own length, which is known only here. Excel
  // cuts an upright one before it knows of a table, of names that turn and of an axis that
  // shows no labels: over what the plot would have beside values and one line of names.
  const cutEarly =
    !own && !horizontal && !chart.byLibreOffice && (labelsAt === 'none' || labelsAt === 'start');
  const firstRoom = (): number => {
    const oneLine = lineDepth(catFace.sizePt) + groupLevels.length * lineHeight(catFace.sizePt);
    return (
      hPt -
      margin(sides.top, 0, Math.max(barePt, upLabel)) -
      margin(sides.foot, names?.angleDeg === 0 ? nameDepth : oneLine, upLeast, footTitlePt)
    );
  };
  const axisPt = horizontal ? plotW : plotH + (cutEarly ? firstRoom() - room.plotH : 0);
  const stands = scaleOver(axisPt).step === scale.step && scale2Over(axisPt)?.step === scale2?.step;
  if (opts.axisPt === undefined && !stands)
    return buildFrame(chart, wPt, hPt, measure, horizontal, { ...opts, axisPt });
  const plain = chart.byLibreOffice === true;
  // An axis of a box stands at its front or at its back, whichever is further out on the
  // side it is at: Excel's PDF of columns turned to 340° labels their values up the back of
  // the box, of bars their categories, and its print of our probe ch23 has those on the
  // right, and an axis over the plot, at the back of a box that is turned the usual way. So
  // does LibreOffice. Along the foot an axis is at the front, or not shown at all.
  const inFront = { dx: 0, dy: 0 };
  const uprightAt = (atEnd: boolean): { readonly dx: number; readonly dy: number } =>
    depth && (atEnd ? depth.dx > 0 : depth.dx < 0) ? depth : inFront;
  const lyingAt = (atEnd: boolean): { readonly dx: number; readonly dy: number } =>
    depth && atEnd && depth.dy > 0 ? depth : inFront;
  const [valueSide, categorySide] = horizontal ? [lyingAt, uprightAt] : [uprightAt, lyingAt];
  const alongAxis = (v: number): number => placeOf(v, scale, back) * (horizontal ? plotW : plotH);
  // What stands on nothing begins, on a logarithmic axis, where the other axis crosses it, or
  // as a share of a whole at the foot (our probe ch15a).
  const nothing = data.percent ? scale.min : crossValue;
  const valueOffset = (v: number): number => alongAxis(logged && v <= 0 ? nothing : v);
  // Bars grow from where the category axis crosses: zero, or the end of the
  // axis nearest it — bars over 93…97 grow up from 91, the bottom of their axis.
  const zeroOffset = valueOffset(crossValue);

  // §21.2.2.145 — the plot rectangle's own fill and rule, drawn UNDER the
  // gridlines and the data. Chart_Plot_BorderLine_Style.docx rules its plot in
  // a heavy orange dash-dot and we drew nothing around it at all.
  const plotBackground = plotGround(chart, { x: boxX0, y: boxY0, w: boxW, h: boxH });

  pushChartTitle(labels, title, wPt, hPt, chart, measure);
  const sheet = [wPt, hPt] as const;
  const upAxis = { middle: y0 + plotH / 2, length: plotH };
  // The titles of the axes stand at the chart's edge, or where the plot was sized
  // as far from its labels as they would from there.
  const sized = (own ?? outer) !== undefined;
  const titled = (
    role: AxisTitleRole,
    side: AxisTitleSide,
    automatic: number,
    plotPt: number,
    roomFor: (bandPt: number, titlePt: number) => number,
    titlePt: number,
  ): void => {
    const [chartPt, axis] = side === 'foot' || side === 'head' ? [hPt, lying] : [wPt, upAxis];
    const room = { side, plotPt, margin: roomFor, titlePt, chartPt };
    const beside = sized ? besideSizedPlot(chart, role, room, measure) : automatic;
    pushAxisTitle(labels, chart, role, { side, beside, ...axis }, sheet, measure);
  };
  const lying = { middle: x0 + plotW / 2, length: plotW };
  // A title of the secondary axis on the same side is outside these.
  const past2 = (upright: boolean): number => (title2Far || upright === horizontal ? 0 : title2Pt);
  const [leftAt, footAt] = [legend.leftWidth + past2(true), legend.bottomHeight + past2(false)];
  titled(leftTitle, 'left', leftAt, boxX0, leftMargin, leftTitleBand);
  titled(footTitle, 'foot', footAt, boxY0, footMargin, footTitleBand);

  const valUnits = valueUnits(scale, chart.valAxisMarks, valueOffset);
  const valMinorGrid = chart.valAxisMarks?.minorGridLine;
  if (valMinorGrid && !valMinorGrid.none && !depth) {
    const rule = minorGridStroke(valMinorGrid);
    pushGridlines(gridlines, rule, betweenMajors(valUnits), front, horizontal ? 'x' : 'y');
  }
  // A 3-D box's gridlines run round its walls, drawn apart below; the labels
  // stand where the value axis does.
  if (!chart.gridLine?.none && !depth) {
    const rule = gridStroke(chart.gridLine);
    pushGridlines(gridlines, rule, valUnits.major, front, horizontal ? 'x' : 'y');
  }
  if (valLabelled) {
    const edge = valueSide(valLabelsAtEnd);
    (horizontal ? pushLyingLabels : pushUprightLabels)(
      labels,
      tickVals.map(fmtVal),
      valUnits.major,
      valFace,
      {
        x: x0 + edge.dx + (!horizontal && valLabelsAtEnd ? plotW : 0),
        y: y0 + edge.dy + (horizontal && valLabelsAtEnd ? plotH : 0),
        atEnd: valLabelsAtEnd,
        inBox: depth !== undefined,
        plain,
      },
    );
  }
  // §21.2.2.100 — the category axis's own gridlines, where its ticks fall: at
  // each boundary between categories, from the plot's first edge to its last,
  // as Excel prints x8n (down each side of its three columns); or, where the
  // value axis crosses at the categories (§21.2.2.34 midCat), through each of
  // them, as LibreOffice rules StructuredRefs-lots-with-lookups's line; an axis
  // of dates at the dates it labels. Not round a 3-D box.
  const catSpan = horizontal ? plotH : plotW;
  const named = places.steps
    ? (names?.shown.map((n) => n.index) ?? stepWithRoom(places, catFace.sizePt, catSpan).at)
    : undefined;
  const catShares = places.unitsAt(chart.catAxisMarks?.markSkip ?? 1, named);
  const catUnits: AxisUnits = {
    major: catShares.major.map((share) => share * catSpan),
    minor: catShares.minor.map((share) => share * catSpan),
  };
  const catMinorGrid = chart.catAxisMarks?.minorGridLine;
  const catAcross = horizontal ? 'y' : 'x';
  if (catMinorGrid && !catMinorGrid.none && !depth) {
    const rule = minorGridStroke(catMinorGrid);
    pushGridlines(gridlines, rule, betweenMajors(catUnits), front, catAcross);
  }
  if (chart.catGridLine && !chart.catGridLine.none && !depth)
    pushGridlines(gridlines, gridStroke(chart.catGridLine), catUnits.major, front, catAcross);
  const walls: Array<ChartPolygon> = [];
  if (depth) {
    pushBoxWalls(walls, chart, front, depth, horizontal);
    if (valMinorGrid && !valMinorGrid.none) {
      const rule = minorGridStroke(valMinorGrid);
      pushBoxGridlines(gridlines, rule, betweenMajors(valUnits), front, depth, horizontal);
    }
    if (!chart.gridLine?.none) {
      const rule = gridStroke(chart.gridLine);
      pushBoxGridlines(gridlines, rule, valUnits.major, front, depth, horizontal);
    }
  }

  // The secondary axis, on the plot's right or, of lying bars, over it; what stands on
  // nothing begins where its own category axis crosses it.
  const cross2 = scale2 && crossedAt(ends2, scale2);
  const nothing2 = opts.second?.percent ? scale2?.min : cross2;
  const at2 = (v: number): number =>
    placeOf(
      ends2.valAxisLogBase !== undefined && v <= 0 ? nothing2! : v,
      scale2!,
      chart.secondaryValAxisReversed,
    ) * (horizontal ? plotW : plotH);
  if (scale2 && has2) {
    const units = valueUnits(scale2, chart.secondaryValAxisMarks, at2);
    const outOf = (far: boolean): number =>
      isBesideFirst(far)
        ? (far ? 1 : -1) * ((horizontal ? valDepth : tickLabelW) + AXES_APART_PT)
        : 0;
    const placeAt = (far: boolean): { readonly x: number; readonly y: number } =>
      horizontal
        ? { x: x0, y: y0 + (far ? plotH : 0) + outOf(far) }
        : { x: x0 + (far ? plotW : 0) + outOf(far), y: y0 };
    if (labelled2) {
      (horizontal ? pushLyingLabels : pushUprightLabels)(
        labels,
        tickVals2.map(fmtVal2),
        tickVals2.map(at2),
        val2Face,
        { ...placeAt(labels2Far), atEnd: labels2Far, plain },
      );
    }
    pushAxis(polylines, {
      ...placeAt(far2),
      lengthPt: horizontal ? plotW : plotH,
      upright: !horizontal,
      out: far2 ? 1 : -1,
      line: chart.secondaryValAxisLine,
      marks: chart.secondaryValAxisMarks,
      units,
      sizePt: val2Face.sizePt,
    });
    const [side, bandPt, outPt, room2] = horizontal
      ? title2Far
        ? (['head', sides.top, hPt - boxY0 - boxH, topMargin] as const)
        : (['foot', legend.bottomHeight, boxY0, footMargin] as const)
      : title2Far
        ? (['right', legend.rightWidth, wPt - boxX0 - boxW, rightMargin] as const)
        : (['left', legend.leftWidth, boxX0, leftMargin] as const);
    titled('secondaryValAxisTitle', side, bandPt, outPt, room2, title2Pt);
  }

  const catLength = horizontal ? plotH : plotW;
  const slot = catLength * places.slot;
  // Where the labels stand across the axis: beside the plot's start, on the
  // crossing, or beside its end.
  const across =
    labelsAt === 'start' ? 0 : labelsAt === 'end' ? (horizontal ? plotW : plotH) : zeroOffset;
  const isAtEnd = (offset: number): boolean => offset >= (horizontal ? plotW : plotH) - 1e-6;
  const namesEdge = categorySide(isAtEnd(across));
  if (horizontal && labelsAt !== 'none') {
    // Names up the side of lying bars: every Nth where there is no room for all,
    // from where the axis starts — its far end when it runs backwards, so the
    // first category is labelled whichever way it reads.
    for (const c of stepWithRoom(places, catFace.sizePt, catLength, chart.catLabelStep).at) {
      const cat = catText(c);
      if (!cat) continue;
      const gap = sideGap(catFace.sizePt);
      labels.push({
        text: cat,
        x: x0 + across + (namesPast ? gap : -gap) + namesEdge.dx,
        y:
          y0 +
          places.shareOf(c) * catLength -
          sideDrop(catFace.sizePt, { inBox: depth !== undefined, plain }) +
          namesEdge.dy,
        ...catFace,
        align: namesPast ? 'left' : 'right',
      });
    }
  }
  for (const { index, lines } of names?.shown ?? []) {
    lines.forEach((text, at) => {
      const line = { at, of: lines.length };
      const by = { inBox: depth !== undefined, plain };
      const anchor = placeName(names!, catFace.sizePt, namesPast, line, by);
      labels.push({
        text,
        x: x0 + places.shareOf(index) * catLength + anchor.x + namesEdge.dx,
        y: y0 + across + anchor.y + namesEdge.dy,
        ...catFace,
        align: anchor.align,
        ...(names!.angleDeg !== 0 ? { rotationDeg: names!.angleDeg } : {}),
      });
    });
  }
  // Each outer level's groups, centred under the categories they span, a
  // rule between one group and the next running through the rows.
  if (labelsAt !== 'none') {
    groupLevels.forEach((groups, level) => {
      const out = nameDepth + (level + (namesPast ? 0.2 : 0.8)) * lineHeight(catFace.sizePt);
      const rowY = y0 + across + (namesPast ? out : -out);
      const ruleY = rowY + catFace.sizePt * (namesPast ? 1 : -0.4);
      groups.forEach((group, i) => {
        const end = Math.min(nCats, groups[i + 1]?.start ?? nCats);
        if (end <= group.start) return;
        labels.push({
          text: group.label,
          x: x0 + places.shareOf((group.start + end - 1) / 2) * catLength,
          y: rowY,
          ...catFace,
          align: 'center',
        });
        if (i > 0) {
          polylines.push({
            points: [
              [x0 + places.shareOf(group.start - 0.5) * catLength, y0 + across],
              [x0 + places.shareOf(group.start - 0.5) * catLength, ruleY],
            ],
            strokeHex: GRID_COLOR,
            widthPt: 0.75,
          });
        }
      });
    });
  }

  // Each axis where it crosses the other: the one that lies at the plot's foot,
  // on the other's zero or at its far end, the upright one at the side, each at the back
  // of a 3-D box where that is the outer edge.
  const [valEdge, catEdge] = [valueSide(valAtEnd), categorySide(isAtEnd(zeroOffset))];
  const valueAxis: PlacedAxis = {
    x: x0 + (horizontal || !valAtEnd ? 0 : plotW) + valEdge.dx,
    y: y0 + (horizontal && valAtEnd ? plotH : 0) + valEdge.dy,
    lengthPt: horizontal ? plotW : plotH,
    upright: !horizontal,
    out: valAtEnd ? 1 : -1,
    line: chart.valAxisLine,
    marks: chart.valAxisMarks,
    units: valUnits,
    sizePt: valFace.sizePt,
  };
  const categoryAxis: PlacedAxis = {
    x: x0 + (horizontal ? zeroOffset : 0) + catEdge.dx,
    y: y0 + (horizontal ? 0 : zeroOffset) + catEdge.dy,
    lengthPt: catSpan,
    upright: horizontal,
    out: standPast(undefined, chart.catAxisCrosses, back) ? 1 : -1,
    line: chart.catAxisLine,
    marks: table && !horizontal ? undefined : chart.catAxisMarks,
    units: catUnits,
    sizePt: catFace.sizePt,
  };
  pushAxis(polylines, horizontal ? categoryAxis : valueAxis);
  if (!fromBelow) pushAxis(polylines, horizontal ? valueAxis : categoryAxis);
  // Columns hanging from the head of a box have the rule of their axis along its front too.
  if (catEdge.dy > 0 && !horizontal && !plain && !chart.catAxisDeleted)
    pushAxis(polylines, { ...categoryAxis, x: x0, y: y0 + zeroOffset, marks: undefined });
  const sink: MarkerSink = { marks: [], wedges: [] };
  tabled?.emit(
    { rects, labels, polylines, ...sink },
    { left: x0, right: x0 + plotW + lastTickHalf, top: y0 - tableDrop },
  );
  legend.emit({ rects, labels, polylines, ...sink });

  return {
    x0,
    y0,
    plotW,
    plotH,
    nCats,
    slot,
    inOrder: places.inOrder,
    alongOf: (c) => (places.placeOf(c) ?? 0) * catLength,
    curveAt: (x, second) => places.curveAt(x, runsBackIn(chart, second)) * catLength,
    horizontal,
    first: {
      at: valueOffset,
      zero: zeroOffset,
      turnsUnder: turningPoint(chart, scale),
      stackTurnsUnder: data.percent ? (logged ? nothing : 0) : turningPoint(chart, scale),
    },
    ...(scale2
      ? {
          second: {
            at: at2,
            zero: at2(cross2!),
            turnsUnder: turningPoint(ends2, scale2),
            stackTurnsUnder: !opts.second?.percent
              ? turningPoint(ends2, scale2)
              : ends2.valAxisLogBase === undefined
                ? 0
                : nothing2!,
          },
        }
      : {}),
    rects,
    polylines,
    gridlines,
    ...(plotBackground ? { plotBackground } : {}),
    labels,
    sink,
    ...(depth ? { depth, walls } : {}),
  };
}

// ── the table under the plot ─────────────────────────────────────────────────
/** A chart's data table before the plot is laid out. */
interface PlannedTable {
  /** How wide the column of its names is. */
  readonly namesPt: number;
  /** …and the table with its columns `width` wide together. */
  readonly fit: (width: number) => {
    readonly room: DataTableRoom;
    readonly emit: (ink: LegendInk, at: DataTablePlace) => void;
  };
}

/** How far a table stands from the chart's edges, and from the labels of values over it. */
function tableMargins(
  chart: LaidChart,
  horizontal: boolean,
): { readonly left: number; readonly foot: number; readonly apart: number } {
  if (chart.byLibreOffice) return { left: 5, foot: 4.4, apart: 0 };
  return horizontal
    ? { left: PLOT_MARGIN_PT, foot: PLOT_MARGIN_PT, apart: 7.55 }
    : { left: 17, foot: 5, apart: 0 };
}

/**
 * How much of its column a heading leaves free, in points, each of its letters taken for
 * as many whole points as hold it. That fits the 32 headings of our probes ch15b and ch16
 * in Excel for Mac, at 10 and at 18 pt (more than 1.06, at most 1.67); no share of the
 * column and no distance off the text's own width does.
 */
const TABLE_HEAD_SPARE = 1.37;

/** How much narrower than its column a cell's text is held in LibreOffice, in points. Not measured. */
const TABLE_CELL_SPARE_LIBRE_OFFICE = 1;

/** How much higher the text of a table stands in its line than an axis' labels, in shares of its size. */
const TABLE_TEXT_RISE = { byExcel: 0.055, byLibreOffice: 0.097 };

/**
 * §21.2.2.54 `c:dTable` — a chart's table: its rows as Excel for Mac prints our probe
 * ch7b, those of standing stacks and of lying clusters from the last series, as they
 * stand in the plot. LibreOffice has them in order.
 */
function planTable(
  chart: LaidChart,
  nCats: number,
  horizontal: boolean,
  measure: MeasureText,
  wPt: number,
): PlannedTable {
  const table = chart.dataTable!;
  const plain = chart.byLibreOffice === true;
  const face = faceOf(chart, 'dataTable');
  const widthOf = (t: string): number => widthIn(measure, t, face);
  // Beside lying bars whose axis runs backwards the columns still run as the file has them.
  const at = (column: number): number =>
    horizontal && chart.runsBack ? nCats - 1 - column : column;
  const columns = Array.from({ length: nCats }, (_, c) => at(c));
  const keys = chart.series.map((s, i) => seriesKey(chart, s, i));
  const order = chart.series.map((_, i) => i);
  const stacked = chart.grouping === 'stacked' || chart.grouping === 'percentStacked';
  if (!plain && (horizontal ? !stacked : standsStacked(chart))) order.reverse();
  const nameOf = (c: number): string =>
    chart.categories.length > 0 ? (chart.categories[c] ?? '') : String(c + 1);
  const { over, under } = faceLine(face);
  const rise = plain ? TABLE_TEXT_RISE.byLibreOffice : TABLE_TEXT_RISE.byExcel;
  const linePt = over + under;
  const lineKeys = keys.some((e) => e.line);
  const digitPt = [...'0123456789'].reduce((most, digit) => Math.max(most, widthOf(digit)), 0.01);
  const wholeWidthOf = (text: string): number =>
    [...text].reduce((sum, char) => sum + Math.ceil(widthOf(char) - 1e-6), 0);
  const nameLines = (name: string): ReadonlyArray<string> =>
    plain
      ? [name]
      : wrapWithin(
          name,
          Math.max(
            face.sizePt,
            nameRoom({ table, lineKeys, linePt, byLibreOffice: plain, chartPt: wPt }),
          ),
          widthOf,
        );
  // A heading that does not fit its column goes on in another line, broken in a word where
  // it must. A value does so in LibreOffice; in Excel it stays on one line, and what it has
  // beyond the characters its column holds is cut.
  const ask = (columnPt: number): DataTableAsk => {
    const sparePt = Math.max(face.sizePt, columnPt - TABLE_CELL_SPARE_LIBRE_OFFICE);
    const headPt = plain ? sparePt : Math.max(face.sizePt, columnPt - TABLE_HEAD_SPARE);
    const chars = Math.max(1, Math.floor(columnPt / digitPt + 1e-6));
    const value = (series: ChartSeries, column: number): ReadonlyArray<string> => {
      const c = sameAsFirst(chart, series, column, nCats);
      return plain
        ? wrapWithin(tableCell(chart, series, c), sparePt, widthOf)
        : [[...tableCell(chart, series, c, chars)].slice(0, chars).join('')];
    };
    return {
      table,
      heads: columns.map((c) => wrapWithin(nameOf(c), headPt, plain ? widthOf : wholeWidthOf)),
      rows: order.map((i) => ({
        name: nameLines(keys[i]!.name),
        cells: columns.map((c) => value(chart.series[i]!, c)),
      })),
      apart: horizontal,
      lineKeys,
      linePt,
      overPt: over - rise * face.sizePt,
      byLibreOffice: plain,
      chartPt: wPt,
      widthOf,
    };
  };
  return {
    namesPt: dataTableRoom(ask(Infinity)).namesPt,
    fit: (width) => {
      const own = ask(width / nCats);
      const room = dataTableRoom(own);
      return {
        room,
        emit: (ink, place) => {
          const { left, right, top } = place;
          const edges = columns.map((_, i) => left + ((right - left) * i) / nCats);
          const stroke = tableStroke(table.line);
          if (stroke) {
            for (const points of dataTableRules(table, room, place, edges))
              ink.polylines.push({ points, ...stroke });
          }
          const line = (cells: DataTableRow['cells'], y: number, height: number): void =>
            cells.forEach((lines, column) => {
              const x = left + ((right - left) * (column + 0.5)) / nCats;
              const first = baselineIn(own, y, height, lines.length);
              lines.forEach((text, n) => {
                if (text)
                  ink.labels.push({ text, x, y: first - n * own.linePt, ...face, align: 'center' });
              });
            });
          line(own.heads, top, room.headPt);
          let rowTop = top - room.headPt;
          own.rows.forEach(({ name, cells }, i) => {
            const height = room.rowPts[i]!;
            const y = baselineIn(own, rowTop, height, name.length);
            const from = left - room.namesPt;
            if (table.keys) {
              // Beside the first line of the name.
              const mid = rowTop - (height - (name.length - 1) * own.linePt) / 2;
              const { atPt, widthPt: w, heightPt: h } = room.key;
              pushKey(
                ink,
                keys[order[i]!]!,
                { x: from + atPt, y: mid - h / 2, w, h, mid },
                face.sizePt,
              );
            }
            // The lines of a long name stand in the middle of the longest of them.
            const widths = name.map(widthOf);
            const widest = Math.max(...widths);
            name.forEach((text, n) => {
              const x = from + room.nameAtPt + (widest - widths[n]!) / 2;
              ink.labels.push({ text, x, y: y - n * own.linePt, ...face, align: 'left' });
            });
            line(cells, rowTop, height);
            rowTop -= height;
          });
        },
      };
    },
  };
}

/**
 * A point's value as its cell prints it, `''` where it has none, or none that is
 * available: Excel and LibreOffice leave the cell of an `#N/A` empty.
 *
 * @param chart  The chart.
 * @param series The series.
 * @param c      The point's index.
 * @param chars  How many characters the cell holds, which General is rounded to; absent, as many as it takes.
 * @returns The text.
 */
function tableCell(chart: Chart, series: ChartSeries, c: number, chars?: number): string {
  if (c >= series.values.length || series.blanks?.includes(c)) return '';
  if (series.notAvailable?.includes(c)) return '';
  const value = series.values[c] ?? 0;
  if (chars !== undefined && isGeneral(cellFormatOf(chart, series, c)))
    return generalOf(value, chars);
  // The room a format leaves beside a number (`_)`) is no word of its own.
  return inCellFormat(chart, series, c, value, undefined).trim();
}

/**
 * General in `chars` characters, the sign among them; in as many more as its shortest
 * form takes where that is longer. Excel has 123456 as "1E+05" and 98765 as it is where
 * three are seen of either.
 */
function generalOf(value: number, chars: number): string {
  const most = GENERAL_LABEL_CHARS + (value < 0 ? 1 : 0);
  for (let n = Math.min(chars, most); n <= most; n++) {
    const text = generalRenderings(value, n, true).next().value;
    if (text !== undefined) return text;
  }
  return String(value);
}

/** The place of each category along its axis, in shares of the plot. */
interface CategoryPlaces {
  /** How many places the axis has: a category's each, or a day, month or year's. */
  readonly count: number;
  /** One place's width. */
  readonly slot: number;
  /** The middle of a place, counted from the axis' start. */
  readonly shareOf: (place: number) => number;
  /** …and of the place a category stands at; `undefined` off the axis. */
  readonly placeOf: (category: number) => number | undefined;
  /** …and of a curve through a series, which counts the categories 1, 2, 3 or goes by their dates. */
  readonly curveAt: (x: number, isBack: boolean) => number;
  /** The categories that have one, in the order they stand in. */
  readonly inOrder: ReadonlyArray<number>;
  /**
   * Where the axis is marked, in shares of the plot: at each category, or at the
   * boundary before it, and at the plot's end; at every so manieth of them, or for
   * an axis of dates at the places named.
   */
  readonly unitsAt: (skip: number, named?: ReadonlyArray<number>) => AxisUnits;
  /** What a place of an axis of dates is called, and the steps its names may stand apart. */
  readonly nameAt?: (place: number) => string;
  readonly steps?: ReadonlyArray<NameStep>;
  /** Whether its names count from the far end. */
  readonly fromEnd: boolean;
  /** The places on the plot's two edges, where the axis is crossed at its categories. */
  readonly edges?: readonly [number, number];
}

/**
 * Where the categories of a chart stand along their axis.
 *
 * Each has a slot of its own and stands in the middle of it; or, where the value
 * axis crosses at the categories (§21.2.2.34 `midCat`), they run from one end of
 * the plot to the other, the first and the last on its edges and their bars cut
 * in two there, and one alone at the start: Excel for Mac's probe x9u. An axis of
 * dates has a slot for each day, month or year from its first to its last, and a
 * category stands in its own.
 *
 * @param chart The chart, its categories turned round where its axis is.
 * @param nCats How many categories it has.
 * @param boxed Whether it is drawn in a 3-D box, whose axis crosses between them.
 */
function categoryPlaces(
  chart: Pick<LaidChart, 'dateAxis' | 'crossBetween' | 'catAxisReversed' | 'ahead'>,
  nCats: number,
  boxed: boolean,
): CategoryPlaces {
  const dates = chart.dateAxis && dateScale(chart.dateAxis, chart.ahead);
  const count = dates?.count ?? nCats;
  const onEdges = chart.crossBetween === 'midCat' && !boxed;
  const slot = 1 / (onEdges ? Math.max(1, count - 1) : count);
  // Turned round, the categories are already in the order they are drawn in;
  // dates are not, nor does one alone show which way it runs.
  const back = chart.catAxisReversed === true && (dates !== undefined || (onEdges && count === 1));
  const shareOf = (place: number): number => {
    const share = (place + (onEdges ? 0 : 0.5)) * slot;
    return back ? 1 - share : share;
  };
  const every = Array.from({ length: nCats }, (_, c) => c);
  const format = formatterOf(chart.dateAxis?.numberFormat, chart.dateAxis?.date1904);
  const called = new Map<number, string>();
  return {
    count,
    slot,
    shareOf,
    placeOf: dates
      ? (c) => {
          const place = dates.placeOf(c);
          return place === undefined ? undefined : shareOf(place);
        }
      : shareOf,
    curveAt: (x, isBack) => shareOf(dates ? dates.placeAt(x) : isBack ? count - x : x - 1),
    inOrder: dates ? dates.inOrder : every,
    unitsAt: (skip, named) => {
      // In slots from where the axis starts, which one that runs backwards does
      // at the plot's far end.
      const last = onEdges ? Math.max(1, count - 1) : count;
      const share = (slots: number): number =>
        chart.catAxisReversed === true ? 1 - slots * slot : slots * slot;
      const from = named ?? Array.from({ length: Math.ceil(last / skip) }, (_, i) => i * skip);
      const end = chart.catAxisReversed === true ? 0 : 1;
      const major = [...from.filter((p) => p < last).map(share), end];
      // Halfway between two marks, and at the plot's end; where the names of an
      // axis of dates stand further apart than its units, at each unit, or where
      // those are too many to be told apart, at as many as fill the plot.
      const nth = Math.ceil(count / MOST_MINOR_UNITS);
      const minor =
        named && named.length < count
          ? Array.from({ length: Math.ceil(count / nth) }, (_, i) => share(i * nth))
          : from.filter((p) => p + skip / 2 < last).map((p) => share(p + skip / 2));
      return { major, minor: [...minor, end] };
    },
    ...(dates
      ? {
          nameAt: (place) => {
            const known = called.get(place);
            if (known !== undefined) return known;
            const serial = dates.serialAt(place);
            const name = format?.(serial) ?? String(serial);
            called.set(place, name);
            return name;
          },
          steps: dates.steps,
        }
      : {}),
    fromEnd: chart.catAxisReversed === true && !dates,
    ...(onEdges ? { edges: back ? [count - 1, 0] : [0, count - 1] } : {}),
  };
}

/**
 * The names an axis has room for one above another, up the side of lying bars or
 * where none are drawn: every so manieth, as many as fit.
 *
 * @param places   The axis' places.
 * @param sizePt   The names' size.
 * @param lengthPt The axis' length.
 * @param stated   The step their author gave them.
 */
function stepWithRoom(
  places: CategoryPlaces,
  sizePt: number,
  lengthPt: number,
  stated?: number,
): NameStep {
  const { count, steps } = places;
  const slot = Math.max(places.slot * lengthPt, 0.01);
  const dated = steps?.find((s) => s.apart * slot >= sizePt * 1.4) ?? steps?.at(-1);
  if (dated) return dated;
  const apart = stated ?? Math.max(1, Math.ceil((sizePt * 1.4) / slot));
  const at: Array<number> = [];
  for (let i = 0; i < count; i += apart) at.push(places.fromEnd ? count - 1 - i : i);
  return { at, apart };
}

const pctLabel = (v: number): string => `${Math.round(v * 100)}%`;

/** The characters Excel gives a number in General, its sign apart: as many as a cell. */
const GENERAL_LABEL_CHARS = 11;

/** What a point's label shows: its own switches, its series' or the chart's. */
export const labelsOf = (
  chart: Chart,
  series: ChartSeries,
  idx: number,
): ChartDataLabels | undefined =>
  atPoint(series.pointDataLabels, idx) ?? series.dataLabels ?? chart.dataLabels;

/** Whether any point of a chart may have a label. */
export const labelsAnything = (chart: Chart): boolean =>
  chart.showValues === true ||
  chart.dataLabels !== undefined ||
  chart.series.some((s) => s.dataLabels ?? s.pointDataLabels ?? s.pointLabels);

/**
 * A point's value as its data label prints it (c:dLbls/showVal): in the labels'
 * own number format, else in the format of the cell it came from, never in the
 * axis'. Excel for Mac labels our probe x9y's General cells 1250 and 3750.5 beside
 * a $4,000 axis, and its currency cells $1,250 beside a plain one. A chart that
 * was not read from a file knows of no cells, and its labels follow its axis.
 */
const fmtDataLabel = (chart: Chart, series: ChartSeries, c: number, v: number): string =>
  inCellFormat(chart, series, c, v, labelsOf(chart, series, c)?.numberFormat);

function inCellFormat(
  chart: Chart,
  series: ChartSeries,
  c: number,
  v: number,
  own: string | undefined,
): string {
  const code = own ?? cellFormatOf(chart, series, c);
  if (code !== undefined && !isGeneral(code)) return formatterOf(code)?.(v) ?? String(v);
  return generalToWidth(String(v), (t) => t.replace('-', '').length <= GENERAL_LABEL_CHARS);
}

/** The number format of a point's cell, or of its series', or of its axis. */
const cellFormatOf = (chart: Chart, series: ChartSeries, c: number): string | undefined =>
  atPoint(series.pointNumberFormats, c)?.formatCode ??
  series.numberFormat ??
  (series.secondaryAxis ? chart.secondaryNumberFormat : chart.numberFormat);

/** Whether a number format is General, or unsaid. */
const isGeneral = (code: string | undefined): boolean =>
  code === undefined || code.trim().toLowerCase() === 'general';

// The axis's own number format (§21.2.2.121), as a tick/label formatter. The
// code grammar is the cells' (§18.8.31), so `"$"#,##0` prints $1,000 on the
// axis exactly as it does in the cell the value came from.
const CHART_FORMAT_ID = 1_000_000;
const formatterCache = new WeakMap<Chart, ((v: number) => string) | null>();

/**
 * A tick formatter for a number format code — made per scene and not kept: a
 * cache by code would grow with every code every document ever named.
 *
 * @param code     The format code.
 * @param date1904 Whether its dates count from 1904.
 * @returns What writes a number in it, or `undefined` without a code.
 */
export function formatterOf(
  code: string | undefined,
  date1904 = false,
): ((v: number | string) => string) | undefined {
  if (code === undefined) return undefined;
  const formats = new Map([[CHART_FORMAT_ID, code]]);
  return (v) => applyNumberFormat(String(v), CHART_FORMAT_ID, formats, date1904);
}

function chartValueFormatter(chart: Chart): ((v: number) => string) | undefined {
  const hit = formatterCache.get(chart);
  if (hit !== undefined) return hit ?? undefined;
  const made = formatterOf(chart.numberFormat) ?? null;
  formatterCache.set(chart, made);
  return made ?? undefined;
}

/**
 * Whole percentages that add up to a hundred, as Excel labels a pie's slices:
 * each share's floor, and the points still missing given to the slices with
 * the largest remainders — 10, 20 and 15 of 45 read 22%, 45% and 33% in
 * Excel's PDF, where rounding each one reads 22, 44 and 33.
 *
 * @param values The slices' values, a slice that is not positive drawing none.
 * @param total  Their sum.
 * @returns Each slice's whole percentage.
 */
function wholePercents(values: ReadonlyArray<number>, total: number): Array<number> {
  const exact = values.map((v) => (v > 0 && total > 0 ? (v / total) * 100 : 0));
  const out = exact.map((e) => Math.floor(e));
  let missing = 100 - out.reduce((a, b) => a + b, 0);
  const byRemainder = exact
    .map((e, i) => ({ i, rest: e - (out[i] ?? 0) }))
    .filter(({ i }) => (values[i] ?? 0) > 0)
    .sort((a, b) => b.rest - a.rest || a.i - b.i);
  for (const { i } of byRemainder) {
    if (missing <= 0) break;
    out[i] = (out[i] ?? 0) + 1;
    missing--;
  }
  return out;
}

/** A point, as its label names it. */
interface LabelledPoint {
  readonly series: ChartSeries;
  /** Which of the chart's series that is. */
  readonly order: number;
  readonly idx: number;
  /** Its share of the series, where the chart is one of shares and has it worked out. */
  readonly percentage?: string;
}

/** A number as a label prints one that has no format of its own. */
const generalLabel = (v: number): string =>
  generalToWidth(String(v), (t) => t.replace('-', '').length <= GENERAL_LABEL_CHARS);

/** What one field of a label prints of its point. */
function labelWord(chart: Chart, point: LabelledPoint, field: ChartLabelField): string {
  const { series, order, idx } = point;
  switch (field) {
    case 'seriesName':
      return series.name ?? legendSeriesName(series, order);
    case 'categoryName':
      // Of a scatter's point, its x.
      return chart.type === 'scatter'
        ? generalLabel(xOf(series, idx))
        : (chart.categories[sameAsFirst(chart, series, idx, catCount(chart))] ?? String(idx + 1));
    case 'xValue':
      return generalLabel(xOf(series, idx));
    case 'percentage': {
      if (point.percentage !== undefined) return point.percentage;
      const sizes = series.values.map(Math.abs);
      const total = sizes.reduce((sum, v) => sum + v, 0);
      return total > 0 ? `${String(wholePercents(sizes, total)[idx] ?? 0)}%` : '';
    }
    default:
      return fmtDataLabel(chart, series, idx, series.values[idx] ?? 0);
  }
}

/**
 * §21.2.2.49 — the text of a point's data label: what its author typed, its
 * fields filled in, or the parts its series' switches turn on, in Excel's order —
 * series name, category name, value, percentage, a bubble's size — joined by its separator. One
 * that states none is ", ", and a new line between a slice's name and its share alone, as Excel
 * for Mac prints our probe ch2. LIBRE_OFFICE-100610-0.pptx's five pies show the 4, 6, 3
 * and 6 they ask for, 45540_classic_Footer.xlsx its functions' names over their
 * shares, and a pie whose labels show nothing — or that has none — shows nothing,
 * as Excel's.
 *
 * @returns The label; undefined, or empty, where the point has none.
 */
export function pointLabelText(chart: Chart, point: LabelledPoint): string | undefined {
  const word = (field: ChartLabelField): string => labelWord(chart, point, field);
  const typed = atPoint(point.series.pointLabels, point.idx);
  if (typed) {
    return typed.parts
      ? typed.parts.map((part) => (typeof part === 'string' ? part : word(part.field))).join('')
      : typed.text;
  }
  const labels = labelsOf(chart, point.series, point.idx);
  const parts: Array<string> = [];
  if (labels?.showSerName) parts.push(word('seriesName'));
  if (labels?.showCatName) parts.push(word('categoryName'));
  if (labels?.showVal ?? chart.showValues) parts.push(word('value'));
  // Only a pie has shares.
  const hasShare = labels?.showPercent === true && chart.type === 'pie';
  if (hasShare) parts.push(word('percentage'));
  if (labels?.showBubbleSize && chart.bubbles) {
    parts.push(generalLabel(point.series.bubbleSizes?.[point.idx] ?? 0));
  }
  const isNameAndShare = hasShare && labels.showCatName === true && parts.length === 2;
  const separator = labels?.separator ?? (isNameAndShare ? '\n' : ', ');
  return parts.length > 0 ? parts.join(separator) : undefined;
}

/** Where a data label stands: at a point, or at the end of its bar, and on which side. */
interface LabelSpot {
  readonly at: readonly [number, number];
  readonly side: 'above' | 'below' | 'left' | 'right' | 'centre';
  /** How far off the box round its text stands. */
  readonly gap: number;
  /** How far under the middle its baseline lies, of its size: see LABEL_BASELINE_DROP. */
  readonly drop?: number;
}

/**
 * How far a data label's box stands off the point of a line or a scatter, and off the
 * end of a column, where LibreOffice is followed: Excel's go by {@link LABEL_GAP_PT}.
 */
const POINT_LABEL_GAP = 6.6;
const BAR_LABEL_GAP = 2.8;
/** How much further left than so one stands from halfway across the end of a 3-D bar that lies. */
const LYING_LABEL_LEFT_3D = 1.6;
/** How far under the middle of its bar a label's baseline lies in LibreOffice, of its size… */
const LABEL_BASELINE_DROP = 0.387;
/** …and in 3-D. */
const LABEL_BASELINE_DROP_3D = 0.35;

/** Where a label's lines stand by a spot, and what turns about their middle. */
interface SetLabel {
  readonly lines: ReadonlyArray<ChartLabel>;
  /** Where the words begin, a key before them. */
  readonly wordsAt: number;
  readonly box: PlacedBox;
}

/** The lines of a data label as Excel has them: see `chart-label-box.ts`. */
function setInBox(
  texts: ReadonlyArray<string>,
  face: ReturnType<typeof labelFace>,
  { at: [x, y], side, gap }: LabelSpot,
  keyPt: number,
  measure: MeasureText,
): SetLabel {
  const { rows, half, height } = labelRows(texts, face, (text) => widthIn(measure, text, face));
  const [padX, padY] = LABEL_BOX_PT;
  const [width, high] = [2 * half + keyPt + 2 * padX, height + 2 * padY];
  const left = side === 'right' ? x + gap : side === 'left' ? x - gap - width : x - width / 2;
  const top = side === 'above' ? y + gap + high : side === 'below' ? y - gap : y + high / 2;
  const wordsAt = left + padX + keyPt;
  const align = side === 'right' ? 'left' : side === 'left' ? 'right' : 'center';
  const lines = rows.map((row): ChartLabel => {
    const from = wordsAt + half + row.left;
    // One line keeps to its point in a reader's own face; several keep their middle.
    const kept = texts.length > 1 ? 'center' : align;
    const over = kept === 'left' ? 0 : kept === 'right' ? row.width : row.width / 2;
    return { text: row.text, x: from + over, y: top - high / 2 + row.base, ...face, align: kept };
  });
  return { lines, wordsAt, box: { left, top, width, height: high } };
}

/** …and as LibreOffice's profile has them. */
function setPlainly(
  texts: ReadonlyArray<string>,
  face: ReturnType<typeof labelFace>,
  { at: [x, y], side, gap, drop = LABEL_BASELINE_DROP }: LabelSpot,
  keyPt: number,
  measure: MeasureText,
): SetLabel {
  const pitch = lineHeight(face.sizePt);
  const last = (texts.length - 1) * pitch;
  const [across, up] = [gap + LABEL_INSET_PT[0], gap + LABEL_INSET_PT[1]];
  const ascent = lineAscent(face.sizePt);
  // Its key and its words stand where its words alone would.
  const aside = side === 'left' ? 0 : side === 'right' ? keyPt : keyPt / 2;
  const first =
    side === 'above'
      ? y + up + (pitch - ascent) + last
      : side === 'below'
        ? y - up - ascent
        : y + last / 2 - drop * face.sizePt;
  const lines = texts.map(
    (text, k): ChartLabel => ({
      text,
      x: (side === 'right' ? x + across : side === 'left' ? x - across : x) + aside,
      y: first - k * pitch,
      ...face,
      align: side === 'right' ? 'left' : side === 'left' ? 'right' : 'center',
    }),
  );
  const widest = mostOf(lines, (l) => widthIn(measure, l.text, l));
  return {
    lines,
    wordsAt: lines[0]!.x - (side === 'right' ? 0 : side === 'left' ? widest : widest / 2),
    box: keyedBox(lines, measure, LABEL_PADS, keyPt),
  };
}

/**
 * Print a point's label where the chart has it, or where its author moved it to;
 * and there, where its series asks for such lines, tie it back to its point.
 */
function pushPointLabel(
  {
    labels,
    polylines,
  }: {
    readonly labels: Array<ChartLabel>;
    readonly polylines: Array<ChartPolyline>;
  },
  chart: LaidChart,
  point: LabelledPoint,
  spot: LabelSpot,
  [wPt, hPt]: readonly [number, number],
  measure: MeasureText,
): void {
  const text = pointLabelText(chart, point);
  if (!text) return;
  const face = labelFace(chart, point.series, point.idx);
  const shown = labelsOf(chart, point.series, point.idx);
  const key = shown?.showLegendKey ? labelKey(chart, point) : undefined;
  const keyRoom = key && roomOfKey(chart, key, face);
  const set = (chart.byLibreOffice ? setPlainly : setInBox)(
    text.split('\n'),
    face,
    spot,
    keyRoom?.roomPt ?? 0,
    measure,
  );
  const whole = key && keyRoom ? keyedLines(set.lines, key, keyRoom, set.wordsAt) : set.lines;
  const turned = turnedLabel(whole, set.box, shown?.angleDeg ?? 0, spot.side);
  const place = atPoint(point.series.pointLabelPlacements, point.idx);
  const held = (own: ReadonlyArray<ChartLabel>): ReadonlyArray<ChartLabel> =>
    chart.byLibreOffice ? own : heldInside(own, [wPt, hPt], measure, keyRoom?.roomPt);
  if (!place?.x && !place?.y) {
    labels.push(...held(turned));
    return;
  }
  const { dx, dy } = moveOf(
    place,
    keyedBox(turned, measure, LABEL_PADS, keyRoom?.roomPt),
    wPt,
    hPt,
  );
  const moved = held(turned.map((line) => movedBy(line, dx, dy)));
  labels.push(...moved);
  if (!shown?.showLeaderLines) return;
  const box = keyedBox(moved, measure, LABEL_PADS, keyRoom?.roomPt);
  const [x, y] = spot.at;
  const to = [
    Math.min(Math.max(x, box.left), box.left + box.width),
    Math.min(Math.max(y, box.top - box.height), box.top),
  ] as const;
  // One that would be no longer than a label's own distance is not drawn.
  if (Math.hypot(to[0] - x, to[1] - y) <= spot.gap + LABEL_INSET_PT[0]) return;
  polylines.push(...leaderLine(shown, {}, [[x, y], to]));
}

/**
 * A label that would leave its chart, as far inside as its box takes: Excel for Mac
 * prints the last one of `keysLine` in our probe ch21 so, 3.47 pt from the chart's edge.
 * LibreOffice lets it out.
 */
function heldInside(
  lines: ReadonlyArray<ChartLabel>,
  [wPt, hPt]: readonly [number, number],
  measure: MeasureText,
  keyPt?: number,
): ReadonlyArray<ChartLabel> {
  const { left, top, width, height } = keyedBox(lines, measure, POINT_LABEL_PADS, keyPt);
  const [right, foot] = [left + width, top - height];
  const dx = left < 0 ? -left : Math.min(wPt - right, 0);
  const dy = top > hPt ? hPt - top : Math.max(-foot, 0);
  return dx === 0 && dy === 0 ? lines : lines.map((line) => movedBy(line, dx, dy));
}

/** The box of a label's lines, and of a key as wide as `keyPt` before the first of them. */
function keyedBox(
  lines: ReadonlyArray<ChartLabel>,
  measure: MeasureText,
  pads: BoxPads,
  keyPt = 0,
): PlacedBox {
  const box = textBox(lines, measure, pads);
  if (keyPt === 0) return box;
  const turn = ((lines[0]?.rotationDeg ?? 0) * Math.PI) / 180;
  const [back, down] = [-keyPt * Math.cos(turn), -keyPt * Math.sin(turn)];
  return {
    left: box.left + Math.min(0, back),
    top: box.top + Math.max(0, down),
    width: box.width + Math.abs(back),
    height: box.height + Math.abs(down),
  };
}

/** A line of a label moved, with the key drawn before it. */
const movedBy = (line: ChartLabel, dx: number, dy: number): ChartLabel => ({
  ...line,
  x: line.x + dx,
  y: line.y + dy,
  ...(line.ground ? { ground: groundAt(line.ground, ([x, y]) => [x + dx, y + dy]) } : {}),
});

/** What is drawn under a label where `put` has its points; a square stays level, and as large. */
function groundAt(
  { polygons, rects, polylines, marks, wedges }: ChartGround,
  put: (at: readonly [number, number]) => readonly [number, number],
): ChartGround {
  const shape = <T extends { readonly points: ChartPolyline['points'] }>(own: T): T => ({
    ...own,
    points: own.points.map(put),
  });
  return {
    polygons: polygons.map(shape),
    rects: rects.map((r) => {
      const [x, y] = put([r.x + r.w / 2, r.y + r.h / 2]);
      return { ...r, x: x - r.w / 2, y: y - r.h / 2 };
    }),
    polylines: polylines.map(shape),
    marks: marks.map(shape),
    wedges: wedges.map((w) => {
      const [cx, cy] = put([w.cx, w.cy]);
      return { ...w, cx, cy };
    }),
  };
}

/** The room of a label's key in the face of its words. */
const roomOfKey = (
  chart: LaidChart,
  key: Omit<LegendEntry, 'name'>,
  face: TextFace,
): LabelKeyRoom =>
  labelKeyRoom({
    sizePt: face.sizePt,
    linePt: lineOf(face),
    isLine: key.line !== undefined && !chart.bubbles,
    byLibreOffice: chart.byLibreOffice === true,
  });

/** How wide and how high a box is that is turned. */
function turnedSize(
  { width, height }: { readonly width: number; readonly height: number },
  angleDeg: number,
): { width: number; height: number } {
  const turn = (angleDeg * Math.PI) / 180;
  const [cos, sin] = [Math.abs(Math.cos(turn)), Math.abs(Math.sin(turn))];
  return { width: width * cos + height * sin, height: width * sin + height * cos };
}

/** Lines turned together about a point. */
function turnedAbout(
  lines: ReadonlyArray<ChartLabel>,
  [cx, cy]: readonly [number, number],
  angleDeg: number,
): ReadonlyArray<ChartLabel> {
  if (angleDeg === 0) return lines;
  const turn = (angleDeg * Math.PI) / 180;
  const [cos, sin] = [Math.cos(turn), Math.sin(turn)];
  const put = ([px, py]: readonly [number, number]): readonly [number, number] => {
    const [dx, dy] = [px - cx, py - cy];
    return [cx + dx * cos - dy * sin, cy + dx * sin + dy * cos];
  };
  return lines.map((line) => {
    const [x, y] = put([line.x, line.y]);
    const ground = line.ground && groundAt(line.ground, put);
    return { ...line, x, y, rotationDeg: angleDeg, ...(ground ? { ground } : {}) };
  });
}

/** A point's label turned: its box, as much higher or wider as it then is, stands off the point as before. */
function turnedLabel(
  lines: ReadonlyArray<ChartLabel>,
  box: PlacedBox,
  angleDeg: number,
  side: LabelSpot['side'],
): ReadonlyArray<ChartLabel> {
  if (angleDeg === 0) return lines;
  const about = [box.left + box.width / 2, box.top - box.height / 2] as const;
  const { width, height } = turnedSize(box, angleDeg);
  const [wider, higher] = [(width - box.width) / 2, (height - box.height) / 2];
  const dx = side === 'right' ? wider : side === 'left' ? -wider : 0;
  const dy = side === 'above' ? higher : side === 'below' ? -higher : 0;
  return turnedAbout(lines, about, angleDeg).map((line) => movedBy(line, dx, dy));
}

/** A line between a pie's label and its slice that states no look: as the axes' are. */
const autoLeader = (chart: Chart): ChartLineStyle => chart.automatic?.axisLine ?? {};

/** `c:leaderLines` — a line from a point to its label, as the labels state it. */
function leaderLine(
  labels: ChartDataLabels | undefined,
  auto: ChartLineStyle,
  points: ChartPolyline['points'],
): Array<ChartPolyline> {
  const { colorHex, widthPt, none, dash } = labels?.leaderLine ?? {};
  if (none) return [];
  return [
    {
      points,
      strokeHex: colorHex ?? auto.colorHex ?? LABEL_COLOR,
      widthPt: widthPt ?? auto.widthPt ?? 0.75,
      ...(dash && dash !== 'solid' ? { strokeDash: dash } : {}),
    },
  ];
}

/** The middle line of a bar on the page: from where it stands, to where it ends; `forth`, whether that is up or to the right. */
interface LabelledBar {
  readonly base: readonly [number, number];
  readonly end: readonly [number, number];
  readonly forth: boolean;
}

const barAlong = (horizontal: boolean, across: number, base: number, end: number): LabelledBar => ({
  base: horizontal ? [base, across] : [across, base],
  end: horizontal ? [end, across] : [across, end],
  forth: end >= base,
});

/**
 * §21.2.2.48 — where a bar's label stands: past its end, or in the middle of a
 * stack's, unless its own `c:dLblPos` or its series' has it inside the end, at
 * the base or in the middle.
 *
 * @param bar      The bar: where along the chart it is, and where it starts and ends.
 * @param of       What it is a bar of.
 * @param of.plain Whether LibreOffice is followed.
 */
function barLabelSpot(
  position: ChartLabelPosition | undefined,
  { base, end, forth }: LabelledBar,
  {
    horizontal,
    stacked,
    plain,
  }: { readonly horizontal: boolean; readonly stacked: boolean; readonly plain: boolean },
): LabelSpot {
  const [out, back] = horizontal ? (['right', 'left'] as const) : (['above', 'below'] as const);
  const gap = !plain ? LABEL_GAP_PT : horizontal ? 0 : BAR_LABEL_GAP;
  if (position === 'inEnd') return { at: end, side: forth ? back : out, gap };
  if (position === 'inBase') return { at: base, side: forth ? out : back, gap };
  if (position === 'ctr' || stacked) {
    return { at: [(base[0] + end[0]) / 2, (base[1] + end[1]) / 2], side: 'centre', gap };
  }
  return { at: end, side: forth ? out : back, gap };
}

/** §21.2.2.48 — the side of its point a line's or a scatter's label stands on: the right. */
const POINT_LABEL_SIDES: Partial<Record<ChartLabelPosition, LabelSpot['side']>> = {
  t: 'above',
  b: 'below',
  l: 'left',
  ctr: 'centre',
};

/** Where a point's own label says it stands, or its series' labels do. */
const positionOf = (
  chart: Chart,
  series: ChartSeries,
  idx: number,
): ChartLabelPosition | undefined =>
  atPoint(series.pointLabelPlacements, idx)?.position ?? labelsOf(chart, series, idx)?.position;

/**
 * The labels of a line's or a scatter's points.
 *
 * @param order  Which of the chart's series they are of.
 * @param run    Which of its points each is…
 * @param points …and where that stands.
 * @param gapOf  How far from there its label's box stands: clear of a bubble.
 */
function pushPointLabels(
  into: { readonly labels: Array<ChartLabel>; readonly polylines: Array<ChartPolyline> },
  chart: LaidChart,
  order: number,
  run: ReadonlyArray<number>,
  points: ReadonlyArray<readonly [number, number]>,
  size: readonly [number, number],
  measure: MeasureText,
  gapOf: (idx: number) => number,
): void {
  const series = chart.series[order]!;
  for (const [k, at] of points.entries()) {
    const idx = run[k]!;
    const position = positionOf(chart, series, idx);
    const side = (position && POINT_LABEL_SIDES[position]) ?? 'right';
    pushPointLabel(
      into,
      chart,
      { series, order, idx },
      { at, side, gap: gapOf(idx) },
      size,
      measure,
    );
  }
}

/** How far the box of a line's or a scatter's label stands off its point: clear of its marker. */
const pastMarker =
  (chart: LaidChart, order: number, isMarked: boolean) =>
  (idx: number): number => {
    if (chart.byLibreOffice) return POINT_LABEL_GAP;
    const series = markedAt(chart.series[order]!, idx);
    const marker = isMarked ? drawnMarker(chart, series, order, '') : undefined;
    return LABEL_GAP_PT + (marker?.sizePt ?? UNMARKED_PT) / 2;
  };

// ─── bar / column chart (clustered, stacked, percentStacked) ────────────────
/**
 * §21.2.2.198 `c:ser/c:spPr/a:ln` — a bar's own outline, as the stroke fields a
 * {@link ChartRect} carries. Chart_BorderLine_Style.docx outlines each of its
 * series in a colour and dash of its own, and drawing bars unstroked lost all
 * of it.
 *
 * @param series The series the bar belongs to.
 * @param idx    The point it stands for, whose own rule comes first.
 * @returns The stroke fields, or an empty object when the series has no rule.
 */
function barOutline(series: ChartSeries, idx?: number): Partial<ChartRect> {
  const ln = lineAt(series, idx);
  if (!ln || ln.none === true || !ln.colorHex) return {};
  return {
    strokeHex: ln.colorHex,
    strokeWidthPt: ln.widthPt ?? 0.75,
    ...(ln.dash && ln.dash !== 'solid' ? { strokeDash: ln.dash } : {}),
  };
}

/** Where a stacked bar ends: its two sides along the categories' axis, and its value's offset. */
interface BarEnd {
  readonly from: number;
  readonly to: number;
  readonly at: number;
}

/**
 * §21.2.2.176 — a stack's series lines: from the far corner of each bar's end to the near
 * one of the same series' in the next stack, as Excel for Mac prints our probe ch7b. A
 * point without a value is passed over (inferred).
 */
function pushSeriesLines(
  chart: LaidChart,
  f: CartesianFrame,
  into: Layer,
  group: PlotGroup,
  ends: ReadonlyMap<number, ReadonlyArray<BarEnd>>,
): void {
  const own = drawnTogether(chart, group);
  const stroke = own?.seriesLine && groupStroke(own.seriesLine);
  if (!stroke) return;
  const { horizontal } = f;
  for (const bars of ends.values()) {
    const place = (along: number, at: number): readonly [number, number] =>
      horizontal ? [f.x0 + at, along] : [along, f.y0 + at];
    const inOrder = [...bars].sort((a, b) => a.from - b.from);
    for (const [i, next] of inOrder.entries()) {
      const bar = inOrder[i - 1];
      if (!bar) continue;
      const line = [place(bar.to, bar.at), place(next.from, next.at)];
      for (const points of cutToBox(line, squareOf(f))) into.polylines.push({ points, ...stroke });
    }
  }
}

/** What a group's series draw together, beside their own shapes. */
const drawnTogether = (chart: Chart, group: PlotGroup): ChartLineGroup | undefined =>
  chart.lineGroups?.find(
    (g) => (g.of ?? 'line') === group.type && (g.secondaryAxis === true) === group.second,
  );

/** The axis a group's values are measured along. */
const runOf = (f: CartesianFrame, { second }: PlotGroup): ValueRun =>
  (second ? f.second : undefined) ?? f.first;

/** What a group of series is painted into. */
type Layer = {
  readonly [TKind in keyof ScenePieces]-?: Array<NonNullable<ScenePieces[TKind]>[number]>;
};

/** How a plot's series are drawn: over which frame, of which size. */
interface Drawing {
  readonly chart: LaidChart;
  readonly f: CartesianFrame;
  readonly size: readonly [number, number];
  readonly measure: MeasureText;
  /** A layer of its own over all that is drawn so far, and under what is drawn after. */
  readonly layerOver: () => Layer;
}

/**
 * How much of a category's slot one bar of a group is wide.
 *
 * §21.2.2.75 — the gap between slots is a percentage of one bar's width,
 * whatever the grouping. A stack is one bar wide: the slot holds it and its
 * gap. A flat 15% of padding each side made every stack 0.7 of its slot,
 * where Excel's own PDF gives one of `gapWidth="150"` 0.4 (2026-10-02) —
 * WithChartSheet.xlsx's stood nearly twice as wide as Calc draws them.
 * A cluster's slot holds its bars and the gap. Guessing a flat 15%
 * padding gave every bar 0.63 of its slot — 57362.xlsx asks for 219 and got
 * bars 2.6× the reference's — and a further 10% shaved off the bar was a
 * leftover from before the gap was read: dataValidationTableRange.xlsx asks
 * for `gapWidth="0"`, where both references draw bars that touch.
 * §21.2.2.131 — and the bars of a cluster lie `overlap` percent of a width
 * over each other, or apart where it is negative: Excel's PDF of three
 * series at `overlap="-27"` steps them 1.27 widths apart, each a 5.73rd of
 * the slot at `gapWidth="219"` (2026-10-02).
 */
function barShareOf({ stacked, members, gapPercent, overlapPercent }: PlotGroup): number {
  const beside = stacked ? 0 : members.length - 1;
  return 1 / (1 + beside * (1 - overlapPercent / 100) + gapPercent / 100);
}

/**
 * The bars of one group: side by side in their category's slot or on each other, each
 * from where the category axis is crossed; in a 3-D box, as solids. Those of another
 * group stand over them in slots of their own, as LibreOffice draws our probe ch21.
 */
function drawBars({ chart, f, size, measure }: Drawing, group: PlotGroup, into: Layer): void {
  const { horizontal } = f;
  const { stacked, members } = group;
  const run = runOf(f, group);
  const lengthPt = horizontal ? f.plotW : f.plotH;
  const view = chart.bar3D;
  const { sinX, sinY } = view ? sinesOf(view) : { sinX: 0, sinY: 0 };
  // A day's bar on an axis of years would be too thin to see.
  const barW = Math.max(f.slot * barShareOf(group), chart.dateAxis ? LEAST_BAR_PT : 0);
  // In 3-D the bars are gathered and drawn back to front once all are placed.
  const boxes: Array<BarBox> = [];
  const shapes = chart.series.map(({ barShape }) => {
    const shape = barShape ?? view?.shape ?? 'box';
    // LibreOffice has none that are cut off.
    if (!chart.byLibreOffice || !shape.endsWith('ToMax')) return shape;
    return shape === 'coneToMax' ? 'cone' : 'pyramid';
  });
  // A bar runs from `base` to `end`, and it or its stack to `own`, from where the axis is crossed.
  const put = (rect: ChartRect, s: number, base: number, end: number, own: number): void => {
    if (f.depth) boxes.push({ rect, shape: shapes[s]!, base, end, own });
    else into.rects.push(cutToPlot(rect, f));
  };
  const values: Array<{
    readonly point: LabelledPoint;
    readonly spot: LabelSpot;
    readonly lift: readonly [number, number];
  }> = [];
  const drop = f.depth ? { drop: LABEL_BASELINE_DROP_3D } : {};
  const plain = chart.byLibreOffice === true;
  const labelled = labelsAnything(chart);
  const plots = chart.series.map((series) => pointPlots(chart, series));
  // How far the bars of a cluster stand from each other; those of a stack are in one place.
  const pitch = stacked ? 0 : barW * (1 - group.overlapPercent / 100);
  const clusterW = barW + (members.length - 1) * pitch;
  // An axis that runs backwards turns the bars of a cluster round with their categories.
  const turnIn = (b: number): number =>
    runsBackIn(chart, group.second) ? members.length - 1 - b : b;
  // Where each series' bar ends in each stack, and the two sides of the bar there.
  const ends = new Map<number, Array<BarEnd>>();

  if (stacked) {
    const stood = stoodSeries(chart, group, f.nCats);
    const zero = run.at(0);
    for (const c of f.inOrder) {
      const along = (horizontal ? f.y0 : f.x0) + f.alongOf(c) - barW / 2;
      const [low, high] = extentOf(stood.map(({ top }) => top[c]!)) ?? [0, 0];
      for (const { order: s, base, top } of stood) {
        if (plots[s]!(c) !== 'value') continue;
        const series = chart.series[s]!;
        const at = run.at(top[c]!);
        ends.set(s, [...(ends.get(s) ?? []), { from: along, to: along + barW, at }]);
        const held = heldOnAxis(run.at(base[c]!), at, lengthPt);
        if (!held) continue;
        const [o0, o1] = held;
        const lo = Math.min(o0, o1);
        const span = Math.abs(o1 - o0);
        const look = barLook(chart, series, s, c, run.stackTurnsUnder);
        const whole = run.at((series.values[c] ?? 0) >= 0 ? high : low) - zero;
        const rect = horizontal
          ? { x: f.x0 + lo, y: along, w: span, h: barW }
          : { x: along, y: f.y0 + lo, w: barW, h: span };
        put({ ...rect, ...look }, s, o0 - zero, o1 - zero, whole);
        // A label the chart sets itself is left out of a bar too thin for it.
        const own =
          atPoint(series.pointLabels, c) !== undefined ||
          atPoint(series.pointDataLabels, c) !== undefined ||
          atPoint(series.pointLabelPlacements, c) !== undefined;
        if (labelled && (own || span > labelFace(chart, series, c).sizePt)) {
          const from = horizontal ? f.x0 : f.y0;
          const bar = barAlong(horizontal, along + barW / 2, from + o0, from + o1);
          values.push({
            point: { series, order: s, idx: c },
            spot: {
              ...barLabelSpot(positionOf(chart, series, c), bar, { horizontal, stacked, plain }),
              ...drop,
            },
            lift: [0, 0],
          });
        }
      }
    }
  } else {
    for (const c of f.inOrder) {
      const slotStart = (horizontal ? f.y0 : f.x0) + f.alongOf(c) - clusterW / 2;
      for (const [b, s] of members.entries()) {
        if (plots[s]!(c) !== 'value') continue;
        const series = chart.series[s]!;
        const own = run.at(series.values[c] ?? 0) - run.zero; // signed from zero line
        const held = heldOnAxis(run.zero, run.zero + own, lengthPt);
        if (!held) continue;
        const len = held[1] - held[0];
        const look = barLook(chart, series, s, c, run.turnsUnder);
        const along = slotStart + turnIn(b) * pitch;
        if (horizontal) {
          const bx = f.x0 + Math.min(...held);
          put({ x: bx, y: along, w: Math.abs(len), h: barW, ...look }, s, 0, len, own);
        } else {
          const by = f.y0 + Math.min(...held);
          put({ x: along, y: by, w: barW, h: Math.abs(len), ...look }, s, 0, len, own);
        }
        if (!labelled) continue;
        const base = (horizontal ? f.x0 : f.y0) + held[0];
        const bar = barAlong(horizontal, along + barW / 2, base, base + len);
        const of = { horizontal, stacked, plain };
        const spot = barLabelSpot(positionOf(chart, series, c), bar, of);
        // Past a 3-D bar's end a label stands halfway across its side.
        values.push({
          point: { series, order: s, idx: c },
          spot: {
            ...spot,
            ...drop,
          },
          lift: len < 0 || !horizontal ? [0, 0] : [0.5, 0],
        });
      }
    }
  }

  let shift = { dx: 0, dy: 0 };
  let own = { dx: 0, dy: 0 };
  if (f.depth && view) {
    // A bar is a share of the box's depth, its front standing half its gap
    // back from the box's (Excel's PDF: 0.75 of the bar's depth at 150).
    const share = 1 / (1 + view.gapDepth / 100);
    own = { dx: f.depth.dx * share, dy: f.depth.dy * share };
    const back = view.gapDepth / 200;
    shift = { dx: own.dx * back, dy: own.dy * back };
    // Back to front: along the categories first, the way the view turns them,
    // then up (or along) each stack the way it tilts.
    const across = (r: ChartRect): number => (horizontal ? r.y + r.h / 2 : r.x + r.w / 2);
    const up = (r: ChartRect): number => (horizontal ? r.x + r.w / 2 : r.y + r.h / 2);
    const first = Math.sign(horizontal ? sinX : sinY) || 1;
    const then = Math.sign(horizontal ? sinY : sinX) || 1;
    boxes.sort(
      (a, b) => first * (across(a.rect) - across(b.rect)) || then * (up(a.rect) - up(b.rect)),
    );
    const boxed = shapes.every((shape) => shape === 'box');
    const most = boxes.reduce((m, box) => Math.max(m, Math.abs(box.own)), 0);
    for (const box of boxes) {
      const { rect } = box;
      const front = { ...rect, x: rect.x + shift.dx, y: rect.y + shift.dy };
      if (boxed) {
        pushBarFaces(into.polygons, front, own);
        into.rects.push(front);
        continue;
      }
      const widths = [box.base, box.end].map((at) => widthAt(box.shape, at, box.own, most));
      const [low, high] = box.end < box.base ? widths.reverse() : widths;
      pushSolid(into.polygons, front, {
        front,
        lying: horizontal,
        back: own,
        deepPt: barW * (view.depthPercent / 100),
        round: isRound(box.shape),
        ends: [low!, high!],
      });
    }
  }
  for (const { point, spot, lift } of values) {
    const back = plain || lift[0] === 0 ? 0 : LYING_LABEL_LEFT_3D;
    const at = [
      spot.at[0] + shift.dx + lift[0] * own.dx - (f.depth ? back : 0),
      spot.at[1] + shift.dy + lift[1] * own.dy,
    ] as const;
    pushPointLabel(f, chart, point, { ...spot, at }, size, measure);
  }
  pushSeriesLines(chart, f, into, group, ends);
  for (const [b, s] of members.entries()) {
    const off = turnIn(b) * pitch + (barW - clusterW) / 2;
    pushErrorBars({ chart, f }, group, s, into, (c) => f.alongOf(c) + off);
  }
}

/** The least width of a bar on an axis of dates, in points: ours, not measured in Office. */
const LEAST_BAR_PT = 0.5;

/** A bar as much of it as is within the plot's ends, where its category stands on one. */
function cutToPlot(r: ChartRect, f: CartesianFrame): ChartRect {
  const cut = (at: number, size: number, from: number, length: number): [number, number] => {
    const start = Math.max(at, from);
    return [start, Math.max(0, Math.min(at + size, from + length) - start)];
  };
  if (f.horizontal) {
    if (r.y >= f.y0 - 1e-6 && r.y + r.h <= f.y0 + f.plotH + 1e-6) return r;
    const [y, h] = cut(r.y, r.h, f.y0, f.plotH);
    return { ...r, y, h };
  }
  if (r.x >= f.x0 - 1e-6 && r.x + r.w <= f.x0 + f.plotW + 1e-6) return r;
  const [x, w] = cut(r.x, r.w, f.x0, f.plotW);
  return { ...r, x, w };
}

/** A 3-D bar, its front as a flat chart would draw it. */
interface BarBox {
  readonly rect: ChartRect;
  readonly shape: ChartBarShape;
  /** Where it begins and ends, and where it or its stack does, from where the axis is crossed. */
  readonly base: number;
  readonly end: number;
  readonly own: number;
}

/** A bar of a chart whose bars are not all boxes: every side of it in turn, its front too. */
function pushSolid(polygons: Array<ChartPolygon>, look: ChartRect, solid: BarSolid): void {
  const rule = look.strokeHex
    ? {
        strokeHex: look.strokeHex,
        widthPt: look.strokeWidthPt ?? 0.75,
        ...(look.strokeDash ? { strokeDash: look.strokeDash } : {}),
      }
    : undefined;
  for (const { points, share, edge } of facesOf(solid)) {
    if (share === undefined && !rule) continue;
    polygons.push({
      points,
      ...(share !== undefined ? shadedPaint(look, share) : {}),
      ...(edge ? rule : {}),
    });
  }
}

/**
 * The faces of one 3-D bar a viewer sees beside its front: its top when the
 * view looks down on it (its bottom when up at it), its right side when the
 * view is turned to the right (its left when to the left) — each shaded as
 * Excel's own PDF shades them: a top 0.76 of the bar's colour, a right side
 * 0.635, a bottom or a left side 0.4 (2026-10-02).
 *
 * @param r The bar's front.
 * @param d Its depth, as an offset from the front.
 */
function pushBarFaces(polygons: Array<ChartPolygon>, r: ChartRect, d: BoxDepth): void {
  const face = (share: number): ChartPaint => shadedPaint(r, share);
  const stroke = r.strokeHex ? { strokeHex: r.strokeHex, widthPt: r.strokeWidthPt ?? 0.75 } : {};
  const { x, y, w, h } = r;
  if (d.dy !== 0) {
    const at = d.dy > 0 ? y + h : y;
    polygons.push({
      points: [
        [x, at],
        [x + w, at],
        [x + w + d.dx, at + d.dy],
        [x + d.dx, at + d.dy],
      ],
      ...face(d.dy > 0 ? 0.76 : 0.4),
      ...stroke,
    });
  }
  if (d.dx !== 0) {
    const at = d.dx > 0 ? x + w : x;
    polygons.push({
      points: [
        [at, y],
        [at + d.dx, y + d.dy],
        [at + d.dx, y + h + d.dy],
        [at, y + h],
      ],
      ...face(d.dx > 0 ? 0.635 : 0.4),
      ...stroke,
    });
  }
}

/**
 * The name a series shows in the legend: its own `c:tx`, or Excel's positional
 * `SeriesN` when it has none. Exported because the SUBSET has to know it too —
 * a name invented at draw time is a name no glyph collector ever saw, and
 * 57362.xlsx drew its unnamed series as "eries1", the capital S appearing
 * nowhere else on the page and so nowhere in the font.
 *
 * @param series The series.
 * @param index  Its zero-based index in the chart.
 * @returns The legend text.
 */
export function legendSeriesName(series: ChartSeries, index: number): string {
  return series.name && series.name.length > 0 ? series.name : `Series${index + 1}`;
}

/** A line's runs of plotted points, by category, in the order the categories stand in. */
function lineRuns(
  chart: Chart,
  series: ChartSeries,
  inOrder: ReadonlyArray<number>,
): Array<Array<number>> {
  const plots = pointPlots(chart, series);
  const runs: Array<Array<number>> = [[]];
  for (const c of inOrder) {
    const how = plots(c);
    if (how === 'value') runs.at(-1)!.push(c);
    else if (how === 'gap' && runs.at(-1)!.length > 0) runs.push([]);
  }
  return runs.filter((r) => r.length > 0);
}

/** A line whose width neither its series nor its chart's theme gives: Office 2013's, 1.5 pt. */
export const SERIES_LINE_PT = 1.5;

/** How a series' own line is stroked (§21.2.2.198 `c:spPr/a:ln`): its width and its dash. */
export function seriesStroke(
  chart: Chart,
  series: ChartSeries,
): Pick<ChartPolyline, 'widthPt' | 'strokeDash'> {
  const dash = series.line?.dash;
  return {
    widthPt: series.line?.widthPt ?? chart.autoSeriesLinePt ?? SERIES_LINE_PT,
    ...(dash && dash !== 'solid' ? { strokeDash: dash } : {}),
  };
}

/** §21.2.2.161 `c:scatterStyle` — whether a scatter chart marks its points. */
export function scatterMarks(chart: Chart): boolean {
  if (chart.type !== 'scatter') return false;
  const style = chart.scatterStyle ?? 'marker';
  return style === 'marker' || style === 'lineMarker' || style === 'smoothMarker';
}

/**
 * Whether a line joins a series' points: a line chart's always, a scatter's
 * where its style says so — unless the series' own `a:ln` is `<a:noFill/>`,
 * how Excel writes a scatter of markers alone while the group keeps
 * `lineMarker`.
 */
export function joinsPoints(chart: Chart, series: ChartSeries): boolean {
  if (series.line?.none) return false;
  if (chart.type !== 'scatter') return true;
  const style = chart.scatterStyle ?? 'marker';
  return style === 'line' || style === 'lineMarker' || style.startsWith('smooth');
}

/** Whether a chart's series of `type` are lines, marked at their points: a filled radar's are areas, and a 3-D line chart's ribbons. */
export function drawsLines(chart: Chart, type: ChartType): boolean {
  if (type === 'radar') return chart.radarStyle !== 'filled';
  return (type === 'line' && !chart.layers3D) || type === 'scatter';
}

/**
 * The lines of one group over the categories' middles, each on the one before it where
 * they are stacked, marked and joined as their series say: aascu's 1995 figures are
 * red discs with no line (`a:noFill`). §21.2.2.106 — the group's `c:marker` switch says
 * whether its series stamp their points: WithChart.xlsx turns it on and we drew two
 * bare lines. Over lying bars they run up the plot, as LibreOffice draws them.
 */
function drawLines(drawing: Drawing, group: PlotGroup, into: Layer): void {
  const { chart, f, size, measure } = drawing;
  const run = runOf(f, group);
  const square = squareOf(f);
  const stood = stoodSeries(chart, group, f.nCats);
  for (const { order: s, top } of stood) {
    const series = chart.series[s]!;
    const color = seriesColor(chart, series, s);
    // Excel's go under the line (our probe ch7a).
    pushErrorBars(drawing, group, s, into, f.alongOf);
    const runs = lineRuns(chart, series, f.inOrder);
    for (const points of runs) {
      const pts = points.map((c): readonly [number, number] =>
        f.horizontal
          ? [f.x0 + run.at(top[c]!), f.y0 + f.alongOf(c)]
          : [f.x0 + f.alongOf(c), f.y0 + run.at(top[c]!)],
      );
      const held = [...points.entries()].filter(([k]) => isInBox(pts[k]!, square));
      if (chart.lineMarkers && group.type === 'line') {
        for (const [k, c] of held) {
          const [x, y] = pts[k]!;
          pushMarker(into, chart, markedAt(series, c), s, x, y, color);
        }
      }
      const labelled = [held.map(([, c]) => c), held.map(([k]) => pts[k]!)] as const;
      const past = pastMarker(chart, s, chart.lineMarkers === true && group.type === 'line');
      pushPointLabels(f, chart, s, ...labelled, size, measure, past);
      // …joined, unless the series' own `a:ln` is `<a:noFill/>`.
      if (series.line?.none && !series.pointLines) continue;
      if (pts.length >= 2) {
        into.polylines.push(...joinedPoints(chart, series, pts, points, color, square));
      } else if (held.length === 1 && pts.length === 1 && runs.length === 1) {
        // A single data point: a small marker so it is visible.
        const [px, py] = pts[0]!;
        into.rects.push({ x: px - 1.5, y: py - 1.5, w: 3, h: 3, fillHex: color });
      }
    }
  }
  pushLineGroup(drawing, group, stood, into);
}

/**
 * What the series of a group of lines draw together at each category, over their own
 * lines: drop lines, high-low lines, and over those the bars from the first series'
 * value to the last's, which hide what is behind them where filled. So Excel for Mac
 * prints our probe ch21; whether its bars hide the lines' markers no print shows.
 * LibreOffice has the bars behind the lines.
 */
function pushLineGroup(
  { chart, f, layerOver }: Drawing,
  group: PlotGroup,
  stood: ReadonlyArray<StoodSeries>,
  into: Layer,
): void {
  const together = group.type === 'line' && !f.horizontal && drawnTogether(chart, group);
  if (!together) return;
  const run = runOf(f, group);
  const plots = stood.map(({ order }) => pointPlots(chart, chart.series[order]!));
  const { dropLine, highLowLine, upDownBars } = together;
  const { rects } = upDownBars && !chart.byLibreOffice ? layerOver() : into;
  const barW = Math.max(
    f.slot / (1 + (upDownBars?.gapPercent ?? 150) / 100),
    chart.dateAxis ? LEAST_BAR_PT : 0,
  );
  for (const c of f.inOrder) {
    const offsets = stood.map(({ top }, i) =>
      plots[i]!(c) === 'value' ? run.at(top[c]!) : undefined,
    );
    const plotted = offsets.filter((o) => o !== undefined);
    if (plotted.length === 0) continue;
    const x = f.x0 + f.alongOf(c);
    const held = (from: number, to: number): readonly [number, number] | undefined =>
      heldOnAxis(from, to, f.plotH);
    const low = Math.min(...plotted);
    const high = Math.max(...plotted);
    const first = offsets[0];
    const last = offsets.at(-1);
    const bar =
      upDownBars && stood.length > 1 && first !== undefined && last !== undefined
        ? {
            look: stood.at(-1)!.top[c]! >= stood[0]!.top[c]! ? upDownBars.up : upDownBars.down,
            from: Math.min(first, last),
            to: Math.max(first, last),
          }
        : undefined;
    const rule = (line: ChartLineStyle | undefined, from: number, to: number): void => {
      const stroke = line ? groupStroke(line) : null;
      if (!stroke) return;
      const parts = bar?.look.fillHex
        ? [
            [from, Math.min(to, bar.from)],
            [Math.max(from, bar.to), to],
          ]
        : [[from, to]];
      for (const [a, b] of parts) {
        const drawn = b! - a! < 1e-6 ? undefined : held(a!, b!);
        if (!drawn) continue;
        const points = drawn.map((up) => [x, f.y0 + up] as const);
        into.polylines.push({ points, ...stroke });
      }
    };
    rule(dropLine, Math.min(run.zero, low), Math.max(run.zero, high));
    rule(highLowLine, low, high);
    const drawn = bar && held(bar.from, bar.to);
    if (!drawn) continue;
    const { look } = bar;
    const [from, to] = drawn;
    const outline = look.line ? groupStroke(look.line) : null;
    const rect: ChartRect = {
      x: x - barW / 2,
      y: f.y0 + from,
      w: barW,
      h: to - from,
      ...(look.fillHex ? { fillHex: look.fillHex } : {}),
      ...withFill(look.fill),
      ...(outline
        ? {
            strokeHex: outline.strokeHex,
            strokeWidthPt: outline.widthPt,
            ...(outline.strokeDash ? { strokeDash: outline.strokeDash } : {}),
          }
        : {}),
    };
    rects.push(cutToPlot(rect, f));
  }
}

const groupStroke = (style: ChartLineStyle): Omit<ChartPolyline, 'points'> | null =>
  style.none ? null : ruleStroke({ colorHex: '000000', widthPt: 0.75, ...style });

// ─── area chart (standard, stacked, percentStacked) ─────────────────────────
function areaBand(
  run: ReadonlyArray<number>,
  top: ReadonlyArray<number>,
  base: ReadonlyArray<number>,
  f: CartesianFrame,
  { at }: ValueRun,
  paint: ChartPaint,
  line: ChartLineStyle | undefined,
): ReadonlyArray<ChartPolygon> {
  const placed = (c: number, v: number): readonly [number, number] =>
    f.horizontal ? [f.x0 + at(v), f.y0 + f.alongOf(c)] : [f.x0 + f.alongOf(c), f.y0 + at(v)];
  const pts = [
    ...run.map((c) => placed(c, top[c] ?? 0)),
    ...[...run].reverse().map((c) => placed(c, base[c] ?? 0)),
  ];
  // §21.2.2.198 — the outline the series states, all the way round; without one
  // a rule of the fill's own colour closes the seam between two bands, unless
  // the fill is more than that colour.
  const ruled = line?.none ? undefined : line?.colorHex;
  // One value between two gaps, or alone, has no width to fill: Word prints
  // nothing there (our probe wc2a).
  if (run.length < 2 && !ruled) return [];
  const strokeHex = ruled ?? (paint.fill ? undefined : paint.fillHex);
  const held = pts.every((p) => isInBox(p, squareOf(f))) ? pts : cutShape(pts, squareOf(f));
  if (held.length === 0) return [];
  const band = {
    points: ruled ? [...held, held[0]!] : held,
    ...paint,
    ...(strokeHex ? { strokeHex, widthPt: ruled ? (line?.widthPt ?? 0.75) : 1 } : {}),
  };
  return [band];
}

/**
 * The stretches a series' area is filled over: cut short on either side of a
 * point without a value where the chart leaves gaps, a `#N/A` among them, and
 * down to 0 there where it says `zero` or `span` (our probes x9w and x9x).
 */
function areaRuns(
  chart: Chart,
  series: ChartSeries,
  every: ReadonlyArray<number>,
): ReadonlyArray<ReadonlyArray<number>> {
  if (chart.dispBlanksAs !== 'gap') return [every];
  const { notAvailable = [], ...rest } = series;
  const blanks = [...(series.blanks ?? []), ...notAvailable];
  return lineRuns(chart, { ...rest, blanks }, every);
}

/**
 * The areas of one group, each filled down to where the category axis is crossed, over
 * the ones before it — Excel for Mac prints our probe x9r with its last series in
 * front — or down to the one it is stacked on.
 */
function drawAreas({ chart, f, size, measure }: Drawing, group: PlotGroup, into: Layer): void {
  const run = runOf(f, group);
  // There is none over the places a curve runs on to.
  const ahead = chart.dateAxis ? 0 : (chart.ahead ?? 0);
  const [from, past] = runsBackIn(chart, group.second) ? [ahead, f.nCats] : [0, f.nCats - ahead];
  const inOrder = ahead > 0 ? f.inOrder.filter((c) => c >= from && c < past) : f.inOrder;
  const xAt = (c: number): number => f.x0 + f.alongOf(c);
  // §21.2.2.53 — a drop line from the highest of the areas at each category, over them all, as
  // Excel for Mac prints our probe ch7b. LibreOffice draws none.
  const dropLine = drawnTogether(chart, group)?.dropLine;
  const drop = dropLine && !chart.byLibreOffice ? groupStroke(dropLine) : null;
  const highest = new Map<number, number>();
  for (const { order, base, top } of stoodSeries(chart, group, f.nCats)) {
    const series = chart.series[order]!;
    const paint = areaPaint(chart, series, order);
    const runs = group.stacked ? [inOrder] : areaRuns(chart, series, inOrder);
    for (const points of runs) {
      into.polygons.push(...areaBand(points, top, base, f, run, paint, series.line));
      for (const idx of points) {
        const end = run.at(top[idx] ?? 0);
        highest.set(idx, Math.max(highest.get(idx) ?? 0, end));
        const held = heldOnAxis(end, run.at(base[idx] ?? 0), f.plotH);
        if (!held || !isInBox([xAt(idx), f.y0 + end], squareOf(f))) continue;
        // Excel for Mac prints an area's labels halfway up it, over their categories
        // (probe x9w).
        const middle = (held[0] + held[1]) / 2;
        const spot: LabelSpot = { at: [xAt(idx), f.y0 + middle], side: 'centre', gap: 0 };
        pushPointLabel(f, chart, { series, order, idx }, spot, size, measure);
      }
    }
  }
  if (drop) {
    for (const [c, at] of highest) {
      const held = Math.abs(at - run.zero) < 1e-6 ? undefined : heldOnAxis(run.zero, at, f.plotH);
      if (!held) continue;
      const x = xAt(c);
      into.polylines.push({ points: held.map((up) => [x, f.y0 + up] as const), ...drop });
    }
  }
  for (const s of group.members) pushErrorBars({ chart, f }, group, s, into, f.alongOf);
}

// ─── beside the series: error bars, and the curves through them ─────────────
/** How wide the strokes across the ends of an error bar are there; LibreOffice's are 0.2 cm. */
const CAP_PT = 4.5;
const PLAIN_CAP_PT = 5.67;

/**
 * How an error bar or a curve is stroked, undefined where it is not: what it leaves unsaid in
 * black and as wide as the first of the theme's lines, as Excel for Mac prints our probe ch7a.
 */
const besideStroke = (
  chart: Chart,
  line: ChartLineStyle | undefined,
): Omit<ChartPolyline, 'points'> | undefined =>
  line?.none
    ? undefined
    : ruleStroke({ colorHex: '000000', widthPt: chart.autoLinePt ?? 0.75, ...line });

const squareOf = ({ x0, y0, plotW, plotH }: FrontPlane): PlotSquare => [
  x0,
  y0,
  x0 + plotW,
  y0 + plotH,
];

/** An error bar (§21.2.2.55), and a stroke across each of its ends that is off its middle, within the plot. */
function pushErrorBar(
  polylines: Array<ChartPolyline>,
  { bars, from, middle, to }: ErrorSpan,
  at: (value: number, across: number) => readonly [number, number],
  square: PlotSquare,
  chart: LaidChart,
): void {
  const stroke = besideStroke(chart, bars.line);
  const capPt = chart.byLibreOffice ? PLAIN_CAP_PT : CAP_PT;
  if (!stroke || !(to > from)) return;
  // LibreOffice does not read that they have none.
  const isOpen = bars.noCap && !chart.byLibreOffice;
  const ends = isOpen ? [] : [from, to].filter((end) => end !== middle);
  const strokes = [
    [at(from, 0), at(to, 0)],
    ...ends.map((end) => [at(end, -capPt / 2), at(end, capPt / 2)]),
  ];
  for (const points of strokes)
    for (const kept of cutToBox(points, square)) polylines.push({ points: kept, ...stroke });
}

/** The error bars of one of a group's series, each in the middle of its bar or over its category. */
function pushErrorBars(
  { chart, f }: Pick<Drawing, 'chart' | 'f'>,
  group: PlotGroup,
  order: number,
  into: Pick<Layer, 'polylines'>,
  alongOf: (category: number) => number,
): void {
  const spans = errorSpansOf(chart, group, order);
  if (spans.length === 0) return;
  const run = runOf(f, group);
  const drawn = new Set(f.inOrder);
  for (const span of spans) {
    if (!drawn.has(span.idx)) continue;
    const along = alongOf(span.idx);
    const at = (value: number, across: number): readonly [number, number] =>
      f.horizontal
        ? [f.x0 + run.at(value), f.y0 + along + across]
        : [f.x0 + along + across, f.y0 + run.at(value)];
    pushErrorBar(into.polylines, span, at, squareOf(f), chart);
  }
}

/**
 * A curve through a series (§21.2.2.211), as much of it as the plot holds, and the words
 * beside it.
 *
 * @param at Where a place of the curve is on the page.
 */
function pushTrend(
  into: { readonly polylines: Array<ChartPolyline>; readonly labels: Array<ChartLabel> },
  chart: LaidChart,
  drawn: DrawnTrend,
  at: (x: number, y: number) => readonly [number, number],
  square: PlotSquare,
  sheet: readonly [number, number],
  measure: MeasureText,
): void {
  const stroke = besideStroke(chart, drawn.line.line);
  const points = drawn.trend.points
    .map(([x, y]) => at(x, y))
    .filter((p) => p.every(Number.isFinite));
  const kept = cutToBox(points, square);
  if (stroke) into.polylines.push(...kept.map((run) => ({ points: run, ...stroke })));
  const end = kept.at(-1)?.at(-1);
  if (end) pushTrendWords(into.labels, chart, drawn, kept.flat(), [end, square], sheet, measure);
}

/** What stands beside a curve: its equation, or its author's words for it, and its R². */
function trendWords(
  chart: LaidChart,
  { line, trend }: DrawnTrend,
  fits: (text: string) => boolean,
): ReadonlyArray<ReadonlyArray<EquationPiece>> {
  const { showsEquation, showsRSquared, label } = line;
  const { terms, rSquared } = trend;
  if (!terms || !(showsEquation || showsRSquared)) return [];
  if (label?.text !== undefined) return label.text.split('\n').map((text) => [{ text }]);
  const own = formatterOf(label?.numberFormat);
  if (chart.byLibreOffice) {
    const inDigits =
      (digits: number) =>
      (v: number): string =>
        String(Number(v.toPrecision(digits))).replace('e', 'E');
    const long = plainEquationOf(terms, own ?? inDigits(15));
    const equation = own || fits(long) ? long : plainEquationOf(terms, inDigits(6));
    return [
      ...(showsEquation ? [[{ text: equation }]] : []),
      ...(showsRSquared ? [[{ text: `R² = ${(own ?? inDigits(15))(rSquared ?? 0)}` }]] : []),
    ];
  }
  const write = own ?? equationNumber;
  return [
    ...(showsEquation ? [equationOf(terms, write)] : []),
    ...(showsRSquared
      ? [[{ text: `R² = ${rSquared === undefined ? '#N/A' : write(rSquared)}` }]]
      : []),
  ];
}

/** How large a raised exponent is, and how far over the line it stands, in shares of its size. */
const RAISED = { size: 0.7, up: 0.3 };
/** How far before the end of a curve its words end, and under the plot's top they begin at the least. */
const WORDS_TO_END_PT = 9.5;
const WORDS_TO_TOP_PT = 7.5;
/**
 * Where LibreOffice begins them: so far from the left and the top of the box the curve takes,
 * and no nearer to the chart's right side; from one baseline to the next, in shares of their size.
 */
const PLAIN_WORDS = { left: 7, top: 2.2, right: 6.9, over: 0.952, pitch: 0.972 };

/**
 * The words beside a curve, each line in the middle of them: before its end and as high, but
 * no nearer to the plot's top than {@link WORDS_TO_TOP_PT}, as Excel for Mac prints our probes
 * ch7a and ch23, and within the chart; or where their author put them.
 * LibreOffice has them in the upper left corner of the box the curve takes.
 */
function pushTrendWords(
  labels: Array<ChartLabel>,
  chart: LaidChart,
  drawn: DrawnTrend,
  curve: ReadonlyArray<readonly [number, number]>,
  [end, [, , , plotTop]]: readonly [readonly [number, number], PlotSquare],
  [wPt, hPt]: readonly [number, number],
  measure: MeasureText,
): void {
  const { label } = drawn.line;
  const face = faceIn(label?.style, CHART_LABEL_PT, LABEL_COLOR);
  const words = trendWords(chart, drawn, (text) => widthIn(measure, text, face) <= wPt);
  if (words.length === 0) return;
  const faceFor = ({ raised }: EquationPiece): TextFace =>
    raised ? { ...face, sizePt: face.sizePt * RAISED.size } : face;
  const widthOf = (pieces: ReadonlyArray<EquationPiece>): number =>
    pieces.reduce((sum, piece) => sum + widthIn(measure, piece.text, faceFor(piece)), 0);
  const most = mostOf(words, widthOf);
  const { left, first, pitch, isCentred } = chart.byLibreOffice ? inCorner() : beforeEnd();
  const set = words.flatMap((pieces, i) => {
    let x = left + (isCentred ? (most - widthOf(pieces)) / 2 : 0);
    const y = first - i * pitch;
    return pieces.map((piece, nth): ChartLabel => {
      const own = faceFor(piece);
      const at = { x, y: y + (piece.raised ? RAISED.up * face.sizePt : 0) };
      x += widthIn(measure, piece.text, own);
      const goesOn = nth > 0 ? { goesOn: true as const } : {};
      return { text: piece.text, ...at, ...own, align: 'left', ...goesOn };
    });
  });
  const inside = movedText(set, { x: 0, y: 0 }, wPt, hPt, measure);
  const placed = movedText(inside, label?.place, wPt, hPt, measure);
  labels.push(...grounded(placed, label?.box, measure, LABEL_PADS));

  function beforeEnd() {
    const { over, under } = titleLine(face);
    const pitch = over + under;
    const top = Math.min(end[1] + (words.length * pitch) / 2, plotTop - WORDS_TO_TOP_PT);
    const first = top - over;
    return { left: end[0] - WORDS_TO_END_PT - most, first, pitch, isCentred: true };
  }
  function inCorner() {
    const box = { left: Math.min(...curve.map(([x]) => x)), top: mostOf(curve, ([, y]) => y) };
    return {
      left: Math.min(box.left + PLAIN_WORDS.left, wPt - PLAIN_WORDS.right - most),
      first: box.top - PLAIN_WORDS.top - PLAIN_WORDS.over * face.sizePt,
      pitch: PLAIN_WORDS.pitch * face.sizePt,
      isCentred: false,
    };
  }
}

const DRAWERS: Partial<Record<ChartType, typeof drawBars>> = {
  area: drawAreas,
  bar: drawBars,
  line: drawLines,
  scatter: drawLines,
};

/**
 * Lay out a {@link Chart} whose series stand along categories — bars or columns, lines,
 * areas, or several of them in one plot — into a {@link ChartScene}: one frame, and each
 * group of its series drawn as what it is, over its own pair of axes and stacked as it says.
 *
 * @param chart   The chart.
 * @param wPt     Frame width in points.
 * @param hPt     Frame height in points.
 * @param measure Text measurer used to size labels and reserve axis gutters.
 * @returns The positioned scene primitives.
 */
export function buildCategoryScene(
  chart: LaidChart,
  wPt: number,
  hPt: number,
  measure: MeasureText,
): ChartScene {
  const groups = plotGroups(chart);
  const horizontal = chart.type === 'bar' && chart.barDir === 'bar';
  // §21.2.2.15 — 3-D bars are boxes in a box: each as deep as `depthPercent`
  // of its width, with `gapDepth` of that before and behind it. A view of no
  // angle at all is drawn flat, as Excel's PDF draws it; its axis, as any 3-D
  // chart's, runs to the data's ends and no further.
  const view = chart.type === 'bar' ? chart.bar3D : undefined;
  const { sinX, sinY } = view ? sinesOf(view) : { sinX: 0, sinY: 0 };
  // Excel's box seen straight on is as wide and high as any other; LibreOffice draws it flat.
  const seen = !chart.byLibreOffice || Math.abs(sinX) > 1e-9 || Math.abs(sinY) > 1e-9;
  const bars = groups.find((g) => g.type === 'bar');
  const f = buildFrame(chart, wPt, hPt, measure, horizontal, {
    data: axisData(chart, groups, false),
    second: axisData(chart, groups, true),
    ...(view ? { unpadded: true } : {}),
    ...(view && bars && seen
      ? {
          depth: {
            view: { ...view, rightAngles: true, perspective: 0 },
            thick: barShareOf(bars) * (1 + view.gapDepth / 100),
          },
        }
      : {}),
  });
  const layers: Array<Layer> = [
    { polygons: [], rects: f.rects, polylines: f.polylines, ...f.sink },
  ];
  const layerOver = (): Layer => {
    layers.push({ polygons: [], rects: [], polylines: [], marks: [], wedges: [] });
    return layers.at(-1)!;
  };
  const drawing: Drawing = { chart, f, size: [wPt, hPt], measure, layerOver };
  // A layer paints areas, bars, lines and points in turn, as the groups come.
  for (const group of groups) DRAWERS[group.type]?.(drawing, group, layers.at(-1)!);
  for (const drawn of drawnTrends(chart)) {
    const group = groups.find((g) => g.members.includes(drawn.order))!;
    const run = runOf(f, group);
    const along = (x: number): number => f.curveAt(x, group.second);
    const at = (x: number, y: number): readonly [number, number] =>
      horizontal ? [f.x0 + run.at(y), f.y0 + along(x)] : [f.x0 + along(x), f.y0 + run.at(y)];
    const into = { polylines: layers.at(-1)!.polylines, labels: f.labels };
    pushTrend(into, chart, drawn, at, squareOf(f), [wPt, hPt], measure);
  }
  const [first, ...over] = layers;
  const { polygons, ...pieces } = first!;
  return {
    ...pieces,
    ...(polygons.length > 0 ? { polygons } : {}),
    gridlines: f.gridlines,
    ...(f.plotBackground ? { plotBackground: f.plotBackground } : {}),
    ...(f.walls && f.walls.length > 0 ? { walls: f.walls } : {}),
    ...(over.length > 0 ? { over } : {}),
    labels: f.labels,
  };
}

// ─── scatter chart (numeric X/Y) ────────────────────────────────────────────
/**
 * Lay out a scatter {@link Chart} into a {@link ChartScene}: numeric X/Y series
 * plotted as marker points over a frame with two value axes (X from each
 * series' `xValues`, Y from its `values`).
 *
 * @param chart   The scatter chart.
 * @param wPt     Frame width in points.
 * @param hPt     Frame height in points.
 * @param measure Text measurer used to size labels and reserve axis gutters.
 * @returns The positioned scene primitives.
 */
export function buildScatterScene(
  chart: Chart,
  wPt: number,
  hPt: number,
  measure: MeasureText,
): ChartScene {
  return scatterScene(chart, wPt, hPt, measure);
}

/** {@link buildScatterScene}, once more where the axes' own lengths, `axesPt`, cut them otherwise. */
function scatterScene(
  chart: LaidChart,
  wPt: number,
  hPt: number,
  measure: MeasureText,
  axesPt?: readonly [number, number],
): ChartScene {
  const rects: Array<ChartRect> = [];
  const polylines: Array<ChartPolyline> = [];
  const gridlines: Array<ChartPolyline> = [];
  const labels: Array<ChartLabel> = [];

  const xs: Array<number> = [];
  const ys: Array<number> = [];
  // A series of no x values stands its points at 1, 2, 3 (our probe x9y).
  for (const s of chart.series) {
    const plots = pointPlots(chart, s);
    for (let i = 0; i < s.values.length; i++) {
      if (plots(i) !== 'value') continue;
      xs.push(xOf(s, i));
      ys.push(s.values[i] ?? 0);
    }
  }
  if (xs.length === 0) return { rects, polylines, gridlines, wedges: [], labels };
  const curves = drawnTrends(chart);
  const spansOf = (series: ChartSeries, axis?: 'x'): ReadonlyArray<ErrorSpan> =>
    (series.errorBars ?? [])
      .filter((bars) => bars.along === axis)
      .flatMap((bars) =>
        spansAlong(chart, series, bars, (i) => (axis ? xOf(series, i) : (series.values[i] ?? 0))),
      );
  // As in a frame chart, Excel's axes have room for those too.
  if (!chart.byLibreOffice) {
    for (const { trend } of curves) {
      for (const [x, y] of trend.points) {
        xs.push(x);
        ys.push(y);
      }
    }
    for (const s of chart.series) {
      for (const { from, to } of spansOf(s, 'x')) xs.push(from, to);
      for (const { from, to } of spansOf(s)) ys.push(from, to);
    }
  }

  // Neither scatter axis is forced through 0 — but Excel only RAISES the floor
  // off it for data that genuinely sits far from the origin (a 100…110 series),
  // and runs from zero otherwise. SimpleScatterChart.xlsx plots 0.5 and 1.5 and
  // both references start its axis at 0 where we started it at 0.4. How many
  // ticks fit is a question about the plot, exactly as it is for the frame
  // charts: the x labels sit side by side, so they need more room than the y.
  const [xLo, xHi] = extentOf(xs) ?? [0, 1];
  const [yLo, yHi] = extentOf(ys) ?? [0, 1];
  // …and each axis takes the ends, step and number format its author fixed
  // (§21.2.2.157, §21.2.2.103, §21.2.2.121), the lying one its own.
  const xFace = faceOf(chart, 'catAxis');
  const yFace = faceOf(chart, 'valAxis');
  const xEnds = {
    ...(chart.xAxisLogBase ? { valAxisLogBase: chart.xAxisLogBase } : {}),
    ...(chart.byLibreOffice ? { byLibreOffice: true as const } : {}),
  };
  const scalesOver = ([alongPt, upPt]: readonly [number, number]): readonly [Scale, Scale] => [
    scatterScale(xLo, xHi, intervalsThatFit(alongPt, xFace.sizePt, true, xEnds), {
      min: chart.xAxisMin,
      max: chart.xAxisMax,
      unit: chart.xAxisMajorUnit,
      base: chart.xAxisLogBase,
      byLibreOffice: chart.byLibreOffice,
    }),
    scatterScale(yLo, yHi, intervalsThatFit(upPt, yFace.sizePt, false, chart), {
      min: chart.valAxisMin,
      max: chart.valAxisMax,
      unit: chart.valAxisMajorUnit,
      base: chart.valAxisLogBase,
      byLibreOffice: chart.byLibreOffice,
    }),
  ];
  const [xScale, yScale] = scalesOver(axesPt ?? [wPt, hPt]);
  const xTicks = ticks(xScale);
  const yTicks = ticks(yScale);
  const fmtX = formatterOf(chart.xNumberFormat) ?? formatTick;
  const fmtY = formatterOf(chart.numberFormat) ?? formatTick;

  const title = titleLines(chart, wPt, measure);
  const legend = buildLegendBlock(chart, wPt, hPt, measure);
  // The axis titles, as a frame chart sets them: the upright axis's reading
  // bottom-to-top in the gutter outside its labels, the lying one's centred
  // under its own.
  // §21.2.2.40 — a deleted axis keeps no room for the labels it does not draw.
  const yLabelled = chart.valAxisDeleted !== true && chart.valTickLabelPos !== 'none';
  const yLabelW = yLabelled
    ? Math.max(0, ...yTicks.map((v) => widthIn(measure, fmtY(v), yFace))) + sideGap(yFace.sizePt)
    : 0;
  const xLabelled = chart.catAxisDeleted !== true && chart.catTickLabelPos !== 'none';
  // §21.2.2.33 — each axis lies where it crosses the other, at its zero unless
  // the file says elsewhere, and its labels beside it there, or at the plot's
  // edge (§21.2.2.207): Excel's PDF of our probe x9i. What the plot holds of
  // them asks for no room outside it.
  const { catAxisReversed: xBack, valAxisReversed: yBack } = chart;
  const xCross = crossingShare(chart.catAxisCrosses, yScale, yBack);
  const yCross = crossingShare(chart.valAxisCrosses, xScale, xBack);
  const xLabelsAt = labelShare(chart.catTickLabelPos, xCross, yBack);
  const yLabelsAt = labelShare(chart.valTickLabelPos, yCross, xBack);
  // …on the side of the other axis' least value, or past the plot where it is told to
  // cross at the greatest.
  const xPast = standPast(chart.catTickLabelPos, chart.catAxisCrosses, yBack);
  const yPast = standPast(chart.valTickLabelPos, chart.valAxisCrosses, xBack);
  const outside = (labelsPt: number, share: number, reachPt: number): number =>
    share >= 1 ? 0 : Math.max(0, (labelsPt - share * reachPt) / (1 - share));
  const halfOf = (v: number | undefined): number =>
    xLabelled && v !== undefined ? widthIn(measure, fmtX(v), xFace) / 2 : 0;
  const [firstX, lastX] = xBack ? [xTicks.at(-1), xTicks[0]] : [xTicks[0], xTicks.at(-1)];
  const own = innerPlot(chart, wPt, hPt);
  const outer = outerSides(chart, wPt, hPt);
  const margin = outer ? sideMargin : marginOf(chart);
  const sides: PlotSides = outer ?? {
    left: legend.leftWidth,
    right: legend.rightWidth,
    top: titleHeight(title, chart) + legend.topHeight,
    foot: legend.bottomHeight,
  };
  const barePt = outer ? plotBoxInset(chart) : PLOT_MARGIN_PT;
  const upLeast = Math.max(barePt, yLabelW > 0 ? 5 + 0.61 * yFace.sizePt : 0);
  const leftTitleBand = axisTitleBand(chart, 'valAxisTitle', true, measure);
  const footTitleBand = axisTitleBand(chart, 'catAxisTitle', false, measure);
  const [leftTitlePt, footTitlePt] = outer ? [0, 0] : [leftTitleBand, footTitleBand];
  const xDepth = xLabelled ? lineDepth(xFace.sizePt) : 0;
  const clearOf = {
    left: margin(sides.left, 0, LABEL_MARGIN_PT, leftTitlePt),
    right: wPt - margin(sides.right, 0, LABEL_MARGIN_PT),
    foot: margin(sides.foot, 0, LABEL_MARGIN_PT, footTitlePt),
    top: hPt - margin(sides.top, 0, LABEL_MARGIN_PT),
  };
  const yOver = yPast ? outside(yLabelW, 1 - yLabelsAt, clearOf.right - clearOf.left) : 0;
  const xOver = xPast ? outside(xDepth, 1 - xLabelsAt, clearOf.top - clearOf.foot) : 0;
  const lastHalf = yOver > 0 ? 0 : halfOf(lastX);
  const right = wPt - margin(sides.right, yOver, lastHalf > 0 ? PLOT_MARGIN_PT : barePt) - lastHalf;
  const top = hPt - margin(sides.top, xOver, upLeast);
  // A side without the y labels keeps room for half of the x label there.
  const yOutside = yPast ? 0 : outside(yLabelW, yLabelsAt, right - clearOf.left);
  const firstHalf = yOutside > 0 ? 0 : halfOf(firstX);
  const leftMargin = (bandPt: number, titlePt: number): number =>
    margin(bandPt, yOutside, firstHalf > 0 ? PLOT_MARGIN_PT : barePt, titlePt) + firstHalf;
  const x0 = own?.x0 ?? leftMargin(sides.left, leftTitlePt);
  const xOutside = xPast ? 0 : outside(xDepth, xLabelsAt, top - clearOf.foot);
  const footMargin = (bandPt: number, titlePt: number): number =>
    margin(bandPt, xOutside, upLeast, titlePt);
  const y0 = own?.y0 ?? footMargin(sides.foot, footTitlePt);
  const plotW = own?.plotW ?? Math.max(1, right - x0);
  const plotH = own?.plotH ?? Math.max(1, top - y0);
  // How finely each axis is cut goes by its own length, as in a frame chart, and there
  // too as if both had labels.
  if (!axesPt) {
    const cutEarly = !own && !chart.byLibreOffice && !(xLabelled && yLabelled);
    const upPt = cutEarly
      ? hPt -
        margin(sides.top, 0, Math.max(barePt, 5 + 0.61 * yFace.sizePt)) -
        margin(sides.foot, xLabelled ? xOutside : lineDepth(xFace.sizePt), upLeast, footTitlePt)
      : plotH;
    const [x, y] = scalesOver([plotW, upPt]);
    if (x.step !== xScale.step || y.step !== yScale.step)
      return scatterScene(chart, wPt, hPt, measure, [plotW, upPt]);
  }
  const alongX = (v: number): number => placeOf(v, xScale, xBack) * plotW;
  const alongY = (v: number): number => placeOf(v, yScale, yBack) * plotH;
  const xAt = (v: number): number => x0 + alongX(v);
  const yAt = (v: number): number => y0 + alongY(v);

  pushChartTitle(labels, title, wPt, hPt, chart, measure);
  const sheet = [wPt, hPt] as const;
  const upAxis = { middle: y0 + plotH / 2, length: plotH };
  const lying = { middle: x0 + plotW / 2, length: plotW };
  const sized = (own ?? outer) !== undefined;
  const ofLeft = { plotPt: x0, margin: leftMargin, titlePt: leftTitleBand, chartPt: wPt };
  const ofFoot = { plotPt: y0, margin: footMargin, titlePt: footTitleBand, chartPt: hPt };
  const titled = [
    ['valAxisTitle', { side: 'left', ...ofLeft }, legend.leftWidth, upAxis],
    ['catAxisTitle', { side: 'foot', ...ofFoot }, legend.bottomHeight, lying],
  ] as const;
  for (const [role, room, automatic, axis] of titled) {
    const beside = sized ? besideSizedPlot(chart, role, room, measure) : automatic;
    pushAxisTitle(labels, chart, role, { side: room.side, beside, ...axis }, sheet, measure);
  }
  const plot: FrontPlane = { x0, y0, plotW, plotH };
  const xUnits = valueUnits(xScale, chart.catAxisMarks, alongX);
  const yUnits = valueUnits(yScale, chart.valAxisMarks, alongY);
  const minorRules = [
    ['y', chart.valAxisMarks?.minorGridLine, yUnits],
    ['x', chart.catAxisMarks?.minorGridLine, xUnits],
  ] as const;
  for (const [across, line, units] of minorRules) {
    if (!line || line.none) continue;
    pushGridlines(gridlines, minorGridStroke(line), betweenMajors(units), plot, across);
  }
  const grids = [
    ['y', chart.gridLine, yUnits],
    ['x', chart.xGridLine, xUnits],
  ] as const;
  for (const [across, line, units] of grids) {
    if (!line?.none) pushGridlines(gridlines, gridStroke(line), units.major, plot, across);
  }
  if (yLabelled)
    pushUprightLabels(labels, yTicks.map(fmtY), yUnits.major, yFace, {
      x: x0 + yLabelsAt * plotW,
      y: y0,
      atEnd: yPast,
      plain: chart.byLibreOffice === true,
    });
  if (xLabelled)
    pushLyingLabels(labels, xTicks.map(fmtX), xUnits.major, xFace, {
      x: x0,
      y: y0 + xLabelsAt * plotH,
      atEnd: xPast,
      plain: chart.byLibreOffice === true,
    });
  pushAxis(polylines, {
    x: x0 + yCross * plotW,
    y: y0,
    lengthPt: plotH,
    upright: true,
    out: standPast(undefined, chart.valAxisCrosses, xBack) ? 1 : -1,
    line: chart.valAxisLine,
    marks: chart.valAxisMarks,
    units: yUnits,
    sizePt: yFace.sizePt,
  });
  pushAxis(polylines, {
    x: x0,
    y: y0 + xCross * plotH,
    lengthPt: plotW,
    upright: false,
    out: standPast(undefined, chart.catAxisCrosses, yBack) ? 1 : -1,
    line: chart.catAxisLine,
    marks: chart.catAxisMarks,
    units: xUnits,
    sizePt: xFace.sizePt,
  });

  // §21.2.2.161 — the style says whether the points are joined, marked, or
  // both. The schema's default is `marker`; a chart Excel writes as
  // "scatter with straight lines and markers" says `lineMarker`, and drawing
  // only its points left chartTitle_withTitleFormula.xlsx as four dots where
  // both references draw the line through them. Whether that is
  // smoothed each series says itself.
  const marks = scatterMarks(chart);
  const sink: MarkerSink = { marks: [], wedges: [] };
  const radiusOf = chart.bubbles && bubbleRadii(chart, Math.min(plotW, plotH));
  const square = squareOf(plot);
  for (let s = 0; s < chart.series.length; s++) {
    const series = chart.series[s]!;
    const color = seriesColor(chart, series, s);
    for (const span of spansOf(series, 'x')) {
      const y = yAt(series.values[span.idx] ?? 0);
      pushErrorBar(polylines, span, (v, across) => [xAt(v), y + across], square, chart);
    }
    for (const span of spansOf(series)) {
      const x = xAt(xOf(series, span.idx));
      pushErrorBar(polylines, span, (v, across) => [x + across, yAt(v)], square, chart);
    }
    for (const run of lineRuns(chart, series, [...series.values.keys()])) {
      const pts = run.map((i): readonly [number, number] => [
        xAt(xOf(series, i)),
        yAt(series.values[i] ?? 0),
      ]);
      if (radiusOf) {
        const drawn = [...run.entries()].flatMap(([k, i]) => {
          const at = pts[k]!;
          return isInBox(at, square) && radiusOf(series, i) > 0 ? [{ i, at }] : [];
        });
        for (const { i, at } of drawn) {
          sink.wedges.push(
            cutTo(
              [wPt, hPt],
              bubbleDisc(series, i, at, radiusOf(series, i), areaPaint(chart, series, s, i)),
            ),
          );
        }
        pushPointLabels(
          { labels, polylines },
          chart,
          s,
          drawn.map((p) => p.i),
          drawn.map((p) => p.at),
          [wPt, hPt],
          measure,
          (i) => radiusOf(series, i),
        );
        continue;
      }
      const held = [...run.entries()].filter(([k]) => isInBox(pts[k]!, square));
      if (marks) {
        for (const [k, i] of held) {
          const [px, py] = pts[k]!;
          pushMarker(sink, chart, markedAt(series, i), s, px, py, color);
        }
      }
      const labelled = [held.map(([, i]) => i), held.map(([k]) => pts[k]!)] as const;
      const past = pastMarker(chart, s, marks === true);
      pushPointLabels({ labels, polylines }, chart, s, ...labelled, [wPt, hPt], measure, past);
      if (joinsPoints(chart, series) && pts.length >= 2) {
        polylines.push(...joinedPoints(chart, series, pts, run, color, square));
      }
    }
  }
  for (const drawn of curves) {
    const at = (x: number, y: number): readonly [number, number] => [xAt(x), yAt(y)];
    pushTrend({ polylines, labels }, chart, drawn, at, square, [wPt, hPt], measure);
  }
  legend.emit({ rects, labels, polylines, ...sink });
  return { rects, polylines, gridlines, ...sink, labels };
}

/**
 * §21.2.2.20 — how large the bubbles of a chart are: the largest of all its
 * series a quarter as wide as the plot's shorter side, at `c:bubbleScale` 100,
 * and the rest in proportion, by their area or, where `c:sizeRepresents` says
 * so, by their width.
 *
 * @param chart   The chart.
 * @param shortPt The shorter side of its plot.
 * @returns A point's radius: 0 for one not drawn, of no size or a hidden negative one.
 */
function bubbleRadii(chart: Chart, shortPt: number): (series: ChartSeries, idx: number) => number {
  const { scalePercent = 100, byWidth, showNegative } = chart.bubbles ?? {};
  // A series that names no sizes has bubbles all of one.
  const sizeOf = (series: ChartSeries, idx: number): number => {
    const size = series.bubbleSizes ? (series.bubbleSizes[idx] ?? 0) : 1;
    return size < 0 && !showNegative ? 0 : Math.abs(size);
  };
  const largest = chart.series.reduce(
    (most, s) => s.values.reduce((m, _, i) => Math.max(m, sizeOf(s, i)), most),
    0,
  );
  const mostPt = (shortPt * LARGEST_BUBBLE * scalePercent) / 100 / 2;
  return (series, idx) => {
    const share = largest > 0 ? sizeOf(series, idx) / largest : 0;
    return mostPt * (byWidth ? share : Math.sqrt(share));
  };
}

/** How wide the largest bubble is at a scale of 100%, of the plot's shorter side. */
const LARGEST_BUBBLE = 0.25;

/** One bubble, or the key of a series of them, as the series and the point are filled and outlined. */
function bubbleDisc(
  series: ChartSeries,
  idx: number | undefined,
  [cx, cy]: readonly [number, number],
  r: number,
  paint: ChartPaint,
): ChartWedge {
  const isNegative = idx !== undefined && (series.bubbleSizes?.[idx] ?? 0) < 0;
  const { strokeHex, strokeWidthPt } = barOutline(series, idx);
  return {
    cx,
    cy,
    r,
    startRad: 0,
    sweepRad: -2 * Math.PI,
    ...(isNegative ? { ...paint, ...painted('FFFFFF', undefined, paint.shadow) } : paint),
    ...(strokeHex ? { strokeHex, strokeWidthPt: strokeWidthPt ?? 0.75 } : {}),
  };
}

/** A bubble, marked where it runs past the chart's frame. */
function cutTo([wPt, hPt]: readonly [number, number], disc: ChartWedge): ChartWedge {
  const reach = disc.r + (disc.strokeHex ? (disc.strokeWidthPt ?? 1) / 2 : 0);
  const { cx, cy } = disc;
  const fits = cx >= reach && cx <= wPt - reach && cy >= reach && cy <= hPt - reach;
  return fits ? disc : { ...disc, cut: true };
}

/** How far along a value axis another axis crosses it: at zero, or its end nearest it. */
function crossingShare(
  at: 'min' | 'max' | number | undefined,
  scale: Scale,
  back: boolean | undefined,
): number {
  const value = at === 'min' ? scale.min : at === 'max' ? scale.max : (at ?? (scale.base ? 1 : 0));
  return Math.min(1, Math.max(0, placeOf(value, scale, back)));
}

/** …and where along it the other's labels stand. */
const labelShare = (
  pos: 'low' | 'high' | 'none' | undefined,
  crossing: number,
  back: boolean | undefined,
): number =>
  pos === 'low' || pos === 'high' ? Number((pos === 'high') !== (back === true)) : crossing;

/** …and whether they stand past it, over or right of it, and not under or left of it. */
const standPast = (
  pos: 'low' | 'high' | 'none' | undefined,
  crosses: 'min' | 'max' | number | undefined,
  back: boolean | undefined,
): boolean =>
  (pos === 'low' || pos === 'high' ? pos === 'high' : crosses === 'max') !== (back === true);

/**
 * How many intervals an axis `axisPt` long has room to label: ten, Excel's own
 * most, unless its labels would run into each other first. Up an upright one
 * each takes 1.1 lines: Excel's PDFs of our probes stand them 1.345 of their size
 * apart and never 1.333. Along a lying one they stand 3.56 of it apart (`lies3560` of our
 * probe ch23) and never 3.55 (`errBar` of ch7a), whatever they say, but 3.52 in a 3-D box
 * (`behindLying` of ch19), where what is drawn is not measured closer. A logarithmic
 * axis is labelled at more than ten: the twelve powers of our probe ch15a, 15.4 pt apart,
 * though not by LibreOffice. An upright one of less than two labels' height has one interval
 * (`perspTilt75` of our probe ch21), and two there.
 */
const intervalsThatFit = (
  axisPt: number,
  sizePt: number,
  lies: boolean,
  { valAxisLogBase, byLibreOffice }: Pick<AxisEnds, 'valAxisLogBase' | 'byLibreOffice'>,
  inBox = false,
): number => {
  const least = lies || byLibreOffice ? 2 : 1;
  const apart = byLibreOffice || inBox ? 3.3 : 3.555;
  const linePt = lies ? apart * sizePt : 1.1 * lineHeight(sizePt);
  const fit = Math.max(least, Math.floor(axisPt / linePt));
  return valAxisLogBase === undefined || byLibreOffice ? Math.min(10, fit) : fit;
};

/** §21.2.2.153 — the size of a marker that names a symbol and no `c:size`. */
const MARKER_PT = 5;

/**
 * The size Excel gives a marker the series leaves automatic, by its line's
 * width — what it saves as MarkerFormat's `miSize` ([MS-XLS] §2.4.160): 5 pt
 * on a line of 1 pt, 6 on 1.5, 7 on 2.25, 9 on 3, 10 on 3.75, 13 on 5.25
 * (probes x9i and x9j).
 *
 * @param linePt The width of the series' line, in points.
 * @returns The marker's size, in points.
 */
export const autoMarkerPt = (linePt: number): number => Math.floor(2 * linePt + 3);

/** Where a scene's markers go: discs as wedges, the other symbols as polygons. */
interface MarkerSink {
  readonly marks: Array<ChartPolygon>;
  readonly wedges: Array<ChartWedge>;
}

/** The symbols Excel gives the series that name none, in their order (probe x9g). */
export const AUTO_SYMBOLS: ReadonlyArray<ChartMarkerSymbol> = [
  'diamond',
  'square',
  'triangle',
  'x',
  'star',
  'circle',
  'plus',
  'dot',
  'dash',
];

/** The symbols that are strokes, with nothing to fill. */
const OPEN_SYMBOLS: ReadonlySet<ChartMarkerSymbol> = new Set(['x', 'star', 'plus']);

/** The outline's width of a marker that states none, where the chart has no theme's. */
const MARKER_LINE_PT = 0.75;

/** A series' rule, or the one of its points' that has its own. */
function lineAt(series: ChartSeries, idx?: number): ChartLineStyle | undefined {
  return (idx === undefined ? undefined : atPoint(series.pointLines, idx)?.line) ?? series.line;
}

/** The series as the point at `idx` is marked: with that point's own marker, if it has one. */
export function markedAt(series: ChartSeries, idx: number): ChartSeries {
  const own = atPoint(series.pointMarkers, idx)?.marker;
  if (!own) return series;
  // A point's own colour stands over whatever fills its series' markers, and has its own effects.
  const { fill: _fill, shadow: _shadow, ...marker } = series.marker ?? own;
  const under = own.fillHex || own.noFill ? marker : (series.marker ?? {});
  return { ...series, marker: { ...under, ...own } };
}

/**
 * The strokes that join a series' points: one through them all, broken where a
 * point states a rule of its own, which the stretch leading to it takes — or
 * none, where that point's `a:ln` draws nothing. So Excel prints x9l's line
 * whose third point alone is green. A smoothed one (§21.2.2.194) bends the same
 * whatever its stretches look like.
 *
 * @param points  Where the points stand.
 * @param indexes Which point of the series each is.
 * @param square  The plot, at which the strokes to a point outside it are cut.
 */
function joinedPoints(
  chart: LaidChart,
  series: ChartSeries,
  points: ReadonlyArray<readonly [number, number]>,
  indexes: ReadonlyArray<number>,
  color: string,
  square: PlotSquare,
): Array<ChartPolyline> {
  const strokes = strokesThrough(chart, series, points, indexes, color);
  if (points.every((p) => isInBox(p, square))) return strokes;
  return strokes.flatMap(({ curves, ...stroke }) => {
    const line = curves ? straightened(stroke.points, curves) : stroke.points;
    return cutToBox(line, square).map((kept) => ({ ...stroke, points: kept }));
  });
}

/** …where nothing is cut. */
function strokesThrough(
  chart: LaidChart,
  series: ChartSeries,
  points: ReadonlyArray<readonly [number, number]>,
  indexes: ReadonlyArray<number>,
  color: string,
): Array<ChartPolyline> {
  const whole = { ...seriesStroke(chart, series), ...withShadow(series.shadow) };
  const curved = series.smooth && points.length > 2;
  const curves = curved && (chart.byLibreOffice ? naturalSpline(points) : excelCurve(points));
  if (!series.pointLines) {
    return [{ points, ...(curves ? { curves } : {}), strokeHex: color, ...whole }];
  }
  const out: Array<ChartPolyline> = [];
  let own: ChartLineStyle | undefined;
  let start = 0;
  const flush = (end: number): void => {
    if (end === start || (own ?? series.line)?.none) return;
    const run = {
      points: points.slice(start, end + 1),
      ...(curves ? { curves: curves.slice(start, end) } : {}),
    };
    out.push(
      own
        ? {
            ...run,
            strokeHex: own.colorHex ?? color,
            ...seriesStroke(chart, { ...series, line: { ...series.line, ...own } }),
            ...withShadow(series.shadow),
          }
        : { ...run, strokeHex: color, ...whole },
    );
  };
  for (let i = 1; i < points.length; i++) {
    const next = atPoint(series.pointLines, indexes[i]!)?.line;
    if (next !== own) {
      flush(i - 1);
      start = i - 1;
      own = next;
    }
  }
  flush(points.length - 1);
  return out;
}

function onCircle(cx: number, cy: number, r: number, rad: number): readonly [number, number] {
  return [cx + r * Math.cos(rad), cy + r * Math.sin(rad)];
}

/**
 * A series' marker with what it leaves to its chart worked out, as it is drawn:
 * its symbol by the series' turn, its size by its line's width, its colours the
 * series' own.
 *
 * @param chart  The chart, for the widths its theme gives.
 * @param series The series, or the series as one of its points is marked.
 * @param index  The series' place in the chart.
 * @param color  The series' colour.
 * @returns The marker; `none` where the series, or its group, marks no points.
 */
export function drawnMarker(
  chart: Chart,
  series: ChartSeries,
  index: number,
  color: string,
): ChartMarker {
  const { marker } = series;
  const symbol = marker?.symbol ?? AUTO_SYMBOLS[turnOf(series, index) % AUTO_SYMBOLS.length]!;
  if (symbol === 'none') return { symbol };
  // An x, a star and a plus are strokes: they are filled behind only where the marker says so.
  const fillHex = marker?.fillHex ?? (OPEN_SYMBOLS.has(symbol) ? undefined : color);
  return {
    symbol,
    sizePt:
      marker?.sizePt ?? (marker ? MARKER_PT : autoMarkerPt(seriesStroke(chart, series).widthPt)),
    ...(marker?.noFill || !fillHex ? { noFill: true } : { fillHex, ...withFill(marker?.fill) }),
    line: marker?.line?.none
      ? { none: true }
      : {
          colorHex: marker?.line?.colorHex ?? color,
          widthPt: marker?.line?.widthPt ?? chart.autoLinePt ?? MARKER_LINE_PT,
        },
    ...withShadow(marker?.shadow),
  };
}

/**
 * Stamp one data point's marker (§21.2.2.107) as Excel for Mac draws our probe
 * x9g's nine symbols: a disc, square, diamond or triangle filling a box of the
 * marker's size, its outline centred on the edge; an x, star or plus stroked
 * across that box, over a square where the marker states a fill; a dash the
 * box's width and a fifth of its height, and a dot the dash's right half.
 * `none` draws nothing even where the group marks its points.
 *
 * @param sink   Collects the marker's shapes.
 * @param chart  The chart, for the widths its theme gives.
 * @param series The series the point belongs to.
 * @param index  The series' place in the chart, for its automatic symbol.
 * @param x      Point centre, scene x.
 * @param y      Point centre, scene y.
 * @param color  The series colour, for a marker with no fill or line of its own.
 * @param mostPt The most it may measure, in a legend's key.
 */
function pushMarker(
  sink: MarkerSink,
  chart: Chart,
  series: ChartSeries,
  index: number,
  x: number,
  y: number,
  color: string,
  mostPt = Infinity,
): void {
  const marker = drawnMarker(chart, series, index, color);
  const { symbol, sizePt = 0, fillHex, fill, line } = marker;
  const cast = withShadow(marker.shadow);
  const paint = { ...(fillHex ? { fillHex } : {}), ...withFill(fill), ...cast };
  if (symbol === 'none') return;
  const size = Math.min(sizePt, mostPt);
  const r = size / 2;
  const { colorHex: strokeHex, widthPt = 0 } = line ?? {};
  const stroke = strokeHex ? { strokeHex, widthPt } : {};
  const box = (left: number, right: number, half: number): ChartPolygon['points'] => [
    [x + left, y - half],
    [x + right, y - half],
    [x + right, y + half],
    [x + left, y + half],
  ];
  const filled = (points: ChartPolygon['points']): void => {
    if (fillHex) sink.marks.push({ points, ...paint, ...stroke });
    else if (strokeHex) sink.marks.push({ points: [...points, points[0]!], ...stroke, ...cast });
  };
  const strokes = (...lines: ReadonlyArray<ChartPolygon['points']>): void => {
    if (fillHex) sink.marks.push({ points: box(-r, r, r), ...paint });
    const own = fillHex ? {} : cast;
    if (strokeHex) for (const points of lines) sink.marks.push({ points, ...stroke, ...own });
  };
  const rising: ChartPolygon['points'] = [
    [x - r, y - r],
    [x + r, y + r],
  ];
  const falling: ChartPolygon['points'] = [
    [x - r, y + r],
    [x + r, y - r],
  ];
  const upright: ChartPolygon['points'] = [
    [x, y - r],
    [x, y + r],
  ];
  const level: ChartPolygon['points'] = [
    [x - r, y],
    [x + r, y],
  ];
  switch (symbol) {
    case 'circle':
      if (!fillHex) {
        filled(Array.from({ length: 32 }, (_, i) => onCircle(x, y, r, (i * Math.PI) / 16)));
        return;
      }
      sink.wedges.push({
        cx: x,
        cy: y,
        r,
        startRad: 0,
        sweepRad: -2 * Math.PI,
        ...paint,
        ...(strokeHex ? { strokeHex, strokeWidthPt: widthPt } : {}),
      });
      return;
    case 'square':
      filled(box(-r, r, r));
      return;
    case 'diamond':
      filled([
        [x, y - r],
        [x + r, y],
        [x, y + r],
        [x - r, y],
      ]);
      return;
    case 'triangle':
      filled([
        [x - r, y - r],
        [x + r, y - r],
        [x, y + r],
      ]);
      return;
    case 'dash':
      filled(box(-r, r, size / 10));
      return;
    case 'dot':
      filled(box(0, r, size / 10));
      return;
    case 'x':
      strokes(rising, falling);
      return;
    case 'star':
      strokes(rising, falling, upright);
      return;
    case 'plus':
      strokes(upright, level);
      return;
  }
}

// ─── line chart ───────────────────────────────────────────────────────────────
// ─── pie chart ──────────────────────────────────────────────────────────────
/**
 * A slice's colour: its own, its series', or its turn's. A pie's slices cycle the
 * same colours a bar chart's SERIES do — the chart's own cycle when it has one,
 * which is the workbook theme's accents — unless the file says that they do not
 * vary (§21.2.2.227). 45544.xlsx states the first of seven on its series and the
 * rest on their points.
 *
 * @param chart  The chart, for its colour cycle; a pie of pie has a slice more, the last.
 * @param series The pie's series.
 * @param i      The slice's index.
 * @returns An RRGGBB hex string.
 */
export function sliceColor(chart: LaidChart, series: ChartSeries, i: number): string {
  const stated = pointColor(series, i) ?? series.colorHex;
  if (stated !== undefined) return stated;
  if (series.varyColors === false) return seriesColor(chart, series, 0);
  return turnColor(
    i,
    series.values.length + (chart.ofPie ? 1 : 0),
    chart.seriesColorCycle,
    chart.byLibreOffice,
  );
}

/**
 * The rule round a slice: the one its series or its point states (§21.2.2.198), and
 * none where they state none, as Excel for Mac prints our probe ch2.
 */
function sliceOutline(
  series: ChartSeries,
  idx?: number,
): Pick<ChartWedge, 'strokeHex' | 'strokeWidthPt'> {
  const line = lineAt(series, idx);
  if (line?.none || !line?.colorHex) return {};
  return { strokeHex: line.colorHex, strokeWidthPt: line.widthPt ?? 0.75 };
}

/** A pie's title and legend, and the room they leave it. */
interface PieFrame {
  readonly title: ReturnType<typeof titleLines>;
  readonly legend: ReturnType<typeof layoutLegend>;
  readonly availW: number;
  readonly availH: number;
  /** The middle of that room. */
  readonly cx: number;
  readonly cy: number;
  /** What it keeps free to the chart's edge. */
  readonly margin: number;
}

function pieFrame(
  chart: LaidChart,
  series: ChartSeries,
  wPt: number,
  hPt: number,
  measure: MeasureText,
): PieFrame {
  const title = titleLines(chart, wPt, measure);
  // Pie legend lists categories (each in its slice colour). A pie written
  // without `<c:cat>` has none, and its legend came out empty — the same case
  // the category axis already answers with the point indices, which is what
  // both references list: WithThreeCharts.xlsx's pie legend reads 1 to 6.
  const legendEntries: Array<LegendEntry> = series.values.map((_, i) => ({
    name: chart.categories[i] ?? String(i + 1),
    colorHex: sliceColor(chart, series, i),
    ...withFill(sliceFill(series, i)),
    ...withShadow(shadowAt(series, i)),
    outline: barOutline(series, i),
  }));
  const legend = layoutLegend(
    legendEntries,
    chart,
    { pos: chart.legendPos ?? 'r', under: titleBand(title, chart) },
    wPt,
    hPt,
    measure,
  );
  const margin = chart.byLibreOffice ? PLAIN_EDGE_PT : PLOT_MARGIN_PT;
  const top = margin + titleHeight(title, chart) + legend.topHeight;

  // §21.2.2.104 — the box the plot was sized to, where the author sized it,
  // and the room left by the title and the legend where they did not.
  const plotBox = chart.plotBox;
  const availW = plotBox
    ? plotBox.w * wPt
    : Math.max(1, wPt - 2 * margin - legend.leftWidth - legend.rightWidth);
  const availH = plotBox ? plotBox.h * hPt : Math.max(1, hPt - top - margin - legend.bottomHeight);
  const cx = plotBox ? (plotBox.x + plotBox.w / 2) * wPt : margin + legend.leftWidth + availW / 2;
  const cy = plotBox
    ? hPt - (plotBox.y + plotBox.h / 2) * hPt
    : margin + legend.bottomHeight + availH / 2;
  return { title, legend, availW, availH, cx, cy, margin };
}

/**
 * Where a label stands that the chart would set at (`bx`, `by`): there, or where
 * the author dragged it (§21.2.2.104) — its own corner as a fraction of the chart,
 * or that far from where the chart would set it — and always inside the chart.
 */
function whereMoved(
  box: PieLabelBox,
  bx: number,
  by: number,
  wPt: number,
  hPt: number,
  [edgeX, edgeY]: readonly [number, number] = [2, 2],
): { bx: number; by: number } {
  const moved = box.placement;
  if (moved?.edge) {
    if (moved.x !== undefined) bx = moved.x * wPt + box.width / 2;
    if (moved.y !== undefined) by = hPt - moved.y * hPt - box.height / 2;
  } else if (moved) {
    bx += (moved.x ?? 0) * wPt;
    by -= (moved.y ?? 0) * hPt;
  }
  return {
    bx: Math.min(Math.max(bx, box.width / 2 + edgeX), wPt - box.width / 2 - edgeX),
    by: Math.min(Math.max(by, box.height / 2 + edgeY), hPt - box.height / 2 - edgeY),
  };
}

/** A pie's label where it stands, by its middle. */
interface PlacedPieLabel {
  readonly box: PieLabelBox;
  readonly bx: number;
  by: number;
  /** Whether it is outside the pie there, or as high as it is moved to. */
  readonly offAt: (by: number) => boolean;
  /** Where its slice ends, toward it. */
  readonly end: readonly [number, number];
}

/** Spread a pie's labels, tie the ones off their slices to them, and print them. */
function pushPieLabels(
  placed: ReadonlyArray<PlacedPieLabel>,
  chart: LaidChart,
  series: ChartSeries,
  { labels, polylines }: { labels: Array<ChartLabel>; polylines: Array<ChartPolyline> },
  measure: MeasureText,
  stand = false,
): void {
  // Labels set outside the pie that would run into each other are stacked
  // apart, top down, as Excel's best fit spreads the names of a run of thin
  // slices — and kept off the chart's foot. A label its author placed stays
  // where they put it, and the ones the chart sets give way to it.
  const outside = placed
    .filter((p) => !stand && (p.box.where === 'out' || p.offAt(p.by)))
    .sort((a, b) => b.by - a.by);
  const overlaps = (a: PlacedPieLabel, b: PlacedPieLabel): boolean =>
    Math.abs(a.bx - b.bx) < (a.box.width + b.box.width) / 2 &&
    Math.abs(a.by - b.by) < (a.box.height + b.box.height) / 2 + 2;
  const fixed = outside.filter((p) => p.box.placement);
  const chartSet = outside.filter((p) => !p.box.placement);
  // Spreading compares each label with the ones before it, and a pie of a
  // hundred thousand slices — a file can ask for one — made that a hang:
  // past a few dozen labels a pie is a crowd no spreading reads, and they
  // stay where they stand.
  if (fixed.length + chartSet.length <= MOST_SPREAD_LABELS) {
    chartSet.forEach((here, k) => {
      // Every label its author placed is in the way wherever it stands, and so
      // is every one the chart set above this one; moving under one may land
      // on another, so the walk goes on until none is hit.
      const blocks = (other: PlacedPieLabel): boolean => overlaps(other, here);
      for (let pass = 0; pass <= fixed.length + k; pass++) {
        const hit = fixed.find(blocks) ?? chartSet.slice(0, k).find(blocks);
        if (!hit) break;
        here.by = hit.by - (hit.box.height + here.box.height) / 2 - 2;
      }
    });
    const lowest = chartSet.reduce<PlacedPieLabel | undefined>(
      (low, p) => (low === undefined || p.by < low.by ? p : low),
      undefined,
    );
    const under = lowest ? 2 - (lowest.by - lowest.box.height / 2) : 0;
    if (under > 0) for (const p of chartSet) p.by += under;
  }
  for (const { box, bx, by, offAt, end } of placed) {
    const moved = box.placement;
    // §21.2.2.183 — a label off its slice is tied back to it, where the chart
    // asks for leader lines; one dragged into the pie stands on its slice, and
    // takes none (orderOfCNumFmtElements.xlsx's 67%).
    // One the file wants past its slice's end needs none (our probe ch6).
    const apart = offAt(by) && (box.where === 'out' || moved !== undefined);
    const tied =
      chart.dataLabels?.showLeaderLines ??
      (!chart.byLibreOffice && chart.automatic?.leaderLines === true);
    const own = !chart.byLibreOffice && !moved;
    if (apart && tied && (!own || box.crowdedOut)) {
      const [ex, ey] = end;
      const tx = Math.min(Math.max(ex, bx - box.width / 2), bx + box.width / 2);
      const ty = Math.min(Math.max(ey, by - box.height / 2), by + box.height / 2);
      if (Math.hypot(tx - ex, ty - ey) > (own ? TOUCHING_PT : 3)) {
        polylines.push(
          ...leaderLine(chart.dataLabels, chart.byLibreOffice ? {} : autoLeader(chart), [
            [ex, ey],
            [tx, ty],
          ]),
        );
      }
    }
    const { face } = box;
    // White on the slice where the reader resolved no colour; the chart's own
    // colour off it, on a ring, or for a label the author typed.
    const colorHex =
      box.where === 'out' ||
      moved !== undefined ||
      box.custom ||
      chart.doughnut ||
      labelTextOf(chart, series, box.index)?.colorHex
        ? face.colorHex
        : 'FFFFFF';
    const { key } = box;
    const middle = bx + (key?.room.roomPt ?? 0) / 2;
    const look = { ...face, colorHex, align: 'center' } as const;
    const plainFirst = by - face.sizePt / 3 + ((box.lines.length - 1) / 2) * face.sizePt * 1.2;
    const set = labelRows(box.lines, face, (text) => widthIn(measure, text, face));
    const lines = chart.byLibreOffice
      ? box.lines.map((text, k): ChartLabel => {
          return { text, x: middle, y: plainFirst - k * face.sizePt * 1.2, ...look };
        })
      : set.rows.map(({ text, left, width, base }): ChartLabel => {
          return { text, x: middle + left + width / 2, y: by + base, ...look };
        });
    const half = chart.byLibreOffice ? (key?.wordsPt ?? 0) / 2 : set.half;
    const whole = key ? keyedLines(lines, key.entry, key.room, middle - half) : lines;
    labels.push(...turnedAbout(whole, [bx, by], box.angleDeg));
  }
}

/**
 * Lay out a pie/doughnut {@link Chart} into a {@link ChartScene}: the first
 * series' values become proportional wedges, each of a doughnut's its own ring
 * of them, with a legend instead of axes.
 *
 * @param chart   The pie/doughnut chart.
 * @param wPt     Frame width in points.
 * @param hPt     Frame height in points.
 * @param measure Text measurer used to size labels and the legend.
 * @returns The positioned scene primitives.
 */
export function buildPieScene(
  chart: LaidChart,
  wPt: number,
  hPt: number,
  measure: MeasureText,
): ChartScene {
  const rects: Array<ChartRect> = [];
  const wedges: Array<ChartWedge> = [];
  const labels: Array<ChartLabel> = [];

  const series = chart.series[0];
  // A slice is as large as its number, whatever the sign: Excel for Mac gives our
  // probe x9x's -20 a fifth of the pie, and labels it so.
  const values = series ? series.values.map(Math.abs) : [];
  const total = values.reduce((a, b) => a + b, 0);
  if (!series || total <= 0) return { rects, polylines: [], wedges, labels };
  if (chart.ofPie) {
    const second = secondPlotOf(chart.ofPie, values, total);
    if (second.size > 0) return ofPieScene(chart, series, values, second, wPt, hPt, measure);
  }
  if (chart.doughnut) return ringsScene(chart, series, wPt, hPt, measure);

  const { title, legend, availW, availH, cx, cy, margin } = pieFrame(
    chart,
    series,
    wPt,
    hPt,
    measure,
  );
  const plotBox = chart.plotBox;

  // §21.2.2.140 — a 3-D pie is a disc tilted to its view's elevation: an
  // ellipse `tilt` as tall as it is wide, standing `thickness` deep, its
  // front edge showing. A flat pie is the disc seen from straight above.
  const disc = chart.pie3D;
  const elevation = disc ? (Math.min(90, Math.max(0, disc.rotX)) * Math.PI) / 180 : Math.PI / 2;
  // Floored a little above edge-on, where the disc would vanish; the depth is
  // Excel's, read off its PDF: a quarter of the radius seen edge on, 0.17 of
  // it at 30°, shrinking with the square of the elevation's cosine.
  const tilt = Math.max(Math.sin(elevation), 0.02);
  const thickF = disc ? 0.25 * Math.cos(elevation) ** 2 : 0;
  // §21.2.2.61 — each slice stands out from the centre by its explosion, and
  // the pie shrinks so the farthest of them still fits.
  const explosionOfSlice = (i: number): number =>
    (atPoint(series.pointExplosions, i)?.percent ?? series.explosion ?? 0) / 100;
  let maxOut = 0;
  for (let i = 0; i < values.length; i++) {
    if ((values[i] ?? 0) > 0) maxOut = Math.max(maxOut, explosionOfSlice(i));
  }
  // In the author's box, and in the room left over, the pie fills it, its smaller
  // side whole, as Excel's PDF has both. The room is less where labels may stand
  // outside, however large they are.
  const plain = chart.byLibreOffice === true;
  const outer = !plotBox && !plain && mayLabelOutside(chart, series, values);
  const [roomW, roomH] = outer
    ? [labelledSide(availW, margin), labelledSide(availH, margin)]
    : [availW, availH];
  const fullR = Math.max(
    1,
    Math.min(roomW / 2 / (1 + maxOut), roomH / (2 * tilt * (1 + maxOut) + thickF)) *
      (plain && !plotBox ? 0.95 : 1),
  );

  // Excel pies start at 12 o'clock and sweep clockwise (negative in y-up),
  // turned by the first slice's angle (§21.2.2.68) or the 3-D view's.
  const turn = ((disc ? disc.rotY : (chart.firstSliceAngle ?? 0)) * Math.PI) / 180;
  const sweeps = values.map((v) => (v > 0 ? -(v / total) * 2 * Math.PI : 0));
  const starts: Array<number> = [];
  let ang = Math.PI / 2 - turn;
  for (const sweep of sweeps) {
    starts.push(ang);
    ang += sweep;
  }
  const midOf = (i: number): number => (starts[i] ?? 0) + (sweeps[i] ?? 0) / 2;

  // The labels first: what they say, where they stand and how much room they
  // take — a label set outside the pie takes its room from the pie's radius.
  const boxes = pieLabelBoxes(
    chart,
    series,
    values,
    total,
    sweeps,
    starts,
    fullR,
    wPt,
    measure,
    plain ? {} : { tilt },
  );
  // Under LibreOffice's profile each label set outside takes its room on its own
  // side: a label beside the pie its width, one over or under it its height — the
  // radius is what the tightest of them leaves. A label the author placed stands
  // where they put it, and takes none.
  const past = margin - PIE_LABEL_EDGE_PT;
  let room = fullR;
  for (const b of plotBox || !plain ? [] : boxes) {
    if (b.where !== 'out' || b.placement) continue;
    const c = Math.abs(Math.cos(b.mid));
    const sn = Math.abs(Math.sin(b.mid)) * tilt;
    if (c > 0.05) room = Math.min(room, (availW / 2 + past - PIE_LABEL_GAP - b.width) / c);
    if (sn > 0.05) room = Math.min(room, (availH / 2 + past - PIE_LABEL_GAP - b.height) / sn);
  }

  // The disc for a radius: its top face's centre — raised by half its depth,
  // so the face and the edge under it are centred together — and each
  // slice's own centre, moved out by its explosion.
  const discOf = (rr: number) => {
    const thickness = thickF * rr;
    const cyTop = cy + thickness / 2;
    const centre = (i: number): readonly [number, number] => {
      const out = explosionOfSlice(i) * rr;
      const mid = midOf(i);
      return [cx + Math.cos(mid) * out, cyTop + Math.sin(mid) * out * tilt];
    };
    const point = (i: number, t: number, along: number): readonly [number, number] => {
      const [x0, y0] = centre(i);
      return [x0 + Math.cos(t) * along, y0 + Math.sin(t) * along * tilt];
    };
    return { thickness, cyTop, centre, point };
  };

  // Where each label stands for a pie of radius `pieR` (the chart's place
  // for it, or the author's), kept inside the chart. A label the author
  // placed is placed in the chart's frame — from where it stood round the
  // full pie — and stays there however far the pie then gives way.
  const positionOf = (box: PieLabelBox, pieR: number): { bx: number; by: number } => {
    const rr = box.placement ? fullR : pieR;
    const d = discOf(rr);
    const i = box.index;
    const cos = Math.cos(box.mid);
    const sin = Math.sin(box.mid);
    // Where the chart would set it: inside a slice at the depth its position
    // asks for, or past the slice's end, leaning away from the pie on its own
    // side — under the disc's edge where the slice is in front.
    let bx: number;
    let by: number;
    if (box.where === 'out' && !plain) {
      const [px, py] = d.point(i, box.mid, rr);
      const [dx, dy] = outsideOffset(box, box.mid, box.crowdedOut === true);
      [bx, by] = [px + dx, py + dy - (sin < 0 ? d.thickness : 0)];
    } else if (box.inside) {
      [bx, by] = d.point(i, box.mid + box.inside.turn, box.inside.along);
    } else if (box.where === 'out') {
      const [px, py0] = d.point(i, box.mid, rr + PIE_LABEL_GAP / Math.max(tilt, 0.2));
      const py = sin < 0 ? py0 - d.thickness : py0;
      bx = px + (cos >= 0 ? box.width / 2 : -box.width / 2);
      by = py + (sin * box.height) / 2;
    } else {
      const depth = rr * (box.where === 'ctr' ? 0.5 : box.where === 'end' ? 0.75 : 0.6);
      [bx, by] = d.point(i, box.mid, depth);
    }
    return whereMoved(box, bx, by, wPt, hPt, plain ? undefined : LABEL_INSET_PT);
  };
  // …and no label meant to stand outside the pie lies over it: the pie gives
  // way to the labels set round it. 45544.xlsx's names stand where its author
  // dragged them round Excel's 3-D pie; a label dragged INTO its slice is
  // meant there, and is not in the way. Distances are the disc's own, its
  // height counted back up by its tilt.
  const across = (x: number, y: number, cyTop: number): number =>
    Math.hypot(x - cx, (y - cyTop) / tilt);
  let r = Math.max(fullR * 0.4, room);
  for (const box of plotBox ? [] : boxes) {
    if (box.where !== 'out' || !box.placement) continue;
    const { bx, by } = positionOf(box, r);
    const cyTop = discOf(fullR).cyTop;
    if (across(bx, by, cyTop) < fullR * 0.9) continue;
    const nx = Math.min(Math.max(cx, bx - box.width / 2), bx + box.width / 2);
    const ny = Math.min(Math.max(cyTop, by - box.height / 2), by + box.height / 2);
    r = Math.max(fullR * 0.4, Math.min(r, across(nx, ny, cyTop) - PIE_LABEL_GAP / 2));
  }

  const d = discOf(r);
  const polygons: Array<ChartPolygon> = [];
  if (disc) {
    // The edge first, back to front, then every slice's face over it: the
    // front of the disc shows its depth in each slice's colour, darkened, and
    // a slice standing out shows its cut sides.
    const sides: Array<ChartPolygon & { readonly depth: number }> = [];
    for (let i = 0; i < values.length; i++) {
      if ((values[i] ?? 0) <= 0) continue;
      const side = shadedPaint(slicePaint(chart, series, i), 0.7);
      const seam = side.fillHex && !side.fill ? { strokeHex: side.fillHex, widthPt: 0.5 } : {};
      const a0 = starts[i]!;
      const a1 = a0 + sweeps[i]!;
      for (const [from, to] of frontArcs(a1, a0)) {
        const topArc = arcPoints(from, to, (t) => d.point(i, t, r));
        const bottom = topArc.map(([x, y]) => [x, y - d.thickness] as const).reverse();
        sides.push({
          points: [...topArc, ...bottom],
          ...side,
          ...seam,
          depth: Math.min(...topArc.map(([, y]) => y)),
        });
      }
      if (explosionOfSlice(i) > 0) {
        const [x0, y0] = d.centre(i);
        for (const t of [a0, a1]) {
          const [ex, ey] = d.point(i, t, r);
          sides.push({
            points: [
              [x0, y0],
              [ex, ey],
              [ex, ey - d.thickness],
              [x0, y0 - d.thickness],
            ],
            ...side,
            ...seam,
            depth: Math.min(y0, ey),
          });
        }
      }
    }
    sides.sort((a, b) => b.depth - a.depth);
    for (const { depth: _depth, ...side } of sides) polygons.push(side);
    for (let i = 0; i < values.length; i++) {
      if ((values[i] ?? 0) <= 0) continue;
      const a0 = starts[i]!;
      const rule = sliceOutline(series, i);
      polygons.push({
        points: [d.centre(i), ...arcPoints(a0, a0 + sweeps[i]!, (t) => d.point(i, t, r))],
        ...slicePaint(chart, series, i),
        ...(rule.strokeHex
          ? { strokeHex: rule.strokeHex, widthPt: rule.strokeWidthPt ?? 0.75 }
          : {}),
      });
    }
  } else {
    for (let i = 0; i < values.length; i++) {
      if ((values[i] ?? 0) <= 0) continue;
      const [x0, y0] = d.centre(i);
      wedges.push({
        cx: x0,
        cy: y0,
        r,
        startRad: starts[i]!,
        sweepRad: sweeps[i]!,
        ...slicePaint(chart, series, i),
        ...sliceOutline(series, i),
      });
    }
  }

  const polylines: Array<ChartPolyline> = [];
  /** The explosion of the slice at an angle. */
  const outAt = (mid: number): number => {
    const turned = (((Math.PI / 2 - turn - mid) % (2 * Math.PI)) + 2 * Math.PI) % (2 * Math.PI);
    let end = 0;
    const i = sweeps.findIndex((sweep) => (end -= sweep) > turned);
    return explosionOfSlice(i);
  };
  const spots = boxes.map((box) => ({ ...box, ...positionOf(box, r) }));
  // Those no slice holds go round the pie together.
  const isCrowded = (box: PieLabelBox): boolean =>
    !plain && box.crowdedOut === true && !box.placement;
  const crowded = spots.filter(isCrowded);
  const round =
    crowded.length > 0 && crowded.length <= MOST_SPREAD_LABELS
      ? placeRound(
          crowded,
          { cx, cy: d.cyTop, r, tilt, drop: d.thickness, outAt: (mid) => outAt(mid) * r },
          {
            left: cx - availW / 2 - margin,
            right: cx + availW / 2 + margin,
            bottom: cy - availH / 2 - margin,
            top: cy + availH / 2 + margin,
          },
          spots.filter((box) => !isCrowded(box)),
        )
      : undefined;
  const placed = spots.map((box): PlacedPieLabel => {
    const { bx, by } = round?.[crowded.indexOf(box)] ?? box;
    const offAt = (y: number): boolean => across(bx, y, d.cyTop) >= r;
    return { box, bx, by, offAt, end: d.point(box.index, box.mid, r) };
  });
  pushPieLabels(
    placed,
    chart,
    series,
    { labels, polylines },
    measure,
    !plain && !(crowded.length && !round),
  );

  pushChartTitle(labels, title, wPt, hPt, chart, measure);
  legend.emit({ rects, labels, polylines, marks: [], wedges });
  return { rects, polylines, wedges, labels, ...(polygons.length > 0 ? { polygons } : {}) };
}

// ─── doughnut ───────────────────────────────────────────────────────────────
/**
 * §21.2.2.50 `c:doughnutChart` — a ring a series, the first inside, as wide as
 * each other between the hole (§21.2.2.82 `c:holeSize`) and the rim, as Excel
 * prints our probe ch7b. LibreOffice leaves the hole a ring's width whatever it
 * states. Only the outer ring's slices stand out: inferred.
 */
function ringsScene(
  chart: LaidChart,
  first: ChartSeries,
  wPt: number,
  hPt: number,
  measure: MeasureText,
): ChartScene {
  const rects: Array<ChartRect> = [];
  const polylines: Array<ChartPolyline> = [];
  const wedges: Array<ChartWedge> = [];
  const labels: Array<ChartLabel> = [];
  const { title, legend, availW, availH, cx, cy, margin } = pieFrame(
    chart,
    first,
    wPt,
    hPt,
    measure,
  );
  const plain = chart.byLibreOffice === true;
  const count = chart.series.length;
  const outer = chart.series[count - 1]!;
  const outOf = (i: number): number =>
    (atPoint(outer.pointExplosions, i)?.percent ?? outer.explosion ?? 0) / 100;
  // Excel makes room for a series that is moved out, not for a slice of it that is by
  // itself; and as much for labels as in a pie, though these stand in the rings.
  const maxOut = plain
    ? Math.max(0, ...outer.values.flatMap((v, i) => (v === 0 ? [] : [outOf(i)])))
    : (outer.explosion ?? 0) / 100;
  const isLabelled = chart.series.some(
    (series, order) =>
    series.values.some((v, idx) => v !== 0 && pointLabelText(chart, { series, order, idx, percentage: '%' })), // prettier-ignore
  );
  const [roomW, roomH] =
    isLabelled && !plain && !chart.plotBox
      ? [labelledSide(availW, margin), labelledSide(availH, margin)]
      : [availW, availH];
  const fullR = Math.max(
    1,
    (Math.min(roomW, roomH) / 2 / (1 + maxOut)) * (plain && !chart.plotBox ? 0.95 : 1),
  );
  const hole = plain ? 1 / (count + 1) : (chart.holePercent ?? 50) / 100;
  chart.series.forEach((series, k) => {
    const values = series.values.map(Math.abs);
    const total = values.reduce((a, b) => a + b, 0);
    if (total <= 0) return;
    const rimOf = (rings: number): number => fullR * (hole + ((1 - hole) * rings) / count);
    const [innerR, r] = [rimOf(k), rimOf(k + 1)];
    const sweeps = values.map((v) => (v > 0 ? -(v / total) * 2 * Math.PI : 0));
    let turned = Math.PI / 2 - ((chart.firstSliceAngle ?? 0) * Math.PI) / 180;
    const starts = sweeps.map((sweep) => (turned += sweep) - sweep);
    const point = (i: number, along: number): readonly [number, number] => {
      const mid = starts[i]! + sweeps[i]! / 2;
      const far = along + (series === outer ? outOf(i) * fullR : 0);
      return [cx + Math.cos(mid) * far, cy + Math.sin(mid) * far];
    };
    values.forEach((v, i) => {
      if (v <= 0) return;
      const [x, y] = point(i, 0);
      wedges.push({
        cx: x,
        cy: y,
        r,
        innerR,
        startRad: starts[i]!,
        sweepRad: sweeps[i]!,
        ...slicePaint(chart, series, i),
        ...sliceOutline(series, i),
      });
    });
    const boxes = pieLabelBoxes(
      chart,
      series,
      values,
      total,
      sweeps,
      starts,
      fullR,
      wPt,
      measure,
      plain ? {} : { tilt: 1 },
    );
    const placed = boxes.map((box): PlacedPieLabel => {
      const [x, y] = point(box.index, (innerR + r) / 2);
      const { bx, by } = whereMoved(box, x, y, wPt, hPt, plain ? undefined : LABEL_INSET_PT);
      const offAt = (at: number): boolean => Math.hypot(bx - cx, at - cy) >= fullR;
      return { box, bx, by, offAt, end: point(box.index, r) };
    });
    pushPieLabels(placed, chart, series, { labels, polylines }, measure, !plain);
  });
  pushChartTitle(labels, title, wPt, hPt, chart, measure);
  legend.emit({ rects, labels, polylines, marks: [], wedges });
  return { rects, polylines, wedges, labels };
}

// ─── pie of pie, bar of pie ─────────────────────────────────────────────────
/**
 * §21.2.2.196 `c:splitType` — the points of the second plot, none where they are
 * nothing together. Left to the application, they are the last third, as many as
 * Microsoft's own examples have there: two of four to six, three of seven to nine.
 */
function secondPlotOf(
  { split, splitAt = 0, secondPoints = [] }: ChartOfPie,
  values: ReadonlyArray<number>,
  total: number,
): ReadonlySet<number> {
  const n = values.length;
  const last = split === 'position' ? splitAt : Math.ceil(n / 3);
  const named = new Set(split === 'custom' ? secondPoints : []);
  const isSecond = (v: number, i: number): boolean => {
    if (split === 'custom') return named.has(i);
    if (split === 'value') return v < splitAt;
    if (split === 'percent') return (v / total) * 100 < splitAt;
    return i >= n - last;
  };
  const second = new Set(values.flatMap((v, i) => (isSecond(v, i) ? [i] : [])));
  return [...second].some((i) => values[i]! > 0) ? second : new Set();
}

/** What Office calls the slice that stands for the second plot's points. */
export const OTHER_SLICE = 'Other';
/** The second plot's bar, of its height. */
const SECOND_BAR_WIDTH = 0.5;
/** The gap between the plots, of the first pie's radius, at a `c:gapWidth` of 100… */
const PIE_PLOT_GAP = 1;
/** …and before a bar. */
const BAR_PLOT_GAP = 0.5;
/** The room at either side for labels that may stand outside them, of the chart's width. */
const OF_PIE_LABEL_ROOM = 1 / 16;
/** Between the slice of the second plot's points and its name. */
const OTHER_LABEL_GAP = 2;

/** A pie, or the bar beside one: its points with something to show, and where they are. */
interface PiePart {
  readonly values: ReadonlyArray<number>;
  readonly starts: ReadonlyArray<number>;
  readonly sweeps: ReadonlyArray<number>;
  /** How far its slices stand out from its middle, of its radius: the farthest. */
  readonly out: number;
}

/**
 * §21.2.2.126 `c:ofPieChart` — the first pie, turned so that the slice of all the
 * second plot's points faces it, and that plot beside it: a pie turned as far, or a
 * bar of them stacked from the top down. Its size is of the first's
 * (`c:secondPieSize`), and so is a share: a point has the same percentage in either.
 * Every length is as Excel for Mac prints our probe ch2, to a tenth of a point.
 */
function ofPieScene(
  chart: LaidChart,
  series: ChartSeries,
  values: ReadonlyArray<number>,
  second: ReadonlySet<number>,
  wPt: number,
  hPt: number,
  measure: MeasureText,
): ChartScene {
  const { asBar = false, sizePercent = 75, seriesLine } = chart.ofPie!;
  const rects: Array<ChartRect> = [];
  const wedges: Array<ChartWedge> = [];
  const labels: Array<ChartLabel> = [];
  const polylines: Array<ChartPolyline> = [];
  const { title, legend, availW, availH, cx, cy, margin } = pieFrame(
    chart,
    series,
    wPt,
    hPt,
    measure,
  );

  // The slice of the second plot's points is the point after the last.
  const other = values.length;
  const total = values.reduce((a, b) => a + b, 0);
  const rest = [...second].reduce((a, i) => a + values[i]!, 0);
  const shares = wholePercents(values, total);
  const percents = [...shares, [...second].reduce((a, i) => a + shares[i]!, 0)];
  const named: Chart = {
    ...chart,
    categories: [...values.map((_, i) => chart.categories[i] ?? String(i + 1)), OTHER_SLICE],
  };
  const all: ChartSeries = { ...series, values: [...series.values, rest] };
  const outOf = (i: number): number =>
    (atPoint(series.pointExplosions, i)?.percent ?? series.explosion ?? 0) / 100;
  const partOf = (own: ReadonlyArray<number>, sum: number, from: number): PiePart => {
    const sweeps = own.map((v) => -(v / sum) * 2 * Math.PI);
    let at = from;
    const starts = sweeps.map((sweep) => (at += sweep) - sweep);
    const out = own.reduce((most, v, i) => (v > 0 ? Math.max(most, outOf(i)) : most), 0);
    return { values: own, starts, sweeps, out };
  };
  const facing = (rest / total) * Math.PI;
  const first = partOf([...values.map((v, i) => (second.has(i) ? 0 : v)), rest], total, -facing);
  const next = partOf(
    values.map((v, i) => (second.has(i) ? v : 0)),
    rest,
    -facing,
  );

  // Everything in radii of the first pie, and then as large as the room takes.
  const size = Math.min(200, Math.max(5, sizePercent)) / 100;
  const nextOut = asBar ? 0 : next.out;
  const nextW = asBar ? 2 * size * SECOND_BAR_WIDTH : 2 * size * (1 + nextOut);
  const gapOf = asBar ? BAR_PLOT_GAP : PIE_PLOT_GAP;
  const gap = (Math.min(500, chart.gapPercent ?? 100) / 100) * gapOf;
  const wide = 2 * (1 + first.out) + gap + nextW;
  const high = 2 * Math.max(1 + first.out, size * (1 + nextOut));
  const spare = chart.plotBox ? 0 : 2 * (PLOT_MARGIN_PT - margin);
  const fitted = (besides: number): number =>
    Math.max(1, Math.min((availW - spare - besides) / wide, (availH - spare) / high));

  /** Both plots for a radius of the first: their middles, their points and their labels. */
  const layoutAt = (r: number) => {
    const x1 = cx - (wide * r) / 2 + (1 + first.out) * r;
    const x2 = cx + (wide * r) / 2 - (nextW * r) / 2;
    const r2 = size * r;
    const bar = { x: x2 - (nextW * r) / 2, w: nextW * r };
    const tall = (i: number): number => (next.values[i]! / rest) * 2 * r2;
    let top = cy + r2;
    const bases = next.values.map((_, i) => (top -= tall(i)));
    const slice = (part: PiePart, i: number) => {
      const own = part === first ? r : r2;
      const mid = part.starts[i]! + part.sweeps[i]! / 2;
      const x0 = (part === first ? x1 : x2) + Math.cos(mid) * outOf(i) * own;
      const y0 = cy + Math.sin(mid) * outOf(i) * own;
      return { x0, y0, r: own, mid };
    };
    const boxesOf = (part: PiePart, own: PieLabelRoom): ReadonlyArray<PieLabelBox> => {
      const radius = part === first ? r : r2;
      const { starts, sweeps } = part;
      return pieLabelBoxes(
        named,
        all,
        part.values,
        total,
        sweeps,
        starts,
        radius,
        wPt,
        measure,
        own,
      );
    };
    const onPie = (part: PiePart, box: PieLabelBox): PlacedPieLabel => {
      const { x0, y0, r: own, mid } = slice(part, box.index);
      // The slice of the others faces the second plot: its name stands close by it
      // in the gap, and on the slice where that is too narrow.
      const isOther = box.index === other;
      const crowded = isOther && box.width + OTHER_LABEL_GAP > gap * r;
      const outside = box.where === 'out' && !crowded;
      const at = (along: number) =>
        [x0 + Math.cos(mid) * along, y0 + Math.sin(mid) * along] as const;
      const inside = box.where === 'ctr' ? 0.5 : box.where === 'end' ? 0.75 : 0.6;
      let [bx, by] = at(outside ? own + (isOther ? OTHER_LABEL_GAP : PIE_LABEL_GAP) : own * inside);
      if (outside) {
        bx += (Math.cos(mid) >= 0 ? box.width : -box.width) / 2;
        by += (Math.sin(mid) * box.height) / 2;
      }
      const stands = whereMoved(box, bx, by, wPt, hPt);
      const offAt = (y: number): boolean => Math.hypot(stands.bx - x0, y - y0) >= own;
      return { box, ...stands, offAt, end: at(own) };
    };
    // Left to the chart, a bar's labels stand beside it, whether or not they would fit it.
    const onBar = (fitted: PieLabelBox): PlacedPieLabel => {
      const box = fitted.where === 'in' ? { ...fitted, where: 'out' as const } : fitted;
      const y = bases[box.index]! + tall(box.index) / 2;
      const right = bar.x + bar.w;
      const x = box.where === 'out' ? right + PIE_LABEL_GAP + box.width / 2 : bar.x + bar.w / 2;
      const stands = whereMoved(box, x, y, wPt, hPt);
      const off = stands.bx < bar.x || stands.bx > right;
      return { box, ...stands, offAt: () => off, end: [right, y] };
    };
    const placed = [
      ...boxesOf(first, { percents }).map((box) => onPie(first, box)),
      ...(asBar
        ? boxesOf(next, { percents, across: bar.w, tall }).map(onBar)
        : boxesOf(next, { percents }).map((box) => onPie(next, box))),
    ];
    return { x1, x2, r2, bar, bases, tall, slice, placed };
  };
  // A label the chart sets outside a plot takes its room from both of them.
  const past = chart.plotBox ? 0 : margin - PIE_LABEL_EDGE_PT;
  const inRoom = ({ box, bx, by }: PlacedPieLabel): boolean =>
    box.where !== 'out' ||
    box.placement !== undefined ||
    (Math.abs(bx - cx) + box.width / 2 <= availW / 2 + past &&
      Math.abs(by - cy) + box.height / 2 <= availH / 2 + past);
  let fullR = fitted(0);
  let at = layoutAt(fullR);
  const mayLeave = at.placed.some(({ box }) => box.where === 'in' || box.where === 'out');
  if (mayLeave && !chart.plotBox) at = layoutAt((fullR = fitted(2 * OF_PIE_LABEL_ROOM * wPt)));
  let r = fullR;
  const gives = !chart.plotBox && at.placed.length <= MOST_SPREAD_LABELS;
  while (gives && r > fullR * 0.4 && !at.placed.every(inRoom)) at = layoutAt((r *= 0.95));

  const paint = (i: number) => ({
    ...slicePaint(chart, series, i),
    ...sliceOutline(series, i),
  });
  for (const part of asBar ? [first] : [first, next]) {
    part.values.forEach((v, i) => {
      if (v <= 0) return;
      const { x0, y0, r: own } = at.slice(part, i);
      wedges.push({
        cx: x0,
        cy: y0,
        r: own,
        startRad: part.starts[i]!,
        sweepRad: part.sweeps[i]!,
        ...paint(i),
      });
    });
  }
  if (asBar) {
    const { x, w } = at.bar;
    next.values.forEach((v, i) => {
      if (v > 0) rects.push({ x, y: at.bases[i]!, w, h: at.tall(i), ...paint(i) });
    });
  }

  // §21.2.2.176 — the slice's two corners tied to the second plot's: a bar's, or where
  // the line touches the second pie; and where the slice is so wide that the line would
  // cross its own pie, from where it touches that.
  const stroke = seriesLine
    ? groupStroke({ widthPt: chart.autoLinePt ?? 0.75, ...seriesLine })
    : null;
  if (stroke) {
    const { x0, y0 } = at.slice(first, other);
    const away = asBar ? at.bar.x - x0 : at.x2 - x0;
    const span = Math.hypot(away, asBar ? at.r2 : 0);
    const touching = asBar
      ? Math.atan2(at.r2, away) + Math.acos(Math.min(1, r / span))
      : Math.acos(Math.min(1, Math.max(-1, (r - at.r2) / away)));
    const from = Math.min(facing, touching);
    const start = [Math.cos(from) * r, Math.sin(from) * r] as const;
    let end: readonly [number, number] = [away, at.r2];
    if (!asBar) {
      const [dx, dy] = [start[0] - away, start[1]];
      const onSecond = Math.atan2(dy, dx) - Math.acos(Math.min(1, at.r2 / Math.hypot(dx, dy)));
      end = [away + Math.cos(onSecond) * at.r2, Math.sin(onSecond) * at.r2];
    }
    for (const side of [1, -1]) {
      const points = [start, end].map(([x, y]): readonly [number, number] => [
        x0 + x,
        y0 + side * y,
      ]);
      polylines.push({ points, ...stroke });
    }
  }

  pushPieLabels(at.placed, named, all, { labels, polylines }, measure);
  pushChartTitle(labels, title, wPt, hPt, chart, measure);
  legend.emit({ rects, labels, polylines, marks: [], wedges });
  return { rects, polylines, wedges, labels };
}

// ─── radar chart ────────────────────────────────────────────────────────────
// What Excel for Mac's prints of our probes rad1, rad2 and rad3 measure of a radar:
// 133 of them, in names of 7, 10 and 14 pt.
/** Between the edge of the chart and the name nearest it: 5.2 pt off one of 10. */
const radarMarginPt = (sizePt: number): number => 2.05 + 0.318 * sizePt;
/** How far out along its spoke a name stands, of the radius: the near side of its middle… */
const NAME_REACH = 1.04;
/** …or, on an upright spoke, this far short of the nearest of its lines. */
const NAME_RISE_PT = 0.9;
/** What a circle keeps for that, whatever its radius. */
const NAME_GAP_PT = 2.76;
/** The names that ask for room over and under the circle: up to some 55° off the upright. */
const NAME_OVER = 0.57;
/** What a circle keeps of its width beside the widest name, over that and the margin. */
const NAME_ROOM_PT = 3;
/** How far under the middle of a line its baseline lies, of its size. */
const NAME_DROP = 0.308;
/** Between the upright spoke and the values beside it, of their size. */
const SPOKE_VALUE_GAP = 1.014;
/** How far out from its point the middle of a data label stands, of the radius. */
const RADAR_LABEL_REACH = 0.2;

/**
 * §21.2.2.153 — lay out a radar {@link Chart} into a {@link ChartScene}: a spoke for each
 * category, the first of them upright and the rest clockwise, each series a line
 * round them through its values, or the area inside it, and the value axis'
 * gridlines rings from spoke to spoke. Its values are labelled up the first
 * spoke, and its tick marks cross every one. The spokes themselves are ruled only
 * where {@link Chart.radarSpokes} says so. A name takes a quarter of the chart's
 * width, and the lines that the circle has room for, the last ending in "…" where
 * more are cut. Excel for Mac's prints of our probes rad1, rad2 and rad3, the 129
 * without a legend; they lack their points' markers, as those of the line charts
 * beside them do: the legend has them, and they are drawn here.
 *
 * @param chart   The radar chart.
 * @param wPt     Frame width in points.
 * @param hPt     Frame height in points.
 * @param measure Text measurer used to size labels and the legend.
 * @returns The positioned scene primitives.
 */
export function buildRadarScene(
  chart: Chart,
  wPt: number,
  hPt: number,
  measure: MeasureText,
): ChartScene {
  const rects: Array<ChartRect> = [];
  const polylines: Array<ChartPolyline> = [];
  const gridlines: Array<ChartPolyline> = [];
  const polygons: Array<ChartPolygon> = [];
  const labels: Array<ChartLabel> = [];
  const sink: MarkerSink = { marks: [], wedges: [] };
  const title = titleLines(chart, wPt, measure);
  const legend = buildLegendBlock(chart, wPt, hPt, measure);
  const catFace = faceOf(chart, 'catAxis');
  const valFace = faceOf(chart, 'valAxis');

  const count = catCount(chart);
  const turn = ((chart.catAxisReversed ? 1 : -1) * 2 * Math.PI) / Math.max(1, count);
  const spokes = Array.from({ length: count }, (_, c) => {
    const [cos, sin] = onCircle(0, 0, 1, Math.PI / 2 + c * turn);
    return { cos: Math.abs(cos) < 1e-9 ? 0 : cos, sin };
  });
  const named = chart.catAxisDeleted !== true && chart.catTickLabelPos !== 'none';
  const nameOf = (c: number): string =>
    chart.categories.length > 0 ? (chart.categories[c] ?? '') : String(c + 1);

  // The room its author gave the plot, or what the title and the legend leave;
  // and the circle that fits it with its categories' names round it.
  const box = chart.plotBox;
  const room = box
    ? { x: box.x * wPt, y: (1 - box.y - box.h) * hPt, w: box.w * wPt, h: box.h * hPt }
    : {
        x: legend.leftWidth,
        y: legend.bottomHeight,
        w: wPt - legend.leftWidth - legend.rightWidth,
        h: hPt - legend.bottomHeight - legend.topHeight - titleHeight(title, chart),
      };
  const cx = room.x + room.w / 2;
  const cy = room.y + room.h / 2;
  const widest = Math.max(1, Math.min(room.w, room.h) / 2);
  const line = lineHeight(catFace.sizePt);
  const margin = box ? 0 : named ? radarMarginPt(catFace.sizePt) : PLOT_MARGIN_PT;
  const widthOf = (text: string): number => widthIn(measure, text, catFace);
  const nameRoom = Math.max(line, (room.w - (box ? 0 : 22)) / 4);
  // Of the spokes, those at least so far apart at the end of a radius: every Nth.
  const spacedBy = (apartPt: number, radius: number, step = 1): ReadonlyArray<number> => {
    const every = Math.max(1, Math.ceil((count * apartPt) / (2 * Math.PI * radius * step))) * step;
    return Array.from({ length: Math.ceil(count / every) }, (_, k) => k * every);
  };
  const namedSpokes = named ? spacedBy(line, widest) : [];
  const nameStep = namedSpokes[1] ?? 1;
  const whole = namedSpokes.map((c) => wrapWithin(nameOf(c), nameRoom, widthOf));
  // A cut name's "…" hangs past the width it is placed by.
  const placedWidth = (lines: ReadonlyArray<string>): number =>
    lines.reduce((w, text) => Math.max(w, widthOf(text.replace(/…$/, ''))), 0);
  // The circle that leaves its upright names the room of so many lines, and the one
  // that leaves its widest name room beside it.
  const free = room.h / 2 - margin;
  const under = (count: number): number => free - NAME_GAP_PT - NAME_RISE_PT - count * line;
  const beside = (lines: ReadonlyArray<ReadonlyArray<string>>): number => {
    let wide = widest - margin;
    for (const [k, name] of lines.entries()) {
      const { cos, sin } = spokes[namedSpokes[k]!]!;
      if (cos === 0) continue;
      wide = Math.min(wide, room.w / 2 - margin - NAME_GAP_PT - NAME_ROOM_PT - placedWidth(name));
      const up = Math.abs(sin);
      if (up > 0.05) wide = Math.min(wide, (free - (name.length * line) / 2) / up - NAME_GAP_PT);
    }
    return wide;
  };
  // Excel holds the lines of one name to four radii over the number of them.
  const held = (radius: number): number => Math.max(1, Math.floor((4 * radius) / (count * line)));
  const cutTo = (most: number): ReadonlyArray<ReadonlyArray<string>> =>
    whole.map((lines) =>
      lines.length > most ? cutToLines(lines, most, nameRoom, widthOf) : lines,
    );
  const tallest = (is: (up: number) => boolean): number =>
    Math.max(
      1,
      ...whole.filter((_, k) => is(Math.abs(spokes[namedSpokes[k]!]!.sin))).map((l) => l.length),
    );
  const least = widest * 0.4;
  const circle = (): { r: number; names: ReadonlyArray<ReadonlyArray<string>> } => {
    if (box?.inner) return { r: widest, names: cutTo(held(widest)) };
    if (whole.length === 0) return { r: Math.max(least, widest - margin), names: whole };
    // Names too long for the circle that one line leaves are cut for it, and it stays
    // where it is their width that sets it; the others have the room they ask for.
    const most = held(under(1));
    const cut = tallest(() => true) > most;
    const asked = cut ? 1 : tallest((up) => up === 1);
    const wide = Math.max(least, beside(cutTo(most)));
    if (wide <= under(asked)) return { r: wide, names: cut ? cutTo(held(wide)) : whole };
    let over = Math.min(
      most,
      tallest((up) => up > NAME_OVER),
    );
    while (over > 1 && under(over) < least) over--;
    const r = Math.max(least, Math.min(wide, under(over)));
    return { r, names: cutTo(held(r)) };
  };
  const { r, names } = circle();
  const ruledSpokes = spacedBy(1, r);

  const [lo, hi] = extentOf(chart.series.flatMap((s) => plottedValues(chart, s))) ?? [0, 1];
  // Its axis ends at the first step at its largest value or past it, with no room over
  // that, and has the steps that would fit a circle with no names round it.
  const scale = axisScale(chart, lo, hi, intervalsThatFit(widest, valFace.sizePt, false, chart), 0);
  // How far out a value stands, which may be past the circle's edge.
  const reach = (v: number): number => {
    const share = fractionOf(v, scale);
    return r * Math.max(0, chart.valAxisReversed ? 1 - share : share);
  };
  const along = (c: number, off: number): readonly [number, number] => {
    const { cos, sin } = spokes[c]!;
    return [cx + cos * off, cy + sin * off];
  };

  const pushRings = (rule: Omit<ChartPolyline, 'points'>, offsets: ReadonlyArray<number>): void => {
    if (count < 2) return;
    for (const off of offsets) {
      if (off <= 0) continue;
      const ring = ruledSpokes.map((c) => along(c, off));
      gridlines.push({ points: [...ring, ring[0]!], ...rule });
    }
  };
  const units = valueUnits(scale, chart.valAxisMarks, reach);
  const minorGrid = chart.valAxisMarks?.minorGridLine;
  if (minorGrid && !minorGrid.none) pushRings(minorGridStroke(minorGrid), betweenMajors(units));
  if (!chart.gridLine?.none) pushRings(gridStroke(chart.gridLine), units.major);
  const spokeRule = axisStroke(chart.valAxisLine);
  if (spokeRule) {
    if (chart.radarSpokes) {
      for (const c of ruledSpokes) {
        polylines.push({ points: [[cx, cy], along(c, r)], ...spokeRule });
      }
    }
    // A mark stands out on the side of the upright spoke its values are on.
    const mark = (side: ChartTickMark | undefined, lengthPt: number, at: AxisUnits['major']) => {
      if (!side) return;
      const marked = spacedBy(lengthPt, r);
      for (const off of at.filter((o) => o > 0)) {
        for (const c of marked) {
          const { cos, sin } = spokes[c]!;
          const [x, y] = along(c, off);
          const aside = (by: number): readonly [number, number] => [x - sin * by, y + cos * by];
          const ends = [side === 'in' ? 0 : lengthPt, side === 'out' ? 0 : -lengthPt];
          polylines.push({ points: ends.map(aside), ...spokeRule });
        }
      }
    };
    const major = MARK_LENGTH * valFace.sizePt;
    mark(chart.valAxisMarks?.minor, major * MINOR_MARK_SHARE, units.minor);
    mark(chart.valAxisMarks?.major, major, units.major);
  }

  const size = [wPt, hPt] as const;
  for (const [order, series] of chart.series.entries()) {
    const color = seriesColor(chart, series, order);
    const plots = pointPlots(chart, series);
    const pointAt = (c: number): readonly [number, number] =>
      along(c, reach(series.values[c] ?? 0));
    const heldAt = (c: number): readonly [number, number] =>
      along(c, Math.min(r, reach(series.values[c] ?? 0)));
    const label = (c: number): void => {
      const off = Math.min(r, reach(series.values[c] ?? 0)) + RADAR_LABEL_REACH * r;
      const spot: LabelSpot = { at: along(c, off), side: 'centre', gap: 0 };
      pushPointLabel({ labels, polylines }, chart, { series, order, idx: c }, spot, size, measure);
    };
    if (!drawsLines(chart, 'radar')) {
      // An area is cut to the centre where a point has no value.
      const shown = spokes.map((_, c) => c).filter((c) => plots(c) !== 'past');
      const points = shown.map((c) => (plots(c) === 'value' ? heldAt(c) : ([cx, cy] as const)));
      const ruled = series.line?.none ? undefined : series.line?.colorHex;
      if (points.length > 2) {
        polygons.push({
          points: ruled ? [...points, points[0]!] : points,
          ...areaPaint(chart, series, order),
          ...(ruled ? { strokeHex: ruled, widthPt: series.line?.widthPt ?? 0.75 } : {}),
        });
      }
      for (const c of shown) if (plots(c) === 'value') label(c);
      continue;
    }
    // Round from the first point it misses, or from the first and back to it.
    const missed = spokes.findIndex((_, c) => plots(c) === 'gap');
    const round = spokes.map((_, k) => (missed + 1 + k) % count);
    const runs = lineRuns(chart, series, round);
    for (const run of runs) {
      const points = run.map(pointAt);
      for (const [k, c] of run.entries()) {
        const [x, y] = points[k]!;
        const inside = Math.abs(x - cx) <= r + 0.01 && Math.abs(y - cy) <= r + 0.01;
        if (chart.lineMarkers && inside)
          pushMarker(sink, chart, markedAt(series, c), order, x, y, color);
        label(c);
      }
      if (series.line?.none && !series.pointLines) continue;
      if (points.length > 1) {
        const closed = missed < 0 && points.length > 2;
        const pieces = strokesThrough(
          chart,
          series,
          closed ? [...points, points[0]!] : points,
          closed ? [...run, run[0]!] : run,
          color,
        );
        const square = [cx - r - 0.01, cy - r - 0.01, cx + r + 0.01, cy + r + 0.01] as const;
        for (const piece of pieces) {
          const cut = cutToBox(piece.points, square);
          polylines.push(...cut.map((kept) => ({ ...piece, points: kept })));
        }
      } else if (runs.length === 1) {
        const [x, y] = points[0]!;
        rects.push({ x: x - 1.5, y: y - 1.5, w: 3, h: 3, fillHex: color });
      }
    }
  }

  if (chart.valAxisDeleted !== true && chart.valTickLabelPos !== 'none') {
    const write = chartValueFormatter(chart) ?? formatTick;
    ticks(scale).forEach((v, i) => {
      labels.push({
        text: write(v),
        x: cx - SPOKE_VALUE_GAP * valFace.sizePt,
        y: cy + units.major[i]! - LABEL_BASELINE_DROP * valFace.sizePt,
        ...valFace,
        align: 'right',
      });
    });
  }
  for (const c of named ? spacedBy(line, r, nameStep) : []) {
    const lines = names[c / nameStep]!;
    const { cos, sin } = spokes[c]!;
    const [x, y] = along(c, NAME_REACH * r);
    // Its lines are centred on the widest of them.
    const half = cos === 0 ? 0 : placedWidth(lines) / 2;
    const middle = cos === 0 ? y + Math.sign(sin) * (NAME_RISE_PT + (lines.length * line) / 2) : y;
    const first = middle + ((lines.length - 1) * line) / 2 - NAME_DROP * catFace.sizePt;
    lines.forEach((text, k) => {
      if (!text) return;
      labels.push({
        text,
        x: x + Math.sign(cos) * half + (text.endsWith('…') ? widthOf('…') / 2 : 0),
        y: first - k * line,
        ...catFace,
        align: 'center',
      });
    });
  }
  pushChartTitle(labels, title, wPt, hPt, chart, measure);
  legend.emit({ rects, labels, polylines, ...sink });
  const plotBackground = plotGround(chart, { x: cx - r, y: cy - r, w: 2 * r, h: 2 * r });
  return {
    rects,
    polylines,
    gridlines,
    ...(plotBackground ? { plotBackground } : {}),
    ...sink,
    labels,
    polygons,
  };
}

/**
 * The parts of an arc from `from` to `to` (radians, `from` < `to`) that lie
 * on the disc's front half — below its centre in the y-up frame, where sin
 * is negative — each as a [from, to] pair.
 */
function frontArcs(from: number, to: number): Array<readonly [number, number]> {
  const out: Array<readonly [number, number]> = [];
  // The front half is (π, 2π) modulo 2π; walk the arc's turns.
  const TAU = 2 * Math.PI;
  const k0 = Math.floor((from - Math.PI) / TAU) - 1;
  const k1 = Math.ceil((to - Math.PI) / TAU) + 1;
  for (let k = k0; k <= k1; k++) {
    const lo = Math.max(from, Math.PI + k * TAU);
    const hi = Math.min(to, TAU + k * TAU);
    if (hi - lo > 1e-6) out.push([lo, hi]);
  }
  return out;
}

/** Points along an arc from `a0` by its sweep to `a1`, one every 3.75°. */
function arcPoints(
  a0: number,
  a1: number,
  at: (t: number) => readonly [number, number],
): Array<readonly [number, number]> {
  const n = Math.max(2, Math.ceil(Math.abs(a1 - a0) / (Math.PI / 48)));
  const out: Array<readonly [number, number]> = [];
  for (let k = 0; k <= n; k++) out.push(at(a0 + ((a1 - a0) * k) / n));
  return out;
}

/** `hex` with each channel scaled by `f` — a darker shade of it below 1. */
function shadeHex(hex: string, f: number): string {
  const n = parseInt(hex, 16);
  const ch = (shift: number): string =>
    Math.max(0, Math.min(255, Math.round(((n >> shift) & 255) * f)))
      .toString(16)
      .padStart(2, '0');
  return `${ch(16)}${ch(8)}${ch(0)}`.toUpperCase();
}

/** The room kept between a pie and a label set outside it. */
const PIE_LABEL_GAP = 6;
/** …and between such a label and the chart's edge. */
const PIE_LABEL_EDGE_PT = 4;
/** The farthest from its slice's end that a label still touches the pie: its box's insets and a little. */
const TOUCHING_PT = 5;

/** The height of a line of a face. */
const lineOf = (face: TextFace): number => {
  const { over, under } = faceLine(face);
  return over + under;
};

/** The most labels round a pie that are spread apart (see buildPieScene). */
const MOST_SPREAD_LABELS = 64;

/** A slice's label, measured before the pie is sized. */
interface PieLabelBox {
  /** The slice's index. */
  readonly index: number;
  readonly mid: number;
  readonly lines: ReadonlyArray<string>;
  readonly width: number;
  readonly height: number;
  readonly face: TextFace;
  /** Inside the slice — at its middle, its centre or its end — or outside it. */
  readonly where: 'in' | 'ctr' | 'end' | 'out';
  /** …where in the slice, for one at its end or fitted into it. */
  readonly inside?: InsideSpot;
  /** Outside for want of room inside, not because the file has it there. */
  readonly crowdedOut?: boolean;
  readonly placement?: { readonly x?: number; readonly y?: number; readonly edge?: boolean };
  readonly custom: boolean;
  /** How far it is turned; its width and its height are what it takes so. */
  readonly angleDeg: number;
  /** The key before its words, and the room it takes, which its width holds. */
  readonly key?: {
    readonly entry: Omit<LegendEntry, 'name'>;
    readonly room: LabelKeyRoom;
    /** The width of its words alone. */
    readonly wordsPt: number;
  };
}

/** What a pie's labels are not told by the pie: that of a second plot (§21.2.2.126). */
interface PieLabelRoom {
  /** Each point's share in whole percents, where it is of more than the slices here. */
  readonly percents?: ReadonlyArray<number>;
  /** The room across and up a point's part of a bar. */
  readonly across?: number;
  readonly tall?: (idx: number) => number;
  /** Of a pie by itself, laid out as Excel does it: what is seen of its height. */
  readonly tilt?: number;
}

/** Whether a label of a pie may stand outside it: one shown, and not told to stay within. */
function mayLabelOutside(
  chart: Chart,
  series: ChartSeries,
  values: ReadonlyArray<number>,
): boolean {
  if (chart.doughnut) return false;
  return values.some((v, i) => {
    if (v <= 0 || !pointLabelText(chart, { series, order: 0, idx: i, percentage: '%' }))
      return false;
    const position =
      atPoint(series.pointLabelPlacements, i)?.position ?? labelsOf(chart, series, i)?.position;
    return position !== 'ctr' && position !== 'inEnd' && position !== 'inBase';
  });
}

/**
 * §21.2.2.48 — each slice's label, measured and placed: inside where the
 * position asks for it, outside for `outEnd`, and for `bestFit`, Excel's
 * default, inside where it fits across the slice and outside where it does
 * not — wrapped at its spaces to under a third of the chart's width, as
 * 45544.xlsx's function names stand beside their slices.
 */
function pieLabelBoxes(
  chart: Chart,
  series: ChartSeries,
  values: ReadonlyArray<number>,
  total: number,
  sweeps: ReadonlyArray<number>,
  starts: ReadonlyArray<number>,
  fullR: number,
  wPt: number,
  measure: MeasureText,
  own: PieLabelRoom = {},
): Array<PieLabelBox> {
  const percents = own.percents ?? wholePercents(values, total);
  const out: Array<PieLabelBox> = [];
  for (let i = 0; i < values.length; i++) {
    const v = values[i] ?? 0;
    if (v <= 0) continue;
    // A label the author typed wins over the one we would compute — see
    // ChartSeries.pointLabels — and the one we compute says what the chart's
    // switches ask for, or nothing at all (pointLabelText).
    const custom = atPoint(series.pointLabels, i);
    const sign = (series.values[i] ?? 0) < 0 ? -1 : 1;
    const shown = labelsOf(chart, series, i);
    const general = shown?.numberFormat?.trim().toLowerCase() === 'general';
    const share = general ? undefined : formatterOf(shown?.numberFormat);
    // A share is in the labels' own format where they show no value, which it is
    // then of, and else a whole percentage, as one of General format is.
    const percentage =
      share && !shown?.showVal
        ? share((sign * v) / total)
        : `${String(sign * (percents[i] ?? 0))}%`;
    const text = pointLabelText(chart, { series, order: 0, idx: i, percentage });
    if (!text) continue;
    const face = labelFace(chart, series, i);
    const angleDeg = shown?.angleDeg ?? 0;
    const entry = shown?.showLegendKey ? labelKey(chart, { series, order: 0, idx: i }) : undefined;
    const key = entry && { entry, room: roomOfKey(chart, entry, face) };
    const widest = (lines: ReadonlyArray<string>): number =>
      lines.reduce((m, l) => Math.max(m, widthIn(measure, l, face)), 0) + (key?.room.roomPt ?? 0);
    const placement = atPoint(series.pointLabelPlacements, i);
    const position = placement?.position ?? shown?.position ?? 'bestFit';
    const sweep = Math.abs(sweeps[i] ?? 0);
    const mid = (starts[i] ?? 0) - sweep / 2;
    // A separator may break the label into lines (`c:separator` "\n").
    let lines = text.split('\n');
    let width = widest(lines);
    // The room across the slice where its label stands — and across most of
    // the pie for a slice that is more than half of it: orderOfCNumFmtElements
    // .xlsx sets its 79% slice's "110кВ; 26,7млрд.кВтч; 79,2%" on one line.
    const across =
      own.across ??
      (sweep >= Math.PI ? fullR * 1.6 : 2 * fullR * 0.6 * Math.sin(Math.min(sweep, Math.PI) / 2));
    const tall = own.tall?.(i) ?? fullR * 0.7;
    const lineH = own.tilt === undefined ? face.sizePt * 1.2 : lineOf(face);
    const sizeOf = (ls: ReadonlyArray<string>) =>
      turnedSize({ width: widest(ls), height: ls.length * lineH }, angleDeg);
    const holds = (ls: ReadonlyArray<string>): boolean => {
      const size = sizeOf(ls);
      return size.width + 4 <= across && size.height <= tall;
    };
    let fits = holds(lines);
    // A label the author dragged moved from where it stood unwrapped: the
    // offset is from THAT place (§21.2.2.104), outside its slice where it did
    // not fit — orderOfCNumFmtElements.xlsx's 67% slice's label, dragged up
    // and left from past the slice's end, lands inside it.
    const dragged =
      placement !== undefined &&
      !placement.edge &&
      (placement.x !== undefined || placement.y !== undefined);
    // As Excel does it: lines of a fifth of the chart, and inside where the slice
    // holds them so, or broken at more of their spaces.
    let inside: InsideSpot | undefined;
    const { tilt } = own;
    if (tilt !== undefined && !chart.doughnut) {
      const widthOf = (t: string): number => widthIn(measure, t, face);
      const whole = sizeOf(lines);
      const room = Math.max(face.sizePt, widestLabelLine(wPt) - (key?.room.roomPt ?? 0));
      lines = lines.flatMap((line) => wrapWithin(line, room, widthOf));
      if (position === 'inEnd') inside = insideEnd(sizeOf(lines), mid, fullR, tilt);
      if (position === 'bestFit' && dragged) {
        inside = insideSlice(whole, { mid, sweep }, fullR, tilt);
      } else if (position === 'bestFit') {
        for (let tried = lines; ; ) {
          inside = insideSlice(sizeOf(tried), { mid, sweep }, fullR, tilt);
          if (inside) lines = tried;
          const least = widest(tried);
          const narrower = tried.flatMap((line) => wrapAtSpaces(line, least - 0.01, widthOf));
          if (inside || widest(narrower) >= least) break;
          tried = narrower;
        }
      }
      width = widest(lines);
      fits = inside !== undefined;
    } else if (!fits && position === 'bestFit' && !dragged) {
      // …wrapped first, as Excel fits a label into its slice before it sets it
      // outside: orderOfCNumFmtElements.xlsx's 67% slice holds its whole
      // "Промышленные потребители; 22,7млрд.кВтч; 67,3%" in four lines.
      const wrapped = lines.flatMap((line) =>
        wrapAtSpaces(line, Math.min(across * 0.9, wPt * 0.3), (t) => widthIn(measure, t, face)),
      );
      if (holds(wrapped)) {
        lines = wrapped;
        width = widest(wrapped);
        fits = true;
      }
    }
    const where: PieLabelBox['where'] = chart.doughnut
      ? 'in'
      : position === 'outEnd' || (position === 'bestFit' && !fits)
        ? 'out'
        : position === 'ctr' || position === 'inBase'
          ? 'ctr'
          : position === 'inEnd'
            ? 'end'
            : 'in';
    if (where === 'out' && tilt === undefined) {
      const room = Math.max(40, wPt * 0.3) - (key?.room.roomPt ?? 0);
      lines = lines.flatMap((line) => wrapAtSpaces(line, room, (t) => widthIn(measure, t, face)));
      width = widest(lines);
    }
    out.push({
      index: i,
      mid,
      lines,
      ...turnedSize({ width, height: lines.length * lineH }, angleDeg),
      angleDeg,
      ...(key ? { key: { ...key, wordsPt: width - key.room.roomPt } } : {}),
      face,
      where,
      ...(inside ? { inside } : {}),
      ...(where === 'out' && position === 'bestFit' ? { crowdedOut: true } : {}),
      ...(placement && (placement.x !== undefined || placement.y !== undefined)
        ? {
            placement: {
              ...(placement.x !== undefined ? { x: placement.x } : {}),
              ...(placement.y !== undefined ? { y: placement.y } : {}),
              ...(placement.edge ? { edge: true } : {}),
            },
          }
        : {}),
      custom: custom !== undefined,
    });
  }
  return out;
}

function pointColor(series: ChartSeries, idx: number): string | undefined {
  return atPoint(series.pointColors, idx)?.colorHex;
}

/** What an area of a chart is painted with: its colour, and its fill where that is more. */
type ChartPaint = Pick<ChartRect, 'fillHex' | 'fill' | 'shadow'>;

const painted = (
  colorHex: string,
  fill: ShapeFill | undefined,
  shadow: ShapeShadow | undefined,
): ChartPaint => ({
  ...(fill?.kind === 'none' ? {} : { fillHex: colorHex, ...withFill(fill) }),
  ...withShadow(shadow),
});

/** The shadow a series casts, or the one of its points that says so itself. */
export function shadowAt(series: ChartSeries, idx?: number): ShapeShadow | undefined {
  const own = idx === undefined ? undefined : atPoint(series.pointShadows, idx);
  return own ? own.shadow : series.shadow;
}

/** The place in the file of the point laid out at `idx`, and the other way round. */
const turnOfPoint = (chart: LaidChart, series: ChartSeries, idx: number): number =>
  runsBackIn(chart, series.secondaryAxis === true) ? series.values.length - 1 - idx : idx;

/** …a bar, an area or a bubble: its point's own fill, or its series'. */
function areaPaint(chart: LaidChart, series: ChartSeries, order: number, idx?: number): ChartPaint {
  const own = idx === undefined ? undefined : atPoint(series.pointColors, idx);
  const shadow = shadowAt(series, idx);
  if (own) return painted(own.colorHex, own.fill, shadow);
  const color =
    series.varyColors && series.colorHex === undefined
      ? turnColor(
          turnOfPoint(chart, series, idx ?? 0),
          series.values.length,
          chart.seriesColorCycle,
          chart.byLibreOffice,
        )
      : seriesColor(chart, series, order);
  return painted(color, series.fill, shadow);
}

/** The rule Excel puts round a bar it has turned white (our probe ch7a), whatever its theme's. */
const WHITE_BAR_RULE = { strokeHex: '000000', strokeWidthPt: 0.75 };

/**
 * …a bar with its rule: turned round where it lies below `turnsUnder` and its series or
 * itself says so (§21.2.2.86), which is white, or the colour stated for it, for a
 * colour, and the other way along for a gradient. A picture or nothing stays as it
 * is. A white one whose series says nothing of a rule has a black one.
 */
function barLook(
  chart: Chart,
  series: ChartSeries,
  order: number,
  idx: number,
  turnsUnder: number,
): ChartPaint & Partial<ChartRect> {
  const paint = areaPaint(chart, series, order, idx);
  const outline = barOutline(series, idx);
  const turns = atPoint(series.pointInverts, idx)?.inverts ?? series.invertsNegative;
  const { fill } = paint;
  if (!turns || (series.values[idx] ?? 0) >= turnsUnder) return { ...paint, ...outline };
  if (fill?.gradient) {
    const stops = fill.gradient.stops.map((stop) => ({ ...stop, offset: 1 - stop.offset }));
    const turned = { ...fill, gradient: { ...fill.gradient, stops: stops.reverse() } };
    return { ...paint, fill: turned, ...outline };
  }
  if (fill && fill.kind !== 'solid') return { ...paint, ...outline };
  const isWhite = series.negativeHex === undefined && !lineAt(series, idx);
  return {
    ...painted(series.negativeHex ?? 'FFFFFF', undefined, paint.shadow),
    ...(isWhite ? WHITE_BAR_RULE : outline),
  };
}

/** …a slice: its own, or its turn's of the colours. */
const slicePaint = (chart: Chart, series: ChartSeries, idx: number): ChartPaint =>
  painted(sliceColor(chart, series, idx), sliceFill(series, idx), shadowAt(series, idx));

function sliceFill(series: ChartSeries, idx: number): ShapeFill | undefined {
  const own = atPoint(series.pointColors, idx);
  return own ? own.fill : series.fill;
}

/** …and a side of it turned from the light, at `share` of its brightness. */
function shadedPaint({ fillHex, fill }: ChartPaint, share: number): ChartPaint {
  const shade = (hex: string): string => shadeHex(hex, share);
  return { ...(fillHex ? { fillHex: shade(fillHex) } : {}), ...withFill(shadedFill(fill, shade)) };
}

/** Each override list's entries by point index, built on first use. */
const overridesByPoint = new WeakMap<
  ReadonlyArray<{ readonly idx: number }>,
  ReadonlyMap<number, { readonly idx: number }>
>();

/**
 * The first of `overrides` for the point at `idx` — looked up, not searched
 * for: a series that overrides many of its points, searched through for every
 * one of them, took the square of their number.
 */
function atPoint<T extends { readonly idx: number }>(
  overrides: ReadonlyArray<T> | undefined,
  idx: number,
): T | undefined {
  if (!overrides) return undefined;
  let byPoint = overridesByPoint.get(overrides);
  if (!byPoint) {
    const index = new Map<number, T>();
    for (const o of overrides) if (!index.has(o.idx)) index.set(o.idx, o);
    overridesByPoint.set(overrides, index);
    byPoint = index;
  }
  return byPoint.get(idx) as T | undefined;
}

// ─── legend ─────────────────────────────────────────────────────────────────
interface LegendEntry {
  readonly name: string;
  readonly colorHex: string;
  /** What fills a filled box where that is more than its colour. */
  readonly fill?: ShapeFill;
  /** The shadow the key casts, as its series does. */
  readonly shadow?: ShapeShadow;
  /** A line series' key: its line's stroke, or no line at all; absent, a filled box. */
  readonly line?: Pick<ChartPolyline, 'widthPt' | 'strokeDash'> | 'none';
  /** The rule round a filled box: the series' own. */
  readonly outline?: Partial<ChartRect>;
  /** The box is not filled: a surface's that is drawn in its lines alone. */
  readonly hollow?: true;
  /** What its name is set in where the legend's other names are not. */
  readonly face?: TextFace;
  /** Stamps the series' marker at the key's centre, no larger than `mostPt`. */
  readonly mark?: (sink: MarkerSink, x: number, y: number, mostPt: number) => void;
}

/** Where a legend draws: its keys' shapes and its names. */
interface LegendInk extends MarkerSink {
  readonly rects: Array<ChartRect>;
  readonly polylines: Array<ChartPolyline>;
  readonly labels: Array<ChartLabel>;
}

/** The room a legend takes on the side it stands on, none on the others. */
interface LegendLayout {
  readonly rightWidth: number;
  readonly leftWidth: number;
  readonly topHeight: number;
  readonly bottomHeight: number;
  emit: (ink: LegendInk) => void;
}

/** The most of a list by a measure, however long the list is. */
const mostOf = <T>(list: ReadonlyArray<T>, of: (item: T) => number): number =>
  list.reduce((most, item) => Math.max(most, of(item)), 0);

/** Where the key of a legend's entry stands, `mid` the height of its line and marker. */
interface KeyBox {
  readonly x: number;
  readonly y: number;
  readonly w: number;
  readonly h: number;
  readonly mid: number;
}

/** The key of a legend's entry. */
function pushKey(
  ink: LegendInk,
  e: Omit<LegendEntry, 'name'>,
  { x, y, w, h, mid }: KeyBox,
  size: number,
): void {
  if (!e.line) {
    const rule = e.outline?.strokeWidthPt;
    ink.rects.push({
      x,
      y,
      w,
      h,
      ...(e.hollow ? {} : painted(e.colorHex, e.fill, e.shadow)),
      ...e.outline,
      ...(rule === undefined ? {} : { strokeWidthPt: Math.min(rule, size * KEY_RULE_MOST) }),
    });
    return;
  }
  if (e.line !== 'none') {
    const points: ChartPolyline['points'] = [
      [x, mid],
      [x + w, mid],
    ];
    ink.polylines.push({ points, strokeHex: e.colorHex, ...e.line, ...withShadow(e.shadow) });
  }
  e.mark?.(ink, x + w / 2, mid, size * KEY_MARKER_SHARE);
}

/** What is known of a legend before it is laid out: see {@link layoutLegend}. */
interface LegendList {
  /** The entries it shows, in their order. */
  readonly entries: ReadonlyArray<LegendEntry>;
  readonly face: TextFace;
  /** The size of its largest name. */
  readonly size: number;
  readonly pos: 'r' | 'l' | 't' | 'b';
  /** The height of the title that one at the top stands below. */
  readonly under: number;
  /** Draws the entries in the legend's box. */
  readonly inBox: (ink: LegendInk, box: PlacedBox, draw: (into: LegendInk) => void) => void;
}

/** The names of a legend's entries, in lines, and the room each has. */
interface Named {
  readonly lines: ReadonlyArray<ReadonlyArray<string>>;
  readonly widths: ReadonlyArray<number>;
  readonly rowH: number;
  /** The key's cell and the widest name. */
  readonly cellW: number;
}

/** A legend where the chart sets it. */
interface AutoLegend {
  readonly names: Named;
  readonly box: PlacedBox;
  readonly draw: (into: LegendInk, at: PlacedBox) => void;
}

/** The most of its name's type size a key's marker measures (probe x9j: 6 pt at 10). */
const KEY_MARKER_SHARE = 0.6;

// A legend as Excel prints our probe ch6, at 6 to 18 pt, in Calibri, Arial and Times
// New Roman: each entry a cell for its key and then its name.

/** A row's text, in lines of its face; and what a row has beside it. */
const LEGEND_LINE = 0.99;
const ROW_GAP_PT = 6;
/** The key of a filled series, a square, in lines; its cell is twice as wide. */
const KEY_SIDE = 0.45;
/** …and that of a line, whatever the size of the name (seen at 10 pt alone). */
const LINE_KEY_PT = 19.2;
const LINE_CELL_PT = 24;
/** A name begins so much before its key's cell ends… */
const NAME_BACK_PT = 0.4;
/** …and its baseline is so far under the key's middle, in shares of its size. */
const KEY_NAME_DROP = 0.3;
/** The rule of a key is no wider than so much of the size (probe x9r: 6 pt draws as 4 at 10). */
const KEY_RULE_MOST = 0.4;
/** What the box of a legend beside the plot has over its keys and names. */
const BOX_MORE_PT = 6;
/** The most of the chart's width that keys and names take beside the plot. */
const BESIDE_MOST = 1 / 3;
/** The box of one row is wider than what it holds, but no more than so much of the chart. */
const ROW_SPREAD = 1.2;
const ROW_MOST = 0.9;
/** How far Excel sets the entries of an automatic legend from their middle. */
const LEGEND_NUDGE_PT = 0.75;

// Generic legend over (name, colour) entries — series for bar/line, categories
// (slices) for pie. Reserves a column at the right or the left, or a row at the
// foot or, under the title, at the top; nothing where it lies over the plot. The entries its author deleted are not listed.
function layoutLegend(
  all: ReadonlyArray<LegendEntry>,
  chart: LaidChart,
  {
    pos,
    order = [...all.keys()],
    under,
  }: {
    readonly pos: NonNullable<Chart['legendPos']>;
    /** Which of the entries stands where, unless in order; a file counts them as they are. */
    readonly order?: ReadonlyArray<number>;
    /** The height of the title that one at the top stands below. */
    readonly under: number;
  },
  wPt: number,
  hPt: number,
  measure: MeasureText,
): LegendLayout {
  const face = faceOf(chart, 'legend');
  const place = chart.placements?.legend;
  const entries = order.flatMap((idx): ReadonlyArray<LegendEntry> => {
    const e = all[idx]!;
    const own = chart.legendEntries?.find((entry) => entry.idx === idx);
    if (own?.deleted) return [];
    return [own?.text ? { ...e, face: faceIn(own.text, face.sizePt, face.colorHex) } : e];
  });
  if (!chart.hasLegend || entries.length === 0) return { ...NOWHERE, emit: () => {} };
  // Its rows and keys are of the size of its largest name.
  const faces = [face, ...entries.map((e) => e.face ?? face)];
  const size = mostOf(faces, (f) => f.sizePt);
  const paint = boxPaint(chart.boxes?.legend);
  // One with a box of its own, or over the plot, is drawn after all the plot holds.
  const inBox = (ink: LegendInk, box: PlacedBox, draw: (into: LegendInk) => void): void => {
    if (!paint && !chart.overlaid?.legend) return draw(ink);
    const own: LegendInk = { rects: [], polylines: [], marks: [], wedges: [], labels: [] };
    draw(own);
    const { labels, ...keys } = own;
    const [first, ...others] = labels;
    const polygons = paint ? [{ points: cornersOf(box), ...paint }] : [];
    if (first) ink.labels.push({ ...first, ground: { polygons, ...keys } }, ...others);
  };
  if (chart.byLibreOffice) {
    const list = { entries, face, size, pos: pos === 'tr' ? 'r' : pos, under, inBox } as const;
    return layoutPlainLegend(list, chart, wPt, hPt, measure);
  }
  const line = mostOf(faces, (f) => faceLine(f).over + faceLine(f).under);
  const textLine = line * LEGEND_LINE;
  // Beside a line's key every key is as wide as the line's (57362.xlsx, bars and a
  // line). Among filled ones alone a key is a square.
  const wide = entries.some((e) => e.line);
  const keyH = line * KEY_SIDE;
  const keyW = wide ? LINE_KEY_PT : keyH;
  const cell = wide ? LINE_CELL_PT : 2 * keyH;
  /** The entries' names, in lines that a key's cell and `room` hold. */
  const namesIn = (room: number): Named => {
    const lines = entries.map((e) =>
      wrapWithin(e.name, Math.max(size, room - cell), (t) => widthIn(measure, t, e.face ?? face)),
    );
    const widths = lines.map((own, i) =>
      mostOf(own, (t) => widthIn(measure, t, entries[i]!.face ?? face)),
    );
    const most = mostOf(lines, (own) => own.length);
    return {
      lines,
      widths,
      // Every row is as high as the highest, and every cell as wide as the widest.
      rowH: most * textLine + ROW_GAP_PT,
      cellW: cell + mostOf(widths, (w) => w),
    };
  };
  /** An entry from the left of its cell, `mid` the middle of its key and its first line. */
  const list = (ink: LegendInk, { lines }: Named, i: number, left: number, mid: number): void => {
    const e = entries[i]!;
    const own = e.face ?? face;
    const x = left + (cell - keyW) / 2;
    pushKey(ink, e, { x, y: mid - keyH / 2, w: keyW, h: keyH, mid }, size);
    lines[i]!.forEach((text, n) => {
      const y = mid - own.sizePt * KEY_NAME_DROP - n * line;
      ink.labels.push({ text, x: left + cell - NAME_BACK_PT, y, ...own, align: 'left' });
    });
  };
  /** One row, what is free of `width` before each entry and after the last. */
  const inRow = (ink: LegendInk, names: Named, left: number, width: number, mid: number): void => {
    const gap = (width - rowOf(names)) / (entries.length + 1);
    let x = left + gap;
    names.widths.forEach((w, i) => {
      list(ink, names, i, x, mid);
      x += cell + w + gap;
    });
  };
  const rowOf = ({ widths }: Named): number => widths.reduce((sum, w) => sum + cell + w, 0);
  // As many columns as fit, and no more than its rows need.
  const gridOf = ({ cellW }: Named, width: number): { columns: number; rows: number } => {
    const rows = Math.ceil(entries.length / Math.max(1, Math.floor(width / cellW)));
    return { rows, columns: Math.ceil(entries.length / rows) };
  };
  const beside = pos === 'r' || pos === 'l' || pos === 'tr';
  const auto = beside ? besideOf() : lyingOf();
  const { names, box } = auto;
  const roomOf = (room: Partial<typeof NOWHERE>): typeof NOWHERE =>
    chart.overlaid?.legend ? NOWHERE : { ...NOWHERE, ...room };

  /** One column at the side, its names in lines, and as many entries as it is high for. */
  function besideOf(): AutoLegend {
    const held = namesIn(wPt * BESIDE_MOST);
    const { rowH, cellW } = held;
    const free = hPt - under;
    const count = Math.max(1, Math.floor((free - 2 * EDGE_TO_BOX_PT) / rowH + 1e-6));
    const height = Math.min(count, entries.length) * rowH;
    const width = cellW + BOX_MORE_PT;
    return {
      names: held,
      box: {
        left: pos === 'l' ? EDGE_TO_BOX_PT : wPt - EDGE_TO_BOX_PT - width,
        top: pos === 'tr' ? free - EDGE_TO_BOX_PT : (free + height) / 2,
        width,
        height,
      },
      draw: (into, { left, top }) => {
        const x = left + BOX_MORE_PT / 2 - LEGEND_NUDGE_PT;
        for (let i = 0; i < Math.min(count, entries.length); i++)
          list(into, held, i, x, top - i * rowH - (textLine + ROW_GAP_PT) / 2);
      },
    };
  }

  /** A row at the foot or the top, or, where one does not hold them, rows of even cells. */
  function lyingOf(): AutoLegend {
    const most = wPt * ROW_MOST;
    const held = namesIn(most);
    const { rowH, cellW } = held;
    const one = rowOf(held) <= most;
    const { rows, columns } = one ? { rows: 1, columns: 1 } : gridOf(held, most);
    const width = one ? Math.min(rowOf(held) * ROW_SPREAD, most) : columns * cellW;
    const height = rows * rowH - (rows > 1 ? 2 * LEGEND_NUDGE_PT : 0);
    const left = (wPt - width) / 2;
    const top = pos === 't' ? hPt - under - EDGE_TO_BOX_PT : EDGE_TO_BOX_PT + height;
    return {
      names: held,
      box: { left, top, width, height },
      draw: (into, at) => {
        const x = at.left + LEGEND_NUDGE_PT;
        const mid = at.top - (textLine + ROW_GAP_PT) / 2;
        if (one) return inRow(into, held, x, width, mid);
        entries.forEach((_, i) =>
          list(into, held, i, x + (i % columns) * cellW, mid - Math.floor(i / columns) * rowH),
        );
      },
    };
  }

  // Where its author put it, in the box they gave it: in a row, where it lies and
  // one holds them, or in as many columns as fit across, their rows as high as the
  // box has room for, the entries in the middle of their cells (probe ch6). The plot
  // keeps clear of where the legend would have stood.
  const emitPlaced = (ink: LegendInk, at: ChartPlacement): void => {
    const { dx, dy } = moveOf(
      at,
      { ...box, width: (at.w ?? 0) * wPt || box.width, height: (at.h ?? 0) * hPt || box.height },
      wPt,
      hPt,
    );
    const moved = { ...box, left: box.left + dx, top: box.top + dy };
    if (at.w === undefined && at.h === undefined) {
      return inBox(ink, moved, (into) => auto.draw(into, moved));
    }
    const width = at.w === undefined ? box.width : at.w * wPt;
    const height = at.h === undefined ? box.height : at.h * hPt;
    const held = at.w === undefined ? names : namesIn(width);
    const own = { ...moved, width, height };
    inBox(ink, own, (into) => {
      if (!beside && rowOf(held) <= width) {
        return inRow(into, held, own.left + 2 * LEGEND_NUDGE_PT, width, own.top - height / 2);
      }
      const { rows, columns } = gridOf(held, at.w === undefined && beside ? 0 : width);
      const rowH = Math.max(height / rows, held.rowH - ROW_GAP_PT);
      const inset = Math.max(0, (width / columns - held.cellW) / 2);
      const first = own.top - (rowH - (held.rowH - ROW_GAP_PT) + textLine) / 2;
      entries.forEach((_, i) => {
        const left = own.left + (i % columns) * (width / columns) + inset;
        list(into, held, i, left, first - Math.floor(i / columns) * rowH);
      });
    });
  };

  const across = box.width + EDGE_TO_BOX_PT;
  const down = box.height + EDGE_TO_BOX_PT;
  return {
    ...roomOf(
      pos === 'l'
        ? { leftWidth: across }
        : pos === 'b'
          ? { bottomHeight: down }
          : pos === 't'
            ? { topHeight: down }
            : // In the corner it stands over the plot too, its margin kept under that.
              {
                rightWidth: across,
                ...(pos === 'tr' ? { topHeight: box.height, bottomHeight: EDGE_TO_BOX_PT } : {}),
              },
    ),
    emit: (ink) => {
      if (place) return emitPlaced(ink, place);
      inBox(ink, box, (into) => auto.draw(into, box));
    },
  };
}

/** A legend that takes no room from the plot. */
const NOWHERE = { rightWidth: 0, leftWidth: 0, topHeight: 0, bottomHeight: 0 };

// The key of a filled series under layoutProfile 'libreoffice', in shares of its
// name's size: a square, the gap after it and how far it stands over the baseline…
const PLAIN_KEY_SIDE = 0.549;
const PLAIN_KEY_GAP = 0.24;
const PLAIN_KEY_RISE = 0.028;
// …and how far the keys and the names stand from the box round them.
const PLAIN_BOX_TO_KEY_PT = 3;
const PLAIN_NAME_TO_BOX_PT = 3.5;

/**
 * The legend of layoutProfile `'libreoffice'`: every entry in one line, however
 * many there are and however long, in one column or in one row; in a box its
 * author gave it, in as many columns as fit across, as LibreOffice has them.
 *
 * @param list    What it shows, and where.
 * @param chart   The chart.
 * @param wPt     Its width in points.
 * @param hPt     Its height.
 * @param measure The text measurer.
 * @returns The room it takes and what draws it.
 */
function layoutPlainLegend(
  { entries, face, size, pos, under, inBox }: LegendList,
  chart: Chart,
  wPt: number,
  hPt: number,
  measure: MeasureText,
): LegendLayout {
  const gap = 4;
  const place = chart.placements?.legend;
  // Beside a line's key every key is as wide as the line's.
  const wide = entries.some((e) => e.line);
  const keyH = size * PLAIN_KEY_SIDE;
  const keyW = wide ? size * 2.2 : keyH;
  const nameX = keyW + (wide ? 3 : size * PLAIN_KEY_GAP);
  const entryW = (e: LegendEntry): number =>
    nameX + widthIn(measure, e.name, e.face ?? face) + gap * 2;
  /** An entry's key and its name. */
  const list = (ink: LegendInk, x: number, y: number, e: LegendEntry): void => {
    const keyY = wide ? y + (size - keyH) / 2 : y + 1 + size * PLAIN_KEY_RISE;
    pushKey(ink, e, { x, y: keyY, w: keyW, h: keyH, mid: y + size / 2 }, size);
    const { name: text } = e;
    ink.labels.push({ text, x: x + nameX, y: y + 1, ...(e.face ?? face), align: 'left' });
  };
  const beside = pos === 'r' || pos === 'l';
  const colW = mostOf(entries, entryW);
  const totalW = entries.reduce((sum, e) => sum + entryW(e), 0);
  const rowH = size + 4;
  const row = size + 6;
  // The plot keeps clear of where the legend would have stood.
  const emitPlaced = (ink: LegendInk, at: ChartPlacement): void => {
    const autoW = beside ? colW : Math.min(wPt, colW * entries.length);
    const autoH = beside ? entries.length * rowH : row;
    const width = at.w !== undefined ? at.w * wPt : autoW;
    const height = at.h !== undefined ? at.h * hPt : autoH;
    const most = at.w === undefined && beside ? 1 : Math.floor(width / colW);
    const columns = Math.min(entries.length, Math.max(1, most));
    const rows = Math.ceil(entries.length / columns);
    const pitch = Math.max(height / rows, lineHeight(size));
    const box: PlacedBox = {
      left: pos === 'r' ? wPt - autoW : pos === 'l' ? 0 : (wPt - autoW) / 2,
      top: beside ? (hPt + autoH) / 2 : pos === 't' ? hPt - PLAIN_EDGE_PT - under : row,
      width: Math.max(width, colW),
      height: Math.max(height, pitch * rows),
    };
    const { dx, dy } = moveOf(at, box, wPt, hPt);
    const cell = width / columns;
    const inset = Math.max(0, (cell - colW) / 2) + gap;
    const own = { left: box.left + dx, top: box.top + dy, width, height };
    inBox(ink, own, (into) => {
      entries.forEach((e, i) => {
        const x = own.left + (i % columns) * cell + inset;
        const middle = own.top - (Math.floor(i / columns) + 0.5) * pitch;
        list(into, x, middle - (lineAscent(size) - lineHeight(size) / 2) - 1, e);
      });
    });
  };
  // The box round entries that start at `x` and are `width` wide with the gaps beside them.
  const boxFrom = (x: number, width: number, top: number, height: number): PlacedBox => ({
    left: x - PLAIN_BOX_TO_KEY_PT,
    top,
    width: width - 2 * gap + PLAIN_BOX_TO_KEY_PT + PLAIN_NAME_TO_BOX_PT,
    height,
  });
  const emitColumn = (ink: LegendInk): void => {
    const x = pos === 'r' ? wPt - colW + gap : gap;
    const height = entries.length * rowH;
    const top = hPt / 2 + height / 2;
    // Its rows are as far from the box's top as from its foot.
    const over = 1 - size + lineAscent(size) - lineHeight(size) / 2 + rowH / 2;
    inBox(ink, boxFrom(x, colW, top + over, height), (into) => {
      entries.forEach((e, i) => list(into, x, top - size - i * rowH, e));
    });
  };
  const emitRow = (ink: LegendInk): void => {
    let x = (wPt - totalW) / 2 + gap;
    const y = pos === 't' ? hPt - PLAIN_EDGE_PT - under - row + 2 : 2;
    const foot = Math.max(1, y + 1 + lineAscent(size) - lineHeight(size) - 1);
    const top = y + 1 + lineAscent(size) + 1;
    inBox(ink, boxFrom(x, totalW, top, top - foot), (into) => {
      for (const e of entries) {
        list(into, x, y, e);
        x += entryW(e);
      }
    });
  };
  const room = {
    r: { rightWidth: colW },
    l: { leftWidth: colW },
    t: { topHeight: row + (chart.overlaid?.title ? under : 0) },
    b: { bottomHeight: row },
  }[pos];
  return {
    ...NOWHERE,
    ...(chart.overlaid?.legend ? {} : room),
    emit: (ink) => {
      if (place) emitPlaced(ink, place);
      else if (beside) emitColumn(ink);
      else emitRow(ink);
    },
  };
}

// ─── 3-D boxes ───────────────────────────────────────────────────────────────

/** How much lower than under a flat plot the names under a box stand, in points (our probe ch19). */
const BOX_LOWER_PT = 0.1;
/** …and under one that slants, the more it does, in shares of its size. */
const BOX_NAME_DROP = 0.17;
/** An edge that slants more on the page than this has its names beside it, not under it. */
const STEEP = Math.tan(Math.PI / 6);
/**
 * How far off a slanting edge names stand beside it, in shares of their size: the least of
 * it, and what the edge itself takes of their line, the more the flatter it runs, where it
 * runs on to that side at all.
 */
const OFF_SLANT = { least: 0.5, line: 0.11, slant: 0.42, on: 0.8 } as const;
/** An edge that rises more steeply stands upright; names of series stand closer to it than others. */
const UPRIGHT_SLANT = 10;
const SERIES_OFF_UPRIGHT = 0.61;
/** How high the line of a name beside a slanting edge is, of its size. */
const SERIES_LINE = 1.28;
/** …on the left of a box, where three charts of ours have one name fewer. */
const SERIES_LINE_LEFT = 1.35;
/** How far the names of the series reach past a box at its side, over their own width, in shares of their size. */
const SERIES_GAP = 0.573;
/** An axis shorter than so many lines of its labels is seen end on, and named nowhere. */
const LEAST_AXIS_LINES = 2;

/** An edge of a box that an axis stands at. */
interface BoxEdge {
  /** Where a share of the axis is on the page. */
  readonly at: (share: number) => readonly [number, number];
  /** The side its names stand on, beside it; absent, they stand under it. */
  readonly side?: 1 | -1;
  /** Its names stand over it. */
  readonly isTop?: boolean;
}

/** What is to stand in a 3-D box, for its frame. */
interface BoxPlan {
  readonly view: ChartView3D;
  /** Whether the categories run up the box, and the values along its foot. */
  readonly lying?: boolean;
  readonly categories: CategoryPlaces;
  /** The series that stand one behind another, the first in front. */
  readonly rows?: { readonly places: CategoryPlaces; readonly names: ReadonlyArray<string> };
  /** How deep the row is they share otherwise, as a share of a category's width. */
  readonly thick?: number;
  /** The value the categories' axis crosses the other at; absent, it runs along the foot. */
  readonly crossing?: (scale: Scale) => number;
  readonly scaleOver: (lengthPt: number) => Scale;
  readonly formatValue: (v: number) => string;
  readonly legendOf: (scale: Scale) => ReturnType<typeof layoutLegend>;
}

/** A 3-D chart's box with its walls, its axes and their names. */
interface LaidBox extends SeenBox {
  readonly shape: BoxShape;
  readonly scale: Scale;
  /** Where a value stands along the value axis, from 0 to 1. */
  readonly shareOf: (v: number) => number;
  readonly walls: Array<ChartPolygon>;
  readonly gridlines: Array<ChartPolyline>;
  readonly polylines: Array<ChartPolyline>;
  readonly labels: Array<ChartLabel>;
  /** The legend, the titles and what is behind it all, once what stands in the box is drawn. */
  readonly finish: (polygons: Array<ChartPolygon>) => ChartScene;
}

/** The places of so many series, or a surface's categories: from one end of the box to the other, or each in its slot. */
const placesOf = (count: number, onEdges: boolean, reversed?: boolean): CategoryPlaces =>
  categoryPlaces(
    {
      ...(onEdges ? { crossBetween: 'midCat' } : {}),
      ...(reversed ? { catAxisReversed: true } : {}),
    },
    count,
    false,
  );

const lengthOf = ({ at }: BoxEdge): number => {
  const [from, to] = [at(0), at(1)];
  return Math.hypot(to[0] - from[0], to[1] - from[1]);
};

/** How long an edge would be if all of it were cut as finely as its end that is further off: what its labels have room by. */
function evenLength({ at }: BoxEdge): number {
  const tenth = (from: number): number => {
    const [[x0, y0], [x1, y1]] = [at(from), at(from + 0.1)];
    return 10 * Math.hypot(x1 - x0, y1 - y0);
  };
  return Math.min(tenth(0), tenth(0.9));
}

/**
 * Lay a 3-D chart's box out: in the room a flat chart's plot would have, by the rules of
 * `chart-box.ts`; its values up the edge that stands furthest out on the first category's
 * side, its categories and its series along the lower edges nearest the eye, under them or,
 * where they slant, beside them. As Excel for Mac 16.118 prints our probes ch3, ch7b, ch13
 * and ch18, of which some things hold only as far as those show them:
 * - values that stand up the right, as a box turned round has them, get no room of their own;
 * - of the series beside their axis every so manieth is named, as many as lines fit along it.
 *
 * @param axisPt How long the value axis came out, where that cuts it otherwise than the
 *               chart's size did.
 */
function layBox(
  chart: LaidChart,
  plan: BoxPlan,
  size: readonly [number, number],
  measure: MeasureText,
  axisPt?: number,
): LaidBox {
  const [wPt, hPt] = size;
  const { view, categories, rows, lying = false } = plan;
  const { seriesAxis } = chart;
  const [catFace, valFace, serFace] = (['catAxis', 'valAxis', 'seriesAxis'] as const).map((role) =>
    faceOf(chart, role),
  ) as [TextFace, TextFace, TextFace];
  const scale = plan.scaleOver(axisPt ?? (lying ? wPt : hPt));
  const isDown = chart.valAxisReversed === true;
  const shareOf = (v: number): number => (isDown ? 1 - fractionOf(v, scale) : fractionOf(v, scale));
  const crossing = plan.crossing ? shareOf(plan.crossing(scale)) : 0;
  // The categories are named beside their axis, or at the values' low or high end.
  const { catTickLabelPos, valTickLabelPos } = chart;
  const namedAt =
    catTickLabelPos === 'low' || catTickLabelPos === 'high'
      ? isDown !== (catTickLabelPos === 'high')
        ? 1
        : 0
      : crossing;
  // At the top of a box they stand over its back.
  const isOver = !lying && namedAt >= 1;
  const catText = nameOf(chart, categories);
  const values = ticks(scale);
  const catNamed = !chart.catAxisDeleted && chart.catTickLabelPos !== 'none';
  const valNamed = !chart.valAxisDeleted && chart.valTickLabelPos !== 'none';
  const rowNames =
    rows && !seriesAxis?.deleted && seriesAxis?.tickLabelPos !== 'none' ? rows.names : undefined;
  const widestOf = (texts: ReadonlyArray<string>, face: TextFace): number =>
    texts.reduce((most, text) => Math.max(most, widthIn(measure, text, face)), 0);
  const widestCat = catNamed
    ? widestOf(
        (categories.steps?.[0]?.at ?? categories.inOrder).map((place) => catText(place)),
        catFace,
      )
    : 0;
  let rowsWidth = rowNames ? widestOf(rowNames, serFace) : 0;
  const widestValue = valNamed ? widestOf(values.map(plan.formatValue), valFace) : 0;

  // How the edges along the box's width and into its depth lie on the page, seen from afar.
  const { sinX, sinY, cosY } = sinesOf(view);
  const [across, into]: ReadonlyArray<readonly [number, number]> = view.rightAngles
    ? [
        [1, 0],
        [sinY, sinX],
      ]
    : [
        [cosY, -sinY * sinX],
        [sinY, cosY * sinX],
      ];
  const slants = ([dx, dy]: readonly [number, number]): boolean =>
    Math.abs(dy) >= STEEP * Math.abs(dx);
  const near = { x: sinY >= 0 ? 1 : 0, z: !view.rightAngles && cosY < 0 ? 1 : 0 } as const;
  const far = { x: 1 - near.x, z: 1 - near.z } as const;
  const sideFor = (offset: number): 1 | -1 => (offset < 0 ? -1 : 1);
  const footSide = slants(across!) ? sideFor((near.z - 0.5) * into![0]) : undefined;
  const isBackward = chart.catAxisReversed === true;
  // The series axis runs along the foot of the side that is seen, or, the categories running backwards, across from there at the top.
  const isAcross = isBackward && !lying && !chart.byLibreOffice && slants(into!);
  const deepAt = isAcross ? { x: far.x, up: 1 } : { x: near.x, up: 0 };
  const deepSide = slants(into!) ? sideFor((deepAt.x - 0.5) * across![0]) : undefined;
  // The edge that stands upright is on the first category's side, or the first value's.
  const uprightX = lying ? crossing : isBackward !== (chart.valAxisCrosses === 'max') ? 1 : 0;
  const namedX = lying
    ? namedAt
    : valTickLabelPos === 'low' || valTickLabelPos === 'high'
      ? isBackward !== (valTickLabelPos === 'high')
        ? 1
        : 0
      : uprightX;
  // Bars that lie have it at their foot, wherever along the values that is.
  const sideOfX = (x: number): 1 | -1 =>
    sideFor((lying && x < 1 ? -0.5 : x - 0.5) * across![0] || -1);
  const [uprightSide, namedSide] = [sideOfX(uprightX), sideOfX(namedX)];
  const fromBelow = sinX < 0;

  const title = titleLines(chart, wPt, measure);
  const legend = plan.legendOf(scale);
  const own = innerPlot(chart, wPt, hPt);
  const outer = outerSides(chart, wPt, hPt);
  const sides: PlotSides = outer ?? {
    left: legend.leftWidth,
    right: legend.rightWidth,
    top: titleHeight(title, chart) + legend.topHeight,
    foot: legend.bottomHeight,
  };
  const margin = outer ? sideMargin : marginOf(chart);
  const barePt = outer ? plotBoxInset(chart) : PLOT_MARGIN_PT;
  // Half a line of the values over the upright axis' end.
  const upLeast = Math.max(barePt, valNamed && !lying ? 5 + 0.61 * valFace.sizePt : 0);
  const [uprightTitle, footTitle] = lying
    ? (['catAxisTitle', 'valAxisTitle'] as const)
    : (['valAxisTitle', 'catAxisTitle'] as const);
  const titleSide = { upright: uprightSide, deep: deepSide ?? 1 } as const;
  const uprightBand = axisTitleBand(chart, uprightTitle, true, measure);
  const deepBand = rows ? axisTitleBand(chart, 'seriesAxisTitle', true, measure) : 0;
  const footBand = axisTitleBand(chart, footTitle, false, measure);
  const [uprightLabels, footLabels] = lying
    ? [
        catNamed && (namedAt <= 0 || namedAt >= 1) ? { width: widestCat, face: catFace } : null,
        valNamed ? { width: widestValue, face: valFace } : null,
      ]
    : [
        valNamed ? { width: widestValue, face: valFace } : null,
        catNamed && (namedAt <= 0 || isOver) ? { width: widestCat, face: catFace } : null,
      ];
  // What stands past the box at its left (−1) or its right (1)…
  const beside = (side: 1 | -1): number => {
    const most = [0];
    // An axis the view alone brings round to the right keeps no room there.
    if (uprightLabels && namedSide === side && (side < 0 || namedX > 0))
      most.push(uprightLabels.width + sideGap(uprightLabels.face.sizePt));
    if (footLabels && footSide === side)
      most.push(footLabels.width + sideGap(footLabels.face.sizePt));
    if (rowNames && deepSide === side) most.push(rowsWidth + SERIES_GAP * serFace.sizePt);
    return Math.max(...most);
  };
  const titlesAt = (side: 1 | -1): number =>
    (titleSide.upright === side ? uprightBand : 0) + (titleSide.deep === side ? deepBand : 0);
  // What stands at the end of an axis along the foot reaches half its width past the box, unless
  // the series are named there.
  const lastAt = (side: 1 | -1): number => {
    if (side < 0 || !footLabels || footSide !== undefined || rows) return 0;
    const last = lying ? values.at(-1) : undefined;
    if (last !== undefined) return widthIn(measure, plan.formatValue(last), valFace) / 2;
    return !lying && categories.edges
      ? widthIn(measure, catText(categories.count - 1), catFace) / 2
      : 0;
  };
  const sideRoom =
    (side: 1 | -1) =>
    (bandPt: number, titlePt: number): number =>
      margin(bandPt, beside(side), barePt, titlePt) + lastAt(side);
  // …and under it.
  const footRoom =
    (namesPt: number) =>
    (bandPt: number, titlePt: number): number => {
      const under = Math.max(
        footLabels && footSide === undefined && !isOver ? namesPt : 0,
        rowNames && deepSide === undefined ? lineDepth(serFace.sizePt) : 0,
      );
      return margin(bandPt, under, barePt, titlePt);
    };
  const [leftRoom, rightRoom] = [sideRoom(-1), sideRoom(1)];

  let namesPt = lineDepth((lying ? valFace : catFace).sizePt);
  const laid = (): SeenBox & { shape: BoxShape } => {
    const room: PlotRoom = own
      ? { left: own.x0, right: own.x0 + own.plotW, top: own.y0 + own.plotH, foot: own.y0 }
      : {
          left: leftRoom(sides.left, outer ? 0 : titlesAt(-1)),
          right: wPt - rightRoom(sides.right, outer ? 0 : titlesAt(1)),
          top: hPt - margin(sides.top, isOver && catNamed ? namesPt : 0, upLeast),
          foot: footRoom(namesPt)(sides.foot, outer ? 0 : footBand),
        };
    const shape = boxShape(view, room, {
      columns: categories.count,
      slots: Math.max(1, Math.round(1 / categories.slot)),
      rows: rows?.places.count,
      ...(plan.thick !== undefined ? { thick: plan.thick } : {}),
      lying,
    });
    return { ...boxInRoom(view, room, shape), shape };
  };
  let box = laid();
  const footEdge = (up = 0): BoxEdge => ({
    at: (share) => box.at(share, up, up < 1 ? near.z : far.z),
    ...(footSide ? { side: footSide } : up < 1 ? {} : { isTop: true }),
  });
  const fitted = (): FittedNames => {
    const along = lengthOf(footEdge(namedAt));
    return fitAxisNames({
      text: catText,
      count: categories.count,
      steps: categories.steps,
      sizePt: catFace.sizePt,
      width: (text) => widthIn(measure, text, catFace),
      slot: along * categories.slot,
      angleDeg: chart.catLabelAngleDeg,
      step: chart.catLabelStep,
      fromEnd: categories.fromEnd,
      roomPt: hPt / 2,
    });
  };
  let names: FittedNames | undefined;
  if (!lying && catNamed && !fromBelow && footSide === undefined) {
    for (let pass = 0; pass < 2; pass++) {
      names = fitted();
      if (own || (namedAt > 0 && !isOver) || Math.abs(names.depthPt - namesPt) < 0.01) break;
      namesPt = names.depthPt;
      box = laid();
    }
  }
  const deepEdge = (): BoxEdge => ({
    at: (share) => box.at(deepAt.x, deepAt.up, share),
    ...(deepSide ? { side: deepSide } : {}),
  });
  const namesOfRows: NamesBeside = {
    step: seriesAxis?.labelStep,
    linePt: (deepSide === -1 ? SERIES_LINE_LEFT : SERIES_LINE) * serFace.sizePt,
    offUpright: SERIES_OFF_UPRIGHT,
    ...(chart.byLibreOffice ? { inThirds: true } : {}),
  };
  // Only the names that are shown need room: S9 of ten, not S10 (our probe ch21).
  if (rows && rowNames && deepSide && !own && !chart.byLibreOffice) {
    const shown = namedBeside(deepEdge(), rows.places, serFace.sizePt, namesOfRows);
    const width = widestOf(
      shown.map((place) => rowNames[place] ?? ''),
      serFace,
    );
    if (width < rowsWidth) {
      rowsWidth = width;
      box = laid();
    }
  }
  const { at, shape } = box;
  // Of the two upright edges on its side the one further out, as if seen from afar: at 180° the
  // one at the back, though it is the nearer to the middle of the page (our probe ch21).
  const uprightEdge = (x: number, side: 1 | -1): BoxEdge => {
    const isBackOut = (far.z - near.z) * into![0] * side > 0;
    const z = isBackOut ? far.z : near.z;
    return { at: (share) => at(x, share, z), side };
  };
  const upright = uprightEdge(uprightX, uprightSide);
  const foot = fromBelow ? undefined : footEdge(lying ? 0 : crossing);
  const deep = rows && !fromBelow ? deepEdge() : undefined;
  const [valueEdge, categoryEdge] = lying ? [foot, upright] : [upright, foot];
  const besideBox = uprightEdge(namedX, namedSide);
  const [valueNames, categoryNames] = lying
    ? [foot, besideBox]
    : [besideBox, foot && footEdge(namedAt)];
  const valuesPt = valueEdge ? evenLength(valueEdge) : lying ? wPt : hPt;
  if (axisPt === undefined && plan.scaleOver(valuesPt).step !== scale.step)
    return layBox(chart, plan, size, measure, valuesPt);

  // The walls and what is ruled on them.
  const walls: Array<ChartPolygon> = [];
  const gridlines: Array<ChartPolyline> = [];
  const polylines: Array<ChartPolyline> = [];
  const labels: Array<ChartLabel> = [];
  const wallAt = (x: number): ChartPolygon['points'] => [
    at(x, 0, 0),
    at(x, 0, 1),
    at(x, 1, 1),
    at(x, 1, 0),
  ];
  const ground = [at(0, 0, 0), at(1, 0, 0), at(1, 0, 1), at(0, 0, 1)];
  const behind = [at(0, 0, far.z), at(1, 0, far.z), at(1, 1, far.z), at(0, 1, far.z)];
  pushWall(walls, behind, chart.backWall, chart.backWall?.line);
  const upWall = { points: wallAt(far.x), light: wallLight(chart, view, 'side') };
  const below = { points: ground, light: wallLight(chart, view, 'floor') };
  const [side, floor] = lying ? [below, upWall] : [upWall, below];
  pushWall(walls, side.points, chart.sideWall, chart.sideWall?.line, side.light);
  if (lying || !fromBelow) {
    const rule = chart.floor ? chart.floor.line : FLOOR_RULE;
    pushWall(walls, floor.points, chart.floor, rule, floor.light);
  }
  // A line across the walls: of a share of what stands upright, or of what lies along the foot.
  const acrossWalls = (share: number, up: boolean): ChartPolyline['points'] =>
    up
      ? [at(far.x, share, near.z), at(far.x, share, far.z), at(near.x, share, far.z)]
      : [
          ...(fromBelow && !lying ? [] : [at(share, 0, near.z)]),
          at(share, 0, far.z),
          at(share, 1, far.z),
        ];
  const units = {
    values: valueUnits(scale, chart.valAxisMarks, shareOf),
    categories: boxUnits(categories, chart.catAxisMarks?.markSkip ?? 1),
    rows: rows ? boxUnits(rows.places, 1) : { major: [], minor: [] },
  };
  const ruleAcross = (
    style: ChartLineStyle | undefined,
    minor: boolean,
    shares: ReadonlyArray<number>,
    lineOf: (share: number) => ChartPolyline['points'],
  ): void => {
    if (style?.none) return;
    const rule = minor && style ? minorGridStroke(style) : gridStroke(style);
    for (const share of shares) gridlines.push({ points: lineOf(share), ...rule });
  };
  const valuesAcross = (share: number) => acrossWalls(share, !lying);
  const categoriesAcross = (share: number) => acrossWalls(share, lying);
  const [valMinor, catMinor] = [
    chart.valAxisMarks?.minorGridLine,
    chart.catAxisMarks?.minorGridLine,
  ];
  if (valMinor) ruleAcross(valMinor, true, betweenMajors(units.values), valuesAcross);
  ruleAcross(chart.gridLine, false, units.values.major, valuesAcross);
  if (catMinor) ruleAcross(catMinor, true, betweenMajors(units.categories), categoriesAcross);
  if (chart.catGridLine)
    ruleAcross(chart.catGridLine, false, units.categories.major, categoriesAcross);
  if (seriesAxis?.gridLine)
    ruleAcross(seriesAxis.gridLine, false, units.rows.major, (z) => [
      ...(fromBelow ? [] : [at(near.x, 0, z)]),
      at(far.x, 0, z),
      at(far.x, 1, z),
    ]);

  // The axes, and what they are named with. Where the values go both ways they are ruled at the
  // least of them too, and along the front of a box whose categories stand over its back.
  const ruleAlong = (style: ChartLineStyle | undefined, points: ChartPolyline['points']): void => {
    const stroke = axisStroke(style);
    if (stroke) polylines.push({ points, ...stroke });
  };
  const least = shareOf(scale.min);
  const levels =
    lying || fromBelow || chart.byLibreOffice || !plan.crossing ? [] : [least, crossing];
  for (const level of new Set(levels)) {
    if (!chart.catAxisDeleted && (level !== crossing || crossing >= 1))
      ruleAlong(chart.catAxisLine, [at(0, level, near.z), at(1, level, near.z)]);
    if (deep && !seriesAxis?.deleted && level !== deepAt.up)
      ruleAlong(seriesAxis?.line, [at(near.x, level, 0), at(near.x, level, 1)]);
  }
  if (categoryEdge && !chart.catAxisDeleted)
    pushBoxAxis(polylines, categoryEdge, chart.catAxisLine, chart.catAxisMarks, {
      units: units.categories,
      sizePt: catFace.sizePt,
    });
  if (deep && !seriesAxis?.deleted)
    pushBoxAxis(polylines, deep, seriesAxis?.line, seriesMarks(seriesAxis), {
      units: units.rows,
      sizePt: serFace.sizePt,
    });
  if (valueEdge && !chart.valAxisDeleted)
    pushBoxAxis(polylines, valueEdge, chart.valAxisLine, chart.valAxisMarks, {
      units: units.values,
      sizePt: valFace.sizePt,
    });
  if (categoryNames && names) pushNamesUnder(labels, categoryNames, categories, names, catFace);
  else if (categoryNames && catNamed)
    pushNamesBeside(labels, categoryNames, { places: categories, text: catText }, catFace, {
      step: chart.catLabelStep,
      ...(chart.byLibreOffice
        ? {}
        : {
            linePt: (categoryNames.side === -1 ? SERIES_LINE_LEFT : SERIES_LINE) * catFace.sizePt,
          }),
    });
  if (deep && rowNames && rows) {
    const { places } = rows;
    const text = (place: number): string => rowNames[place] ?? '';
    if (deep.side) pushNamesBeside(labels, deep, { places, text }, serFace, namesOfRows);
    else {
      const width = (t: string): number => widthIn(measure, t, serFace);
      const slot = lengthOf(deep) * places.slot;
      const { step } = namesOfRows;
      const fit = { text, count: places.count, sizePt: serFace.sizePt, width, slot, step };
      const shown = fitAxisNames({
        ...fit,
        steps: undefined,
        angleDeg: 0,
        fromEnd: false,
        roomPt: hPt / 2,
      });
      pushNamesUnder(labels, deep, places, shown, serFace);
    }
  }
  const valuesFit = valuesPt >= LEAST_AXIS_LINES * lineHeight(valFace.sizePt);
  if (valueNames && valNamed && valuesFit) {
    const text = (i: number): string => plan.formatValue(values[i]!);
    const places = { count: values.length, shareOf: (i: number) => shareOf(values[i]!) };
    if (valueNames.side)
      for (const [i] of values.entries())
        labels.push(nameBeside(valueNames, places.shareOf(i), text(i), valFace, sideGap(1), true));
    else {
      const shown = values.map((_, index) => ({ index, lines: [text(index)] }));
      pushNamesUnder(labels, valueNames, places, { angleDeg: 0, shown }, valFace);
    }
  }

  // A title stands beside its axis, wherever in its room the box is.
  const reachOf = (edge: BoxEdge | undefined, outline: PlotRoom): PlotRoom => {
    if (!edge || chart.byLibreOffice) return outline;
    return boundsOf([edge.at(0), edge.at(1)]);
  };
  const finish = (polygons: Array<ChartPolygon>): ChartScene => {
    const outline = outlineOf(at);
    pushChartTitle(labels, title, wPt, hPt, chart, measure);
    const sized = (own ?? outer) !== undefined;
    const titled = (
      role: AxisTitleRole,
      side: 'left' | 'right' | 'foot',
      before: number,
      edge: BoxEdge | undefined,
    ): void => {
      const reach = reachOf(edge, outline);
      const [chartPt, plotPt, room, titlePt] =
        side === 'foot'
          ? [hPt, reach.foot, footRoom(namesPt), footBand]
          : side === 'left'
            ? [wPt, reach.left, leftRoom, titlesAt(-1)]
            : [wPt, wPt - reach.right, rightRoom, titlesAt(1)];
      const from =
        sized || !chart.byLibreOffice
          ? besideSizedPlot(chart, role, { side, plotPt, margin: room, titlePt, chartPt }, measure)
          : side === 'foot'
            ? legend.bottomHeight
            : side === 'left'
              ? legend.leftWidth
              : legend.rightWidth;
      const beside = from + before;
      const [low, high] = side === 'foot' ? [reach.left, reach.right] : [reach.foot, reach.top];
      const along = { middle: (low + high) / 2, length: high - low };
      pushAxisTitle(labels, chart, role, { side, beside, ...along }, size, measure);
    };
    const sideName = (side: 1 | -1): 'left' | 'right' => (side < 0 ? 'left' : 'right');
    titled(uprightTitle, sideName(titleSide.upright), 0, upright);
    titled(footTitle, 'foot', 0, foot);
    if (rows) {
      const after = titleSide.deep === titleSide.upright ? uprightBand : 0;
      titled('seriesAxisTitle', sideName(titleSide.deep), after, deep);
    }
    const rects: Array<ChartRect> = [];
    const wedges: Array<ChartWedge> = [];
    legend.emit({ rects, polylines, labels, marks: polygons, wedges });
    const plotBackground = plotGround(chart, {
      x: outline.left,
      y: outline.foot,
      w: outline.right - outline.left,
      h: outline.top - outline.foot,
    });
    return {
      rects,
      polylines,
      wedges,
      labels,
      polygons,
      gridlines,
      ...(walls.length > 0 ? { walls } : {}),
      ...(plotBackground ? { plotBackground } : {}),
    };
  };
  return { ...box, shape, scale, shareOf, walls, gridlines, polylines, labels, finish };
}

/** What a place of the categories' axis is called: a date, its category's name, or its number. */
const nameOf =
  (chart: Chart, places: CategoryPlaces) =>
  (place: number): string =>
    places.nameAt?.(place) ??
    (chart.categories.length > 0 ? (chart.categories[place] ?? '') : String(place + 1));

/** Where an axis of a box is marked, none where its marks would lie one over another. */
const boxUnits = (places: CategoryPlaces, skip: number): AxisUnits =>
  places.count > MOST_MINOR_UNITS ? { major: [], minor: [] } : places.unitsAt(skip);

/** An axis along an edge of a box: its line, and its marks, which lie or stand on the page however the edge runs. */
function pushBoxAxis(
  polylines: Array<ChartPolyline>,
  edge: BoxEdge,
  line: ChartLineStyle | undefined,
  marks: Pick<ChartAxisMarks, 'major' | 'minor'> | undefined,
  { units, sizePt }: { readonly units: AxisUnits; readonly sizePt: number },
): void {
  const stroke = axisStroke(line);
  if (!stroke) return;
  polylines.push({ points: [edge.at(0), edge.at(1)], ...stroke });
  const out = edge.side ? ([edge.side, 0] as const) : ([0, edge.isTop ? 1 : -1] as const);
  const mark = (
    side: ChartTickMark | undefined,
    lengthPt: number,
    shares: ReadonlyArray<number>,
  ): void => {
    if (!side) return;
    for (const share of shares) {
      const [x, y] = edge.at(share);
      const end = (by: number): readonly [number, number] => [x + out[0] * by, y + out[1] * by];
      const [to, from] = [end(side === 'in' ? 0 : lengthPt), end(side === 'out' ? 0 : -lengthPt)];
      polylines.push({ points: [to, from], ...stroke });
    }
  };
  const major = MARK_LENGTH * sizePt;
  mark(marks?.minor, major * MINOR_MARK_SHARE, units.minor);
  mark(marks?.major, major, units.major);
}

/** Names under an edge of a box, each at its own place on it. */
function pushNamesUnder(
  labels: Array<ChartLabel>,
  edge: BoxEdge,
  places: Pick<CategoryPlaces, 'shareOf'>,
  fitted: Pick<FittedNames, 'angleDeg' | 'shown'>,
  face: TextFace,
): void {
  const [from, to] = [edge.at(0), edge.at(1)];
  const slant = Math.abs(to[1] - from[1]) / Math.max(1e-6, Math.abs(to[0] - from[0]));
  const above = edge.isTop === true;
  const lower = above ? 0 : BOX_LOWER_PT + BOX_NAME_DROP * Math.min(1, slant) * face.sizePt;
  for (const { index, lines } of fitted.shown) {
    const [x, y] = edge.at(places.shareOf(index));
    lines.forEach((text, line) => {
      const placed = { at: line, of: lines.length };
      const anchor = placeName(fitted, face.sizePt, above, placed, { inBox: true });
      labels.push({
        text,
        x: x + anchor.x,
        y: y + anchor.y - lower,
        ...face,
        align: anchor.align,
        ...(fitted.angleDeg !== 0 ? { rotationDeg: fitted.angleDeg } : {}),
      });
    });
  }
}

/**
 * A name beside an edge of a box: clear of the edge, which may run on past it where it slants.
 *
 * @param offUpright How far it stands off an edge that stands upright, in shares of its size.
 * @param isValue    Whether it is one of the value axis, which stands so far off however the
 *                   edge slants (`perspTilt75` and `perspBelow60` of our probe ch21).
 */
function nameBeside(
  edge: BoxEdge,
  share: number,
  text: string,
  face: TextFace,
  offUpright = sideGap(1),
  isValue = false,
): ChartLabel {
  const [x, y] = edge.at(share);
  const side = edge.side ?? 1;
  const ends = [edge.at(0), edge.at(1)] as const;
  const slant = Math.abs((ends[1][1] - ends[0][1]) / (ends[1][0] - ends[0][0] || 1e-9));
  const runsOn = Math.max(0, ...ends.map(([end]) => (end - x) * side)) / face.sizePt;
  const { least, line, slant: flat, on } = OFF_SLANT;
  const off =
    isValue || slant > UPRIGHT_SLANT || lengthOf(edge) < 1
      ? offUpright
      : least + Math.min(line + flat / slant, on * runsOn);
  return {
    text,
    x: x + side * off * face.sizePt,
    y: y - sideDrop(face.sizePt, { inBox: true }),
    ...face,
    align: side < 0 ? 'right' : 'left',
  };
}

/** How the names beside an edge of a box are thinned out. */
interface NamesBeside {
  /** The step their author gave them. */
  readonly step: number | undefined;
  /** The line each takes along an edge that slants, in points; absent, its own whatever the edge. */
  readonly linePt?: number;
  readonly offUpright?: number;
  /** Whether names that would stand three lines on one are taken every third, as LibreOffice has 13. */
  readonly inThirds?: true;
}

/**
 * The places named beside an edge of a box. Along one that slants each while they stand a line
 * apart, the first alone where the edge does not rise by two lines, and else every second,
 * though the lines overlap: Excel names every second of 5 to 13 series, the last of 5, 7, 9 and
 * 13 as well (our probes ch19, ch21 and ch23). No print has more than 3.2 lines on one place;
 * from 4 on we name fewer.
 */
function namedBeside(
  edge: BoxEdge,
  { count, slot, steps }: CategoryPlaces,
  sizePt: number,
  { step, linePt, inThirds }: NamesBeside,
): ReadonlyArray<number> {
  const [from, to] = [edge.at(0), edge.at(1)];
  const rise = Math.abs(to[1] - from[1]);
  const line = lineHeight(sizePt);
  const every = (apart: number): Array<number> =>
    Array.from({ length: Math.ceil(count / apart) }, (_, i) => i * apart);
  if (steps) return (steps.find((s) => s.apart * rise * slot >= line) ?? steps.at(-1)!).at;
  if (step !== undefined) return every(step);
  // Seen from straight above the axis stands upright, and its names are taken as any other's.
  if (linePt === undefined || Math.abs(to[0] - from[0]) <= 0.5)
    return every(Math.max(1, Math.ceil(line / Math.max(1e-3, rise * slot) - 1e-6)));
  const evenRise =
    10 * Math.min(...[0, 0.9].map((s) => Math.abs(edge.at(s + 0.1)[1] - edge.at(s)[1])));
  const lines = linePt / Math.max(1e-3, evenRise * slot);
  if (lines <= 1) return every(1);
  if (rise < 2 * linePt) return every(count);
  return every(Math.max(2, inThirds ? Math.floor(lines) : Math.ceil(lines / 2)));
}

/** Names beside an edge of a box, those of {@link namedBeside}. */
function pushNamesBeside(
  labels: Array<ChartLabel>,
  edge: BoxEdge,
  { places, text }: { readonly places: CategoryPlaces; readonly text: (place: number) => string },
  face: TextFace,
  beside: NamesBeside,
): void {
  const { count, fromEnd } = places;
  for (const named of namedBeside(edge, places, face.sizePt, beside)) {
    const place = fromEnd ? count - 1 - named : named;
    const name = text(place);
    if (name !== '')
      labels.push(nameBeside(edge, places.shareOf(place), name, face, beside.offUpright));
  }
}

/** What marks the axis of a chart's series has. */
const seriesMarks = (axis: ChartSeriesAxis | undefined): Pick<ChartAxisMarks, 'major'> =>
  axis?.majorMark ? { major: axis.majorMark } : {};

// ─── surfaces ────────────────────────────────────────────────────────────────

/** A surface's rule over its colours, and its lines alone, where nothing states their width. */
const MESH_LINE_PT = 0.25;
const WIRE_PT = 0.75;
/** As many pieces as a surface is cut into before it is drawn coarser: a file of some megabytes. */
const MOST_PIECES = 30_000;
/** How wide a piece is ruled in its own colour, so that no seam shows between two. */
const SEAM_PT = 0.4;
// ─── bars, lines and areas in a 3-D box ──────────────────────────────────────

/**
 * Bars, lines and areas that stand in a 3-D chart's box as its view shows it: in perspective,
 * or with each series behind the one before. Measured on Excel for Mac 16.118's prints of our
 * probes ch7b and ch18: a bar or a series is as deep as its row less `c:gapDepth`, half of
 * that before it and half behind, and lines are ribbons of no thickness. LibreOffice 26.8
 * draws the same, in a box of its own that is not measured.
 */
function buildSolidScene(
  chart: LaidChart,
  wPt: number,
  hPt: number,
  measure: MeasureText,
): ChartScene {
  const size = [wPt, hPt] as const;
  const { perspective, gapDepth, ...angles } = chart.layers3D ?? chart.bar3D!;
  const view: ChartView3D =
    perspective === undefined
      ? { ...angles, rightAngles: true, perspective: 0 }
      : turnedPast({ ...angles, perspective }, chart);
  const isBars = chart.type === 'bar';
  const behind = standsBehind(chart);
  const stacked = !behind && (chart.grouping === 'stacked' || chart.grouping === 'percentStacked');
  const lying = isBars && chart.barDir === 'bar';
  const count = Math.max(1, chart.series.length);
  const nCats = catCount(chart);
  const places = categoryPlaces(chart, nCats, isBars);
  const sideBySide = behind || stacked ? 1 : count;
  const overlap = isBars ? (chart.overlapPercent ?? 0) / 100 : 0;
  const barShare = 1 / (sideBySide - (sideBySide - 1) * overlap + (chart.gapPercent ?? 150) / 100);
  const rows = behind ? count : 1;
  const inFront = placesOf(rows, false);
  const isBackFirst = chart.seriesAxis?.reversed === true;
  const rowPlace = (row: number): number =>
    isBackFirst ? 1 - inFront.shareOf(row) : inFront.shareOf(row);
  const rowPlaces = { ...inFront, shareOf: rowPlace, placeOf: rowPlace };

  const whole: PlotGroup = {
    type: chart.type,
    second: false,
    stacked,
    percent: stacked && chart.grouping === 'percentStacked',
    gapPercent: chart.gapPercent ?? 150,
    overlapPercent: chart.overlapPercent ?? 0,
    members: [...chart.series.keys()],
  };
  const data = axisData(chart, [whole], false) ?? { low: 0, high: 1, least: 1, percent: false };
  const valPt = faceOf(chart, 'valAxis').sizePt;
  const names = chart.series.map(legendSeriesName);
  const frame = layBox(
    chart,
    {
      view,
      lying,
      categories: places,
      ...(behind
        ? { rows: { places: rowPlaces, names } }
        : { thick: isBars ? barShare * (1 + gapDepth / 100) : 1 }),
      crossing: (scale) => crossedAt(chart, scale),
      scaleOver: (axisPt) =>
        valueScale(chart, data, true, intervalsThatFit(axisPt, valPt, lying, chart, true)),
      formatValue: valueWriter(data, chart.numberFormat),
      legendOf: () => buildLegendBlock(chart, wPt, hPt, measure),
    },
    size,
    measure,
  );
  const { at, eye, shape, scale, labels, polylines } = frame;
  const sight: SolidSight = { view, eye, shape };
  const shareOf = (v: number): number => Math.min(1, Math.max(0, frame.shareOf(v)));
  const crossing = crossedAt(chart, scale);
  const zero = shareOf(crossing);
  const turnsUnder = data.percent ? 0 : turningPoint(chart, scale);
  const polygons: Array<ChartPolygon> = [];
  const half = 0.5 / rows / (1 + gapDepth / 100);
  const depthOf = (s: number): readonly [number, number] => {
    const middle = behind ? rowPlace(s) : 0.5;
    return [middle - half, middle + half];
  };
  const nearOf = ([from, to]: readonly [number, number]): number => (eye[2] > to ? to : from);
  const middleOf = ([from, to]: readonly [number, number]): number => (from + to) / 2;
  const put = ([x, y, z]: BoxPoint): readonly [number, number] => at(x, y, z);
  const pushFace = (face: SolidFace, look: ChartPaint & BarRule, seamed: boolean): void => {
    const paint = shadedPaint(look, face.share);
    const rule = !face.strip && look.strokeHex ? ruleOfBar(look) : undefined;
    const seam =
      seamed && paint.fillHex && !paint.fill
        ? { strokeHex: paint.fillHex, widthPt: SEAM_PT, join: 'round' as const }
        : {};
    polygons.push({ points: face.points.map(put), ...paint, ...(rule ?? seam) });
  };

  if (isBars) {
    const width = places.slot * barShare;
    const pitch = width * (1 - overlap);
    const bars: Array<SolidBar & { readonly order: number; readonly idx: number }> = [];
    const shapes = chart.series.map((s) => s.barShape ?? chart.bar3D?.shape ?? 'box');
    const plots = chart.series.map((series) => pointPlots(chart, series));
    const spans: Array<{ s: number; c: number; base: number; end: number; own: number }> = [];
    for (const c of places.inOrder) {
      const drawn = chart.series.flatMap((series, s) =>
        plots[s]!(c) === 'value' ? [{ s, v: series.values[c] ?? 0 }] : [],
      );
      const whole =
        chart.grouping === 'percentStacked' && stacked
          ? drawn.reduce((sum, { v }) => sum + Math.abs(v), 0) || 1
          : 1;
      const reach = [0, 0];
      for (const { v } of drawn) reach[v >= 0 ? 0 : 1]! += v / whole;
      const so = [0, 0];
      for (const { s, v } of drawn) {
        const sign = v >= 0 ? 0 : 1;
        const from = stacked ? so[sign]! : undefined;
        const to = (from ?? 0) + v / whole;
        so[sign] = to;
        const own = shareOf(stacked ? reach[sign]! : v);
        const base = from ? shareOf(from) : zero;
        spans.push({ s, c, base, end: shareOf(to), own });
      }
    }
    const most = Math.max(...spans.map(({ own }) => Math.abs(own - zero)), 0);
    for (const { s, c, base, end, own } of spans) {
      const middle = places.placeOf(c) ?? 0;
      const aside = (s - (count - 1) / 2) * (chart.runsBack ? -pitch : pitch);
      const start = middle + (behind || stacked ? 0 : aside) - width / 2;
      const across = [start, start + width] as const;
      const along = [Math.min(base, end), Math.max(base, end)] as const;
      const widths = along.map((v) => widthAt(shapes[s]!, v - zero, own - zero, most));
      bars.push({
        order: s,
        idx: c,
        x: lying ? along : across,
        y: lying ? across : along,
        z: depthOf(s),
        lying,
        round: isRound(shapes[s]!),
        ends: [widths[0]!, widths[1]!],
      });
      if (!labelsAnything(chart)) continue;
      const series = chart.series[s]!;
      const z = depthOf(s);
      const forth = end >= base;
      // By the rectangle round the side of it that faces the eye, or, past the end of one that lies, from halfway across that.
      const front = boundsOf(
        across.flatMap((a) =>
          along.map((v) => (lying ? at(v, a, nearOf(z)) : at(a, v, nearOf(z)))),
        ),
      );
      const [middleX, middleY] = [(front.left + front.right) / 2, (front.top + front.foot) / 2];
      const place = (v: number): readonly [number, number] => {
        const isFar = v === along[1];
        if (!lying) return [middleX, isFar ? front.top : front.foot];
        if (stacked || !forth || !isFar) return [isFar ? front.right : front.left, middleY];
        return [at(v, middleOf(across), middleOf(z))[0] - LYING_LABEL_LEFT_3D, middleY];
      };
      const spot = barLabelSpot(
        positionOf(chart, series, c),
        { base: place(base), end: place(end), forth },
        { horizontal: lying, stacked, plain: false },
      );
      pushPointLabel(
        { labels, polylines },
        chart,
        { series, order: s, idx: c },
        spot,
        size,
        measure,
      );
    }
    for (const bar of barsBackToFront(bars, eye)) {
      const look = barLook(chart, chart.series[bar.order]!, bar.order, bar.idx, turnsUnder);
      const faces = facesOfBar(bar, sight);
      for (const face of faces) pushFace(face, look, face.strip === true);
      if (bar.round && look.strokeHex) {
        const points = hullOf(faces.flatMap((face) => face.points.map(put)));
        polygons.push({ points, ...ruleOfBar(look) });
      }
    }
    return frame.finish(polygons);
  }

  const runsOf = (series: ChartSeries): ReadonlyArray<ReadonlyArray<number>> =>
    chart.type === 'line'
      ? lineRuns(chart, series, places.inOrder)
      : stacked
        ? [places.inOrder]
        : areaRuns(chart, series, places.inOrder);
  const wholes = Array.from({ length: nCats }, (_, c) =>
    chart.grouping === 'percentStacked' && stacked
      ? chart.series.reduce((sum, s) => sum + Math.abs(s.values[c] ?? 0), 0) || 1
      : 1,
  );
  const stood = new Array<number>(nCats).fill(0);
  const layers = chart.series.flatMap((series, s) => {
    const base = stood.slice();
    const top = base.map((from, c) => (stacked ? from : 0) + (series.values[c] ?? 0) / wholes[c]!);
    if (stacked) for (const [c, to] of top.entries()) stood[c] = to;
    return runsOf(series).map((run) => ({
      of: s,
      run: withinEnds(
        run
          .map((c) => ({
            c,
            x: places.placeOf(c) ?? 0,
            top: frame.shareOf(top[c]!),
            base: stacked && base[c] !== 0 ? frame.shareOf(base[c]!) : zero,
          }))
          .sort((a, b) => a.x - b.x),
      ),
      z: depthOf(s),
    }));
  });
  const dropLine = chart.lineGroups?.find((g) => !g.secondaryAxis)?.dropLine;
  const drop = dropLine && groupStroke(dropLine);
  const inRows = new Map<number, typeof layers>();
  for (const layer of layers) {
    const [front] = layer.z;
    inRows.set(front, [...(inRows.get(front) ?? []), layer]);
  }
  const awayOf = (front: number): number => Math.abs(front + half - eye[2]);
  for (const [, row] of [...inRows].sort(([a], [b]) => awayOf(b) - awayOf(a))) {
    const lookOf = (s: number): ChartPaint & BarRule => {
      const series = chart.series[s]!;
      return { ...areaPaint(chart, series, s), ...barOutline(series) };
    };
    if (chart.type === 'area') {
      for (const face of facesOfSlabs(row, sight)) pushFace(face, lookOf(face.of), true);
      for (const { run, z } of drop ? row : []) {
        for (const { c, x, top } of run)
          if (c !== undefined)
            polygons.push({ points: [at(x, zero, nearOf(z)), at(x, top, nearOf(z))], ...drop! });
      }
    } else {
      for (const { of, run, z } of row) {
        const middle = middleOf(z);
        for (const { c, x, top } of drop ? run : []) {
          if (c === undefined) continue;
          polygons.push({ points: [at(x, zero, middle), at(x, top, middle)], ...drop! });
        }
        const line = run.map(({ x, top }) => [x, top] as const);
        for (const face of facesOfRibbon(line, z, sight)) pushFace(face, lookOf(of), true);
      }
    }
    for (const { of, run, z } of row) {
      const held = run.flatMap((p) => (p.c === undefined || p.isOut ? [] : [{ ...p, c: p.c }]));
      const points = held.map(({ x, top, base }) =>
        at(x, chart.type === 'area' ? (top + base) / 2 : top, middleOf(z)),
      );
      const order = held.map(({ c }) => c);
      if (chart.type === 'line') {
        const gap = (): number => LABEL_GAP_PT;
        pushPointLabels({ labels, polylines }, chart, of, order, points, size, measure, gap);
        continue;
      }
      for (const [k, place] of points.entries()) {
        const point = { series: chart.series[of]!, order: of, idx: order[k]! };
        const spot: LabelSpot = { at: place, side: 'centre', gap: 0 };
        pushPointLabel({ labels, polylines }, chart, point, spot, size, measure);
      }
    }
  }
  return frame.finish(polygons);
}

/** A place on a line or an area in a 3-D box: of a category, or where it leaves the value axis' ends. */
interface DeepPlace {
  readonly c?: number;
  readonly x: number;
  readonly top: number;
  readonly base: number;
  /** Its value is past an end. */
  readonly isOut?: boolean;
}

/** A line or an area in a 3-D box as far as the value axis runs: flat along its ends where the values are past them. */
function withinEnds(run: ReadonlyArray<DeepPlace>): ReadonlyArray<DeepPlace> {
  const held = (share: number): number => Math.min(1, Math.max(0, share));
  return run.flatMap((to, i) => {
    const from = run[i - 1];
    const crossed = !from
      ? []
      : ([from.top, to.top, from.base, to.base] as const)
          .flatMap((_, k, all) =>
            k % 2 === 0 ? [0, 1].map((end) => (end - all[k]!) / (all[k + 1]! - all[k]!)) : [],
          )
          .filter((t) => t > 0 && t < 1)
          .sort((a, b) => a - b)
          .map((t): DeepPlace => {
            const between = (a: number, b: number): number => a + (b - a) * t;
            return {
              x: between(from.x, to.x),
              top: held(between(from.top, to.top)),
              base: held(between(from.base, to.base)),
            };
          });
    const isOut = to.top < -1e-9 || to.top > 1 + 1e-9;
    return [
      ...crossed,
      { ...to, top: held(to.top), base: held(to.base), ...(isOut ? { isOut } : {}) },
    ];
  });
}

type BarRule = Pick<ChartRect, 'strokeHex' | 'strokeWidthPt' | 'strokeDash'>;

const ruleOfBar = ({
  strokeHex,
  strokeWidthPt,
  strokeDash,
}: BarRule): Pick<ChartPolygon, 'strokeHex' | 'widthPt' | 'strokeDash'> => ({
  ...(strokeHex ? { strokeHex, widthPt: strokeWidthPt ?? 0.75 } : {}),
  ...(strokeDash ? { strokeDash } : {}),
});

/** A map is a surface's box seen from straight above, square on and from afar. */
const FROM_ABOVE: ChartView3D = { rotX: 90, rotY: 0, depthPercent: 100, perspective: 0 };
/** As many intervals a value axis that is seen end on is cut into, at the most. */
const INTERVALS_END_ON = 5;

/**
 * §21.2.2.204, §21.2.2.203 — a surface chart: a sheet over its categories and its
 * series, coloured by the value axis' major units, and those colours in its
 * legend, from the highest where that stands upright. The form seen from above is a
 * map of contours, in the same 3-D box as the other (our probe ch3, in Excel).
 */
function buildSurfaceScene(
  chart: LaidChart,
  wPt: number,
  hPt: number,
  measure: MeasureText,
): ChartScene {
  const sheet = chart.surface ?? {};
  const { view } = sheet;
  const { seriesAxis } = chart;
  const seen = view ?? FROM_ABOVE;
  const columns = catCount(chart);
  const series = seriesAxis?.reversed ? [...chart.series].reverse() : chart.series;
  const names = chart.series.map(legendSeriesName);
  if (seriesAxis?.reversed) names.reverse();
  const valFace = faceOf(chart, 'valAxis');
  const [low, high] = extentOf(chart.series.flatMap((s) => plottedValues(chart, s))) ?? [0, 1];
  const scaleOver = (lengthPt: number): Scale =>
    axisScale(
      chart,
      low,
      high,
      Math.abs(seen.rotX) === 90
        ? INTERVALS_END_ON
        : intervalsThatFit(lengthPt, valFace.sizePt, false, chart),
      0,
    );
  const levelsOf = (scale: Scale): Array<number> => {
    const levels = ticks(scale);
    if (1 - fractionOf(levels.at(-1)!, scale) > 1e-6 / intervalsOf(scale)) levels.push(scale.max);
    return levels;
  };
  const formatValue = formatterOf(chart.numberFormat) ?? formatTick;

  const bandAt = new Map((sheet.bands ?? []).map((band) => [band.idx, band]));
  const colorOf = (band: number): string =>
    bandAt.get(band)?.fillHex ?? turnColor(band, 0, chart.seriesColorCycle);
  const lineOf = (band: number): Omit<ChartPolyline, 'points'> | undefined => {
    const line = { ...sheet.meshLine, ...bandAt.get(band)?.line };
    if (line.none) return undefined;
    if (!sheet.wireframe) {
      return line.colorHex
        ? ruleStroke({ ...line, colorHex: line.colorHex, widthPt: line.widthPt ?? MESH_LINE_PT })
        : undefined;
    }
    const colorHex = bandAt.get(band)?.line?.colorHex ?? colorOf(band);
    return ruleStroke({ ...line, colorHex, widthPt: line.widthPt ?? WIRE_PT });
  };

  const legendOf = (scale: Scale): ReturnType<typeof layoutLegend> => {
    const levels = levelsOf(scale);
    const pos = chart.legendPos ?? 'r';
    const entries = levels.slice(1).map((upTo, band): LegendEntry => {
      const name = `${formatValue(levels[band]!)}-${formatValue(upTo)}`;
      const colorHex = colorOf(band);
      if (!sheet.wireframe) return { name, colorHex };
      const { widthPt, ...stroke } = lineOf(band) ?? {};
      return {
        name,
        colorHex,
        hollow: true,
        outline: { ...stroke, ...(widthPt ? { strokeWidthPt: widthPt } : {}) },
      };
    });
    const under = titleBand(titleLines(chart, wPt, measure), chart);
    const order = [...entries.keys()];
    if (pos !== 't' && pos !== 'b') order.reverse();
    const at = { pos, order, under };
    return layoutLegend(entries, chart, at, wPt, hPt, measure);
  };

  const size = [wPt, hPt] as const;
  const plan: BoxPlan = {
    view: turnedPast(seen, chart),
    categories: placesOf(columns, true, chart.catAxisReversed),
    rows: { places: placesOf(series.length, true), names },
    scaleOver,
    formatValue,
    legendOf,
  };
  const frame = layBox(chart, plan, size, measure);
  const { at, eye, shareOf, polylines } = frame;
  const levels = levelsOf(frame.scale);
  const polygons: Array<ChartPolygon> = [];

  // The sheet: its faces from the furthest to the nearest, each over those behind.
  const cells = sheetCells(
    series.map((s) => s.values),
    columns,
    levels,
    MOST_PIECES,
  );
  const put = ([x, v, z]: SheetPoint): readonly [number, number] => at(x, shareOf(v), z);
  if (sheet.wireframe) {
    const contours = cells.flatMap(({ faces }) => faces.flatMap((face) => face.contours));
    for (const { band, from, to } of [...meshLines(cells, levels), ...contours]) {
      const stroke = lineOf(band);
      if (stroke) polylines.push({ points: [put(from), put(to)], ...stroke });
    }
    return frame.finish(polygons);
  }
  const { height, depth } = frame.shape;
  const brightness = (points: ReadonlyArray<SheetPoint>): number =>
    lightOn(
      seen,
      points.map(([x, v, z]) => [x, shareOf(v) * height, z * depth] as const),
    );
  for (const { cell, faces } of backToFront(cells, eye, columns, series.length)) {
    for (const { corners, pieces } of faces) {
      const light = brightness(corners);
      for (const { band, points } of pieces)
        polygons.push(pieceOf(points.map(put), shadeHex(colorOf(band), light)));
    }
    const [a, b, c, d] = cell.corners;
    const sides = (
      [
        [a, b],
        [b, c],
        [c, d],
        [d, a],
      ] as const
    ).flatMap(([p, q]) => cutByBand(p, q, levels));
    for (const { band, from, to } of [...sides, ...faces.flatMap((face) => face.contours)]) {
      const stroke = lineOf(band);
      // A line one piece hides is hidden with it, so it is drawn among them.
      if (stroke) {
        const { strokeHex, widthPt } = stroke;
        polygons.push({ points: [put(from), put(to)], strokeHex, widthPt });
      }
    }
  }
  return frame.finish(polygons);
}

/** A piece of a surface in one colour. */
const pieceOf = (points: ChartPolygon['points'], fillHex: string): ChartPolygon => ({
  points,
  fillHex,
  strokeHex: fillHex,
  widthPt: SEAM_PT,
  join: 'round',
});

const EMPTY_SCENE: ChartScene = { rects: [], polylines: [], wedges: [], labels: [] };

/**
 * Lay out any supported {@link Chart} into a {@link ChartScene}, dispatching by
 * `chart.type` to the per-type builders.
 *
 * @param chart   The chart to lay out.
 * @param wPt     Frame width in points.
 * @param hPt     Frame height in points.
 * @param measure Text measurer used to size labels and reserve gutters.
 * @param options Under layoutProfile `'libreoffice'`, `byLibreOffice`: the title,
 *                the legend and the plot's room are not Excel's.
 * @returns The positioned scene, or `null` for an unrenderable type (the
 *          renderer then reserves the box with a light border).
 */
export function buildChartScene(
  chart: Chart,
  wPt: number,
  hPt: number,
  measure: MeasureText,
  { byLibreOffice = false }: { readonly byLibreOffice?: boolean } = {},
): ChartScene | null {
  if (chart.type === 'unknown') return null;
  // With no value to plot, every cell of them hidden or the cells out of reach,
  // Excel for Mac prints the frame alone (our probe x9x): no axis, no category.
  // A radar's run round it, and it turns them the other way itself; a scatter has none.
  const ahead = byLibreOffice ? chart : withPlacesAhead(chart);
  const tabled = chart.dataTable ? overItsTable(ahead, byLibreOffice) : ahead;
  const isTurned = chart.type !== 'radar' && chart.type !== 'scatter';
  const reversed = isTurned && chart.catAxisReversed === true;
  // LibreOffice runs both groups the first one's way; and so do dates, which have one scale.
  const secondBack =
    byLibreOffice || chart.dateAxis ? reversed : isTurned && isSecondReversed(chart);
  const ordered =
    reversed || secondBack ? withReversedCategories(tabled, reversed, secondBack) : tabled;
  const plotted = byLibreOffice ? asLibreOfficeReads(ordered) : ordered;
  const scene = chart.series.some((s) => s.values.length > 0)
    ? buildTypedScene(plotted, wPt, hPt, measure)
    : EMPTY_SCENE;
  return scene && withFrame(scene, plotted, wPt, hPt);
}

/** A chart with a table under it: each category stands over its column, so none on the plot's edge, nor by its date. */
function overItsTable(chart: Chart, byLibreOffice: boolean): Chart {
  if (byLibreOffice && chart.dataTable?.unreadByLibreOffice) {
    const { dataTable: _unread, ...others } = chart;
    return others;
  }
  const { dateAxis: _dates, ...others } = chart;
  return { ...others, crossBetween: 'between' };
}

/**
 * §21.2.2.134 `maxMin` on the category axis — the categories run the other way,
 * which for a horizontal bar chart puts the FIRST one at the top (how every
 * ranked list reads). Reversing the plotted order says exactly that and leaves
 * every builder's geometry alone; the per-point overrides move with their
 * points.
 *
 * @param chart  The chart as the file declares it.
 * @param first  Whether its categories run backwards, and the series over its first axes…
 * @param second …and whether those over its secondary axes do.
 * @returns The same chart with its categories, values and per-point overrides
 *          in reverse.
 */
function withReversedCategories(chart: Chart, first: boolean, second: boolean): LaidChart {
  const n = catCount(chart);
  const flip = (i: number): number => (first ? n - 1 - i : i);
  return {
    ...chart,
    ...(first ? { runsBack: true as const } : {}),
    ...(first !== second ? { secondRunsBack: second } : {}),
    // An empty category list is not a list of empty labels: the builders label
    // an unlabelled axis with the point index — which, run backwards, counts
    // down.
    categories: Array.from({ length: n }, (_, i) =>
      chart.categories.length > 0 ? (chart.categories[flip(i)] ?? '') : String(flip(i) + 1),
    ),
    ...(chart.dateAxis
      ? {
          dateAxis: {
            ...chart.dateAxis,
            serials: Array.from({ length: n }, (_, i) => chart.dateAxis!.serials[flip(i)]),
          },
        }
      : {}),
    series: chart.series.map((s) =>
      (s.secondaryAxis ? second : first) ? withReversedPoints(s, n) : s,
    ),
  };
}

/** A series of `n` categories whose points stand the last first. */
function withReversedPoints(s: ChartSeries, n: number): ChartSeries {
  const flip = (i: number): number => n - 1 - i;
  return {
    ...s,
    values: Array.from({ length: n }, (_, i) => s.values[flip(i)] ?? 0),
    ...(s.blanks ? { blanks: s.blanks.map(flip) } : {}),
    // A series shorter than the rest has nothing past its end, now its start.
    ...(s.notAvailable || s.values.length < n
      ? {
          notAvailable: [
            ...(s.notAvailable ?? []),
            ...Array.from({ length: n - s.values.length }, (_, k) => s.values.length + k),
          ].map(flip),
        }
      : {}),
    ...(s.errorBars
      ? {
          errorBars: s.errorBars.map(({ plus, minus, ...bars }) => ({
            ...bars,
            ...(plus ? { plus: turnedRound(plus, n) } : {}),
            ...(minus ? { minus: turnedRound(minus, n) } : {}),
          })),
        }
      : {}),
    ...(s.pointNumberFormats
      ? { pointNumberFormats: s.pointNumberFormats.map((p) => ({ ...p, idx: flip(p.idx) })) }
      : {}),
    ...(s.pointColors
      ? { pointColors: s.pointColors.map((p) => ({ ...p, idx: flip(p.idx) })) }
      : {}),
    ...(s.pointShadows
      ? { pointShadows: s.pointShadows.map((p) => ({ ...p, idx: flip(p.idx) })) }
      : {}),
    ...(s.pointInverts
      ? { pointInverts: s.pointInverts.map((p) => ({ ...p, idx: flip(p.idx) })) }
      : {}),
    ...(s.pointLines ? { pointLines: s.pointLines.map((p) => ({ ...p, idx: flip(p.idx) })) } : {}),
    ...(s.pointMarkers
      ? { pointMarkers: s.pointMarkers.map((p) => ({ ...p, idx: flip(p.idx) })) }
      : {}),
    ...(s.pointLabels
      ? { pointLabels: s.pointLabels.map((p) => ({ ...p, idx: flip(p.idx) })) }
      : {}),
    ...(s.pointDataLabels
      ? { pointDataLabels: s.pointDataLabels.map((p) => ({ ...p, idx: flip(p.idx) })) }
      : {}),
    ...(s.pointLabelText
      ? { pointLabelText: s.pointLabelText.map((p) => ({ ...p, idx: flip(p.idx) })) }
      : {}),
    ...(s.pointLabelPlacements
      ? {
          pointLabelPlacements: s.pointLabelPlacements.map((p) => ({ ...p, idx: flip(p.idx) })),
        }
      : {}),
  };
}

/** Whether the category axis of the secondary series runs backwards. */
const isSecondReversed = (chart: Chart): boolean =>
  (chart.secondaryCatAxisReversed ?? chart.catAxisReversed) === true;

/** The point a series has at the category laid out at `idx` of the first group's, and the other way round. */
const sameAsFirst = (chart: LaidChart, series: ChartSeries, idx: number, count: number): number =>
  runsBackIn(chart, series.secondaryAxis === true) === runsBackIn(chart, false)
    ? idx
    : count - 1 - idx;

/** A number for each of `n` points, the last first; one for them all as it is. */
const turnedRound = (own: ReadonlyArray<number>, n: number): ReadonlyArray<number> =>
  own.length === 1 ? own : Array.from({ length: n }, (_, i) => own[n - 1 - i] ?? 0);

/** A chart whose category axis runs on past its last category, where a curve does. */
function withPlacesAhead(chart: Chart): LaidChart {
  const ahead = placesAhead(chart);
  if (ahead === 0) return chart;
  if (chart.dateAxis) return { ...chart, ahead };
  const names = chart.categories;
  return {
    ...chart,
    ahead,
    // One without names is numbered on.
    categories: Array.from({ length: catCount(chart) + ahead }, (_, c) =>
      names.length > 0 ? (names[c] ?? '') : String(c + 1),
    ),
  };
}

function buildTypedScene(
  chart: Chart,
  wPt: number,
  hPt: number,
  measure: MeasureText,
): ChartScene | null {
  if (depthDrawn(chart) === 'deep') return buildSolidScene(chart, wPt, hPt, measure);
  if (sharesItsPlot(chart)) return buildCategoryScene(chart, wPt, hPt, measure);
  if (chart.type === 'pie') return buildPieScene(chart, wPt, hPt, measure);
  if (chart.type === 'scatter') return buildScatterScene(chart, wPt, hPt, measure);
  if (chart.type === 'radar') return buildRadarScene(chart, wPt, hPt, measure);
  if (chart.type === 'surface') return buildSurfaceScene(chart, wPt, hPt, measure);
  return null;
}

/** The radius of a rounded frame, as Excel for Mac prints one 250 by 220 pt (our probe ch12). */
const FRAME_CORNER_PT = 10;

/**
 * §21.2.2.198 — the chart-space frame, first in the scene so everything else
 * draws over it. A chart that declares neither fill nor outline is returned
 * untouched, so a scene without one is unchanged rect for rect.
 *
 * @param scene The typed scene.
 * @param chart The chart (for its frame fill/outline).
 * @param wPt   The chart's width in points.
 * @param hPt   Its height.
 * @returns The scene with the frame behind it.
 */
function withFrame(scene: ChartScene, chart: Chart, wPt: number, hPt: number): ChartScene {
  if (!chart.frameFillHex && !chart.frameFill && !chart.frameLineHex) return scene;
  const frame: ChartRect = {
    x: 0,
    y: 0,
    w: wPt,
    h: hPt,
    ...(chart.frameFillHex ? { fillHex: chart.frameFillHex } : {}),
    ...withFill(chart.frameFill),
    ...withShadow(chart.frameShadow),
    ...(chart.roundedCorners ? { cornerPt: Math.min(FRAME_CORNER_PT, wPt / 2, hPt / 2) } : {}),
    ...(chart.frameLineHex
      ? {
          strokeHex: chart.frameLineHex,
          strokeWidthPt: chart.frameLineWidthPt ?? 0.75,
          ...(chart.frameLineDash ? { strokeDash: chart.frameLineDash } : {}),
        }
      : {}),
  };
  return { ...scene, background: frame };
}
