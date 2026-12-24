/**
 * The groups of series a plot is made of (§21.2.2.145): which series stand together
 * over one pair of axes, where each of them stands and how far it reaches, and in what
 * order they are painted and listed.
 */
import type {
  Chart,
  ChartErrorBars,
  ChartGroup,
  ChartSeries,
  ChartTimeUnit,
  ChartTrendline,
  ChartType,
} from '@/core/document-model';
import type { ErrorReach, Trend } from '@/core/drawingml/chart-trends';
import type { LaidChart } from '@/core/drawingml/chart-geometry';
import { dateScale, isSerial } from '@/core/drawingml/chart-date-axis';
import { errorSpans, trendThrough } from '@/core/drawingml/chart-trends';

/** Series of one kind over one pair of axes. */
export interface PlotGroup {
  readonly type: ChartType;
  /** Whether those are the secondary axes. */
  readonly second: boolean;
  /** Whether each series stands on the one before it… */
  readonly stacked: boolean;
  /** …and is its share of them all. */
  readonly percent: boolean;
  /** Of bars, in percent of one's width: how far a category's stand from the next's… */
  readonly gapPercent: number;
  /** …and how far they lie over each other. */
  readonly overlapPercent: number;
  /** Which of the chart's series are its. */
  readonly members: ReadonlyArray<number>;
}

/** Where a series of a group stands at each category, and where it ends. */
export interface StoodSeries {
  readonly order: number;
  readonly base: ReadonlyArray<number>;
  readonly top: ReadonlyArray<number>;
}

/** What the scale of a value axis is laid over. */
export interface AxisData {
  readonly low: number;
  readonly high: number;
  /** The least value over zero, where a logarithmic axis begins. */
  readonly least: number;
  /** Whether it measures shares of a whole. */
  readonly percent: boolean;
}

// ── points ─────────────────────────────────────────────────────────────────

/**
 * How many category slots a chart has: its labels, or its longest series —
 * counted in a loop, as spreading a file's series into one call overflows
 * the stack.
 */
export function catCount(chart: Chart): number {
  let n = Math.max(chart.categories.length, 1);
  for (const s of chart.series) n = Math.max(n, s.values.length);
  return n;
}

/**
 * The least and the greatest of `values`, or undefined where none is a
 * number. Read in a loop: `Math.min(...values)` throws on a series of 200 000
 * points, which is one argument each.
 */
export function extentOf(values: Iterable<number>): readonly [number, number] | undefined {
  let lo = Infinity;
  let hi = -Infinity;
  for (const v of values) {
    if (v < lo) lo = v;
    if (v > hi) hi = v;
  }
  return lo <= hi ? [lo, hi] : undefined;
}

/** A scatter's x value; without any its points stand at 1, 2, 3 (our probe x9y). */
export const xOf = (s: ChartSeries, i: number): number => s.xValues?.[i] ?? i + 1;

/** The base of the logarithmic axis a series is measured against. */
export const logBaseOf = (chart: Chart, series: ChartSeries): number | undefined =>
  series.secondaryAxis ? chart.secondaryValAxisLogBase : chart.valAxisLogBase;

/**
 * How each point of a series plots: `value`, as the number it holds; `gap`, not
 * at all, a line breaking there; `past`, not at all, a line running straight on.
 * §21.2.2.42 — a point with no value is 0 unless the chart says `gap` or `span`;
 * one that is `#N/A` is passed by whatever it says; and past a series' last value
 * there is nothing: 12843-1.xls's lines end at their seventh month of twelve, and
 * our probe x9y's shorter series with its second point, under `zero` too.
 * On a logarithmic axis what is not over zero has no place: a gap, as readers of
 * Excel report it, and passed by LibreOffice's lines.
 */
export function pointPlots(
  chart: LaidChart,
  series: ChartSeries,
): (c: number) => 'value' | 'gap' | 'past' {
  const logged = logBaseOf(chart, series) !== undefined;
  const alongLog = chart.type === 'scatter' && chart.xAxisLogBase !== undefined;
  const noPlace = chart.byLibreOffice ? 'past' : 'gap';
  const blank = new Set(chart.dispBlanksAs ? series.blanks : []);
  const notAvailable = new Set(series.notAvailable);
  return (c) => {
    if (c >= series.values.length) return 'gap';
    if (notAvailable.has(c)) return 'past';
    if (blank.has(c)) return chart.dispBlanksAs === 'span' ? 'past' : 'gap';
    if (logged && !((series.values[c] ?? 0) > 0)) return noPlace;
    if (alongLog && !(xOf(series, c) > 0)) return noPlace;
    return 'value';
  };
}

/** The values a chart's scale spans: its points that plot. */
export function plottedValues(chart: Chart, series: ChartSeries): Array<number> {
  const plots = pointPlots(chart, series);
  return series.values.filter((_, c) => plots(c) === 'value');
}

/** The least of `values` over zero, or 1 where none is. */
const leastOf = (values: ReadonlyArray<number>): number =>
  extentOf(values.filter((v) => v > 0))?.[0] ?? 1;

// ── groups ─────────────────────────────────────────────────────────────────

/** The kinds that share a plot, as Excel paints them, the last in front. */
const KINDS: ReadonlyArray<ChartType> = ['area', 'bar', 'line', 'scatter'];

/** Those that fill the plot from where the category axis crosses. */
const FILLED: ReadonlyArray<ChartType> = ['area', 'bar'];

/** Whether a chart's series stand along categories, whose plot several kinds may share. */
export const sharesItsPlot = (chart: Chart): boolean =>
  chart.type === 'area' || chart.type === 'bar' || chart.type === 'line';

/** What kind of shape a series of a plot along categories has: its own, or its chart's. */
const kindOf = (chart: Chart, series: ChartSeries): ChartType =>
  series.type && KINDS.includes(series.type) ? series.type : chart.type;

/** How a group's series stand, as its chart says it; bars it says nothing of as its others do. */
export function groupingOf(chart: Chart, type: ChartType, second: boolean): Partial<ChartGroup> {
  if (type === chart.type && !second) return chart;
  const own = chart.groups?.find((g) => g.type === type && (g.secondaryAxis === true) === second);
  if (own || type !== 'bar') return own ?? {};
  const { gapPercent, overlapPercent } = chart;
  return {
    ...(gapPercent !== undefined ? { gapPercent } : {}),
    ...(overlapPercent !== undefined ? { overlapPercent } : {}),
  };
}

/**
 * The groups of a plot along categories, in the order they are painted: areas, bars, lines
 * and points, whichever axes they stand over and wherever the file has them, and of one kind
 * those over the secondary axes in front (Excel's print of our probe ch21). LibreOffice has
 * the areas of the primary axes in front. There all bars stand as the first group's do, and
 * shares of a whole beside another group on their axes are stacked as they are.
 */
export function plotGroups(chart: LaidChart): ReadonlyArray<PlotGroup> {
  const members = new Map<string, { type: ChartType; second: boolean; of: Array<number> }>();
  for (const [order, series] of chart.series.entries()) {
    const type = kindOf(chart, series);
    const second = series.secondaryAxis === true;
    const key = `${type} ${second}`;
    const group = members.get(key) ?? { type, second, of: [] };
    members.set(key, group);
    group.of.push(order);
  }
  const all = [...members.values()];
  // LibreOffice has an area over the secondary axes behind one over the primary ones.
  const isAbove = ({ type, second }: (typeof all)[number]): boolean =>
    chart.byLibreOffice && type === 'area' ? !second : second;
  const rank = (group: (typeof all)[number]): number =>
    KINDS.indexOf(group.type) * 2 + Number(isAbove(group));
  const firstBars = groupingOf(chart, 'bar', !all.some((g) => g.type === 'bar' && !g.second));
  return all
    .sort((a, b) => rank(a) - rank(b))
    .map(({ type, second, of }) => {
      const own = chart.byLibreOffice && type === 'bar' ? firstBars : undefined;
      const {
        grouping,
        gapPercent = 150,
        overlapPercent = 0,
      } = own ?? groupingOf(chart, type, second);
      const alone =
        !chart.byLibreOffice || !all.some((g) => g.second === second && g.type !== type);
      const percent = type !== 'scatter' && grouping === 'percentStacked';
      const stacked = type !== 'scatter' && (percent || grouping === 'stacked');
      return {
        type,
        second,
        stacked,
        percent: percent && alone,
        gapPercent,
        overlapPercent,
        members: of,
      };
    });
}

/**
 * Which of a chart's series its legend lists, one after another: group by group as the file
 * has them, a line before the area that is painted under it (our probe ch21). In a legend
 * that is a column a stack is listed as it stands, the last on top: so Excel prints our
 * probe x9l's stacked columns and areas, and x9l's clustered ones in order. Beside another
 * kind it goes by the group it lists first, whether every group is turned round (published
 * of Excel 2003). LibreOffice lists areas, bars, lines and points, of each kind those over
 * the primary axes first; it turns each stack round by itself, and in any legend bars that
 * lie side by side, the first of which is the lowest (our probe ch22).
 *
 * @param chart    The chart.
 * @param inColumn Whether its legend lists them one above another.
 */
export function listedOrder(chart: LaidChart, inColumn: boolean): ReadonlyArray<number> {
  if (!sharesItsPlot(chart)) return [...chart.series.keys()];
  const groups = [...plotGroups(chart)].sort((a, b) =>
    chart.byLibreOffice
      ? KINDS.indexOf(a.type) - KINDS.indexOf(b.type) || Number(a.second) - Number(b.second)
      : a.members[0]! - b.members[0]!,
  );
  const isLying = (group: PlotGroup): boolean => group.type === 'bar' && chart.barDir === 'bar';
  const isPile = (group: PlotGroup): boolean => inColumn && group.stacked && !isLying(group);
  const first = groups[0];
  return groups.flatMap((group) => {
    const turned = chart.byLibreOffice
      ? isPile(group) || (isLying(group) && !group.stacked)
      : first !== undefined && isPile(first);
    return turned ? [...group.members].reverse() : group.members;
  });
}

/** What all of a group's values are at each category, whatever their signs: 1 where they are nothing, or are no shares. */
export function wholesOf(chart: Chart, group: PlotGroup, nCats: number): ReadonlyArray<number> {
  const sum = (c: number): number =>
    group.members.reduce((all, s) => all + Math.abs(chart.series[s]!.values[c] ?? 0), 0);
  return Array.from({ length: nCats }, (_, c) => (group.percent ? sum(c) || 1 : 1));
}

/**
 * Where each series of a group stands: on zero, or on those before it. Of stacked bars
 * those below zero hang from it apart from the others; an area or a line stands on the
 * sum of what is under it.
 */
export function stoodSeries(
  chart: LaidChart,
  group: PlotGroup,
  nCats: number,
): ReadonlyArray<StoodSeries> {
  const wholes = wholesOf(chart, group, nCats);
  const apart = group.type === 'bar';
  // LibreOffice takes shares of a whole without their signs.
  const signed = !group.percent || !chart.byLibreOffice;
  const over = new Array<number>(nCats).fill(0);
  const under = new Array<number>(nCats).fill(0);
  return group.members.map((order) => {
    const series = chart.series[order]!;
    const plots = pointPlots(chart, series);
    const base = new Array<number>(nCats).fill(0);
    const top = new Array<number>(nCats).fill(0);
    for (let c = 0; c < nCats; c++) {
      const plain = !apart || plots(c) === 'value';
      const value = plain ? (series.values[c] ?? 0) / wholes[c]! : 0;
      const share = signed ? value : Math.abs(value);
      const stack = apart && share < 0 ? under : over;
      base[c] = group.stacked ? stack[c]! : 0;
      top[c] = base[c]! + share;
      if (group.stacked) stack[c] = top[c]!;
    }
    return { order, base, top };
  });
}

/** What a group's series reach: of a stack its ends and zero, or a line's own; otherwise their values. */
function reachOf(
  chart: LaidChart,
  group: PlotGroup,
  nCats: number,
): readonly [number, number] | undefined {
  // Excel's axis has room for the ends of error bars and of curves too (our probe ch7a),
  // LibreOffice's cuts them short.
  const spans = chart.byLibreOffice
    ? []
    : group.members.flatMap((order) => errorSpansOf(chart, group, order).flatMap(endsOf));
  if (!group.stacked) {
    const curves = chart.byLibreOffice ? [] : drawnTrends(chart);
    const own = curves.filter(({ order }) => group.members.includes(order));
    return extentOf([
      ...group.members.flatMap((s) => plottedValues(chart, chart.series[s]!)),
      ...own.flatMap(({ trend }) => trend.points.map(([, y]) => y)),
      ...spans,
    ]);
  }
  if (group.percent) {
    if (chart.byLibreOffice) return [0, 1];
    // Summed as the whole is, so that a stack of shares ends at 1 and not beside it.
    let [low, high] = [0, 0];
    const wholes = wholesOf(chart, group, nCats);
    for (const [c, whole] of wholes.entries()) {
      const values = group.members.map((s) => chart.series[s]!.values[c] ?? 0);
      high = Math.max(high, values.reduce((sum, v) => sum + Math.max(v, 0), 0) / whole);
      low = Math.min(low, values.reduce((sum, v) => sum + Math.min(v, 0), 0) / whole);
    }
    return low === 0 && high === 0 ? [0, 1] : [low, high];
  }
  const tops = extentOf([...stoodSeries(chart, group, nCats).flatMap((s) => s.top), ...spans]);
  if (!tops || group.type === 'line') return tops;
  return [Math.min(0, tops[0]), Math.max(0, tops[1])];
}

/**
 * What stands over one of a chart's value axes, or `undefined` where nothing does.
 *
 * @param chart  The chart.
 * @param groups Its groups.
 * @param second Whether the secondary axis is meant.
 */
export function axisData(
  chart: LaidChart,
  groups: ReadonlyArray<PlotGroup>,
  second: boolean,
): AxisData | undefined {
  const nCats = catCount(chart);
  const own = groups.filter((g) => g.second === second);
  const reach = extentOf(own.flatMap((g) => reachOf(chart, g, nCats) ?? []));
  if (!reach) return undefined;
  const sized = own.flatMap((group) => {
    const wholes = wholesOf(chart, group, nCats);
    return group.members.flatMap((s) =>
      group.percent
        ? wholes.map((whole, c) => Math.abs(chart.series[s]!.values[c] ?? 0) / whole)
        : plottedValues(chart, chart.series[s]!),
    );
  });
  // A logarithmic axis of bars holds 1, which they stand on, however close together they end
  // (Excel's print of our probe ch21); one of lines need not (ch15a). Areas go with the bars.
  const onOne =
    !chart.byLibreOffice &&
    own.some((g) => FILLED.includes(g.type) && logBaseOf(chart, chart.series[g.members[0]!]!));
  return {
    low: reach[0],
    high: onOne ? Math.max(reach[1], 1) : reach[1],
    least: onOne ? Math.min(leastOf(sized), 1) : leastOf(sized),
    percent: own.some((g) => g.percent),
  };
}

// ── what is drawn beside a series ──────────────────────────────────────────

/** A trend line that is drawn. */
export interface DrawnTrend {
  /** Its series… */
  readonly order: number;
  /** …which of all the chart's trend lines it is, as a legend counts them… */
  readonly nth: number;
  readonly line: ChartTrendline;
  /** …and where it runs, along the values' axis and the other. */
  readonly trend: Trend;
}

/** An error bar that is drawn, and at which of its series' points. */
export interface ErrorSpan extends ErrorReach {
  readonly bars: ChartErrorBars;
  readonly idx: number;
}

const endsOf = ({ from, to }: ErrorSpan): ReadonlyArray<number> => [from, to];

/** Whether curves and error bars are drawn over a chart's plot: Office has none in depth or round a middle. */
const isFlat = (chart: Chart): boolean =>
  chart.type === 'scatter' || (sharesItsPlot(chart) && !chart.bar3D && !chart.layers3D);

/** How many days a unit of an axis of dates has, in the mean. */
const DAYS: Readonly<Record<ChartTimeUnit, number>> = {
  days: 1,
  months: 365.25 / 12,
  years: 365.25,
};

/**
 * Whether the points of a chart's series over its first axes, or over the secondary ones,
 * are turned round, the last first.
 *
 * @param chart  The chart as it is laid out.
 * @param second Which of the two.
 * @returns Whether they are.
 */
export const runsBackIn = (chart: LaidChart, second: boolean): boolean =>
  ((second ? chart.secondRunsBack : undefined) ?? chart.runsBack) === true;

/**
 * Where a point stands for the curve through its series: at a scatter's x, or else at 1, 2,
 * 3 with its category, as Excel counts them (our probe ch7a); but on an axis of dates at the
 * date itself (published).
 */
function curveXOf(chart: LaidChart, series: ChartSeries): (c: number) => number | undefined {
  if (chart.type === 'scatter') return (c) => xOf(series, c);
  const serials = chart.dateAxis?.serials;
  if (serials) return (c) => (isSerial(serials[c]) ? serials[c] : undefined);
  const count = catCount(chart);
  const isBack = runsBackIn(chart, series.secondaryAxis === true);
  return (c) => (isBack ? count - c : c + 1);
}

/**
 * The curves drawn through a chart's series (§21.2.2.211): none through those that stand on
 * each other, which Excel offers none.
 */
export function drawnTrends(chart: LaidChart): ReadonlyArray<DrawnTrend> {
  if (!isFlat(chart) || !chart.series.some((s) => s.trendlines)) return [];
  const piled = new Set(
    sharesItsPlot(chart) ? plotGroups(chart).flatMap((g) => (g.stacked ? g.members : [])) : [],
  );
  const unit = chart.dateAxis ? DAYS[dateScale(chart.dateAxis)?.base ?? 'days'] : 1;
  let nth = 0;
  return chart.series.flatMap((series, order) => {
    const { trendlines = [] } = series;
    const from = nth;
    nth += trendlines.length;
    if (trendlines.length === 0 || piled.has(order)) return [];
    const plots = pointPlots(chart, series);
    const xAt = curveXOf(chart, series);
    const points = series.values.flatMap((y, c) => {
      const x = plots(c) === 'value' ? xAt(c) : undefined;
      return x === undefined ? [] : [[x, y] as const];
    });
    // Along an axis from its start on, whichever way that runs.
    if (chart.type !== 'scatter') points.sort((a, b) => a[0] - b[0]);
    return trendlines.flatMap((line, i): ReadonlyArray<DrawnTrend> => {
      const { forward = 0, backward = 0 } = line;
      const trend = trendThrough(
        { ...line, forward: forward * unit, backward: backward * unit },
        points,
        chart.byLibreOffice,
      );
      return trend ? [{ order, nth: from + i, line, trend }] : [];
    });
  });
}

/** The most places an axis runs on past its categories for a curve. */
const MOST_PLACES_AHEAD = 4000;

/**
 * How many places past its last one an axis of categories has for the curves that run on so
 * far (§21.2.2.73): of half a place there is one already, unless the last stands on the
 * plot's edge. LibreOffice gives them none.
 */
export function placesAhead(chart: LaidChart): number {
  if (chart.type === 'scatter' || chart.byLibreOffice) return 0;
  const own = chart.crossBetween === 'midCat' ? 0 : 0.5;
  const reach = drawnTrends(chart).reduce(
    (most, { line }) => (line.kind === 'movingAvg' ? most : Math.max(most, line.forward ?? 0)),
    0,
  );
  return Math.min(Math.max(0, Math.ceil(reach - own - 1e-9)), MOST_PLACES_AHEAD);
}

/**
 * The error bars of one of a group's series along the values' axis (§21.2.2.55), in the
 * order of its points: from where a stack holds each, and as a share where it is one.
 */
export function errorSpansOf(
  chart: LaidChart,
  group: PlotGroup,
  order: number,
): ReadonlyArray<ErrorSpan> {
  const series = chart.series[order]!;
  const all = (series.errorBars ?? []).filter((bars) => bars.along !== 'x');
  if (all.length === 0 || !isFlat(chart)) return [];
  const nCats = catCount(chart);
  const wholes = wholesOf(chart, group, nCats);
  const base = group.stacked
    ? stoodSeries(chart, group, nCats).find((s) => s.order === order)?.base
    : undefined;
  return all.flatMap((bars) =>
    spansAlong(chart, series, bars, (c) => series.values[c] ?? 0).map((span): ErrorSpan => {
      const on = (v: number): number => (base?.[span.idx] ?? 0) + v / wholes[span.idx]!;
      return { ...span, from: on(span.from), middle: on(span.middle), to: on(span.to) };
    }),
  );
}

/** One set of error bars, at each point that plots, along the axis its `at` is measured on. */
export function spansAlong(
  chart: LaidChart,
  series: ChartSeries,
  bars: ChartErrorBars,
  at: (idx: number) => number,
): ReadonlyArray<ErrorSpan> {
  const plots = pointPlots(chart, series);
  const drawn = [...series.values.keys()].filter((c) => plots(c) === 'value');
  const spanOf = errorSpans(bars, drawn.map(at), chart.byLibreOffice);
  return drawn
    .map((idx) => ({ bars, idx, ...spanOf(idx, at(idx)) }))
    .filter(({ from, to }) => Number.isFinite(from) && Number.isFinite(to));
}
