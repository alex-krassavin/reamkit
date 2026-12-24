/**
 * The groups of series a plot is made of (§21.2.2.145): which series stand together
 * over one pair of axes, where each of them stands and how far it reaches, and in what
 * order they are painted and listed.
 */
import type { Chart, ChartGroup, ChartSeries, ChartType } from '@/core/document-model';
import type { LaidChart } from '@/core/drawingml/chart-geometry';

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
  if (!group.stacked) {
    return extentOf(group.members.flatMap((s) => plottedValues(chart, chart.series[s]!)));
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
  const tops = extentOf(stoodSeries(chart, group, nCats).flatMap((s) => s.top));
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
