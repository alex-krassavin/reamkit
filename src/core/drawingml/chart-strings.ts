// Every string a chart may draw, and the text style it is drawn in: what a face
// is fetched for and a font's subset keeps. A character left out of it comes
// out blank or as a box, with nothing on the page to say so.

import type {
  Chart,
  ChartLabelField,
  ChartTextStyle,
  ChartTextStyles,
} from '@/core/document-model';
import { dateScale } from '@/core/drawingml/chart-date-axis';
import {
  OTHER_SLICE,
  formatterOf,
  labelsAnything,
  legendSeriesName,
} from '@/core/drawingml/chart-geometry';
import { placesAhead } from '@/core/drawingml/chart-groups';
import { trendName } from '@/core/drawingml/chart-trends';

/** What General writes: 1E+09, -3.5E-07, 20%. */
const NUMERALS = '0123456789.,-+E%() ';

/** What the equation of a curve is written in beside numbers, in Office's words and LibreOffice's. */
const EQUATION_LETTERS = 'y = f(x) + − ^ e exp ln R² ⁰¹²³⁴⁵⁶ #N/A ';

/**
 * Numbers that bring out every word a number format writes of its own: each
 * month and weekday, both halves of the day, and a number of either sign.
 */
const FORMAT_SAMPLES: ReadonlyArray<number> = [
  0.25,
  0.75,
  0,
  -1234.5,
  1234.5,
  ...Array.from({ length: 12 }, (_, month) => 45306.75 + month * 30.4),
  ...Array.from({ length: 7 }, (_, day) => 45306.25 + day),
];

/** Every style a chart's text is set in: each of its parts', and its labels' own. */
export function chartTextStylesOf(chart: Chart): Array<ChartTextStyle> {
  const roles = Object.values(chart.text ?? {}) as Array<ChartTextStyle | undefined>;
  const styles = [
    ...roles,
    ...entryStylesOf(chart),
    ...labelStylesOf(chart),
    ...chart.series.flatMap((s) => (s.trendlines ?? []).map(({ label }) => label?.style)),
  ];
  return styles.filter((style) => style !== undefined);
}

/** What the entries of its legend set otherwise than the legend are set in. */
const entryStylesOf = (chart: Chart): Array<ChartTextStyle | undefined> =>
  (chart.legendEntries ?? []).map((entry) => entry.text);

/** What the labels set otherwise than the chart's are set in. */
const labelStylesOf = (chart: Chart): Array<ChartTextStyle | undefined> =>
  chart.series.flatMap((s) => [s.labelText, ...(s.pointLabelText ?? [])]);

/** The field a part of a typed label is, where it is one. */
const fieldOf = (
  part: string | { readonly field: ChartLabelField },
): ChartLabelField | undefined => (typeof part === 'string' ? undefined : part.field);

/** What an axis of dates may call its days, months or years: not its categories' names alone. */
function datesNamed(chart: Chart): Array<string> {
  const { dateAxis } = chart;
  const scale = dateAxis && dateScale(dateAxis, placesAhead(chart));
  const write = formatterOf(dateAxis?.numberFormat, dateAxis?.date1904);
  if (!scale || !write) return [];
  // Every step's: months from a Monday on are named by other weekdays than weeks are.
  const places = new Set(scale.steps.flatMap((step) => step.at));
  return Array.from(places, (place) => write(scale.serialAt(place)));
}

/**
 * Hand every string a chart may draw to `read`, with the style of the part of
 * the chart it is drawn in.
 *
 * @param chart The chart.
 * @param read  Called with each string and its style, `undefined` where the
 *              chart states none for that part.
 */
export function forEachChartText(
  chart: Chart,
  read: (text: string, style: ChartTextStyle | undefined) => void,
): void {
  // Which face a text is drawn in is all that is asked of its style here.
  const ofEachFace = (
    styles: ReadonlyArray<ChartTextStyle | undefined>,
  ): ReadonlyArray<ChartTextStyle | undefined> => [
    ...new Map(
      styles.map((style) => [
        [style?.family, style?.eastAsia, style?.eastAsianLang].join('|'),
        style,
      ]),
    ).values(),
  ];
  const several: { readonly [TRole in keyof ChartTextStyles]?: ReturnType<typeof ofEachFace> } = {
    dataLabels: ofEachFace([chart.text?.dataLabels, ...labelStylesOf(chart)]),
    legend: ofEachFace([
      chart.text?.legend,
      ...entryStylesOf(chart).filter((style) => style !== undefined),
    ]),
  };
  const say = (role: keyof ChartTextStyles, ...texts: ReadonlyArray<string | undefined>): void => {
    const styles = several[role] ?? [chart.text?.[role]];
    for (const text of texts) if (text) for (const style of styles) read(text, style);
  };
  const format = (role: keyof ChartTextStyles, code: string | undefined): void => {
    const made = formatterOf(code);
    if (code && made) say(role, code, ...FORMAT_SAMPLES.map(made));
  };
  const names = chart.series.map((series, i) => legendSeriesName(series, i));
  // A pie lists its categories in the legend and has no axis to print them on.
  const isPie = chart.type === 'pie';
  say('title', chart.title);
  if (!isPie) {
    // A name with no room for the whole of it is cut, and ends in "…".
    say('catAxis', ...chart.categories, ...datesNamed(chart), NUMERALS, '…');
    for (const level of chart.categoryGroups ?? []) {
      say('catAxis', ...level.map((group) => group.label));
    }
  }
  if (chart.surface ?? chart.bar3D ?? chart.layers3D) {
    say('seriesAxis', ...names);
    say('seriesAxisTitle', chart.seriesAxis?.title);
  }
  // The legend of a surface names the bands of its values.
  if (chart.surface && chart.hasLegend) format('legend', chart.numberFormat);
  // …and so does one whose points vary their colours, or their x values.
  const keysPoints = isPie || chart.series[0]?.varyColors === true;
  if (chart.hasLegend) say('legend', ...(keysPoints ? chart.categories : []), NUMERALS);
  if (chart.hasLegend && !isPie) say('legend', ...names);
  if (chart.hasLegend && keysPoints && chart.bubbles) format('legend', chart.xNumberFormat);
  // …and the curves through its series.
  for (const [i, { trendlines = [] }] of chart.series.entries()) {
    if (chart.hasLegend)
      for (const line of trendlines)
        say('legend', trendName(line, names[i]!), trendName(line, names[i]!, true));
    for (const { showsEquation, showsRSquared, label } of trendlines) {
      if (!showsEquation && !showsRSquared) continue;
      const made = formatterOf(label?.numberFormat);
      const numbers = made ? FORMAT_SAMPLES.map(made).join('') : '';
      read(EQUATION_LETTERS + NUMERALS + numbers + (label?.text ?? ''), label?.style);
    }
  }
  say('dataLabels', NUMERALS);
  const typed = chart.series.flatMap((series) => series.pointLabels ?? []);
  say('dataLabels', ...typed.map((label) => label.text));
  const fields = new Set(typed.flatMap((label) => label.parts ?? []).map(fieldOf));
  const switches = [
    chart.dataLabels,
    ...chart.series.flatMap((series) => [series.dataLabels, ...(series.pointDataLabels ?? [])]),
  ];
  for (const labels of switches) say('dataLabels', labels?.separator);
  if (fields.has('seriesName') || switches.some((labels) => labels?.showSerName)) {
    say('dataLabels', ...names);
  }
  if (fields.has('categoryName') || switches.some((labels) => labels?.showCatName)) {
    say('dataLabels', ...chart.categories, chart.ofPie && OTHER_SLICE);
  }
  say('valAxis', NUMERALS);
  say('secondaryValAxis', NUMERALS);
  say('catAxisTitle', chart.catAxisTitle);
  say('valAxisTitle', chart.valAxisTitle);
  say('secondaryValAxisTitle', chart.secondaryValAxisTitle);
  format('valAxis', chart.numberFormat);
  format('catAxis', chart.xNumberFormat);
  format('secondaryValAxis', chart.secondaryNumberFormat);
  // The table under the plot names every category and series, and writes every value.
  if (chart.dataTable) {
    say('dataTable', ...chart.categories, ...names, NUMERALS);
    for (const code of new Set([
      chart.numberFormat,
      chart.secondaryNumberFormat,
      ...chart.series.flatMap((series) => [
        series.numberFormat,
        ...(series.pointNumberFormats ?? []).map((point) => point.formatCode),
      ]),
    ]))
      format('dataTable', code);
  }
  // A label's number is in the labels' own format, or in that of its cell.
  const labelled = labelsAnything(chart) ? chart.series : [];
  const codes = labelled.flatMap((series) => [
    series.numberFormat,
    ...(series.pointNumberFormats ?? []).map((point) => point.formatCode),
  ]);
  const own = switches.map((labels) => labels?.numberFormat);
  for (const code of new Set([chart.numberFormat, ...own, ...codes])) format('dataLabels', code);
}
