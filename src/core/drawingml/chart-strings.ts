// Every string a chart may draw, and the text style it is drawn in: what a face
// is fetched for and a font's subset keeps. A character left out of it comes
// out blank or as a box, with nothing on the page to say so.

import type { Chart, ChartTextStyle, ChartTextStyles } from '@/core/document-model';
import { dateScale } from '@/core/drawingml/chart-date-axis';
import { formatterOf, legendSeriesName } from '@/core/drawingml/chart-geometry';

/** What General writes: 1E+09, -3.5E-07, 20%. */
const NUMERALS = '0123456789.,-+E%() ';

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

/** What an axis of dates may call its days, months or years: not its categories' names alone. */
function datesNamed(chart: Chart): Array<string> {
  const { dateAxis } = chart;
  const scale = dateAxis && dateScale(dateAxis);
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
  const say = (role: keyof ChartTextStyles, ...texts: ReadonlyArray<string | undefined>): void => {
    for (const text of texts) if (text) read(text, chart.text?.[role]);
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
    say('catAxis', ...chart.categories, ...datesNamed(chart), NUMERALS);
    for (const level of chart.categoryGroups ?? []) {
      say('catAxis', ...level.map((group) => group.label));
    }
  }
  if (chart.hasLegend) say('legend', ...(isPie ? chart.categories : names), NUMERALS);
  say('dataLabels', NUMERALS, chart.dataLabels?.separator);
  if (chart.dataLabels?.showSerName) say('dataLabels', ...names);
  if (chart.dataLabels?.showCatName) say('dataLabels', ...chart.categories);
  for (const series of chart.series) {
    say('dataLabels', ...(series.pointLabels ?? []).map((label) => label.text));
  }
  say('valAxis', NUMERALS);
  say('secondaryValAxis', NUMERALS);
  say('catAxisTitle', chart.catAxisTitle);
  say('valAxisTitle', chart.valAxisTitle);
  say('secondaryValAxisTitle', chart.secondaryValAxisTitle);
  format('valAxis', chart.numberFormat);
  format('catAxis', chart.xNumberFormat);
  format('secondaryValAxis', chart.secondaryNumberFormat);
  format('dataLabels', chart.numberFormat);
  format('dataLabels', chart.dataLabels?.numberFormat);
}
