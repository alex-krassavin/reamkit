// What a chart holds that no page shows. A reader keeps the list on the chart
// itself (`Chart.undrawn`); here each entry becomes the loss a caller reports.

import type { Chart, ChartUndrawn } from '@/core/document-model';
import type { Loss } from '@/core/ir';
import { FEATURES } from '@/core/ir';

type Said = Pick<Loss, 'severity' | 'detail'>;

const SAID: Readonly<Record<ChartUndrawn, Said>> = {
  surfacePart: {
    severity: 'dropped',
    detail: 'the surface beside the other kinds of a chart is left out',
  },
  unlitSurface: {
    severity: 'degraded',
    detail: 'a 3-D surface chart is drawn in flat colours, without light and shade',
  },
  trendline: { severity: 'dropped', detail: 'the trend lines of a chart are left out' },
  errorBars: { severity: 'dropped', detail: 'the error bars of a chart are left out' },
  seriesLines: {
    severity: 'dropped',
    detail: 'the lines joining the series of a stacked chart are left out',
  },
  dropLines: { severity: 'dropped', detail: 'the drop lines of an area chart are left out' },
  dataTable: { severity: 'dropped', detail: 'the data table under a chart is left out' },
  shapes: {
    severity: 'dropped',
    detail: 'what is drawn over a chart besides shapes and pictures is left out',
  },
  pictureFill: {
    severity: 'dropped',
    detail: 'a picture that fills a part of a chart is left out',
  },
  evenTone: {
    severity: 'degraded',
    detail:
      'a pattern that fills a part of a chart, or a gradient along one of its lines or over a ' +
      'band of its surface, is drawn as one even colour',
  },
  stretchedPicture: {
    severity: 'degraded',
    detail:
      'a picture that fills a bar or a slice of a chart is stretched over its front, neither ' +
      'stacked nor put on the sides of a 3-D one',
  },
  flatBubbles: {
    severity: 'degraded',
    detail: 'the 3-D bubbles of a chart are drawn as flat discs',
  },
  oneColorLine: {
    severity: 'degraded',
    detail: 'a line whose points each have a colour of their own by their turn is drawn in one',
  },
  effects: {
    severity: 'dropped',
    detail:
      'an effect of a part of a chart is left out: a glow, a bevel or the like, or the shadow ' +
      'of its words, of an axis, of a 3-D part or of any part of an .xls chart',
  },
  flat: { severity: 'degraded', detail: 'a 3-D line or area chart is drawn flat' },
  barShape: {
    severity: 'degraded',
    detail: 'the cylinders, cones or pyramids of a 3-D bar chart are drawn as boxes',
  },
  labelKeys: {
    severity: 'dropped',
    detail: 'the keys of the legend beside the data labels of a chart are left out',
  },
  logScale: { severity: 'degraded', detail: 'a logarithmic axis of a chart is drawn linear' },
};

/**
 * The losses of drawing a chart: the parts of one that its reader found and
 * nothing draws, or draws otherwise.
 *
 * @param chart The chart.
 * @param where Where it stands, for the report (`slide 3`, `sheet "Q3"`).
 * @returns One loss for each; none for a chart that is drawn whole.
 */
export function chartLosses(chart: Chart, where?: string): ReadonlyArray<Loss> {
  return (chart.undrawn ?? []).map((undrawn) => ({
    ...SAID[undrawn],
    feature: FEATURES.charts,
    ...(where ? { where } : {}),
  }));
}

/**
 * The loss of a chart whose part holds none that can be read.
 *
 * @param where Where it stands, for the report.
 * @returns The loss.
 */
export function unreadChartLoss(where?: string): Loss {
  return {
    severity: 'dropped',
    feature: FEATURES.charts,
    detail: 'a chart is left out: its part holds no chart that can be read',
    ...(where ? { where } : {}),
  };
}
