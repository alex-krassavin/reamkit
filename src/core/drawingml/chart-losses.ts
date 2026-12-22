// What a chart holds that no page shows. A reader keeps the list on the chart
// itself (`Chart.undrawn`); here each entry becomes the loss a caller reports.

import type { Chart, ChartUndrawn } from '@/core/document-model';
import type { Loss } from '@/core/ir';
import { FEATURES } from '@/core/ir';

type Said = Pick<Loss, 'severity' | 'detail'>;

/** The kinds of chart nothing draws, as a reader of the report knows them. */
const KINDS = {
  surface: 'surface',
  bubble: 'bubble',
  ofPie: 'pie-of-pie or bar-of-pie',
} as const satisfies Partial<Record<ChartUndrawn, string>>;

const OTHERS: Readonly<Record<Exclude<ChartUndrawn, keyof typeof KINDS>, Said>> = {
  trendline: { severity: 'dropped', detail: 'the trend lines of a chart are left out' },
  errorBars: { severity: 'dropped', detail: 'the error bars of a chart are left out' },
  seriesLines: {
    severity: 'dropped',
    detail: 'the lines joining the series of a stacked chart are left out',
  },
  dropLines: { severity: 'dropped', detail: 'the drop lines of an area chart are left out' },
  dataTable: { severity: 'dropped', detail: 'the data table under a chart is left out' },
  shapes: { severity: 'dropped', detail: 'the shapes drawn over a chart are left out' },
  bubbleSizes: {
    severity: 'degraded',
    detail: 'a bubble chart is drawn as a scatter chart, its bubbles all of one size',
  },
  flat: { severity: 'degraded', detail: 'a 3-D line or area chart is drawn flat' },
  barShape: {
    severity: 'degraded',
    detail: 'the cylinders, cones or pyramids of a 3-D bar chart are drawn as boxes',
  },
  logScale: { severity: 'degraded', detail: 'a logarithmic axis of a chart is drawn linear' },
};

const isKind = (undrawn: ChartUndrawn): undrawn is keyof typeof KINDS => undrawn in KINDS;

/**
 * The losses of drawing a chart: a kind of chart, or a part of one, that its
 * reader found and nothing draws.
 *
 * @param chart The chart.
 * @param where Where it stands, for the report (`slide 3`, `sheet "Q3"`).
 * @returns One loss for each; none for a chart that is drawn whole.
 */
export function chartLosses(chart: Chart, where?: string): ReadonlyArray<Loss> {
  const said = (undrawn: ChartUndrawn): Said => {
    if (!isKind(undrawn)) return OTHERS[undrawn];
    const detail =
      chart.type === 'unknown'
        ? `a ${KINDS[undrawn]} chart is left out: its frame is empty`
        : `the ${KINDS[undrawn]} part of a chart is left out`;
    return { severity: 'dropped', detail };
  };
  return (chart.undrawn ?? []).map((undrawn) => ({
    ...said(undrawn),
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
