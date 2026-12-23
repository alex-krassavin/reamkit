// §21.2.2.104 — the plot in the box its author gave it, with its axes' labels (`outer`) or
// without (`inner`), and how finely its value axis is cut: as Excel for Mac prints our probe
// ch17, charts of 250 by 220 pt whose box runs from 50 to 200 across and from 33 to 165 down.

import { describe, expect, it } from 'vitest';

import type { Chart } from '@/core/document-model';
import { buildChartScene } from '@/core/drawingml/chart-geometry';

// A figure of Calibri is .507 of its size wide.
const measure = (text: string, sizePt = 10): number => text.length * sizePt * 0.507;
const BOX = { x: 0.2, y: 0.15, w: 0.6, h: 0.6 };
const TEN = { sizePt: 10 };
const chartOf = (over: Partial<Chart> = {}): Chart => ({
  type: 'bar',
  barDir: 'col',
  categories: ['a', 'b', 'c', 'd'],
  series: [{ name: 'S1', values: [3, 5, 4, 8] }],
  hasLegend: false,
  gridLine: { colorHex: '112233' },
  text: { valAxis: TEN, catAxis: TEN, valAxisTitle: TEN, catAxisTitle: TEN, dataTable: TEN },
  ...over,
});
const titles = { valAxisTitle: 'Up', catAxisTitle: 'Along' };
const gone = { valAxisDeleted: true, catAxisDeleted: true };

const sceneOf = (chart: Chart, h = 220, byLibreOffice = false) =>
  buildChartScene(chart, 250, h, measure, { byLibreOffice })!;
/** The plot's edges from the chart's top left, by its gridlines, and what each step is. */
const plotOf = (chart: Chart, h = 220, byLibreOffice = false) => {
  const { gridlines = [], labels } = sceneOf(chart, h, byLibreOffice);
  const points = gridlines.filter((g) => g.strokeHex === '112233').flatMap((g) => g.points);
  const [xs, ys] = [points.map(([x]) => x), points.map(([, y]) => h - y)];
  const at = (text: string) => {
    const found = labels.find((l) => l.text === text)!;
    return { x: found.x, y: h - found.y };
  };
  return {
    left: Math.min(...xs),
    right: Math.max(...xs),
    top: Math.min(...ys),
    foot: Math.max(...ys),
    lines: gridlines.length,
    at,
  };
};
const near = (got: number, printed: number, off = 0.3): void =>
  expect(Math.abs(got - printed), `${got} for ${printed}`).toBeLessThan(off);

describe('a plot sized with its labels', () => {
  it('fills the box with them', () => {
    const plot = plotOf(chartOf({ plotBox: { ...BOX, inner: false } }));
    near(plot.left, 70.92);
    near(plot.right, 200);
    near(plot.top, 39.1);
    near(plot.foot, 144.95);
  });

  it('fills it alone where both axes are deleted', () => {
    const plot = plotOf(chartOf({ plotBox: { ...BOX, inner: false }, ...gone }));
    near(plot.left, 50, 0.01);
    near(plot.right, 200, 0.01);
    near(plot.top, 33, 0.01);
    near(plot.foot, 165, 0.01);
  });

  it('keeps room for half of the last value under lying bars', () => {
    const plot = plotOf(chartOf({ barDir: 'bar', plotBox: { ...BOX, inner: false } }));
    near(plot.right, 188.93);
    near(plot.top, 33);
    near(plot.foot, 144.95);
  });

  it('of points keeps it too', () => {
    const xValues = [1, 2, 3, 4];
    const series = [{ name: 'S1', values: [3, 5, 4, 8], xValues }];
    const plot = plotOf(chartOf({ type: 'scatter', series, plotBox: { ...BOX, inner: false } }));
    near(plot.left, 70.92);
    near(plot.right, 191.47);
    near(plot.top, 39.1);
    near(plot.foot, 144.95);
  });

  it('leaves the titles of its axes outside, beside the labels', () => {
    const bare = plotOf(chartOf({ plotBox: { ...BOX, inner: false } }));
    const plot = plotOf(chartOf({ plotBox: { ...BOX, inner: false }, ...titles }));
    expect(plot.left).toBe(bare.left);
    expect(plot.foot).toBe(bare.foot);
    near(plot.at('Up').x, 46.29);
    near(plot.at('Along').y, 176.44, 0.5);
  });

  it('holds its table, which reaches to its foot', () => {
    const dataTable = { rowRules: true, columnRules: true, outline: true, keys: true };
    const plot = plotOf(chartOf({ plotBox: { ...BOX, inner: false }, dataTable }));
    near(plot.left, 85.65, 0.6);
    near(plot.right, 200);
    near(plot.foot, 134.04);
  });
});

describe('a plot sized without its labels', () => {
  it('has them outside, and the titles of its axes beside them', () => {
    const plot = plotOf(chartOf({ plotBox: { ...BOX, inner: true }, ...titles }));
    near(plot.left, 50, 0.01);
    near(plot.foot, 165, 0.01);
    near(plot.at('Up').x, 35.65 - 9.35 + 4.15, 0.5);
    near(plot.at('Along').y, 196.6, 0.5);
  });
});

describe('in LibreOffice', () => {
  // Its own render of ch17: labels from the box's left edge, a fiftieth of the chart, the title.
  it('the labels touch the box, and the titles stand outside too', () => {
    const chart = chartOf({ plotBox: { ...BOX, inner: false }, ...titles });
    const plot = plotOf(chart, 220, true);
    near(plot.right, 200, 0.01);
    near(plot.at('Up').x, 39.2);
    near(plot.at('Along').y, 180.5, 0.5);
  });
});

describe('the steps of a value axis that stands', () => {
  // 0 to 9 needs nine intervals of 13.43 pt for steps of one.
  const steps = (h: number, over: Partial<Chart> = {}): number => {
    const { lines } = plotOf(chartOf(over), h);
    return lines === 10 ? 1 : 2;
  };

  it.each([
    [165, 1],
    [150, 2],
    [135, 2],
  ])('are cut as if its axes had labels: %d pt high, both deleted', (h, step) => {
    expect(steps(h, gone)).toBe(step);
  });

  it('are so where one of them is deleted', () => {
    expect(steps(150, { valAxisDeleted: true })).toBe(2);
    expect(steps(150, { catAxisDeleted: true })).toBe(2);
  });

  it('are cut as if long names were one line', () => {
    const categories = ['Asia and Pacific', 'Latin America', 'Middle East', 'North Africa'];
    const chart = chartOf({ categories, plotBox: { ...BOX, inner: false } });
    const { at } = plotOf(chart);
    // Four intervals would fit where they turn: a step of 5.
    expect(at('2').y).toBeGreaterThan(at('4').y);
  });

  it('go by the plot itself where it was sized without labels', () => {
    expect(steps(220, { plotBox: { ...BOX, inner: true }, ...gone })).toBe(1);
    expect(steps(220, { plotBox: { ...BOX, inner: false }, ...gone })).toBe(2);
  });
});
