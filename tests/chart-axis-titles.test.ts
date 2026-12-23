// Where an axis' title stands and what room it takes, as Excel and Word for Mac print our
// probes ch10a and ch11 (250 by 220 pt) and chw (220 by 150).

import { describe, expect, it } from 'vitest';

import type { Chart, ChartTextStyle } from '@/core/document-model';
import { buildChartScene } from '@/core/drawingml/chart-geometry';

// A figure of Calibri is .507 of its size wide.
const measure = (text: string, sizePt = 10): number => text.length * sizePt * 0.507;
const LABELS = { valAxis: { sizePt: 10 }, catAxis: { sizePt: 10 } };
const chartOf = ({ text, ...over }: Partial<Chart> = {}): Chart => ({
  type: 'bar',
  barDir: 'col',
  categories: ['a', 'b', 'c', 'd'],
  series: [{ name: 'S', values: [3, 5, 4, 8] }],
  hasLegend: false,
  text: { ...LABELS, secondaryValAxis: { sizePt: 10 }, ...text },
  ...over,
});
const face = (family: string, sizePt: number): ChartTextStyle => ({ family, sizePt });
const sceneOf = (chart: Chart, w = 250, h = 220, byLibreOffice = false) =>
  buildChartScene(chart, w, h, measure, { byLibreOffice })!;
/** The plot, by the rule of the axis that stands. */
const plotOf = ({ polylines }: ReturnType<typeof sceneOf>) => {
  const rules = polylines.flatMap(({ points: [a, b] }) =>
    a && b && a[0] === b[0] && Math.abs(a[1] - b[1]) > 50 ? [[a, b] as const] : [],
  );
  const [[a, b]] = rules.sort(([p], [q]) => p[0] - q[0]) as [(typeof rules)[number]];
  return { left: a[0], foot: Math.min(a[1], b[1]), top: Math.max(a[1], b[1]) };
};
const at = (scene: ReturnType<typeof sceneOf>, text: string) =>
  scene.labels.find((l) => l.text === text)!;

describe("an axis' title", () => {
  // Arial at 18 beside labels of 10 pt: the plot is 55.6 pt from the left and 54.75 from the foot.
  it('begins 11 pt from the edge, and the labels stand behind it', () => {
    const text = { valAxisTitle: face('Arial', 18), catAxisTitle: face('Arial', 18) };
    const chart = chartOf({ valAxisTitle: 'Up', catAxisTitle: 'Along', text });
    const scene = sceneOf(chart, 220, 150);
    const plot = plotOf(scene);
    expect(plot.left).toBeCloseTo(55.6, 0);
    expect(plot.foot).toBeCloseTo(54.75, 0);
    expect(at(scene, 'Up').x).toBeCloseTo(29.3, 0);
    expect(at(scene, 'Along').y).toBeCloseTo(16.35, 0);
    // Each in the middle of its axis.
    expect(at(scene, 'Up').y).toBeCloseTo((plot.top + plot.foot) / 2, 1);
  });

  it.each([
    ['Calibri', 10, 42.05],
    ['Arial', 14, 45.9],
    ['Arial', 18, 50.5],
  ])('takes the line of its face with the gap over it: %s at %d', (family, sizePt, left) => {
    // Excel's plots of ch11 and ch10a, the latter less 7.6 for its wider labels.
    const text = { valAxisTitle: face(family, sizePt) };
    const plot = plotOf(sceneOf(chartOf({ valAxisTitle: 'Value', text })));
    expect(Math.abs(plot.left - left)).toBeLessThan(0.2);
  });

  it('stands level in a box 3 pt longer than itself at each end', () => {
    const text = { valAxisTitle: face('Arial', 14) };
    const placements = { valAxisTitle: { rotationDeg: 0 } };
    const scene = sceneOf(chartOf({ valAxisTitle: 'Value', text, placements }));
    const width = measure('Value', 14);
    const title = at(scene, 'Value');
    expect(title.x - width / 2).toBeCloseTo(11 + 3, 1);
    expect(plotOf(scene).left).toBeCloseTo(11 + width + 6 + 1.5 + measure('8') + 9.3, 0);
    // Its line in the middle of the axis: 108.04 of 220 from the top, its middle at 103.02.
    const plot = plotOf(scene);
    expect((plot.top + plot.foot) / 2 - title.y).toBeCloseTo(5.02, 0);
  });

  it('of the second value axis takes as much on the right', () => {
    const series = [
      { name: 'S', values: [3, 5, 4, 8] },
      { name: 'T', values: [30, 50, 40, 80], secondaryAxis: true, type: 'line' as const },
    ];
    const text = { secondaryValAxisTitle: face('Calibri', 10) };
    const bare = chartOf({ series, text });
    const right = (chart: Chart): number =>
      Math.max(...sceneOf(chart).polylines.flatMap((l) => l.points.map(([x]) => x)));
    // 11 and 16.7 of the title for the 6.5 that labels keep alone.
    const taken = right(bare) - right({ ...bare, secondaryValAxisTitle: 'Other' });
    expect(taken).toBeCloseTo(11 + 16.7 - 6.5, 0);
    // It reads upwards too: what is over its line is towards the plot.
    const title = at(sceneOf({ ...bare, secondaryValAxisTitle: 'Other' }), 'Other');
    expect(250 - title.x).toBeCloseTo(11 + 1.5 + 2.5, 0);
  });

  it('is where it was for LibreOffice', () => {
    const text = { valAxisTitle: face('Arial', 18), catAxisTitle: face('Arial', 18) };
    const chart = chartOf({ valAxisTitle: 'Up', catAxisTitle: 'Along', text });
    const scene = sceneOf(chart, 220, 150, true);
    expect(at(scene, 'Up').x).toBeCloseTo(4 + 18 * 0.9, 3);
    expect(at(scene, 'Along').y).toBeCloseTo(2, 3);
  });
});
