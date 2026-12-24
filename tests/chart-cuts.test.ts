// §21.2.2.157 — values past the ends their author gave an axis: what is drawn of them
// ends at the plot, as LibreOffice 26.8 draws our probe ch24. Not printed by Excel yet.

import { describe, expect, it } from 'vitest';

import type { Chart } from '@/core/document-model';
import type { ChartScene } from '@/core/drawingml/chart-geometry';
import { cutShape, cutToBox, heldOnAxis, straightened } from '@/core/drawingml/chart-cuts';
import { buildChartScene } from '@/core/drawingml/chart-geometry';

const width = (t: string, sizePt = 10): number => t.length * sizePt * 0.5;
const CATS = ['a', 'b', 'c', 'd', 'e'];
/** One value under the axis and two over it. */
const VALUES = [3, 5, 1, 8, 9];
const chartOf = (more: Partial<Chart>): Chart => ({
  type: 'bar',
  categories: CATS,
  series: [{ values: VALUES, colorHex: '70AD47' }],
  hasLegend: false,
  valAxisMin: 2,
  valAxisMax: 6,
  ...more,
});
const scene = (more: Partial<Chart>): ChartScene =>
  buildChartScene(chartOf(more), 250, 220, width)!;
/** The plot, from the outermost gridlines of a scene. */
const plotOf = ({ gridlines = [] }: ChartScene) => {
  const points = gridlines.flatMap((l) => l.points);
  const [xs, ys] = [points.map(([x]) => x), points.map(([, y]) => y)];
  return [Math.min(...xs), Math.min(...ys), Math.max(...xs), Math.max(...ys)] as const;
};
const highest = (points: ReadonlyArray<readonly [number, number]>): readonly [number, number] => [
  Math.min(...points.map(([, y]) => y)),
  Math.max(...points.map(([, y]) => y)),
];
const LABELS = { showVal: true } as const;
const words = (s: ChartScene): ReadonlyArray<string> => s.labels.map((l) => l.text);

describe('values past the ends of an axis', () => {
  it('are columns up to the plot’s head, and none where all of it is under the foot', () => {
    const s = scene({ dataLabels: LABELS });
    const [, foot, , head] = plotOf(s);
    const bars = s.rects.filter((r) => r.fillHex === '70AD47');
    expect(bars.map((r) => [r.y, r.y + r.h])).toEqual([
      [foot, expect.closeTo(foot + (head - foot) / 4, 6)],
      [foot, expect.closeTo(foot + ((head - foot) * 3) / 4, 6)],
      [foot, expect.closeTo(head, 6)],
      [foot, expect.closeTo(head, 6)],
    ]);
    const over = s.labels.filter((l) => ['8', '9'].includes(l.text));
    expect(over).toHaveLength(2);
    for (const { y } of over) expect(y - head).toBeCloseTo(over[0]!.y - head, 6);
    expect(over[0]!.y).toBeLessThan(head + 10);
    expect(words(s).filter((w) => w === '1')).toEqual([]);
  });

  it('are bars up to its side where they lie, and stacks up to its head', () => {
    const lying = scene({ barDir: 'bar' });
    const [left, , right] = plotOf(lying);
    for (const { x, w } of lying.rects.filter((r) => r.fillHex === '70AD47')) {
      expect(x).toBeCloseTo(left, 6);
      expect(x + w).toBeLessThanOrEqual(right + 1e-6);
    }
    const stacked = scene({
      grouping: 'stacked',
      series: [
        { values: VALUES, colorHex: '70AD47' },
        { values: [2, 2, 2, 2, 2], colorHex: 'FF0000' },
      ],
    });
    const [, foot, , head] = plotOf(stacked);
    const second = stacked.rects.filter((r) => r.fillHex === 'FF0000');
    // The last two begin over the plot.
    expect(second).toHaveLength(3);
    expect(second[1]!.y + second[1]!.h).toBeCloseTo(head, 6);
    expect(second[2]!.y).toBeCloseTo(foot, 6);
  });

  it('take a line to the plot’s edge, without their markers and labels', () => {
    for (const smooth of [{}, { smooth: true as const }]) {
      const s = scene({
        type: 'line',
        lineMarkers: true,
        dataLabels: LABELS,
        series: [{ values: VALUES, colorHex: '70AD47', ...smooth }],
      });
      const [, foot, , head] = plotOf(s);
      const line = s.polylines.filter((l) => l.strokeHex === '70AD47');
      expect(line).toHaveLength(2);
      const [low, high] = highest(line.flatMap((l) => l.points));
      expect(low).toBeCloseTo(foot, 6);
      expect(high).toBeCloseTo(head, 6);
      expect([...(s.marks ?? []), ...s.wedges]).toHaveLength(2);
      const said = s.labels.filter((l) => l.align === 'left').map((l) => l.text);
      expect(said).toEqual(['3', '5']);
    }
  });

  it('leave a curve alone that has none of them', () => {
    const s = scene({ type: 'line', series: [{ values: [2, 6, 2, 6, 2], smooth: true }] });
    expect(s.polylines.filter((l) => l.curves)).toHaveLength(1);
  });

  it('fill an area as far as the plot goes', () => {
    const s = scene({ type: 'area', dataLabels: LABELS });
    const [, foot, , head] = plotOf(s);
    const [low, high] = highest(s.polygons!.flatMap((p) => p.points));
    expect(low).toBeCloseTo(foot, 6);
    expect(high).toBeCloseTo(head, 6);
    expect(words(s).filter((w) => ['8', '9', '1'].includes(w))).toEqual([]);
  });

  it('end the bars and the lines between two series there', () => {
    const s = scene({
      type: 'line',
      series: [{ values: VALUES }, { values: [6, 7, 2, 5, 4] }],
      lineGroups: [
        {
          highLowLine: {},
          dropLine: {},
          upDownBars: { gapPercent: 150, up: { fillHex: 'FFFFFF' }, down: { fillHex: '404040' } },
        },
      ],
    });
    const [, foot, , head] = plotOf(s);
    const drawn = [
      ...s.over!.flatMap(({ rects }) => rects.flatMap((r) => [r.y, r.y + r.h])),
      ...s.polylines
        .filter((l) => l.strokeHex === '000000')
        .flatMap((l) => l.points.map(([, y]) => y)),
    ];
    expect(Math.min(...drawn)).toBeGreaterThanOrEqual(foot - 1e-6);
    expect(Math.max(...drawn)).toBeLessThanOrEqual(head + 1e-6);
  });

  it('take a scatter’s line to any side of the plot', () => {
    const s = scene({
      type: 'scatter',
      scatterStyle: 'lineMarker',
      xAxisMin: 2,
      xAxisMax: 4,
      series: [{ values: VALUES, xValues: [1.5, 2.5, 3, 3.5, 4.5], colorHex: '70AD47' }],
    });
    const line = s.polylines.filter((l) => l.strokeHex === '70AD47').flatMap((l) => l.points);
    const [left, foot, right, head] = plotOf(s);
    for (const [x, y] of line) {
      expect(x).toBeGreaterThanOrEqual(left - 1e-6);
      expect(x).toBeLessThanOrEqual(right + 1e-6);
      expect(y).toBeGreaterThanOrEqual(foot - 1e-6);
      expect(y).toBeLessThanOrEqual(head + 1e-6);
    }
    expect(line.length).toBeGreaterThan(2);
    expect([...(s.marks ?? []), ...s.wedges]).toHaveLength(1);
  });

  it('flatten an area in a 3-D box from where it reaches the end', () => {
    const at = (values: ReadonlyArray<number>) =>
      scene({
        type: 'area',
        series: [{ values }],
        layers3D: {
          rotX: 15,
          rotY: 20,
          depthPercent: 100,
          perspective: 0,
          gapDepth: 150,
        },
      }).polygons!.length;
    // Over the end between two values: a face more on each side of the peak.
    expect(at([3, 5, 9, 5, 3])).toBeGreaterThan(at([3, 5, 6, 5, 3]));
  });
});

describe('cutting', () => {
  const SQUARE = [0, 0, 10, 10] as const;

  it('keeps of a shape what the box holds', () => {
    expect(
      cutShape(
        [
          [2, -5],
          [8, -5],
          [8, 15],
          [2, 15],
        ],
        SQUARE,
      ),
    ).toHaveLength(4);
    expect(
      cutShape(
        [
          [2, 12],
          [8, 12],
          [5, 20],
        ],
        SQUARE,
      ),
    ).toEqual([]);
  });

  it('keeps of a stretch its direction, and one of no length on an end', () => {
    expect(heldOnAxis(4, 14, 10)).toEqual([4, 10]);
    expect(heldOnAxis(14, 4, 10)).toEqual([10, 4]);
    expect(heldOnAxis(0, -4, 10)).toBeUndefined();
    expect(heldOnAxis(10, 14, 10)).toBeUndefined();
    expect(heldOnAxis(0, 0, 10)).toEqual([0, 0]);
    expect(heldOnAxis(12, 12, 10)).toBeUndefined();
  });

  it('runs a curve through its points', () => {
    const points = [
      [0, 0],
      [4, 20],
      [8, 0],
    ] as const;
    const arms = [
      [points[0], points[1]],
      [points[1], points[2]],
    ] as const;
    const line = straightened(points, arms);
    expect(line).toHaveLength(49);
    expect(line[24]).toEqual([4, 20]);
    expect(cutToBox(line, SQUARE)).toHaveLength(2);
  });
});
