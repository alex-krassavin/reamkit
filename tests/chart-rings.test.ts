// §21.2.2.50 `c:doughnutChart` — a ring a series round the hole of §21.2.2.82 `c:holeSize`.
// The measures are of Excel for Mac 16.118's print of our probe ch7b.

import { describe, expect, it } from 'vitest';

import type { Chart, ChartSeries } from '@/core/document-model';
import { buildChartScene } from '@/core/drawingml/chart-geometry';
import { wedgeOutline } from '@/core/drawingml/chart-outlines';
import { parseChart } from '@/core/drawingml/chart-parser';

import { chartSpaceXml } from '@/core/drawingml/chart-serializer';
import { defaultColorResolver } from '@/core/drawingml/colors';

const NS = 'xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"';
const FALLING = [40, 30, 20, 10];
const RISING = [10, 20, 30, 40];
const measure = (t: string, sizePt = 10): number => t.length * sizePt * 0.5;
const read = (xml: string): Chart =>
  parseChart(new TextEncoder().encode(xml), defaultColorResolver)!;

const chartOf = (series: ReadonlyArray<ReadonlyArray<number>>, hole?: number): Chart => {
  const sers = series
    .map(
      (values, i) =>
        `<c:ser><c:idx val="${i}"/><c:order val="${i}"/><c:val><c:numLit><c:ptCount val="${values.length}"/>` +
        `${values.map((v, k) => `<c:pt idx="${k}"><c:v>${v}</c:v></c:pt>`).join('')}</c:numLit></c:val></c:ser>`,
    )
    .join('');
  const size = hole === undefined ? '' : `<c:holeSize val="${hole}"/>`;
  return read(
    `<c:chartSpace ${NS}><c:chart><c:plotArea><c:doughnutChart><c:varyColors val="1"/>${sers}${size}</c:doughnutChart></c:plotArea></c:chart></c:chartSpace>`,
  );
};
const wedgesOf = (chart: Chart, byLibreOffice = false) =>
  buildChartScene(chart, 200, 200, measure, { byLibreOffice })!.wedges;
/** The rims of each ring as shares of the whole, inside first. */
const ringsOf = (chart: Chart, byLibreOffice = false): ReadonlyArray<readonly [number, number]> => {
  const wedges = wedgesOf(chart, byLibreOffice);
  const most = Math.max(...wedges.map((w) => w.r));
  return wedges
    .filter((_, i) => i % 4 === 0)
    .map((w) => [(w.innerR ?? 0) / most, w.r / most] as const);
};
const expectRings = (
  got: ReadonlyArray<readonly [number, number]>,
  want: ReadonlyArray<readonly [number, number]>,
): void => {
  expect(got).toHaveLength(want.length);
  got.forEach(([a, b], i) => {
    expect(a).toBeCloseTo(want[i]![0], 6);
    expect(b).toBeCloseTo(want[i]![1], 6);
  });
};

describe('the rings of a doughnut', () => {
  it('gives each series a ring, the first inside, all as wide', () => {
    const chart = chartOf([FALLING, RISING], 50);
    expectRings(ringsOf(chart), [
      [0.5, 0.75],
      [0.75, 1],
    ]);
    // Each by its own values, in the colours of the categories.
    const wedges = wedgesOf(chart);
    const sharesOf = (from: number) =>
      wedges.slice(from, from + 4).map((w) => Math.round((-w.sweepRad / 2 / Math.PI) * 100));
    expect(sharesOf(0)).toEqual(FALLING);
    expect(sharesOf(4)).toEqual(RISING);
    expect(wedges[4]!.fillHex).toBe(wedges[0]!.fillHex);
    expect(new Set(wedges.map((w) => w.fillHex)).size).toBe(4);
  });

  // Excel and Word for Mac print a pie where nothing is stated: our probes ch13 and chw.
  it('makes the hole as large as it is stated, and none where nothing is', () => {
    expectRings(ringsOf(chartOf([FALLING], 75)), [[0.75, 1]]);
    expectRings(ringsOf(chartOf([FALLING, RISING], 10)), [
      [0.1, 0.55],
      [0.55, 1],
    ]);
    expectRings(ringsOf(chartOf([FALLING])), [[0, 1]]);
    expectRings(ringsOf(chartOf([FALLING, RISING])), [
      [0, 0.5],
      [0.5, 1],
    ]);
    // A chart made without a file says half.
    const { holePercent: _, ...made } = chartOf([FALLING]);
    expectRings(ringsOf(made), [[0.5, 1]]);
  });

  it('leaves the hole the width of a ring under LibreOffice', () => {
    expectRings(ringsOf(chartOf([FALLING, RISING], 10), true), [
      [1 / 3, 2 / 3],
      [2 / 3, 1],
    ]);
    expectRings(ringsOf(chartOf([FALLING], 75), true), [[0.5, 1]]);
    expectRings(ringsOf(chartOf([FALLING]), true), [[0.5, 1]]);
  });

  it('has no white disc over what lies behind it', () => {
    const wedges = wedgesOf(chartOf([FALLING], 50));
    expect(wedges).toHaveLength(4);
    // A slice runs along both rims and never through the middle; a whole ring is two rims.
    const [slice] = wedges;
    const ends = (w: Parameters<typeof wedgeOutline>[0]) =>
      wedgeOutline(w).segments.flatMap((s) =>
        'x' in s ? [Math.hypot(s.x - w.cx, s.y - w.cy)] : [],
      );
    for (const far of ends(slice!)) {
      expect(Math.min(Math.abs(far - slice!.r), Math.abs(far - slice!.innerR!))).toBeLessThan(1e-6);
    }
    const whole = wedgeOutline({ ...slice!, sweepRad: -2 * Math.PI }).segments;
    expect(whole.filter((s) => s.op === 'move')).toHaveLength(2);
    expect(whole.filter((s) => s.op === 'close')).toHaveLength(2);
  });

  it('sets each ring its own labels, in its middle', () => {
    const labelled = { ...chartOf([FALLING, RISING], 50), dataLabels: { showVal: true } };
    const labels = buildChartScene(labelled, 200, 200, measure)!.labels;
    const wedges = wedgesOf(labelled);
    const { cx, cy, r } = wedges[4]!;
    const farOf = (from: number) =>
      labels.slice(from, from + 4).map((l) => Math.hypot(l.x - cx, l.y - cy) / r);
    expect(labels.map((l) => l.text)).toEqual(['40', '30', '20', '10', '10', '20', '30', '40']);
    for (const far of farOf(0)) expect(Math.abs(far - 0.625)).toBeLessThan(0.05);
    for (const far of farOf(4)) expect(Math.abs(far - 0.875)).toBeLessThan(0.05);
  });

  // Excel for Mac's prints of our probes ch15b (ringsLabels) and ch23 (keysRing): 85.25
  // of 99 pt in a chart of 220, as a pie with labels.
  it('is as much smaller with labels as a pie is, though they stand in the rings', () => {
    const base = chartOf([FALLING, RISING], 50);
    const radius = (chart: Chart, plain = false): number =>
      Math.max(...buildChartScene(chart, 250, 220, measure, { byLibreOffice: plain })!.wedges.map((w) => w.r)); // prettier-ignore
    const labelled = { ...base, dataLabels: { showVal: true } };
    expect(radius(base)).toBeCloseTo(99, 6);
    expect(radius(labelled)).toBeCloseTo(85.25, 6);
    expect(radius(labelled, true)).toBeCloseTo(radius(base, true), 6);
    const placed = { ...labelled, plotBox: { x: 0, y: 0, w: 1, h: 1 } };
    expect(radius(placed)).toBeCloseTo(110, 6);
  });

  // …and of ch15b's ringOneMoved: 99 pt, the slice moved out over the chart's margin.
  it('is as large where one slice alone is moved out', () => {
    const base = chartOf([FALLING, RISING], 50);
    const [inner, outer] = base.series as [ChartSeries, ChartSeries];
    const one = { ...outer, pointExplosions: [{ idx: 1, percent: 25 }] };
    const wedges = wedgesOf({ ...base, series: [inner, one] });
    const { cx, cy, r } = wedgesOf(base)[4]!;
    expect(wedges[4]!.r).toBeCloseTo(r, 6);
    expect(Math.hypot(wedges[5]!.cx - cx, wedges[5]!.cy - cy)).toBeCloseTo(r / 4, 6);
    const plain = wedgesOf({ ...base, series: [inner, one] }, true);
    expect(plain[4]!.r).toBeCloseTo(wedgesOf(base, true)[4]!.r / 1.25, 6);
  });

  it('moves the outer ring’s slices out by their explosion, and shrinks to hold them', () => {
    const base = chartOf([FALLING, RISING], 50);
    const [inner, outer] = base.series as [ChartSeries, ChartSeries];
    const still = wedgesOf(base);
    const out = wedgesOf({ ...base, series: [inner, { ...outer, explosion: 25 }] });
    expect(out[4]!.r).toBeCloseTo(still[4]!.r / 1.25, 6);
    expect(Math.hypot(out[4]!.cx - out[0]!.cx, out[4]!.cy - out[0]!.cy)).toBeCloseTo(
      out[4]!.r / 4,
      6,
    );
    const kept = wedgesOf({ ...base, series: [{ ...inner, explosion: 25 }, outer] });
    expect(kept.map((w) => [w.cx, w.cy])).toEqual(still.map((w) => [w.cx, w.cy]));
  });

  it('is written back with its hole', () => {
    const again = (chart: Chart) => read(chartSpaceXml(chart));
    expect(again(chartOf([FALLING, RISING], 10)).holePercent).toBe(10);
    // What its file does not say its copy does not either; one made without a file says half.
    const unsaid = chartOf([FALLING]);
    expect(chartSpaceXml(unsaid)).not.toContain('c:holeSize');
    expect(again(unsaid).holePercent).toBe(0);
    const { holePercent: _, ...made } = unsaid;
    expect(chartSpaceXml(made)).toContain('<c:holeSize val="50"/>');
    expect(chartOf([FALLING], 95).holePercent).toBe(90);
  });
});
