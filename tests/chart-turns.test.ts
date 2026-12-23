// The colours a chart leaves automatic: whose turn a series takes (§21.2.2.84 `c:idx`),
// what comes after the sixth of them, and the chart styles that have one colour of their
// own (§21.2.2.202 `c:style`).

import { describe, expect, it } from 'vitest';

import type { Chart, ChartSeries } from '@/core/document-model';
import {
  AUTO_SYMBOLS,
  buildChartScene,
  drawnMarker,
  turnColor,
} from '@/core/drawingml/chart-geometry';
import { parseChart } from '@/core/drawingml/chart-parser';
import { chartSpaceXml } from '@/core/drawingml/chart-serializer';
import { defaultColorResolver } from '@/core/drawingml/colors';

const NS =
  'xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" ' +
  'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"';
const AXES =
  '<c:catAx><c:axId val="1"/><c:delete val="0"/><c:axPos val="b"/><c:crossAx val="2"/></c:catAx>' +
  '<c:valAx><c:axId val="2"/><c:delete val="0"/><c:axPos val="l"/><c:crossAx val="1"/></c:valAx>';
/** Columns, or lines with their marks: a series of one point or two for each `c:idx`. */
const chartOf = (turns: ReadonlyArray<number>, { style = '', kind = 'bar' } = {}): Chart => {
  const series = turns.map(
    (idx, i) =>
      `<c:ser><c:idx val="${idx}"/><c:order val="${i}"/>` +
      `<c:val><c:numLit><c:ptCount val="1"/><c:pt idx="0"><c:v>${i + 2}</c:v></c:pt></c:numLit></c:val></c:ser>`,
  );
  const head = kind === 'bar' ? '<c:barDir val="col"/><c:grouping val="clustered"/>' : '';
  const xml =
    `<c:chartSpace ${NS}>${style}<c:chart><c:plotArea><c:${kind}Chart>${head}${series.join('')}` +
    `${kind === 'line' ? '<c:marker val="1"/>' : ''}<c:axId val="1"/><c:axId val="2"/></c:${kind}Chart>` +
    `${AXES}</c:plotArea></c:chart></c:chartSpace>`;
  return parseChart(new TextEncoder().encode(xml), defaultColorResolver)!;
};
const pieOf = (values: ReadonlyArray<number>, more: Partial<Chart> = {}): Chart => ({
  type: 'pie',
  categories: values.map((_, i) => `P${i + 1}`),
  series: [{ values }],
  hasLegend: false,
  ...more,
});
const sceneOf = (chart: Chart) =>
  buildChartScene(chart, 400, 300, (text, sizePt) => text.length * sizePt * 0.5)!;
const barsOf = (chart: Chart) => sceneOf(chart).rects.flatMap((r) => r.fillHex ?? []);
const slicesOf = (chart: Chart) => sceneOf(chart).wedges.flatMap((w) => w.fillHex ?? []);
const ACCENTS = ['4472C4', 'ED7D31', 'A5A5A5', 'FFC000', '5B9BD5', '70AD47'];
const upTo = (n: number): ReadonlyArray<number> => Array.from({ length: n }, (_, i) => i);

describe('the colours of more series and slices than the theme has accents', () => {
  // Excel for Mac prints probe ch2's seven slices in these, a unit of rounding apart.
  const OFFICE = ['5B9BD5', 'ED7D31', 'A5A5A5', 'FFC000', '4472C4', '70AD47'];
  const SEVEN = ['5089BD', 'D36E2A', '929292', 'E3AA00', '3B65AE', '63993E', '98B9E0'];

  it('are the accents as they are up to five', () => {
    expect(barsOf(chartOf(upTo(5)))).toEqual(ACCENTS.slice(0, 5));
    expect(slicesOf(pieOf([6, 5, 4, 3, 2]))).toEqual(ACCENTS.slice(0, 5));
  });

  // Excel for Mac prints probe ch5's six columns and six slices in these, and ch15b's twelve
  // slices in the shades of three rounds and the plain accents after them.
  it('are the first of two rounds already where six fill one, and twelve the first two of three', () => {
    expect(barsOf({ ...chartOf(upTo(6)), seriesColorCycle: OFFICE })).toEqual(SEVEN.slice(0, 6));
    expect(slicesOf(pieOf([6, 5, 4, 3, 2, 1], { seriesColorCycle: OFFICE }))).toEqual(
      SEVEN.slice(0, 6),
    );
    expect(upTo(12).map((i) => turnColor(i, 12, OFFICE))).toEqual([
      ...['4A7FB0', 'C46627', '888888', 'D39E00', '375DA1', '5B8E39'],
      ...OFFICE,
    ]);
  });

  it('are the plain accents of six, and twelve in two rounds, for LibreOffice', () => {
    const chart = { ...chartOf(upTo(6)), seriesColorCycle: OFFICE };
    const scene = buildChartScene(chart, 400, 300, (text, sizePt) => text.length * sizePt * 0.5, {
      byLibreOffice: true,
    })!;
    expect(scene.rects.flatMap((r) => r.fillHex ?? [])).toEqual(OFFICE);
    expect(upTo(6).map((i) => turnColor(i, 12, OFFICE, true))).toEqual(SEVEN.slice(0, 6));
  });

  it('are darker in the first round and lighter in the second', () => {
    expect(upTo(7).map((i) => turnColor(i, 7, OFFICE))).toEqual(SEVEN);
    const seriesColorCycle = OFFICE;
    expect(barsOf({ ...chartOf(upTo(7)), seriesColorCycle })).toEqual(SEVEN);
    expect(slicesOf(pieOf([7, 6, 5, 4, 3, 2, 1], { seriesColorCycle }))).toEqual(SEVEN);
  });

  it('count the slice of the second plot of a pie of pie', () => {
    const chart = pieOf([40, 25, 15, 10, 6, 4], { ofPie: {}, seriesColorCycle: OFFICE });
    expect(new Set(slicesOf(chart))).toEqual(new Set(SEVEN));
  });

  it('stand in the middle round of three as the theme has them', () => {
    expect(turnColor(6, 13)).toBe('4472C4');
    expect(new Set(upTo(13).map((i) => turnColor(i, 13))).size).toBe(13);
  });

  it('leave alone what a series states', () => {
    const { series, ...chart } = chartOf(upTo(7));
    const [first, ...rest] = series as [ChartSeries, ...ReadonlyArray<ChartSeries>];
    expect(barsOf({ ...chart, series: [{ ...first, colorHex: '123456' }, ...rest] })[0]).toBe(
      '123456',
    );
  });
});

describe('the turn a series takes', () => {
  it('is the one its file numbers it with', () => {
    // 47813.xlsx: the first of three series was deleted, and the two left keep their red and green.
    expect(barsOf(chartOf([1, 2]))).toEqual(ACCENTS.slice(1, 3));
    expect(barsOf(chartOf([1, 0]))).toEqual([ACCENTS[1], ACCENTS[0]]);
    expect(chartOf([1, 2]).series.map((s) => s.turn)).toEqual([1, 2]);
    expect(chartOf([0, 1]).series.map((s) => s.turn)).toEqual([undefined, undefined]);
  });

  it('is of the markers too', () => {
    const symbolOf = (idx: number): string => {
      const chart = chartOf([idx], { kind: 'line' });
      return drawnMarker(chart, chart.series[0]!, 0, ACCENTS[0]!).symbol;
    };
    expect(upTo(3).map(symbolOf)).toEqual(AUTO_SYMBOLS.slice(0, 3));
    expect(symbolOf(9)).toBe(AUTO_SYMBOLS[0]);
  });

  it('is kept by a file written again', () => {
    const again = parseChart(
      new TextEncoder().encode(chartSpaceXml(chartOf([1, 2]))),
      defaultColorResolver,
    )!;
    expect(barsOf(again)).toEqual(ACCENTS.slice(1, 3));
  });
});

describe('the chart styles of one colour', () => {
  const styled = (style: number, series = 4): ReadonlyArray<string> =>
    barsOf(chartOf(upTo(series), { style: `<c:style val="${style}"/>` }));

  it('run through shades of their accent', () => {
    const cycle = [ACCENTS[1]!];
    const shades = upTo(4).map((i) => turnColor(i, 4, cycle));
    expect(new Set(shades).size).toBe(4);
    for (const style of [4, 12, 20, 28, 36, 44]) expect(styled(style)).toEqual(shades);
    // One series alone is in the accent itself.
    expect(styled(12, 1)).toEqual(cycle);
    expect(styled(3, 1)).toEqual([ACCENTS[0]]);
    expect(styled(8, 1)).toEqual([ACCENTS[5]]);
  });

  it('or through greys', () => {
    for (const style of [1, 9, 17, 25, 33]) {
      expect(styled(style)).toEqual(['5F5F5F', 'B3B3B3', '818181', '4D4D4D']);
    }
  });

  it('rule their columns in white from the ninth to the sixteenth', () => {
    const ruled = (style: number, kind = 'bar') =>
      chartOf([0], { style: `<c:style val="${style}"/>`, kind }).series[0]!.line;
    for (const style of [9, 10, 16]) {
      expect(ruled(style)).toEqual({ colorHex: 'FFFFFF', widthPt: 0.75 });
    }
    for (const style of [1, 2, 8, 17]) expect(ruled(style)).toBeUndefined();
    // A line's own look is another matter.
    expect(ruled(10, 'line')?.colorHex).toBeUndefined();
  });

  it('are left where the style has all the accents, or is none', () => {
    for (const style of [2, 10, 18, 26, 34, 42, 0, 49]) {
      expect(styled(style)).toEqual(ACCENTS.slice(0, 4));
    }
  });
});
