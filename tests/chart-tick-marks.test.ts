// The marks and minor gridlines of a chart's axes (§21.2.2.101, §21.2.2.110,
// §21.2.2.109, §21.2.2.112): where they stand, how long they are and in what
// line, as Excel for Mac prints our probes x9s, x9t and x9u, 325 x 195 points
// a chart.

import { describe, expect, it } from 'vitest';

import type { Chart, ChartAxisMarks } from '@/core/document-model';
import type { ChartPolyline } from '@/core/drawingml/chart-geometry';
import { buildChartScene } from '@/core/drawingml/chart-geometry';
import { chartSpaceXml } from '@/core/drawingml/chart-serializer';
import { defaultColorResolver } from '@/core/drawingml/colors';
import { parseChart } from '@/core/drawingml/chart-parser';

const width = (t: string, sizePt = 10): number => t.length * sizePt * 0.5;
const VALUES = [30, 45, 60, 90, 20, 70, 50, 40];
const chartOf = (more: Partial<Chart> = {}): Chart => ({
  type: 'bar',
  categories: [...'abcdefgh'],
  series: [{ name: 'S', values: VALUES }],
  hasLegend: false,
  text: { catAxis: { sizePt: 10 }, valAxis: { sizePt: 10 } },
  catAxisLine: { colorHex: '0000FF', widthPt: 1 },
  valAxisLine: { colorHex: 'FF0000', widthPt: 1 },
  gridLine: { colorHex: '00FF00', widthPt: 1 },
  ...more,
});
const OUT: ChartAxisMarks = { major: 'out', minor: 'out' };
const sceneOf = (chart: Chart) => buildChartScene(chart, 325, 195, width)!;

/** The strokes of one colour: the axis' own line, and its marks from their first end to their last. */
const strokes = (chart: Chart, hex: string) => {
  const all = sceneOf(chart).polylines.filter((p) => p.strokeHex === hex);
  const reach = (p: ChartPolyline): number =>
    Math.hypot(p.points[1]![0] - p.points[0]![0], p.points[1]![1] - p.points[0]![1]);
  return { line: all.find((p) => reach(p) > 20)!, marks: all.filter((p) => reach(p) <= 20) };
};
/** How far each mark reaches past its axis on the side of the labels, and on the other. */
const sides = (chart: Chart, hex: string, along: 0 | 1): Array<string> => {
  const { line, marks } = strokes(chart, hex);
  const across = along === 0 ? 1 : 0;
  const at = line.points[0]![across];
  const reaches = marks.map((m) => {
    const ends = m.points.map((p) => p[across]);
    return `${(at - Math.min(...ends)).toFixed(3)}/${(Math.max(...ends) - at).toFixed(3)}`;
  });
  return [...new Set(reaches)].sort();
};
/** Where the marks of one length stand along their axis, as shares of it. */
const shares = (chart: Chart, hex: string, along: 0 | 1, long: boolean): Array<number> => {
  const { line, marks } = strokes(chart, hex);
  const across = along === 0 ? 1 : 0;
  const ends = line.points.map((p) => p[along]);
  const from = Math.min(...ends);
  const span = Math.max(...ends) - from;
  return marks
    .filter((m) => Math.abs(m.points[1]![across] - m.points[0]![across]) > 3 === long)
    .map((m) => (m.points[0]![along] - from) / span)
    .sort((a, b) => a - b);
};
const close = (got: ReadonlyArray<number>, want: ReadonlyArray<number>): void => {
  expect(got).toHaveLength(want.length);
  got.forEach((x, i) => expect(x).toBeCloseTo(want[i]!, 3));
};
/** 0, 1 / n … 1. */
const cuts = (n: number): Array<number> => Array.from({ length: n + 1 }, (_, i) => i / n);

describe('the tick marks of a chart', () => {
  it('stand at the units of the value axis, and at five to a unit', () => {
    const chart = chartOf({ valAxisMarks: OUT });
    // 0 to 100 by 10.
    close(shares(chart, 'FF0000', 1, true), cuts(10));
    close(shares(chart, 'FF0000', 1, false), cuts(50));
    close(
      shares(chartOf({ valAxisMarks: { ...OUT, minorUnit: 5 } }), 'FF0000', 1, false),
      cuts(20),
    );
  });

  it('stand between the categories, a minor one in the middle of each', () => {
    const chart = chartOf({ catAxisMarks: OUT });
    close(shares(chart, '0000FF', 0, true), cuts(8));
    close(
      shares(chart, '0000FF', 0, false),
      [...cuts(8).map((x) => x + 1 / 16), 1].filter((x) => x <= 1),
    );
    // Every third boundary, and the end of the plot.
    const thirds = chartOf({ catAxisMarks: { ...OUT, markSkip: 3 } });
    close(shares(thirds, '0000FF', 0, true), [0, 3 / 8, 6 / 8, 1]);
    close(shares(thirds, '0000FF', 0, false), [1.5 / 8, 4.5 / 8, 7.5 / 8, 1]);
  });

  it('stand at the categories where the axis is crossed there', () => {
    const chart = chartOf({ type: 'line', crossBetween: 'midCat', catAxisMarks: OUT });
    close(shares(chart, '0000FF', 0, true), cuts(7));
    expect(shares(chart, '0000FF', 0, false).slice(0, 7)).toEqual(
      cuts(7)
        .slice(0, 7)
        .map((x) => expect.closeTo(x + 1 / 14, 3)),
    );
  });

  it('are 0.3175 of the labels’ size long, the minor ones three quarters of that', () => {
    const of = (sizePt: number, marks: ChartAxisMarks) =>
      chartOf({ valAxisMarks: marks, text: { catAxis: { sizePt }, valAxis: { sizePt } } });
    expect(sides(of(10, OUT), 'FF0000', 1)).toEqual(['2.381/0.000', '3.175/0.000']);
    expect(sides(of(24, { major: 'out' }), 'FF0000', 1)).toEqual(['7.620/0.000']);
    expect(sides(of(10, { major: 'in' }), 'FF0000', 1)).toEqual(['0.000/3.175']);
    expect(sides(of(10, { major: 'cross' }), 'FF0000', 1)).toEqual(['3.175/3.175']);
    expect(sides(chartOf({ catAxisMarks: { major: 'out' } }), '0000FF', 0)).toEqual([
      '3.175/0.000',
    ]);
  });

  it('are drawn in the line of their axis, and not where it has none', () => {
    const line = { colorHex: 'FF0000', widthPt: 3, dash: 'dash' as const };
    const { marks } = strokes(chartOf({ valAxisLine: line, valAxisMarks: OUT }), 'FF0000');
    expect(marks).toHaveLength(62);
    for (const m of marks) expect(m).toMatchObject({ widthPt: 3, strokeDash: 'dash' });
    const bare = chartOf({ valAxisLine: { none: true }, valAxisMarks: OUT });
    expect(sceneOf(bare).polylines.length).toBe(
      sceneOf(chartOf({ valAxisLine: { none: true } })).polylines.length,
    );
  });

  it('stay on their axis, at zero, wherever its labels are', () => {
    const chart = chartOf({
      series: [{ name: 'S', values: [-20, 30, -10, 40, 25, -15, 35, 10] }],
      catAxisMarks: { major: 'out' },
      catTickLabelPos: 'low',
    });
    const { line, marks } = strokes(chart, '0000FF');
    const names = sceneOf(chart).labels.find((l) => l.text === 'a')!;
    expect(line.points[0]![1] - names.y).toBeGreaterThan(40);
    expect(marks).toHaveLength(9);
    for (const m of marks)
      expect(Math.max(...m.points.map((p) => p[1]))).toBeCloseTo(line.points[0]![1], 5);
  });

  it('point out of the plot, though the labels stand at its other end', () => {
    // `names14` of our probe ch23, and `names14back`; the value axes by the second axis of its
    // `secondLow`.
    const OUTSIDE = ['3.175/0.000'];
    const marked: Partial<Chart> = {
      catAxisMarks: { major: 'out' },
      valAxisMarks: { major: 'out' },
      catTickLabelPos: 'high',
      valTickLabelPos: 'high',
    };
    expect(sides(chartOf(marked), '0000FF', 0)).toEqual(OUTSIDE);
    expect(sides(chartOf(marked), 'FF0000', 1)).toEqual(OUTSIDE);
    expect(sides(chartOf({ ...marked, catAxisReversed: true }), '0000FF', 0)).toEqual(OUTSIDE);
    expect(sides(chartOf({ ...marked, barDir: 'bar' }), '0000FF', 1)).toEqual(OUTSIDE);
    // An axis at the head of the plot has them over it, wherever its names are.
    const head = chartOf({ ...marked, catAxisCrosses: 'max', catTickLabelPos: 'low' });
    expect(sides(head, '0000FF', 0)).toEqual(['0.000/3.175']);
    const scatter = chartOf({
      ...marked,
      type: 'scatter',
      categories: [],
      series: [{ name: 'S', values: VALUES, xValues: [1, 3, 4, 6, 7, 9, 10, 12] }],
    });
    expect(sides(scatter, '0000FF', 0)).toEqual(OUTSIDE);
    expect(sides(scatter, 'FF0000', 1)).toEqual(OUTSIDE);
  });

  it('lie along the other side of a chart of lying bars', () => {
    const chart = chartOf({ barDir: 'bar', catAxisMarks: { major: 'out' }, valAxisMarks: OUT });
    close(shares(chart, '0000FF', 1, true), cuts(8));
    expect(sides(chart, '0000FF', 1)).toEqual(['3.175/0.000']);
    expect(sides(chart, 'FF0000', 0)).toEqual(['2.381/0.000', '3.175/0.000']);
  });

  it('stand on both axes of a scatter', () => {
    const chart = chartOf({
      type: 'scatter',
      categories: [],
      series: [{ name: 'S', values: VALUES, xValues: [1, 3, 4, 6, 7, 9, 10, 12] }],
      catAxisMarks: OUT,
      valAxisMarks: OUT,
    });
    // 0 to 14 by 2.
    close(shares(chart, '0000FF', 0, true), cuts(7));
    close(shares(chart, '0000FF', 0, false), cuts(35));
    close(shares(chart, 'FF0000', 1, false), cuts(50));
  });

  it('stand at each date named, and halfway between two of one unit', () => {
    // Our probe x9u's ninth chart: 1 January, February, March and April 2024.
    const dated = (step: number) =>
      chartOf({
        type: 'line',
        categories: ['a', 'b', 'c', 'd'],
        series: [{ name: 'S', values: [1, 2, 3, 4] }],
        dateAxis: {
          serials: [45292, 45323, 45352, 45383],
          baseUnit: 'months',
          majorUnit: { count: step, unit: 'months' },
          numberFormat: 'yyyy',
        },
        catAxisMarks: OUT,
      });
    close(shares(dated(1), '0000FF', 0, true), cuts(4));
    close(shares(dated(1), '0000FF', 0, false), [1 / 8, 3 / 8, 5 / 8, 7 / 8, 1]);
    // Further apart, at each unit: ours, not measured.
    close(shares(dated(2), '0000FF', 0, true), cuts(2));
    close(shares(dated(2), '0000FF', 0, false), cuts(4));
  });

  it('stand at the end of the plot over one category alone', () => {
    const chart = chartOf({
      type: 'line',
      categories: ['a'],
      series: [{ name: 'S', values: [3] }],
      crossBetween: 'midCat',
      catAxisMarks: { major: 'out' },
    });
    close(shares(chart, '0000FF', 0, true), [0, 1]);
  });
});

describe('the minor gridlines of a chart', () => {
  const rules = (chart: Chart, hex: string): Array<number> =>
    (sceneOf(chart).gridlines ?? []).filter((g) => g.strokeHex === hex).map((g) => g.points[0]![1]);
  const minorGridLine = { colorHex: 'BCBCBC', widthPt: 0.75 };

  it('are ruled between the major ones, and not under them', () => {
    const chart = chartOf({ valAxisMarks: { minorGridLine } });
    const major = rules(chart, '00FF00');
    const minor = rules(chart, 'BCBCBC');
    expect(minor).toHaveLength(40);
    for (const y of major) expect(minor.every((m) => Math.abs(m - y) > 1)).toBe(true);
  });

  it('rule the middle of each category on its axis', () => {
    const chart = chartOf({ catAxisMarks: { minorGridLine } });
    const xs = sceneOf(chart)
      .gridlines!.filter((g) => g.strokeHex === 'BCBCBC')
      .map((g) => g.points[0]![0]);
    const [from, to] = strokes(chart, '0000FF').line.points.map((p) => p[0]) as [number, number];
    close(
      xs.map((x) => (x - from) / (to - from)),
      cuts(8)
        .slice(0, 8)
        .map((x) => x + 1 / 16),
    );
  });
});

const NS =
  'xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"';
const pts = VALUES.map((v, i) => `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`).join('');
const barXml = (cat: string, val: string, dir = 'col'): string =>
  `<c:chartSpace ${NS}><c:chart><c:plotArea><c:barChart><c:barDir val="${dir}"/><c:ser><c:idx val="0"/>` +
  `<c:val><c:numLit><c:ptCount val="8"/>${pts}</c:numLit></c:val></c:ser><c:axId val="1"/><c:axId val="2"/></c:barChart>` +
  `<c:catAx><c:axId val="1"/><c:delete val="0"/>${cat}<c:crossAx val="2"/></c:catAx><c:valAx><c:axId val="2"/>${val.includes('c:delete') ? '' : '<c:delete val="0"/>'}${val}<c:crossAx val="1"/></c:valAx>` +
  '</c:plotArea></c:chart></c:chartSpace>';
const read = (xml: string, rules?: Parameters<typeof parseChart>[4]): Chart =>
  parseChart(new TextEncoder().encode(xml), defaultColorResolver, undefined, undefined, rules)!;
const NONE = '<c:majorTickMark val="none"/><c:minorTickMark val="none"/>';
const BLUE =
  '<c:spPr><a:ln w="12700"><a:solidFill><a:srgbClr val="0000FF"/></a:solidFill></a:ln></c:spPr>';

describe('the marks of an axis, read and written', () => {
  it('reads what each axis states, and marks across it where it states none', () => {
    const chart = read(
      barXml(
        '<c:majorTickMark val="out"/><c:minorTickMark val="none"/><c:tickMarkSkip val="2"/>',
        `<c:minorGridlines>${BLUE}</c:minorGridlines><c:minorTickMark val="in"/><c:tickLblPos val="high"/><c:minorUnit val="4"/>`,
      ),
    );
    expect(chart.catAxisMarks).toEqual({ major: 'out', markSkip: 2 });
    expect(chart.valAxisMarks).toEqual({
      major: 'cross',
      minor: 'in',
      minorUnit: 4,
      minorGridLine: { colorHex: '0000FF', widthPt: 1 },
    });
    expect(chart.valTickLabelPos).toBe('high');
    expect(read(barXml(NONE, NONE)).valAxisMarks).toBeUndefined();
    const gone = '<c:delete val="1"/>';
    expect(read(barXml(NONE, gone)).valAxisMarks).toBeUndefined();
    // Its gridlines stay, as the major ones of a deleted axis do.
    expect(
      read(barXml(NONE, `${gone}<c:minorGridlines>${BLUE}</c:minorGridlines>`)).valAxisMarks,
    ).toEqual({
      minorGridLine: { colorHex: '0000FF', widthPt: 1 },
    });
  });

  it('gives automatic minor gridlines a grey lighter than the major ones’', () => {
    const grid = barXml(NONE, `<c:minorGridlines/>${NONE}`);
    const minor = (rules: Parameters<typeof parseChart>[4]) =>
      read(grid, { themeLineWidths: [0.5, 1, 1.5], ...rules }).valAxisMarks?.minorGridLine;
    expect(minor({})).toEqual({ colorHex: 'BCBCBC', widthPt: 0.5 });
    expect(minor({ autoRuleGrey: '868686' })).toEqual({ colorHex: 'B7B7B7', widthPt: 0.5 });
  });

  it('rules none in a colour of no opacity', () => {
    const line = (alpha: number) =>
      '<c:minorGridlines><c:spPr><a:ln w="12700"><a:solidFill><a:srgbClr val="0000FF">' +
      `<a:alpha val="${alpha}"/></a:srgbClr></a:solidFill></a:ln></c:spPr></c:minorGridlines>`;
    expect(read(barXml(NONE, line(0) + NONE)).valAxisMarks).toBeUndefined();
    expect(read(barXml(NONE, line(100000) + NONE)).valAxisMarks?.minorGridLine).toEqual({
      colorHex: '0000FF',
      widthPt: 1,
    });
  });

  it('keeps the line of the category axis its own where the bars lie', () => {
    const chart = read(barXml(`${NONE}${BLUE}`, NONE, 'bar'));
    expect(chart.catAxisLine).toEqual({ colorHex: '0000FF', widthPt: 1 });
    const { line } = strokes({ ...chart, text: chartOf().text! }, '0000FF');
    expect(line.points[0]![0]).toBeCloseTo(line.points[1]![0], 5);
  });

  it.each(['bar', 'line', 'scatter'] as const)('writes a %s’s as they were read', (type) => {
    const chart = chartOf({
      type,
      ...(type === 'scatter'
        ? { categories: [], series: [{ name: 'S', values: [1, 2], xValues: [3, 4] }] }
        : {}),
      catAxisMarks: {
        major: 'cross',
        ...(type === 'scatter' ? { minorUnit: 2 } : { markSkip: 2 }),
      },
      valAxisMarks: {
        major: 'in',
        minor: 'out',
        minorUnit: 4,
        minorGridLine: { colorHex: 'BCBCBC', widthPt: 0.5 },
      },
      valTickLabelPos: 'low',
    });
    const back = read(chartSpaceXml(chart));
    expect(back.catAxisMarks).toEqual(chart.catAxisMarks);
    expect(back.valAxisMarks).toEqual(chart.valAxisMarks);
    expect(back.valTickLabelPos).toBe('low');
    expect([back.catAxisLine, back.valAxisLine]).toEqual([chart.catAxisLine, chart.valAxisLine]);
    // None is stated, as an axis that says nothing has them across it.
    expect(read(chartSpaceXml(chartOf({ type }))).valAxisMarks).toBeUndefined();
  });
});
