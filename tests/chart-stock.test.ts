// Stock charts, and what the series of one group draw together: high-low lines
// (§21.2.2.80) and up and down bars (§21.2.2.218), as the standard words them; drop
// lines (§21.2.2.53) and a stack's series lines (§21.2.2.176), as Excel for Mac
// prints them (our probe ch7b).

import { describe, expect, it } from 'vitest';

import { chartFaults } from './fixtures/chart-schema';
import type { Chart, ChartLineGroup } from '@/core/document-model';
import type { ChartRect, ChartScene } from '@/core/drawingml/chart-geometry';
import { buildChartScene } from '@/core/drawingml/chart-geometry';
import { chartSpaceXml } from '@/core/drawingml/chart-serializer';
import { defaultColorResolver } from '@/core/drawingml/colors';
import { parseChart } from '@/core/drawingml/chart-parser';

const width = (t: string, sizePt = 10): number => t.length * sizePt * 0.5;
const NS =
  'xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" ' +
  'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"';
const read = (xml: string): Chart =>
  parseChart(new TextEncoder().encode(xml), defaultColorResolver)!;

const DAYS = { Open: [30, 45, 40], High: [55, 57, 57], Low: [11, 22, 13], Close: [42, 28, 40] };
const ser = (name: keyof typeof DAYS, k: number): string => {
  const points = (values: ReadonlyArray<string | number>): string =>
    `<c:ptCount val="3"/>${values.map((v, i) => `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`).join('')}`;
  return (
    `<c:ser><c:idx val="${k}"/><c:order val="${k}"/><c:tx><c:v>${name}</c:v></c:tx>` +
    '<c:spPr><a:ln><a:noFill/></a:ln></c:spPr><c:marker><c:symbol val="none"/></c:marker>' +
    `<c:cat><c:strLit>${points(['a', 'b', 'c'])}</c:strLit></c:cat>` +
    `<c:val><c:numLit>${points(DAYS[name])}</c:numLit></c:val></c:ser>`
  );
};
const AXES =
  '<c:catAx><c:axId val="1"/><c:delete val="0"/><c:axPos val="b"/><c:crossAx val="2"/></c:catAx>' +
  '<c:valAx><c:axId val="2"/><c:delete val="0"/><c:axPos val="l"/><c:crossAx val="1"/></c:valAx>';
const stock = (names: ReadonlyArray<keyof typeof DAYS>, lines: string): Chart =>
  read(
    `<c:chartSpace ${NS}><c:chart><c:title><c:tx><c:rich><a:p><a:r><a:t>Prices</a:t></a:r></a:p>` +
      `</c:rich></c:tx></c:title><c:plotArea><c:stockChart>${names.map(ser).join('')}${lines}` +
      `<c:axId val="1"/><c:axId val="2"/></c:stockChart>${AXES}</c:plotArea></c:chart></c:chartSpace>`,
  );
const ALL = ['Open', 'High', 'Low', 'Close'] as const;
const BARS = '<c:upDownBars><c:upBars/><c:downBars/></c:upDownBars>';

const sceneOf = (chart: Chart, byLibreOffice = false): ChartScene =>
  buildChartScene(chart, 325, 195, width, { byLibreOffice })!;
/** Points on the page as values of the chart's own axis, read off its labels. */
const valuesOf = (chart: Chart): ((y: number) => number) => {
  const { labels } = sceneOf(chart);
  const at = (text: string): number => labels.find((l) => l.text === text)!.y;
  const [y0, y20] = [at('0'), at('20')];
  // A label's middle, not its baseline, is level with its value: zero is the lying axis.
  const axis = sceneOf(chart).polylines.find(
    ({ points: [from, to] }) => from![1] === to![1] && Math.abs(to![0] - from![0]) > 100,
  );
  const zero = axis!.points[0]![1];
  return (y) => ((y - zero) / (y20 - y0)) * 20;
};
/** The upright strokes of one colour, each as the category it stands at and the values it spans. */
const uprights = (chart: Chart, hex: string): Array<ReadonlyArray<number>> => {
  const value = valuesOf(chart);
  return sceneOf(chart)
    .polylines.filter((p) => p.strokeHex === hex && p.points[0]![0] === p.points[1]![0])
    .map((p) => p.points.map(([, y]) => Math.round(value(y) * 10) / 10));
};
/** The bars from the first series to the last, over the lines, or behind them in LibreOffice. */
const barsOf = (chart: Chart, byLibreOffice = false): ReadonlyArray<ChartRect> => {
  const scene = sceneOf(chart, byLibreOffice);
  return byLibreOffice ? scene.rects : scene.over!.flatMap(({ rects }) => rects);
};
const RED =
  '<c:spPr><a:ln w="12700"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:ln></c:spPr>';
const HIGH_LOW = `<c:hiLowLines>${RED}</c:hiLowLines>`;

describe('a stock chart', () => {
  it('is drawn, with its title, its axes and a line from each day’s highest to its lowest', () => {
    const chart = stock(['High', 'Low', 'Close'], HIGH_LOW);
    expect(chart.type).toBe('line');
    expect(chart.lineGroups).toEqual([
      { stock: true, highLowLine: { colorHex: 'FF0000', widthPt: 1 } },
    ]);
    const texts = sceneOf(chart).labels.map((l) => l.text);
    expect(texts).toEqual(expect.arrayContaining(['Prices', 'a', 'b', 'c', '0', '60']));
    expect(uprights(chart, 'FF0000')).toEqual([
      [11, 55],
      [22, 57],
      [13, 57],
    ]);
  });

  it('has a bar from each day’s opening to its close, over the line behind it', () => {
    const chart = stock(ALL, HIGH_LOW + BARS);
    const value = valuesOf(chart);
    const rects = barsOf(chart);
    expect(rects.map((r) => [r.fillHex, value(r.y), value(r.y + r.h)])).toEqual([
      ['F9F9F9', expect.closeTo(30, 5), expect.closeTo(42, 5)],
      ['3F3F3F', expect.closeTo(28, 5), expect.closeTo(45, 5)],
      ['F9F9F9', expect.closeTo(40, 5), expect.closeTo(40, 5)],
    ]);
    expect(rects[0]).toMatchObject({ strokeHex: '000000', strokeWidthPt: 0.75 });
    expect(uprights(chart, 'FF0000')).toEqual([
      [11, 30],
      [42, 55],
      [22, 28],
      [45, 57],
      [13, 40],
      [40, 57],
    ]);
  });

  it('has them over the series’ own lines, and behind those in LibreOffice', () => {
    const chart = stock(ALL, BARS);
    const [first, ...others] = chart.series;
    const shown: Chart = {
      ...chart,
      series: [{ ...first!, colorHex: '00FF00', line: { widthPt: 2 } }, ...others],
    };
    const isLine = (p: { strokeHex: string }): boolean => p.strokeHex === '00FF00';
    const office = sceneOf(shown);
    expect(office.polylines.some(isLine)).toBe(true);
    expect(office.rects).toEqual([]);
    expect(office.over).toHaveLength(1);
    expect(office.over![0]!.polylines).toEqual([]);
    expect(barsOf(shown)).toHaveLength(3);
    // A scene paints its rectangles first, and its lines over them.
    const plain = sceneOf(shown, true);
    expect(plain.over).toBeUndefined();
    expect(plain.polylines.some(isLine)).toBe(true);
    expect(barsOf(shown, true)).toHaveLength(3);
  });

  it('shows the line through a bar that has no fill, and none of its own where so stated', () => {
    const none = '<c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr>';
    const chart = stock(
      ALL,
      `${HIGH_LOW}<c:upDownBars><c:upBars>${none}</c:upBars><c:downBars/></c:upDownBars>`,
    );
    expect(chart.lineGroups![0]!.upDownBars!.up).toEqual({ line: { none: true } });
    expect(uprights(chart, 'FF0000')[0]).toEqual([11, 55]);
    expect(barsOf(chart)[0]!.strokeHex).toBeUndefined();
  });

  it('sets its bars apart by their gap', () => {
    const widthOf = (gap: string): number =>
      barsOf(stock(ALL, `<c:upDownBars>${gap}</c:upDownBars>`))[0]!.w;
    const slot = widthOf('<c:gapWidth val="0"/>');
    expect(widthOf('')).toBeCloseTo(slot / 2.5, 5);
    expect(widthOf('<c:gapWidth val="50"/>')).toBeCloseTo(slot / 1.5, 5);
  });

  it('has none where a day has no opening or no close', () => {
    const chart = stock(ALL, HIGH_LOW + BARS);
    const [open, high, low, close] = chart.series;
    const lacking: Chart = {
      ...chart,
      dispBlanksAs: 'gap',
      series: [{ ...open!, blanks: [0] }, high!, low!, { ...close!, notAvailable: [1] }],
    };
    expect(barsOf(lacking)).toHaveLength(1);
    expect(uprights(lacking, 'FF0000').slice(0, 2)).toEqual([
      [11, 55],
      [22, 57],
    ]);
  });
});

const LINES: Chart = {
  type: 'line',
  categories: ['a', 'b', 'c'],
  hasLegend: false,
  series: [
    { name: 'S', values: [20, 40, 30], line: { none: true } },
    { name: 'T', values: [50, 10, 35], line: { none: true } },
  ],
};
const RULE = { colorHex: 'FF0000', widthPt: 1 };

describe('the lines and bars a line group’s series draw together', () => {
  it('drops a line from each category’s highest value to the axis', () => {
    expect(uprights({ ...LINES, lineGroups: [{ dropLine: RULE }] }, 'FF0000')).toEqual([
      [0, 50],
      [0, 40],
      [0, 35],
    ]);
  });

  it('drops one line a category from the highest of the areas, over them', () => {
    const areas: Chart = { ...LINES, type: 'area', lineGroups: [{ of: 'area', dropLine: RULE }] };
    expect(uprights(areas, 'FF0000')).toEqual([
      [0, 50],
      [0, 40],
      [0, 35],
    ]);
    expect(uprights({ ...areas, grouping: 'stacked' }, 'FF0000')).toEqual([
      [0, 70],
      [0, 50],
      [0, 65],
    ]);
    // LibreOffice draws none.
    const byLibreOffice = buildChartScene(areas, 325, 195, width, { byLibreOffice: true })!;
    expect(byLibreOffice.polylines.some((p) => p.strokeHex === 'FF0000')).toBe(false);
  });

  it.each(['col', 'bar'] as const)(
    'joins the ends of a stack’s series corner to corner (%s)',
    (barDir) => {
      const stack: Chart = {
        ...LINES,
        type: 'bar',
        barDir,
        grouping: 'stacked',
        lineGroups: [{ of: 'bar', seriesLine: RULE }],
      };
      const { rects, polylines } = sceneOf(stack);
      const joined = polylines.filter((p) => p.strokeHex === 'FF0000').map((p) => p.points);
      const flat = (points: ReadonlyArray<ReadonlyArray<number>>) =>
        points.map(([x, y]) => (barDir === 'col' ? [x!, y!] : [y!, x!]));
      // The bars, a stack after the other, its first series first.
      const ends = rects.map((r) =>
        barDir === 'col' ? [r.x, r.x + r.w, r.y + r.h] : [r.y, r.y + r.h, r.x + r.w],
      );
      expect(ends).toHaveLength(6);
      const between = (one: number, next: number) => [
        [ends[one]![1], expect.closeTo(ends[one]![2]!, 6)],
        [ends[next]![0], expect.closeTo(ends[next]![2]!, 6)],
      ];
      expect(joined.map(flat)).toEqual([
        between(0, 2),
        between(2, 4),
        between(1, 3),
        between(3, 5),
      ]);
      expect(sceneOf({ ...stack, grouping: 'clustered' }).polylines).not.toContainEqual(
        expect.objectContaining({ strokeHex: 'FF0000' }),
      );
    },
  );

  it('are those of their own axes', () => {
    const [first, second] = LINES.series;
    const chart: Chart = {
      ...LINES,
      type: 'bar',
      series: [
        { name: 'Volume', values: [20, 40, 30] },
        { ...first!, type: 'line', secondaryAxis: true, values: [200, 400, 300] },
        { ...second!, type: 'line', secondaryAxis: true, values: [500, 100, 350] },
      ],
      secondaryValAxisMin: 0,
      secondaryValAxisMax: 500,
      valAxisMin: 0,
      valAxisMax: 50,
    };
    const drawn = { ...chart, lineGroups: [{ secondaryAxis: true as const, highLowLine: RULE }] };
    expect(uprights(drawn, 'FF0000')).toEqual([
      [20, 50],
      [10, 40],
      [30, 35],
    ]);
    // The primary axes have no line series, and so nothing to draw.
    expect(uprights({ ...chart, lineGroups: [{ highLowLine: RULE }] }, 'FF0000')).toEqual([]);
  });
});

describe('a chart written with them', () => {
  const FULL: ChartLineGroup = {
    dropLine: { colorHex: '00FF00', widthPt: 1 },
    highLowLine: { none: true },
    upDownBars: {
      gapPercent: 80,
      up: { fillHex: 'FFFFFF', line: { colorHex: '000000', widthPt: 0.5 } },
      down: { line: { colorHex: '0000FF', widthPt: 2, dash: 'dash' } },
    },
  };

  it('says the same when read again', () => {
    const chart = { ...LINES, lineGroups: [FULL] };
    expect(read(chartSpaceXml(chart)).lineGroups).toEqual([FULL]);
    expect(chartSpaceXml(chart)).toContain('<c:lineChart>');
  });

  it('keeps an area’s drop lines and a stack’s series lines', () => {
    for (const group of [
      { of: 'area', dropLine: RULE },
      { of: 'bar', seriesLine: RULE },
    ] satisfies ReadonlyArray<ChartLineGroup>) {
      const chart: Chart = {
        ...LINES,
        type: group.of,
        grouping: 'stacked',
        series: LINES.series.map(({ values }) => ({ name: 'S', values })),
        lineGroups: [group],
      };
      const xml = chartSpaceXml(chart);
      expect(chartFaults(xml)).toEqual([]);
      expect(read(xml).lineGroups).toEqual([group]);
    }
  });

  it('is a stock chart again, of three series or four', () => {
    const chart = stock(ALL, HIGH_LOW + BARS);
    const xml = chartSpaceXml(chart);
    expect(xml).toMatch(
      /<\/c:ser><c:hiLowLines>.*<\/c:upDownBars><c:axId[^>]*><c:axId[^>]*><\/c:stockChart>/,
    );
    expect(read(xml).lineGroups).toEqual([
      {
        ...chart.lineGroups![0],
        upDownBars: { gapPercent: 150, ...chart.lineGroups![0]!.upDownBars },
      },
    ]);
    const two = chartSpaceXml({ ...chart, series: chart.series.slice(0, 2) });
    expect(two).not.toContain('c:stockChart');
    expect(two).toContain('<c:hiLowLines>');
  });
});
