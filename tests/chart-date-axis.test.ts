// §21.2.2.39 `c:dateAx`: a category axis in dates, a slot for each day, month or
// year, and the axis crossed at its categories (§21.2.2.34 midCat). Where the
// points of midCat stand is as Excel for Mac prints our probe x9u; how far apart
// dates stand is the standard's; which unit, step and names Office chooses of its
// own accord is ours, not measured yet.

import { describe, expect, it } from 'vitest';

import { costGrowth } from './fixtures/cost-growth';
import type { Chart, ChartDateAxis } from '@/core/document-model';
import { buildChartScene } from '@/core/drawingml/chart-geometry';
import { chartSpaceXml } from '@/core/drawingml/chart-serializer';
import { dateScale, printsDate } from '@/core/drawingml/chart-date-axis';
import { defaultColorResolver } from '@/core/drawingml/colors';
import { forEachChartText } from '@/core/drawingml/chart-strings';
import { parseChart } from '@/core/drawingml/chart-parser';

/** 1 January 2024. */
const D = 45292;
const YMD = 'yyyy\\-mm\\-dd';
const width = (t: string, sizePt = 10): number => t.length * sizePt * 0.5;
const days = (n: number, step = 1): Array<number> =>
  Array.from({ length: n }, (_, i) => D + i * step);

const chartOf = (
  serials: ReadonlyArray<number | undefined>,
  axis: Partial<ChartDateAxis> = {},
  more: Partial<Chart> = {},
): Chart => ({
  type: 'line',
  categories: serials.map(String),
  series: [{ name: 'S', values: serials.map((_, i) => i + 1) }],
  hasLegend: false,
  lineMarkers: true,
  text: { catAxis: { sizePt: 10 }, valAxis: { sizePt: 10 } },
  dateAxis: { serials, numberFormat: YMD, ...axis },
  ...more,
});
const sceneOf = (chart: Chart, w = 325) => buildChartScene(chart, w, 195, width)!;
/** Where the plot begins and ends. */
const plotOf = (chart: Chart): [number, number] => {
  const xs = (sceneOf(chart).gridlines ?? []).flatMap((g) => g.points).map((p) => p[0]);
  return [Math.min(...xs), Math.max(...xs)];
};
/** The points of the first series' line, as shares of the plot. */
const line = (chart: Chart): Array<number> => {
  const [from, to] = plotOf(chart);
  const drawn = sceneOf(chart).polylines.reduce((a, b) =>
    b.points.length >= a.points.length ? b : a,
  );
  return drawn.points.map(([x]) => (x - from) / (to - from));
};
const close = (got: ReadonlyArray<number>, want: ReadonlyArray<number>): void => {
  expect(got).toHaveLength(want.length);
  got.forEach((x, i) => expect(x).toBeCloseTo(want[i]!, 3));
};
const names = (chart: Chart, w = 325): Array<string> =>
  sceneOf(chart, w)
    .labels.map((l) => l.text)
    .filter((t) => /-/.test(t));

describe('a category axis crossed at its categories', () => {
  const text = (categories: ReadonlyArray<string>, more: Partial<Chart> = {}): Chart => ({
    type: 'line',
    categories,
    series: [{ name: 'S', values: categories.map((_, i) => i + 1) }],
    hasLegend: false,
    text: { catAxis: { sizePt: 10 }, valAxis: { sizePt: 10 } },
    crossBetween: 'midCat',
    ...more,
  });

  it('stands them from one end of the plot to the other', () => {
    close(line(text(['a', 'b', 'c', 'd'])), [0, 1 / 3, 2 / 3, 1]);
    close(line(text(['a', 'b', 'c', 'd'], { crossBetween: 'between' })), [
      1 / 8,
      3 / 8,
      5 / 8,
      7 / 8,
    ]);
  });

  it('keeps room for half of the last name beyond the plot', () => {
    // Excel: 13.63 beside a "d" of 5.25pt, 11.00 with the axis between them.
    expect(325 - plotOf(text(['a', 'b', 'c', 'd']))[1]).toBeCloseTo(11 + width('d') / 2, 2);
    expect(325 - plotOf(text(['a'], { type: 'bar' }))[1]).toBeCloseTo(11 + width('a') / 2, 2);
    const back = text(['a', 'b', 'c', 'd'], { catAxisReversed: true });
    expect(plotOf(back)[0]).toBeCloseTo(11 + width('d') / 2, 2);
  });

  it('cuts the first and the last column in two at the plot’s edge', () => {
    const chart = text(['a', 'b', 'c', 'd'], { type: 'bar', gapPercent: 100 });
    const [from, to] = plotOf(chart);
    const bars = sceneOf(chart).rects;
    const whole = (to - from) / 3 / 2;
    expect(bars.map((b) => b.w)).toEqual(
      [whole / 2, whole, whole, whole / 2].map((w) => expect.closeTo(w, 3)),
    );
    expect(bars[0]!.x).toBeCloseTo(from, 3);
    expect(bars[1]!.x + whole / 2).toBeCloseTo(from + (to - from) / 3, 3);
  });

  it('stands one alone at the start', () => {
    const chart = text(['a'], { type: 'bar', gapPercent: 100 });
    expect(sceneOf(chart).rects[0]!.x).toBeCloseTo(plotOf(chart)[0], 3);
  });
});

describe('an axis in dates', () => {
  it('stands each point as far from the next as the calendar has it', () => {
    close(line(chartOf([D, D + 1, D + 4, D + 8])), [0.5 / 9, 1.5 / 9, 4.5 / 9, 8.5 / 9]);
    close(line(chartOf([D, D + 1, D + 4, D + 8], {}, { crossBetween: 'midCat' })), [
      0,
      1 / 8,
      4 / 8,
      1,
    ]);
  });

  it('counts in the unit the file states: tdf165503.xlsx’s five dates over 22 months', () => {
    const serials = [44199, 44246, 44291, 44541, 44844];
    const at = [0, 1, 3, 11, 21].map((m) => (m + 0.5) / 22);
    close(line(chartOf(serials, { baseUnit: 'months' })), at);
    close(line(chartOf(serials, { baseUnit: 'years' })), [0.25, 0.25, 0.25, 0.25, 0.75]);
  });

  it('joins them in the order of their dates, whatever the cells’', () => {
    const at = [D + 6, D, D + 3, D + 1];
    close(line(chartOf(at)), [0.5 / 7, 1.5 / 7, 3.5 / 7, 6.5 / 7]);
  });

  it('draws a column as wide as its unit has room for, never too thin to see', () => {
    const bars = chartOf([D, D + 1, D + 4], {}, { type: 'bar', gapPercent: 100 });
    const [from, to] = plotOf(bars);
    for (const b of sceneOf(bars).rects) expect(b.w).toBeCloseTo((to - from) / 5 / 2, 3);
    const far = chartOf([D, D + 3000], { baseUnit: 'days' }, { type: 'bar' });
    for (const b of sceneOf(far).rects) expect(b.w).toBeGreaterThanOrEqual(0.25);
  });

  it('runs backwards from its last date', () => {
    const chart = chartOf([D, D + 1, D + 4, D + 8], {}, { catAxisReversed: true });
    expect(line(chart).sort((a, b) => a - b)).toEqual(
      [0.5, 4.5, 7.5, 8.5].map((d) => expect.closeTo(d / 9, 3)),
    );
    const [from, to] = plotOf(chart);
    const first = sceneOf(chart).labels.find((l) => l.text === '2024-01-01')!;
    expect(first.x).toBeGreaterThan((from + to) / 2);
  });

  it('runs between the ends its author states, and leaves out what is past them', () => {
    const chart = chartOf(days(10), { min: D + 2, max: D + 7 });
    close(
      line(chart),
      [0.5, 1.5, 2.5, 3.5, 4.5, 5.5].map((d) => d / 6),
    );
    close(line(chartOf(days(2), { min: D - 3, max: D + 6 })), [0.35, 0.45]);
  });

  it('names its dates, in the axis’ format, as often as there is room', () => {
    expect(names(chartOf([D, D + 1, D + 4]), 600)).toEqual([
      '2024-01-01',
      '2024-01-02',
      '2024-01-03',
      '2024-01-04',
      '2024-01-05',
    ]);
    const year = names(chartOf(days(366)));
    expect(year.length).toBeGreaterThan(5);
    expect(year.length).toBeLessThan(30);
    expect(year[0]).toBe('2024-01-01');
  });

  it('names weeks by their first days, under their points', () => {
    expect(names(chartOf(days(4, 7)), 600)).toEqual([
      '2024-01-01',
      '2024-01-08',
      '2024-01-15',
      '2024-01-22',
    ]);
  });

  it('names them as far apart as the file states', () => {
    const months = { majorUnit: { count: 1, unit: 'months' as const } };
    expect(names(chartOf(days(100), months), 600)).toEqual([
      '2024-01-01',
      '2024-02-01',
      '2024-03-01',
      '2024-04-01',
    ]);
    // The last day of a month that has no 31st.
    const ends = [45322, 45322 + 70];
    expect(names(chartOf(ends, { ...months, baseUnit: 'days' }), 600)).toEqual([
      '2024-01-31',
      '2024-02-29',
      '2024-03-31',
    ]);
  });

  it('rules its gridlines where it names its dates', () => {
    const chart = chartOf(
      days(100),
      { majorUnit: { count: 1, unit: 'months' } },
      { catGridLine: { colorHex: '00B050' } },
    );
    const [from, to] = plotOf(chart);
    const at = sceneOf(chart)
      .gridlines!.filter((g) => g.strokeHex === '00B050')
      .map((g) => (g.points[0]![0] - from) / (to - from));
    close(at, [0, 0.31, 0.6, 0.91, 1]);
  });

  it('is laid out as fast over three thousand years as over three days', () => {
    const all = 2_958_465;
    expect(sceneOf(chartOf([1, all], { baseUnit: 'days' })).labels.length).toBeLessThan(200);
    const axes: ReadonlyArray<Partial<ChartDateAxis>> = [
      { baseUnit: 'days' },
      { majorUnit: { count: 1, unit: 'days' } },
    ];
    for (const axis of axes) {
      // Sixteen times as many days: 1 for a cost the same over any, 16 for one of each day.
      const growth = costGrowth((n) => {
        const chart = chartOf([1, n], axis);
        return () => sceneOf(chart);
      }, all);
      expect(growth).toBeLessThan(5);
    }
  }, 60_000);

  it('hands over the characters of every date it names, not of its points alone', () => {
    const said = new Set<string>();
    forEachChartText(chartOf(days(20, 7), { numberFormat: 'dddd' }), (t) => said.add(t));
    expect([...said]).toEqual(expect.arrayContaining(['Monday', 'Thursday', 'Friday']));
    said.clear();
    forEachChartText(chartOf([D, D + 40, D + 366], { numberFormat: 'mmm' }), (t) => said.add(t));
    expect([...said]).toEqual(expect.arrayContaining(['Feb', 'Jul', 'Oct']));
  });
});

describe('the scale of dates', () => {
  it('counts in the largest unit its dates stand one of apart, where none is stated', () => {
    const base = (...serials: ReadonlyArray<number>) => dateScale({ serials })!.base;
    expect(base(D, D + 7, D + 14)).toBe('days');
    expect(base(D, D + 31, D + 60)).toBe('months');
    expect(base(D, D + 366, D + 731)).toBe('years');
    expect(base(D)).toBe('days');
    // The five of tdf165503.xlsx, which Excel wrote months for.
    expect(base(44199, 44246, 44291, 44541, 44844)).toBe('months');
    // 1 and 31 January, 1 and 31 March: two would stand on two others.
    expect(base(D, D + 30, D + 60, D + 90)).toBe('days');
    // Two days that a month's end parts are not a month apart.
    expect(base(D + 30, D + 32)).toBe('days');
  });

  it('has none without a date on it', () => {
    expect(dateScale({ serials: [undefined, Number.NaN, -4] })).toBeUndefined();
  });

  it('tells a date’s format from a time’s and a number’s', () => {
    expect(
      ['m/d/yyyy', 'mmm', 'd\\-mmm', '[$-409]mmmm\\ yy;@', 'm/d/yy h:mm', 'mm'].map(printsDate),
    ).not.toContain(false);
    expect(
      ['General', '0.00', 'h:mm', 'mm:ss', '"day" 0', '[Red]0', undefined].map(printsDate),
    ).not.toContain(true);
  });
});

const C = 'http://schemas.openxmlformats.org/drawingml/2006/chart';
const read = (xml: string): Chart =>
  parseChart(new TextEncoder().encode(xml), defaultColorResolver)!;
interface Axis {
  readonly tag?: string;
  readonly auto?: string;
  readonly code?: string;
  readonly cats?: ReadonlyArray<number | string | undefined>;
  readonly body?: string;
  readonly tail?: string;
}
const xmlOf = ({
  tag = 'c:dateAx',
  auto = '<c:auto val="1"/>',
  code = 'm/d/yyyy',
  cats = [D, D + 1, D + 4],
  body = '',
  tail = '',
}: Axis): string => {
  const cache = (vs: ReadonlyArray<number | string | undefined>, format: string): string =>
    `<c:numLit><c:formatCode>${format}</c:formatCode><c:ptCount val="${vs.length}"/>` +
    vs.map((v, i) => (v === undefined ? '' : `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`)).join('') +
    '</c:numLit>';
  return (
    `<c:chartSpace xmlns:c="${C}" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><c:chart><c:plotArea><c:lineChart>` +
    `<c:ser><c:idx val="0"/><c:order val="0"/><c:cat>${cache(cats, code)}</c:cat><c:val>${cache([1, 2, 3], 'General')}</c:val></c:ser>` +
    `<c:axId val="1"/><c:axId val="2"/></c:lineChart><${tag}><c:axId val="1"/>${body}<c:delete val="0"/><c:axPos val="b"/>` +
    `<c:numFmt formatCode="${code}" sourceLinked="1"/><c:crossAx val="2"/>${auto}${tail}</${tag}>` +
    '<c:valAx><c:axId val="2"/><c:delete val="0"/><c:axPos val="l"/><c:crossAx val="1"/></c:valAx></c:plotArea></c:chart></c:chartSpace>'
  );
};

describe('an axis in dates, read and written', () => {
  it('reads what a c:dateAx states, its title, direction and labels’ side among it', () => {
    const chart = read(
      xmlOf({
        body:
          `<c:scaling><c:orientation val="maxMin"/><c:max val="${D + 9}"/><c:min val="${D}"/></c:scaling>` +
          '<c:title><c:tx><c:rich><a:p><a:r><a:t>When</a:t></a:r></a:p></c:rich></c:tx></c:title><c:tickLblPos val="low"/>',
        tail: '<c:baseTimeUnit val="days"/><c:majorUnit val="2"/><c:majorTimeUnit val="months"/>',
      }),
    );
    expect(chart.dateAxis).toEqual({
      serials: [D, D + 1, D + 4],
      numberFormat: 'm/d/yyyy',
      baseUnit: 'days',
      majorUnit: { count: 2, unit: 'months' },
      min: D,
      max: D + 9,
    });
    expect(chart).toMatchObject({
      catAxisTitle: 'When',
      catAxisReversed: true,
      catTickLabelPos: 'low',
    });
  });

  it('is one of dates where the file has it find that out, and they are', () => {
    const dated = (a: Axis): boolean => read(xmlOf(a)).dateAxis !== undefined;
    expect(dated({})).toBe(true);
    expect(dated({ tag: 'c:catAx' })).toBe(true);
    expect(dated({ code: 'General' })).toBe(false);
    expect(dated({ code: 'General', auto: '<c:auto val="0"/>' })).toBe(true);
    expect(dated({ tag: 'c:catAx', code: 'General' })).toBe(false);
    expect(dated({ tag: 'c:catAx', auto: '' })).toBe(false);
  });

  it('is one of texts where its author says so, and written so', () => {
    const chart = read(xmlOf({ tag: 'c:catAx', auto: '<c:auto val="0"/>' }));
    expect(chart.dateAxis).toBeUndefined();
    expect(chart.catAxisIsText).toBe(true);
    expect(chartSpaceXml(chart)).toContain('<c:auto val="0"/>');
  });

  it('leaves no value out: a point without a date makes it one of texts', () => {
    expect(read(xmlOf({ cats: [D, undefined, D + 4] })).dateAxis).toBeUndefined();
    expect(read(xmlOf({ cats: [D, D + 1] })).dateAxis).toBeUndefined();
    expect(read(xmlOf({ cats: [D, D + 1, D + 4, undefined] })).dateAxis).toBeDefined();
  });

  it('is written as it was read, its elements in the schema’s order', () => {
    const chart = read(
      xmlOf({
        tail: '<c:baseTimeUnit val="months"/><c:majorUnit val="3"/><c:majorTimeUnit val="months"/>',
      }),
    );
    const xml = chartSpaceXml(chart);
    expect(xml).toMatch(
      /<c:dateAx>.*<c:crosses val="autoZero"\/><c:auto val="1"\/><c:lblOffset val="100"\/><c:baseTimeUnit val="months"\/><c:majorUnit val="3"\/><c:majorTimeUnit val="months"\/><\/c:dateAx>/u,
    );
    expect(read(xml).dateAxis).toEqual(chart.dateAxis);
    expect(read(xml).categories).toEqual(chart.categories);
  });

  it('keeps the epoch its dates count from', () => {
    const xml = xmlOf({ cats: [0, 1, 4] }).replace('<c:chart>', '<c:date1904 val="1"/><c:chart>');
    const chart = read(xml);
    expect(chart.dateAxis?.date1904).toBe(true);
    expect(names({ ...chart, dateAxis: { ...chart.dateAxis!, numberFormat: YMD } }, 600)[0]).toBe(
      '1904-01-01',
    );
    expect(read(chartSpaceXml(chart)).dateAxis).toEqual(chart.dateAxis);
  });
});
