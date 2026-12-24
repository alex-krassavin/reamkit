// The data labels of a legacy .xls chart, [MS-XLS] §2.2.3.11: an AttachedLabel among
// the formats of a series or a point, and the Text linked to it after the axes. The
// records are those LibreOffice writes of our probe ch25; how far an author moved a
// label is by the standard's text.

import { describe, expect, it } from 'vitest';

import { chartRecords, rec } from './fixtures/build-xls';
import type { Chart, ChartDataLabels } from '@/core/document-model';
import { buildChartScene } from '@/core/drawingml/chart-geometry';
import { parseBiffChart } from '@/excel/xls/biff-chart';

type Rec = Uint8Array;

const u16 = (...ns: ReadonlyArray<number>): Array<number> =>
  ns.flatMap((n) => [n & 0xff, (n >> 8) & 0xff]);
const i32 = (...ns: ReadonlyArray<number>): Array<number> =>
  ns.flatMap((n) => u16(n & 0xffff, n >> 16));
const of = (type: number, ...data: ReadonlyArray<number>): Rec => rec(type, Uint8Array.from(data));
const block = (head: Rec, ...body: ReadonlyArray<Rec>): Array<Rec> => [
  head,
  of(0x1033),
  ...body,
  of(0x1034),
];
const zeros = (n: number): ReadonlyArray<number> => new Array<number>(n).fill(0);

const WHOLE = 0xffff;
const POINT = 1;
/** AttachedLabel's flags. */
const SHOWS = { value: 1, percent: 2, nameAndPercent: 4, name: 0x10, seriesName: 0x40 };
const formats = (series: number, point: number, ...kids: ReadonlyArray<Rec>): Array<Rec> =>
  block(of(0x1006, ...u16(point, series, series, 0)), ...kids);
const attached = (series: number, point: number, flags: number): Array<Rec> =>
  formats(series, point, of(0x100c, ...u16(flags)));

/** Text's flags. */
const AUTO = 0x10;
const VALUE = 0x04;
interface Label {
  readonly flags?: number;
  /** Where it stands: dlp. */
  readonly at?: number;
  /** How it is turned: trot. */
  readonly turn?: number;
  readonly kids?: ReadonlyArray<Rec>;
}
const text = (
  series: number,
  point: number,
  { flags = AUTO | VALUE, at = 0, turn = 0, kids = [] }: Label = {},
): Array<Rec> =>
  block(
    of(0x1025, 2, 2, ...u16(1), ...zeros(20), ...u16(flags, 0x4d, at, turn)),
    ...kids,
    of(0x1027, ...u16(4, series, point)),
  );
const words = (typed: string): Rec =>
  of(0x100d, 0, 0, typed.length, 0, ...new TextEncoder().encode(typed));
/** A BRAI with a number format of its own. */
const formatted = (id: number): Rec => of(0x1051, 0, 1, ...u16(1, id, 0));
const extended = (flags: number, separator = ''): Rec =>
  of(
    0x086b,
    ...u16(0x086b, 0, 0, 0, 0, 0, flags, separator.length),
    ...(separator ? [1, ...u16(...Array.from(separator, (c) => c.charCodeAt(0)))] : []),
  );
const moved = (x: number, y: number): Rec => of(0x104f, ...u16(2, 2), ...i32(x, y, 0, 0));

const TYPES = { bar: 0x1017, line: 0x1018, pie: 0x1019, area: 0x101a };
interface Parts {
  readonly kind?: keyof typeof TYPES;
  readonly typeData?: ReadonlyArray<number>;
  readonly series?: ReadonlyArray<ReadonlyArray<Rec>>;
  readonly labels?: ReadonlyArray<Rec>;
  readonly group?: ReadonlyArray<Rec>;
}
/** A chart whose every series plots 1, 1 and 2, its axes three quarters of its width and half its height long. */
const chartOf = ({
  kind = 'bar',
  typeData = zeros(6),
  series = [[]],
  labels = [],
  group = [],
}: Parts): Chart => {
  const values = chartRecords({ values: { r0: 0, r1: 2, c0: 0, c1: 0 } })[3]!;
  const records = block(
    of(0x1002, ...zeros(16)),
    ...series.flatMap((own) => block(of(0x1003, ...zeros(12)), values, ...own)),
    ...block(
      of(0x1041, ...u16(0), ...i32(400, 400, 3000, 2000)),
      ...block(of(0x1014, ...zeros(20)), of(TYPES[kind], ...typeData), ...group),
    ),
    ...labels,
  ).map((r) => ({ type: r[0]! | (r[1]! << 8), data: r.subarray(4) }));
  const cells = [1, 1, 2].map((v, row) => ({
    row,
    column: 0,
    type: 'n' as const,
    rawValue: String(v),
  }));
  return parseBiffChart(records, { cells }, [], {
    fonts: [
      { name: 'Arial', sizePt: 10 },
      { name: 'Arial', sizePt: 14, bold: true },
    ],
  })!;
};
const NONE = { showVal: false, showCatName: false, showSerName: false, showPercent: false };
const shown = (chart: Chart): ChartDataLabels | undefined => chart.dataLabels;
const printed = (chart: Chart): ReadonlyArray<string> =>
  buildChartScene(chart, 300, 200, (t, pt = 10) => t.length * pt * 0.5)!.labels.map((l) => l.text);

describe('the data labels of an .xls chart', () => {
  it('show what the AttachedLabel of their series says, where they have no Text', () => {
    // As 12843-1.xls names the points of one of its three lines.
    const chart = chartOf({
      kind: 'line',
      series: [attached(0, WHOLE, 0), attached(1, WHOLE, SHOWS.value)],
    });
    expect(chart.series.map((s) => s.dataLabels)).toEqual([NONE, { ...NONE, showVal: true }]);
    expect(shown(chartOf({}))).toBeUndefined();
  });

  it('show what their Text says over it, and what DataLabExtContents does over both', () => {
    const series = [attached(0, WHOLE, SHOWS.value)];
    const plain = text(0, WHOLE, { flags: AUTO | 0x4000 });
    expect(shown(chartOf({ series, labels: plain }))).toEqual({ ...NONE, showCatName: true });
    const both = text(0, WHOLE, { kids: [extended(1 | 4, ' - ')] });
    expect(shown(chartOf({ series, labels: both }))).toEqual({
      ...NONE,
      showSerName: true,
      showVal: true,
      separator: ' - ',
    });
  });

  it('name an area by its series', () => {
    const series = [attached(0, WHOLE, SHOWS.name)];
    expect(shown(chartOf({ kind: 'area', series }))).toEqual({ ...NONE, showSerName: true });
    expect(shown(chartOf({ series }))).toEqual({ ...NONE, showCatName: true });
    const named = [attached(0, WHOLE, SHOWS.seriesName)];
    expect(shown(chartOf({ series: named }))).toEqual({ ...NONE, showSerName: true });
  });

  it('are those of their group where the series says nothing', () => {
    const group = attached(0, WHOLE, SHOWS.value);
    expect(shown(chartOf({ group }))).toEqual({ ...NONE, showVal: true });
  });

  it('set a slice’s name over its share', () => {
    const flags = SHOWS.name | SHOWS.nameAndPercent | SHOWS.percent;
    const chart = chartOf({ kind: 'pie', series: [attached(0, WHOLE, flags)] });
    expect(chart.dataLabels).toEqual({
      ...NONE,
      showCatName: true,
      showPercent: true,
      showLeaderLines: false,
    });
    expect(printed(chart)).toEqual(expect.arrayContaining(['1', '25%', '3', '50%']));
  });

  it('stand where their Text says, in its font and its number format', () => {
    const labels = text(0, WHOLE, { at: 2, kids: [of(0x1026, ...u16(1)), formatted(2)] });
    const chart = chartOf({ labels });
    expect(chart.dataLabels).toEqual({
      ...NONE,
      showVal: true,
      numberFormat: '0.00',
      position: 'inEnd',
    });
    expect(chart.series[0]!.labelText).toMatchObject({ family: 'Arial', sizePt: 14, bold: true });
    expect(printed(chart)).toEqual(expect.arrayContaining(['1.00', '2.00']));
  });

  it('are each point’s own where it has one, and nothing where it was deleted', () => {
    const all = text(0, WHOLE);
    const inside = chartOf({ labels: [...all, ...text(0, POINT, { at: 2 })] });
    expect(inside.series[0]!.pointLabelPlacements).toEqual([{ idx: 1, position: 'inEnd' }]);
    expect(inside.series[0]!.pointDataLabels).toBeUndefined();
    const single = chartOf({ labels: text(0, POINT) }).series[0]!;
    expect(single.pointDataLabels).toEqual([{ ...NONE, showVal: true, idx: 1 }]);
    const deleted = chartOf({ labels: [...all, ...text(0, POINT, { flags: 0x54 })] });
    expect(deleted.series[0]!.pointLabels).toEqual([{ idx: 1, text: '' }]);
    // LibreOffice deletes one by the flags of its AttachedLabel alone.
    const cleared = chartOf({ series: [attached(0, POINT, 0)], labels: all });
    expect(cleared.series[0]!.pointDataLabels).toEqual([{ ...NONE, idx: 1 }]);
  });

  it('of a point with formats alone are its series’, place and number format', () => {
    const series = [[...attached(0, WHOLE, SHOWS.value), ...attached(0, POINT, SHOWS.value)]];
    const labels = text(0, WHOLE, { at: 2, kids: [formatted(2)] });
    expect(chartOf({ series, labels }).series[0]).not.toHaveProperty('pointDataLabels');
    expect(chartOf({ series, labels }).series[0]).not.toHaveProperty('pointLabelPlacements');
  });

  it('are turned as their Text says, up to 90 upward and from there on downward', () => {
    const angle = (turn: number) => shown(chartOf({ labels: text(0, WHOLE, { turn }) }))?.angleDeg;
    expect([0, 45, 90, 91, 180].map(angle)).toEqual([undefined, 45, 90, -1, -90]);
    // 255 stands its letters one under another: those stand level (open).
    expect(angle(0xff)).toBeUndefined();
  });

  it('say what their author typed', () => {
    const labels = [...text(0, WHOLE), ...text(0, POINT, { flags: VALUE, kids: [words('Best')] })];
    const chart = chartOf({ labels });
    expect(chart.series[0]!.pointLabels).toEqual([{ idx: 1, text: 'Best' }]);
    expect(printed(chart)).toEqual(expect.arrayContaining(['1', 'Best', '2']));
    // The words of one that is still the chart's own are the chart's.
    const automatic = text(0, POINT, { kids: [words('Old')] });
    expect(chartOf({ labels: automatic }).series[0]).not.toHaveProperty('pointLabels');
  });

  it('were moved along the axes by thousandths of their lengths', () => {
    const labels = text(0, POINT, { at: 10, kids: [moved(200, -100)] });
    const place = (parts: Parts) => chartOf({ ...parts, labels }).series[0]!.pointLabelPlacements;
    expect(place({})).toEqual([{ idx: 1, x: 0.15000000000000002, y: -0.05 }]);
    const lying = place({ typeData: [0, 0, 0, 0, 1, 0] })!;
    expect(lying[0]!.x).toBeCloseTo(0.075, 9);
    expect(lying[0]!.y).toBeCloseTo(-0.1, 9);
  });

  it('were moved round a pie by degrees, and out of it by thousandths of its radius', () => {
    // The middle of the second slice is 135 degrees round, and 90 on is as low on the left.
    const place = (x: number, y: number) =>
      chartOf({ kind: 'pie', labels: text(0, POINT, { at: 10, kids: [moved(x, y)] }) }).series[0]!
        .pointLabelPlacements![0]!;
    const round = place(90, 0);
    expect(round.x).toBeCloseTo(-0.375 * 0.8 * Math.SQRT2, 9);
    expect(round.y).toBeCloseTo(0, 9);
    const out = place(0, 200);
    expect(out.x).toBeCloseTo((0.375 * 0.2) / Math.SQRT2, 9);
    expect(out.y).toBeCloseTo((0.25 * 0.2) / Math.SQRT2, 9);
  });

  it('have the keys of the legend beside them; one that is a key alone is told of', () => {
    const keyed = chartOf({ labels: text(0, WHOLE, { flags: AUTO | VALUE | 0x02 }) });
    expect(keyed.dataLabels).toMatchObject({ showVal: true, showLegendKey: true });
    expect(keyed.undrawn).toBeUndefined();
    expect(chartOf({ labels: text(0, WHOLE, { flags: AUTO | 0x02 }) }).undrawn).toEqual([
      'labelKeys',
    ]);
    expect(chartOf({ labels: text(0, WHOLE) }).undrawn).toBeUndefined();
  });
});
