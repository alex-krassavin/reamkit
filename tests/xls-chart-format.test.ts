// The formats of a legacy .xls chart: what its LineFormat, AreaFormat and
// MarkerFormat records state, what the ShapePropsStream beside them restates,
// and what Excel for Mac paints where they leave it automatic — read off its
// prints of our probes x9l to x9q (22.12.2026).

import { describe, expect, it } from 'vitest';

import { chartRecords, rec } from './fixtures/build-xls';
import type { Chart } from '@/core/document-model';
import type { XlsxFont } from '@/core/spreadsheet-model';
import { buildChartScene } from '@/core/drawingml/chart-geometry';
import { parseBiffChart } from '@/excel/xls/biff-chart';

type Rec = Uint8Array;

const u16 = (...ns: ReadonlyArray<number>): Array<number> =>
  ns.flatMap((n) => [n & 0xff, (n >> 8) & 0xff]);
const bytes = (hex: string): Uint8Array =>
  Uint8Array.from(hex.match(/../g) ?? [], (b) => parseInt(b, 16));
const block = (head: Rec, body: ReadonlyArray<Rec>): Array<Rec> => [
  head,
  rec(0x1033, new Uint8Array(0)),
  ...body,
  rec(0x1034, new Uint8Array(0)),
];

interface LineOpts {
  readonly lns?: number;
  readonly we?: number;
  readonly grbit?: number;
  readonly icv?: number;
}
const lineFormat = ({ lns = 0, we = -1, grbit = 0, icv = 8 }: LineOpts = {}): Rec =>
  rec(0x1007, Uint8Array.of(0, 0, 0, 0, ...u16(lns, we, grbit, icv)));
const AUTO_LINE = lineFormat({ grbit: 9, icv: 0x4d });
const NO_LINE = lineFormat({ lns: 5, grbit: 8, icv: 0x4d });
const areaFormat = (icv: number, fls = 1, grbit = 0): Rec =>
  rec(0x100a, Uint8Array.of(...new Array<number>(8).fill(0), ...u16(fls, grbit, icv, 9)));
const AUTO_AREA = areaFormat(0x4e, 1, 1);
const markerFormat = (imk: number, grbit: number, fore: number, back: number, twips = 100): Rec =>
  rec(
    0x1009,
    Uint8Array.of(...new Array<number>(8).fill(0), ...u16(imk, grbit, fore, back, twips, 0)),
  );
/** A ShapePropsStream of `context` with the checksum Excel wrote, and its XML. */
const stream = (context: number, checksum: string, ln = ''): Rec => {
  const xml = ln
    ? new TextEncoder().encode(
        `<a:spPr xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">${ln}</a:spPr>`,
      )
    : new Uint8Array(0);
  return rec(
    0x08a4,
    Uint8Array.of(
      ...u16(0x08a4, 0, 0, 0, 0, 0, context, 0),
      ...bytes(checksum),
      ...u16(xml.length, 0),
      ...xml,
    ),
  );
};

const axis = (wType: number, body: ReadonlyArray<Rec>): Array<Rec> =>
  block(rec(0x101d, Uint8Array.of(...u16(wType), ...new Array<number>(16).fill(0))), body);
const axisLine = (id: number, ...format: ReadonlyArray<Rec>): Array<Rec> => [
  rec(0x1021, Uint8Array.of(...u16(id))),
  ...format,
];
const frame = (...body: ReadonlyArray<Rec>): Array<Rec> =>
  block(rec(0x1032, new Uint8Array(4)), body);
const PLOT_AREA = rec(0x1035, new Uint8Array(0));

interface Parts {
  readonly kind?: keyof typeof TYPES;
  /** Each series' records after its values: its DataFormats. */
  readonly series?: ReadonlyArray<ReadonlyArray<Rec>>;
  readonly chart?: ReadonlyArray<Rec>;
  readonly axes?: ReadonlyArray<Rec>;
  readonly varied?: boolean;
  /** The AI of each series' values, A1:A3 unless given. */
  readonly values?: Rec;
  /** The chart type record's own bytes. */
  readonly typeData?: ReadonlyArray<number>;
  /** Records after the chart type's, in its ChartFormat. */
  readonly group?: ReadonlyArray<Rec>;
  /** Records after the first axis group's. */
  readonly after?: ReadonlyArray<Rec>;
  /** The number format of its cells. */
  readonly cellFormat?: string;
  /** The workbook's fonts. */
  readonly fonts?: ReadonlyArray<XlsxFont>;
}
const TYPES = {
  bar: 0x1017,
  line: 0x1018,
  pie: 0x1019,
  area: 0x101a,
  scatter: 0x101b,
  radar: 0x103e,
  radarArea: 0x1040,
};
/**
 * A chart substream shaped as Excel writes one, each series over A1:A3, which
 * holds 7, 8 and 9; B1:B3 holds 1, 4 and 6.
 */
const chartOf = (parts: Parts): Chart => {
  const { kind = 'bar', series = [[]], chart = [], axes = [], varied, after = [] } = parts;
  const { group = [] } = parts;
  const typeData = Uint8Array.from(parts.typeData ?? new Array<number>(6).fill(0));
  const { values = chartRecords({ values: { r0: 0, r1: 2, c0: 0, c1: 0 } })[3]! } = parts;
  const chartFormat = Uint8Array.of(...new Array<number>(16).fill(0), varied ? 1 : 0, 0, 0, 0);
  const records = [
    ...block(rec(0x1002, new Uint8Array(16)), [
      ...chart,
      ...series.flatMap((formats) => block(rec(0x1003, new Uint8Array(12)), [values, ...formats])),
      ...block(rec(0x1041, new Uint8Array(18)), [
        ...axes,
        ...block(rec(0x1014, chartFormat), [rec(TYPES[kind], typeData), ...group]),
      ]),
      ...after,
    ]),
  ].map((r) => ({ type: r[0]! | (r[1]! << 8), data: r.subarray(4) }));
  const cells = [7, 8, 9, 1, 4, 6].map((v, i) => ({
    row: i % 3,
    column: Math.floor(i / 3),
    type: 'n' as const,
    rawValue: String(v),
  }));
  return parseBiffChart(records, { cells }, [], {
    ...(parts.cellFormat ? { cellFormat: () => parts.cellFormat } : {}),
    ...(parts.fonts ? { fonts: parts.fonts } : {}),
  })!;
};
const dataFormat = (
  body: ReadonlyArray<Rec>,
  { xi = 0xffff, yi = 0, iss = yi }: { xi?: number; yi?: number; iss?: number } = {},
): Array<Rec> => block(rec(0x1006, Uint8Array.of(...u16(xi, yi, iss, 0))), body);
const formatted = (kind: Parts['kind'], ...body: ReadonlyArray<Rec>) =>
  chartOf({ ...(kind ? { kind } : {}), series: [dataFormat(body)] }).series[0]!;

describe('the formats of an .xls chart', () => {
  it('smooths a line whose SerFmt says so (MS-XLS §2.4.251)', () => {
    const serFmt = (bits: number): Rec => rec(0x105d, Uint8Array.of(...u16(bits)));
    expect(formatted('line', serFmt(1)).smooth).toBe(true);
    expect(formatted('scatter', serFmt(1)).smooth).toBe(true);
    expect(formatted('line', serFmt(4))).not.toHaveProperty('smooth');
    expect(formatted('radar', serFmt(1))).not.toHaveProperty('smooth');
    // One of its own says so over the group's.
    const group = dataFormat([serFmt(1)]);
    expect(chartOf({ kind: 'line', group }).series[0]!.smooth).toBe(true);
    const own = [dataFormat([serFmt(0)])];
    expect(chartOf({ kind: 'line', group, series: own }).series[0]!.smooth).toBeUndefined();
  });

  it('rules an axis and its gridlines as their LineFormats say', () => {
    const chart = chartOf({
      axes: [
        ...axis(0, axisLine(0, lineFormat({ we: 1, icv: 0x0a }))),
        ...axis(1, [
          ...axisLine(0, AUTO_LINE),
          ...axisLine(1, lineFormat({ lns: 2, we: 0, icv: 0x33 })),
        ]),
      ],
    });
    expect(chart.catAxisLine).toEqual({ colorHex: 'FF0000', widthPt: 2 });
    // An automatic rule is a black hairline (12843-1.xls's gridlines; x9m).
    expect(chart.valAxisLine).toEqual({ colorHex: '000000', widthPt: 0.25 });
    expect(chart.gridLine).toEqual({ colorHex: 'FFCC00', widthPt: 1, dash: 'sysDash' });
  });

  it('reads the lines and bars a line group draws, automatic and stated', () => {
    // §2.4.68 CrtLine, id 0 drop lines and 1 high-low; §2.4.92 DropBar, up then down.
    const crtLine = (id: number, format: Rec): Array<Rec> => [
      rec(0x101c, Uint8Array.of(...u16(id))),
      format,
    ];
    const dropBar = (gap: number, ...body: ReadonlyArray<Rec>): Array<Rec> =>
      block(rec(0x103d, Uint8Array.of(...u16(gap))), body);
    const group = [
      ...dropBar(120, AUTO_LINE, AUTO_AREA),
      ...dropBar(120, lineFormat({ we: 0, icv: 0x0c }), areaFormat(0x0a)),
      ...crtLine(0, AUTO_LINE),
      ...crtLine(1, lineFormat({ we: 1, icv: 0x0a })),
    ];
    expect(chartOf({ kind: 'line', series: [[], []], group }).lineGroups).toEqual([
      {
        dropLine: { colorHex: '000000', widthPt: 0.25 },
        highLowLine: { colorHex: 'FF0000', widthPt: 2 },
        upDownBars: {
          gapPercent: 120,
          up: { fillHex: 'FFFFFF', line: { colorHex: '000000', widthPt: 0.25 } },
          down: { fillHex: 'FF0000', line: { colorHex: '0000FF', widthPt: 1 } },
        },
      },
    ]);
    expect(chartOf({ kind: 'line' }).lineGroups).toBeUndefined();
    // §2.4.68: drop lines are for line and area groups, series lines (id 2) for bars.
    expect(chartOf({ kind: 'bar', group }).lineGroups).toBeUndefined();
    const all = [...group, ...crtLine(2, AUTO_LINE)];
    const ruled = { colorHex: '000000', widthPt: 0.25 };
    expect(chartOf({ kind: 'bar', group: all }).lineGroups).toEqual([
      { of: 'bar', seriesLine: ruled },
    ]);
    expect(chartOf({ kind: 'area', group: all }).lineGroups).toEqual([
      { of: 'area', dropLine: ruled },
    ]);
  });

  it('reads a radar, its lines marked, and a filled one, its areas filled (§2.4.212, §2.4.213)', () => {
    const [formats, NAMED] = [
      [lineFormat({ we: 1, icv: 0x0a }), areaFormat(0x0c)],
      [1, 0, 0, 0],
    ];
    const of = (kind: 'radar' | 'radarArea', typeData = NAMED) =>
      chartOf({ kind, typeData, series: [dataFormat(formats)] });
    const lines = of('radar');
    expect(lines).toMatchObject({ type: 'radar', radarStyle: 'marker', lineMarkers: true });
    expect(lines.catTickLabelPos).toBeUndefined();
    expect(lines.series[0]).toMatchObject({ colorHex: 'FF0000', line: { widthPt: 2 } });
    const areas = of('radarArea');
    expect(areas).toMatchObject({ type: 'radar', radarStyle: 'filled' });
    expect(areas.lineMarkers).toBeUndefined();
    expect(areas.series[0]).toMatchObject({ colorHex: '0000FF' });
    // fRdrAxLab clear: its categories are not named.
    expect(of('radar', [0, 0, 0, 0]).catTickLabelPos).toBe('none');
  });

  it('rules the spokes of a radar as Excel does, and turns its value axis round', () => {
    const GRID = axisLine(1, AUTO_LINE);
    const RED = axisLine(0, lineFormat({ we: 1, icv: 0x0a }));
    // §2.4.341 ValueRange, all of it automatic; fReversed is its flag 0x40.
    const range = (flags: number): Rec =>
      rec(0x101f, Uint8Array.of(...new Array<number>(40).fill(0), ...u16(flags)));
    const of = (cat: ReadonlyArray<Rec>, val: ReadonlyArray<Rec>) =>
      chartOf({ kind: 'radar', typeData: [1, 0, 0, 0], axes: [...axis(0, cat), ...axis(1, val)] });
    const auto = axisLine(0, AUTO_LINE);
    expect(of(auto, auto).radarSpokes).toBeUndefined();
    expect(of([...auto, ...GRID], auto).radarSpokes).toBe(true);
    expect(of(auto, RED).radarSpokes).toBe(true);
    expect(of(auto, [range(0x1f), ...auto]).valAxisReversed).toBeUndefined();
    expect(of(auto, [range(0x5f), ...auto]).valAxisReversed).toBe(true);
  });

  it('turns and thins its category labels as Tick and CatSerRange state', () => {
    const tick = (flags: number, trot: number): Rec =>
      rec(
        0x101e,
        Uint8Array.of(2, 0, 3, 1, ...new Array<number>(20).fill(0), ...u16(flags, 0x4d, trot)),
      );
    const range = (every: number): Rec => rec(0x1020, Uint8Array.of(...u16(1, every, 1, 0)));
    const catLab = (automatic: boolean): Rec =>
      rec(0x0856, Uint8Array.of(...u16(0x0856, 0, 100, 2, automatic ? 1 : 0, 0)));
    const names = (...body: ReadonlyArray<Rec>) => {
      const { catLabelAngleDeg, catLabelStep } = chartOf({ axes: axis(0, body) });
      return [catLabelAngleDeg, catLabelStep];
    };
    expect(names(tick(0, 45))).toEqual([45, undefined]);
    // 91 to 180 turn the other way.
    expect(names(tick(0, 135))).toEqual([-45, undefined]);
    // rot of 2 and 3: upright, read from the foot and from the head.
    expect(names(tick(2 << 2, 0))).toEqual([90, undefined]);
    expect(names(tick(3 << 2, 0))).toEqual([-90, undefined]);
    // fAutoRot: the application's choice.
    expect(names(tick(0x20, 45))).toEqual([undefined, undefined]);
    // The step is the author's where CatLab says so, or no CatLab denies it.
    expect(names(range(3), catLab(false))).toEqual([undefined, 3]);
    expect(names(range(1), catLab(false))).toEqual([undefined, 1]);
    expect(names(range(3), catLab(true))).toEqual([undefined, undefined]);
    expect(names(range(3))).toEqual([undefined, 3]);
    expect(names(range(1))).toEqual([undefined, undefined]);
  });

  it('marks its axes as Tick, CatSerRange, ValueRange and AxisLine state', () => {
    const tick = (major: number, minor: number): Rec =>
      rec(0x101e, Uint8Array.of(major, minor, 3, 1, ...new Array<number>(26).fill(0)));
    const range = rec(0x1020, Uint8Array.of(...u16(1, 1, 2, 1)));
    /** The minor unit of 4, stated or left automatic. */
    const values = (flags: number): Rec => {
      const data = new Uint8Array(42);
      new DataView(data.buffer).setFloat64(24, 4, true);
      data[40] = flags;
      return rec(0x101f, data);
    };
    const minorRule = axisLine(2, lineFormat({ icv: 10 }));
    const chart = chartOf({
      axes: [
        ...axis(0, [range, tick(2, 0)]),
        ...axis(1, [values(0x17), tick(3, 1), ...axisLine(0, AUTO_LINE), ...minorRule]),
      ],
    });
    expect(chart.catAxisMarks).toEqual({ major: 'out', markSkip: 2 });
    expect(chart.valAxisMarks).toMatchObject({
      major: 'cross',
      minor: 'in',
      minorUnit: 4,
      minorGridLine: { colorHex: 'FF0000' },
    });
    // Automatic: no unit of its own, no marks, and the lighter grey.
    const plain = chartOf({
      axes: axis(1, [
        values(0x1f),
        tick(0, 0),
        ...axisLine(2, lineFormat({ icv: 8 })),
        stream(2, 'be4a01a8'),
      ]),
    });
    expect(plain.catAxisMarks).toBeUndefined();
    expect(plain.valAxisMarks).toEqual({
      minorGridLine: expect.objectContaining({ colorHex: 'BCBCBC' }),
    });
  });

  it('scales its categories by date as AxcExt states (§2.4.9)', () => {
    const values = { r0: 0, r1: 2, c0: 0, c1: 0 };
    const categories = chartRecords({ values, categories: { ...values, c0: 1, c1: 1 } })[4]!;
    // catMin, catMax, catMajor, duMajor, catMinor, duMinor, duBase, catCrossDate, flags.
    const dates = (flags: number, cellFormat?: string, numbers = [2, 9, 3, 1, 1, 0, 0, 0]) => {
      const axcExt = rec(0x1062, Uint8Array.of(...u16(...numbers, flags)));
      const { dateAxis, catAxisIsText } = chartOf({
        kind: 'line',
        series: [[categories]],
        axes: axis(0, [axcExt]),
        ...(cellFormat ? { cellFormat } : {}),
      });
      return catAxisIsText ? 'text' : dateAxis;
    };
    const [AUTO, DATE, FIND] = [0x0f, 0x10, 0x80];
    const held = { serials: [1, 4, 6], numberFormat: 'm/d/yy' };
    expect(dates(DATE, 'm/d/yy')).toEqual({
      ...held,
      baseUnit: 'days',
      majorUnit: { count: 3, unit: 'months' },
      min: 2,
      max: 9,
    });
    expect(dates(AUTO | 0x20 | DATE | FIND, 'm/d/yy')).toEqual(held);
    // One that finds out for itself goes by its cells; one of dates does not.
    expect(dates(AUTO | 0x20 | FIND, 'm/d/yy')).toEqual(held);
    expect(dates(AUTO | 0x20 | FIND)).toBeUndefined();
    expect(dates(AUTO | 0x20 | DATE)).toMatchObject({ serials: [1, 4, 6] });
    expect(dates(AUTO | 0x20, 'm/d/yy')).toBe('text');
    expect(dates(AUTO | 0x20)).toBeUndefined();
  });

  it('tells a deleted axis from one that only hides its line', () => {
    // x9l's c:delete writes the axis's LineFormat with fAxisOn clear; x9o's
    // a:noFill writes it set, and Excel prints that axis's labels.
    const line = (grbit: number) =>
      chartOf({ axes: axis(1, axisLine(0, lineFormat({ lns: 5, grbit, icv: 0x4d }))) });
    expect(line(0x08)).toMatchObject({ valAxisLine: { none: true }, valAxisDeleted: true });
    expect(line(0x0c).valAxisLine).toEqual({ none: true });
    expect(line(0x0c).valAxisDeleted).toBeUndefined();
  });

  it('greys a line only where an empty ShapePropsStream says it is automatic', () => {
    // Excel 2007 and later write an automatic rule as a black hairline and an
    // empty stream, and print it 898989 as wide as the theme's first line.
    const black = lineFormat({ icv: 8 });
    const ruled = (...streams: ReadonlyArray<Rec>) =>
      chartOf({ axes: axis(1, [...axisLine(1, black), ...streams]) }).gridLine;
    expect(ruled(stream(1, 'be4a01a8'))).toEqual({ colorHex: '898989', widthPt: 0.75 });
    // No stream, one for the axis's own line, or one whose checksum is of
    // another LineFormat: the record stands.
    const stated = { colorHex: '000000', widthPt: 0.25 };
    expect(ruled()).toEqual(stated);
    expect(ruled(stream(0, 'be4a01a8'))).toEqual(stated);
    expect(ruled(stream(1, 'be4a01a9'))).toEqual(stated);
  });

  it('rules a bar as its stream states, where the automatic outline is none', () => {
    // x9l's twelfth chart: blue dashes about bars a modern file leaves unruled.
    const ln =
      '<a:ln w="19050"><a:solidFill><a:srgbClr val="0070C0"/></a:solidFill><a:prstDash val="sysDash"/></a:ln>';
    const ruled = formatted(
      'bar',
      AUTO_LINE,
      AUTO_AREA,
      rec(0x1066, new Uint8Array(8)),
      stream(0, '00000000', ln),
    );
    expect(ruled.line).toEqual({ colorHex: '0070C0', widthPt: 1.5, dash: 'sysDash' });
  });

  it('takes the exact line a ShapePropsStream restates', () => {
    // x9l's minor gridlines: a:ln of 0.5 pt FFC000, whose LineFormat can only
    // say a hairline of the palette's FFCC00.
    const ln = '<a:ln w="6350"><a:solidFill><a:srgbClr val="FFC000"/></a:solidFill></a:ln>';
    const line = rec(0x1007, bytes('ffcc00000000ffff00003300'));
    const chart = chartOf({ axes: axis(1, [...axisLine(1, line), stream(1, 'c2f98311', ln)]) });
    expect(chart.gridLine).toEqual({ colorHex: 'FFC000', widthPt: 0.5 });
  });

  it('rules and fills the chart and the plot as their Frames say, and neither without one', () => {
    const chart = chartOf({
      chart: frame(lineFormat({ lns: 1, we: 1, icv: 0x39 }), areaFormat(0x1a)),
      axes: [PLOT_AREA, ...frame(lineFormat({ we: 0, icv: 0x0a }), areaFormat(0x2a, 0))],
    });
    expect(chart).toMatchObject({
      frameFillHex: 'FFFFCC',
      frameLineHex: '339966',
      frameLineWidthPt: 2,
      frameLineDash: 'lgDash',
      plotLine: { colorHex: 'FF0000', widthPt: 1 },
    });
    expect(chart.plotFillHex).toBeUndefined();
    const automatic = chartOf({ chart: frame(AUTO_LINE, AUTO_AREA) });
    expect(automatic).toMatchObject({
      frameFillHex: 'FFFFFF',
      frameLineHex: '000000',
      frameLineWidthPt: 0.25,
    });
    const bare = chartOf({});
    expect(bare.frameFillHex).toBeUndefined();
    expect(bare.frameLineHex).toBeUndefined();
  });

  it('strokes a line series in its LineFormat’s colour, width and dash', () => {
    const { line, colorHex } = formatted('line', lineFormat({ lns: 3, we: 2, icv: 0x0a }));
    expect(colorHex).toBe('FF0000');
    expect(line).toEqual({ colorHex: 'FF0000', widthPt: 3, dash: 'lgDashDot' });
    expect(formatted('line', NO_LINE).line).toEqual({ none: true });
  });

  it('colours what is automatic by the series’ place in the plot order', () => {
    // x9m and x9n: lines from the palette's 32 on, wrapping past 62 to 8;
    // fills from its 24 on, wrapping past 63 to 8, each outlined in black.
    const line = (iss: number) =>
      chartOf({ kind: 'line', series: [dataFormat([AUTO_LINE], { iss })] }).series[0];
    const fill = (iss: number) =>
      chartOf({ series: [dataFormat([AUTO_LINE, AUTO_AREA], { iss })] }).series[0];
    expect([0, 1, 7, 31, 38].map((iss) => line(iss)?.colorHex)).toEqual([
      '000080',
      'FF00FF',
      '0000FF',
      '000000',
      '00FFFF',
    ]);
    expect([0, 1, 7, 39, 40, 55].map((iss) => fill(iss)?.colorHex)).toEqual([
      '9999FF',
      '993366',
      'CCCCFF',
      '333333',
      '000000',
      '808080',
    ]);
    expect(line(0)?.line).toEqual({ colorHex: '000080', widthPt: 1 });
    expect(fill(0)?.line).toEqual({ colorHex: '000000', widthPt: 1 });
    // x9p: a series whose DataFormat holds no format at all is as automatic.
    expect(formatted('bar').colorHex).toBe('9999FF');
  });

  it('marks a series’ points as its MarkerFormat says', () => {
    const marker = (m: Rec) => formatted('line', AUTO_LINE, m).marker;
    // x9p's two: a square with no interior, a circle with no border.
    expect(marker(markerFormat(1, 0x10, 0x0a, 0x0b, 200))).toEqual({
      symbol: 'square',
      sizePt: 10,
      noFill: true,
      line: { colorHex: 'FF0000', widthPt: 1 },
    });
    expect(marker(markerFormat(8, 0x20, 0x0a, 0x0b, 140))).toEqual({
      symbol: 'circle',
      sizePt: 7,
      fillHex: '00FF00',
      line: { none: true },
    });
    expect(marker(markerFormat(0, 0, 0x0a, 0x0b))).toEqual({ symbol: 'none' });
  });

  it('marks an automatic series in its own symbol and colour, whatever its line’s', () => {
    // x9p's red 3 pt line kept the automatic 000080 diamond in its legend.
    const series = formatted(
      'line',
      lineFormat({ we: 2, icv: 0x0a }),
      markerFormat(0, 1, 0x4d, 0x4d),
    );
    expect(series.marker).toMatchObject({ symbol: 'diamond', sizePt: 5, fillHex: '000080' });
    const symbols = Array.from(
      { length: 10 },
      (_, iss) =>
        chartOf({ kind: 'line', series: [dataFormat([], { iss })] }).series[0]!.marker!.symbol,
    );
    expect(symbols).toEqual([
      'diamond',
      'square',
      'triangle',
      'x',
      'star',
      'circle',
      'plus',
      'dot',
      'dash',
      'diamond',
    ]);
  });

  it('colours the slices of a varied pie in turn, and one point as its own DataFormat says', () => {
    const point = dataFormat([areaFormat(0x0a)], { xi: 1 });
    const pie = (varied: boolean) =>
      chartOf({
        kind: 'pie',
        varied,
        series: [[...dataFormat([AUTO_LINE, AUTO_AREA]), ...point]],
      }).series[0]!;
    expect(pie(true).pointColors).toEqual([
      { idx: 0, colorHex: '9999FF' },
      { idx: 1, colorHex: 'FF0000' },
      { idx: 2, colorHex: 'FFFFCC' },
    ]);
    // x9p's pie with fVaried clear printed every slice in the first colour.
    expect(pie(false)).toMatchObject({
      colorHex: '9999FF',
      pointColors: [{ idx: 1, colorHex: 'FF0000' }],
    });
  });
});

describe('the groups and axes of an .xls chart', () => {
  const f64 = (n: number): Array<number> => [...new Uint8Array(new Float64Array([n]).buffer)];
  const valueRange = (ends: ReadonlyArray<number>, flags: number): Rec =>
    rec(0x101f, Uint8Array.of(...ends.flatMap((n) => f64(n)), ...u16(flags)));
  const catRange = (flags: number): Rec => rec(0x1020, Uint8Array.of(...u16(1, 1, 1, flags)));
  const ifmt = (id: number): Rec => rec(0x104e, Uint8Array.of(...u16(id)));
  const title = (what: number, text: string): Array<Rec> =>
    block(rec(0x1025, new Uint8Array(32)), [
      rec(0x100d, Uint8Array.of(0, 0, text.length, 0, ...Buffer.from(text, 'latin1'))),
      rec(0x1027, Uint8Array.of(...u16(what, 0, 0))),
    ]);
  const inGroup = (id: number): Rec => rec(0x1045, Uint8Array.of(...u16(id)));
  const group = (id: number, type: number, data: ReadonlyArray<number>): Array<Rec> =>
    block(rec(0x1014, Uint8Array.of(...new Array<number>(18).fill(0), ...u16(id))), [
      rec(type, Uint8Array.from(data)),
    ]);
  const axisParent = (iax: number, ...body: ReadonlyArray<Rec>): Array<Rec> =>
    block(rec(0x1041, Uint8Array.of(...u16(iax), ...new Array<number>(16).fill(0))), body);

  it('plots a series of the second axis group against an axis of its own', () => {
    // 12843-1.xls: shares of 65 to 85 % by 2.5 beside counts in the millions.
    const chart = chartOf({
      kind: 'line',
      series: [[inGroup(1)], [inGroup(0)]],
      axes: [
        ...axis(1, [valueRange([2e6, 9e6, 1e6, 0, 0], 0x0118), ifmt(3)]),
        ...title(2, 'Lines'),
      ],
      after: axisParent(
        1,
        ...axis(1, [valueRange([0.65, 0.85, 0.025, 0.01, 0], 0x0118), ifmt(10)]),
        ...title(2, 'Share'),
        ...group(1, TYPES.line, [0, 0]),
      ),
    });
    expect(chart).toMatchObject({
      type: 'line',
      valAxisMin: 2e6,
      valAxisMax: 9e6,
      valAxisMajorUnit: 1e6,
      numberFormat: '#,##0',
      valAxisTitle: 'Lines',
      secondaryValAxisMin: 0.65,
      secondaryValAxisMax: 0.85,
      secondaryValAxisMajorUnit: 0.025,
      secondaryNumberFormat: '0.00%',
      secondaryValAxisTitle: 'Share',
    });
    // The first group's series first, however the file orders them.
    expect(chart.series.map((s) => s.secondaryAxis)).toEqual([undefined, true]);
  });

  it('draws a combo’s lines over its bars, whichever stands first', () => {
    const chart = chartOf({
      kind: 'line',
      series: [[inGroup(0)], [inGroup(1)]],
      axes: group(1, TYPES.bar, [0, 0, 100, 0, 0, 0]),
    });
    expect(chart).toMatchObject({ type: 'bar', lineMarkers: true });
    expect(chart.series.map((s) => s.type)).toEqual([undefined, 'line']);
  });

  it('reads how each group beside the chart’s own stacks', () => {
    const chart = chartOf({
      kind: 'bar',
      series: [[inGroup(0)], [inGroup(1)], [inGroup(2)]],
      axes: group(1, TYPES.line, [1, 0]),
      after: axisParent(1, ...axis(1, []), ...group(2, TYPES.bar, [0, 0, 80, 0, 6, 0])),
    });
    expect(chart.groups).toEqual([
      { type: 'line', grouping: 'stacked' },
      { type: 'bar', secondaryAxis: true, grouping: 'percentStacked', gapPercent: 80 },
    ]);
  });

  it('reads which way the axes of a scatter and of the second axis group run', () => {
    const back = [valueRange([0, 0, 0, 0, 0], 0x015f)];
    const scatter = chartOf({ kind: 'scatter', axes: [...axis(0, back), ...axis(1, [])] });
    expect(scatter).toMatchObject({ catAxisReversed: true });
    expect(scatter).not.toHaveProperty('valAxisReversed');
    const second = chartOf({
      kind: 'line',
      series: [[inGroup(0)], [inGroup(1)]],
      after: axisParent(1, ...axis(1, back), ...group(1, TYPES.line, [0, 0])),
    });
    expect(second).toMatchObject({ secondaryValAxisReversed: true });
    expect(second).not.toHaveProperty('valAxisReversed');
  });

  it('reads where its second value axis stands and which way that group runs', () => {
    // CatSerRange's flags as LibreOffice writes them of our probe ch23: 1 between, 2 crossed
    // at the last category, 4 backwards; Tick's tlt 1 is low, 0 none and 2 high.
    const tick = (tlt: number): Rec =>
      rec(0x101e, Uint8Array.of(2, 0, tlt, 1, ...new Array<number>(26).fill(0)));
    const said = (first: number, second: number, tlt = 3) => {
      const chart = chartOf({
        kind: 'line',
        series: [[inGroup(0)], [inGroup(1)]],
        axes: [...axis(0, [catRange(first)]), ...axis(1, [])],
        after: axisParent(
          1,
          ...axis(0, [catRange(second)]),
          ...axis(1, [tick(tlt)]),
          ...group(1, TYPES.line, [0, 0]),
        ),
      });
      return [
        chart.secondaryValAxisCrosses,
        chart.secondaryCatAxisReversed,
        chart.secondaryValTickLabelPos,
      ];
    };
    expect(said(1, 3)).toEqual([undefined, undefined, undefined]);
    expect(said(1, 1)).toEqual(['autoZero', undefined, undefined]);
    expect(said(5, 3, 1)).toEqual([undefined, false, 'low']);
    expect(said(5, 7, 2)).toEqual([undefined, undefined, 'high']);
    expect(said(1, 7, 0)).toEqual([undefined, true, 'none']);
  });

  it('counts no trendlines and error bars among its series, which they are too', () => {
    const chart = chartOf({
      series: [[], [rec(0x104b, new Uint8Array(28))], [rec(0x105b, new Uint8Array(14))]],
    });
    expect(chart.series).toHaveLength(1);
  });

  it('takes the ends, the step and the crossing an axis fixes, and no automatic one', () => {
    const scaled = (flags: number) =>
      chartOf({ axes: axis(1, [valueRange([10, 90, 20, 5, 30], flags)]) });
    expect(scaled(0x0100)).toMatchObject({
      valAxisMin: 10,
      valAxisMax: 90,
      valAxisMajorUnit: 20,
      catAxisCrosses: 30,
    });
    expect(scaled(0x011f)).not.toHaveProperty('valAxisMin');
    expect(scaled(0x011f)).not.toHaveProperty('valAxisMajorUnit');
    expect(scaled(0x011f)).not.toHaveProperty('catAxisCrosses');
    expect(scaled(0x011f)).not.toHaveProperty('valAxisLogBase');
    // A logarithmic axis states them as powers of ten.
    const logged = (flags: number) =>
      chartOf({ axes: axis(1, [valueRange([-1, 3, 2, 1, 1], flags)]) });
    expect(logged(0x0120)).toMatchObject({
      valAxisLogBase: 10,
      valAxisMin: 0.1,
      valAxisMax: 1000,
      valAxisMajorUnit: 100,
      catAxisCrosses: 10,
    });
    expect(logged(0x013f)).toMatchObject({ valAxisLogBase: 10 });
    expect(logged(0x013f)).not.toHaveProperty('valAxisMin');
    expect(scaled(0x0190).catAxisCrosses).toBe('max');
    const categories = (flags: number, tlt: number) =>
      chartOf({
        axes: axis(0, [catRange(flags), rec(0x101e, Uint8Array.of(2, 0, tlt, 1))]),
      });
    expect(categories(0x07, 1)).toMatchObject({
      valAxisCrosses: 'max',
      catAxisReversed: true,
      catTickLabelPos: 'low',
    });
    expect(categories(0x01, 3)).not.toHaveProperty('catTickLabelPos');
  });

  it('stands bars and a pie in space, as Chart3d says (§2.4.46)', () => {
    const solid = (...fields: ReadonlyArray<number>): Rec =>
      rec(0x103a, Uint8Array.of(...u16(...fields)));
    // Turned 20, from 15 above, 80 % deep with a gap of 40 %.
    const seen = solid(20, 15, 30, 100, 80, 40, 0x16);
    const group = [seen];
    expect(chartOf({ group }).bar3D).toEqual({
      rotX: 15,
      rotY: 20,
      depthPercent: 80,
      gapDepth: 40,
    });
    expect(chartOf({ group: [solid(0, -20, 0, 0, 5, 0, 0)] }).bar3D).toMatchObject({
      rotX: -20,
      depthPercent: 20,
    });
    const pie = chartOf({ kind: 'pie', group: [solid(90, 30, 0, 0, 100, 0, 0)] });
    expect(pie.pie3D).toEqual({ rotX: 30, rotY: 90 });
    expect(chartOf({}).bar3D).toBeUndefined();
    // The walls and the floor stand among the axes' lines (§2.4.12 AxisLine, id 3).
    const axes = [
      ...axis(0, axisLine(3, lineFormat({ icv: 0x17 }), areaFormat(0x16))),
      ...axis(1, axisLine(3, AUTO_LINE, AUTO_AREA)),
    ];
    const wall = { fillHex: 'C0C0C0', line: { colorHex: '808080', widthPt: 0.25 } };
    expect(chartOf({ group, axes })).toMatchObject({ backWall: wall, sideWall: wall, floor: {} });
    expect(chartOf({ axes })).not.toHaveProperty('backWall');
  });

  it('gives 3-D bars the shapes of Chart3DBarShape, the group’s and a series’ own (§2.4.47)', () => {
    const shape = (riser: number, taper: number) => rec(0x105f, Uint8Array.of(riser, taper));
    const group = [
      rec(0x103a, Uint8Array.of(...u16(20, 15, 30, 100, 100, 150, 0x16))),
      ...dataFormat([shape(1, 1)]),
    ];
    const chart = chartOf({ series: [[], dataFormat([shape(0, 2)], { yi: 1 })], group });
    expect(chart.bar3D!.shape).toBe('cone');
    expect(chart.series.map((s) => s.barShape)).toEqual([undefined, 'pyramidToMax']);
    expect(chart.undrawn).toBeUndefined();
  });

  it('labels an axis that states no format in its values’ own', () => {
    const linked = chartRecords({ values: { r0: 0, r1: 2, c0: 0, c1: 0 } })[3]!.slice();
    linked[8] = 9;
    const series = [[...dataFormat([AUTO_LINE])]];
    expect(chartOf({ series, axes: axis(1, [ifmt(0)]) })).not.toHaveProperty('numberFormat');
    expect(chartOf({ series, values: linked, axes: axis(1, []) }).numberFormat).toBe('0%');
  });

  it('stacks, spaces and turns a group as its type record says', () => {
    // −100 and 50, stacked to 100 %, lying: as Excel writes x9l's third chart.
    expect(chartOf({ typeData: [0x9c, 0xff, 50, 0, 0x07, 0] })).toMatchObject({
      barDir: 'bar',
      grouping: 'percentStacked',
      overlapPercent: 100,
      gapPercent: 50,
    });
    expect(chartOf({ kind: 'area', typeData: [1, 0] }).grouping).toBe('stacked');
    expect(chartOf({ kind: 'pie', typeData: [30, 0, 60, 0, 0, 0] })).toMatchObject({
      firstSliceAngle: 30,
      doughnut: true,
      holePercent: 60,
    });
  });

  it('titles the chart and its axes', () => {
    const chart = chartOf({
      chart: title(1, 'Lines in use'),
      axes: [...title(2, 'Count'), ...title(3, 'Month')],
    });
    expect(chart).toMatchObject({
      title: 'Lines in use',
      valAxisTitle: 'Count',
      catAxisTitle: 'Month',
    });
  });

  it('plots a scatter’s points at the x’s its categories range holds', () => {
    const xs = chartRecords({
      values: { r0: 0, r1: 2, c0: 0, c1: 0 },
      categories: { r0: 0, r1: 2, c0: 1, c1: 1 },
    })[4]!;
    const chart = chartOf({ kind: 'scatter', series: [[xs]] });
    expect(chart.series[0]).toMatchObject({ values: [7, 8, 9], xValues: [1, 4, 6] });
  });
});

describe('one point’s own formats in an .xls chart', () => {
  it('reads the line, the marker and the explosion a point’s DataFormat states', () => {
    // x9l's smooth line: its third point's stretch green, its marker a red disc.
    const point = dataFormat(
      [lineFormat({ we: 2, icv: 0x39 }), markerFormat(8, 0, 0x08, 0x0a, 200)],
      { xi: 2 },
    );
    const plain = dataFormat([AUTO_LINE], { xi: 1 });
    const line = chartOf({
      kind: 'line',
      series: [[...dataFormat([AUTO_LINE]), ...plain, ...point]],
    }).series[0]!;
    expect(line.pointLines).toEqual([{ idx: 2, line: { colorHex: '339966', widthPt: 3 } }]);
    expect(line.pointMarkers).toEqual([
      {
        idx: 2,
        marker: {
          symbol: 'circle',
          sizePt: 10,
          fillHex: 'FF0000',
          line: { colorHex: '000000', widthPt: 1 },
        },
      },
    ]);
    const pieFormat = (percent: number): Rec => rec(0x100b, Uint8Array.of(...u16(percent)));
    const pie = chartOf({
      kind: 'pie',
      series: [
        [
          ...dataFormat([AUTO_LINE, AUTO_AREA, pieFormat(0)]),
          ...dataFormat([AUTO_LINE, AUTO_AREA, pieFormat(20)], { xi: 2 }),
        ],
      ],
    }).series[0]!;
    expect(pie.pointExplosions).toEqual([{ idx: 2, percent: 20 }]);
    expect(pie.pointLines).toBeUndefined();
  });

  it('sets each text in the size, the weight, the face and the colour of its records', () => {
    const fonts = [
      { name: 'Arial', sizePt: 10 },
      { name: 'Verdana', sizePt: 14, bold: true, italic: true },
      { name: 'Arial', sizePt: 8 },
    ];
    // A Text or a Tick: its colour, whether that is automatic, and its place in the palette.
    const said = (type: number, length: number, auto: number, icv: number): Rec => {
      const data = new Uint8Array(length);
      data.set([auto, 0, ...u16(icv)], 24);
      return rec(type, data);
    };
    const inFont = (index: number): Rec => rec(0x1026, Uint8Array.of(...u16(index)));
    const chart = chartOf({
      fonts,
      axes: [
        ...block(rec(0x101d, Uint8Array.of(...u16(0), ...new Array<number>(16).fill(0))), [
          said(0x101e, 30, 0, 0x0b),
          inFont(2),
        ]),
        ...block(rec(0x101d, Uint8Array.of(...u16(1), ...new Array<number>(16).fill(0))), []),
      ],
      after: [
        ...block(said(0x1025, 32, 1, 0x0b), [
          inFont(1),
          rec(0x100d, Uint8Array.of(0, 0, 1, 0, 0x54)),
          rec(0x1027, Uint8Array.of(1, 0, 0, 0, 0, 0)),
        ]),
      ],
    });
    expect(chart.text?.title).toEqual({
      family: 'Verdana',
      sizePt: 14,
      bold: true,
      italic: true,
      colorHex: '000000',
    });
    expect(chart.text?.catAxis).toEqual({ family: 'Arial', sizePt: 8, colorHex: '00FF00' });
    // Nothing said: the workbook's first font, black.
    expect(chart.text?.valAxis).toEqual({ family: 'Arial', sizePt: 10, colorHex: '000000' });
  });

  it('has the data table of its Dat, and no legend for it', () => {
    // 12843-1.xls: a Dat holding the table's own Legend, and no chart legend.
    const table = (grbit: number) =>
      block(rec(0x1063, Uint8Array.of(...u16(grbit))), [rec(0x1015, new Uint8Array(20))]);
    const flagsOf = (grbit: number) => {
      const chart = chartOf({ after: table(grbit) });
      expect(chart.hasLegend).toBe(false);
      const { rowRules, columnRules, outline, keys } = chart.dataTable!;
      return [rowRules, columnRules, outline, keys];
    };
    expect(chartOf({ axes: [] }).dataTable).toBeUndefined();
    expect(flagsOf(0x01)).toEqual([true, false, false, false]);
    expect(flagsOf(0x02)).toEqual([false, true, false, false]);
    expect(flagsOf(0x04)).toEqual([false, false, true, false]);
    expect(flagsOf(0x0f)).toEqual([true, true, true, true]);
  });
});

describe('the bars below zero of an .xls chart', () => {
  it('are turned round where their AreaFormat says so, to its second colour', () => {
    const inverted = (back: number) =>
      rec(0x100a, Uint8Array.of(...new Array<number>(8).fill(0), ...u16(1, 2, 0x0a, back)));
    const white = formatted('bar', AUTO_LINE, inverted(9));
    expect(white.invertsNegative).toBe(true);
    expect(white.negativeHex).toBeUndefined();
    const green = formatted('bar', AUTO_LINE, inverted(0x0b));
    expect(green.negativeHex).toBe('00FF00');
    expect(formatted('bar', AUTO_LINE, areaFormat(0x0a)).invertsNegative).toBeUndefined();
    const point = chartOf({
      series: [
        [
          ...dataFormat([AUTO_LINE, areaFormat(0x0a)]),
          ...dataFormat([AUTO_LINE, inverted(9)], { xi: 1 }),
        ],
      ],
    }).series[0]!;
    expect(point.invertsNegative).toBeUndefined();
    expect(point.pointInverts).toEqual([{ idx: 1, inverts: true }]);
  });
});

describe('the boxes and the entries of an .xls chart', () => {
  const legend = (...body: ReadonlyArray<Rec>): Array<Rec> =>
    block(rec(0x1015, new Uint8Array(20)), body);
  const exception = (iss: number, flags = 1): Rec => rec(0x1043, Uint8Array.of(...u16(iss, flags)));

  it('stands its legend and its titles in the Frames they hold, automatic ones white and ruled', () => {
    const titled = (what: number, ...body: ReadonlyArray<Rec>): Array<Rec> =>
      block(rec(0x1025, new Uint8Array(32)), [
        rec(0x100d, Uint8Array.of(0, 0, 1, 0, 0x41)),
        rec(0x1027, Uint8Array.of(...u16(what, 0, 0))),
        ...body,
      ]);
    const { boxes } = chartOf({
      group: legend(...frame(AUTO_LINE, AUTO_AREA)),
      chart: titled(1, ...frame(lineFormat({ we: 1, icv: 0x0a }), areaFormat(0x2a, 0))),
      axes: [...titled(2, ...frame(NO_LINE, areaFormat(0x2a, 0))), ...titled(3)],
    });
    expect(boxes).toEqual({
      legend: { fillHex: 'FFFFFF', line: { colorHex: '000000', widthPt: 0.25 } },
      title: { line: { colorHex: 'FF0000', widthPt: 2 } },
    });
    expect(chartOf({ group: legend() }).boxes).toBeUndefined();
  });

  it('leaves out of its legend what a LegendException deletes (§2.4.153)', () => {
    const whole = chartOf({
      group: legend(),
      series: [[], [exception(0xffff)], [exception(0xffff, 2)]],
    });
    expect(whole.legendEntries).toEqual([{ idx: 1, deleted: true }]);
    const pie = chartOf({ kind: 'pie', varied: true, group: legend(), series: [[exception(2)]] });
    expect(pie.legendEntries).toEqual([{ idx: 2, deleted: true }]);
    expect(chartOf({ group: legend() }).legendEntries).toBeUndefined();
  });
});

describe('the outlines a chart draws', () => {
  const measure = (text: string, sizePt: number): number => text.length * sizePt * 0.5;
  const series = (line: NonNullable<Chart['series'][number]['line']>): Chart['series'] => [
    { name: 'S', values: [3, 5, 2], colorHex: '9999FF', line },
  ];
  const chart = (
    type: Chart['type'],
    line: NonNullable<Chart['series'][number]['line']>,
  ): Chart => ({
    type,
    categories: ['a', 'b', 'c'],
    series: series(line),
    hasLegend: true,
  });
  const rule = { colorHex: '0070C0', widthPt: 1.5 };
  const sceneOf = (drawn: Chart) => buildChartScene(drawn, 300, 200, measure)!;

  it('rules round an area, a slice and their legend keys as the series says', () => {
    const area = sceneOf(chart('area', rule));
    expect(area.polygons?.[0]).toMatchObject({ strokeHex: '0070C0', widthPt: 1.5 });
    const pie = sceneOf(chart('pie', rule));
    expect(pie.wedges.map((w) => [w.strokeHex, w.strokeWidthPt])).toEqual([
      ['0070C0', 1.5],
      ['0070C0', 1.5],
      ['0070C0', 1.5],
    ]);
    expect(sceneOf(chart('pie', { none: true })).wedges[0]).not.toHaveProperty('strokeHex');
    for (const scene of [area, pie, sceneOf(chart('bar', rule))]) {
      expect(scene.rects.at(-1)).toMatchObject({ strokeHex: '0070C0', strokeWidthPt: 1.5 });
    }
  });

  it('strokes the stretch to a point, and rules its slice, as the point says', () => {
    const points = [{ idx: 2, line: { colorHex: '00B050', widthPt: 3 } }];
    const drawn = (type: Chart['type'], line: NonNullable<Chart['series'][number]['line']>) => {
      const base = chart(type, line);
      const pointed = base.series.map((s) => ({ ...s, pointLines: points }));
      return sceneOf({ ...base, hasLegend: false, series: pointed });
    };
    const joined = drawn('line', rule).polylines.filter((l) => l.widthPt > 1);
    expect(joined.map((l) => [l.strokeHex, l.widthPt, l.points.length])).toEqual([
      ['9999FF', 1.5, 2],
      ['00B050', 3, 2],
    ]);
    expect(joined[1]!.points[0]).toEqual(joined[0]!.points[1]);
    // LIBRE_OFFICE-100610-0.pptx: a pie's series states no line, its slices white.
    expect(drawn('pie', { none: true }).wedges.map((w) => w.strokeHex)).toEqual([
      undefined,
      undefined,
      '00B050',
    ]);
  });

  it('draws a hollow marker in its outline alone', () => {
    const scene = sceneOf({
      type: 'line',
      categories: ['a'],
      lineMarkers: true,
      hasLegend: false,
      series: [
        { values: [3], marker: { symbol: 'circle', sizePt: 8, noFill: true, line: rule } },
        { values: [5], marker: { symbol: 'square', sizePt: 8, noFill: true, line: rule } },
      ],
    });
    const marks = [...(scene.polygons ?? []), ...(scene.marks ?? [])];
    expect(scene.wedges).toEqual([]);
    expect(marks).toHaveLength(2);
    for (const mark of marks) {
      expect(mark).toMatchObject({ strokeHex: '0070C0', widthPt: 1.5 });
      expect(mark.fillHex).toBeUndefined();
      expect(mark.points.at(-1)).toEqual(mark.points[0]);
    }
  });
});

describe('the places a .xls gives its titles and its legend', () => {
  const i32 = (...ns: ReadonlyArray<number>): Array<number> =>
    ns.flatMap((n) => [n & 0xff, (n >> 8) & 0xff, (n >> 16) & 0xff, (n >> 24) & 0xff]);
  const pos = (from: number, to: number, ...at: ReadonlyArray<number>): Rec =>
    rec(0x104f, Uint8Array.of(...u16(from, to), ...at.flatMap((n) => u16(n, 0))));
  /** A CrtLayout12 of the modes and values of x, y, width and height. */
  const layout12 = (
    sum: number,
    modes: ReadonlyArray<number>,
    at: ReadonlyArray<number> = [0, 0, 0, 0],
    side = 0,
  ): Rec => {
    const reals = new Uint8Array(new Float64Array(at).buffer);
    return rec(
      0x089d,
      Uint8Array.of(
        ...u16(0x089d, 0, 0, 0, 0, 0),
        ...i32(sum),
        ...u16(side << 1),
        ...u16(...modes),
        ...reals,
        0,
        0,
      ),
    );
  };
  /** A Text titled `name`: whose title (`link`), where it stood, how it is turned, and its layout. */
  const text = (
    name: string,
    link: number,
    {
      at = [0, 0],
      turn = 0,
      moved = 10,
    }: { at?: ReadonlyArray<number>; turn?: number; moved?: number },
    ...layout: ReadonlyArray<Rec>
  ): Array<Rec> =>
    block(
      rec(
        0x1025,
        Uint8Array.of(2, 2, 1, 0, 0, 0, 0, 0, ...i32(...at, 400, 160), ...u16(0, 0, moved, turn)),
      ),
      [
        ...layout,
        rec(0x100d, Uint8Array.of(0, 0, name.length, 0, ...new TextEncoder().encode(name))),
        rec(0x1027, Uint8Array.of(...u16(link, 0, 0))),
      ],
    );
  const legend = (
    flags: number,
    at: readonly [number, number, number, number],
    ...layout: ReadonlyArray<Rec>
  ): Array<Rec> =>
    block(rec(0x1015, Uint8Array.of(...i32(...at), 7, 1, ...u16(flags))), [...layout]);

  it('are where the titles stood, and how far along their axes they were moved', () => {
    // 12843-1.xls's first chart: "使用率(%)" over the second value axis, level.
    const chart = chartOf({
      axes: text('Used', 2, { at: [233, 318] }, pos(2, 2, 126, 573, 96, 25)),
    });
    expect(chart.placements).toEqual({
      valAxisTitle: { x: 0.05825, y: 0.0795, edge: true, alongAxis: 0.573, rotationDeg: 0 },
    });
    const scene = buildChartScene(chart, 400, 300, (t, pt = 10) => t.length * pt * 0.5)!;
    const [title, top] = ['Used', '10'].map((t) => scene.labels.find((l) => l.text === t)!);
    // Over the axis' upper end, not beside its middle, and in its own column.
    expect(title!.y).toBeGreaterThan(top!.y);
    expect(title!.rotationDeg).toBeUndefined();
    expect(title!.x).toBeCloseTo(23.3 + 1.35 + title!.sizePt, 5);
  });

  it('are the chart’s own where its newer record says so, whatever the older one does', () => {
    // As Excel for Mac saves our probe x9l: -45 thousandths, and automatic.
    const automatic = [pos(2, 2, -45, 0, 22, 43), layout12(0xffffffd2 | 0, [0, 0, 0, 0])];
    const at = { at: [0, 1413], turn: 90 };
    expect(chartOf({ axes: text('Values', 2, at, ...automatic) }).placements).toBeUndefined();
    // With another sum the older records were changed after it, and stand.
    const stale = [automatic[0]!, layout12(7, [0, 0, 0, 0])];
    expect(chartOf({ axes: text('Values', 2, at, ...stale) }).placements).toEqual({
      valAxisTitle: { x: 0, y: 0.35325, edge: true, alongAxis: 0 },
    });
  });

  it('are the newer record’s where it states one', () => {
    const edges = layout12(1, [2, 2, 0, 0], [0.25, 0.5, 0, 0]);
    expect(
      chartOf({ after: text('Costs', 1, {}, pos(2, 2, 0, 0, 0, 0), edges) }).placements,
    ).toEqual({ title: { x: 0.25, y: 0.5, edge: true } });
    const offset = layout12(1, [1, 1, 0, 0], [0.25, -0.5, 0, 0]);
    expect(
      chartOf({ after: text('Costs', 1, {}, pos(2, 2, 0, 0, 0, 0), offset) }).placements,
    ).toEqual({ title: { x: 0.25, y: -0.5 } });
  });

  it('are none for a legend the chart places, and the box of one its author did', () => {
    const box = [3459, 1433, 491, 1055] as const;
    const stated = pos(5, 1, 3459, 1433, 39, 53);
    // Excel's own sum for that legend: 3459 ^ 1433 ^ 39 ^ 53.
    const automatic = legend(0x12, box, stated, layout12(0x0808, [0, 0, 0, 0]));
    expect(chartOf({ group: automatic }).placements).toBeUndefined();
    expect(chartOf({ group: legend(0x1f, box, stated) }).placements).toBeUndefined();
    expect(chartOf({ group: legend(0x12, box, stated) }).placements).toEqual({
      legend: { x: 0.86475, y: 0.35825, w: 0.12275, h: 0.26375, edge: true },
    });
    const ends = layout12(0x0808, [2, 2, 2, 1], [0.5, 0.25, 0.75, 0.5]);
    expect(chartOf({ group: legend(0x12, box, stated, ends) }).placements).toEqual({
      legend: { x: 0.5, y: 0.25, w: 0.25, h: 0.5, edge: true },
    });
  });

  it('are a side of the chart, or its corner, for a legend', () => {
    const box = [3459, 1433, 491, 1055] as const;
    const at = (side: number) =>
      chartOf({ group: legend(0x1f, box, layout12(0, [0, 0, 0, 0], undefined, side)) }).legendPos;
    expect([0, 1, 2, 3, 4].map(at)).toEqual(['b', 'tr', 't', 'r', 'l']);
  });
});

describe('the plot a .xls gives the place of', () => {
  /** §2.4.261 ShtProps of its flags: 8, the Pos of the axes holds, and 16. */
  const props = (flags: number): Rec => rec(0x1044, Uint8Array.of(...u16(flags), 0, 0));
  /** The first of 12843-1.xls. */
  const pos = rec(
    0x104f,
    Uint8Array.of(...u16(2, 2), ...[166, 490, 3724, 3425].flatMap((n) => u16(n, 0))),
  );
  /** §2.4.67 CrtLayout12A: its sum, whether it is the plot alone, its modes and numbers. */
  const layout12a = (
    sum: number,
    inner: boolean,
    modes: ReadonlyArray<number>,
    at: ReadonlyArray<number> = [0, 0, 0, 0],
  ): Rec =>
    rec(
      0x08a7,
      Uint8Array.of(
        ...u16(0x08a7, 0, 0, 0, 0, 0, sum, 0, inner ? 1 : 0, 97, 0xffff, 3612, 4000),
        ...u16(...modes),
        ...new Uint8Array(new Float64Array(at).buffer),
        0,
        0,
      ),
    );
  const plotOf = (...chart: ReadonlyArray<Rec>) => chartOf({ chart, axes: [pos] }).plotBox;

  it('is the box of its axes, labels and all, where the flag says so', () => {
    const box = { x: 0.0415, y: 0.1225, w: 0.931, h: 0.85625, inner: false };
    expect(plotOf(props(0x1f))).toEqual(box);
    expect(plotOf(props(0x17))).toBeUndefined();
    expect(plotOf()).toBeUndefined();
    // A chart of 400 by 300: its values' labels begin 1.5 pt inside the box.
    const chart = chartOf({ chart: [props(0x1f)], axes: [pos] });
    const scene = buildChartScene(chart, 400, 300, (t, pt = 10) => t.length * pt * 0.5)!;
    const top = scene.labels.find((l) => l.text === '10')!;
    expect(top.x - top.sizePt).toBeCloseTo(16.6 + 1.5, 1);
  });

  it('is Excel’s own to place where its newer record says so', () => {
    // As Excel for Mac saves every chart that nobody touched: both flags, a Pos, no modes.
    expect(plotOf(props(0x1b), layout12a(1, false, [0, 0, 0, 0]))).toBeUndefined();
    // The flags were changed after it: the older records stand.
    expect(plotOf(props(0x1b), layout12a(0, false, [0, 0, 0, 0]))).toMatchObject({ x: 0.0415 });
  });

  it('is the newer record’s where it states one, with its labels or without', () => {
    const at = [0.25, 0.125, 0.5, 0.75];
    const box = { x: 0.25, y: 0.125, w: 0.5, h: 0.75 };
    expect(plotOf(props(0x1b), layout12a(1, true, [2, 2, 1, 1], at))).toEqual({
      ...box,
      inner: true,
    });
    // Its size told by the far corner.
    const corner = [0.25, 0.125, 0.75, 0.875];
    expect(plotOf(props(0x1b), layout12a(1, false, [2, 2, 2, 2], corner))).toEqual({
      ...box,
      inner: false,
    });
  });
});
