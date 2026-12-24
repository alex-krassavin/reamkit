// A `.xls` sheet's drawings as Excel for Mac prints the BIFF8 it saves from our
// probes x8f and x8n: the sheet's own records apart from the chart substreams
// nested in it, every drawing painted in the order the sheet's drawing writes
// its shape containers, a chart standing in its host shape's anchor, and a
// chart's literal series, legend and gridlines read as the chart writes them.

import { describe, expect, it } from 'vitest';

import {
  buildXls,
  chartRecords,
  msoDrawingGroupRec,
  msoDrawingRec,
  msoDrawingShapesRec,
  numberRec,
  rec,
  setupRec,
} from './fixtures/build-xls';
import { sheetDrawings } from './fixtures/sheet-drawings';
import { readXlsToSheetDoc } from '@/excel/xls/biff-reader';
import { projectSheetDoc } from '@/excel/sheet-to-flow';

// A 1×1 transparent PNG — the smallest image the decoder accepts.
const PNG_1x1 = Uint8Array.from(
  Buffer.from(
    'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==',
    'base64',
  ),
);

const u16 = (n: number): Uint8Array => Uint8Array.of(n & 0xff, n >> 8);

// A chart substream plotting A1:A3, with `extra` records written after its BOF.
const chartWith = (extra: ReadonlyArray<Uint8Array>): Array<Uint8Array> => {
  const [bof, ...rest] = chartRecords({ values: { r0: 0, r1: 2, c0: 0, c1: 0 } });
  return [bof!, ...extra, ...rest];
};

const sheetOf = (
  records: ReadonlyArray<Uint8Array>,
  styleRecords: ReadonlyArray<Uint8Array> = [],
) => readXlsToSheetDoc(buildXls({ styleRecords, sheets: [{ name: 'S', records }] })).sheets[0]!;

const values = [numberRec(0, 0, 3), numberRec(1, 0, 5), numberRec(2, 0, 2)];

describe('a sheet reads its own records, not its charts', () => {
  it('keeps its page setup where a chart substream writes its own', () => {
    // x8f.xls: the chart's SETUP (18 %, paper 3) set the sheet's page.
    const sheet = sheetOf([
      setupRec({ scale: 100, landscape: true }),
      ...values,
      ...chartWith([setupRec({ scale: 18, paperSize: 3 })]),
    ]);
    expect(sheet.grid.pageSetup).toMatchObject({
      scale: 100,
      paperSize: 1,
      orientation: 'landscape',
    });
  });

  it('takes no cells from a chart’s data cache', () => {
    const sheet = sheetOf([
      numberRec(0, 0, 3),
      ...chartWith([rec(0x1065, u16(1)), numberRec(5, 2, 9), numberRec(6, 2, 9)]),
    ]);
    expect(sheet.grid.cells.map((c) => [c.row, c.column])).toEqual([[0, 0]]);
  });
});

describe('a sheet’s drawings in the order its drawing writes them', () => {
  it('paints a shape written before a picture under it', () => {
    // x8f.xls paints S1, P1, S2, P2, the chart; we painted every picture first.
    const bytes = buildXls({
      styleRecords: [msoDrawingGroupRec([PNG_1x1])],
      sheets: [
        {
          name: 'S',
          records: [
            ...values,
            msoDrawingShapesRec([
              { shapeType: 1, fillRgb: [0, 176, 80], anchorCells: [1, 6, 4, 14] },
            ]),
            msoDrawingRec([{ blipIndex: 1, col1: 2, row1: 2, col2: 5, row2: 10 }]),
          ],
        },
      ],
    });
    const sheet = readXlsToSheetDoc(bytes).sheets[0]!;
    expect(sheet.shapeOrder).toEqual([0]);
    expect(sheet.images?.[0]?.order).toBe(1);
    const flow = projectSheetDoc(readXlsToSheetDoc(bytes));
    expect(sheetDrawings(flow.body).map((d) => d.kind)).toEqual(['shape', 'image']);
  });

  it('stands a chart in its host shape’s anchor, in the host’s place, and draws no host', () => {
    const sheet = sheetOf(
      [
        ...values,
        msoDrawingRec([{ blipIndex: 1, col1: 2, row1: 2, col2: 5, row2: 10 }]),
        msoDrawingShapesRec([
          { shapeType: 201, fillRgb: [255, 255, 255], anchorCells: [0, 9, 3, 18] },
        ]),
        ...chartWith([]),
      ],
      [msoDrawingGroupRec([PNG_1x1])],
    );
    const chart = sheet.charts?.[0];
    const picture = sheet.images?.[0];
    // The host spans the columns and rows a picture of the same anchor does.
    expect(chart?.order).toBe(1);
    expect(chart?.xPt).toBe(0);
    expect(chart?.yPt).toBeGreaterThan(0);
    expect(chart?.widthPt).toBeLessThan(360);
    expect(chart?.heightPt).toBeLessThan(240);
    expect(picture?.order).toBe(0);
    expect(sheet.shapes).toBeUndefined();
  });
});

describe('a chart’s series, legend and gridlines as it writes them', () => {
  const chartOf = (records: ReadonlyArray<Uint8Array>) => {
    const doc = readXlsToSheetDoc(buildXls({ sheets: [{ name: 'S', records }] }));
    const ref = doc.sheets[0]!.charts?.[0];
    return ref ? doc.chartData?.get(ref.chartPartPath) : undefined;
  };
  // An AI of id 1 (values) whose rt says literal: no formula, the data cached.
  const literalValues = rec(0x1051, Uint8Array.of(1, 1, 0, 0, 0, 0, 0, 0));
  const bof = chartRecords({ values: { r0: 0, r1: 0, c0: 0, c1: 0 } })[0]!;
  const bar = rec(0x1017, new Uint8Array(6));
  const series = rec(0x1003, new Uint8Array(12));
  const eof = rec(0x000a, new Uint8Array(0));
  const block = (head: Uint8Array, body: ReadonlyArray<Uint8Array>): Array<Uint8Array> => [
    head,
    rec(0x1033, new Uint8Array(0)),
    ...body,
    rec(0x1034, new Uint8Array(0)),
  ];
  const axis = (wType: number, body: ReadonlyArray<Uint8Array>): Array<Uint8Array> =>
    block(rec(0x101d, Uint8Array.of(wType, 0, ...new Array<number>(16).fill(0))), body);
  const axisLine = (id: number): Uint8Array => rec(0x1021, u16(id));

  it('reads a literal series from the chart’s data cache', () => {
    // x8f: an xlsx c:numLit {3, 5, 2}, which Excel saves as rt=1 and a cache.
    const chart = chartOf([
      numberRec(29, 11, 1),
      bof,
      bar,
      series,
      literalValues,
      rec(0x1065, u16(2)),
      rec(0x1065, u16(1)),
      numberRec(0, 0, 3),
      numberRec(1, 0, 5),
      numberRec(2, 0, 2),
      rec(0x1065, u16(3)),
      eof,
    ]);
    expect(chart?.series[0]?.values).toEqual([3, 5, 2]);
  });

  it('draws a legend only where the chart writes one', () => {
    expect(chartOf([...values, ...chartWith([])])?.hasLegend).toBe(false);
    expect(chartOf([...values, ...chartWith([rec(0x1015, new Uint8Array(20))])])?.hasLegend).toBe(
      true,
    );
  });

  it('rules an axis only where an AxisLineFormat of id 1 follows its Axis', () => {
    // x8f writes each axis's line alone; x8n, with gridlines, adds id 1.
    const bare = chartOf([
      ...values,
      ...chartWith([...axis(0, [axisLine(0)]), ...axis(1, [axisLine(0)])]),
    ]);
    expect(bare?.gridLine).toEqual({ none: true });
    const ruled = chartOf([
      ...values,
      ...chartWith([...axis(0, [axisLine(0)]), ...axis(1, [axisLine(0), axisLine(1)])]),
    ]);
    // With no LineFormat after it, an automatic line: x9m's black hairline.
    expect(ruled?.gridLine).toEqual({ colorHex: '000000', widthPt: 0.25 });
  });

  it('rules the categories only where the category axis has gridlines', () => {
    // x8n rules its three columns' boundaries; x8f, without, rules nothing.
    const bare = chartOf([
      ...values,
      ...chartWith([...axis(0, [axisLine(0)]), ...axis(1, [axisLine(0)])]),
    ]);
    expect(bare?.catGridLine).toBeUndefined();
    const ruled = chartOf([
      ...values,
      ...chartWith([...axis(0, [axisLine(0), axisLine(1)]), ...axis(1, [axisLine(0)])]),
    ]);
    expect(ruled?.catGridLine).toEqual({ colorHex: '000000', widthPt: 0.25 });
    // CatSerRange's fBetween (MS-XLS 2.4.39): x8n's 1 crosses between the
    // categories; 0 crosses on them, where the rules then stand.
    const catSerRange = (between: boolean): Uint8Array =>
      rec(0x1020, Uint8Array.of(1, 0, 1, 0, 1, 0, between ? 1 : 0, 0));
    const crossing = (between: boolean) =>
      chartOf([
        ...values,
        ...chartWith([...axis(0, [catSerRange(between), axisLine(1)]), ...axis(1, [axisLine(0)])]),
      ])?.crossBetween;
    expect(crossing(true)).toBe('between');
    expect(crossing(false)).toBe('midCat');
  });

  // CrtLayout12 (MS-XLS 2.4.66) in the legend's own block: its frtHeader,
  // checksum, then autolayouttype in bits 1–4. x8n's says 3, the right.
  const legendAt = (side: number | undefined): Array<Uint8Array> => {
    const begin = rec(0x1033, new Uint8Array(0));
    const end = rec(0x1034, new Uint8Array(0));
    const layout = new Uint8Array(60);
    layout.set(u16(0x089d), 0);
    layout.set(u16((side ?? 0) << 1), 16);
    return [
      rec(0x1015, new Uint8Array(20)),
      begin,
      ...(side === undefined ? [] : [rec(0x089d, layout)]),
      end,
    ];
  };

  it('docks the legend to the side its CrtLayout12 names', () => {
    const pos = (side: number | undefined) =>
      chartOf([...values, ...chartWith(legendAt(side))])?.legendPos;
    expect(pos(3)).toBe('r');
    expect([pos(0), pos(2), pos(4)]).toEqual(['b', 't', 'l']);
    // No side named: the edge its rectangle, in 4000ths of the chart, stands nearest.
    const legend = (x: number, y: number, w: number, h: number, side = 7) =>
      rec(
        0x1015,
        Uint8Array.of(...[x, y, w, h].flatMap((v) => [v & 0xff, v >> 8, 0, 0]), side, 1, 0x12, 0),
      );
    const at = (...box: readonly [number, number, number, number]) =>
      chartOf([...values, ...chartWith([legend(...box)])])?.legendPos;
    expect(at(3459, 1672, 491, 1055)).toBe('r');
    expect(at(1522, 3562, 931, 338)).toBe('b');
    expect(at(25, 1612, 327, 697)).toBe('l');
    expect(at(1673, 40, 616, 338)).toBe('t');
    // No size either, as LibreOffice writes it: the byte after its rectangle.
    const bySide = [0, 1, 2, 3, 4, 7].map(
      (side) => chartOf([...values, ...chartWith([legend(0, 0, 0, 0, side)])])?.legendPos,
    );
    expect(bySide).toEqual(['b', 'tr', 't', 'r', 'l', 'r']);
  });

  // A FRAME's or a series' AreaFormat: rgbFore, rgbBack, fls, flags (fAuto in
  // bit 0), icvFore, icvBack — and the GelFrame after it, an OfficeArtFOPT of
  // fillType (0x0180) and fillColor (0x0181).
  const areaFormat = (fls: number, auto: boolean, icv: number): Uint8Array =>
    rec(
      0x100a,
      Uint8Array.of(
        0xcc,
        0xff,
        0xff,
        0,
        0,
        0,
        0,
        0,
        ...u16(fls),
        ...u16(auto ? 1 : 0),
        ...u16(icv),
        9,
        0,
      ),
    );
  const gelFrame = (rgb: number): Uint8Array => {
    const d = new Uint8Array(8 + 12);
    const v = new DataView(d.buffer);
    v.setUint16(0, (2 << 4) | 3, true);
    v.setUint16(2, 0xf00b, true);
    v.setUint32(4, 12, true);
    v.setUint16(8, 0x0180, true);
    v.setUint32(10, 0, true);
    v.setUint16(14, 0x0181, true);
    // An OfficeArtCOLORREF: red, green, blue, and Excel's flags byte 2.
    v.setUint32(
      16,
      (((rgb >> 16) & 0xff) | (rgb & 0xff00) | ((rgb & 0xff) << 16) | (2 << 24)) >>> 0,
      true,
    );
    return rec(0x1066, d);
  };
  const frame = rec(0x1032, Uint8Array.of(0, 0, 2, 0));
  const seriesFormat = rec(0x1006, Uint8Array.of(0xff, 0xff, 0, 0, 0, 0, 0, 0));
  const serFmt = rec(0x100b, u16(0));

  it('fills the chart area, the plot and a series as their GelFrame says, over the palette', () => {
    // x8n: the palette's CCFFFF (icv 27) and 666699 (icv 54) for the
    // DDEEFF and 7030A0 Excel prints, and a plain white plot (icv 9).
    const chart = chartOf([
      ...values,
      ...chartWith([
        ...block(frame, [areaFormat(1, false, 27), gelFrame(0xddeeff)]),
        ...block(seriesFormat, [areaFormat(1, false, 54), serFmt, gelFrame(0x7030a0)]),
        rec(0x1035, new Uint8Array(0)),
        ...block(frame, [areaFormat(1, false, 9)]),
      ]),
    ]);
    expect(chart?.frameFillHex).toBe('DDEEFF');
    expect(chart?.series[0]?.colorHex).toBe('7030A0');
    expect(chart?.plotFillHex).toBe('FFFFFF');
  });

  it('fills from the palette without a GelFrame, white where automatic, and not at all where none', () => {
    const chartFill = (area: Uint8Array) =>
      chartOf([...values, ...chartWith(block(frame, [area, gelFrame(0xddeeff)]))])?.frameFillHex;
    expect(
      chartOf([...values, ...chartWith(block(frame, [areaFormat(1, false, 27)]))])?.frameFillHex,
    ).toBe('CCFFFF');
    // x9m's automatic chart area prints white.
    expect(chartFill(areaFormat(1, true, 27))).toBe('FFFFFF');
    expect(chartFill(areaFormat(0, false, 27))).toBeUndefined();
  });
});
