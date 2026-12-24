// What an .xls says of a sheet beside its cells (tab, zoom, groups, printed headings, windows
// and views saved by name): read, and kept by an .xlsx written from it.

import { describe, expect, it } from 'vitest';

import {
  buildXls,
  chartRecords,
  colInfoRec,
  externSheetRec,
  footerRec,
  headerRec,
  numberRec,
  paletteRec,
  paneRec,
  rec,
  rowRec,
  selfSupBookRec,
  setupRec,
  window2Rec,
  xfRec,
} from './fixtures/build-xls';
import type { SheetDoc } from '@/core/ir/sheet';

import { readXlsToSheetDoc } from '@/excel/xls/biff-reader';
import { readXlsxToSheetDoc } from '@/excel/xlsx-reader';
import { writeXlsx } from '@/excel/xlsx-writer';
import { projectSheetDoc } from '@/excel/sheet-to-flow';

const words = (...values: ReadonlyArray<number>): Uint8Array =>
  Uint8Array.from(values.flatMap((v) => [v & 0xff, (v >> 8) & 0xff]));
const one = numberRec(0, 0, 1);

const read = (...records: ReadonlyArray<Uint8Array>): SheetDoc =>
  readXlsToSheetDoc(buildXls({ sheets: [{ name: 'S', records: [one, ...records] }] }));
const gridOf = (doc: SheetDoc): SheetDoc['sheets'][number]['grid'] => doc.sheets[0]!.grid;
const again = (doc: SheetDoc): SheetDoc['sheets'][number]['grid'] =>
  gridOf(readXlsxToSheetDoc(writeXlsx(doc).bytes));
const lacks = (doc: SheetDoc): ReadonlyArray<string> =>
  writeXlsx(doc).losses.map(({ detail }) => detail);

/** §2.4.351 WsBool — the flags every sheet of Excel has, less those taken out. */
const wsBool = (without = 0): Uint8Array => rec(0x81, words(0x04c1 & ~without));
/** §2.4.247 Scl — a zoom as a fraction. */
const scl = (part: number, of: number): Uint8Array => rec(0xa0, words(part, of));
/** §2.4.346 Window2, with the zoom its usual view has. */
const window = (flags: number, usualZoom = 0): Uint8Array =>
  rec(0x23e, words(flags, 0, 0, 0x40, 0, 0, usualZoom, 0, 0));
/** §2.4.259 SheetExt, without and with what Excel 2007 adds. */
const sheetExt = (index: number, later?: { index: number; kind: number; value: number }) => {
  const d = new Uint8Array(later ? 40 : 20);
  const v = new DataView(d.buffer);
  v.setUint16(0, 0x0862, true);
  v.setUint32(12, d.length, true);
  v.setUint32(16, index, true);
  if (later) {
    v.setUint32(20, later.index, true);
    v.setUint32(24, later.kind, true);
    v.setUint32(28, later.value, true);
  }
  return rec(0x0862, d);
};
/** An option word of a Row or a ColInfo with its group set. */
const grouped = (record: Uint8Array, at: number, level: number, collapsed = false): Uint8Array => {
  const out = record.slice();
  out[4 + at] = out[4 + at]! | level | (collapsed ? 0x10 : 0);
  return out;
};

describe('the tab of an .xls sheet', () => {
  it('has the colour its palette index stands for', () => {
    expect(gridOf(read(sheetExt(10))).tabColor).toBe('FF0000');
    expect(again(read(sheetExt(10))).tabColor).toBe('FF0000');
  });

  it("has the workbook's own colour of that index", () => {
    const doc = readXlsToSheetDoc(
      buildXls({
        sheets: [{ name: 'S', records: [one, sheetExt(9)] }],
        styleRecords: [
          paletteRec([
            [1, 2, 3],
            [0x12, 0x34, 0x56],
          ]),
        ],
      }),
    );
    expect(gridOf(doc).tabColor).toBe('123456');
  });

  it('has the very colour Excel 2007 adds, while both indices are the same', () => {
    const rgb = { kind: 2, value: 0x00_33_22_11 };
    expect(gridOf(read(sheetExt(10, { index: 10, ...rgb }))).tabColor).toBe('112233');
    expect(gridOf(read(sheetExt(10, { index: 11, ...rgb }))).tabColor).toBe('FF0000');
  });

  it('has none where the index says so, or the record breaks off', () => {
    expect(gridOf(read(sheetExt(0x7f))).tabColor).toBeUndefined();
    expect(gridOf(read(rec(0x0862, new Uint8Array(12)))).tabColor).toBeUndefined();
  });

  it('is coloured on a chart sheet too, whose window says its zoom and nothing of cells', () => {
    const doc = readXlsToSheetDoc(
      buildXls({
        sheets: [
          { name: 'S', records: [one] },
          {
            name: 'C',
            chart: true,
            records: [
              ...chartRecords({ values: { r0: 0, r1: 0, c0: 0, c1: 0, ixti: 0 } }).slice(1, -1),
              window(0x0b00),
              scl(47, 50),
              sheetExt(10),
            ],
          },
        ],
        globalRecords: [selfSupBookRec(2), externSheetRec([0])],
      }),
    );
    const { tabColor, zoomPercent, showGridLines, showZeros } = doc.sheets[1]!.grid;
    expect([tabColor, zoomPercent]).toEqual(['FF0000', 94]);
    expect([showGridLines, showZeros]).toEqual([undefined, undefined]);
    const written = readXlsxToSheetDoc(writeXlsx(doc).bytes).sheets[1]!.grid;
    expect([written.chartSheet, written.tabColor, written.zoomPercent]).toEqual([
      true,
      'FF0000',
      94,
    ]);
  });
});

describe('the window of an .xls sheet', () => {
  it('has the zoom of its fraction', () => {
    expect(gridOf(read(window(0x12), scl(3, 4))).zoomPercent).toBe(75);
    expect(again(read(window(0x12), scl(17, 20))).zoomPercent).toBe(85);
    expect(gridOf(read(window(0x12), scl(1, 1))).zoomPercent).toBeUndefined();
    expect(gridOf(read(window(0x12), scl(1, 0))).zoomPercent).toBeUndefined();
  });

  it('has the usual zoom where the sheet is shown as its pages, and says so', () => {
    const asPages = read(window(0x0812, 85), scl(3, 5));
    expect(gridOf(asPages).zoomPercent).toBe(85);
    expect(lacks(asPages)).toContainEqual(expect.stringContaining('shown as their pages'));
    expect(gridOf(read(window(0x0812), scl(3, 5))).zoomPercent).toBeUndefined();
  });

  it('is the first of two', () => {
    const doc = read(
      window2Rec(true),
      scl(3, 4),
      paneRec({ cols: 1, rows: 2 }),
      window2Rec(false, false, false),
      scl(1, 2),
    );
    const { pane, showGridLines, showZeros, zoomPercent } = gridOf(doc);
    expect(pane).toEqual({ frozenRows: 2, frozenCols: 1 });
    expect([showGridLines, showZeros, zoomPercent]).toEqual([undefined, undefined, 75]);
  });

  it('takes no pane from the second', () => {
    const doc = read(window2Rec(true), window2Rec(true), paneRec({ cols: 1, rows: 2 }));
    expect(gridOf(doc).pane).toBeUndefined();
  });
});

describe('the groups of an .xls sheet', () => {
  const doc = read(
    wsBool(0x00c0),
    grouped(rowRec({ row: 1, heightPt: 12.75 }), 12, 1),
    grouped(rowRec({ row: 2, heightPt: 12.75, hidden: true }), 12, 2),
    grouped(rowRec({ row: 3, heightPt: 12.75 }), 12, 0, true),
    rowRec({ row: 4, heightPt: 12.75 }),
    grouped(colInfoRec({ first: 1, last: 3, widthChars: 9 }), 9, 1, true),
  );
  const groups = {
    rowOutlines: [
      { row: 1, level: 1 },
      { row: 2, level: 2 },
      { row: 3, level: 0, collapsed: true },
    ],
    columnOutlines: [{ min: 2, max: 4, level: 1, collapsed: true }],
    summaryAbove: true,
    summaryLeft: true,
  };

  it('are read, with the side their sums stand on', () => {
    expect(gridOf(doc)).toMatchObject(groups);
  });

  it('are in the .xlsx written from it', () => {
    expect(again(doc)).toMatchObject(groups);
  });

  it('have their sums below and to the right as Excel has them', () => {
    const { summaryAbove, summaryLeft } = gridOf(read(wsBool()));
    expect([summaryAbove, summaryLeft]).toEqual([undefined, undefined]);
  });
});

describe('what an .xls sheet prints', () => {
  it('has the letters and numbers of its cells where it asks for them', () => {
    expect(gridOf(read(rec(0x2a, words(1)))).printOptions?.headings).toBe(true);
    expect(gridOf(read(rec(0x2a, words(0)))).printOptions).toBeUndefined();
    const flow = JSON.stringify(projectSheetDoc(read(rec(0x2a, words(1)))));
    expect(flow).not.toBe(JSON.stringify(projectSheetDoc(read(rec(0x2a, words(0))))));
  });

  it('is not what a view saved by name would print', () => {
    const doc = read(
      headerRec('&CThe sheet'),
      footerRec('&CIts foot'),
      setupRec({ scale: 90 }),
      window(0x12),
      rec(0x01aa, new Uint8Array(64)),
      headerRec('&CThe view'),
      footerRec('&CAnother foot'),
      setupRec({ landscape: true, scale: 40 }),
      rec(0x01ab, words(1)),
    );
    const { headerFooter, pageSetup } = gridOf(doc);
    expect(headerFooter).toEqual({ oddHeader: '&CThe sheet', oddFooter: '&CIts foot' });
    expect(pageSetup).toMatchObject({ orientation: 'portrait', scale: 90 });
    expect(lacks(doc)).toContainEqual(expect.stringContaining('views saved by name'));
  });
});

describe('scenarios of an .xls', () => {
  it('are told by a workbook written from it, where there are any', () => {
    expect(lacks(read(rec(0xae, words(2, 0, 0, 0))))).toContainEqual(
      expect.stringContaining('scenarios'),
    );
    expect(lacks(read(rec(0xae, words(0, 0xffff, 0xffff, 0))))).toEqual([]);
  });
});

describe('the names of the cell styles of an .xls', () => {
  const told = (...styleRecords: ReadonlyArray<Uint8Array>): boolean =>
    lacks(
      readXlsToSheetDoc(buildXls({ sheets: [{ name: 'S', records: [one] }], styleRecords })),
    ).some((detail) => detail.includes('the names of its cell styles'));
  /** A cell's format under the style at an index, 0 being Normal. */
  const under = (style: number): Uint8Array => {
    const out = xfRec({}).slice();
    out[8] = (out[8]! & 0x0f) | (style << 4);
    return out;
  };

  it('are told where a cell is in one that is not Normal', () => {
    expect([told(under(0)), told(under(0), under(3))]).toEqual([false, true]);
  });

  it("are told where the workbook has one of its own, not for Excel's", () => {
    const builtIn = rec(0x293, words(0x8001, 0xff03));
    const own = rec(0x293, Uint8Array.of(1, 0, 2, 0, 0, 0x4d, 0x79));
    expect([told(builtIn), told(builtIn, own)]).toEqual([false, true]);
  });
});
