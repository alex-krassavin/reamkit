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
  const axis = (wType: number): Uint8Array =>
    rec(0x101d, Uint8Array.of(wType, 0, ...new Array<number>(16).fill(0)));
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
    const bare = chartOf([...values, ...chartWith([axis(0), axisLine(0), axis(1), axisLine(0)])]);
    expect(bare?.gridLine).toEqual({ none: true });
    const ruled = chartOf([
      ...values,
      ...chartWith([axis(0), axisLine(0), axis(1), axisLine(0), axisLine(1)]),
    ]);
    expect(ruled?.gridLine).toBeUndefined();
  });
});
