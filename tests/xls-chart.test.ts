// XLS-6 — embedded charts in a legacy `.xls`. A chart is a nested BOF…EOF
// substream of chart records that reference worksheet ranges through AI records;
// the values are read straight from the sheet's cells (the cached-grid approach),
// the chart type from the group record, and the result maps onto the Chart model
// the renderer already draws.

import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import {
  buildXls,
  chartRecords,
  externSheetRec,
  labelSstRec,
  nameRec,
  numberRec,
  rec,
  selfSupBookRec,
  setupRec,
} from './fixtures/build-xls';
import { parseBiffChart } from '@/excel/xls/biff-chart';
import { readXlsToSheetDoc } from '@/excel/xls/biff-reader';
import { Ream } from '@/core/converter/ream';

// A workbook with A1:A3 = values and B1:B3 = category labels, plus a column chart
// plotting them.
const chartXls = (kind?: 'bar' | 'line' | 'pie'): Uint8Array =>
  buildXls({
    sst: ['Q1', 'Q2', 'Q3'],
    sheets: [
      {
        name: 'S',
        records: [
          numberRec(0, 0, 10),
          numberRec(1, 0, 20),
          numberRec(2, 0, 30),
          labelSstRec(0, 1, 0),
          labelSstRec(1, 1, 1),
          labelSstRec(2, 1, 2),
          ...chartRecords({
            ...(kind ? { kind } : {}),
            values: { r0: 0, r1: 2, c0: 0, c1: 0 },
            categories: { r0: 0, r1: 2, c0: 1, c1: 1 },
            name: 'Sales',
          }),
        ],
      },
    ],
  });

describe('xls embedded charts (XLS-6)', () => {
  it('plots a chart from the worksheet cells its AI records reference', () => {
    const doc = readXlsToSheetDoc(chartXls());
    const ref = doc.sheets[0]?.charts?.[0];
    expect(ref).toBeDefined();
    const chart = doc.chartData?.get(ref!.chartPartPath);
    expect(chart?.type).toBe('bar');
    expect(chart?.barDir).toBe('col');
    expect(chart?.series).toHaveLength(1);
    expect(chart?.series[0]?.values).toEqual([10, 20, 30]);
    expect(chart?.series[0]?.name).toBe('Sales');
    expect(chart?.categories).toEqual(['Q1', 'Q2', 'Q3']);
  });

  it('reads the chart type from its group record', () => {
    expect(readChartType('line')).toBe('line');
    expect(readChartType('pie')).toBe('pie');
  });

  it('does not truncate the sheet at the nested chart EOF', () => {
    // A cell after the chart substream must still be read (depth-tracked substream).
    const xls = buildXls({
      sheets: [
        {
          name: 'S',
          records: [
            numberRec(0, 0, 5),
            ...chartRecords({ kind: 'bar', values: { r0: 0, r1: 0, c0: 0, c1: 0 } }),
            numberRec(9, 9, 99),
          ],
        },
      ],
    });
    const cells = readXlsToSheetDoc(xls).sheets[0]!.grid.cells;
    expect(cells.find((c) => c.row === 9 && c.column === 9)?.rawValue).toBe('99');
  });

  it('renders an .xls with an embedded chart to a valid PDF', async () => {
    const pdf = await Ream.parse(chartXls()).convert('pdf', {
      fonts: {
        regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
        bold: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Bold.ttf')),
      },
    });
    expect(new TextDecoder().decode(pdf.subarray(0, 5))).toBe('%PDF-');
    expect(pdf.length).toBeGreaterThan(1000);
  });
});

function readChartType(kind: 'line' | 'pie'): string | undefined {
  const doc = readXlsToSheetDoc(chartXls(kind));
  const ref = doc.sheets[0]?.charts?.[0];
  return ref ? doc.chartData?.get(ref.chartPartPath)?.type : undefined;
}

// Direct parser unit: a hand-built chart substream over a tiny cell set.
describe('parseBiffChart unit (XLS-6)', () => {
  it('resolves series values + names without the full reader', () => {
    const recs = chartRecords({
      values: { r0: 0, r1: 1, c0: 0, c1: 0 },
      name: 'X',
    }).map((r) => ({ type: (r[0]! | (r[1]! << 8)) >>> 0, data: r.subarray(4) }));
    const cells = [
      { row: 0, column: 0, type: 'n' as const, rawValue: '7' },
      { row: 1, column: 0, type: 'n' as const, rawValue: '8' },
    ];
    const chart = parseBiffChart(recs, { cells }, []);
    expect(chart?.series[0]?.values).toEqual([7, 8]);
    expect(chart?.series[0]?.name).toBe('X');
  });
});

// 12843-1.xls holds seventeen chart sheets (BoundSheet8 dt 2), each a chart
// substream of its own whose series read a worksheet through 3-D references:
// an ixti into ExternSheet, whose XTI names the self-referencing SupBook and a
// sheet tab. We read none of them, and printed 58 of its 75 pages.
describe('xls chart sheets', () => {
  const book = (chartPage: ReadonlyArray<Uint8Array> = []) =>
    buildXls({
      sst: ['North', 'South'],
      globalRecords: [selfSupBookRec(3), externSheetRec([0, 2])],
      sheets: [
        {
          name: 'Data',
          records: [
            labelSstRec(0, 0, 0),
            numberRec(0, 1, 3),
            numberRec(0, 2, 5),
            numberRec(0, 3, 2),
          ],
        },
        {
          name: 'Chart1',
          chart: true,
          records: [
            ...chartPage,
            ...chartRecords({
              kind: 'line',
              values: { r0: 0, r1: 0, c0: 1, c1: 3, ixti: 1 },
              nameRef: { row: 0, col: 0, ixti: 1 },
            }).slice(1, -1),
          ],
        },
        {
          name: 'Other',
          records: [
            labelSstRec(0, 0, 1),
            numberRec(0, 1, 7),
            numberRec(0, 2, 1),
            numberRec(0, 3, 4),
          ],
        },
      ],
    });

  it('reads a chart sheet in its place among the tabs, plotting the sheet its XTI names', () => {
    const doc = readXlsToSheetDoc(book());
    expect(doc.sheets.map((s) => s.name)).toEqual(['Data', 'Chart1', 'Other']);
    const sheet = doc.sheets[1]!;
    expect(sheet.grid.chartSheet).toBe(true);
    const chart = doc.chartData?.get(sheet.charts![0]!.chartPartPath);
    expect(chart?.series[0]).toMatchObject({ values: [7, 1, 4], name: 'South' });
  });

  it('prints a chart sheet landscape unless its Setup says otherwise', () => {
    // x9e: Excel for Mac saves a chart sheet's Setup with fNoPls and prints it
    // landscape; x9e5, its Setup stating portrait, it prints portrait.
    const orientation = (page: ReadonlyArray<Uint8Array>) =>
      readXlsToSheetDoc(book(page)).sheets[1]!.grid.pageSetup?.orientation;
    expect(orientation([])).toBe('landscape');
    expect(orientation([setupRec({ paperSize: 9 })])).toBe('portrait');
  });

  it('plots empty cells as ShtProps mdBlank says (MS-XLS §2.4.261)', () => {
    // 12843-1.xls's chart sheets say 0, not plotted: every line ran on to 0
    // past its seventh month. Excel saves our probe x9f's gap, span and zero
    // charts as 0, 2 and 1.
    const shtProps = (mdBlank: number) => rec(0x1044, Uint8Array.of(0x1b, 0, mdBlank, 0));
    const read = (mdBlank: number) => {
      const doc = readXlsToSheetDoc(
        buildXls({
          globalRecords: [selfSupBookRec(2), externSheetRec([0])],
          sheets: [
            { name: 'Data', records: [numberRec(0, 0, 3), numberRec(0, 2, 2), numberRec(0, 3, 6)] },
            {
              name: 'Chart1',
              chart: true,
              records: [
                shtProps(mdBlank),
                ...chartRecords({
                  kind: 'line',
                  values: { r0: 0, r1: 0, c0: 0, c1: 5, ixti: 0 },
                }).slice(1, -1),
              ],
            },
          ],
        }),
      );
      return doc.chartData?.get(doc.sheets[1]!.charts![0]!.chartPartPath);
    };
    expect(read(0)).toMatchObject({ dispBlanksAs: 'gap', series: [{ blanks: [1, 4, 5] }] });
    expect(read(2)).toMatchObject({ dispBlanksAs: 'span', series: [{ blanks: [1, 4, 5] }] });
    const zero = read(1);
    expect(zero?.dispBlanksAs).toBeUndefined();
    expect(zero?.series[0]?.values).toEqual([3, 0, 2, 6, 0, 0]);
    expect(zero?.series[0]?.blanks).toBeUndefined();
  });

  it('keeps a sheet-scoped name on its own sheet past a chart sheet', () => {
    const doc = readXlsToSheetDoc(
      buildXls({
        globalRecords: [
          nameRec({ builtinId: 0x06, itab: 3, areas: [{ r0: 0, r1: 1, c0: 0, c1: 1 }] }),
        ],
        sheets: [
          { name: 'Data', records: [numberRec(0, 0, 1)] },
          {
            name: 'Chart1',
            chart: true,
            records: chartRecords({ values: { r0: 0, r1: 0, c0: 0, c1: 0 } }).slice(1, -1),
          },
          { name: 'Other', records: [numberRec(0, 0, 2)] },
        ],
      }),
    );
    expect(doc.sheets.map((s) => s.name)).toEqual(['Data', 'Chart1', 'Other']);
    expect(doc.definedNames).toEqual([
      { name: '_xlnm.Print_Area', localSheetId: 2, value: 'Other!$A$1:$B$2' },
    ]);
  });
});
