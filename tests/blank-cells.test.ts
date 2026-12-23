import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { describe, expect, it } from 'vitest';

import { blankRec, buildXls, mulBlankRec, numberRec } from './fixtures/build-xls';
import { buildXlsx } from './fixtures/build-xlsx';
import type { CellProperties } from '@/core/document-model';
import type { SheetDoc } from '@/core/ir/sheet';
import type { ConditionalFormat } from '@/core/spreadsheet-model';
import { projectSheetDoc } from '@/excel/sheet-to-flow';
import { readXlsToSheetDoc } from '@/excel/xls/biff-reader';
import { readXlsxToSheetDoc } from '@/excel/xlsx-reader';

// §18.3.1.4 — `<c r="B2" s="1"/>` holds nothing, though its type is "n" for want
// of another. BLANK and MULBLANK records ([MS-XLS] §2.4.20, §2.4.174) say the same.

const STYLES =
  '<cellXfs count="2"><xf/><xf fillId="0"/></cellXfs>' +
  '<dxfs count="1"><dxf><fill><patternFill><bgColor rgb="FFFF0000"/></patternFill></fill></dxf></dxfs>';
const blank = { value: null, styleIndex: 1 };

/** The properties of column A's cells. */
const firsts = (doc: SheetDoc): Array<CellProperties> =>
  projectSheetDoc(doc).body.flatMap((el) =>
    el.kind === 'table' ? el.table.rows.map((row) => row.cells[0]!.properties) : [],
  );
/** Column A holds numbers, B what `b` says; the rule stands on A1:A4. */
const ruled = (rule: string, a: ReadonlyArray<number | null>, b: ReadonlyArray<number | null>) =>
  firsts(
    readXlsxToSheetDoc(
      buildXlsx({
        rows: a.map((v, i) => [v, b[i] ?? null].map((value) => ({ value, styleIndex: 1 }))),
        stylesXml: STYLES,
        conditionalFormattingXml: `<conditionalFormatting sqref="A1:A4">${rule}</conditionalFormatting>`,
      }),
    ),
  );
const expression = (formula: string): string =>
  `<cfRule type="expression" dxfId="0" priority="1"><formula>${formula}</formula></cfRule>`;
const marked = (cells: ReadonlyArray<CellProperties>): string =>
  cells.map((p) => (p.shading?.colorHex === 'FF0000' ? 'x' : '.')).join('');

describe('a cell that holds nothing but its format', () => {
  it('is blank to the formula of a rule, and not the number 0', () => {
    const over = (formula: string): string =>
      marked(ruled(expression(formula), [1, 2, 3, 4], [7, null, 0, null]));
    expect(over('LEN(B1)&gt;0')).toBe('x.x.');
    expect(over('ISBLANK(B1)')).toBe('.x.x');
    expect(over('B1=&quot;&quot;')).toBe('.x.x');
    expect(over('COUNTA(B1)=1')).toBe('x.x.');
    // As a number it still counts for 0.
    expect(over('B1=0')).toBe('.xxx');
  });

  it('is so in an .xls too', () => {
    const doc = readXlsToSheetDoc(
      buildXls({
        sst: [],
        sheets: [
          {
            name: 'S',
            records: [
              ...[1, 2, 3].map((n, row) => numberRec(row, 0, n)),
              numberRec(0, 1, 7),
              blankRec(1, 1, 0),
              mulBlankRec(2, 1, [0, 0]),
            ],
          },
        ],
      }),
    );
    const conditionalFormats: ReadonlyArray<ConditionalFormat> = [
      {
        ranges: [{ startRow: 0, endRow: 2, startColumn: 0, endColumn: 0 }],
        rules: [{ type: 'expression', dxfId: 0, priority: 1, formula: 'LEN(B1)>0' }],
      },
    ];
    const [sheet] = doc.sheets;
    const withRule: SheetDoc = {
      ...doc,
      styles: { ...doc.styles, dxfs: [{ fill: { patternType: 'solid', fgColorHex: 'FF0000' } }] },
      sheets: [{ ...sheet!, grid: { ...sheet!.grid, conditionalFormats } }],
    };
    expect(marked(firsts(withRule))).toBe('x..');
  });

  it('has no colour of a scale, no bar and no icon, and moves no stop of theirs', () => {
    const stops = '<cfvo type="min"/><cfvo type="max"/>';
    const a = [10, null, 20, 15];
    const scale = ruled(
      `<cfRule type="colorScale" priority="1"><colorScale>${stops}<color rgb="FF000000"/><color rgb="FFFFFFFF"/></colorScale></cfRule>`,
      a,
      [],
    );
    expect(scale.map((p) => p.shading?.colorHex)).toEqual([
      '000000',
      undefined,
      'FFFFFF',
      '808080',
    ]);
    const bars = ruled(
      `<cfRule type="dataBar" priority="1"><dataBar>${stops}<color rgb="FF638EC6"/></dataBar></cfRule>`,
      a,
      [],
    );
    expect(bars.map((p) => p.dataBar !== undefined)).toEqual([true, false, true, true]);
    const icons = ruled(
      '<cfRule type="iconSet" priority="1"><iconSet iconSet="3Arrows"><cfvo type="percent" val="0"/><cfvo type="percent" val="33"/><cfvo type="percent" val="67"/></iconSet></cfRule>',
      a,
      [],
    );
    expect(icons.map((p) => p.icon !== undefined)).toEqual([true, false, true, true]);
    expect(icons[0]!.icon).not.toEqual(icons[3]!.icon);
  });

  it('has no part in an average or among the last ten', () => {
    const a = [10, null, 20, 12];
    // The mean is 14, and with a zero among them 10.5.
    const above = '<cfRule type="aboveAverage" dxfId="0" priority="1"/>';
    expect(marked(ruled(above, a, []))).toBe('..x.');
    const last = '<cfRule type="top10" dxfId="0" priority="1" bottom="1" rank="1"/>';
    expect(marked(ruled(last, a, []))).toBe('x...');
  });

  it('is a gap in a sparkline', () => {
    const ext =
      '<extLst><ext uri="{05C60535-1F16-4fd2-B633-F4F36F0B64E0}"><x14:sparklineGroups><x14:sparklineGroup><x14:sparklines>' +
      '<x14:sparkline><xm:f>S!B1:D1</xm:f><xm:sqref>A1</xm:sqref></x14:sparkline>' +
      '</x14:sparklines></x14:sparklineGroup></x14:sparklineGroups></ext></extLst>';
    const doc = readXlsxToSheetDoc(
      buildXlsx({
        sheets: [{ name: 'S', rows: [[null, 5, blank, 8]], extLstXml: ext }],
        stylesXml: STYLES,
      }),
    );
    expect(firsts(doc)[0]!.sparkline?.values).toEqual([5, null, 8]);
  });

  it('shows no shared string, though it says it is one', () => {
    // As in 64508.xlsx, whose first heading stood in every such cell.
    const parts = unzipSync(
      buildXlsx({
        rows: [
          ['Heading', 'b'],
          ['a', 'c'],
        ],
      }),
    );
    const sheet = strFromU8(parts['xl/worksheets/sheet1.xml']!);
    const emptied = sheet.replace(/(<c r="B2"[^>]*t="s"><v)>\d+<\/v>/, '$1/>');
    expect(emptied).not.toBe(sheet);
    parts['xl/worksheets/sheet1.xml'] = strToU8(emptied);
    const words = projectSheetDoc(readXlsxToSheetDoc(zipSync(parts))).body.flatMap((el) =>
      el.kind === 'table'
        ? el.table.rows.map((row) =>
            row.cells.map((cell) =>
              cell.content
                .flatMap((b) => (b.kind === 'paragraph' ? b.paragraph.runs : []))
                .map((run) => run.text)
                .join(''),
            ),
          )
        : [],
    );
    expect(words).toEqual([
      ['Heading', 'b'],
      ['a', ''],
    ]);
  });
});
