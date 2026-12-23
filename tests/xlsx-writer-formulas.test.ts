// A workbook read and written again keeps the formulas its results come from, and
// with them how it is worked out and which other workbooks it reads.

import { describe, expect, it } from 'vitest';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';

import {
  blankRec,
  buildXls,
  externSheetRec,
  formulaNumberRec,
  rec,
  selfSupBookRec,
} from './fixtures/build-xls';
import { buildXlsx } from './fixtures/build-xlsx';
import type { SheetDoc } from '@/core/ir/sheet';
import type { WorksheetCell } from '@/core/spreadsheet-model';
import type { WriteResult } from '@/core/ir/adapters';
import { readXlsToSheetDoc } from '@/excel/xls/biff-reader';
import { readXlsxToSheetDoc } from '@/excel/xlsx-reader';
import { writeXlsx } from '@/excel/xlsx-writer';

/** Says that Excel left the results, so that they are read as they are stored. */
const byExcel = (xml: string): string =>
  xml.replace('</workbook>', '<calcPr calcId="191029"/></workbook>');

/** A workbook of one sheet with these rows, and its `workbook.xml` changed. */
function book(rows: string, workbook: (xml: string) => string = byExcel): Uint8Array {
  const parts = unzipSync(buildXlsx({ rows: [[1]] }));
  const edit = (name: string, change: (xml: string) => string): void => {
    parts[name] = strToU8(change(strFromU8(parts[name]!)));
  };
  edit('xl/worksheets/sheet1.xml', (xml) =>
    xml.replace(/<sheetData[\s\S]*?<\/sheetData>/, `<sheetData>${rows}</sheetData>`),
  );
  edit('xl/workbook.xml', workbook);
  return zipSync(parts);
}

interface Written extends WriteResult {
  readonly first: SheetDoc;
  readonly second: SheetDoc;
  readonly part: (name: string) => string;
}

function again(first: SheetDoc): Written {
  const result = writeXlsx(first);
  const parts = unzipSync(result.bytes);
  return {
    ...result,
    first,
    second: readXlsxToSheetDoc(result.bytes),
    part: (name) => strFromU8(parts[name] ?? new Uint8Array()),
  };
}

const xlsx = (bytes: Uint8Array): Written => again(readXlsxToSheetDoc(bytes));
const cellsOf = (doc: SheetDoc): ReadonlyArray<WorksheetCell> => doc.sheets[0]!.grid.cells;
const cellIn = (doc: SheetDoc, row: number, column: number): WorksheetCell | undefined =>
  cellsOf(doc).find((c) => c.row === row && c.column === column);

describe('the formulas of an .xlsx (§18.3.1.40)', () => {
  it('stand beside their results: a number, a text, a logical, an error, none yet', () => {
    const { first, second, part, losses } = xlsx(
      book(
        '<row r="1"><c r="A1"><f>1+B1</f><v>3</v></c><c r="B1" t="str"><f>"a"&amp;"&lt;b"</f><v>a&lt;b</v></c>' +
          '<c r="C1" t="b"><f>A1&gt;2</f><v>1</v></c><c r="D1" t="e"><f>1/0</f><v>#DIV/0!</v></c>' +
          '<c r="E1"><f>NOW()</f></c><c r="F1"><v>7</v></c></row>',
      ),
    );
    expect(cellsOf(first).map((c) => c.formula?.text)).toEqual([
      '1+B1',
      '"a"&"<b"',
      'A1>2',
      '1/0',
      'NOW()',
      undefined,
    ]);
    expect(cellsOf(second)).toEqual(cellsOf(first));
    expect(part('xl/worksheets/sheet1.xml')).toContain(
      '<c r="B1" t="str"><f>"a"&amp;"&lt;b"</f><v>a&lt;b</v></c>',
    );
    expect(losses).toEqual([]);
  });

  it('are shared by the cells that shared them', () => {
    const { first, second, part } = xlsx(
      book(
        '<row r="1"><c r="A1"><f t="shared" ref="A1:A3" si="4">B1*2</f><v>2</v></c></row>' +
          '<row r="2"><c r="A2"><f t="shared" si="4"/><v>4</v></c></row>' +
          '<row r="3"><c r="A3"><f t="shared" si="4"/><v>6</v></c></row>',
      ),
    );
    expect(cellIn(first, 1, 0)?.formula).toEqual({ shared: 4 });
    expect(cellsOf(second)).toEqual(cellsOf(first));
    expect(part('xl/worksheets/sheet1.xml')).toContain(
      '<f t="shared" ref="A1:A3" si="4">B1*2</f><v>2</v>',
    );
  });

  it('fill the cells of an array, and spill where they did', () => {
    const { first, second, part } = xlsx(
      book(
        '<row r="1"><c r="A1"><f t="array" ref="A1:A2">B1:B2*2</f><v>2</v></c>' +
          '<c r="C1" cm="1"><f t="array" ref="C1:C2">_xlfn.SEQUENCE(2)</f><v>1</v></c></row>' +
          '<row r="2"><c r="A2"><v>4</v></c><c r="C2"><v>2</v></c></row>',
      ),
    );
    expect(cellIn(first, 0, 0)?.formula).toEqual({
      text: 'B1:B2*2',
      range: { startColumn: 0, startRow: 0, endColumn: 0, endRow: 1 },
    });
    expect(cellIn(first, 0, 2)?.formula?.spills).toBe(true);
    expect(cellsOf(second)).toEqual(cellsOf(first));
    expect(part('xl/worksheets/sheet1.xml')).toContain('<c r="C1" cm="1">');
    expect(part('xl/metadata.xml')).toContain('<cellMetadata count="1">');
    expect(part('xl/_rels/workbook.xml.rels')).toContain('/sheetMetadata" Target="metadata.xml"');
  });

  it('are told of where the file does not spell them, the results kept', () => {
    const { second, losses } = xlsx(
      book(
        '<row r="1"><c r="A1"><f t="dataTable" ref="A1:A2" r1="C1"/><v>2</v></c>' +
          '<c r="B1"><f t="shared" si="9"/><v>5</v></c></row>',
      ),
    );
    expect(cellsOf(second).map((c) => c.rawValue)).toEqual(['2', '5']);
    expect(losses).toEqual([
      expect.objectContaining({
        severity: 'degraded',
        feature: 'formulas',
        detail: '2 formula(s) could not be written; their cells keep the results',
      }),
    ]);
  });

  it('keep a text that is a result out of the workbook’s own texts', () => {
    const first = readXlsxToSheetDoc(
      book('<row r="1"><c r="A1" t="s"><f>B1</f><v>0</v></c></row>'),
    );
    const { part } = again({ ...first, sharedStrings: ['yes'] });
    expect(part('xl/worksheets/sheet1.xml')).toContain('<c r="A1" t="str"><f>B1</f><v>yes</v></c>');
  });
});

describe('how a workbook is worked out (§18.2.2)', () => {
  const calcPr = (attributes: string): Written =>
    xlsx(
      book('<row r="1"><c r="A1"><f>1+1</f><v>2</v></c></row>', (xml) =>
        xml.replace('</workbook>', `<calcPr ${attributes}/></workbook>`),
      ),
    );

  it('stays as its file has it', () => {
    const { first, second, part } = calcPr(
      'calcId="191029" calcMode="manual" fullCalcOnLoad="1" refMode="R1C1" iterate="1" iterateCount="50" iterateDelta="1E-4" fullPrecision="0"',
    );
    expect(first.calculation).toEqual({
      version: 191029,
      onLoad: true,
      mode: 'manual',
      iterate: { count: 50, delta: 0.0001 },
      asShown: true,
      r1c1: true,
    });
    expect(second.calculation).toEqual(first.calculation);
    expect(part('xl/workbook.xml')).toMatch(
      /<\/sheets><calcPr calcId="191029"[^>]*\/><\/workbook>/,
    );
  });

  it('is left to Excel where the file has nothing but its usual ways', () => {
    const { part } = calcPr('calcMode="auto" iterate="false" iterateCount="100" refMode="A1"');
    expect(part('xl/workbook.xml')).not.toContain('calcPr');
  });
});

describe('the other workbooks a formula reads (§18.14)', () => {
  const OFFICE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
  const LINK = `<externalLink xmlns="${MAIN}" xmlns:r="${OFFICE}"><externalBook r:id="rId7"><sheetNames><sheetName val="S"/></sheetNames></externalBook></externalLink>`;

  const linked = (names: string = MAIN, rels: string = OFFICE): Uint8Array => {
    const parts = unzipSync(
      book('<row r="1"><c r="A1"><f>[2]S!A1</f><v>9</v></c></row>', (xml) =>
        xml.replace(
          '</sheets>',
          '</sheets><externalReferences><externalReference r:id="rIdNone"/><externalReference r:id="rIdLink"/></externalReferences>',
        ),
      ),
    );
    parts['xl/externalLinks/externalLink1.xml'] = strToU8(
      LINK.replace(MAIN, names).replace(OFFICE, rels),
    );
    parts['xl/externalLinks/_rels/externalLink1.xml.rels'] = strToU8(
      `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId7" Type="${OFFICE}/externalLinkPath" Target="other%20book.xlsx" TargetMode="External"/></Relationships>`,
    );
    const rel = 'xl/_rels/workbook.xml.rels';
    parts[rel] = strToU8(
      strFromU8(parts[rel]!).replace(
        '</Relationships>',
        `<Relationship Id="rIdLink" Type="${OFFICE}/externalLink" Target="externalLinks/externalLink1.xml"/></Relationships>`,
      ),
    );
    return zipSync(parts);
  };

  it('keep their numbers, their files and what their cells held', () => {
    const { second, part } = xlsx(linked());
    expect(part('xl/workbook.xml').match(/<externalReference /g)).toHaveLength(2);
    expect(part('xl/externalLinks/externalLink2.xml')).toBe(LINK);
    expect(part('xl/externalLinks/_rels/externalLink2.xml.rels')).toContain(
      'Target="other%20book.xlsx" TargetMode="External"',
    );
    expect(second.externalBooks?.[1]?.targets).toEqual([
      { id: 'rId7', type: `${OFFICE}/externalLinkPath`, target: 'other%20book.xlsx' },
    ]);
  });

  it('are put in the names of a transitional workbook', () => {
    const { part } = xlsx(
      linked(
        'http://purl.oclc.org/ooxml/spreadsheetml/main',
        'http://purl.oclc.org/ooxml/officeDocument/relationships',
      ),
    );
    expect(part('xl/externalLinks/externalLink2.xml')).toBe(LINK);
  });
});

describe('the formulas of an .xls ([MS-XLS] §2.4.127)', () => {
  const u16 = (n: number): Array<number> => [n & 0xff, n >> 8];
  // A FORMULA record whose tokens are these, over the fixture's with a number in it.
  const formula = (row: number, col: number, value: number, rgce: ReadonlyArray<number>) => {
    const data = formulaNumberRec(row, col, value).slice(4, 4 + 20);
    return rec(0x0006, Uint8Array.from([...data, ...u16(rgce.length), ...rgce]));
  };
  const ref = (row: number, col: number): Array<number> => [
    0x44,
    ...u16(row),
    ...u16(col | 0xc000),
  ];
  const TWO = [0x1e, 2, 0];
  const TIMES = 0x05;
  const xls = (cells: ReadonlyArray<Uint8Array>, sheet: ReadonlyArray<Uint8Array> = []): Written =>
    again(
      readXlsToSheetDoc(
        buildXls({
          globalRecords: [selfSupBookRec(1), externSheetRec([0])],
          sheets: [{ name: 'S', records: [...sheet, ...cells] }],
        }),
      ),
    );

  it('are written as an .xlsx has them', () => {
    const { second, part, losses } = xls([formula(0, 0, 6, [...ref(0, 1), ...TWO, TIMES])]);
    expect(part('xl/worksheets/sheet1.xml')).toContain('<f>B1*2</f><v>6</v>');
    expect(cellIn(second, 0, 0)?.formula).toEqual({ text: 'B1*2' });
    expect(losses).toEqual([]);
  });

  it('that many cells share are each their own (§2.4.277)', () => {
    const shared = [0x4c, 0, 0, ...u16(0xc001), ...TWO, TIMES]; // PtgRefN: one to the right
    const { second } = xls([
      formula(0, 0, 2, [0x01, ...u16(0), ...u16(0)]),
      rec(
        0x04bc,
        Uint8Array.from([...u16(0), ...u16(1), 0, 0, 0, 2, ...u16(shared.length), ...shared]),
      ),
      formula(1, 0, 4, [0x01, ...u16(0), ...u16(0)]),
    ]);
    expect(cellIn(second, 0, 0)?.formula?.text).toBe('B1*2');
    expect(cellIn(second, 1, 0)?.formula?.text).toBe('B2*2');
  });

  it('that fill an array stand in its first cell (§2.4.4)', () => {
    const tokens = [...ref(0, 1), ...TWO, TIMES];
    const { second } = xls([
      formula(0, 0, 2, [0x01, ...u16(0), ...u16(0)]),
      rec(
        0x0221,
        Uint8Array.from([
          ...u16(0),
          ...u16(1),
          0,
          0,
          0,
          0,
          0,
          0,
          0,
          0,
          ...u16(tokens.length),
          ...tokens,
        ]),
      ),
      formula(1, 0, 4, [0x01, ...u16(0), ...u16(0)]),
    ]);
    expect(cellIn(second, 0, 0)?.formula).toEqual({
      text: 'B1*2',
      range: { startColumn: 0, startRow: 0, endColumn: 0, endRow: 1 },
    });
    expect(cellIn(second, 1, 0)).toMatchObject({ rawValue: '4' });
    expect(cellIn(second, 1, 0)?.formula).toBeUndefined();
  });

  it('with words the reader does not know are told of', () => {
    const { second, losses } = xls([formula(0, 0, 6, [0x02, 0, 0, 0, 0])]); // PtgTbl
    expect(cellIn(second, 0, 0)?.rawValue).toBe('6');
    expect(losses.map((l) => l.feature)).toEqual(['formulas']);
  });

  it('that come to a text without a character keep the cell and its format', () => {
    const data = formulaNumberRec(2, 1, 0).slice(4, 4 + 20);
    data.set([3, 0, 0, 0, 0, 0, 0xff, 0xff], 6);
    const { first, second } = xls([
      rec(0x0006, Uint8Array.from([...data, 3, 0, 0x17, 0, 0])),
      blankRec(3, 0, 0),
    ]);
    expect(cellIn(first, 2, 1)).toMatchObject({
      type: 'str',
      rawValue: '',
      formula: { text: '""' },
    });
    expect(cellIn(second, 2, 1)?.formula?.text).toBe('""');
  });

  it('are worked out as their workbook says (§2.4.32 to §2.4.37)', () => {
    const delta = new Uint8Array(8);
    new DataView(delta.buffer).setFloat64(0, 0.25, true);
    const { first, second } = xls(
      [formula(0, 0, 2, [...TWO])],
      [
        rec(0x000d, Uint8Array.of(0, 0)),
        rec(0x000c, Uint8Array.of(7, 0)),
        rec(0x000f, Uint8Array.of(0, 0)),
        rec(0x0011, Uint8Array.of(1, 0)),
        rec(0x0010, delta),
      ],
    );
    expect(first.calculation).toEqual({
      calculated: true,
      mode: 'manual',
      iterate: { count: 7, delta: 0.25 },
      r1c1: true,
    });
    expect(second.calculation).toEqual(first.calculation);
  });

  it('have results that Excel left, which the copy says as well', () => {
    const { first, second, part } = xls([formula(0, 0, 99, [...TWO])]);
    expect(first.calculation).toEqual({ calculated: true });
    // Every setting and no version, as LibreOffice has it: Excel works it out anew.
    expect(part('xl/workbook.xml')).toContain(
      '<calcPr refMode="A1" iterate="0" iterateCount="100" iterateDelta="0.001"/>',
    );
    expect(cellIn(second, 0, 0)?.rawValue).toBe('99');
    expect(second.calculation).toEqual(first.calculation);
  });
});
