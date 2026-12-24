// A workbook whose cells were changed after it was read: what repeats cells elsewhere in
// the file — copies in charts, the names of a table's columns, values of other
// workbooks, data nobody here reads — is not to bring back what was taken out.

import { describe, expect, it } from 'vitest';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';

import { buildXlsx } from './fixtures/build-xlsx';
import { tableFaults } from './fixtures/table-faults';
import type { XlsxBuilderOptions } from './fixtures/build-xlsx';
import type { SheetDoc } from '@/core/ir/sheet';
import type { ExcelTable, WorksheetCell } from '@/core/spreadsheet-model';
import { readXlsxToSheetDoc } from '@/excel/xlsx-reader';
import { writeXlsx } from '@/excel/xlsx-writer';

const OFFICE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const RELATIONSHIPS = 'http://schemas.openxmlformats.org/package/2006/relationships';

/** The workbook with other parts; a relationship among them is added to those there are. */
function withParts(bytes: Uint8Array, more: Readonly<Record<string, string>>): Uint8Array {
  const parts = unzipSync(bytes);
  for (const [name, xml] of Object.entries(more)) {
    const before = parts[name] && strFromU8(parts[name]);
    parts[name] = strToU8(before ? before.replace(/(?=<\/(?:Relationships|Types)>)/, xml) : xml);
  }
  return zipSync(parts);
}

/** The first sheet's cells with other texts, by `row column`. */
function changed(doc: SheetDoc, texts: Readonly<Record<string, string | number>>): SheetDoc {
  const [sheet, ...others] = doc.sheets;
  const cells = sheet!.grid.cells.map((cell): WorksheetCell => {
    const text = texts[`${cell.row} ${cell.column}`];
    if (text === undefined) return cell;
    const { row, column, styleIndex } = cell;
    const at = { row, column, ...(styleIndex === undefined ? {} : { styleIndex }) };
    return typeof text === 'number'
      ? { ...at, type: 'n', rawValue: String(text) }
      : { ...at, type: 'inlineStr', rawValue: '', inlineText: text };
  });
  return { ...doc, sheets: [{ ...sheet!, grid: { ...sheet!.grid, cells } }, ...others] };
}

function written(doc: SheetDoc) {
  const { bytes, losses } = writeXlsx(doc);
  expect(tableFaults(bytes)).toEqual([]);
  const parts = Object.entries(unzipSync(bytes)).map(([name, data]) => [name, strFromU8(data)]);
  return {
    losses: losses.map(({ detail }) => detail),
    part: (name: string) => parts.find(([is]) => is === name)?.[1] ?? '',
    /** The parts a text stands in. */
    withText: (text: string) => parts.filter(([, xml]) => xml!.includes(text)).map(([is]) => is),
    doc: readXlsxToSheetDoc(bytes),
  };
}

describe('the copies a chart keeps of its cells (§21.2.2.121 numCache, §21.2.2.201 strCache)', () => {
  const ref = (kind: 'num' | 'str', at: string, ...points: ReadonlyArray<string | number>) =>
    `<c:${kind}Ref><c:f>Sheet1!${at}</c:f><c:${kind}Cache><c:ptCount val="${points.length}"/>` +
    points.map((v, i) => `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`).join('') +
    `</c:${kind}Cache></c:${kind}Ref>`;
  const chartXml =
    '<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart><c:plotArea><c:barChart><c:barDir val="col"/>' +
    `<c:ser><c:idx val="0"/><c:order val="0"/><c:tx>${ref('str', '$B$1', 'Salaries')}</c:tx>` +
    `<c:cat>${ref('str', '$A$2:$A$3', 'Alice', 'Bob')}</c:cat>` +
    `<c:val>${ref('num', '$B$2:$B$3', 81234, 95678)}</c:val></c:ser>` +
    '<c:axId val="1"/><c:axId val="2"/></c:barChart>' +
    '<c:catAx><c:axId val="1"/><c:scaling/><c:axPos val="b"/><c:crossAx val="2"/></c:catAx>' +
    '<c:valAx><c:axId val="2"/><c:scaling/><c:axPos val="l"/><c:crossAx val="1"/></c:valAx>' +
    '</c:plotArea></c:chart></c:chartSpace>';
  const doc = readXlsxToSheetDoc(
    buildXlsx({
      rows: [
        ['Name', 'Salaries'],
        ['Alice', 81234],
        ['Bob', 95678],
      ],
      sheetChart: { chartXml },
    }),
  );
  const CHART = 'xl/charts/chart1.xml';

  it('are those of the cells as they are written', () => {
    const { withText, part } = written(
      changed(doc, { '0 1': 'Taken out', '1 0': 'Someone', '1 1': 7 }),
    );
    for (const old of ['Salaries', 'Alice', '81234']) expect(withText(old)).toEqual([]);
    expect(part(CHART)).toContain('<c:pt idx="0"><c:v>Taken out</c:v>');
    expect(part(CHART)).toContain('<c:pt idx="0"><c:v>Someone</c:v>');
    expect(part(CHART)).toContain('<c:pt idx="0"><c:v>7</c:v></c:pt><c:pt idx="1"><c:v>95678<');
  });

  it('leave out a cell that was emptied', () => {
    const [sheet] = doc.sheets;
    const cells = sheet!.grid.cells.filter(({ row, column }) => row !== 1 || column !== 1);
    const { withText, part } = written({
      ...doc,
      sheets: [{ ...sheet!, grid: { ...sheet!.grid, cells } }],
    });
    expect(withText('81234')).toEqual([]);
    expect(part(CHART)).toMatch(/<c:val>.*<c:ptCount val="2"\/><c:pt idx="1"><c:v>95678</);
  });

  const NOT_WORKED_OUT = '<c r="B2"><f>LEN(CELL("filename"))</f></c>';

  it('stay with cells the file has no results of', () => {
    const file = zipSync({
      ...unzipSync(doc.source!),
      'xl/worksheets/sheet1.xml': strToU8(
        strFromU8(unzipSync(doc.source!)['xl/worksheets/sheet1.xml']!).replace(
          /<c r="B2"[^>]*>.*?<\/c>/,
          NOT_WORKED_OUT,
        ),
      ),
    });
    const given = readXlsxToSheetDoc(file);
    expect(given.sheets[0]!.grid.cells.find((c) => c.uncalculated)).toMatchObject({ row: 1 });
    expect(written(given).part(CHART)).toContain('<c:v>81234</c:v>');
  });

  it('are left out where a cell was given a formula nobody has worked out', () => {
    const [sheet] = doc.sheets;
    const cells = sheet!.grid.cells.map((cell) =>
      cell.row === 1 && cell.column === 1
        ? { ...cell, rawValue: '', formula: { text: 'NOW()' }, uncalculated: true as const }
        : cell,
    );
    const { part, withText } = written({
      ...doc,
      sheets: [{ ...sheet!, grid: { ...sheet!.grid, cells } }],
    });
    expect(withText('81234')).toEqual([]);
    expect(part(CHART)).toContain(
      '<c:val><c:numRef><c:f>Sheet1!$B$2:$B$3</c:f></c:numRef></c:val>',
    );
    expect(part(CHART)).toContain('<c:v>Alice</c:v>');
  });
});

describe('the names of a table’s columns (§18.5.1.3)', () => {
  const TABLE = 'xl/tables/table1.xml';
  const withTable = (
    options: XlsxBuilderOptions,
    table: Partial<ExcelTable>,
    formula?: string,
  ): SheetDoc => {
    const doc = readXlsxToSheetDoc(buildXlsx(options));
    const [sheet] = doc.sheets;
    const whole: ExcelTable = {
      ref: { startRow: 0, startColumn: 0, endRow: 2, endColumn: 1 },
      name: 'People',
      headerRowCount: 1,
      columns: ['Name', 'Salary'],
      showRowStripes: true,
      showColumnStripes: false,
      showFirstColumn: false,
      showLastColumn: false,
      autoFilter: true,
      ...table,
    };
    const cell = { row: 5, column: 0, type: 'n', rawValue: '3', formula: { text: formula } };
    const cells = formula ? [...sheet!.grid.cells, cell as WorksheetCell] : sheet!.grid.cells;
    return { ...doc, sheets: [{ ...sheet!, grid: { ...sheet!.grid, cells, tables: [whole] } }] };
  };
  const ROWS = [
    ['Name', 'Salary'],
    ['Alice', 1],
    ['Bob', 2],
  ];
  const names = (xml: string) => [...xml.matchAll(/<tableColumn id="\d+" name="([^"]*)"/g)];
  const columns = (xml: string) => names(xml).map(([, name]) => name);

  it('are what its header cells say now', () => {
    const { part, withText, losses } = written(
      changed(withTable({ rows: ROWS }, {}), { '0 1': 'Pay' }),
    );
    expect(columns(part(TABLE))).toEqual(['Name', 'Pay']);
    expect(withText('Salary')).toEqual([]);
    expect(losses).toEqual([]);
  });

  it.each([
    ['SUM(People[Salary])', 'SUM(People[Net pay])'],
    ['SUM(People[[Salary]])', 'SUM(People[Net pay])'],
    ['SUM(people[[#This Row],[salary]])', 'SUM(people[[#This Row],[Net pay]])'],
    ['SUM(People[[Name]:[Salary]])', 'SUM(People[[Name]:[Net pay]])'],
    ['SUM(Others[Salary])&"People[Salary]"', 'SUM(Others[Salary])&"People[Salary]"'],
    ['COUNTA(People[#Headers],People[])', 'COUNTA(People[#Headers],People[])'],
  ])('are the new ones in %s', (before, after) => {
    const { doc } = written(changed(withTable({ rows: ROWS }, {}, before), { '0 1': 'Net pay' }));
    expect(doc.sheets[0]!.grid.cells.at(-1)?.formula?.text).toBe(after);
  });

  it('find a column whose name holds a bracket, and spell one that does', () => {
    const rows = [
      ['Name', 'Pay [net]'],
      ['Alice', 1],
      ['Bob', 2],
    ];
    const given = withTable(
      { rows },
      { columns: ['Name', 'Pay [net]'] },
      "SUM(People[[Pay '[net']]])",
    );
    const { doc } = written(changed(given, { '0 1': "Pay #1 '26" }));
    expect(doc.sheets[0]!.grid.cells.at(-1)?.formula?.text).toBe("SUM(People[Pay '#1 ''26])");
  });

  it('end in a blank where the cell does, as in books of the corpus', () => {
    const rows = [
      ['Name ', 'Two\nlines'],
      ['Alice', 1],
      ['Bob', 2],
    ];
    const given = withTable({ rows }, { columns: ['Name ', 'Two\nlines'] }, 'SUM(People[Name ])');
    const { part, doc } = written(given);
    expect(columns(part(TABLE))).toEqual(['Name ', 'Two_x000a_lines']);
    expect(doc.sheets[0]!.grid.tables?.[0]?.columns).toEqual(['Name ', 'Two\nlines']);
    expect(written(changed(given, { '0 0': 'Who' })).withText('People[Who]')).toHaveLength(1);
    expect(written(changed(given, { '0 0': 'Who ' })).withText('People[[Who ]]')).toHaveLength(1);
  });

  it('are not taken for the parts of a table', () => {
    const rows = [
      ['#All', 'Salary'],
      ['Alice', 1],
      ['Bob', 2],
    ];
    const formula = "COUNTA(People[#All])+COUNTA(People['#All])";
    const { doc } = written(
      changed(withTable({ rows }, { columns: ['#All', 'Salary'] }, formula), { '0 0': 'Who' }),
    );
    expect(doc.sheets[0]!.grid.cells.at(-1)?.formula?.text).toBe(
      'COUNTA(People[#All])+COUNTA(People[Who])',
    );
  });

  it('spell a line break', () => {
    const given = changed(withTable({ rows: ROWS }, {}), { '0 1': 'Net\npay' });
    expect(columns(written(given).part(TABLE))).toEqual(['Name', 'Net_x000a_pay']);
  });

  it.each([
    ['say the same twice', { '0 0': 'X', '0 1': 'x' }],
    ['hold a number', { '0 1': 12 }],
  ])('are none of the cells’ where they %s: the table has no header then', (_, texts) => {
    const given = changed(withTable({ rows: ROWS }, {}, 'SUM(People[Salary])'), texts);
    const { part, withText, losses, doc } = written(given);
    expect(part(TABLE)).toContain('ref="A2:B3" headerRowCount="0"');
    expect(part(TABLE)).not.toContain('autoFilter');
    expect(columns(part(TABLE))).toEqual(['Column1', 'Column2']);
    expect(withText('Salary')).toEqual([]);
    expect(doc.sheets[0]!.grid.cells.at(-1)?.formula?.text).toBe('SUM(People[Column2])');
    expect(losses).toEqual([
      'the header of table "People" does not name each of its columns; the table is written without it',
    ]);
  });
});

describe('data that may repeat the cells', () => {
  const FORM = '<form><who>Alice</who></form>';
  const PROPERTIES = (attributes: string) =>
    `<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"><property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="2" name="Case"${attributes}><vt:lpwstr>Alice</vt:lpwstr></property></Properties>`;
  const carrying = (properties: string) =>
    readXlsxToSheetDoc(
      withParts(buildXlsx({ rows: [['Alice', 'Bob']] }), {
        'customXml/item1.xml': FORM,
        'xl/_rels/workbook.xml.rels': `<Relationship Id="rIdD" Type="${OFFICE}/customXml" Target="../customXml/item1.xml"/>`,
        'docProps/custom.xml': properties,
        '_rels/.rels': `<Relationship Id="rIdC" Type="${OFFICE}/custom-properties" Target="docProps/custom.xml"/>`,
        '[Content_Types].xml':
          '<Override PartName="/docProps/custom.xml" ContentType="application/vnd.openxmlformats-officedocument.custom-properties+xml"/>',
      }),
    );
  const linked = carrying(PROPERTIES(' linkTarget="Who"'));

  it('goes back to the cells it came with', () => {
    const { withText, losses } = written(linked);
    expect(withText('Alice')).toEqual(
      expect.arrayContaining(['customXml/item1.xml', 'docProps/custom.xml']),
    );
    expect(losses).toEqual([]);
  });

  it('stays out once a cell is another, and is told', () => {
    const { withText, losses } = written(changed(linked, { '0 0': 'Someone' }));
    expect(withText('Alice')).toEqual([]);
    expect(losses).toEqual([
      'the workbook also has data of other programs, properties linked to its cells; none of it is written',
    ]);
  });

  it('stays out once a sheet is gone', () => {
    const [sheet] = linked.sheets;
    const { withText } = written({ ...linked, sheets: [{ ...sheet!, name: 'Else' }] });
    expect(withText('<who>')).toEqual([]);
  });

  it('is no property that is linked to nothing', () => {
    const { part, losses } = written(changed(carrying(PROPERTIES('')), { '0 0': 'Someone' }));
    expect(part('docProps/custom.xml')).toContain('Case');
    expect(losses).toHaveLength(1);
  });
});

describe('what the cells of another workbook held (§18.14.12 sheetDataSet)', () => {
  const LINK =
    `<externalLink xmlns="${MAIN}" xmlns:r="${OFFICE}"><externalBook r:id="rId1"><sheetNames><sheetName val="S"/></sheetNames>` +
    '<sheetDataSet><sheetData sheetId="0"><row r="1"><cell r="A1"><v>81234</v></cell></row></sheetData></sheetDataSet></externalBook></externalLink>';
  const doc = (formula: string) => {
    const parts = unzipSync(buildXlsx({ rows: [[1, 'b']] }));
    const edit = (name: string, change: (xml: string) => string) => {
      parts[name] = strToU8(change(strFromU8(parts[name]!)));
    };
    edit('xl/workbook.xml', (xml) =>
      xml.replace(
        '</sheets>',
        '</sheets><externalReferences><externalReference r:id="rIdLink"/></externalReferences>',
      ),
    );
    edit('xl/worksheets/sheet1.xml', (xml) =>
      xml.replace(/<c r="A1"[^>]*>.*?<\/c>/, `<c r="A1">${formula}<v>1</v></c>`),
    );
    return readXlsxToSheetDoc(
      withParts(zipSync(parts), {
        'xl/_rels/workbook.xml.rels': `<Relationship Id="rIdLink" Type="${OFFICE}/externalLink" Target="externalLinks/externalLink1.xml"/>`,
        'xl/externalLinks/externalLink1.xml': LINK,
        'xl/externalLinks/_rels/externalLink1.xml.rels': `<Relationships xmlns="${RELATIONSHIPS}"><Relationship Id="rId1" Type="${OFFICE}/externalLinkPath" Target="other.xlsx" TargetMode="External"/></Relationships>`,
      }),
    );
  };

  it('goes back while a formula reads it', () => {
    const { withText, losses } = written(doc('<f>[1]S!A1</f>'));
    expect(withText('81234')).toEqual(['xl/externalLinks/externalLink1.xml']);
    expect(losses).toEqual([]);
  });

  it('is left out once none does; the workbook keeps its place among the others', () => {
    const { withText, losses, part } = written(changed(doc('<f>[1]S!A1</f>'), { '0 0': 5 }));
    expect(withText('81234')).toEqual([]);
    expect(part('xl/externalLinks/externalLink1.xml')).toContain('<sheetName val="S"/>');
    expect(losses).toEqual([
      'the workbook also has values of another workbook that no formula reads; none of it is written',
    ]);
  });
});

describe('the texts of a workbook (§18.4.9 sst)', () => {
  it('are those its cells show, each in its place', () => {
    const doc = readXlsxToSheetDoc(buildXlsx({ rows: [['Alice', 'Bob', 'Carol']] }));
    const { withText, doc: second } = written(changed(doc, { '0 1': 'Someone' }));
    expect(withText('Bob')).toEqual([]);
    expect(second.sharedStrings).toEqual(['Alice', '', 'Carol']);
    expect(second.sheets[0]!.grid.cells.map(({ rawValue }) => rawValue)).toEqual(['0', '', '2']);
  });
});
