// What a written sheet says of ranges of its cells: filters, the order it was sorted in,
// scenarios, and what a table says of its columns. It goes back as the file had it, and
// nothing in it says what a changed cell held.

import { describe, expect, it } from 'vitest';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';

import { buildXlsx } from './fixtures/build-xlsx';
import { tableFaults } from './fixtures/table-faults';
import type { SheetDoc } from '@/core/ir/sheet';
import type { ExcelTable, WorksheetCell } from '@/core/spreadsheet-model';
import { readXlsxToSheetDoc } from '@/excel/xlsx-reader';
import { writeXlsx } from '@/excel/xlsx-writer';

const SHEET = 'xl/worksheets/sheet1.xml';
const TABLE = 'xl/tables/table1.xml';
const ROWS = [
  ['Fruit', 'Price', 'Twice'],
  ['Apricots', 3, 6],
  ['Bilberries', 4, 8],
  ['Sum of all', 7, 14],
];

interface Given {
  /** What stands after the sheet's cells. */
  readonly after?: string;
  readonly before?: string;
  readonly rows?: ReadonlyArray<ReadonlyArray<string | number>>;
  /** What stands in the table's part between its start tag and its columns, and the columns. */
  readonly table?: { readonly attributes?: string; readonly inner: string };
  /** Formulas of cells: the text that stands in `<f>`. */
  readonly formulas?: Readonly<Record<string, string>>;
}

function book({ after = '', before = '', rows = ROWS, table, formulas = {} }: Given): Uint8Array {
  const parts = unzipSync(
    buildXlsx({
      sheets: [
        { name: 'Fruits', rows },
        { name: 'Other', rows: [['x']] },
      ],
      ...(table
        ? { tables: [{ name: 'Fruits', ref: 'A1:C4', columns: ['Fruit', 'Price', 'Twice'] }] }
        : {}),
    }),
  );
  let sheet = strFromU8(parts[SHEET]!)
    .replace('<sheetData>', () => `${before}<sheetData>`)
    .replace('</sheetData>', () => `</sheetData>${after}`);
  for (const [ref, formula] of Object.entries(formulas)) {
    sheet = sheet.replace(new RegExp(`(<c r="${ref}"[^>]*>)`), (tag) => `${tag}<f>${formula}</f>`);
  }
  parts[SHEET] = strToU8(sheet);
  if (table) {
    parts[TABLE] = strToU8(
      '<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="1" name="Fruits" displayName="Fruits"' +
        ` ref="A1:C4" ${table.attributes ?? ''}>${table.inner}</table>`,
    );
  }
  return zipSync(parts);
}

/** The workbook with another thing in some of its cells. */
function withCells(
  doc: SheetDoc,
  change: (cell: WorksheetCell) => Partial<WorksheetCell> | undefined,
): SheetDoc {
  const [first, ...rest] = doc.sheets;
  const cells = first!.grid.cells.map((cell) => ({ ...cell, ...change(cell) }));
  return { ...doc, sheets: [{ ...first!, grid: { ...first!.grid, cells } }, ...rest] };
}

const says =
  (row: number, column: number, text: string) =>
  (cell: WorksheetCell): Partial<WorksheetCell> | undefined =>
    cell.row === row && cell.column === column
      ? { type: 'inlineStr', rawValue: text, inlineText: text }
      : undefined;

const withTable = (doc: SheetDoc, change: Partial<ExcelTable>): SheetDoc => {
  const [first, ...rest] = doc.sheets;
  const tables = first!.grid.tables!.map((table) => ({ ...table, ...change }));
  return { ...doc, sheets: [{ ...first!, grid: { ...first!.grid, tables } }, ...rest] };
};

function written(doc: SheetDoc): {
  readonly sheet: string;
  readonly table: string;
  readonly said: string;
  readonly all: string;
} {
  const { bytes, losses } = writeXlsx(doc);
  expect(tableFaults(bytes)).toEqual([]);
  const parts = Object.entries(unzipSync(bytes)).map(([name, data]) => [name, strFromU8(data)]);
  const { [SHEET]: sheet = '', [TABLE]: table = '' } = Object.fromEntries(parts) as Record<
    string,
    string
  >;
  return {
    sheet,
    table,
    said: losses.map(({ detail }) => detail).join('\n'),
    all: parts.map(([, text]) => text).join('\n'),
  };
}

const PICKED = '<filterColumn colId="0"><filters><filter val="Apricots"/></filters></filterColumn>';
const FILTERED =
  `<autoFilter ref="A1:C4">${PICKED}<filterColumn colId="1" hiddenButton="1"><customFilters and="1">` +
  '<customFilter operator="greaterThan" val="2"/></customFilters></filterColumn></autoFilter>';

describe('the filters and the order of a written sheet', () => {
  const doc = readXlsxToSheetDoc(book({ before: '<sheetPr filterMode="1"/>', after: FILTERED }));

  it('go back as the file had them', () => {
    const { sheet, said } = written(doc);
    expect(sheet).toContain(FILTERED);
    expect(sheet).toMatch(/<sheetPr[^>]*filterMode="1"/);
    expect(said).toBe('');
  });

  it('pick nothing that a changed cell held, in no part of the workbook', () => {
    const { sheet, all, said } = written(withCells(doc, says(1, 0, 'Quinces')));
    expect(all).not.toContain('Apricots');
    expect(all).toContain('Quinces');
    // The arrows stay, and what the next column is filtered by.
    expect(sheet).toContain('<autoFilter ref="A1:C4"><filterColumn colId="1" hiddenButton="1">');
    expect(sheet).not.toContain('filterMode');
    expect(said).toContain('what filters pick');
  });

  it('pick the words that a cell still says, and not one that none does', () => {
    const of = (...words: ReadonlyArray<string>): string =>
      `<filterColumn colId="0"><filters>${words.map((word) => `<filter val="${word}"/>`).join('')}</filters></filterColumn>`;
    const rows = [['Fruit'], ['Apricots &c'], ['Bilberries'], ['Plums'], ['Plums']];
    const given = readXlsxToSheetDoc(
      book({
        rows,
        before: '<sheetPr filterMode="1"/>',
        after: `<autoFilter ref="A1:A5">${of('APRICOTS &#38;c', 'Plums')}</autoFilter>`,
      }),
    );
    // A cell the filter hides is another now: nothing of the filter was in it.
    const hidden = written(withCells(given, says(2, 0, 'Quinces')));
    expect(hidden.sheet).toContain(of('APRICOTS &#38;c', 'Plums'));
    expect(hidden.said).toBe('');
    // One of two cells that say it.
    expect(written(withCells(given, says(3, 0, 'Quinces'))).sheet).toContain(
      of('APRICOTS &#38;c', 'Plums'),
    );
    const { all, sheet, said } = written(withCells(given, says(1, 0, 'Quinces')));
    expect(sheet).toContain(of('Plums'));
    expect(sheet).toMatch(/<sheetPr[^>]*filterMode="1"/);
    expect(all).not.toMatch(/apricots/i);
    expect(said).toContain('what filters pick');
  });

  describe('with a word that no cell of the file says', () => {
    const picks = (...words: ReadonlyArray<string>): string =>
      `<filters>${words.map((word) => `<filter val="${word}"/>`).join('')}</filters>`;
    const given = readXlsxToSheetDoc(
      book({
        rows: [
          ['Fruit', 'Place'],
          ['Apricots', 'Here'],
          ['Plums', 'There'],
        ],
        after: `<autoFilter ref="A1:B3"><filterColumn colId="0">${picks('Apricots', 'Medlars')}</filterColumn></autoFilter>`,
      }),
    );

    it('keep it where nobody has changed a cell', () => {
      const { sheet, said } = written(given);
      expect(sheet).toContain(picks('Apricots', 'Medlars'));
      expect(said).toBe('');
    });

    it('keep it where a cell of another column is changed', () => {
      const { sheet, said } = written(withCells(given, says(1, 1, 'Elsewhere')));
      expect(sheet).toContain(picks('Apricots', 'Medlars'));
      expect(said).toBe('');
    });

    it('lose only what a changed cell of the column held, and say so', () => {
      const { sheet, all, said } = written(withCells(given, says(1, 0, 'Quinces')));
      expect(sheet).toContain(picks('Medlars'));
      expect(all).not.toContain('Apricots');
      expect(said).toContain('what filters pick');
    });
  });

  it('pick nothing where a number has changed, which they name as it was shown', () => {
    const picks =
      '<filterColumn colId="1"><filters><filter val="3.00 kg"/></filters></filterColumn>';
    const given = readXlsxToSheetDoc(
      book({ after: `<autoFilter ref="A1:C4">${picks}</autoFilter>` }),
    );
    expect(written(given).sheet).toContain(picks);
    const { all } = written(withCells(given, says(1, 1, '5')));
    expect(all).not.toContain('3.00 kg');
  });

  it('are gone where the header over them is another, or the rows are laid out otherwise', () => {
    const other = written(withCells(doc, says(0, 1, 'Weight')));
    expect(other.sheet).not.toContain('autoFilter');
    expect(other.said).toContain('filters');
    const [first, ...rest] = doc.sheets;
    const merged = { startRow: 1, endRow: 2, startColumn: 0, endColumn: 0 };
    const grid = { ...first!.grid, mergedRanges: [merged] };
    expect(written({ ...doc, sheets: [{ ...first!, grid }, ...rest] }).sheet).not.toContain(
      'autoFilter',
    );
  });

  it('are gone from a workbook that has no file', () => {
    const { source: _, ...made } = doc;
    expect(written(made).sheet).not.toContain('autoFilter');
  });

  it('keep the words a range was sorted by while its cells say them', () => {
    const sort =
      '<sortState ref="A2:C4"><sortCondition ref="A2:A4" customList="Apricots,Bilberries"/></sortState>';
    const sorted = readXlsxToSheetDoc(book({ after: sort }));
    expect(written(sorted).sheet).toContain(sort);
    // A cell that said none of them.
    const other = written(withCells(sorted, says(3, 0, 'Quinces')));
    expect(other.sheet).toContain(sort);
    expect(other.said).toBe('');
    const { all, said } = written(withCells(sorted, says(1, 0, 'Quinces')));
    expect(all).not.toContain('Apricots');
    expect(said).toContain('the order its cells were sorted in');
  });

  it('have the texts of a column before its dates, as the schema has them', () => {
    const [date, text] = [
      '<dateGroupItem year="2024" dateTimeGrouping="year"/>',
      '<filter val="Apricots"/>',
    ];
    const of = (items: string): string =>
      `<autoFilter ref="A1:C4"><filterColumn colId="0"><filters blank="1">${items}</filters></filterColumn></autoFilter>`;
    const { sheet } = written(readXlsxToSheetDoc(book({ after: of(date + text) })));
    expect(sheet).toContain(of(text + date));
  });

  it('leave out what the standard does not know', () => {
    const odd =
      '<autoFilter ref="A1:C4"><filterColumn colId="0"><brandNew val="x"/></filterColumn></autoFilter>';
    const { sheet, said } = written(readXlsxToSheetDoc(book({ after: odd })));
    expect(sheet).toContain('<autoFilter ref="A1:C4"></autoFilter>');
    expect(sheet).not.toContain('brandNew');
    expect(said).toContain('what filters pick');
  });
});

describe('what else a written sheet says of its cells', () => {
  const SCENARIOS =
    '<scenarios current="0"><scenario name="Low" count="1"><inputCells r="B2" val="1234567"/></scenario></scenarios>';
  const IGNORED =
    '<ignoredErrors><ignoredError sqref="B2:B4" numberStoredAsText="1"/></ignoredErrors>';

  it('goes back: scenarios, watched cells and errors that are not to be marked', () => {
    const watched = '<cellWatches><cellWatch r="B2"/></cellWatches>';
    const { sheet, said } = written(
      readXlsxToSheetDoc(book({ after: SCENARIOS + watched + IGNORED })),
    );
    for (const xml of [SCENARIOS, watched, IGNORED]) expect(sheet).toContain(xml);
    expect(said).toBe('');
  });

  it('keeps the scenarios when a cell they set has another value, as Excel does', () => {
    const doc = readXlsxToSheetDoc(book({ after: SCENARIOS + IGNORED }));
    const { sheet, said } = written(withCells(doc, says(1, 1, '9')));
    expect(sheet).toContain(SCENARIOS);
    expect(said).toBe('');
  });

  it('goes without the scenarios where one sets what a changed cell held', () => {
    const rows = [ROWS[0]!, ['Apricots', 1234567, 6], ...ROWS.slice(2)];
    const doc = readXlsxToSheetDoc(book({ rows, after: SCENARIOS + IGNORED }));
    // Another cell has changed.
    expect(written(withCells(doc, says(1, 2, '9'))).sheet).toContain(SCENARIOS);
    const { all, sheet, said } = written(withCells(doc, says(1, 1, '9')));
    expect(all).not.toContain('1234567');
    expect(sheet).toContain(IGNORED);
    expect(said).toContain('scenarios');
  });

  it('sums up ranges of its own sheets, and none of another workbook', () => {
    const of = (ref: string): string =>
      `<dataConsolidate><dataRefs count="1"><dataRef ref="A1:B2" ${ref}/></dataRefs></dataConsolidate>`;
    const sheetOf = (ref: string): string =>
      written(readXlsxToSheetDoc(book({ after: of(ref) }))).sheet;
    expect(sheetOf('sheet="Other"')).toContain(of('sheet="Other"'));
    expect(sheetOf('sheet="Elsewhere"')).not.toContain('dataConsolidate');
  });
});

describe('what a written table says of its columns', () => {
  const COLUMNS =
    '<tableColumns count="3"><tableColumn id="4" name="Fruit" totalsRowLabel="Sum of all"/>' +
    '<tableColumn id="7" name="Price" totalsRowFunction="sum"/>' +
    '<tableColumn id="9" name="Twice" totalsRowFunction="custom"><calculatedColumnFormula>Fruits[[#This Row],[Price]]*2</calculatedColumnFormula>' +
    '<totalsRowFormula>SUM(Fruits[Twice])*1</totalsRowFormula></tableColumn></tableColumns>';
  const FILTERS = `<autoFilter ref="A1:C3">${PICKED}</autoFilter>`;
  const STYLE =
    '<tableStyleInfo name="TableStyleLight1" showFirstColumn="0" showLastColumn="0" showRowStripes="1" showColumnStripes="0"/>';
  const doc = readXlsxToSheetDoc(
    book({
      table: {
        attributes:
          'totalsRowCount="1" comment="ours" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"' +
          ' mc:Ignorable="xr" xmlns:xr="http://schemas.microsoft.com/office/spreadsheetml/2014/revision" xr:uid="{1}"',
        inner: FILTERS + COLUMNS + STYLE,
      },
      formulas: {
        C2: 'Fruits[[#This Row],[Price]]*2',
        C3: 'Fruits[[#This Row],[Price]]*2',
        B4: 'SUBTOTAL(109,Fruits[Price])',
        C4: 'SUM(Fruits[Twice])*1',
      },
    }),
  );

  // Excel offered to repair the first book of ours that had the last two (w8, 2026-12-24).
  it.each([
    ['name="Price"', 'name="Cost"', 'B1 is "Price", its column "Cost"'],
    ['"Sum of all"', '"Sum"', 'the total A4 is "Sum of all", its column says "Sum"'],
    [' totalsRowFunction="sum"', '', 'the total B4 is sum, its column says nothing'],
    [
      '>SUM(Fruits[Twice])*1<',
      '>1<',
      'the total C4 is =SUM(Fruits[Twice])*1, not =1, its column says custom',
    ],
  ])('is at odds with its cells with %s as %s', (was, is, fault) => {
    const parts = unzipSync(writeXlsx(doc).bytes);
    const table = strFromU8(parts[TABLE]!);
    expect(table).toContain(was);
    expect(tableFaults(zipSync({ ...parts, [TABLE]: strToU8(table.replace(was, is)) }))).toEqual([
      fault,
    ]);
  });

  it('is what the file said', () => {
    const { table, said } = written(doc);
    expect(table).toContain(FILTERS);
    expect(table).toContain('comment="ours"');
    // A namespace is declared once, and what names it stays.
    expect(table.match(/xmlns:xr=/g)).toHaveLength(1);
    expect(table.match(/mc:Ignorable=/g)).toHaveLength(1);
    expect(table).toContain('xr:uid="{1}"');
    expect(table).toContain('totalsRowCount="1"');
    for (const words of [
      'id="4" name="Fruit" totalsRowLabel="Sum of all"',
      'id="7" name="Price" totalsRowFunction="sum"',
      '<calculatedColumnFormula>Fruits[[#This Row],[Price]]*2</calculatedColumnFormula><totalsRowFormula>SUM(Fruits[Twice])*1</totalsRowFormula>',
    ]) {
      expect(table).toContain(words);
    }
    expect(said).toBe('');
  });

  it('names a total as its cell does now', () => {
    const { table, all } = written(withCells(doc, says(3, 0, 'Altogether')));
    expect(table).toContain('totalsRowLabel="Altogether"');
    expect(all).not.toContain('Sum of all');
  });

  // A total is a function, a formula or a label in every table of Excel's own; it offers to
  // repair one whose cell holds what its column does not say.
  it.each([
    [
      'a formula of its own',
      'SUM(Fruits[Price])-"a<b"',
      '<tableColumn id="7" name="Price" totalsRowFunction="custom"><totalsRowFormula>SUM(Fruits[Price])-"a&lt;b"</totalsRowFormula></tableColumn>',
    ],
    [
      'the mean of its column',
      'subtotal(101,fruits[price])',
      '<tableColumn id="7" name="Price" totalsRowFunction="average"/>',
    ],
    [
      'the sum of another column',
      'SUBTOTAL(109,Fruits[Twice])',
      '<tableColumn id="7" name="Price" totalsRowFunction="custom"><totalsRowFormula>SUBTOTAL(109,Fruits[Twice])</totalsRowFormula></tableColumn>',
    ],
  ])('works out %s as its cell does now', (_, text, column) => {
    const { table, said } = written(
      withCells(doc, (cell) =>
        cell.row === 3 && cell.column === 1 ? { formula: { text } } : undefined,
      ),
    );
    expect(table).toContain(column);
    expect(said).toBe('');
  });

  /** The workbook with another cell under its prices, or with none. */
  const withTotal = (cell?: Pick<WorksheetCell, 'type' | 'rawValue' | 'inlineText'>): SheetDoc => {
    const [first, ...rest] = doc.sheets;
    const others = first!.grid.cells.filter(({ row, column }) => row !== 3 || column !== 1);
    const cells = cell ? [...others, { ...cell, row: 3, column: 1 }] : others;
    return { ...doc, sheets: [{ ...first!, grid: { ...first!.grid, cells } }, ...rest] };
  };

  it.each([
    [
      'a label for a text',
      { type: 'inlineStr', rawValue: '', inlineText: 'see\nbelow' } as const,
      '<tableColumn id="7" name="Price" totalsRowLabel="see_x000a_below"/>',
    ],
    ['nothing for no cell', undefined, '<tableColumn id="7" name="Price"/>'],
  ])('has %s', (_, cell, column) => {
    const { table, said } = written(withTotal(cell));
    expect(table).toContain(column);
    expect(said).toBe('');
  });

  // Excel's own file (2026-12-24): 19 typed over a sum is a text in its cell and the label.
  it.each([
    ['n', '-19.5', '-19.5'],
    ['b', '1', 'TRUE'],
    ['e', '#N/A', '#N/A'],
  ] as const)('labels a total by a value that stands alone: %s %s', (type, rawValue, text) => {
    const { bytes } = writeXlsx(withTotal({ type, rawValue }));
    expect(tableFaults(bytes)).toEqual([]);
    const again = readXlsxToSheetDoc(bytes);
    const cell = again.sheets[0]!.grid.cells.find(({ row, column }) => row === 3 && column === 1)!;
    expect(cell.formula).toBeUndefined();
    expect(cell.type).not.toBe(type);
    expect(cell.type === 's' ? again.sharedStrings[Number(cell.rawValue)] : cell.inlineText).toBe(
      text,
    );
    const { table, said } = written(withTotal({ type, rawValue }));
    expect(table).toContain(`<tableColumn id="7" name="Price" totalsRowLabel="${text}"/>`);
    expect(said).toBe(
      'a number in the last row of table "Fruits" is written as the text it shows: Excel has a formula or a text there',
    );
  });

  it('keeps the formula of a column when one of its cells has a number, as Excel does', () => {
    const typed = (...rows: ReadonlyArray<number>): SheetDoc =>
      withCells(doc, (cell) =>
        cell.column === 2 && rows.includes(cell.row)
          ? { type: 'n', rawValue: '5', formula: undefined as never }
          : undefined,
      );
    const formula =
      '<calculatedColumnFormula>Fruits[[#This Row],[Price]]*2</calculatedColumnFormula>';
    const one = written(typed(1));
    expect(one.table).toContain(formula);
    expect(one.said).toBe('');
    // The last cell that had it is gone, and so is what it said.
    const all = written(typed(1, 2));
    expect(all.all).not.toContain('Fruits[[#This Row],[Price]]*2');
    expect(all.said).toContain('formulas of the columns of tables');
  });

  it('remembers what a row of totals says that is not shown, as the file does', () => {
    const inner = COLUMNS.replace('Sum of all', 'Total');
    const hidden = readXlsxToSheetDoc(book({ table: { inner } }));
    const { table, said } = written(withCells(hidden, says(0, 2, 'Double')));
    expect(table).toContain('name="Fruit" totalsRowLabel="Total"/>');
    expect(table).toContain('name="Price" totalsRowFunction="sum"/>');
    expect(table).toMatch(
      /name="Double" totalsRowFunction="custom">.*<totalsRowFormula>SUM\(Fruits\[Double\]\)\*1</,
    );
    expect(said).toBe('');
  });

  it('filters by nothing that a changed cell held', () => {
    const { table, all, said } = written(withCells(doc, says(1, 0, 'Quinces')));
    expect(table).toContain('<autoFilter ref="A1:C3"></autoFilter>');
    expect(all).not.toContain('Apricots');
    expect(said).toContain('what filters pick');
  });

  it('names a column in its formulas as its header cell does now', () => {
    const { table, all, said } = written(withCells(doc, says(0, 1, 'Cost & fee')));
    expect(table).toContain('name="Cost &amp; fee"');
    expect(table).toContain(
      '<calculatedColumnFormula>Fruits[[#This Row],[Cost &amp; fee]]*2</calculatedColumnFormula>',
    );
    expect(all).not.toMatch(/Price/);
    expect(said).toBe('');
    // In the table's own brackets, as Excel has one column.
    expect(written(withCells(doc, says(0, 2, 'Double'))).table).toContain(
      '<totalsRowFormula>SUM(Fruits[Double])*1</totalsRowFormula>',
    );
  });

  it('has no formula that finds no column in a table of other columns', () => {
    const { table, said } = written(withTable(doc, { columns: ['Fruit', 'Cost', 'Twice'] }));
    expect(table).not.toContain('calculatedColumnFormula');
    expect(said).toContain('formulas of the columns of tables');
  });

  it('is called by the name formulas know, where a file has no other', () => {
    const parts = unzipSync(book({ table: { inner: COLUMNS } }));
    parts[TABLE] = strToU8(strFromU8(parts[TABLE]!).replace(' name="Fruits"', ''));
    const read = readXlsxToSheetDoc(zipSync(parts));
    expect(read.sheets[0]!.grid.tables![0]!.name).toBe('Fruits');
    expect(written(read).table).toContain('displayName="Fruits"');
  });

  it('is the plain table of the tree where the table is elsewhere', () => {
    const { table, said } = written(
      withTable(doc, {
        ref: { startRow: 0, endRow: 2, startColumn: 0, endColumn: 2 },
        totalsRowCount: 0,
      }),
    );
    expect(table).toContain('ref="A1:C3"');
    expect(table).not.toContain('Apricots');
    expect(table).not.toContain('totalsRowFunction');
    expect(said).toContain('what a table says of its former range');
  });

  it('is of a plain table where the file asks a query or maps XML', () => {
    const asked = readXlsxToSheetDoc(
      book({
        table: {
          attributes: 'tableType="queryTable" connectionId="3" insertRow="1"',
          inner:
            '<tableColumns count="3"><tableColumn id="1" name="Fruit" queryTableFieldId="1" uniqueName="u"/><tableColumn id="2" name="Price"/><tableColumn id="3" name="Twice"><xmlColumnPr mapId="1" xpath="/a" xmlDataType="string"/></tableColumn></tableColumns>',
        },
      }),
    );
    const { table } = written(asked);
    expect(table).toContain('insertRow="1"');
    expect(table).not.toMatch(/tableType|connectionId|queryTableFieldId|uniqueName|xmlColumnPr/);
    expect(written(withCells(asked, says(1, 1, '5'))).table).not.toContain('insertRow');
  });
});
