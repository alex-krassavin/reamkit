// Workbooks saved without results: which formulas are worked out as the file is
// opened, what the cells then hold, and what is said of the others. The numbers of
// the first test are those of tdf147955.xlsx, which Apache POI wrote; LibreOffice
// opens it with 892.75, 130.25 and 762.50 where the file stores 0.

import { strToU8, zipSync } from 'fflate';
import { describe, expect, it } from 'vitest';

import { expectLinear } from './fixtures/cost-growth';
import type { Loss } from '@/core/ir';

import { Ream, createConverter } from '@/index';
import { readXlsxToSheetDoc } from '@/excel/xlsx-reader';

const MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const OFFICE = 'http://schemas.openxmlformats.org/officeDocument/2006';
const PACKAGE = 'http://schemas.openxmlformats.org/package/2006';

interface Book {
  /** The rows of each sheet: cells as XML without their `r`. */
  readonly sheets: ReadonlyArray<ReadonlyArray<ReadonlyArray<string>>>;
  readonly calcPr?: string;
  readonly names?: string;
  /** `<row>` attributes by the row's place. */
  readonly rows?: Readonly<Record<number, string>>;
}

function letters(column: number): string {
  return column < 26
    ? String.fromCharCode(65 + column)
    : letters(Math.floor(column / 26) - 1) + letters(column % 26);
}

function workbook({ sheets, calcPr = '', names = '', rows = {} }: Book): Uint8Array {
  const each = <T>(make: (n: number) => T): Array<T> => sheets.map((_, i) => make(i + 1));
  const parts: Record<string, string> = {
    '[Content_Types].xml':
      `<Types xmlns="${PACKAGE}/content-types"><Default Extension="rels" ContentType=` +
      `"application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ` +
      `ContentType="application/xml"/></Types>`,
    '_rels/.rels':
      `<Relationships xmlns="${PACKAGE}/relationships"><Relationship Id="rId1" ` +
      `Type="${OFFICE}/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
    'xl/workbook.xml':
      `<workbook xmlns="${MAIN}" xmlns:r="${OFFICE}/relationships"><sheets>` +
      each((n) => `<sheet name="S${n}" sheetId="${n}" r:id="rId${n}"/>`).join('') +
      `</sheets><definedNames>${names}</definedNames>${calcPr}</workbook>`,
    'xl/_rels/workbook.xml.rels':
      `<Relationships xmlns="${PACKAGE}/relationships">` +
      each(
        (n) =>
          `<Relationship Id="rId${n}" Type="${OFFICE}/relationships/worksheet" ` +
          `Target="worksheets/sheet${n}.xml"/>`,
      ).join('') +
      '</Relationships>',
  };
  sheets.forEach((sheet, i) => {
    const data = sheet.map((cells, r) => {
      const inner = cells.map((cell, c) =>
        cell === '' ? '' : cell.replace('<c', `<c r="${letters(c)}${r + 1}"`),
      );
      return `<row r="${r + 1}"${rows[r] ?? ''}>${inner.join('')}</row>`;
    });
    parts[`xl/worksheets/sheet${i + 1}.xml`] =
      `<worksheet xmlns="${MAIN}"><sheetData>${data.join('')}</sheetData></worksheet>`;
  });
  return zipSync(Object.fromEntries(Object.entries(parts).map(([k, v]) => [k, strToU8(v)])));
}

const v = (value: number): string => `<c><v>${value}</v></c>`;
/** A formula a program wrote without working it out: 0 for its result. */
const f = (formula: string, result = '<v>0</v>'): string => `<c><f>${formula}</f>${result}</c>`;

interface Read {
  /** The stored text of every cell, sheet by sheet, by its place. */
  readonly cells: ReadonlyArray<Record<string, string>>;
  readonly losses: ReadonlyArray<Loss>;
}

function read(book: Book, now?: Date): Read {
  const losses: Array<Loss> = [];
  const doc = readXlsxToSheetDoc(workbook(book), losses, now);
  return {
    cells: doc.sheets.map(({ grid }) =>
      Object.fromEntries(
        grid.cells.map((c) => [
          `${letters(c.column)}${c.row + 1}`,
          `${c.type}:${c.rawValue}${c.uncalculated ? '?' : ''}`,
        ]),
      ),
    ),
    losses,
  };
}

const EXCEL = '<calcPr calcId="191029"/>';
const ON_LOAD = '<calcPr calcId="191029" fullCalcOnLoad="1"/>';

describe('formulas are worked out as a workbook is opened', () => {
  it('where no version of Excel calculated it, in the order they need each other', () => {
    const { cells, losses } = read({
      sheets: [
        [[f('B1-B2')], [f('S2!A1*2')], [f('SUM(A1:A2)')]].map((row, r) => [
          ...row,
          [f('892.75'), f('130.25'), ''][r]!,
        ]),
        [[v(21)]],
      ],
    });
    expect(cells[0]).toEqual({
      A1: 'n:762.5',
      A2: 'n:42',
      A3: 'n:804.5',
      B1: 'n:892.75',
      B2: 'n:130.25',
    });
    expect(losses).toEqual([]);
  });

  it('where the workbook asks for it', () => {
    const book = { sheets: [[[v(2), f('A1*3', '<v>99</v>')]]] };
    expect(read({ ...book, calcPr: ON_LOAD }).cells[0]!['B1']).toBe('n:6');
    expect(read({ ...book, calcPr: EXCEL }).cells[0]!['B1']).toBe('n:99');
  });

  it('and else only where no result is stored', () => {
    const { cells } = read({
      calcPr: EXCEL,
      sheets: [[[v(2), f('A1*3', ''), f('A1*4', '<v>99</v>'), '<c t="str"><f>""</f><v></v></c>']]],
    });
    expect(cells[0]).toEqual({ A1: 'n:2', B1: 'n:6', C1: 'n:99', D1: 'str:' });
  });

  it('but not where it is calculated by hand, which is said where a result is missing', () => {
    const sheets = [[[v(5)], [f('A1*2', '<v>3</v>')], [f('A1*3', '')]]];
    const byHand = read({ sheets, calcPr: '<calcPr calcMode="manual"/>' });
    expect(byHand.cells[0]).toMatchObject({ A2: 'n:3' });
    expect(byHand.cells[0]!['A3']).toMatch(/\?$/);
    expect(byHand.losses.map((loss) => loss.detail)).toEqual([
      expect.stringMatching(/^1 formula\(s\) .*the workbook is calculated by hand \(1\)$/),
    ]);
    const asked = read({ sheets, calcPr: '<calcPr calcMode="manual" fullCalcOnLoad="1"/>' });
    expect(asked.cells[0]).toMatchObject({ A2: 'n:10', A3: 'n:15' });
  });

  it('while LibreOffice, which names no version, is taken at its word', () => {
    const { cells, losses } = read({
      calcPr: '<calcPr iterateCount="100" refMode="A1" iterate="false" iterateDelta="0.001"/>',
      sheets: [[[v(2), f('A1*3', '<v>99</v>'), f('NOSUCH(1)')]]],
    });
    expect(cells[0]!['B1']).toBe('n:99');
    expect(losses).toEqual([]);
  });

  it('with results of every kind', () => {
    const { cells } = read({
      sheets: [
        [[f('"a"&amp;1'), f('1=1'), f('1/0'), f('E1'), '', '<c t="str"><f>5</f><v>x</v></c>']],
      ],
    });
    expect(cells[0]).toEqual({ A1: 'str:a1', B1: 'b:1', C1: 'e:#DIV/0!', D1: 'n:0', F1: 'n:5' });
  });

  it('shared formulas moved from the cell that has them', () => {
    const { cells } = read({
      sheets: [
        [
          [v(1), '<c><f t="shared" ref="B1:B3" si="0">A1*$A$1+S2!A1</f><v>0</v></c>'],
          [v(2), '<c><f t="shared" si="0"/><v>0</v></c>'],
          [v(3), '<c><f t="shared" si="0"/><v>0</v></c>'],
        ],
        [[v(10)], [v(20)], [v(30)]],
      ],
    });
    expect([cells[0]!['B1'], cells[0]!['B2'], cells[0]!['B3']]).toEqual(['n:11', 'n:22', 'n:33']);
  });

  it('a shared subtotal passed over by the others that share it', () => {
    const subtotal = (attributes: string, formula = ''): string =>
      `<c><f t="shared" si="3"${attributes}>${formula}</f><v>0</v></c>`;
    const { cells } = read({
      sheets: [
        [
          [v(5), v(1)],
          [subtotal(' ref="A2:B2"', 'SUBTOTAL(9,A1:A1)'), subtotal('')],
          [f('SUBTOTAL(9,A1:A2)'), f('SUBTOTAL(9,B1:B2)')],
        ],
      ],
    });
    expect(cells[0]).toMatchObject({ A2: 'n:5', B2: 'n:1', A3: 'n:5', B3: 'n:1' });
  });

  it('array formulas over their range, and a formula of one cell in its own row', () => {
    const { cells, losses } = read({
      sheets: [
        [
          [v(1), '<c><f t="array" ref="B1:B3">A1:A2*2</f><v>0</v></c>', f('A1:A3*10')],
          [v(2), '<c><v>0</v></c>', f('A1:A3*10')],
          [v(3), '<c><v>0</v></c>', '<c><f t="array" ref="C3">SUM(A1:A3*A1:A3)</f><v>0</v></c>'],
        ],
      ],
    });
    expect(cells[0]).toMatchObject({ B1: 'n:2', B2: 'n:4', B3: 'e:#N/A' });
    expect(cells[0]).toMatchObject({ C1: 'n:10', C2: 'n:20', C3: 'n:14' });
    expect(losses).toEqual([]);
  });

  it('names and subtotals, the hidden rows and other subtotals passed over', () => {
    const { cells } = read({
      names: '<definedName name="Rate">S1!$A$1</definedName>',
      sheets: [
        [
          [v(5), f('Rate*2')],
          [v(7), ''],
          [f('SUBTOTAL(9,A1:A2)'), ''],
          [v(1), ''],
          [f('SUBTOTAL(109,A1:A4)'), f('SUBTOTAL(103,A1:A4)')],
        ],
      ],
      rows: { 3: ' hidden="1"' },
    });
    expect(cells[0]).toMatchObject({ B1: 'n:10', A3: 'n:12', A5: 'n:12', B5: 'n:2' });
  });
});

describe('a formula that is not worked out keeps what is stored and is told of', () => {
  it('with those that use it, the reasons counted', () => {
    const { cells, losses } = read({
      calcPr: ON_LOAD,
      sheets: [
        [
          [f('NOSUCH(1)', '<v>7</v>'), f('A1+1', '<v>8</v>'), f('B1+1', '<v>9</v>')],
          [f('B2'), f('A2'), f('2+2')],
        ],
      ],
    });
    expect(cells[0]).toEqual({
      A1: 'n:7',
      B1: 'n:8',
      C1: 'n:9',
      A2: 'n:0',
      B2: 'n:0',
      C2: 'n:4',
    });
    expect(losses).toEqual([
      {
        severity: 'degraded',
        feature: 'formulas',
        detail:
          '5 formula(s) without a calculated result are not worked out and show what the file ' +
          'stores: the function NOSUCH (3), a formula that depends on itself (2)',
        where: 'sheet "S1"',
      },
    ]);
  });

  it('but not one whose stored result somebody worked out', () => {
    const { losses } = read({ sheets: [[[f('NOSUCH(1)', '<v>7</v>'), f('NOSUCH(2)')]]] });
    expect(losses.map((l) => l.detail)).toEqual([expect.stringMatching(/^1 formula\(s\)/)]);
  });

  it('as one is that asks for the day, until it is given one', async () => {
    const book = { sheets: [[[f('YEAR(TODAY())'), f('A1+1')]]] };
    expect(read(book).losses[0]?.detail).toContain('TODAY() without a date set as `now` (2)');
    const now = new Date('2026-12-23');
    expect(read(book, now)).toEqual({ cells: [{ A1: 'n:2026', B1: 'n:2027' }], losses: [] });

    const bytes = workbook(book);
    const text = (b: Uint8Array): string => new TextDecoder().decode(b);
    const ream = Ream.parse(bytes);
    expect(text(await ream.convert('md'))).toContain('| 0 | 0 |');
    const dated = await ream.convertWithReport('md', { now });
    expect(text(dated.bytes)).toContain('| 2026 | 2027 |');
    expect(dated.losses.filter((l) => l.feature === 'formulas')).toEqual([]);
    // The sheet is still a sheet: it can be written as one.
    const again = readXlsxToSheetDoc(await ream.convert('xlsx', { now }));
    expect(again.sheets[0]?.grid.cells.map((c) => c.rawValue)).toEqual(['2026', '2027']);
    const { bytes: written } = await createConverter().convert(bytes, { to: 'xlsx', now });
    expect(readXlsxToSheetDoc(written).sheets[0]?.grid.cells[0]?.rawValue).toBe('2026');
  });

  it('as a data table is, and what spilled over its neighbours', () => {
    const { losses } = read({
      calcPr: ON_LOAD,
      sheets: [
        [
          [
            '<c><f t="dataTable" ref="A1:A2" dt2D="0" dtr="0" r1="C1"/><v>3</v></c>',
            '<c t="e"><f t="array" ref="B1">C1:C2</f><v>#SPILL!</v></c>',
          ],
        ],
      ],
    });
    expect(losses[0]?.detail).toContain('a data table (1), a spill (1)');
  });
});

describe('what working a workbook out costs', () => {
  it('is that of its formulas, in a chain of them as well', () => {
    expectLinear((n) => {
      const rows = Array.from({ length: n }, (_, r) => [r === 0 ? v(1) : f(`A${r}+1`)]);
      const bytes = workbook({ sheets: [rows] });
      return () => chain(bytes, n);
    }, 2000);
  });

  function chain(bytes: Uint8Array, n: number): void {
    const cells = readXlsxToSheetDoc(bytes).sheets[0]!.grid.cells;
    expect(cells.at(-1)?.rawValue).toBe(String(n));
  }
});
