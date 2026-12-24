// E-SHEET SE2/SE3 — frozen panes. SE2 parses <sheetView><pane state="frozen">
// into the SheetDoc IR (a VIEW setting — no print/PDF effect, carried for the
// round-trip and HTML sticky panes). SE3's HTML tests live alongside.

import { describe, expect, it } from 'vitest';

import { buildXlsx } from './fixtures/build-xlsx';
import { Ream } from '@/core/converter/ream';
import { projectSheetDoc } from '@/excel/sheet-to-flow';
import { readXlsxToSheetDoc } from '@/excel/xlsx-reader';
import { writeXlsx } from '@/excel/xlsx-writer';

const paneOf = (xlsx: Uint8Array) => readXlsxToSheetDoc(xlsx).sheets[0]!.grid.pane;

const htmlOf = async (xlsx: Uint8Array): Promise<string> =>
  new TextDecoder().decode(await Ream.parse(xlsx).convert('html'));

describe('frozen panes — parsing (E-SHEET SE2)', () => {
  it('reads frozen rows and columns from <pane state="frozen">', () => {
    const xlsx = buildXlsx({
      rows: [
        [1, 2],
        [3, 4],
      ],
      freeze: { rows: 1, cols: 2 },
    });
    expect(paneOf(xlsx)).toEqual({ frozenRows: 1, frozenCols: 2 });
  });

  it('reads a frozen top row only', () => {
    expect(paneOf(buildXlsx({ rows: [[1], [2]], freeze: { rows: 1 } }))).toEqual({
      frozenRows: 1,
      frozenCols: 0,
    });
  });

  it('reads frozen leading columns only', () => {
    expect(paneOf(buildXlsx({ rows: [[1, 2, 3]], freeze: { cols: 2 } }))).toEqual({
      frozenRows: 0,
      frozenCols: 2,
    });
  });

  it('leaves pane undefined when the sheet has no freeze', () => {
    expect(paneOf(buildXlsx({ rows: [[1]] }))).toBeUndefined();
  });
});

describe('gridlines in the view (§18.3.1.87)', () => {
  const gridOf = (xlsx: Uint8Array) => readXlsxToSheetDoc(xlsx).sheets[0]!.grid.showGridLines;

  it('reads showGridLines="0", and nothing when the view says nothing', () => {
    expect(gridOf(buildXlsx({ sheets: [{ name: 'S', rows: [[1]], hideGridLines: true }] }))).toBe(
      false,
    );
    expect(gridOf(buildXlsx({ rows: [[1]] }))).toBeUndefined();
  });

  it('keeps hidden gridlines through a round trip, beside a frozen pane', async () => {
    const xlsx = buildXlsx({
      sheets: [{ name: 'S', rows: [[1], [2]], hideGridLines: true, freeze: { rows: 1 } }],
    });
    const again = await Ream.parse(xlsx).convert('xlsx');
    expect(gridOf(again)).toBe(false);
    expect(paneOf(again)).toEqual({ frozenRows: 1, frozenCols: 0 });
  });
});

describe('noughts in the view (§18.3.1.87)', () => {
  const ROWS = [
    ['none', 0],
    ['least', 0.25],
    ['no', false],
    ['one', 1],
  ];
  const hidden = buildXlsx({ sheets: [{ name: 'S', rows: ROWS, hideZeros: true }] });
  const shown = buildXlsx({ sheets: [{ name: 'S', rows: ROWS }] });
  const tableOf = async (xlsx: Uint8Array): Promise<string> =>
    new TextDecoder().decode(await Ream.parse(xlsx).convert('md'));
  const wordsOf = (byLibreOffice: boolean): string =>
    JSON.stringify(projectSheetDoc(readXlsxToSheetDoc(hidden), { byLibreOffice }).body);

  it('are blank where the sheet says so, and only the noughts', async () => {
    expect(await tableOf(shown)).toMatch(/none \| 0 /);
    const table = await tableOf(hidden);
    expect(table).toMatch(/none \| +\|/);
    expect(table).toContain('| least | 0.25 |');
    expect(table).toContain('| no | FALSE |');
    expect(table).toContain('| one | 1 |');
  });

  it('stay on LibreOffice’s pages, which ask the style of the page', () => {
    expect(wordsOf(true)).toContain('"text":"0"');
    expect(wordsOf(false)).not.toContain('"text":"0"');
  });

  it('are told apart by the value, not by what the format makes of it', () => {
    const grid = readXlsxToSheetDoc(hidden).sheets[0]!.grid;
    expect(grid.showZeros).toBe(false);
    expect(grid.cells.find((c) => c.row === 0 && c.column === 1)!.rawValue).toBe('0');
    expect(readXlsxToSheetDoc(shown).sheets[0]!.grid.showZeros).toBeUndefined();
  });

  it('are written back as hidden, and shown where a caller asks for it', () => {
    const doc = readXlsxToSheetDoc(hidden);
    const viewOf = (d: typeof doc) => readXlsxToSheetDoc(writeXlsx(d).bytes).sheets[0]!.grid;
    expect(viewOf(doc).showZeros).toBe(false);
    const [sheet] = doc.sheets;
    const { showZeros: _, ...grid } = sheet!.grid;
    expect(viewOf({ ...doc, sheets: [{ ...sheet!, grid }] }).showZeros).toBeUndefined();
  });
});

describe('frozen panes — HTML sticky (E-SHEET SE3)', () => {
  it('pins a frozen top row and first column with position:sticky', async () => {
    const xlsx = buildXlsx({
      rows: [
        ['H1', 'H2'],
        ['a', 'b'],
      ],
      freeze: { rows: 1, cols: 1 },
    });
    const html = await htmlOf(xlsx);
    expect(html).toContain('position:sticky');
    expect(html).toContain('top:0pt'); // frozen top row pins to the top
    expect(html).toContain('left:0pt'); // frozen first column pins to the left
    expect(html).toContain('z-index:3'); // the corner cell sits above both
  });

  it('does not emit sticky styling for a sheet with no freeze', async () => {
    const html = await htmlOf(
      buildXlsx({
        rows: [
          ['a', 'b'],
          ['c', 'd'],
        ],
      }),
    );
    expect(html).not.toContain('position:sticky');
  });
});
