// E-SHEET SD1 — xlsx-writer: SheetDoc → .xlsx through the core OPC writer.
// Structural checks + a basic read→write→read round-trip; the full IR-identity
// gate over a fixture matrix lives in xlsx-roundtrip.test.ts (SD2).

import { describe, expect, it } from 'vitest';

import { buildXlsx } from './fixtures/build-xlsx';
import { readXlsxToSheetDoc } from '@/excel/xlsx-reader';
import { writeXlsx } from '@/excel/xlsx-writer';
import { OpcPackage } from '@/core/opc';
import { Ream } from '@/core/converter/ream';
import { createConverter } from '@/core/converter/facade';

const STYLES = `
  <fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="12"/><color rgb="FFFF0000"/><name val="Arial"/></font></fonts>
  <fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FFFFFF00"/></patternFill></fill></fills>
  <borders count="1"><border/></borders>
  <cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/><xf numFmtId="0" fontId="1" fillId="1" borderId="0" applyFont="1" applyFill="1"/></cellXfs>`;

describe('xlsx-writer — structure (E-SHEET SD1)', () => {
  it('emits a valid OPC package with the workbook parts', () => {
    const sheet = readXlsxToSheetDoc(buildXlsx({ rows: [[1, 'hi']] }));
    const bytes = writeXlsx(sheet).bytes;
    // PK zip magic.
    expect(bytes[0]).toBe(0x50);
    expect(bytes[1]).toBe(0x4b);
    // Re-readable by our own reader.
    const back = readXlsxToSheetDoc(bytes);
    expect(back.sheets).toHaveLength(1);
    expect(back.sheets[0]!.name).toBe('Sheet1');
  });

  it('Ream.parse(xlsx).convert("xlsx") yields a re-readable workbook', async () => {
    const xlsx = buildXlsx({ rows: [[42, 'x']], stylesXml: STYLES });
    const out = await Ream.parse(xlsx).convert('xlsx');
    const back = readXlsxToSheetDoc(out);
    expect(back.sheets[0]!.grid.cells.length).toBe(2);
  });

  it("the facade converts a spreadsheet input with to: 'xlsx'", async () => {
    const conv = createConverter();
    const xlsx = buildXlsx({ rows: [[1, 'x']] });
    const { bytes } = await conv.convert(xlsx, { to: 'xlsx' });
    const back = readXlsxToSheetDoc(bytes);
    expect(back.sheets[0]!.grid.cells.length).toBe(2);
  });
});

describe('xlsx-writer — round-trip basics (E-SHEET SD1)', () => {
  it('preserves cells, types, shared strings and merges', () => {
    const original = readXlsxToSheetDoc(
      buildXlsx({
        rows: [
          [1, 'alpha'],
          [2, 'beta'],
        ],
        mergeRefs: ['A1:B1'],
        stylesXml: STYLES,
      }),
    );
    const round = readXlsxToSheetDoc(writeXlsx(original).bytes);

    expect(round.sharedStrings).toEqual(original.sharedStrings);
    expect(round.sheets[0]!.grid.cells).toEqual(original.sheets[0]!.grid.cells);
    expect(round.sheets[0]!.grid.merges).toEqual(original.sheets[0]!.grid.merges);
    expect(round.sheets[0]!.grid.maxRow).toBe(original.sheets[0]!.grid.maxRow);
    expect(round.sheets[0]!.grid.maxColumn).toBe(original.sheets[0]!.grid.maxColumn);
  });

  // A hidden sheet came back shown, and so did hidden rows and columns.
  it('keeps hidden rows, columns and sheets hidden', () => {
    const read = readXlsxToSheetDoc(buildXlsx({ rows: [[1, 'a'], [2, 'b'], [3]] }));
    const [first] = read.sheets;
    const grid = {
      ...first!.grid,
      columns: [
        { min: 1, max: 1, widthChars: 9 },
        { min: 2, max: 3, widthChars: 9, hidden: true },
      ],
      rowHeights: [
        { row: 1, heightPt: 20, customHeight: true, hidden: true },
        { row: 2, heightPt: 0, customHeight: false, hidden: true },
      ],
    };
    const doc = {
      ...read,
      sheets: [
        { ...first!, grid },
        { ...first!, name: 'Kept', hidden: true },
      ],
    };
    const back = readXlsxToSheetDoc(writeXlsx(doc).bytes);
    expect(back.sheets.map((s) => s.hidden === true)).toEqual([false, true]);
    expect(back.sheets[0]!.grid.columns).toEqual(grid.columns);
    expect(back.sheets[0]!.grid.rowHeights).toEqual(grid.rowHeights);
  });

  it('round-trips the style table (fonts, fills, cellXfs)', () => {
    const original = readXlsxToSheetDoc(buildXlsx({ rows: [[1]], stylesXml: STYLES }));
    const round = readXlsxToSheetDoc(writeXlsx(original).bytes);
    expect(round.styles.fonts).toEqual(original.styles.fonts);
    expect(round.styles.fills).toEqual(original.styles.fills);
    expect(round.styles.cellXfs).toEqual(original.styles.cellXfs);
  });
});

describe('xlsx-writer — whole columns and rows', () => {
  const grid = (sheet: ReturnType<typeof readXlsxToSheetDoc>) => sheet.sheets[0]!.grid;

  it('writes the format of a row and of a column, and the width beside it', () => {
    const original = readXlsxToSheetDoc(
      buildXlsx({
        rows: [['a'], [null], ['c']],
        columns: [
          { min: 1, max: 1, widthChars: 12 },
          { min: 2, max: 4, widthChars: 9, styleIndex: 1 },
        ],
        rowHeights: [{ row: 1, heightPt: 15, styleIndex: 1 }],
        stylesXml: STYLES,
      }),
    );
    const round = readXlsxToSheetDoc(writeXlsx(original).bytes);
    expect(grid(original).columnStyles).toHaveLength(1);
    expect(grid(round).columnStyles).toEqual(grid(original).columnStyles);
    expect(grid(round).rowStyles).toEqual([{ row: 1, styleIndex: 1 }]);
    expect(grid(round).columns).toEqual(grid(original).columns);
  });

  // Excel prints a <col> that states a format and no width as no column at all.
  it('states a width with every format, cut where either ends', () => {
    const doc = readXlsxToSheetDoc(buildXlsx({ rows: [['a']], stylesXml: STYLES }));
    const [sheet] = doc.sheets;
    const model = {
      ...doc,
      sheets: [
        {
          ...sheet!,
          grid: {
            ...sheet!.grid,
            columns: [{ min: 1, max: 4, widthChars: 6 }],
            columnStyles: [{ min: 3, max: 6, styleIndex: 1 }],
          },
        },
      ],
    };
    const xml = new TextDecoder().decode(
      OpcPackage.open(writeXlsx(model).bytes).getPart('xl/worksheets/sheet1.xml'),
    );
    expect(xml.match(/<col [^>]*>/g)).toEqual([
      '<col min="1" max="2" width="6" customWidth="1"/>',
      '<col min="3" max="4" width="6" customWidth="1" style="1"/>',
      '<col min="5" max="6" width="9.140625" style="1"/>',
    ]);
  });
});
