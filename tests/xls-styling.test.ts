// XLS-4 — BIFF8 cell styling. A styled `.xls` (FONT / FORMAT / XF / PALETTE
// records) reads into the same XlsxStyles model the OOXML path uses, so the print
// model renders a legacy workbook's fonts, fills, borders, number formats and
// alignment. Asserts the parsed style table, the cell→XF link, and the end-to-end
// resolved run props + shading + formatted number through the projection.

import { describe, expect, it } from 'vitest';

import { buildXls, fontRec, formatRec, labelSstRec, numberRec, xfRec } from './fixtures/build-xls';
import type { BodyElement } from '@/core/document-model';
import { readXlsToSheetDoc } from '@/excel/xls/biff-reader';
import { projectSheetDoc } from '@/excel/sheet-to-flow';
import { readXlsxToSheetDoc } from '@/excel/xlsx-reader';
import { writeXlsx } from '@/excel/xlsx-writer';

// A styled workbook: font 1 = bold red 14pt; XF 1 = that font + a custom percent
// format + a yellow solid fill + a thin black bottom border + centre alignment.
// Palette indices: 10 = red (FF0000), 13 = yellow (FFFF00), 8 = black (000000).
const styledXls = (): Uint8Array =>
  buildXls({
    sst: ['Hi'],
    styleRecords: [
      fontRec({}), // font 0 (default)
      fontRec({ sizePt: 14, bold: true, colorIndex: 10 }), // font 1
      formatRec(164, '0.00%'),
      xfRec({}), // XF 0 (default)
      xfRec({
        fontId: 1,
        numFmtId: 164,
        halign: 2, // center
        fill: { pattern: 1, fg: 13 }, // solid yellow
        bottom: { style: 1, colorIndex: 8 }, // thin black
      }), // XF 1
    ],
    sheets: [{ name: 'S', records: [numberRec(0, 0, 0.5, 1), labelSstRec(1, 0, 0, 1)] }],
  });

describe('xls styling — parsed style table (XLS-4)', () => {
  const styles = readXlsToSheetDoc(styledXls()).styles;
  const xf = styles.cellXfs[1]!;

  it('reads the font (bold, colour, size) with the index-skip honoured', () => {
    expect(styles.fonts[1]).toMatchObject({ sizePt: 14, bold: true, colorHex: 'FF0000' });
  });

  it('reads a custom number format', () => {
    expect(styles.numFmts.get(164)).toBe('0.00%');
  });

  it('links the XF to its font, format, fill and border', () => {
    expect(xf.fontId).toBe(1);
    expect(xf.numFmtId).toBe(164);
    expect(styles.fills[xf.fillId]).toMatchObject({ patternType: 'solid', fgColorHex: 'FFFF00' });
    expect(styles.borders[xf.borderId]?.bottom).toMatchObject({
      style: 'thin',
      colorHex: '000000',
    });
    expect(xf.alignment?.horizontal).toBe('center');
  });

  it('sets the cell style index to its XF', () => {
    const a1 = readXlsToSheetDoc(styledXls()).sheets[0]!.grid.cells.find(
      (c) => c.row === 0 && c.column === 0,
    );
    expect(a1?.styleIndex).toBe(1);
  });
});

describe('xls styling — resolved end to end (XLS-4)', () => {
  const a1 = (() => {
    const flow = projectSheetDoc(readXlsToSheetDoc(styledXls()));
    const table = flow.body.find((el) => el.kind === 'table');
    if (table?.kind !== 'table') throw new Error('expected a grid table');
    return table.table.rows[0]!.cells[0]!;
  })();

  const firstRun = (content: ReadonlyArray<BodyElement>) => {
    for (const el of content) {
      if (el.kind === 'paragraph' && el.paragraph.runs.length > 0) return el.paragraph.runs[0]!;
    }
    throw new Error('no run');
  };

  it('renders the cell fill', () => {
    expect(a1.properties.shading?.colorHex).toBe('FFFF00');
  });

  it('renders the bold red 14pt font and centres the cell', () => {
    const run = firstRun(a1.content);
    expect(run.properties.bold).toBe(true);
    expect(run.properties.colorHex).toBe('FF0000');
    expect(run.properties.fontSizePt).toBe(14);
    expect(
      a1.content.some(
        (el) => el.kind === 'paragraph' && el.paragraph.properties.alignment === 'center',
      ),
    ).toBe(true);
  });

  it('applies the custom number format to the value', () => {
    expect(firstRun(a1.content).text).toBe('50.00%');
  });
});

describe('the fonts inside a string of an .xls', () => {
  const doc = readXlsToSheetDoc(
    buildXls({
      sst: [
        'one font',
        // The last begins where the text ends, as Excel may write it.
        {
          text: 'plain bold H2',
          runs: [
            [6, 1],
            [10, 0],
            [12, 5],
            [13, 0],
          ],
        },
        { text: 'Ωmega', runs: [[0, 1]] },
      ],
      styleRecords: [
        fontRec({ name: 'Arial' }),
        fontRec({ sizePt: 14, bold: true, colorIndex: 10, name: 'Tahoma' }),
        fontRec({}),
        fontRec({}),
        fontRec({ sizePt: 8, sss: 2, name: 'Arial' }), // the fifth record is font 5
        xfRec({}),
      ],
      sheets: [{ name: 'S', records: [0, 1, 2].map((i) => labelSstRec(i, 0, i)) }],
    }),
  );
  const plain = { bold: false, italic: false, strike: false };
  const tahoma = { ...plain, bold: true, colorHex: 'FF0000', sizePt: 14, fontName: 'Tahoma' };

  it('reads each piece in the font it names, the first in the cell’s', () => {
    expect(doc.sharedStringRuns).toEqual([
      undefined,
      [
        { text: 'plain ' },
        { text: 'bold', ...tahoma },
        { text: ' H', ...plain, sizePt: 10, fontName: 'Arial' },
        { text: '2', ...plain, sizePt: 8, fontName: 'Arial', vertAlign: 'subscript' },
      ],
      [{ text: 'Ωmega', ...tahoma }],
    ]);
  });

  it('has a font that is raised or lowered in a written .xlsx', () => {
    expect(doc.styles.fonts.map((font) => font.vertAlign)).toEqual([
      undefined,
      undefined,
      undefined,
      undefined,
      undefined,
      'subscript',
    ]);
    const { styles } = readXlsxToSheetDoc(writeXlsx(doc).bytes);
    expect(styles.fonts[5]).toMatchObject({ vertAlign: 'subscript', sizePt: 8 });
  });

  it('draws them so', () => {
    const table = projectSheetDoc(doc).body.find((el) => el.kind === 'table');
    if (table?.kind !== 'table') throw new Error('expected a grid');
    const paragraph = table.table.rows[1]!.cells[0]!.content[0];
    if (paragraph?.kind !== 'paragraph') throw new Error('expected text');
    expect(
      paragraph.paragraph.runs.map((r) => ('text' in r ? [r.text, r.properties.bold ?? false] : r)),
    ).toEqual([
      ['plain ', false],
      ['bold', true],
      [' H', false],
      ['2', false],
    ]);
  });

  it('has none where every string is in one font', () => {
    expect(readXlsToSheetDoc(styledXls()).sharedStringRuns).toBeUndefined();
  });
});

describe('the diagonal borders of an .xls', () => {
  it.each([
    [1, { diagonalDown: true }],
    [2, { diagonalUp: true }],
    [3, { diagonalDown: true, diagonalUp: true }],
  ])('reads corners %i', (corners, sides) => {
    const { styles } = readXlsToSheetDoc(
      buildXls({
        styleRecords: [
          fontRec({}),
          xfRec({
            fill: { pattern: 1, fg: 13 },
            top: { style: 2, colorIndex: 10 },
            diagonal: { corners, style: 1, colorIndex: 10 },
          }),
        ],
        sheets: [{ name: 'S', records: [numberRec(0, 0, 1)] }],
      }),
    );
    const xf = styles.cellXfs[0]!;
    expect(styles.borders[xf.borderId]).toEqual({
      top: { style: 'medium', colorHex: 'FF0000' },
      diagonal: { style: 'thin', colorHex: 'FF0000' },
      ...sides,
    });
    expect(styles.fills[xf.fillId]).toMatchObject({ patternType: 'solid', fgColorHex: 'FFFF00' });
  });
});
