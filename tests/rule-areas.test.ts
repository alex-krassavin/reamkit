import { describe, expect, it } from 'vitest';

import { buildXlsx } from './fixtures/build-xlsx';
import { projectSheetDoc } from '@/excel/sheet-to-flow';
import { readXlsxToSheetDoc } from '@/excel/xlsx-reader';

/** Which cells of a 4 × 4 sheet, its numbers 1 to 16 row by row, a rule over `sqref` marks. */
const marked = (sqref: string, formula: string): ReadonlyArray<string> =>
  projectSheetDoc(
    readXlsxToSheetDoc(
      buildXlsx({
        rows: [0, 1, 2, 3].map((r) =>
          [0, 1, 2, 3].map((c) => ({ value: 4 * r + c + 1, styleIndex: 1 })),
        ),
        stylesXml:
          '<cellXfs count="2"><xf/><xf fillId="0"/></cellXfs><dxfs count="1"><dxf><fill>' +
          '<patternFill><bgColor rgb="FFFF0000"/></patternFill></fill></dxf></dxfs>',
        conditionalFormattingXml:
          `<conditionalFormatting sqref="${sqref}"><cfRule type="expression" dxfId="0"` +
          ` priority="1"><formula>${formula}</formula></cfRule></conditionalFormatting>`,
      }),
    ),
  ).body.flatMap((el) =>
    el.kind === 'table'
      ? el.table.rows.map((row) =>
          row.cells
            .map((cell) => (cell.properties.shading?.colorHex === 'FF0000' ? 'x' : '.'))
            .join(''),
        )
      : [],
  );

// §18.3.1.18 — which cell the formula of a rule over several areas is written
// for, as Excel's own files have it (conditional_fmt_origin.xlsx, tdf134769.xlsx).
describe('the formula of a rule over several areas', () => {
  it('is written for the topmost of them, not for the one named first', () => {
    // Every cell asks its own number: 5 to 8 stand in the second row, 9 on below.
    expect(marked('A3:D4 A1:D2', 'A1&gt;6')).toEqual(['....', '..xx', 'xxxx', 'xxxx']);
    expect(marked('A1:D2 A3:D4', 'A1&gt;6')).toEqual(['....', '..xx', 'xxxx', 'xxxx']);
  });

  it('is written for the top row and the left column of all, though no area has that cell', () => {
    // B3:C4 and D1:D2, the formula about B1: each cell its own number again.
    expect(marked('B3:C4 D1:D2', 'B1&gt;7')).toEqual(['....', '...x', '.xx.', '.xx.']);
  });
});
