// A merged range is one box, and each of its cells states the part of the
// outline it stands on: the right side is the last cell's of every row, not the
// first's, which most files leave without one (style-alternate-content.xlsx).

import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildXlsx } from './fixtures/build-xlsx';
import type { XlsxCellSpec } from './fixtures/build-xlsx';
import type { BorderItem } from '@/layout/page-doc';
import { flowRenderOptions } from '@/core/converter/project';
import { Ream } from '@/core/converter/ream';
import { FontRegistry } from '@/core/font';
import { layoutStyledDocument } from '@/layout/styled-layout';

const FONTS = {
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Arimo-Regular.ttf')),
};
const [RED, BLUE, GREEN, BLACK] = ['FF0000', '0000FF', '00AA00', '000000'];
const side = (name: string, hex: string): string =>
  `<${name} style="thin"><color rgb="FF${hex}"/></${name}>`;
const [left, right, top, bottom] = [
  side('left', RED),
  side('right', BLUE),
  side('top', GREEN),
  side('bottom', BLACK),
];
// The outline of a range on its corners: 1 to 4 from the upper left on, row by
// row; 5 a whole box of its own; 6 and 7 the ends of a range one row high.
const BORDERS = [
  '',
  left + top,
  right + top,
  left + bottom,
  right + bottom,
  left + side('right', RED) + top + bottom,
  left + top + bottom,
  right + top + bottom,
];
const STYLES =
  '<fonts count="1"><font><sz val="11"/><name val="Arial"/></font></fonts>' +
  '<fills count="1"><fill/></fills>' +
  `<borders count="8">${BORDERS.map((b) => `<border>${b}</border>`).join('')}</borders>` +
  '<cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="8">' +
  `${BORDERS.map((_, i) => `<xf borderId="${i}" applyBorder="1"/>`).join('')}</cellXfs>`;

/** The rules of a sheet of rows of 30 points: each one's side, colour and weight. */
function rulesOf(
  styles: ReadonlyArray<ReadonlyArray<number>>,
  merge: string,
  sheet: object = {},
): Array<string> {
  const rows = styles.map((row) =>
    row.map((styleIndex, c): XlsxCellSpec => ({ value: c === 0 ? 'x' : null, styleIndex })),
  );
  const { flow } = Ream.parse(
    buildXlsx({
      sheets: [
        {
          name: 'S',
          rows,
          columns: [{ min: 1, max: 4, widthChars: 13 }],
          rowHeights: rows.map((_, i) => ({ row: i + 1, heightPt: 30 })),
          mergeRefs: [merge],
          ...sheet,
        },
      ],
      stylesXml: STYLES,
    }),
  );
  const { pages } = layoutStyledDocument(flow.body, {
    ...flowRenderOptions(flow),
    registry: FontRegistry.fromBytes(FONTS),
  });
  const rules = pages[0]!.commands.filter((c): c is BorderItem => c.type === 'border');
  return rules
    .map((rule) => `${rule.side} ${rule.borderColorHex} ${rule.borderSizePt.toFixed(2)}`)
    .sort();
}

/** The whole outline of a range so many rows high, its sides told row by row. */
const outline = (weight: number, rows: number): Array<string> => {
  const size = weight.toFixed(2);
  const down = Array.from({ length: rows }, () => [`left ${RED} ${size}`, `right ${BLUE} ${size}`]);
  return [`bottom ${BLACK} ${size}`, `top ${GREEN} ${size}`, ...down.flat()].sort();
};

describe('the outline of a merged range', () => {
  it('has the right side its last cell states', () => {
    expect(rulesOf([[6, 0, 7]], 'A1:C1')).toEqual(outline(0.75, 1));
  });
  it('has it down all of its rows', () => {
    expect(
      rulesOf(
        [
          [1, 0, 2],
          [3, 0, 4],
        ],
        'A1:C2',
      ),
    ).toEqual(outline(0.75, 2));
  });
  it('takes the last cell’s right side before the first cell’s', () => {
    expect(rulesOf([[5, 0, 7]], 'A1:C1')).toEqual(outline(0.75, 1));
  });
  it('keeps the first cell’s where the last states none', () => {
    expect(rulesOf([[5, 0, 0]], 'A1:C1')).toContain(`right ${RED} 0.75`);
  });
  it('is as thin in its lower rows as in its first where the sheet is printed smaller', () => {
    expect(
      rulesOf(
        [
          [1, 0, 2],
          [3, 0, 4],
        ],
        'A1:C2',
        { pageSetup: { scale: 50 } },
      ),
    ).toEqual(outline(0.375, 2));
  });
});
