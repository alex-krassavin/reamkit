// The rule two cells of a sheet share, each stating its own: of two that weigh the
// same Excel prints the earlier cell's, the left one's right and the upper one's
// bottom (our probe trC). A merged cell keeps its own. Ours was the later cell's.

import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildXlsx } from './fixtures/build-xlsx';
import type { XlsxCellSpec } from './fixtures/build-xlsx';
import type { BorderItem } from '@/layout/page-doc';
import type { StyledRenderOptions } from '@/layout/styled-layout';
import { flowRenderOptions } from '@/core/converter/project';
import { FontRegistry } from '@/core/font';
import { projectSheetDoc } from '@/excel/sheet-to-flow';
import { readXlsxToSheetDoc } from '@/excel/xlsx-reader';
import { layoutStyledDocument } from '@/layout/styled-layout';

const FONTS = {
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Arimo-Regular.ttf')),
};
const [RED, BLUE, GREEN, BLACK] = ['FF0000', '0000FF', '00AA00', '000000'];
const side = (name: string, style: string, hex: string): string =>
  `<${name} style="${style}"><color rgb="FF${hex}"/></${name}>`;
const box = (style: string): string =>
  `<border>${side('left', style, RED)}${side('right', style, BLUE)}` +
  `${side('top', style, GREEN)}${side('bottom', style, BLACK)}</border>`;
// 1 a thin box, 2 a thick one, 3 a thin one whose text leans.
const STYLES =
  '<fonts count="1"><font><sz val="11"/><name val="Arial"/></font></fonts>' +
  '<fills count="1"><fill/></fills>' +
  `<borders count="3"><border/>${box('thin')}${box('thick')}</borders>` +
  '<cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="4"><xf/>' +
  '<xf borderId="1" applyBorder="1"/><xf borderId="2" applyBorder="1"/>' +
  '<xf borderId="1" applyBorder="1" applyAlignment="1"><alignment textRotation="45"/></xf></cellXfs>';

const TITLES = {
  definedNames: [{ name: '_xlnm.Print_Titles', localSheetId: 0, value: 'S!$1:$1' }],
};

const cell = (styleIndex: number): XlsxCellSpec => ({ value: 'x', styleIndex });

/** The rules of a sheet of columns some 74 points wide and rows of 30, page by page. */
function rulesOf(
  styles: ReadonlyArray<ReadonlyArray<number>>,
  sheet: object = {},
  options: Partial<StyledRenderOptions> = {},
  book: object = {},
): Array<ReadonlyArray<BorderItem>> {
  const flow = projectSheetDoc(
    readXlsxToSheetDoc(
      buildXlsx({
        sheets: [
          {
            name: 'S',
            rows: styles.map((row) => row.map(cell)),
            columns: [{ min: 1, max: 4, widthChars: 13 }],
            rowHeights: styles.map((_, i) => ({ row: i + 1, heightPt: 30 })),
            ...sheet,
          },
        ],
        stylesXml: STYLES,
        ...book,
      }),
    ),
    { textRooms: true },
  );
  return layoutStyledDocument(flow.body, {
    ...flowRenderOptions(flow),
    registry: FontRegistry.fromBytes(FONTS),
    ...options,
  }).pages.map(({ commands }) => commands.filter((c): c is BorderItem => c.type === 'border'));
}

/** The colours of the upright rules from the left, or of the level ones of a column from the top. */
const upright = (rules: ReadonlyArray<BorderItem>): Array<string | undefined> =>
  rules
    .filter((r) => r.side === 'left' || r.side === 'right')
    .map((r) => ({ x: r.side === 'left' ? r.x : r.x + r.width, hex: r.borderColorHex }))
    .sort((a, b) => a.x - b.x)
    .map(({ hex }) => hex);
const level = (rules: ReadonlyArray<BorderItem>): Array<string | undefined> => {
  const flat = rules
    .filter((r) => r.side === 'top' || r.side === 'bottom')
    .map((r) => ({ ...r, at: r.side === 'top' ? r.y : r.y + r.height }));
  const first = Math.min(...flat.map((r) => r.x));
  return flat
    .filter((r) => r.x < first + 1)
    .sort((a, b) => a.at - b.at)
    .map((r) => r.borderColorHex);
};

describe('the rule two cells of a sheet share', () => {
  it('is the left cell’s where both weigh the same', () => {
    expect(upright(rulesOf([[1, 1, 1]])[0]!)).toEqual([RED, BLUE, BLUE, BLUE]);
  });

  it('is the upper cell’s where both weigh the same', () => {
    expect(level(rulesOf([[1], [1], [1]])[0]!)).toEqual([GREEN, BLACK, BLACK, BLACK]);
  });

  it('is the heavier one, whichever cell’s it is', () => {
    expect(upright(rulesOf([[1, 2]])[0]!)).toEqual([RED, RED, BLUE]);
    expect(upright(rulesOf([[2, 1]])[0]!)).toEqual([RED, BLUE, BLUE]);
    expect(level(rulesOf([[1], [2]])[0]!)).toEqual([GREEN, GREEN, BLACK]);
  });

  it('is a merged cell’s own', () => {
    const rules = rulesOf(
      [
        [1, 1],
        [1, 1],
      ],
      { mergeRefs: ['A2:B2'] },
    )[0]!;
    expect(level(rules)).toEqual([GREEN, GREEN, BLACK]);
  });

  it('is the one a cell states, before a table style’s of the same weight', () => {
    // Medium 2 rules each row above and below in the first accent.
    const tables = [{ ref: 'A1:A3', columns: ['x'], styleName: 'TableStyleMedium2' }];
    const rules = rulesOf([[0], [0], [1]], {}, {}, { tables })[0]!;
    expect(level(rules).slice(-2)).toEqual([GREEN, BLACK]);
  });

  it('is the last title row’s on a later page, as on the first', () => {
    const [, later] = rulesOf([[1], [1], [1]], { rowBreaks: [2] }, {}, TITLES);
    expect(level(later!)).toEqual([GREEN, BLACK, BLACK]);
  });

  it('is the upper cells’ where a leaned cell’s top comes over there', () => {
    const lines = (above: number): Array<string | undefined> => {
      const tops = rulesOf([
        [above, above, above],
        [3, 0, 0],
      ])[0]!.filter((r) => r.side === 'top');
      const second = Math.max(...tops.map((r) => r.y));
      return tops.filter((r) => r.y === second).map((r) => r.borderColorHex);
    };
    expect(new Set(lines(1))).toEqual(new Set([BLACK]));
    expect(lines(0)).toEqual([GREEN]);
  });

  it('is the later cell’s in LibreOffice', () => {
    const rules = rulesOf(
      [
        [1, 1],
        [1, 1],
      ],
      {},
      { layoutProfile: 'libreoffice' },
    )[0]!;
    expect(upright(rules).slice(2, 4)).toEqual([RED, RED]);
    expect(level(rules)).toEqual([GREEN, GREEN, BLACK]);
  });
});
