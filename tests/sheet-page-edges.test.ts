// A sheet over several pages: which of them draws the rule between two rows, and
// how high a row grows with its text. Measured in Excel for Mac, our probe hgt1.

import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildXlsx } from './fixtures/build-xlsx';
import type { XlsxCellSpec } from './fixtures/build-xlsx';
import type { BorderItem } from '@/layout/page-doc';
import { flowRenderOptions } from '@/core/converter/project';
import { Ream } from '@/core/converter/ream';
import { FontRegistry } from '@/core/font';
import { layoutStyledDocument } from '@/layout/styled-layout';

const FONTS = { regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Arimo-Regular.ttf')) };

const side = (name: string): string => `<${name} style="thin"/>`;
const [PLAIN, TOP, FOOT] = [0, 1, 2];
const STYLES =
  '<fonts count="1"><font><sz val="11"/><name val="Arial"/></font></fonts>' +
  '<fills count="1"><fill/></fills>' +
  `<borders count="3"><border/><border>${side('top')}</border><border>${side('bottom')}</border></borders>` +
  '<cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="3"><xf/>' +
  '<xf borderId="1" applyBorder="1"/><xf borderId="2" applyBorder="1"/></cellXfs>';

/** Each page's rules across, by the row they stand on and the columns they run over. */
function rulesAcross(sheet: object, profile: 'word' | 'libreoffice' = 'word') {
  const { flow } = Ream.parse(
    buildXlsx({
      sheets: [
        {
          name: 'S',
          columns: [{ min: 1, max: 4, widthChars: 13 }],
          rowHeights: Array.from({ length: 6 }, (_, row) => ({ row, heightPt: 30 })),
          ...sheet,
        },
      ],
      ...(sheet),
      stylesXml: STYLES,
    }),
  );
  const { pages } = layoutStyledDocument(flow.body, {
    ...flowRenderOptions(flow),
    registry: FontRegistry.fromBytes(FONTS),
    layoutProfile: profile,
  });
  const colPt = flow.body.find((el) => el.kind === 'table')!.table.grid[0]!;
  const { left, top } = flow.section!.margins!;
  return pages.map((page) =>
    page.commands
      .filter((c): c is BorderItem => c.type === 'border')
      .filter((c) => c.side === 'top' || c.side === 'bottom')
      .map((c) => {
        const row = (c.y - top) / 30 + (c.side === 'bottom' ? 1 : 0);
        const from = (c.x - left) / colPt + 1;
        return [Math.round(row), Math.round(from), Math.round(from + c.width / colPt - 1)].join(
          ' ',
        );
      })
      .sort(),
  );
}

const rows = (...styles: ReadonlyArray<ReadonlyArray<number>>) =>
  styles.map((row) => row.map((styleIndex): XlsxCellSpec => ({ value: 'x', styleIndex })));

describe('the rule between two rows a page break parts', () => {
  const COLUMNS = [PLAIN, TOP, FOOT];

  it('stands on the page of the cell that states it, and on no other', () => {
    const sheet = { rows: rows(COLUMNS, COLUMNS, COLUMNS, COLUMNS), rowBreaks: [2] };
    for (const profile of ['word', 'libreoffice'] as const) {
      expect(rulesAcross(sheet, profile)).toEqual([
        ['0 2 2', '1 2 2', '1 3 3', '2 3 3'],
        ['0 2 2', '1 2 2', '1 3 3', '2 3 3'],
      ]);
    }
  });

  it('stands so over a merged cell, whose cells state each its own', () => {
    const sheet = {
      rows: rows([PLAIN, FOOT, FOOT], [TOP, PLAIN, PLAIN]),
      mergeRefs: ['A2:C2'],
      rowBreaks: [1],
    };
    expect(rulesAcross(sheet)).toEqual([['1 2 2', '1 3 3'], ['0 1 1']]);
    expect(rulesAcross({ ...sheet, rowBreaks: [] })).toEqual([['1 1 3']]);
  });

  it('is on both pages where the sheet prints its grid', () => {
    const sheet = {
      rows: rows([PLAIN], [PLAIN]),
      rowBreaks: [1],
      printOptions: { gridLines: true },
    };
    expect(rulesAcross(sheet)).toEqual([
      ['0 1 1', '1 1 1'],
      ['0 1 1', '1 1 1'],
    ]);
  });

  it('is not under the titles repeated there, unless they end in one', () => {
    const titled = (title: number) =>
      rulesAcross({
        rows: rows([title], [FOOT], [PLAIN]),
        rowBreaks: [2],
        definedNames: [{ name: '_xlnm.Print_Titles', localSheetId: 0, value: 'S!$1:$1' }],
      });
    expect(titled(PLAIN)).toEqual([['2 1 1'], []]);
    expect(titled(FOOT)).toEqual([['1 1 1', '2 1 1'], ['1 1 1']]);
  });
});
