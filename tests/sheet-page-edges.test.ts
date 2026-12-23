// A sheet over several pages: which of them draws the rule between two rows, and
// how high a row grows with its text. Measured in Excel for Mac, our probe hgt1.

import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildXlsx } from './fixtures/build-xlsx';
import type { XlsxBuilderOptions, XlsxCellSpec, XlsxSheetSpec } from './fixtures/build-xlsx';
import type { BorderItem, TextLineItem } from '@/layout/page-doc';
import { flowRenderOptions } from '@/core/converter/project';
import { Ream } from '@/core/converter/ream';
import { FontRegistry } from '@/core/font';
import { layoutStyledDocument } from '@/layout/styled-layout';

const FONTS = { regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Arimo-Regular.ttf')) };

const side = (name: string): string => `<${name} style="thin"/>`;
const [PLAIN, TOP, FOOT, WRAPS] = [0, 1, 2, 3];
const STYLES =
  '<fonts count="1"><font><sz val="11"/><name val="Arial"/></font></fonts>' +
  '<fills count="1"><fill/></fills>' +
  `<borders count="3"><border/><border>${side('top')}</border><border>${side('bottom')}</border></borders>` +
  '<cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="4"><xf/>' +
  '<xf borderId="1" applyBorder="1"/><xf borderId="2" applyBorder="1"/>' +
  '<xf applyAlignment="1"><alignment wrapText="1"/></xf></cellXfs>';

/** Each page's rules across, by the row they stand on and the columns they run over. */
function rulesAcross(
  sheet: Omit<XlsxSheetSpec, 'name'> & XlsxBuilderOptions,
  profile: 'word' | 'libreoffice' = 'word',
) {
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
      ...sheet,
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

/** The tops of a sheet's words and how far apart, by the first letters of each line. */
function linesOf(sheet: object, profile: 'word' | 'libreoffice' = 'word') {
  const { flow } = Ream.parse(buildXlsx({ stylesXml: STYLES, ...sheet }));
  const { pages } = layoutStyledDocument(flow.body, {
    ...flowRenderOptions(flow),
    registry: FontRegistry.fromBytes(FONTS),
    layoutProfile: profile,
  });
  return pages.map((page) =>
    page.commands
      .filter((c): c is TextLineItem => c.type === 'line')
      .map((c) => ({
        y: c.baselineY,
        unseen: c.unseen === true,
        text: c.line.tokens.map((t) => (t.kind === 'text' ? t.text : '')).join(''),
      })),
  );
}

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

describe('a row that grows with its text', () => {
  const TALLEST_PT = 409.5;
  const text = Array.from({ length: 70 }, (_, i) => `n${i + 1}`).join('\n');
  const book = (more: object = {}) => ({
    rows: [[{ value: text, styleIndex: WRAPS }], [{ value: 'after', styleIndex: PLAIN }]],
    ...more,
  });
  /** How far under the first line of the text the row after it has its own. */
  const reach = (pages: ReturnType<typeof linesOf>): number => {
    const [page] = pages;
    return page!.find((l) => l.text === 'after')!.y - page!.find((l) => l.text === 'n1')!.y;
  };

  it('ends at 409.5 points, and what has no room is not seen', () => {
    const pages = linesOf(book());
    expect(pages).toHaveLength(1);
    expect(reach(pages)).toBeGreaterThan(TALLEST_PT - 1);
    expect(reach(pages)).toBeLessThan(TALLEST_PT + 4);
    const [page] = pages;
    const seen = page!.filter((l) => !l.unseen && l.text !== 'after');
    expect(seen[0]!.text).toBe('n1');
    expect(seen.length).toBeGreaterThan(30);
    expect(seen.length).toBeLessThan(34);
    expect(page!.find((l) => l.unseen)!.text).toContain('n70');
  });

  it('ends there at the scale the sheet is printed at', () => {
    const half = reach(linesOf(book({ pageSetup: { scale: 50 } })));
    expect(half).toBeGreaterThan(TALLEST_PT / 2 - 1);
    expect(half).toBeLessThan(TALLEST_PT / 2 + 3);
  });

  it('is as high as its text under the profile of LibreOffice', () => {
    const pages = linesOf(book(), 'libreoffice');
    expect(pages.length).toBeGreaterThan(1);
    expect(pages.flat().some((l) => l.unseen)).toBe(false);
  });
});
