// The title columns of a sheet (_xlnm.Print_Titles, §18.2.5) stand on every page
// to the right of the one they are on, before that page's own columns, which have
// the room left beside them. Neither printed nor reported before.

import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildXlsx } from './fixtures/build-xlsx';
import type { XlsxCellSpec } from './fixtures/build-xlsx';
import type { PageItem } from '@/layout/page-doc';
import { flowRenderOptions } from '@/core/converter/project';
import { FontRegistry } from '@/core/font';
import { parseTitleColumnRange } from '@/excel/defined-name-ref';
import { projectSheetDoc } from '@/excel/sheet-to-flow';
import { readXlsxToSheetDoc } from '@/excel/xlsx-reader';
import { layoutStyledDocument } from '@/layout/styled-layout';
import { tokenPlaces } from '@/layout/line-paint';

const FONTS = {
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Arimo-Regular.ttf')),
};
const STYLES =
  '<fonts count="1"><font><sz val="11"/><name val="Arial"/></font></fonts>' +
  '<fills count="1"><fill/></fills><borders count="1"><border/></borders>' +
  '<cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="1"><xf/></cellXfs>';

const letter = (column: number): string => String.fromCharCode(65 + column);
/** Four rows by twelve columns of some 74 points, six of them to the page: A1, B1 … */
const GRID = Array.from({ length: 4 }, (_, r) =>
  Array.from({ length: 12 }, (_cell, c) => `${letter(c)}${String(r + 1)}`),
);

interface Sheet {
  readonly rows?: ReadonlyArray<ReadonlyArray<string | XlsxCellSpec | null>>;
  readonly titles?: string;
  /** How wide column A is, in characters; the others are thirteen. */
  readonly first?: number;
  readonly sheet?: object;
  readonly shapes?: string;
}

function pagesOf({
  rows = GRID,
  titles,
  first = 13,
  sheet = {},
  shapes,
}: Sheet): Array<Array<PageItem>> {
  const flow = projectSheetDoc(
    readXlsxToSheetDoc(
      buildXlsx({
        sheets: [
          {
            name: 'S',
            rows: rows.map((row) => [...row]),
            columns: [
              { min: 1, max: 1, widthChars: first },
              { min: 2, max: 40, widthChars: 13 },
            ],
            ...sheet,
          },
        ],
        stylesXml: STYLES,
        ...(titles
          ? { definedNames: [{ name: '_xlnm.Print_Titles', localSheetId: 0, value: titles }] }
          : {}),
        ...(shapes ? { sheetShape: { rawAnchorXml: shapes } } : {}),
      }),
    ),
    { textRooms: true },
  );
  const laid = layoutStyledDocument(flow.body, {
    ...flowRenderOptions(flow),
    registry: FontRegistry.fromBytes(FONTS),
  });
  return laid.pages.map(({ commands }) => [...commands]);
}

/** The words of a page's first line, from the left, with where they begin. */
function lineOf(page: ReadonlyArray<PageItem>, line = 0): Array<{ text: string; x: number }> {
  const words = page.flatMap((item) => {
    if (item.type !== 'line') return [];
    const places = tokenPlaces(item.line);
    return item.line.tokens.flatMap((t, i) =>
      t.kind === 'text' && t.text.trim() !== ''
        ? [{ text: t.text, x: item.originX + places[i]!, y: Math.round(item.baselineY) }]
        : [],
    );
  });
  const heights = [...new Set(words.map(({ y }) => y))].sort((a, b) => a - b);
  return words.filter(({ y }) => y === heights[line]).sort((a, b) => a.x - b.x);
}
const says = (page: ReadonlyArray<PageItem>, line = 0): string =>
  lineOf(page, line)
    .map(({ text }) => text)
    .join(' ');

describe('the title columns of a sheet', () => {
  it('are read beside title rows, in either order', () => {
    expect(parseTitleColumnRange('S!$A:$B,S!$1:$2')).toEqual({ startColumn: 0, endColumn: 1 });
    expect(parseTitleColumnRange("'My, own'!$2:$3,'My, own'!$C:$C")).toEqual({
      startColumn: 2,
      endColumn: 2,
    });
    expect(parseTitleColumnRange('S!$1:$2')).toBeUndefined();
    expect(parseTitleColumnRange('S!$A$1:$B$2')).toBeUndefined();
  });

  it('stand before the columns of every later page, which has fewer for it', () => {
    expect(pagesOf({}).map((page) => says(page))).toEqual([
      'A1 B1 C1 D1 E1 F1',
      'G1 H1 I1 J1 K1 L1',
    ]);
    const pages = pagesOf({ titles: 'S!$A:$B' });
    expect(pages.map((page) => says(page))).toEqual([
      'A1 B1 C1 D1 E1 F1',
      'A1 B1 G1 H1 I1 J1',
      'A1 B1 K1 L1',
    ]);
    const places = (page: ReadonlyArray<PageItem>): Array<number> =>
      lineOf(page).map(({ x }) => Math.round(x));
    expect(places(pages[1]!)).toEqual(places(pages[0]!));
  });

  it('stand under the title rows, which each page repeats too', () => {
    const rows = Array.from({ length: 70 }, (_, r) =>
      Array.from({ length: 8 }, (_cell, c) => `${letter(c)}${String(r + 1)}`),
    );
    const pages = pagesOf({ rows, titles: 'S!$A:$A,S!$1:$1' });
    expect(pages).toHaveLength(4);
    expect(pages.map((page) => says(page))).toEqual([
      'A1 B1 C1 D1 E1 F1',
      'A1 B1 C1 D1 E1 F1',
      'A1 G1 H1',
      'A1 G1 H1',
    ]);
    expect(says(pages[3]!, 1)).toBe(
      says(pages[1]!, 1)
        .replace(/ B.*/, '')
        .concat(says(pages[1]!, 1).replace(/^A(\d+) .*/, ' G$1 H$1')),
    );
  });

  it('are left out where a column has no room beside them', () => {
    const pages = pagesOf({ titles: 'S!$A:$A', first: 80 });
    expect(pages.map((page) => says(page))).toEqual(['A1', 'B1 C1 D1 E1 F1 G1', 'H1 I1 J1 K1 L1']);
  });

  it('have the letters printed over them where the sheet prints its headings', () => {
    const pages = pagesOf({ titles: 'S!$A:$A', sheet: { printOptions: { headings: true } } });
    expect(says(pages[1]!)).toMatch(/^A [F-H] /);
  });

  it('count when a sheet is fitted to its pages', () => {
    const pages = pagesOf({
      titles: 'S!$A:$C',
      sheet: { fitToPage: true, pageSetup: { fitToWidth: 2, fitToHeight: 1 } },
    });
    expect(pages).toHaveLength(2);
    expect(says(pages[1]!)).toMatch(/^A1 B1 C1 [H-J]1 .*L1$/);
  });

  it('have their part of a cell merged out of them', () => {
    const rows = [[{ value: 'one two three four five six seven eight' }], ...GRID];
    const pages = pagesOf({ rows, titles: 'S!$A:$A', sheet: { mergeRefs: ['A1:D1'] } });
    expect(says(pages[0]!)).toBe('one two three four five six seven eight');
    expect(says(pages[1]!)).toMatch(/^one two three( four)?$/);
  });

  it('show what lies over them on every page', () => {
    const box =
      '<xdr:oneCellAnchor><xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row>' +
      '<xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:ext cx="2540000" cy="254000"/>' +
      '<xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="2" name="Box"/><xdr:cNvSpPr/></xdr:nvSpPr>' +
      '<xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="2540000" cy="254000"/></a:xfrm>' +
      '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>' +
      '<a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></xdr:spPr></xdr:sp><xdr:clientData/></xdr:oneCellAnchor>';
    const pages = pagesOf({ titles: 'S!$A:$A', shapes: box });
    // 200 points wide over A to C: on the later pages as much of it as A shows.
    const seen = pages.map((page) =>
      page.flatMap((item) => (item.window ? [Math.round(item.window.width)] : [])),
    );
    expect(seen[0]![0]).toBeGreaterThan(400);
    expect(seen.slice(1)).toEqual([[seen[1]![0]!], [seen[1]![0]!]]);
    expect(seen[1]![0]).toBeLessThan(80);
  });

  it('stand in all of their rows, whatever the page has beside them', () => {
    // As Excel prints them (our probe mrg1): the later pages have one row of their own.
    const rows = [GRID[0]!, ['A2', 'B2'], [null, 'B3'], [], ['A5'], []];
    const pages = pagesOf({ rows, titles: 'S!$A:$B' });
    expect(pages.map((page) => [0, 1, 2, 3].map((line) => says(page, line)))).toEqual([
      ['A1 B1 C1 D1 E1 F1', 'A2 B2', 'B3', 'A5'],
      ['A1 B1 G1 H1 I1 J1', 'A2 B2', 'B3', 'A5'],
      ['A1 B1 K1 L1', 'A2 B2', 'B3', 'A5'],
    ]);
  });

  it('do so beside words that run on over the page, and hold no page themselves', () => {
    const words = (count: number): string =>
      Array.from({ length: count }, (_, i) => `w${String(i + 1)}`).join(' ');
    const linesOf = (rows: ReadonlyArray<ReadonlyArray<string | null>>): Array<number> =>
      pagesOf({ rows, titles: 'S!$A:$A' }).map(
        (page) => new Set(page.flatMap((i) => (i.type === 'line' ? [i.baselineY] : []))).size,
      );
    // Those of the last row run out of the titles, but no further than the first page.
    const under = [['b'], ['c'], [words(19)]];
    const running = linesOf([['a', null, null, null, words(36)], ...under]);
    expect(running.length).toBeGreaterThan(1);
    expect(new Set(running)).toEqual(new Set([4]));
    expect(linesOf([['a'], ...under])).toEqual([4]);
  });

  it('stand at the right on a sheet that reads from the right', () => {
    const pages = pagesOf({ titles: 'S!$A:$A', sheet: { rightToLeft: true } });
    expect(says(pages[1]!)).toMatch(/ G1 A1$/);
  });
});
