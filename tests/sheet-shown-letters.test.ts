// Of a text that does not wrap Excel shows and prints the first 1024 letters: of
// 1025 the last is missing, of 6000 everything after them (Excel for Mac, our
// probe lng1). cell-value.xlsx ran over 26 pages with 32767 letters in one cell.

import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildXlsx } from './fixtures/build-xlsx';
import type { XlsxCellSpec } from './fixtures/build-xlsx';
import type { Loss } from '@/core/ir';
import { Ream } from '@/core/converter/ream';
import { flowRenderOptions } from '@/core/converter/project';
import { FontRegistry } from '@/core/font';
import { projectSheetDoc } from '@/excel/sheet-to-flow';
import { readXlsxToSheetDoc } from '@/excel/xlsx-reader';
import { layoutStyledDocument } from '@/layout/styled-layout';

const FONTS = {
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Arimo-Regular.ttf')),
};
const STYLES =
  '<fonts count="1"><font><sz val="11"/><name val="Arial"/></font></fonts>' +
  '<fills count="1"><fill/></fills><borders count="1"><border/></borders>' +
  '<cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="2"><xf/>' +
  '<xf applyAlignment="1"><alignment wrapText="1"/></xf></cellXfs>';
const WRAPS = 1;

const letters = (count: number): string => 'abcdefghi '.repeat(count / 10 + 1).slice(0, count);

const bookOf = (
  cells: ReadonlyArray<string | XlsxCellSpec>,
  sharedStringsXml?: string,
): Uint8Array =>
  buildXlsx({
    sheets: [{ name: 'S', rows: cells.map((cell) => [cell]) }],
    stylesXml: STYLES,
    ...(sharedStringsXml ? { sharedStringsXml } : {}),
  });

/** The words of a sheet's cells as its pages hold them, and what is said of the rest. */
function shown(book: Uint8Array): { texts: Array<string>; losses: Array<Loss> } {
  const losses: Array<Loss> = [];
  const flow = projectSheetDoc(readXlsxToSheetDoc(book), { textRooms: true, losses });
  // The first strip of the sheet: the others hold the cells that go on in them.
  const strip = flow.body.find((el) => el.kind === 'table');
  const texts = strip!.table.rows.flatMap(({ cells }) =>
    cells.flatMap(({ content }) =>
      content.flatMap((c) =>
        c.kind === 'paragraph' ? [c.paragraph.runs.map((run) => run.text).join('')] : [],
      ),
    ),
  );
  return { texts, losses };
}

describe('a text on one line longer than 1024 letters', () => {
  it('ends with the 1024th on a page, and the rest is a loss told once a sheet', () => {
    const { texts, losses } = shown(bookOf([1000, 1024, 1025, 2500].map(letters)));
    expect(texts.map((text) => text.length)).toEqual([1000, 1024, 1024, 1024]);
    expect(texts[3]).toBe(letters(1024));
    expect(losses.map((loss) => [loss.severity, loss.detail])).toEqual([
      [
        'dropped',
        'of the text of 2 cell(s) that does not wrap the first 1024 letters are shown, as Excel shows them',
      ],
    ]);
  });

  it('goes on where it wraps', () => {
    const { texts, losses } = shown(bookOf([{ value: letters(2500), styleIndex: WRAPS }]));
    expect(texts[0]).toHaveLength(2500);
    expect(losses).toEqual([]);
  });

  it('is counted over all of its runs, and keeps no half of a letter', () => {
    const rich =
      `<si><r><t xml:space="preserve">${letters(1000)}</t></r><r><rPr><b/></rPr><t>${letters(23)}😀</t></r>` +
      '<r><t>gone</t></r></si>';
    const { texts } = shown(bookOf(['x'], rich));
    expect(texts).toEqual([letters(1000) + letters(23)]);
  });

  it('takes no page for the letters that are not shown', () => {
    const pagesOf = (count: number): number => {
      const flow = projectSheetDoc(readXlsxToSheetDoc(bookOf([letters(count)])), {
        textRooms: true,
      });
      return layoutStyledDocument(flow.body, {
        ...flowRenderOptions(flow),
        registry: FontRegistry.fromBytes(FONTS),
      }).pages.length;
    };
    expect(pagesOf(6000)).toBe(pagesOf(1024));
  });

  it('is whole in what is no page', async () => {
    const markdown = await Ream.parse(bookOf([letters(2500)])).convert('md');
    expect(new TextDecoder().decode(markdown)).toContain(letters(2500).trim());
    const html = await Ream.parse(bookOf([letters(2500)])).convert('html');
    expect(new TextDecoder().decode(html)).toContain(letters(2500).trim());
  });
});
