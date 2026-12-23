// Words that run on past all a sheet holds make as many pages as they need, and
// no more: 39 words in E3 take four pages in Excel for Mac (probe run2,
// 2026-12-23). The projection has only an estimate of their width; the layout,
// which measures them, takes away the columns, rows and pages they do not reach.

import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildXlsx } from './fixtures/build-xlsx';
import type { XlsxCellSpec, XlsxSheetSpec } from './fixtures/build-xlsx';
import type { TextLineItem } from '@/layout/page-doc';
import { flowRenderOptions } from '@/core/converter/project';
import { Ream } from '@/core/converter/ream';
import { FontRegistry } from '@/core/font';
import { projectSheetDoc } from '@/excel/sheet-to-flow';
import { readXlsxToSheetDoc } from '@/excel/xlsx-reader';
import { tokenPlaces } from '@/layout/line-paint';
import { layoutStyledDocument } from '@/layout/styled-layout';

const FONTS = {
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Arimo-Regular.ttf')),
};

const XF = { plain: 0, centre: 1, right: 2 };
const STYLES =
  '<fonts count="1"><font><sz val="11"/><name val="Arial"/></font></fonts>' +
  '<fills count="1"><fill/></fills><borders count="1"><border/></borders>' +
  '<cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="3"><xf/>' +
  '<xf applyAlignment="1"><alignment horizontal="center"/></xf>' +
  '<xf applyAlignment="1"><alignment horizontal="right"/></xf></cellXfs>';

/** `count` words, each of its own. */
const words = (count: number): string =>
  Array.from({ length: count }, (_, i) => `word${String(i + 1)}`).join(' ');

/** Five columns of 50 pt by some rows, `text` in the last cell of the second. */
function book(
  text: string,
  {
    style = XF.plain,
    count = 4,
    ...more
  }: Partial<XlsxSheetSpec> & {
    style?: number;
    count?: number;
  } = {},
  names: Record<string, string> = {},
): Uint8Array {
  const rows = Array.from({ length: count }, (_row, r) =>
    Array.from({ length: 5 }, (_cell, c): XlsxCellSpec => {
      if (r === 1 && c === 4) return { value: text, styleIndex: style };
      return { value: c === 0 ? `r${String(r + 1)}` : null };
    }),
  );
  return buildXlsx({
    sheets: [{ name: 'S', rows, columns: [{ min: 1, max: 5, widthChars: 8 }], ...more }],
    stylesXml: STYLES,
    definedNames: Object.entries(names).map(([name, value]) => ({ name, localSheetId: 0, value })),
  });
}

interface Page {
  readonly says: string;
  /** Where its words begin and end. */
  readonly from: number;
  readonly to: number;
  /** How many of its words end past the clip they are drawn under. */
  readonly cut: number;
}

function pagesOf(bytes: Uint8Array): Array<Page> {
  const flow = projectSheetDoc(readXlsxToSheetDoc(bytes), { textRooms: true });
  const laid = layoutStyledDocument(flow.body, {
    ...flowRenderOptions(flow),
    registry: FontRegistry.fromBytes(FONTS),
  });
  return laid.pages.map(({ commands }) => {
    const lines = commands.filter((c): c is TextLineItem => c.type === 'line');
    const shown = lines.flatMap((item) => {
      const places = tokenPlaces(item.line);
      return item.line.tokens.flatMap((t, i) =>
        t.kind === 'text' && t.text.trim() !== ''
          ? [{ text: t.text, x: item.originX + places[i]!, width: t.widthPt, clip: item.clip }]
          : [],
      );
    });
    return {
      says: shown.map((w) => w.text).join(' '),
      from: Math.min(...shown.map((w) => w.x)),
      to: Math.max(...shown.map((w) => w.x + w.width)),
      cut: shown.filter((w) => w.clip && w.x + w.width > w.clip.x + w.clip.width + 0.1).length,
    };
  });
}

/** The pages' words one after the other, one that stands on two of them once. */
const saidOver = (pages: ReadonlyArray<Page>): string => {
  const all = pages.flatMap(({ says }) => says.split(' '));
  return all.filter((word, i) => word !== all[i - 1]).join(' ');
};

describe("a text that runs on past the sheet's last column", () => {
  it('goes on over as many pages as it needs', () => {
    const [first, ...others] = pagesOf(book(words(39)));
    expect(others).toHaveLength(3);
    expect(first?.says).toMatch(/^r1 r2 word1 .* r3 r4$/);
    const text = [{ ...first!, says: first!.says.replace(/r\d ?/g, '').trim() }, ...others];
    expect(saidOver(text)).toBe(words(39));
  });

  it('makes no page its words do not reach', () => {
    // Narrower than they are thought to be: two pages by the estimate.
    const text = 'little ill will still tell '.repeat(3).trim();
    expect(pagesOf(book(text)).map((p) => p.says)).toEqual([`r1 r2 ${text} r3 r4`]);
  });

  it('is not cut where its words are wider than they are thought to be', () => {
    // A `W` of Arial is a twentieth wider than the one the estimate goes by.
    const text = Array.from({ length: 6 }, () => 'WWWW').join(' ');
    const columns = [
      { min: 1, max: 5, widthChars: 8 },
      { min: 6, max: 200, widthChars: 1 },
    ];
    const [page, ...others] = pagesOf(book(text, { columns }));
    expect(others).toHaveLength(0);
    expect(page?.says).toBe(`r1 r2 ${text} r3 r4`);
    expect(page?.cut).toBe(0);
  });

  it('goes on over the pages of its own row alone', () => {
    const pages = pagesOf(book(words(20), { count: 120 }));
    const across = pages.filter((p) => p.says.includes('word'));
    // The rows take three pages down, the words one more across.
    expect(across).toHaveLength(2);
    expect(pages).toHaveLength(4);
  });

  it('goes on to the right alone where it is centred, and to the left in a sheet read from there', () => {
    const centred = pagesOf(book(words(24), { style: XF.centre }));
    expect(centred).toHaveLength(2);
    expect(saidOver(centred.slice(1))).toMatch(/word24$/);
    const mirrored = pagesOf(book(words(24), { rightToLeft: true, style: XF.right }));
    expect(mirrored).toHaveLength(3);
    expect(mirrored[1]!.says).not.toBe('');
    expect(mirrored[2]!.says).not.toBe('');
  });

  it('stands in the middle of the page with what it reaches', () => {
    const [page] = pagesOf(
      book('a short text that runs on', { printOptions: { horizontalCentered: true } }),
    );
    const [plain] = pagesOf(book('a short text that runs on'));
    const shift = page!.from - plain!.from;
    // Letter less its margins is 504 pt wide, the sheet five columns and those it runs on to.
    expect(shift).toBeGreaterThan(50);
    expect(shift).toBeLessThan((504 - 250) / 2);
  });

  it('stays in a print area, and on one page of a sheet fitted to it', () => {
    const area = pagesOf(book(words(39), {}, { '_xlnm.Print_Area': 'S!$A$1:$E$4' }));
    expect(area).toHaveLength(1);
    const fitted = pagesOf(book(words(39), { fitToPage: true }));
    expect(fitted).toHaveLength(1);
  });

  it('is in no output but the PDF', async () => {
    const says = (bytes: Uint8Array): string => new TextDecoder().decode(bytes);
    const doc = Ream.parse(book(words(39)));
    expect(says(await doc.convert('html', { fonts: FONTS })).match(/<table/g)).toHaveLength(1);
    expect(says(await doc.convert('md', { fonts: FONTS }))).toContain('word39');
  });
});
