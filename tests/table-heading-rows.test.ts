// §17.4.49 `w:tblHeader` and the rows under it at a page's edge, as Word for
// Mac breaks them: our probes tra to trd (tall rows of one-line paragraphs, 46
// to the page, under headings of none to sixty lines) and tpb (page breaks
// stated in a cell), 22.12, in mode 15, 14 and none. Pieces cut to a full page
// came out too tall for the page under the heading, which then stood empty but
// for one line, or lost its heading.
import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import type { LayoutProfile } from '@/layout/styled-layout';
import { flowRenderOptions } from '@/core/converter/project';
import { Ream } from '@/core/converter/ream';
import { FontRegistry } from '@/core/font';
import { layoutStyledDocument } from '@/layout/styled-layout';

const FONTS = {
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
};

/** A paragraph of one 14pt line: 46 of them fill a Letter page's 648pt. */
const p = (text: string, pPr = '', linePt = 14): string =>
  `<w:p><w:pPr>${pPr}<w:spacing w:before="0" w:after="0" w:line="${String(linePt * 20)}" ` +
  `w:lineRule="exact"/></w:pPr><w:r><w:t>${text}</w:t></w:r></w:p>`;
const lines = (letter: string, count: number): string =>
  Array.from({ length: count }, (_, i) => p(letter + String(i))).join('');
const row = (content: string, trPr = ''): string =>
  `<w:tr><w:trPr>${trPr}</w:trPr><w:tc><w:tcPr><w:tcW w:w="6000" w:type="dxa"/></w:tcPr>${content}</w:tc></w:tr>`;
const table = (...rows: ReadonlyArray<string>): string =>
  '<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/></w:tblPr>' +
  `<w:tblGrid><w:gridCol w:w="6000"/></w:tblGrid>${rows.join('')}</w:tbl>`;
const HEAD = '<w:tblHeader/>';
const WHOLE = '<w:cantSplit/>';
const PAGE = '<w:pageBreakBefore/>';
/** What stands over a table that leaves it `room` lines of the page. */
const above = (room: number): string => p('s', '', (46 - room) * 14);

/**
 * Each page as `h3 b0-42 z`: the heading's lines there, the tall row's first
 * and last, the last row, and the paragraph `e` after the table.
 */
const pagesOf = (
  body: string,
  mode: 15 | 14 | 'none' = 15,
  layoutProfile: LayoutProfile = 'word',
): ReadonlyArray<string> => {
  const settingsXml =
    mode === 'none'
      ? ''
      : '<w:compat><w:compatSetting w:name="compatibilityMode" ' +
        `w:uri="http://schemas.microsoft.com/office/word" w:val="${String(mode)}"/></w:compat>`;
  const flow = Ream.parse(buildDocxFromBody(body + p('e'), { settingsXml })).flow;
  const laid = layoutStyledDocument(flow.body, {
    registry: FontRegistry.fromBytes(FONTS),
    ...flowRenderOptions(flow),
    layoutProfile,
  });
  return laid.pages.map((page) => {
    const texts = page.commands.flatMap((c) =>
      c.type === 'line'
        ? [c.line.tokens.map((t) => (t.kind === 'text' ? t.text : '')).join('')]
        : [],
    );
    const heading = texts.filter((t) => t.startsWith('h')).length;
    const tall = texts.filter((t) => t.startsWith('b')).map((t) => t.slice(1));
    return [
      heading > 0 ? `h${String(heading)}` : '',
      tall.length > 0 ? `b${tall[0]!}-${tall[tall.length - 1]!}` : '',
      ...texts.filter((t) => t === 'z' || t === 'e'),
    ]
      .filter((part) => part !== '')
      .join(' ');
  });
};
/** A table of a heading, a tall row and a last one, `room` lines left for it. */
const tall = (room: number, heading: number, count: number, trPr = ''): string =>
  above(room) + table(row(lines('h', heading), HEAD), row(lines('b', count), trPr), row(p('z')));

describe('a tall row under a repeated heading row (§17.4.49)', () => {
  it('leaves room for the heading on each page it goes on to', () => {
    for (const mode of [15, 14, 'none'] as const) {
      expect(pagesOf(tall(30, 3, 100), mode)).toEqual(['h3 b0-26', 'h3 b27-69', 'h3 b70-99 z e']);
      expect(pagesOf(tall(10, 1, 100), mode)).toEqual([
        'h1 b0-8',
        'h1 b9-53',
        'h1 b54-98',
        'h1 b99-99 z e',
      ]);
    }
    // Two lines to a page, where the heading leaves no more…
    expect(pagesOf(tall(45, 44, 5))).toEqual(['h44 b0-0', 'h44 b1-2', 'h44 b3-4', 'h44 z e']);
    // …and no heading where it leaves none.
    expect(pagesOf(tall(45, 46, 60))).toEqual(['', 'h46', 'b0-45', 'b46-59 z', 'e']);
  });

  it('takes no page for the line there was no room for', () => {
    // Less than a line left: the row goes on whole and is broken from there.
    expect(pagesOf(above(0) + table(row(lines('b', 60)), row(p('z'))))).toEqual([
      '',
      'b0-45',
      'b46-59 z e',
    ]);
    // Mode 14 leaves the heading at the foot, with no line under it.
    expect(pagesOf(tall(3, 3, 45), 14)).toEqual(['h3', 'h3 b0-42', 'h3 b43-44 z e']);
  });

  it('keeps the heading with the row after it, in mode 15 and by LibreOffice', () => {
    for (const profile of ['word', 'ream', 'libreoffice'] as const) {
      expect(pagesOf(tall(3, 3, 5), 15, profile), profile).toEqual(['', 'h3 b0-4 z e']);
    }
    expect(pagesOf(tall(3, 3, 5), 14)).toEqual(['h3', 'h3 b0-4 z e']);
    expect(pagesOf(tall(3, 3, 5), 'none')).toEqual(['h3', 'h3 b0-4 z e']);
    expect(pagesOf(tall(3, 3, 5), 14, 'libreoffice')).toEqual(['', 'h3 b0-4 z e']);
    // A row that may not break wants its whole height under it.
    expect(pagesOf(tall(10, 3, 40, WHOLE))).toEqual(['', 'h3 b0-39 z e']);
    // An ordinary first row stays where it is, and breaks.
    const plain = table(row(lines('h', 3)), row(lines('b', 5)), row(p('z')));
    expect(pagesOf(above(3) + plain)).toEqual(['h3', 'b0-4 z e']);
    expect(pagesOf(above(1) + plain)).toEqual(['h1', 'h2 b0-4 z e']);
  });

  it('never breaks a heading, of one row or several, but over a page', () => {
    const rows = Array.from({ length: 3 }, (_, i) => row(p(`h${String(i)}`), HEAD));
    const several = table(...rows, row(lines('b', 5)), row(p('z')));
    expect(pagesOf(above(2) + several)).toEqual(['', 'h3 b0-4 z e']);
    expect(pagesOf(above(2) + several, 14)).toEqual(['h2', 'h1 b0-4 z e']);
    // A table of nothing else goes on together too.
    expect(pagesOf(above(2) + table(...rows))).toEqual(['', 'h3 e']);
    expect(pagesOf(tall(1, 3, 5), 14)).toEqual(['', 'h3 b0-4 z e']);
    // Taller than a page, it starts a page of its own and is not repeated;
    // LibreOffice lets it break where it stands.
    expect(pagesOf(tall(10, 50, 60)).slice(0, 3)).toEqual(['', 'h46', 'h4 b0-41']);
    expect(pagesOf(tall(10, 50, 60), 15, 'libreoffice').slice(0, 2)).toEqual(['h10', 'h40 b0-5']);
  });

  it('sets a row that may not break without the heading it has no room under', () => {
    // …and what follows the table there goes on to the next page: 44 lines and
    // the last row are 45 of 46.
    expect(pagesOf(tall(10, 3, 44, WHOLE))).toEqual(['', 'h3', 'b0-43 z', 'e']);
    expect(pagesOf(tall(10, 3, 100, WHOLE))).toEqual([
      '',
      'h3',
      'b0-45',
      'b46-91',
      'h3 b92-99 z e',
    ]);
    // LibreOffice breaks it under the heading.
    expect(pagesOf(tall(10, 3, 100, WHOLE), 15, 'libreoffice')).toEqual([
      '',
      'h3 b0-42',
      'h3 b43-85',
      'h3 b86-99 z e',
    ]);
  });
});

describe('a page break stated in a cell (§17.3.1.23)', () => {
  it('begins a page at the row whose first paragraph states it', () => {
    for (const mode of [15, 14] as const) {
      const second = table(row(p('h0')), row(p('b0', PAGE) + p('b1')), row(p('z')));
      expect(pagesOf(above(30) + second, mode)).toEqual(['h1', 'b0-1 z e']);
      const third = table(row(p('h0'), HEAD), row(p('b0')), row(p('b1', PAGE)), row(p('z')));
      expect(pagesOf(above(30) + third, mode)).toEqual(['h1 b0-0', 'h1 b1-1 z e']);
      const first = table(row(p('b0', PAGE) + p('b1')), row(p('z')));
      expect(pagesOf(above(30) + first, mode)).toEqual(['', 'b0-1 z e']);
    }
    // Its pieces are cut to the page it begins, not to the one it leaves.
    const long = table(row(p('b0', PAGE) + lines('b', 60).slice(p('b0').length)), row(p('z')));
    expect(pagesOf(above(30) + long)).toEqual(['', 'b0-45', 'b46-59 z e']);
  });

  it('breaks nothing where a later paragraph states it', () => {
    const later = table(row(p('b0') + p('b1', PAGE) + p('b2')), row(p('z')));
    expect(pagesOf(above(30) + later)).toEqual(['b0-2 z e']);
  });

  it('breaks before a table’s first row alone under libreoffice', () => {
    const second = table(row(p('h0')), row(p('b0', PAGE)), row(p('z')));
    expect(pagesOf(above(30) + second, 15, 'libreoffice')).toEqual(['h1 b0-0 z e']);
    const first = table(row(p('b0', PAGE)), row(p('z')));
    expect(pagesOf(above(30) + first, 15, 'libreoffice')).toEqual(['', 'b0-0 z e']);
  });
});
