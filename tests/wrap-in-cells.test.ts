import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import {
  FONTS,
  PAGE,
  PNG,
  lines,
  modeXml,
  p,
  pagesOf,
  picture,
  row,
  t,
  topOf,
  words,
} from './fixtures/wrapped-text';
import type { Picture, Profile } from './fixtures/wrapped-text';
import { flowRenderOptions } from '@/core/converter/project';
import { Ream } from '@/core/converter/ream';
import { FontRegistry } from '@/core/font';
import { layoutStyledDocument } from '@/layout/styled-layout';

// §20.4.2.17/18/20 — the text of a table's cell round the drawings anchored in it,
// as Word for Mac and LibreOffice set it (probes cwc, cwd and cwe in
// .git/wip-wsym/cw, 87 cases in compatibility modes 14 and 15). The table
// begins at the margins, its first cell 200 pt wide (see ./fixtures/wrapped-text).

const page = (body: string, mode?: 14 | 15, profile?: Profile): Array<string> =>
  pagesOf(body, mode, profile)[0]!;
/** …without the row's second cell. */
const cell = (body: string, mode?: 14 | 15, profile?: Profile): Array<string> =>
  page(body, mode, profile).filter((s) => !s.startsWith('two'));

describe('the text of a cell beside a drawing of it', () => {
  it('goes round it at its sides, and across the cell again below it', () => {
    for (const profile of ['word', 'libreoffice'] as const) {
      for (const mode of [14, 15] as const) {
        const at = cell(row(p(picture({ w: 50 }) + t(words(16)))), mode, profile);
        expect(at).toEqual([
          '[pic] 72 72',
          'n*4 122 72',
          'n*4 122 92',
          'n*4 122 112',
          'n*4 72 132',
        ]);
      }
    }
  });

  it('stands on one baseline at both sides of one in the middle', () => {
    const at = cell(row(p(picture({ x: 70, h: 40 }) + t(words(12)))) + p(t('end')));
    expect(at).toEqual([
      'n*2 72 72',
      '[pic] 142 72',
      'n*2 202 72',
      'n*2 72 92',
      'n*2 202 92',
      'n*4 72 112',
      'end 72 132',
    ]);
  });

  it('stands as the same text does in a column as wide', () => {
    const square = (f: Picture = {}): string => picture({ w: 50, ...f });
    const under = (f: Picture = {}): string => picture({ wrap: 'TopAndBottom', ...f });
    const bodies = [
      p(t(words(8)), 0, 8) + p(square({ y: 10 }) + t(words(20)), 12, 6) + p(t(words(6)), 9),
      p(t('a')) + p(under({ y: 25 }) + t('b')) + p(t('c'), 12),
      p(under({ y: 25 }) + t('a'), 0, 5) + p(t('b'), 12) + p(t('c'), 3, 3),
      p(under({ y: 25 }) + t('a'), 0, 12) + p(t('b'), 5),
      p(t(words(12)), 0, 6) + p(under({ y: -25 }) + t('b'), 10),
      p(t(words(12)), 0, 6) + p(square({ y: -35, x: 70 }) + t(words(9)), 10),
      p(square() + t('a')) + p(square({ x: 100 }) + t(words(9))),
    ];
    for (const profile of ['word', 'libreoffice'] as const) {
      for (const mode of [14, 15] as const) {
        for (const body of bodies) {
          expect(cell(row(body), mode, profile)).toEqual(
            pagesOf(body, mode, profile, { right: 340 })[0],
          );
        }
      }
    }
  });

  it('goes below one that leaves it no room, and one wrapped top and bottom', () => {
    expect(cell(row(p(picture({ w: 190 }) + t('a'))))).toEqual(['[pic] 72 72', 'a 72 122']);
    const under = p(t('a')) + p(picture({ wrap: 'TopAndBottom', x: 60, y: 10 }) + t('b'));
    // The line it stands clear of stays above it.
    expect(cell(row(under))).toEqual(['a 72 72', '[pic] 132 102', 'b 72 152']);
    const clear = p(t('a')) + p(picture({ wrap: 'TopAndBottom', x: 60, y: 20 }) + t('b'));
    expect(cell(row(clear))).toEqual(['a 72 72', 'b 72 92', '[pic] 132 112']);
  });

  it('is broken anew where a drawing of a later paragraph reaches up to it', () => {
    const body = p(t(words(6))) + p(picture({ x: 140, y: -20 }) + t('b'));
    // It hangs from the third line's place, beside the second.
    expect(cell(row(body))).toEqual(['n*5 72 72', 'n*1 72 92', '[pic] 212 92', 'b 72 112']);
    // One line, which gives a word up to the next beside it; and it stays.
    const more = p(t(words(5))) + p(picture({ x: 140, y: -20 }) + t('b'));
    expect(cell(row(more))).toEqual(['n*3 72 72', '[pic] 212 72', 'n*2 72 92', 'b 72 112']);
  });

  it('keeps the space before a paragraph over it, the drawing hanging from its top', () => {
    const body = p(t('a')) + p(picture({ h: 30 }) + t('b'), 10);
    expect(cell(row(body))).toEqual(['a 72 72', '[pic] 72 92', 'b 132 102']);
  });
});

describe('a drawing the text of a cell goes round', () => {
  it('is held in the cell: between its edges, and under its top', () => {
    const at = (f: Picture, margin = 0): string =>
      cell(row(p(picture(f) + t('a')), undefined, { margin })).find((s) => s.startsWith('[pic]'))!;
    expect(at({ x: -20 })).toBe('[pic] 72 72');
    expect(at({ x: 180 })).toBe('[pic] 212 72');
    expect(at({ x: -20 }, 10)).toBe('[pic] 72 72');
    expect(at({ x: -5 }, 10)).toBe('[pic] 77 72');
    expect(at({ x: 180 }, 10)).toBe('[pic] 212 72');
    expect(at({ y: -15 })).toBe('[pic] 72 72');
    expect(at({ x: 20, w: 230 })).toBe('[pic] 72 72');
    // One the text runs over stands where it says.
    expect(at({ x: -20, y: -15, wrap: 'None' })).toBe('[pic] 52 57');
  });

  it('counts from the whole cell for the page, and from its content for the margin', () => {
    const at = (from: 'column' | 'margin' | 'page'): string =>
      cell(row(p(picture({ from, x: 5 }) + t('a')), undefined, { margin: 10 })).find((s) =>
        s.startsWith('[pic]'),
      )!;
    expect(at('page')).toBe('[pic] 77 72');
    expect(at('margin')).toBe('[pic] 87 72');
    expect(at('column')).toBe('[pic] 87 72');
  });

  it('is what the row is as tall as, its stand-off below with it from mode 15 on', () => {
    const after = (f: Picture, mode: 14 | 15, profile?: Profile): number =>
      topOf(page(row(p(picture(f) + t('a'))) + p(t('end')), mode, profile).at(-1)!);
    expect(after({ h: 100 }, 14)).toBe(172);
    expect(after({ h: 100, under: 10 }, 14)).toBe(172);
    expect(after({ h: 100, under: 10 }, 15)).toBe(182);
    expect(after({ h: 100, under: 10 }, 15, 'libreoffice')).toBe(172);
    // One the text runs over is not held by the row.
    expect(after({ h: 100, wrap: 'None' }, 15)).toBe(92);
  });

  it('is set in the cell with the text, but at its top in LibreOffice', () => {
    const body = row(p(picture({ h: 40 }) + t('a')), undefined, { height: 100, align: 'center' });
    expect(cell(body)).toEqual(['[pic] 72 102', 'a 132 102']);
    expect(cell(body, 15, 'libreoffice')).toEqual(['[pic] 72 72', 'a 132 72']);
  });

  it('is drawn whole over a row of an exact height, which cuts the text beside it', () => {
    const body = row(p(picture({ h: 80 }) + t(words(12))), undefined, { height: 40, exact: true });
    const at = page(body + p(t('end')));
    expect(at).toContain('[pic] 72 72');
    // No text after the table goes round it.
    expect(at).toContain('end 72 112');
  });

  it('leaves a line it sends past the foot of such a row out of it', () => {
    const under = picture({ wrap: 'TopAndBottom' });
    const kept = (body: string): ReadonlyArray<string> => {
      const { flow } = Ream.parse(
        buildDocxFromBody(
          `${row(body, undefined, { height: 80, exact: true })}<w:sectPr>${PAGE}</w:sectPr>`,
          { images: { rIdP: PNG }, settingsXml: modeXml(15) },
        ),
      );
      const { rows } = flow.body.flatMap((el) => (el.kind === 'table' ? [el.table] : []))[0]!;
      expect(rows).toHaveLength(1);
      const laid = layoutStyledDocument(flow.body, {
        registry: FontRegistry.fromBytes(FONTS),
        ...flowRenderOptions(flow),
        layoutProfile: 'word',
      });
      return laid.pages[0]!.commands.flatMap((c) =>
        c.type === 'line' && c.clip === undefined && c.unseen !== true
          ? [c.line.tokens.map((k) => (k.kind === 'text' ? k.text : '')).join('')]
          : [],
      );
    };
    expect(kept(p(under + t('a')) + p(t('b')))).toEqual(['a', 'two']);
  });

  it('is drawn in a table of a header', () => {
    const header = row(p(picture({ x: 20 }) + t('h')));
    expect(pagesOf(p(t('body')), 15, 'word', { header })[0]).toContain('[pic] 92 36');
  });

  it('leaves the text after the table alone in a turned cell too', () => {
    const turned = row(p(picture({ h: 100 }) + t('a')), undefined, { height: 40 }).replace(
      '</w:tcPr>',
      '<w:textDirection w:val="btLr"/></w:tcPr>',
    );
    expect(page(turned + p(t('end')))).toContain('end 72 112');
  });

  it('stands in its cell whatever layoutInCell says from mode 15 on', () => {
    const body = lines('x', 2) + row(p(picture({ from: 'page', x: 10, inCell: 0 }) + t('a')));
    expect(page(body, 15)).toContain('[pic] 82 112');
    expect(page(body, 14)).toContain('[pic] 10 0');
    const over = body.replace(/<wp:wrapSquare[^>]*>/, '<wp:wrapNone/>');
    expect(page(over, 15)).toContain('[pic] 82 112');
    expect(page(over, 14)).toContain('[pic] 10 0');
  });

  it('sets a table in the cell to its right where that has room, or below', () => {
    const inner = (w: number): string =>
      `<w:tbl><w:tblPr><w:tblW w:w="${String(w * 20)}" w:type="dxa"/><w:tblInd w:w="0" w:type="dxa"/><w:tblLayout w:type="fixed"/><w:tblCellMar><w:left w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar></w:tblPr><w:tblGrid><w:gridCol w:w="${String(w * 20)}"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="${String(w * 20)}" w:type="dxa"/></w:tcPr>${p(t('in'))}</w:tc></w:tr></w:tbl>`;
    const body = (w: number): string => row(p(picture() + t('a')) + inner(w) + p(t('z')));
    expect(cell(body(120))).toEqual(['[pic] 72 72', 'a 132 72', 'in 132 92', 'z 132 112']);
    expect(cell(body(160))).toEqual(['[pic] 72 72', 'a 132 72', 'in 72 122', 'z 72 142']);
    expect(cell(body(120), 15, 'libreoffice')).toContain('in 72 122');
    // …and one before it that it reaches up to.
    const before = p(t('a')) + inner(120) + p(picture({ h: 30, y: -10 }) + t('z'));
    expect(cell(row(before))).toEqual(['a 72 72', 'in 132 92', '[pic] 72 102', 'z 132 112']);
  });
});

describe('a row a page break cuts beside a drawing', () => {
  it('takes the drawing with its paragraph', () => {
    // 32 lines to the page; the drawing hangs from the row's 34th.
    const body = row(lines('a', 33) + p(picture({ w: 50, h: 30 }) + t(words(9)), 6));
    const [, second] = pagesOf(body);
    expect(second).toEqual(['a33 72 72', '[pic] 72 92', 'n*4 122 98', 'n*4 122 118', 'n*1 72 138']);
  });

  it('breaks before one the page has no room for', () => {
    const body = row(lines('a', 30) + p(picture({ w: 50, h: 60 }) + t(words(20))) + p(t('z')));
    const [first, second] = pagesOf(body);
    expect(first!.at(-1)).toBe('a30 72 652');
    expect(second!.slice(0, 2)).toEqual(['[pic] 72 72', 'n*4 122 72']);
  });

  it('goes on whole where that is its first line', () => {
    const body = lines('x', 30) + row(p(picture({ w: 50, h: 60 }) + t(words(20))));
    expect(pagesOf(body)[1]!.slice(0, 2)).toEqual(['[pic] 72 72', 'n*4 122 72']);
    // …with the cell beside it, though that one's words have room.
    const two = row(p(picture({ w: 50, h: 60 }) + t('a')), lines('b', 6));
    const [first, second] = pagesOf(lines('x', 30) + two);
    expect(first!.at(-1)).toBe('x30 72 652');
    expect(second!.slice(0, 3)).toEqual(['[pic] 72 72', 'a 122 72', 'b1 272 72']);
  });

  it('begins the next page with the drawing, whatever stood over it', () => {
    const over = (f: Picture): string => p(picture({ ...f, h: 40 }) + t('b'));
    const second = (last: string, f: Picture): Array<string> =>
      pagesOf(row(lines('a', 31) + last + over(f)))[1]!;
    const spaced = p(t('last'), 0, 15);
    expect(second(spaced, {})).toEqual(['[pic] 72 72', 'b 132 72']);
    expect(second(spaced, { wrap: 'TopAndBottom' })).toEqual(['[pic] 72 72', 'b 72 112']);
    // It cannot reach up to the page before.
    expect(second(p(t('last')), { x: 140, y: -5 })).toEqual(['b 72 72', '[pic] 212 72']);
  });

  it('counts the two halves of a line as one for widow control', () => {
    // Two baselines have room, each parted in two, and the third does not.
    const body = row(lines('a', 30) + p(picture({ x: 70, h: 40 }) + t(words(11))));
    const [first, second] = pagesOf(body);
    expect(first!.at(-1)).toBe('a30 72 652');
    expect(second![0]).toBe('n*2 72 72');
  });

  it('is as tall on each page as the drawings there', () => {
    const body = row(lines('a', 33) + p(picture({ h: 90 }) + t('b'))) + p(t('end'));
    const [, second] = pagesOf(body);
    expect(second).toEqual(['a33 72 72', '[pic] 72 92', 'b 132 92', 'end 72 182']);
  });
});
