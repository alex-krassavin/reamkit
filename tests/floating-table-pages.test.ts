import { describe, expect, it } from 'vitest';

import { cell, layPages, lines, row, rows, table, titles } from './fixtures/table-pages';
import type { LayoutProfile } from '@/layout/styled-layout';

// §17.4.58 `w:tblpPr` — a floating table that does not fit where it stands. The
// places are those of Word for Mac's own print of our probes tfl, tff and tfh,
// and of LibreOffice's of the same files (23.12): sixteen lines of 20 pt to a
// page, its text 40 to 360 pt down a paper of 400.

const PAGE = 'w:vertAnchor="page"';
const at = (vert: string, y: number | string): string =>
  '<w:tblpPr w:leftFromText="140" w:rightFromText="140" w:horzAnchor="margin" w:tblpX="1" ' +
  `${vert} ${typeof y === 'number' ? `w:tblpY="${String(y * 20)}"` : `w:tblpYSpec="${y}"`}/>`;
const page = (y: number | string): string => at(PAGE, y);
const text = (y: number): string => at('w:vertAnchor="text"', y);

interface Case {
  /** The lines before the table, and after it. */
  readonly over?: number;
  readonly after?: number;
  /** The titles kept with it, between the lines before and the table. */
  readonly kept?: number;
  readonly place: string;
  readonly content: string;
  readonly mode?: number;
  readonly profile?: LayoutProfile;
  readonly widthPt?: number;
}
const laid = ({ over = 1, after = 2, kept = 0, place, content, widthPt = 150, ...how }: Case) =>
  layPages(
    lines('b', over) +
      titles(kept) +
      table(content, { widths: [widthPt], tblPr: place }) +
      lines('a', after),
    how,
  ).pages;
const one = (count: number, trPr = ''): string => row(cell(lines('r', count)), trPr);
const exact = (pts: number): string => `<w:trHeight w:val="${String(pts * 20)}" w:hRule="exact"/>`;
const least = (pts: number): string => `<w:trHeight w:val="${String(pts * 20)}"/>`;
const WHOLE = '<w:cantSplit/>';

describe('a floating table that does not fit its page', () => {
  it('goes on over the next, and the text after it beside its last piece', () => {
    for (const mode of [14, 15]) {
      expect(laid({ over: 5, place: text(0), content: rows('r', 14), mode })).toEqual([
        'b1-5@56 r1-11@156',
        'r12-14@56 a1-2@56',
      ]);
    }
  });

  it('is as tall, up to mode 14, as the room from its anchor, and the paper holds that', () => {
    const long = { place: page(140), content: rows('r', 30) };
    // 300 pt from the anchor to the foot: 100 to 400 down the paper.
    expect(laid({ ...long, mode: 14 })).toEqual(['b1@56 r1-15@116', 'r16-30@56 a1-2@56']);
    // From mode 15 it begins there too, and is broken again over the margin.
    expect(laid(long)).toEqual(['b1@56 r1-13@116', 'r14-29@56', 'r30@56 a1@56 a2@76']);
    // LibreOffice holds nothing on the paper.
    expect(laid({ ...long, profile: 'libreoffice' })[0]).toMatch(/r1-11@15\d/);
  });

  it('is held on the paper by its own height where it is less', () => {
    const short = { place: page(370), content: rows('r', 5) };
    expect(laid({ ...short, mode: 14 })).toEqual(['b1@56 a1-2@76 r1-5@316']);
    expect(laid(short)).toEqual(['b1@56 r1-3@316', 'r4-5@56 a1-2@56']);
  });

  it('is aligned by the part of it that stands there', () => {
    const at60 = laid({ place: at('w:vertAnchor="margin"', 'bottom'), content: rows('r', 30) });
    expect(at60).toEqual(['b1@56 r1-15@76', 'r16-30@56 a1-2@56']);
  });

  it('goes to the next page, in mode 15, where it would stand over the text before it', () => {
    const over = { over: 14, place: page(140), content: rows('r', 14) };
    expect(laid(over)).toEqual(['b1-14@56', 'r1-12@136', 'r13-14@56 a1-2@56']);
    // …and the distance it keeps from the text counts, be it beside the column.
    const near = page(110).replace('w:vertAnchor', 'w:topFromText="400" w:vertAnchor');
    expect(laid({ over: 3, place: near, content: rows('r', 14) })[0]).toBe('b1-3@56');
    const beside = page(100)
      .replace('margin" w:tblpX="1"', 'page" w:tblpX="20"')
      .replace('w:rightFromText="140"', '');
    expect(laid({ over: 9, place: beside, content: rows('r', 14), widthPt: 36 })).toEqual([
      'b1-9@56',
      'r1-13@116',
      'r14@56 a1-2@56',
    ]);
  });

  it('has the text before it go round what stands there, up to mode 14', () => {
    const [first, second] = laid({
      over: 13,
      place: page(210),
      content: rows('r', 6),
      mode: 14,
    });
    // Three rows, 210 to 270: the lines beside them stand 153 pt in.
    expect(first).toBe('b1-8@56 b9-12@216 r1-3@226 b13@296');
    expect(second).toBe('r4-6@56 a1-2@56');
  });

  it('that fits stands over the text before it, which goes round it', () => {
    for (const mode of [14, 15]) {
      expect(laid({ over: 9, place: page(210), content: rows('r', 4), mode })).toEqual([
        'b1-8@56 b9@216 r1-4@226 a1-2@236',
      ]);
    }
  });

  it('with no room for its first row goes to the next page, and stands there all the same', () => {
    const low = { over: 3, place: page(365), content: rows('r', 1) };
    expect(laid(low)).toEqual(['b1-3@56', 'a1-2@56 r1@381']);
    // Up to mode 14 it stands in the margin.
    expect(laid({ ...low, mode: 14 })).toEqual(['b1-3@56 a1-2@116 r1@381']);
    expect(laid({ ...low, place: text(290) })).toEqual(['b1-3@56', 'a1-2@56 r1@346']);
    expect(laid({ ...low, place: text(290), mode: 14 })).toEqual(['b1-3@56 a1-2@116 r1@396']);
    // One further down than the paper is held on it, the rest on the next page.
    expect(laid({ ...low, place: text(300), content: rows('r', 5), mode: 14 })).toEqual([
      'b1-3@56 r1@396',
      'r2-5@56 a1-2@56',
    ]);
  });

  it('breaks inside a row, from mode 15 even one that may not', () => {
    const three = (trPr = ''): string =>
      ['r', 's', 't'].map((x) => row(cell(lines(x, 8)), trPr)).join('');
    const place = page(140);
    const cut = ['b1@56 r1-8@116 s1-5@276', 's6-8@56 t1-8@116 a1-2@56'];
    const sorted = cut.map((p) => p.split(' ').sort().join(' '));
    const got = (c: Partial<Case>): Array<string> =>
      laid({ place, content: three(), ...c }).map((p) => p.split(' ').sort().join(' '));
    expect(got({})).toEqual(sorted);
    expect(got({ content: three(WHOLE) })).toEqual(sorted);
    expect(got({ content: three(WHOLE), mode: 14 })).toEqual([
      'b1@56 r1-8@156',
      'a1-2@56 s1-8@56 t1-8@216',
    ]);
  });

  it('goes on to a page of its own for a least height, which that page need not hold', () => {
    expect(laid({ place: page(140), content: one(30, least(300)) })).toEqual([
      'b1@56',
      'r1-14@96',
      'r15-30@56 a1-2@56',
    ]);
  });

  it('is broken at the head of a page that holds nothing else', () => {
    expect(laid({ over: 0, place: text(0), content: rows('r', 20) })).toEqual([
      'r1-16@56',
      'r17-20@56 a1-2@56',
    ]);
  });
});

describe('what cannot be shown is a loss', () => {
  const losses = (body: string, mode = 15) =>
    layPages(body, { mode }).losses.map((l) => `${l.feature}, ${l.where ?? ''}: ${l.detail}`);

  it('counts the lines a row of an exact height has no room for, a page at a time', () => {
    const t = table(one(5, exact(60)));
    const said =
      '2 lines or drawings in table rows of an exact height too low for them are cut off, as ' +
      'Word cuts them; the first is "r4"';
    expect(losses(lines('b', 1) + t)).toEqual([`table row, page 1: ${said}`]);
    const twice = t + lines('b', 16) + t;
    expect(losses(twice)).toEqual([`table row, page 1: ${said}`, `table row, page 2: ${said}`]);
    // Empty paragraphs say nothing.
    const blank = '<w:p><w:pPr><w:spacing w:line="400" w:lineRule="exact"/></w:pPr></w:p>';
    expect(losses(table(row(cell(lines('r', 2) + blank + blank), exact(40))))).toEqual([]);
  });

  it('counts the rows of a table standing in such a row, and cuts them at its foot', () => {
    const inner = table(rows('r', 30)) + lines('q', 1);
    const body = table(row(cell(inner), exact(200)), { widths: [300] }) + lines('a', 1);
    const [loss, ...more] = losses(body);
    expect(loss).toMatch(/^table row, page 1: 21 lines .* the first is "r11"$/);
    expect(more).toEqual([]);
    expect(layPages(body).pages).toHaveLength(1);
  });

  it('counts the words that stand off the paper', () => {
    const wide = row(cell(lines('r', 1), '', 300) + cell(lines('s', 1), '', 300));
    const off = table(wide, { widths: [300, 300] }).replace(
      '<w:tblPr>',
      '<w:tblPr><w:tblInd w:w="2000" w:type="dxa"/>',
    );
    expect(losses(off)).toEqual([
      'text off the page, page 1: 1 word stands past the edge of the paper and cannot be read; ' +
        'it stays in the text layer, where a search finds it; the first line is "s1"',
    ]);
    expect(losses(table(rows('r', 40), { tblPr: page(140) }))).toEqual([]);
  });
});

// Our probe tfk, 23.12: each case is one of its.
describe('a title kept with a floating table', () => {
  const tall = { content: one(4, exact(80)), place: text(0) };

  it('goes on with it', () => {
    expect(laid({ over: 9, kept: 1, place: page(60), content: rows('r', 14) })).toEqual([
      'b1-9@56',
      't1@56 r1-14@76 a1-2@76',
    ]);
    expect(laid({ over: 14, kept: 1, place: page(60), content: rows('r', 2) })).toEqual([
      'b1-14@56',
      't1@56 r1-2@76 a1-2@76',
    ]);
    for (const mode of [14, 15]) {
      expect(laid({ ...tall, over: 13, kept: 1, mode })).toEqual([
        'b1-13@56',
        't1@56 r1-4@76 a1-2@76',
      ]);
      expect(laid({ ...tall, over: 11, kept: 3, mode })).toEqual([
        'b1-11@56',
        't1-3@56 r1-4@116 a1-2@116',
      ]);
    }
  });

  it('goes on, in mode 15, with one that would stand over the title alone (probe tfo A)', () => {
    expect(laid({ over: 14, kept: 1, place: page(325), content: rows('r', 5) })).toEqual([
      'b1-14@56',
      't1@56 r1-3@316',
      'r4-5@56 a1-2@56',
    ]);
  });

  it('stands alone where the table goes on once more', () => {
    expect(laid({ over: 3, kept: 1, place: page(365), content: rows('r', 1) })).toEqual([
      'b1-3@56',
      't1@56',
      'a1-2@56 r1@381',
    ]);
  });

  it('stays with one that stays, the paragraph after it on the next page or not', () => {
    const row1 = { place: page(60), content: rows('r', 1) };
    expect(laid({ ...row1, over: 14, kept: 1 })).toEqual([
      'b1-2@56 r1@76 b3-14@96 t1@336 a1@356',
      'a2@56',
    ]);
    expect(laid({ ...row1, over: 15, kept: 1, mode: 14 })).toEqual([
      'b1-2@56 r1@76 b3-15@96 t1@356',
      'a1-2@56',
    ]);
  });

  it('stays without it in LibreOffice', () => {
    const goes = { ...tall, over: 13, kept: 1, profile: 'libreoffice' as const };
    expect(laid(goes)[0]).toContain('t1@');
  });
});

// Our probe tfn, 23.12.
describe('a floating table whose first row has no room under its anchor', () => {
  it('stands with that row at its place, up to mode 14, and goes on with the rest', () => {
    const legacy = { over: 16, mode: 14, place: page(60) };
    expect(laid({ ...legacy, content: rows('r', 5) })).toEqual([
      'b1-2@56 r1@76 b3-16@96',
      'r2-5@56 a1-2@56',
    ]);
    expect(laid({ ...legacy, content: one(4) })).toEqual(['b1-5@56 r1-4@76 b6-16@156', 'a1-2@56']);
    const tall = { over: 14, content: one(4, exact(80)), mode: 14 };
    expect(laid({ ...tall, place: page(200) })).toEqual([
      'b1-7@56 b8-12@196 r1-4@216 b13-14@296 a1-2@336',
    ]);
    expect(laid({ ...tall, place: page(340) })).toEqual(['b1-14@56 r1-4@336 a1-2@336']);
  });

  it('goes on to the next page where it is placed from the text', () => {
    for (const content of [one(4, exact(80)), one(4, WHOLE), one(2, least(80))]) {
      expect(laid({ over: 14, place: text(0), content, mode: 14 })).toEqual([
        'b1-14@56',
        `r1-${content.includes('r4') ? '4' : '2'}@56 a1-2@56`,
      ]);
    }
    expect(laid({ over: 16, place: text(0), content: rows('r', 3), mode: 14 })).toEqual([
      'b1-16@56',
      'r1-3@56 a1-2@56',
    ]);
  });
});

describe('the line right over a floating table', () => {
  it('is beside one placed from the page a twip before the number written (probe tfq)', () => {
    // Runs of the lines after the anchor, split where the table begins and ends.
    const runs = (vert: string, twips: number, mode: number, profile?: LayoutProfile): string => {
      const place = at(vert, 0).replace('w:tblpY="0"', `w:tblpY="${String(twips)}"`);
      const body = lines('b', 1) + table(rows('r', 2), { tblPr: place }) + lines('a', 8);
      const { pages } = layPages(body, { mode, ...(profile ? { profile } : {}) });
      return [...pages[0]!.matchAll(/a[\d-]+/g)].map((m) => m[0]).join(' ');
    };
    for (const mode of [12, 14, 15]) {
      for (const [vert, y] of [
        [PAGE, 1600],
        ['w:vertAnchor="margin"', 800],
      ] as const) {
        expect(runs(vert, y, mode)).toBe('a1-3 a4-8');
        expect(runs(vert, y + 1, mode)).toBe('a1 a2-3 a4-8');
        expect(runs(vert, y + 2, mode)).toBe('a1 a2-4 a5-8');
      }
      // …and from the text the number is the distance.
      expect(runs('w:vertAnchor="text"', 399, mode)).toBe('a1-3 a4-8');
      expect(runs('w:vertAnchor="text"', 400, mode)).toBe('a1 a2-3 a4-8');
      expect(runs('w:vertAnchor="text"', 401, mode)).toBe('a1 a2-4 a5-8');
    }
    expect(runs(PAGE, 1600, 15, 'libreoffice')).toBe('a1 a2-3 a4-8');
  });

  it('stays over it, its height a whole number of twips or not (probe tfp)', () => {
    // 9.5 pt of a face makes no whole twips: rounded up, the table met the line.
    const line = (n: number): string =>
      '<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="233" w:lineRule="auto"/></w:pPr>' +
      `<w:r><w:rPr><w:sz w:val="19"/></w:rPr><w:t>b${String(n)}</w:t></w:r></w:p>`;
    for (const mode of [12, 14, 15]) {
      for (const y of [0, 1]) {
        for (const count of [1, 2, 3, 4]) {
          const over = Array.from({ length: count }, (_, i) => line(i + 1)).join('');
          const place = text(0).replace('w:tblpY="0"', `w:tblpY="${String(y)}"`);
          const { pages } = layPages(over + table(rows('r', 2), { tblPr: place }) + lines('a', 1), {
            mode,
          });
          const run = count === 1 ? 'b1' : `b1-${String(count)}`;
          expect(pages[0]).toMatch(new RegExp(`^${run}@\\d+ (r1|a1)`));
        }
      }
    }
  });
});
