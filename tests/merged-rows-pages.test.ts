import { describe, expect, it } from 'vitest';

import { cell, layPages, line, lines, row, table } from './fixtures/table-pages';

// §17.4.85 — a cell merged down over rows a page's end parts, as Word for Mac
// prints our probes vm2 and vm3 (23.12): each page's part shows the whole lines
// that fit in it, and the rest go on at the top of the next. Sixteen lines of
// 20 pt to the page here.

const exact = (pts: number): string => `<w:trHeight w:val="${String(pts * 20)}" w:hRule="exact"/>`;
const RESTART = '<w:vMerge w:val="restart"/>';
/** A paragraph of so many lines. */
const paragraph = (letter: string, count: number): string =>
  line(`${letter}1`).replace(
    '</w:r>',
    Array.from({ length: count - 1 }, (_, i) => `<w:br/><w:t>${letter}${String(i + 2)}</w:t>`).join(
      '',
    ) + '</w:r>',
  );

/** `m1` on in a cell merged down over the rows `r1` on, under `over` lines `b1` on, and `a1` after them. */
const laid = (
  rules: ReadonlyArray<string>,
  over: number,
  merged = lines('m', 14),
  {
    vAlign = 'top',
    beside = 1,
    tables = {},
    head = '',
    ...options
  }: {
    vAlign?: string;
    /** The lines of the first row. */
    beside?: number;
    tables?: Parameters<typeof table>[1];
    head?: string;
  } & Parameters<typeof layPages>[1] = {},
): ReturnType<typeof layPages> => {
  const at = `<w:vAlign w:val="${vAlign}"/>`;
  const rows = rules.map((rule, i) =>
    row(
      (i === 0 ? cell(merged, RESTART + at) : cell('<w:p/>', `<w:vMerge/>${at}`)) +
        cell(i === 0 && beside > 1 ? lines('s', beside) : line(`r${String(i + 1)}`)),
      rule,
    ),
  );
  return layPages(
    lines('b', over) + table(head + rows.join(''), { widths: [150, 150], ...tables }) + line('a1'),
    options,
  );
};
const eight = (rule: string): Array<string> => Array.from({ length: 8 }, () => rule);

describe('a cell merged down over rows a page break parts', () => {
  it('shows on each page the lines that fit, the last row taller for what is left', () => {
    expect(laid(eight(''), 13).pages).toEqual([
      'b1-13@56 m1-3@316 r1-3@316',
      'm4-14@56 r4-8@56 a1@276',
    ]);
    const { pages } = laid(eight(''), 13, undefined, { profile: 'libreoffice' });
    expect(pages.map((page) => page.replace(/@\d+/g, ''))).toEqual([
      'b1-13 m1-3 r1-3',
      'm4-14 r4-8 a1',
    ]);
  });

  it('breaks the last row between them where it may', () => {
    expect(laid(['', ''], 11).pages).toEqual(['b1-11@56 m1-5@276 r1-2@276', 'm6-14@56 a1@236']);
    expect(laid(['', '<w:cantSplit/>'], 11).pages).toEqual([
      'b1-11@56 m1@276 r1@276',
      'm2-14@56 r2@56 a1@316',
    ]);
  });

  it('cuts at the foot what rows of an exact height leave over', () => {
    const { pages, losses } = laid(eight(exact(20)), 13);
    // The lines past the foot are set behind it.
    expect(pages).toEqual(['b1-13@56 m1-3@316 r1-3@316', 'm4-14@56 r4-8@56 a1@156']);
    expect(losses.map((loss) => loss.detail)).toEqual([
      expect.stringContaining('the first is "m9"'),
    ]);
  });

  it('aligns its first part in the rows on that page, and shows no more on the next', () => {
    const at = (vAlign: string): ReadonlyArray<string> =>
      laid(['', ''], 11, lines('m', 2), { vAlign, beside: 9 }).pages;
    expect(at('top')[0]).toBe('b1-11@56 m1-2@276 s1-5@276');
    expect(at('center')[0]).toBe('b1-11@56 s1-5@276 m1-2@306');
    expect(at('bottom')).toEqual(['b1-11@56 s1-5@276 m1-2@336', 's6-9@56 r2@136 a1@156']);
  });

  it('goes on over as many pages as it has lines for', () => {
    expect(laid(['', ''], 11, lines('m', 40)).pages).toEqual([
      'b1-11@56 m1-5@276 r1-2@276',
      'm6-21@56',
      'm22-37@56',
      'm38-40@56 a1@116',
    ]);
  });

  it('leaves no line of a paragraph alone', () => {
    expect(laid(eight(''), 11, paragraph('m', 6)).pages).toEqual([
      'b1-11@56 m1-4@276 r1-5@276',
      'm5-6@56 r6-8@56 a1@116',
    ]);
  });

  it('is one cell to a reader on both pages', () => {
    const { items } = laid(eight(''), 13, undefined, { tagged: true });
    const ids = items.map((page) => [
      ...new Set(
        page.flatMap((c) =>
          c.type === 'line' && c.line.tokens.some((t) => t.kind === 'text' && /^m/.test(t.text))
            ? [c.structId]
            : [],
        ),
      ),
    ]);
    expect(ids[0]).toHaveLength(1);
    expect(ids[0]![0]).toBeDefined();
    expect(ids[1]).toEqual(ids[0]);
  });

  it('goes on under a heading row repeated there', () => {
    const head = row(cell(line('h1')) + cell(line('h2')), '<w:tblHeader/>');
    expect(laid(eight(''), 12, undefined, { head }).pages[1]).toBe(
      'h1@56 h2@56 m4-14@76 r4-8@76 a1@296',
    );
  });

  it('is closed at the foot of the page, and open to none at the head of the next', () => {
    const { items } = laid(eight(''), 12, undefined, { tables: { rules: 1 } });
    /** The left ends of the level rules at the lowest height on the page, or the highest. */
    const level = (page: number, side: 'top' | 'bottom'): Array<number> => {
      const rules = items[page]!.flatMap((c) =>
        c.type === 'border' && (c.side === 'top' || c.side === 'bottom')
          ? [{ x: Math.round(c.x), y: c.y + (c.side === 'bottom' ? c.height : 0) }]
          : [],
      );
      const at = Math[side === 'top' ? 'min' : 'max'](...rules.map((r) => r.y));
      return rules.filter((r) => Math.abs(r.y - at) < 1).map((r) => r.x);
    };
    expect(level(0, 'bottom')).toHaveLength(2);
    expect(level(1, 'top')).toHaveLength(2);
  });
});
