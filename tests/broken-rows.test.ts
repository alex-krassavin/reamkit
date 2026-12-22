import { describe, expect, it } from 'vitest';

import { cell, layPages, line, lines, row, rows, table } from './fixtures/table-pages';

// §17.4.6 — a table row over a page's foot: what of it stands on each page. The
// places are those of Word for Mac's own print of our probes ntb, tcm and tff,
// and of LibreOffice's of the same files (23.12).

/** Four lines, the table, and the text after it, as the probes have them. */
const laid = (t: string, how: Parameters<typeof layPages>[1] = {}, above = 5) =>
  layPages(lines('b', above) + t + lines('a', 1), how).pages;
const least = (pts: number): string => `<w:trHeight w:val="${String(pts * 20)}"/>`;
const margins = (top: number, bottom: number): string =>
  `<w:tcMar><w:top w:w="${String(top * 20)}" w:type="dxa"/><w:bottom w:w="${String(bottom * 20)}" w:type="dxa"/></w:tcMar>`;
const WHOLE = '<w:cantSplit/>';
const HEAD = '<w:tblHeader/>';
const RULED = { widths: [300], rules: 0.5 };
/** One row of one cell, holding a table and what follows it there. */
const nest = (inner: string, trPr = '', tcPr = '', over = ''): string =>
  table(row(cell(over + table(inner, { rules: 0.5 }) + line('q1'), tcPr, 300), trPr), RULED);

describe('a table in a cell, over a page’s foot', () => {
  it('breaks between its rows, and each page has its rules', () => {
    for (const mode of [14, 15]) {
      expect(laid(nest(rows('r', 30)), { mode })).toEqual([
        'b1-5@56 r1-10@157',
        'r11-25@57',
        'r26-30@57 q1@160 a1@180',
      ]);
    }
  });

  it('breaks inside a row of its own, but for one that may not', () => {
    const tall = (trPr = ''): string =>
      ['r', 's', 't'].map((x) => row(cell(lines(x, 8)), trPr)).join('');
    expect(laid(nest(tall()))).toEqual([
      'b1-5@56 r1-8@157 s1-2@318',
      's3-8@57 t1-8@178 q1@338',
      'a1@56',
    ]);
    expect(laid(nest(tall(WHOLE)))).toEqual([
      'b1-5@56 r1-8@157',
      's1-8@57',
      't1-8@57 q1@218 a1@238',
    ]);
  });

  it('has its heading over its first page alone in Word, and over each in LibreOffice', () => {
    const t = nest(row(cell(line('h1')), HEAD) + rows('r', 30));
    expect(laid(t)).toEqual(['b1-5@56 h1@157 r1-9@178', 'r10-24@57', 'r25-30@57 q1@180 a1@201']);
    expect(laid(t, { profile: 'libreoffice' }).map((p) => p.replace(/@\d+/g, ''))).toEqual([
      'b1-5 h1 r1-9',
      'h1 r10-23',
      'h1 r24-30 q1 a1',
    ]);
  });

  it('goes on beside a cell of text, each of the two broken where it ends', () => {
    const t = table(
      row(
        cell(table(rows('r', 30, '', 100), { widths: [100], rules: 0.5 }) + line('q1')) +
          cell(lines('z', 24)),
      ),
      { widths: [150, 150], rules: 0.5 },
    );
    expect(laid(t)).toEqual([
      'b1-5@56 z1-10@157 r1-10@157',
      'z11-24@57 r11-25@57',
      'r26-30@57 q1@160 a1@180',
    ]);
  });

  it('breaks a table in a table in it', () => {
    const inner = table(rows('r', 30, '', 100), { widths: [100], rules: 0.5 }) + line('i1');
    expect(laid(nest(row(cell(inner))))).toEqual([
      'b1-5@56 r1-10@158',
      'r11-25@58',
      'r26-30@58 i1@160 q1@181 a1@201',
    ]);
  });

  it('moves whole with a row that may not break, and breaks where no page holds that', () => {
    const above = 10;
    expect(laid(nest(rows('r', 8), WHOLE), {}, above)).toEqual([
      'b1-10@56',
      'r1-8@57 q1@221 a1@242',
    ]);
    expect(laid(nest(rows('r', 30), WHOLE))).toEqual([
      'b1-5@56',
      'r1-15@57',
      'r16-30@57',
      'q1@57 a1@77',
    ]);
  });

  it('moves on from a page whose room a least height does not fit, but in LibreOffice', () => {
    const t = nest(rows('r', 30), least(300));
    expect(laid(t)).toEqual(['b1-5@56', 'r1-15@57', 'r16-30@57', 'q1@57', 'a1@56']);
    expect(laid(t, { profile: 'libreoffice' })[0]).toMatch(/r1-10/);
  });
});

describe('what a broken row keeps on each page', () => {
  const text = (count: number, tcPr = '', trPr = ''): string =>
    table(row(cell(lines('r', count), tcPr, 300), trPr), RULED);

  it('is the margins of its cells', () => {
    for (const mode of [14, 15]) {
      expect(laid(text(30, margins(10, 10)), { mode })).toEqual([
        'b1-5@56 r1-9@167',
        'r10-23@67',
        'r24-30@67 a1@217',
      ]);
    }
    expect(laid(text(30, margins(0, 10)))[1]).toBe('r11-25@57');
    expect(laid(text(30, margins(10, 0)))[1]).toBe('r11-25@67');
  });

  it('is the space before the paragraph that opens it', () => {
    const spaced = '<w:spacing w:before="200" w:after="0" w:line="400" w:lineRule="exact"/>';
    const all = Array.from({ length: 30 }, (_, i) => line(`r${String(i + 1)}`, spaced)).join('');
    expect(laid(table(row(cell(all, '', 300)), RULED))).toEqual([
      'b1-5@56 r1-7@167',
      'r8-17@67',
      'r18-27@67',
      'r28-30@67 a1@147',
    ]);
  });

  it('is not the alignment of its cells in Word: each piece hangs from its top', () => {
    const t = table(
      row(cell(lines('r', 18), '<w:vAlign w:val="bottom"/>') + cell(lines('z', 24))),
      { widths: [150, 150], rules: 0.5 },
    );
    expect(laid(t)[1]).toBe('r11-18@57 z11-24@57 a1@337');
    expect(laid(t, { profile: 'libreoffice' })[1]).toMatch(/^z11-24@\d+ r11-18/);
  });

  it('is its least height, but in LibreOffice', () => {
    expect(laid(text(18, '', least(200)))[1]).toBe('r11-18@57 a1@257');
    const lo = laid(text(18, '', least(200)), { profile: 'libreoffice' })[1]!;
    expect(Number(/a1@(\d+)/.exec(lo)![1])).toBeLessThan(225);
  });
});

describe('the margins of a row’s cells (§17.4.67)', () => {
  it('are the widest among them, over and under every one', () => {
    const pair = (a: string, b: string, count: number): string =>
      row(cell(lines('r', 1), a) + cell(lines('z', count), b));
    const t = table(
      pair(margins(10, 10), margins(0, 0), 3) + row(cell(line('s1')) + cell(line('t1'))),
      {
        widths: [150, 150],
        rules: 0.5,
      },
    );
    for (const profile of ['word', 'ream'] as const) {
      expect(laid(t, { profile }, 1)).toEqual(['b1@56 r1@87 z1-3@87 s1@157 t1@157 a1@178']);
    }
  });
});
