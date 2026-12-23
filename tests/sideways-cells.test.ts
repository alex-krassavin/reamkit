// §17.4.71 `w:textDirection` — a table cell's text on its side asks the row for no height: its
// lines are as long as the cell is high. Word for Mac and LibreOffice do so (our probes trc, trd
// and tre). Before, the row grew to hold the text in one line.

import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import type { PageItem, TextLineItem } from '@/layout/page-doc';
import { flowRenderOptions } from '@/core/converter/project';
import { Ream } from '@/core/converter/ream';
import { FontRegistry } from '@/core/font';
import { layoutStyledDocument } from '@/layout/styled-layout';

const FONTS = {
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
};

const UP = '<w:textDirection w:val="btLr"/>';
const DOWN = '<w:textDirection w:val="tbRl"/>';
const LONG = 'one two three four five six';

/** A paragraph a line of which is exactly 12pt. */
const said = (text: string, spacing = ''): string =>
  `<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="exact"${spacing}/></w:pPr>` +
  `<w:r><w:rPr><w:sz w:val="20"/></w:rPr><w:t>${text}</w:t></w:r></w:p>`;
const lines = (count: number): string =>
  Array.from({ length: count }, (_, i) => said(`x${i + 1}`)).join('');
/** A cell of `width` points. */
const cell = (width: number, inside: string, tcPr = ''): string =>
  `<w:tc><w:tcPr><w:tcW w:w="${width * 20}" w:type="dxa"/>${tcPr}</w:tcPr>${inside}</w:tc>`;
const row = (cells: ReadonlyArray<string>, height?: number, rule = 'atLeast'): string =>
  `<w:tr>${height === undefined ? '' : `<w:trPr><w:trHeight w:val="${height * 20}" w:hRule="${rule}"/></w:trPr>`}${cells.join('')}</w:tr>`;
/** A table with no margins and no rules, unless `tblPr` says so, with a line of text after it. */
const table = (cols: ReadonlyArray<number>, rows: ReadonlyArray<string>, tblPr = ''): string =>
  `<w:tbl><w:tblPr><w:tblW w:w="${cols.reduce((a, b) => a + b, 0) * 20}" w:type="dxa"/>${tblPr}` +
  '<w:tblLayout w:type="fixed"/><w:tblCellMar><w:left w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar></w:tblPr>' +
  `<w:tblGrid>${cols.map((c) => `<w:gridCol w:w="${c * 20}"/>`).join('')}</w:tblGrid>${rows.join('')}</w:tbl>` +
  said('After');

const lay = (
  body: string,
  layoutProfile: 'word' | 'libreoffice' = 'word',
): ReadonlyArray<ReadonlyArray<PageItem>> => {
  const flow = Ream.parse(buildDocxFromBody(body)).flow;
  return layoutStyledDocument(flow.body, {
    registry: FontRegistry.fromBytes(FONTS),
    ...flowRenderOptions(flow),
    layoutProfile,
  }).pages.map((page) => page.commands);
};

const text = (item: TextLineItem): string =>
  item.line.tokens.map((t) => (t.kind === 'text' ? t.text : '')).join('');
const isLine = (item: PageItem): item is TextLineItem => item.type === 'line';
const level = (items: ReadonlyArray<PageItem>, word: string): TextLineItem =>
  items.find((i): i is TextLineItem => isLine(i) && !i.rotationDeg && text(i) === word)!;
/** The lines on their side, as they come. */
const turned = (items: ReadonlyArray<PageItem>): ReadonlyArray<TextLineItem> =>
  items.filter((i): i is TextLineItem => isLine(i) && Boolean(i.rotationDeg));
/** How far the text after a table stands below its first level line. */
const under = (items: ReadonlyArray<PageItem>, first = 'x1'): number =>
  level(items, 'After').baselineY - level(items, first).baselineY;

describe.each(['word', 'libreoffice'] as const)('text on its side in a cell, for %s', (profile) => {
  it('leaves the row as high as the cells beside it, and breaks at that height', () => {
    const [items] = lay(
      table([100, 100], [row([cell(100, lines(4)), cell(100, said(LONG), UP)])]),
      profile,
    );
    expect(under(items!)).toBeCloseTo(48, 6);
    const set = turned(items!);
    expect(set.map((l) => text(l).trim()).join(' ')).toBe(LONG);
    expect(set.length).toBeGreaterThan(2);
    for (const line of set) expect(line.line.contentWidthPt).toBeLessThanOrEqual(48);
  });

  it('breaks at the height the row states', () => {
    const [items] = lay(
      table([100, 100], [row([cell(100, said('x1')), cell(100, said(LONG), UP)], 80)]),
      profile,
    );
    expect(under(items!)).toBeCloseTo(80, 6);
    expect(turned(items!).map((l) => text(l).trim())).toEqual(['one two three', 'four five six']);
  });

  it('breaks at the height of all the rows it is merged down, clear of the rule under them', () => {
    const rows = (tcPr: string, inside: string): ReadonlyArray<string> => [
      row([cell(100, said('x1')), cell(100, inside, `<w:vMerge w:val="restart"/>${tcPr}`)], 40),
      row([cell(100, said('x2')), cell(100, said(''), `<w:vMerge/>${tcPr}`)], 40),
    ];
    const rule = '<w:tblBorders><w:bottom w:val="single" w:sz="48"/></w:tblBorders>';
    const plain = lay(table([100, 100], rows(UP, said(LONG))), profile)[0]!;
    const ruled = lay(table([100, 100], rows(UP, said(LONG)), rule), profile)[0]!;
    expect(turned(plain).map((l) => text(l).trim())).toEqual(['one two three', 'four five six']);
    // The rule of 6pt is within the last row's height or under it, and the text stands above it.
    const foot = (items: ReadonlyArray<PageItem>): number =>
      level(items, 'x1').baselineY - turned(items)[0]!.baselineY;
    const grew = under(ruled) - under(plain);
    expect(foot(ruled) - foot(plain)).toBeCloseTo(6 - grew, 6);
  });
});

describe('a level cell merged down to a rule', () => {
  it('has the rule under its words, whatever they need', () => {
    const rule = '<w:tblBorders><w:bottom w:val="single" w:sz="48"/></w:tblBorders>';
    const high = (count: number, tblPr = ''): number => {
      const rows = [
        row([cell(100, said('x1')), cell(100, lines(count), '<w:vMerge w:val="restart"/>')], 40),
        row([cell(100, said('x2')), cell(100, said(''), '<w:vMerge/>')], 40),
      ];
      return under(lay(table([100, 100], rows, tblPr))[0]!);
    };
    expect([high(8), high(8, rule)].map((h) => Math.round(h))).toEqual([96, 102]);
  });

  it('has it there once where no row goes on with the merge', () => {
    const rule = '<w:tblBorders><w:bottom w:val="single" w:sz="48"/></w:tblBorders>';
    const flow = Ream.parse(
      buildDocxFromBody(
        table([100, 100], [row([cell(100, said('x1')), cell(100, lines(8))])], rule),
      ),
    ).flow;
    const high = (merge?: 'start'): number => {
      const body = flow.body.map((el) =>
        el.kind !== 'table' || !merge
          ? el
          : {
              ...el,
              table: {
                ...el.table,
                rows: el.table.rows.map((r) => ({
                  ...r,
                  cells: r.cells.map((c, i) =>
                    i === 0 ? c : { ...c, properties: { ...c.properties, merge } },
                  ),
                })),
              },
            },
      );
      const [page] = layoutStyledDocument(body, {
        registry: FontRegistry.fromBytes(FONTS),
        ...flowRenderOptions(flow),
        layoutProfile: 'word',
      }).pages;
      return under(page!.commands);
    };
    expect(high('start')).toBeCloseTo(high(), 6);
  });
});

describe('a row with all its text on its side', () => {
  /** A paragraph whose mark is `size` points, in lines as high as their face asks. */
  const marked = (text: string, size: number, spacing = ''): string =>
    `<w:p><w:pPr><w:spacing w:before="0" w:after="0"${spacing}/><w:rPr><w:sz w:val="${size * 2}"/></w:rPr></w:pPr>` +
    `<w:r><w:rPr><w:sz w:val="20"/></w:rPr><w:t>${text}</w:t></w:r></w:p>`;
  const beside = (size: number): string => cell(100, marked('two', size), UP);
  /** From the line above the table to the one after it, less a line. */
  const high = (row: string, profile: 'word' | 'libreoffice' = 'word'): number => {
    const [items] = lay(said('x1') + table([100, 100], [row]), profile);
    return under(items!) - 12;
  };

  it('is one line of the last paragraph mark in its first cell high', () => {
    const empty = marked('', 20).replace(/<w:r>.*<\/w:r>/u, '');
    const line = high(row([cell(100, empty), cell(100, empty)]));
    expect(line).toBeGreaterThan(20);
    expect(high(row([cell(100, marked('one', 20), UP), beside(6)]))).toBeCloseTo(line, 6);
    const six = high(row([cell(100, marked('one', 6), UP), beside(30)]));
    expect(six).toBeCloseTo(line * 0.3, 6);
    expect(
      high(row([cell(100, marked('one', 30) + marked('one', 6), UP), beside(30)])),
    ).toBeCloseTo(six, 6);
    // …with the cell's margins.
    const margins =
      '<w:tcMar><w:top w:w="100" w:type="dxa"/><w:bottom w:w="60" w:type="dxa"/></w:tcMar>';
    expect(high(row([cell(100, marked('one', 6), margins + UP), beside(6)]))).toBeCloseTo(
      six + 8,
      6,
    );
  });

  it('has that paragraph’s line spacing and its space after, not the one before', () => {
    const at = (spacing: string, other = ''): number =>
      high(row([cell(100, marked('one', 6, spacing), UP), cell(100, marked('two', 6, other), UP)]));
    const auto = (line: number): string => ` w:line="${line}" w:lineRule="auto"`;
    expect(at(auto(480))).toBeCloseTo(2 * at(auto(240)), 6);
    expect(at(' w:line="600" w:lineRule="exact"')).toBeCloseTo(30, 6);
    expect(at(' w:line="600" w:lineRule="atLeast"')).toBeCloseTo(30, 6);
    expect(at(auto(240), auto(480))).toBeCloseTo(at(auto(240)), 6);
    const spaced = marked('one', 6).replace(
      'w:before="0" w:after="0"',
      'w:before="240" w:after="120"',
    );
    expect(high(row([cell(100, spaced, UP), beside(6)]))).toBeCloseTo(at('') + 6, 6);
  });

  it('is as high as it states, or as its one level cell', () => {
    expect(high(row([cell(100, marked('one', 20), UP), beside(6)], 8))).toBeCloseTo(8, 6);
    const level = high(row([cell(100, marked('one', 20), UP), cell(100, said('level'))]));
    expect(level).toBeCloseTo(12, 6);
  });

  it('counts the first cell that is not merged into the one above', () => {
    const merged = (merge: string): string =>
      cell(100, marked('one', 30), `<w:vMerge${merge}/>${UP}`);
    const [items] = lay(
      said('x1') +
        table(
          [100, 100],
          [row([merged(' w:val="restart"'), beside(6)], 40), row([merged(''), beside(6)])],
        ),
    );
    const six = high(row([cell(100, marked('one', 6), UP), beside(6)]));
    expect(under(items!) - 12).toBeCloseTo(40 + six, 6);
  });

  it('has no height for LibreOffice', () => {
    expect(high(row([cell(100, marked('one', 20), UP), beside(6)]), 'libreoffice')).toBeCloseTo(
      0,
      6,
    );
  });
});

describe('text on its side in a cell', () => {
  const beside = (tcPr: string, inside = said('one two'), width = 100): Array<TextLineItem> => [
    ...turned(
      lay(table([100, width], [row([cell(100, said('x1')), cell(width, inside, tcPr)], 40)]))[0]!,
    ),
  ];

  it('is cut at the side of its cell, where its lines are more than that has room for', () => {
    const [items] = lay(
      table([100, 30], [row([cell(100, said('x1')), cell(30, said(LONG), UP)], 30)]),
    );
    const left = level(items!, 'x1').originX + 100;
    const set = turned(items!);
    expect(set.length).toBeGreaterThan(3);
    for (const line of set) {
      if (line.clip) {
        expect(line.clip.x).toBeCloseTo(left, 6);
        expect(line.clip.width).toBeCloseTo(30, 6);
      }
    }
    // The first two of 12pt stand in the 30pt whole.
    expect(set.filter((l) => !l.clip).length).toBeLessThanOrEqual(2);
    expect(set.at(-1)!.clip).toBeDefined();
  });

  it('stands across its cell as that is aligned, from the side its tops face', () => {
    const at = (dir: string, align: string): number =>
      beside(`${dir}<w:vAlign w:val="${align}"/>`)[0]!.originX;
    const top = at(UP, 'top');
    expect(at(UP, 'center') - top).toBeCloseTo((100 - 12) / 2, 6);
    expect(at(UP, 'bottom') - top).toBeCloseTo(100 - 12, 6);
    const down = at(DOWN, 'top');
    expect(at(DOWN, 'center') - down).toBeCloseTo((12 - 100) / 2, 6);
    expect(at(DOWN, 'bottom') - down).toBeCloseTo(12 - 100, 6);
  });

  it('begins at that side where it is wider than the cell, whatever the alignment', () => {
    const four = [said('a'), said('b'), said('c'), said('d')].join('');
    const top = beside(`${UP}<w:vAlign w:val="top"/>`, four, 30);
    const bottom = beside(`${UP}<w:vAlign w:val="bottom"/>`, four, 30);
    expect(bottom.map((l) => l.originX)).toEqual(top.map((l) => l.originX));
  });

  it('breaks between its margins', () => {
    const words = (margins: string): ReadonlyArray<string> => {
      const cells = [cell(100, lines(4)), cell(100, said('one two three four'), margins + UP)];
      return turned(lay(table([100, 100], [row(cells)]))[0]!).map((l) => text(l).trim());
    };
    const tall =
      '<w:tcMar><w:top w:w="400" w:type="dxa"/><w:bottom w:w="400" w:type="dxa"/></w:tcMar>';
    expect(words('')).toEqual(['one two', 'three four']);
    expect(words(tall)).toEqual(words(''));
  });

  it('keeps the space after its last paragraph where it stands at the foot', () => {
    const at = (after: number): number =>
      beside(
        `${UP}<w:vAlign w:val="bottom"/>`,
        said('one').replace('w:after="0"', `w:after="${after * 20}"`),
      )[0]!.originX;
    expect(at(6) - at(0)).toBeCloseTo(-6, 6);
  });

  it('keeps the space between two paragraphs', () => {
    const two = said('one') + said('two').replace('w:before="0"', 'w:before="120"');
    const [first, second] = beside(UP, two);
    expect(second!.originX - first!.originX).toBeCloseTo(12 + 6, 6);
  });

  it('keeps to the margins on their own sides of the page', () => {
    const margins =
      '<w:tcMar><w:left w:w="200" w:type="dxa"/><w:right w:w="100" w:type="dxa"/></w:tcMar>';
    expect(beside(margins + UP)[0]!.originX - beside(UP)[0]!.originX).toBeCloseTo(10, 6);
    expect(beside(margins + DOWN)[0]!.originX - beside(DOWN)[0]!.originX).toBeCloseTo(-5, 6);
  });
});

describe('a row with text on its side at the foot of a page', () => {
  // Fifty lines of 12pt over it leave 48 of the 648pt the page has.
  const over = Array.from({ length: 50 }, (_, i) => said(`o${i + 1}`)).join('');
  const body = over + table([100, 100], [row([cell(100, lines(8)), cell(100, said(LONG), UP)])]);

  it('is parted, its text on the first page at that part’s height', () => {
    const [first, second] = lay(body);
    expect(level(first!, 'x4')).toBeDefined();
    expect(level(first!, 'x5')).toBeUndefined();
    expect(level(second!, 'x5')).toBeDefined();
    const set = turned(first!);
    expect(set.map((l) => text(l).trim()).join(' ')).toBe(LONG);
    for (const line of set) expect(line.line.contentWidthPt).toBeLessThanOrEqual(48);
    expect(turned(second!)).toEqual([]);
  });

  it('has all its paragraphs on the first page, more than that has lines', () => {
    const six = ['a', 'b', 'c', 'd', 'e', 'f'].map((word) => said(word)).join('');
    const [first, second] = lay(
      over + table([100, 100], [row([cell(100, lines(8)), cell(100, six, UP)])]),
    );
    expect(turned(first!).map(text)).toEqual(['a', 'b', 'c', 'd', 'e', 'f']);
    expect(turned(second!)).toEqual([]);
  });

  it('goes to the next page whole for LibreOffice', () => {
    const [first, second] = lay(body, 'libreoffice');
    expect(level(first!, 'x1')).toBeUndefined();
    expect(level(second!, 'x1')).toBeDefined();
    expect(
      turned(second!)
        .map((l) => text(l).trim())
        .join(' '),
    ).toBe(LONG);
  });
});
