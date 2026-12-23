// A sheet is laid out whole and then cut into pages: words that run on over a
// page's side, and a merged cell over its side or its foot, stand on both pages,
// each showing its part. Printed from a workbook of our own (probe edge1, Excel
// for Mac, 2026-12-23). So a sheet with a page break in it has every word where
// the same sheet has it without one, and a page has the words it shows alone.

import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildXlsx } from './fixtures/build-xlsx';
import type { XlsxCellSpec, XlsxSheetSpec } from './fixtures/build-xlsx';
import type { TableCell } from '@/core/document-model';
import type { SheetDoc } from '@/core/ir/sheet';
import type { LayoutProfile } from '@/layout/styled-layout';
import type { BorderItem, FillItem, TextLineItem } from '@/layout/page-doc';
import { flowRenderOptions } from '@/core/converter/project';
import { Ream } from '@/core/converter/ream';
import { FontRegistry } from '@/core/font';
import { PdfFile } from '@/pdf-reader/document';
import { extractPageText } from '@/pdf-reader/text';
import { projectSheetDoc } from '@/excel/sheet-to-flow';
import { readXlsxToSheetDoc } from '@/excel/xlsx-reader';
import { tokenPlaces } from '@/layout/line-paint';
import { layoutStyledDocument } from '@/layout/styled-layout';

const FONTS = {
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Arimo-Regular.ttf')),
};

const XF = { plain: 0, right: 1, centre: 2, box: 3, boxCentre: 4, boxBottom: 5, boxMiddle: 6 };
const RULES = ['left', 'right', 'top', 'bottom'].map((s) => `<${s} style="thin"/>`).join('');
const boxed = (alignment: string): string =>
  `<xf fillId="2" borderId="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment ${alignment}/></xf>`;
const STYLES =
  '<fonts count="1"><font><sz val="11"/><name val="Arial"/></font></fonts>' +
  '<fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>' +
  '<fill><patternFill patternType="solid"><fgColor rgb="FFFFFF99"/></patternFill></fill></fills>' +
  `<borders count="2"><border/><border>${RULES}</border></borders>` +
  '<cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="7"><xf/>' +
  '<xf applyAlignment="1"><alignment horizontal="right"/></xf>' +
  '<xf applyAlignment="1"><alignment horizontal="center"/></xf>' +
  boxed('vertical="top" wrapText="1"') +
  boxed('horizontal="center" vertical="center"') +
  boxed('vertical="bottom" wrapText="1"') +
  boxed('vertical="center" wrapText="1"') +
  '</cellXfs>';

const NUMBERS = 'one two three four five six seven eight nine ten eleven twelve';
const COLOURS = 'red green blue pink grey black white brown';
type Cells = Record<string, readonly [value: string | null, style: number]>;

interface Book {
  /** What stands where, by the cell's name. */
  readonly cells: Cells;
  readonly merges?: ReadonlyArray<string>;
  readonly more?: Partial<XlsxSheetSpec>;
  readonly names?: Record<string, string>;
}

/** Twelve rows of 15 pt by eight columns of about 50. */
function book({ cells, merges = [], more = {}, names = {} }: Book): Uint8Array {
  const rows: Array<Array<XlsxCellSpec>> = Array.from({ length: 12 }, () =>
    Array.from({ length: 8 }, () => ({ value: null })),
  );
  const at = (name: string): [number, number] => {
    const [, letters = '', row] = /^([A-Z]+)(\d+)$/.exec(name) ?? [];
    const column = [...letters].reduce((n, letter) => n * 26 + letter.charCodeAt(0) - 64, 0);
    return [Number(row) - 1, column - 1];
  };
  const put = (r: number, c: number, value: string | null, styleIndex: number): void => {
    rows[r]![c] = { value, styleIndex };
  };
  for (const [name, [value, style]] of Object.entries(cells)) put(...at(name), value, style);
  for (const merge of merges) {
    const [from, to] = merge.split(':') as [string, string];
    const [[r0, c0], [r1, c1]] = [at(from), at(to)];
    const style = cells[from]![1];
    for (let r = r0; r <= Math.min(r1, 11); r++)
      for (let c = c0; c <= Math.min(c1, 7); c++) if (r > r0 || c > c0) put(r, c, null, style);
  }
  return buildXlsx({
    sheets: [
      {
        name: 'S',
        rows,
        mergeRefs: merges,
        columns: [{ min: 1, max: 8, widthChars: 8 }],
        rowHeights: rows.map((_, row) => ({ row, heightPt: 15 })),
        ...more,
      },
    ],
    stylesXml: STYLES,
    definedNames: Object.entries(names).map(([name, value]) => ({ name, localSheetId: 0, value })),
  });
}

const projected = (doc: SheetDoc) => projectSheetDoc(doc, { textRooms: true });

interface Word {
  readonly text: string;
  readonly x: number;
  readonly y: number;
  readonly width: number;
}

interface Page {
  readonly words: ReadonlyArray<Word>;
  readonly lines: ReadonlyArray<TextLineItem>;
  readonly rules: ReadonlyArray<BorderItem>;
  /** From where to where across the page the yellow ground of its cells reaches. */
  readonly ground: readonly [number, number] | undefined;
}

function pagesOf(bytes: Uint8Array, layoutProfile?: LayoutProfile): Array<Page> {
  const flow = projected(readXlsxToSheetDoc(bytes));
  const laid = layoutStyledDocument(flow.body, {
    ...flowRenderOptions(flow),
    registry: FontRegistry.fromBytes(FONTS),
    ...(layoutProfile ? { layoutProfile } : {}),
  });
  return laid.pages.map(({ commands }) => {
    const lines = commands.filter((c): c is TextLineItem => c.type === 'line' && !c.unseen);
    const words = lines.flatMap((item) => {
      const places = tokenPlaces(item.line);
      return item.line.tokens.flatMap(
        (t, i): Array<Word> =>
          t.kind === 'text' && t.text.trim() !== ''
            ? [{ text: t.text, x: item.originX + places[i]!, y: item.baselineY, width: t.widthPt }]
            : [],
      );
    });
    const fills = commands.filter((c): c is FillItem => c.type === 'fill');
    return {
      words,
      lines,
      rules: commands.filter((c): c is BorderItem => c.type === 'border'),
      ground:
        fills.length > 0
          ? [Math.min(...fills.map((f) => f.x)), Math.max(...fills.map((f) => f.x + f.width))]
          : undefined,
    };
  });
}

const says = (page: Page | undefined): string => (page?.words ?? []).map((w) => w.text).join(' ');

/** How wide the first columns of a book are, and how high its first rows. */
const widthOf = (bytes: Uint8Array, columns: number): number => {
  const [body] = projected(readXlsxToSheetDoc(bytes)).body;
  if (body?.kind !== 'table') throw new Error('no grid');
  const { grid } = body.table;
  const first =
    body.table.properties.alignment === 'right' ? grid.slice(-columns) : grid.slice(0, columns);
  return first.reduce((sum, w) => sum + w, 0);
};
const ROW_PT = 15;

/**
 * The pages of a book cut after so many columns and rows, each word of them held
 * against the same book on one page: a word is where it stands there, and on a
 * page if and only if some of it stands in the page's part of the sheet.
 */
function cutPages(whole: Book, columns: number, rows = 0, profile?: LayoutProfile): Array<Page> {
  const bytes = book(whole);
  const [all] = pagesOf(bytes, profile);
  const pages = pagesOf(
    book({
      ...whole,
      more: {
        ...whole.more,
        ...(columns > 0 ? { colBreaks: [columns] } : {}),
        ...(rows > 0 ? { rowBreaks: [rows] } : {}),
      },
    }),
    profile,
  );
  // The first cell of every book holds an "a"; Excel's own margin over it is 54 pt.
  const [left, top] = [all!.words.find((w) => w.text === 'a')!.x - 1.5, 54];
  const side = columns > 0 ? widthOf(bytes, columns) : 0;
  // Turned round, the sheet stands against the right margin, its first column there.
  const isTurned = whole.more?.rightToLeft === true;
  const right = left + widthOf(bytes, 1);
  const foot = rows * ROW_PT;
  expect(pages).toHaveLength((columns > 0 ? 2 : 1) * (rows > 0 ? 2 : 1));
  for (const [i, page] of pages.entries()) {
    // Down, then over.
    const down = rows > 0 && i % 2 === 1 ? foot : 0;
    const isOver = columns > 0 && i >= (rows > 0 ? 2 : 1);
    const over = !isOver ? 0 : isTurned ? -side : side;
    const place = ({ text, x, y }: Word, dx = 0, dy = 0): string =>
      `${text} ${(x + dx).toFixed(1)} ${(y + dy).toFixed(1)}`;
    const shows = page.words.map((w) => place(w, over, down));
    const [x0, x1] = !columns
      ? [-Infinity, Infinity]
      : isTurned
        ? [isOver ? -Infinity : right - side, isOver ? right - side : Infinity]
        : [isOver ? left + side : -Infinity, isOver ? Infinity : left + side];
    const [y0, y1] = [top + down, down || !rows ? Infinity : top + foot];
    // How much of a word, its letters about 8 pt high, stands in the page's part.
    const within = (w: Word): number =>
      Math.min(
        Math.min(w.x + w.width, x1) - Math.max(w.x, x0),
        Math.min(w.y, y1) - Math.max(w.y - 8, y0),
      );
    const is = all!.words.filter((w) => within(w) > 2).map((w) => place(w));
    const may = all!.words.filter((w) => within(w) > -2).map((w) => place(w));
    expect(shows).toEqual(expect.arrayContaining(is));
    expect(may).toEqual(expect.arrayContaining(shows));
  }
  return pages;
}

describe('words that run on over a page’s side', () => {
  const beside: Cells = { A2: ['a', XF.plain], H2: ['h', XF.plain] };

  it('are on both pages, each with those that show on it', () => {
    const pages = cutPages({ cells: { ...beside, C1: [NUMBERS, XF.plain] } }, 4);
    expect(pages.map(says)).toEqual([
      'one two three four five a',
      'five six seven eight nine ten eleven twelve h',
    ]);
  });

  it('run back on to the page before as well', () => {
    const pages = cutPages({ cells: { ...beside, F1: [NUMBERS, XF.right] } }, 4);
    expect(pages.map(says)).toEqual([
      'one two three four five six seven eight nine a',
      'nine ten eleven twelve h',
    ]);
  });

  it('run out on both sides of a centred cell', () => {
    const pages = cutPages({ cells: { ...beside, D1: [NUMBERS, XF.centre] } }, 4);
    expect(pages.map(says)).toEqual([
      'one two three four five six seven eight a',
      'eight nine ten eleven twelve h',
    ]);
  });

  it('stop on the next page at a cell that holds something', () => {
    const cells: Cells = { ...beside, C1: [NUMBERS, XF.plain], F1: ['stop', XF.plain] };
    const pages = pagesOf(book({ cells, more: { colBreaks: [4] } }));
    expect(pages.map(says)).toEqual([
      'one two three four five a',
      'five six seven eight nine ten eleven twelve stop h',
    ]);
  });
});

describe('a merged cell over a page’s edge', () => {
  it('leave the rule at the edge of a page they stop just short of', () => {
    // Four columns are 192 pt wide: words of 185 pt end in them, and those of 297 do not.
    const leftRules = (text: string): Array<number> => {
      const cells: Cells = { A2: [text, XF.plain], E2: [null, XF.box] };
      const [first, second] = pagesOf(book({ cells, more: { colBreaks: [4] } }));
      const last = first!.words[first!.words.length - 1]!;
      const edge = first!.words[0]!.x - 1.5 + widthOf(book({ cells }), 4);
      const shown = second!.rules.filter((r) => r.side === 'left' && r.borderSizePt > 0);
      return [Math.sign(edge - last.x - last.width), shown.length];
    };
    expect(leftRules('one two three four five six seven eight')).toEqual([1, 1]);
    expect(leftRules(NUMBERS)).toEqual([-1, 0]);
  });

  it('is the same turned round in a sheet that reads from the right', () => {
    const cells: Cells = {
      A1: ['a', XF.plain],
      C1: [NUMBERS, XF.right],
      B3: ['one two three', XF.boxCentre],
      B5: [NUMBERS, XF.box],
    };
    const sheet: Book = { cells, merges: ['B3:F3', 'B5:F7'], more: { rightToLeft: true } };
    expect(cutPages(sheet, 4).map(says)).toEqual([
      'nine ten eleven twelve a one two three five six seven eight nine ten',
      'one two three four five six seven eight nine one one two three four five eleven twelve',
    ]);
  });

  it('has its ground up to the edge and no rule at it', () => {
    const cells: Cells = { A1: ['a', XF.plain], C5: [NUMBERS, XF.box] };
    const more = { colBreaks: [4], rowBreaks: [7] };
    const pages = pagesOf(book({ cells, merges: ['C5:F10'], more }));
    const sides = pages.map(({ rules }) =>
      [...new Set(rules.filter((r) => r.borderSizePt > 0).map((r) => r.side))].sort().join(' '),
    );
    expect(sides).toEqual(['left top', 'bottom left', 'right top', 'bottom right']);
    // Columns C and D of page one, E and F of page two, each 48 pt wide.
    expect(pages.map((p) => p.ground?.map((x) => x.toFixed(1)))).toEqual([
      ['146.4', '242.4'],
      ['146.4', '242.4'],
      ['50.4', '146.4'],
      ['50.4', '146.4'],
    ]);
  });

  it('is set in the same place under repeated title rows, and shows of itself what they do', () => {
    const cells: Cells = {
      A1: ['a', XF.plain],
      B1: ['one two', XF.boxBottom],
      C2: [NUMBERS, XF.boxMiddle],
      A12: ['z', XF.plain],
    };
    const sheet: Book = {
      cells,
      merges: ['B1:B3', 'C2:C10'],
      names: { '_xlnm.Print_Titles': 'S!$1:$3' },
    };
    const pages = pagesOf(book({ ...sheet, more: { rowBreaks: [6] } }));
    const heights = pages.map((p) => p.words.map((w) => `${w.text} ${w.y.toFixed(1)}`));
    const titles = ['a 66.8', 'one 96.8', 'two 96.8', 'one 88.1', 'two 88.1', 'three 101.3'];
    // "eight" would stand 13.2 pt under "seven", had the page not ended there.
    expect(heights).toEqual([
      [...titles, 'four 114.5', 'five 114.5', 'six 127.7', 'seven 140.9'],
      [
        ...titles,
        ...['eight 109.1', 'nine 122.3', 'ten 122.3', 'eleven 135.5', 'twelve 148.7', 'z 186.8'],
      ],
    ]);
  });

  it('shows the part of it a print area holds', () => {
    const cells: Cells = {
      A5: ['left one two three', XF.boxCentre],
      C9: ['right one two three', XF.boxCentre],
      D1: ['head one two three four', XF.box],
      B7: [NUMBERS, XF.box],
    };
    const merges = ['A5:C5', 'C9:F9', 'D1:D4', 'B7:B12'];
    const names = { '_xlnm.Print_Area': 'S!$B$2:$D$10' };
    const pages = pagesOf(book({ cells, merges, names }));
    // Neither "head" over the area nor "left" beside it, and no "two three" of the
    // last; "seven" is the last whole line over row 11.
    expect(pages.map(says)).toEqual([
      'one two three four one two three one two three four five six seven right one',
    ]);
  });

  it('keeps the rows its words stand in, with nothing else in them', () => {
    const cells: Cells = { A1: ['a', XF.plain], B3: ['one two three four', XF.plain] };
    const pages = cutPages({ cells, merges: ['B3:D10'] }, 2);
    expect(pages.map(says)).toEqual(['a one two three', 'three four']);
  });

  it('ends where the memory guard stops the sheet, its words with it', () => {
    // 16 384 columns by the 61 rows a million cells hold; the words stand in the last.
    const pages = pagesOf(book({ cells: { A1: ['a', XF.plain] }, merges: ['A1:XFD1048576'] }));
    expect(pages.map(says)).toEqual(['', 'a']);
  }, 60_000);

  it('is on neither page for an output that has none', () => {
    const cells: Cells = { C1: [NUMBERS, XF.plain], C5: [NUMBERS, XF.box] };
    const doc = readXlsxToSheetDoc(book({ cells, merges: ['C5:F10'], more: { colBreaks: [4] } }));
    const cuts = (options: Parameters<typeof projectSheetDoc>[1]): number =>
      projectSheetDoc(doc, options).body.flatMap((el) =>
        el.kind === 'table'
          ? el.table.rows.flatMap((r) => r.cells.filter((c: TableCell) => c.properties.cut))
          : [],
      ).length;
    expect([cuts({}), cuts({ textRooms: true, screen: true }), cuts({ textRooms: true })]).toEqual([
      0, 0, 4,
    ]);
  });

  it('is cut alike by LibreOffice', () => {
    const cells: Cells = {
      A1: ['a', XF.plain],
      C1: [NUMBERS, XF.plain],
      B4: [NUMBERS, XF.boxMiddle],
      D4: [NUMBERS, XF.boxBottom],
    };
    cutPages({ cells, merges: ['B4:B11', 'D4:F11'] }, 4, 6, 'libreoffice');
  });

  it('has its words over the side as set in its whole width', () => {
    const cells: Cells = {
      A1: ['a', XF.plain],
      B3: ['one two three', XF.boxCentre],
      B5: [NUMBERS, XF.box],
    };
    const pages = cutPages({ cells, merges: ['B3:F3', 'B5:F7'] }, 4);
    expect(pages.map(says)).toEqual([
      'a one two three one two three four five six seven eleven twelve',
      'three seven eight nine ten',
    ]);
  });

  it('has them over the foot as set in its whole height', () => {
    const cells: Cells = {
      A1: ['a', XF.plain],
      A12: ['z', XF.plain],
      B4: [NUMBERS, XF.box],
      C4: ['one two three four', XF.boxMiddle],
      D4: ['one two three four', XF.boxBottom],
    };
    const pages = cutPages({ cells, merges: ['B4:B11', 'C4:C11', 'D4:D11'] }, 0, 6);
    expect(pages.map(says)).toEqual([
      'a one two three four five six two',
      'six seven eight nine ten eleven twelve one two three four one two three four z',
    ]);
  });

  it('is on all four pages over both', () => {
    const words = Array.from({ length: 40 }, (_, i) => `w${i + 1}`).join(' ');
    const cells: Cells = { A1: ['a', XF.plain], C5: [words, XF.boxMiddle] };
    const pages = cutPages({ cells, merges: ['C5:F10'] }, 4, 7);
    expect(pages.map(says)).toEqual([
      'a w1 w2 w3 w4 w5 w6 w11 w12 w13 w14 w15 w19 w20 w21 w22 w23',
      'w19 w20 w21 w22 w23 w27 w28 w29 w30 w31 w35 w36 w37 w38 w39',
      'w6 w7 w8 w9 w10 w15 w16 w17 w18 w23 w24 w25 w26',
      'w23 w24 w25 w26 w31 w32 w33 w34 w39 w40',
    ]);
  });
});

describe('the page of an output', () => {
  const cells: Cells = {
    C1: [NUMBERS, XF.plain],
    A2: ['a', XF.plain],
    B4: [COLOURS, XF.box],
  };
  const bytes = book({ cells, merges: ['B4:B11'], more: { colBreaks: [4], rowBreaks: [6] } });

  it('has in a PDF’s text the words it shows', async () => {
    const pdf = await Ream.parse(bytes).convert('pdf', { fonts: FONTS });
    const file = PdfFile.parse(pdf);
    const pages = file.pages().map((page) =>
      extractPageText(file, page)
        .map((run) => run.text)
        .join(' ')
        .replace(/ +/g, ' '),
    );
    expect(pages).toEqual([
      // The foot goes through "grey", so it is on both pages.
      'one two three four five a red green blue pink grey',
      'grey black white brown',
      'five six seven eight nine ten eleven twelve',
    ]);
  });

  it('is none in an SVG, which has the sheet whole and every word once', async () => {
    const svg = new TextDecoder().decode(await Ream.parse(bytes).convert('svg', { fonts: FONTS }));
    const words = [...svg.matchAll(/<text[^>]*>(.*?)<\/text>/gs)].map(([, inner]) =>
      inner!.replace(/<[^>]*>/g, '').trim(),
    );
    expect(words.join(' ')).toBe(`${NUMBERS} a ${COLOURS}`);
  });
});
