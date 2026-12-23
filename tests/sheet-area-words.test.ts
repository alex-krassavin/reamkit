// A print area cuts its part out of the sheet as the sheet stands: words that run
// on from a cell beside it stand in it as far as they come (Excel for Mac, our
// probe lng1, sheet "area"). They were left out.

import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildXlsx } from './fixtures/build-xlsx';
import type { XlsxCellSpec } from './fixtures/build-xlsx';
import type { PageItem } from '@/layout/page-doc';
import { flowRenderOptions } from '@/core/converter/project';
import { FontRegistry } from '@/core/font';
import { projectSheetDoc } from '@/excel/sheet-to-flow';
import { readXlsxToSheetDoc } from '@/excel/xlsx-reader';
import { layoutStyledDocument } from '@/layout/styled-layout';
import { tokenPlaces } from '@/layout/line-paint';

const FONTS = {
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Arimo-Regular.ttf')),
};
const aligned = (alignment: string): string =>
  `<xf fillId="0" applyAlignment="1"><alignment ${alignment}/></xf>`;
const STYLES =
  '<fonts count="1"><font><sz val="11"/><name val="Arial"/></font></fonts>' +
  '<fills count="3"><fill/><fill><patternFill patternType="gray125"/></fill>' +
  '<fill><patternFill patternType="solid"><fgColor rgb="FFFFFF99"/></patternFill></fill></fills>' +
  '<borders count="1"><border/></borders><cellStyleXfs count="1"><xf/></cellStyleXfs>' +
  `<cellXfs count="5"><xf/>${aligned('horizontal="right"')}${aligned('horizontal="center"')}` +
  `${aligned('wrapText="1"')}<xf fillId="2" applyFill="1"/></cellXfs>`;
const [RIGHT, CENTER, WRAPS, YELLOW] = [1, 2, 3, 4];

type Cell = string | XlsxCellSpec | null;
const LONG = 'one two three four five six seven eight nine ten';
/** A row of `count` cells, those named in it by their letter. */
const row = (cells: Readonly<Record<string, Cell>>, count = 8): Array<Cell> =>
  Array.from({ length: count }, (_, c) => cells[String.fromCharCode(65 + c)] ?? null);

/** The pages of a sheet, its columns 74 points each and six of them to the page. */
function pagesOf(
  rows: ReadonlyArray<ReadonlyArray<Cell>>,
  area?: string,
  sheet: object = {},
): Array<Array<PageItem>> {
  const flow = projectSheetDoc(
    readXlsxToSheetDoc(
      buildXlsx({
        sheets: [
          {
            name: 'S',
            rows: rows.map((cells) => [...cells]),
            columns: [{ min: 1, max: 40, widthChars: 13 }],
            ...sheet,
          },
        ],
        stylesXml: STYLES,
        ...(area
          ? { definedNames: [{ name: '_xlnm.Print_Area', localSheetId: 0, value: `S!${area}` }] }
          : {}),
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

/** Where each word a page shows begins, the grid's own left edge at nought. */
function placesOf(page: ReadonlyArray<PageItem>): Record<string, number> {
  const words = page.flatMap((item) => {
    if (item.type !== 'line') return [];
    const places = tokenPlaces(item.line);
    const { x: from, width } = item.clip ?? { x: 0, width: Infinity };
    return item.line.tokens.flatMap((t, i): Array<[string, number]> => {
      if (t.kind !== 'text' || t.text.trim() === '') return [];
      const x = item.originX + places[i]!;
      const isSeen = x < from + width && x + t.widthPt > from;
      return isSeen ? [[t.text, Math.round(x - LEFT)]] : [];
    });
  });
  return Object.fromEntries(words);
}
/** A narrow margin's 0.7 inches, and how wide a column is. */
const LEFT = 50.4;
const COLUMN = 78;

/** The same with every place moved by some columns. */
const moved = (places: Readonly<Record<string, number>>, columns: number): Record<string, number> =>
  Object.fromEntries(Object.entries(places).map(([word, x]) => [word, x + columns * COLUMN]));
/** The words of `places` that a page shows, where they stand on it. */
const shownOf = (
  places: Readonly<Record<string, number>>,
  words: ReadonlyArray<string>,
): Record<string, number> => Object.fromEntries(words.map((word) => [word, places[word]!]));

describe('words that run into a print area', () => {
  it('stand in it where they do on the sheet, those before its edge left out', () => {
    const rows = [row({ A: LONG }), row({ B: 'own' })];
    const whole = placesOf(pagesOf(rows)[0]!);
    // "four" is cut by the edge.
    const rest = ['four', 'five', 'six', 'seven', 'eight', 'nine', 'ten', 'own'];
    expect(placesOf(pagesOf(rows, '$B$1:$F$2')[0]!)).toEqual(shownOf(moved(whole, -1), rest));
  });

  it('come from the right too, of a cell set at its right or centred', () => {
    const rows = [
      row({ F: { value: 'red green blue white black brown', styleIndex: RIGHT } }),
      row({ F: { value: 'uno due tre quattro cinque sei sette', styleIndex: CENTER } }),
      row({ B: 'own' }),
    ];
    const whole = placesOf(pagesOf(rows)[0]!);
    const cut = placesOf(pagesOf(rows, '$B$1:$E$3')[0]!);
    expect(Object.keys(cut)).toEqual(['red', 'green', 'blue', 'white', 'uno', 'due', 'tre', 'own']);
    expect(cut).toEqual(shownOf(moved(whole, -1), Object.keys(cut)));
  });

  it('go on over the pages of the area', () => {
    const words = Array.from({ length: 90 }, (_, i) => `w${String(i)}`).join(' ');
    const pages = pagesOf([row({ A: words }, 12), row({ B: 'own', L: 'end' }, 12)], '$B$1:$L$2');
    const [first, second] = pages.map(placesOf);
    expect(pages).toHaveLength(2);
    expect(Object.keys(first!)).toContain('w20');
    expect(Object.keys(second!)).toContain('w40');
    expect(Object.keys(second!)).toContain('end');
    expect(Object.keys(second!)).not.toContain('w5');
  });

  it('end at the first cell with something in it, on both sides of the edge', () => {
    const own = row({ C: 'own' });
    const inArea = pagesOf([row({ A: LONG, C: 'stop' }), own], '$B$1:$F$2')[0]!;
    expect(Object.keys(placesOf(inArea))).toEqual(['four', 'five', 'six', 'seven', 'stop', 'own']);
    const before = pagesOf([row({ A: LONG, B: 'stop' }), own], '$C$1:$F$2')[0]!;
    expect(Object.keys(placesOf(before))).toEqual(['own']);
  });

  it('are none of a number, of a cell that wraps, or of one too far away', () => {
    const rows = [
      row({ A: { value: 1234567890123 } }),
      row({ A: { value: LONG, styleIndex: WRAPS } }),
      row({ A: 'short' }),
      row({ C: 'own' }),
    ];
    expect(Object.keys(placesOf(pagesOf(rows, '$B$1:$F$4')[0]!))).toEqual(['own']);
  });

  it('stand on the fill of the cell of the area they run over', () => {
    const rows = [row({ A: LONG, B: { value: null, styleIndex: YELLOW } }), row({ C: 'own' })];
    const page = pagesOf(rows, '$B$1:$F$2')[0]!;
    expect(Object.keys(placesOf(page))).toContain('four');
    expect(page.filter((item) => item.type === 'fill')).toHaveLength(1);
  });

  it('pass over a hidden column, and are none of a hidden row', () => {
    const columns = [
      { min: 1, max: 1, widthChars: 13 },
      { min: 2, max: 2, widthChars: 13, hidden: true },
      { min: 3, max: 40, widthChars: 13 },
    ];
    const rows = [row({ A: LONG }), row({ D: 'own' })];
    const seen = pagesOf(rows, '$C$1:$F$2', { columns })[0]!;
    expect(placesOf(seen)).toMatchObject({ four: 71 - COLUMN, ten: 213 - COLUMN });
    const rowHeights = [{ row: 0, heightPt: 15, hidden: true }];
    const none = pagesOf(rows, '$C$1:$F$2', { rowHeights })[0]!;
    expect(Object.keys(placesOf(none))).toEqual(['own']);
  });

  it('come from the right of a sheet that reads from there', () => {
    const rows = [row({ A: { value: LONG, styleIndex: RIGHT } }), row({ C: 'own' })];
    const whole = placesOf(pagesOf(rows, undefined, { rightToLeft: true })[0]!);
    const cut = placesOf(pagesOf(rows, '$B$1:$F$2', { rightToLeft: true })[0]!);
    const seen = ['one', 'two', 'three', 'four', 'five', 'six', 'seven', 'own'];
    expect(cut).toEqual(shownOf(moved(whole, 1), seen));
  });
});
