// §18.8.1 `textRotation` — a worksheet cell's text at an angle: where it stands,
// how it wraps and is cut, and the cells that lean with it. The coordinates and
// rules are Excel for Mac's own PDF of our probes trA to trD (2026-12-23).

import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';
import { unzipSync } from 'fflate';

import { buildXlsx } from './fixtures/build-xlsx';
import type { BorderItem, FillItem, PageItem, ShapeItem, TextLineItem } from '@/layout/page-doc';
import type { ParagraphProperties, TableCell } from '@/core/document-model';
import type { XlsxCellSpec } from './fixtures/build-xlsx';
import { cutOutline, leanOf, placeTurned, turnedHeight, turnedMeasure } from '@/layout/turned-cell';
import { flowRenderOptions } from '@/core/converter/project';
import { FontRegistry } from '@/core/font';
import { layoutStyledDocument } from '@/layout/styled-layout';
import { placeSlant } from '@/html/turned-cell';
import { Ream } from '@/core/converter/ream';

const ACROSS = ['left', 'center', 'right'] as const;
const DOWN = ['top', 'center', 'bottom'] as const;
type Table = ReadonlyArray<readonly [number, ReadonlyArray<readonly [number, number]>]>;

// Where Excel begins the baseline of "H13H", 26 px long in Arial 10, in a cell
// 63 px wide and 79 high: for each angle, by the horizontal alignment and by the
// vertical one within it, right of the cell's left edge and down from its top.
// prettier-ignore
const UPRIGHT: Table = [
  [15, [[4.3, 17.7], [4.3, 46.7], [4.3, 75.7], [19.3, 17.7], [19.3, 46.7], [19.3, 75.7], [35.3, 17.7], [35.3, 46.7], [35.3, 75.7]]],
  [45, [[8.4, 27.4], [8.4, 51.4], [8.4, 76.4], [23.4, 27.4], [23.4, 51.4], [23.4, 76.4], [39.4, 27.4], [39.4, 51.4], [39.4, 76.4]]],
  [75, [[10.7, 29.3], [10.7, 52.3], [10.7, 76.3], [30.7, 29.3], [30.7, 52.3], [30.7, 76.3], [50.7, 29.3], [50.7, 52.3], [50.7, 76.3]]],
  [90, [[11, 28], [11, 52], [11, 77], [34, 28], [34, 52], [34, 77], [57, 28], [57, 52], [57, 77]]],
  [-15, [[2.7, 10.7], [2.7, 39.7], [2.7, 68.7], [17.7, 10.7], [17.7, 39.7], [17.7, 68.7], [33.7, 10.7], [33.7, 39.7], [33.7, 68.7]]],
  [-45, [[3.6, 9.4], [3.6, 33.4], [3.6, 58.4], [18.6, 9.4], [18.6, 33.4], [18.6, 58.4], [34.6, 9.4], [34.6, 33.4], [34.6, 58.4]]],
  [-75, [[4.3, 4.3], [4.3, 27.3], [4.3, 51.3], [24.3, 4.3], [24.3, 27.3], [24.3, 51.3], [44.3, 4.3], [44.3, 27.3], [44.3, 51.3]]],
  [-90, [[4, 2], [4, 26], [4, 51], [27, 2], [27, 26], [27, 51], [50, 2], [50, 26], [50, 51]]],
];

// The same for "A01", 19 px long, in cells of 46 by 60 px that lean.
// prettier-ignore
const LEANED: Table = [
  [45, [[52.4, 22.9], [35.4, 39.9], [18.4, 56.9], [63.4, 22.9], [46.4, 39.9], [29.4, 56.9], [75.4, 22.9], [58.4, 39.9], [41.4, 56.9]]],
  [60, [[32.8, 24], [23.8, 40], [14.8, 56], [45.8, 24], [36.8, 40], [27.8, 56], [59.8, 24], [50.8, 40], [41.8, 56]]],
  [-45, [[-43.4, 9.9], [-26.4, 26.9], [-9.4, 43.9], [-31.4, 9.9], [-14.4, 26.9], [2.6, 43.9], [-20.4, 9.9], [-3.4, 26.9], [13.6, 43.9]]],
  [30, [[88.5, 20.3], [57.5, 38.3], [26.5, 56.3], [96.5, 20.3], [65.5, 38.3], [34.5, 56.3], [104.5, 20.3], [73.5, 38.3], [42.5, 56.3]]],
];

const PADS = { padLeft: 2, padRight: 2, padTop: 2, padBottom: 2 };

describe('where turned text stands', () => {
  it('is where Excel sets it, at every angle and alignment', () => {
    for (const [turnDeg, places] of UPRIGHT) {
      for (const [i, [x, y]] of places.entries()) {
        const at = placeTurned(
          [{ widthPt: 26, heightPt: 12, baselinePt: 2.5 }],
          { turnDeg, across: ACROSS[Math.floor(i / 3)]!, down: DOWN[i % 3]! },
          { x0: 0, y0: 0, x1: 63, y1: 79, ...PADS },
        ).origins[0]!;
        const where = `${turnDeg} ${ACROSS[Math.floor(i / 3)]} ${DOWN[i % 3]}`;
        // Excel rounds to whole pixels, on each of the two edges.
        expect(Math.abs(at.x - x), where).toBeLessThan(1.6);
        expect(Math.abs(at.y - y), where).toBeLessThan(1.6);
      }
    }
  });

  it('is between the slanted sides where the cell leans', () => {
    for (const [turnDeg, places] of LEANED) {
      const rad = (turnDeg * Math.PI) / 180;
      for (const [i, [x, y]] of places.entries()) {
        const at = placeTurned(
          [{ widthPt: 19, heightPt: 13, baselinePt: 3.75 }],
          { turnDeg, across: ACROSS[Math.floor(i / 3)]!, down: DOWN[i % 3]!, leans: true },
          { x0: 0, y0: 0, x1: 46, y1: 60, ...PADS },
        ).origins[0]!;
        const where = `${turnDeg} ${ACROSS[Math.floor(i / 3)]} ${DOWN[i % 3]}`;
        const offSlope = (at.x - x) * Math.sin(rad) + (at.y - y) * Math.cos(rad);
        expect(Math.abs(offSlope), where).toBeLessThan(1.6);
        expect(Math.abs(at.y - y), where).toBeLessThan(2.3);
      }
    }
  });

  it('keeps to the foot where the row is too low for it, and to the top read down', () => {
    // Excel's prints of trB: a slant and text read upwards run out over the top.
    const lines = [{ widthPt: 100, heightPt: 12, baselinePt: 3 }];
    const box = { x0: 0, y0: 0, x1: 60, y1: 40, ...PADS };
    for (const down of DOWN) {
      for (const [turnDeg, end] of [
        [90, 38],
        [45, 38],
        [-45, 38],
      ] as const) {
        const at = placeTurned(lines, { turnDeg, across: 'left', down }, box);
        expect(at.y1, `${turnDeg} ${down}`).toBeCloseTo(end, 6);
        expect(at.y0).toBeLessThan(0);
      }
      const at = placeTurned(lines, { turnDeg: -90, across: 'left', down }, box);
      expect(at.y0, down).toBeCloseTo(2, 6);
      expect(at.y1).toBeCloseTo(102, 6);
    }
  });

  it('is as long as the row’s height leaves its own height room for', () => {
    expect(turnedMeasure(40, 12, 90)).toBe(40);
    for (const turn of [20, 45, -60]) {
      const widthPt = turnedMeasure(40, 12, turn);
      expect(turnedHeight([{ widthPt, heightPt: 12, baselinePt: 3 }], turn)).toBeCloseTo(40, 6);
    }
  });

  it('is on a ground whose outline ends at the sheet’s sides', () => {
    const outline = [
      { x: 0, y: 40 },
      { x: 50, y: 40 },
      { x: 10, y: 0 },
      { x: -40, y: 0 },
    ];
    expect(cutOutline(outline, { x0: -100, y0: 0, x1: 100, y1: 40 })).toEqual(outline);
    expect(cutOutline(outline, { x0: 0, y0: 0, x1: 100, y1: 40 })).toEqual([
      { x: 0, y: 40 },
      { x: 50, y: 40 },
      { x: 10, y: 0 },
      { x: 0, y: 0 },
    ]);
    expect(cutOutline(outline, { x0: 200, y0: 0, x1: 300, y1: 40 })).toEqual([]);
  });

  it('is the same in the browser, whose sums leave the length open', () => {
    const [w, size, W, H] = [47, 11, 60, 70];
    const h = size * 1.2;
    for (const turn of [15, 45, 80, -15, -45, -80]) {
      for (const across of ACROSS) {
        for (const down of DOWN) {
          for (const leans of [false, true]) {
            const text = { turn, across, ...(leans ? { leans: true as const } : {}) };
            const frame = { widthPt: W, heightPt: H, padBottomPt: 2, sizePt: size };
            const css = placeSlant(text, down, 2, frame);
            const lines = [w, w].map((widthPt) => ({ widthPt, heightPt: h, baselinePt: 0 }));
            const box = { x0: 0, y0: 0, x1: W + 5, y1: H + 5, ...PADS, padTop: 3, padRight: 3 };
            const page = placeTurned(lines, { turnDeg: turn, across, down, leans }, box);
            const of = (s: { ofLength: number; pt: number }): number => s.ofLength * w + s.pt;
            const height = of(css.height);
            expect(height).toBeCloseTo(turnedHeight(lines, turn), 6);
            const share = ACROSS.indexOf(across) / 2;
            const x =
              2 +
              (leans ? 0 : share * (W - w)) +
              of(css.shift) +
              (css.lifted ? css.lifted.times * Math.max(0, of(css.lifted.over)) : 0);
            const top = 3 + ((H - height) * DOWN.indexOf(down)) / 2;
            const y = turn > 0 ? top + height : top + css.height.pt;
            const what = `${turn} ${across} ${down} ${leans}`;
            expect(x, what).toBeCloseTo(page.origins[0]!.x, 6);
            expect(y, what).toBeCloseTo(page.origins[0]!.y, 6);
            // The second line begins a step along its own direction from below the first.
            const rad = (turn * Math.PI) / 180;
            const [cos, sin] = [Math.cos(rad), Math.sin(rad)];
            const next = [x + css.stagger * cos + h * sin, y - css.stagger * sin + h * cos];
            expect(next[0], what).toBeCloseTo(page.origins[1]!.x, 6);
            expect(next[1], what).toBeCloseTo(page.origins[1]!.y, 6);
          }
        }
      }
    }
  });
});

const FONTS = {
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
};

/** A cell's `<alignment>` and, if it has them, a ground and rules of its own. */
interface Look {
  readonly align: string;
  readonly fill?: true;
  readonly rules?: true;
  readonly format?: number;
}

/** A sheet of one table, each distinct look a style of its own. */
function sheet(
  rows: ReadonlyArray<ReadonlyArray<readonly [string | number, Look?] | null>>,
  heights: ReadonlyArray<number | undefined>,
  extra: Partial<Parameters<typeof buildXlsx>[0]> = {},
): Uint8Array {
  const looks: Array<Look | undefined> = [undefined];
  const styled = rows.map((row) =>
    row.map((c): XlsxCellSpec | null => {
      if (!c) return null;
      const at = looks.indexOf(c[1]);
      const styleIndex = at >= 0 ? at : looks.push(c[1]) - 1;
      return { value: c[0], styleIndex };
    }),
  );
  const side = (name: string, rgb: string): string =>
    `<${name} style="thin"><color rgb="FF${rgb}"/></${name}>`;
  const stylesXml =
    '<fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>' +
    '<fills count="3"><fill/><fill/><fill><patternFill patternType="solid"><fgColor rgb="FFFFFF99"/></patternFill></fill></fills>' +
    `<borders count="2"><border/><border>${side('left', 'FF0000')}${side('right', '0000FF')}` +
    `${side('top', '00AA00')}${side('bottom', '000000')}</border></borders>` +
    `<cellXfs count="${looks.length}">${looks
      .map((l) =>
        l
          ? `<xf numFmtId="${l.format ?? 0}" fontId="0" fillId="${l.fill ? 2 : 0}" borderId="${l.rules ? 1 : 0}" applyNumberFormat="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment ${l.align}/></xf>`
          : '<xf/>',
      )
      .join('')}</cellXfs>`;
  return buildXlsx({
    rows: styled,
    stylesXml,
    rowHeights: heights.flatMap((heightPt, row) =>
      heightPt === undefined ? [] : [{ row, heightPt, customHeight: true }],
    ),
    ...extra,
  });
}

function itemsOf(bytes: Uint8Array, fonts = FONTS): Array<PageItem> {
  const flow = Ream.parse(bytes).flow;
  return layoutStyledDocument(flow.body, {
    ...flowRenderOptions(flow),
    registry: FontRegistry.fromBytes(fonts),
  }).pages.flatMap((p) => p.commands);
}

const textOf = (item: TextLineItem): string =>
  item.line.tokens.map((t) => (t.kind === 'text' ? t.text : '')).join('');

const linesOf = (bytes: Uint8Array, fonts = FONTS): Array<TextLineItem> =>
  itemsOf(bytes, fonts).filter((c): c is TextLineItem => c.type === 'line');

function cellsOf(bytes: Uint8Array): ReadonlyArray<ReadonlyArray<TableCell>> {
  const table = Ream.parse(bytes).flow.body.find((el) => el.kind === 'table');
  if (table?.kind !== 'table') throw new Error('expected a table');
  return table.table.rows.map((r) => r.cells);
}

const htmlOf = async (bytes: Uint8Array): Promise<string> =>
  new TextDecoder().decode(await Ream.parse(bytes).convert('html'));

describe('a worksheet cell with a textRotation', () => {
  it('turns up to 90 degrees up, past it down, and at 255 stacks its letters', () => {
    const turns = [30, 90, 91, 135, 180, 255, 0, 200];
    const row = turns.map((r) => ['a', { align: `textRotation="${r}"` }] as const);
    const cells = cellsOf(sheet([row], [60]))[0]!;
    expect(cells.map((c) => c.properties.turnedText?.turn)).toEqual([
      ...[30, 90, -1, -45, -90, 'stacked'],
      ...[undefined, undefined],
    ]);
    // Its text stays one paragraph, as it reads.
    expect(cells.every((c) => c.content.length === 1)).toBe(true);
  });

  it('has a side of its own for each angle where it states none, a number too', () => {
    for (const value of ['word', 12]) {
      const row = [45, 90, 135, 180, 255].map(
        (r) => [value, { align: `textRotation="${r}"` }] as const,
      );
      const across = cellsOf(sheet([row], [60]))[0]!.map((c) => c.properties.turnedText?.across);
      expect(across).toEqual(['left', 'right', 'right', 'left', 'center']);
    }
  });

  it('leans where it has a ground or a rule, a slant and no merge', () => {
    const slant = 'textRotation="45"';
    const cells = cellsOf(
      sheet(
        [
          [
            ['a', { align: slant }],
            ['b', { align: slant, fill: true }],
            ['c', { align: slant, rules: true }],
            ['d', { align: 'textRotation="90"', fill: true }],
            ['', { align: slant, fill: true }],
            ['e', { align: slant, fill: true }],
            null,
          ],
        ],
        [60],
        { mergeRefs: ['F1:G1'] },
      ),
    )[0]!;
    expect(cells.map((c) => c.properties.turnedText?.leans === true)).toEqual([
      ...[false, true, true, false, false, false],
    ]);
  });

  it('keeps a number on one line, and its indent to the side it is aligned to', () => {
    const wrap = 'textRotation="90" wrapText="1"';
    const cells = cellsOf(
      sheet(
        [
          [
            ['word', { align: wrap }],
            [12, { align: wrap }],
            ['a', { align: 'textRotation="90" horizontal="left" indent="2"' }],
            ['b', { align: 'textRotation="90" horizontal="center" indent="2"' }],
          ],
          [['word', { align: wrap }]],
        ],
        [60, undefined],
      ),
    );
    const texts = cells[0]!.map((c) => c.properties.turnedText);
    expect(texts.map((x) => x?.wraps)).toEqual(['row', undefined, undefined, undefined]);
    expect(cells[1]![0]!.properties.turnedText?.wraps).toBe('cell');
    expect(texts.map((x) => (x?.indent ?? 0) > 0)).toEqual([false, false, true, false]);
    for (const { content } of cells[0]!) {
      const [only] = content;
      const own: ParagraphProperties = only?.kind === 'paragraph' ? only.paragraph.properties : {};
      expect((own.indentLeft ?? 0) + (own.indentRight ?? 0)).toBe(0);
    }
  });

  it('aligns its lines by the end of them the cell’s vertical alignment is at', () => {
    const rows = ['top', 'center', 'bottom'].map((v) =>
      [90, 180, 255, 45].map(
        (r) => ['a', { align: `textRotation="${r}" vertical="${v}" horizontal="right"` }] as const,
      ),
    );
    const sides = cellsOf(sheet(rows, [60, 60, 60])).flatMap((cells) =>
      cells.map(({ content: [only] }) =>
        only?.kind === 'paragraph' ? only.paragraph.properties.alignment : null,
      ),
    );
    expect(sides).toEqual([
      ...['right', 'left', 'left', 'right'],
      ...['center', 'center', 'center', 'right'],
      ...['left', 'right', 'right', 'right'],
    ]);
  });

  it('narrows a number to what its row’s height holds of its own face', () => {
    // Digits of Calibri 11, 5.58 pt each, in the height less a column's padding.
    const up = { align: 'textRotation="90"' };
    const heights = [27.5, 30, 36, 42, undefined];
    const rows = heights.map(() => [[0.123456, up] as const, [123456789, up] as const]);
    const shown = cellsOf(sheet(rows, heights)).map((cells) =>
      cells.map(({ content: [only] }) =>
        only?.kind === 'paragraph' ? only.paragraph.runs[0]?.text : null,
      ),
    );
    expect(shown.map(([n]) => n)).toEqual(['0.12', '0.123', '0.1235', '0.12346', '0.123456']);
    expect(shown.slice(2).map(([, n]) => n)).toEqual(['1E+08', '1.2E+08', '123456789']);
  });

  it('counts a number too long for its row’s height as Excel does', () => {
    const up = { align: 'textRotation="90"' };
    const fixed = { align: 'textRotation="90"', format: 4 };
    const [short, tall] = linesByRow(
      sheet(
        [
          [
            [0.123456, up],
            [1234567.891, fixed],
            [12.5, fixed],
          ],
          [
            [0.123456, up],
            [1234567.891, fixed],
            [12.5, fixed],
          ],
        ],
        [30, 90],
      ),
      3,
    );
    expect(short![0]).toMatch(/^0\.12\d?$/);
    expect(short![1]).toMatch(/^#+$/);
    expect(short![2]).toBe('12.50');
    expect(tall).toEqual(['0.123456', '1,234,567.89', '12.50']);
    // 12345.67 in Calibri 11 is 41.5 pt long; the row has room for 36.
    const [[long]] = linesByRow(sheet([[[12345.67, { ...fixed, format: 2 }]]], [40]), 1) as [
      [string],
    ];
    expect(long).toMatch(/^#+$/);
  });
});

/** The text of each cell, `perRow` to a row, where each is one line. */
function linesByRow(bytes: Uint8Array, perRow: number): Array<Array<string>> {
  const texts = linesOf(bytes).map(textOf);
  return Array.from({ length: texts.length / perRow }, (_, r) =>
    texts.slice(r * perRow, (r + 1) * perRow),
  );
}

describe('turned text on the page', () => {
  it('runs along the height of its row, and wraps there', () => {
    const align = 'textRotation="90" wrapText="1" vertical="bottom" horizontal="left"';
    const lines = linesOf(sheet([[['one two three four', { align }]]], [40]));
    expect(lines.length).toBeGreaterThan(1);
    for (const [i, l] of lines.entries()) {
      expect(l.rotationDeg).toBe(90);
      expect(l.line.contentWidthPt).toBeLessThanOrEqual(37);
      // The next line stands to the right of the one before it, from the same foot.
      if (i > 0) expect(l.originX).toBeGreaterThan(lines[i - 1]!.originX + 10);
      expect(l.baselineY).toBeCloseTo(lines[0]!.baselineY, 6);
    }
  });

  it('makes a row that states no height as tall as itself', () => {
    const row = (align: string) => [['a longer head', { align }] as const, ['x'] as const];
    const heightOf = (align: string): number => {
      const items = linesOf(sheet([row(align), [['under']]], [undefined, undefined]));
      const under = items.find((l) => textOf(l) === 'under')!;
      return under.baselineY - items.find((l) => textOf(l) === 'x')!.baselineY;
    };
    // Rows are aligned to their foot, so the pitch is the lower row's own height.
    expect(heightOf('textRotation="90"')).toBeCloseTo(heightOf('vertical="bottom"'), 1);
    const lengthOf = (align: string): number =>
      linesOf(sheet([row(align)], [undefined])).find((l) => textOf(l) === 'x')!.baselineY;
    const level = lengthOf('vertical="bottom"');
    const [up, half] = [lengthOf('textRotation="90"'), lengthOf('textRotation="45"')];
    expect(up).toBeGreaterThan(level + 40);
    expect(half).toBeGreaterThan(level + 25);
    expect(half).toBeLessThan(up);
  });

  it('is cut at its cell at a quarter turn, and runs on over the next at a slant', () => {
    const long = 'much longer than the row is high';
    const [up, slant] = [90, 45].map(
      (r) =>
        linesOf(
          sheet([[[''], [long, { align: `textRotation="${r}"` }], ['next'], ['end']]], [40]),
        ).find((l) => textOf(l) === long)!,
    );
    expect(up!.clip!.width).toBeLessThan(60);
    expect(up!.clip!.height).toBeCloseTo(40, 6);
    expect(slant!.clip!.width).toBeGreaterThan(3 * up!.clip!.width);
    expect(slant!.clip!.height).toBeCloseTo(40, 6);
    const whole = linesOf(sheet([[['ab', { align: 'textRotation="45"' }]]], [40]))[0]!;
    expect(whole.clip).toBeUndefined();
  });

  it('stacks its letters upright, in columns from left to right where it wraps', () => {
    const lines = linesOf(sheet([[['ab cd', { align: 'textRotation="255" wrapText="1"' }]]], [40]));
    expect(lines.map(textOf).map((t) => t.trim())).toEqual(['a', 'b', 'c', 'd']);
    expect(lines.every((l) => l.rotationDeg === undefined)).toBe(true);
    const [a, b, c, d] = lines;
    expect(b!.baselineY).toBeGreaterThan(a!.baselineY + 10);
    expect(c!.baselineY).toBeCloseTo(a!.baselineY, 6);
    expect(c!.originX).toBeGreaterThan(a!.originX + 10);
    expect(d!.baselineY).toBeCloseTo(b!.baselineY, 6);
    // Each word reads as a word: its first letter carries it.
    const reads = lines.map((l) => l.line.tokens.find((t) => t.kind === 'text' && !t.isSpace));
    expect(reads.map((t) => (t?.kind === 'text' ? t.readsAs : null))).toEqual(['ab', '', 'cd', '']);
  });

  it('sets a letter of Arial 10 under the other every 13 points, as Excel does', () => {
    // Arimo's Windows cell is deeper than Arial's; its line is Arial's own.
    const arimo = {
      regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Arimo-Regular.ttf')),
    };
    const lines = linesOf(sheet([[['abc', { align: 'textRotation="255"' }]]], [60]), arimo);
    const [a, b, c] = lines.map((l) => l.baselineY);
    expect(((b! - a!) * 10) / 11).toBeCloseTo(13.03, 1);
    expect(c! - b!).toBeCloseTo(b! - a!, 6);
  });

  it('keeps the heights a merge’s rows state', () => {
    const look = { align: 'textRotation="255"' };
    const under = (value: string): number =>
      linesOf(
        sheet([[[value, look], ['x']], [null, ['y']], [['under']]], [20, 20, 20], {
          mergeRefs: ['A1:A2'],
        }),
      ).find((l) => textOf(l) === 'under')!.baselineY;
    expect(under('a good deal longer')).toBeCloseTo(under('a'), 6);
  });
});

describe('turned text in its cell', () => {
  const only = (
    align: string,
    value: string | number = 'ab',
    format?: number,
  ): Array<TextLineItem> =>
    linesOf(sheet([[[value, { align, ...(format ? { format } : {}) }]]], [60]));

  it('goes to the side its cell is aligned to, its indent with it', () => {
    const at = (align: string): TextLineItem => only(align)[0]!;
    const up = 'textRotation="90" vertical="bottom"';
    const left = at(`${up} horizontal="left"`);
    const right = at(`${up} horizontal="right"`);
    const centre = at(`${up} horizontal="center"`);
    expect(centre.originX).toBeCloseTo((left.originX + right.originX) / 2, 4);
    expect(at(up).originX).toBeCloseTo(right.originX, 6);
    const step = at(`${up} horizontal="left" indent="1"`).originX - left.originX;
    expect(step).toBeGreaterThan(4);
    expect(at(`${up} horizontal="right" indent="1"`).originX).toBeCloseTo(right.originX - step, 4);
    expect(at(`${up} horizontal="center" indent="1"`).originX).toBeCloseTo(centre.originX, 6);
    // Up and down the cell, by the vertical alignment.
    const high = at('textRotation="90" vertical="top" horizontal="left"');
    const middle = at('textRotation="90" vertical="center" horizontal="left"');
    expect(high.baselineY).toBeLessThan(middle.baselineY - 5);
    expect(middle.baselineY).toBeCloseTo((high.baselineY + left.baselineY) / 2, 4);
  });

  it('stands a stack by both alignments, in the middle where none is stated', () => {
    const at = (align: string): TextLineItem => only(`textRotation="255" ${align}`)[0]!;
    const [left, right] = [at('horizontal="left"'), at('horizontal="right"')];
    expect(right.originX).toBeGreaterThan(left.originX + 20);
    expect(at('').originX).toBeCloseTo((left.originX + right.originX) / 2, 4);
    const [top, middle, foot] = ['top', 'center', 'bottom'].map((v) => at(`vertical="${v}"`));
    expect(top!.baselineY).toBeLessThan(middle!.baselineY - 5);
    expect(middle!.baselineY).toBeCloseTo((top!.baselineY + foot!.baselineY) / 2, 4);
    expect(at('').baselineY).toBeCloseTo(foot!.baselineY, 6);
  });

  it('has the `#` of a number too long in the middle, whatever its side', () => {
    const at = (side: string): TextLineItem =>
      only(`textRotation="90" horizontal="${side}"`, 123456789012, 4)[0]!;
    expect(textOf(at('left'))).toMatch(/^#+$/);
    expect(at('left').originX).toBeCloseTo(at('right').originX, 6);
  });

  it('wraps in a row of no height as short as its lines still stand abreast', () => {
    const align = 'textRotation="90" wrapText="1" horizontal="left"';
    const lines = linesOf(sheet([[['some words that go on', { align }]]], [undefined]));
    const pitch = lines[1]!.originX - lines[0]!.originX;
    // As many as the default column holds, 48 pt less its insets.
    expect(lines).toHaveLength(Math.floor(45 / pitch));
    expect(lines.every((l) => l.clip === undefined)).toBe(true);
    // A slant is one line there.
    const slant = 'textRotation="45" wrapText="1"';
    expect(linesOf(sheet([[['some words that', { align: slant }]]], [undefined]))).toHaveLength(1);
  });
});

describe('a cell that leans with its text', () => {
  const lean = { align: 'textRotation="45"', fill: true, rules: true } as const;
  const book = (first: ReadonlyArray<readonly [string, Look?]>): Uint8Array =>
    sheet([[...first, ['next'], ['end'], ['last']]], [40]);

  it('has its ground and its sides along the slope, as far as the sheet goes', () => {
    const items = itemsOf(book([['head', lean]]));
    const fill = items.find((c): c is FillItem => c.type === 'fill')!;
    const off = leanOf(40, 45);
    expect(off).toBeCloseTo(40, 6);
    const [a, b, c, d] = fill.outline!;
    expect(b!.x - a!.x).toBeCloseTo(c!.x - d!.x, 6);
    expect(d!.x - a!.x).toBeCloseTo(off, 6);
    expect(a!.y - d!.y).toBeCloseTo(40, 6);
    expect([fill.x, fill.width]).toEqual([a!.x, expect.closeTo(c!.x - a!.x, 6)]);
    const sides = items.filter((i): i is ShapeItem => i.type === 'shape');
    expect(sides.map((s) => s.shape.stroke?.colorHex)).toEqual(['FF0000', '0000FF']);
    // Its top goes with the slope; its foot stays.
    const rules = items.filter((i): i is BorderItem => i.type === 'border');
    const at = (hex: string): BorderItem => rules.find((r) => r.borderColorHex === hex)!;
    expect(at('00AA00').x - at('000000').x).toBeCloseTo(off, 6);
    expect(rules.some((r) => r.borderColorHex === 'FF0000')).toBe(false);
  });

  it('is cut at the sheet’s left edge, where it leans out over it', () => {
    const items = itemsOf(book([['head', { ...lean, align: 'textRotation="135"' }]]));
    const fill = items.find((c): c is FillItem => c.type === 'fill')!;
    const left = linesOf(book([['level']]))[0]!.originX;
    for (const p of fill.outline!) expect(p.x).toBeGreaterThanOrEqual(left - 3);
    expect(fill.outline!.length).toBeGreaterThanOrEqual(3);
  });

  it('shares one rule with the next that leans', () => {
    const items = itemsOf(
      book([
        ['one', lean],
        ['two', lean],
      ]),
    );
    const sides = items.filter((i): i is ShapeItem => i.type === 'shape');
    expect(sides.map((s) => s.shape.stroke?.colorHex)).toEqual(['FF0000', '0000FF', '0000FF']);
  });

  it('has no upright rule on its own edges, whichever way it leans', () => {
    for (const angle of [45, 135]) {
      const items = itemsOf(book([[''], ['head', { ...lean, align: `textRotation="${angle}"` }]]));
      const upright = items.filter((i) => i.type === 'border' && /left|right/.test(i.side));
      expect(upright).toEqual([]);
    }
  });

  it('has a ground of its own in each row', () => {
    const items = itemsOf(
      sheet(
        [
          [['one', lean], ['a']],
          [['two', lean], ['b']],
        ],
        [40, 40],
      ),
    );
    const fills = items.filter((i): i is FillItem => i.type === 'fill');
    expect(fills.map((f) => Math.round(f.height))).toEqual([40, 40]);
    expect(fills.every((f) => f.outline?.length === 4)).toBe(true);
  });

  it('covers the rules it runs over, and no words', () => {
    const boxed = { align: 'vertical="bottom"', rules: true } as const;
    const items = itemsOf(
      sheet(
        [
          [
            ['head', lean],
            ['next', boxed],
            ['under', boxed],
            ['end', boxed],
          ],
        ],
        [60],
      ),
    );
    const upright = (item: PageItem): boolean =>
      item.type === 'border' && (item.side === 'left' || item.side === 'right');
    const wordAt = (word: string): TextLineItem =>
      items.find((i): i is TextLineItem => i.type === 'line' && textOf(i) === word)!;
    const xs = items.filter(upright).map((r) => {
      const b = r as BorderItem;
      return b.side === 'left' ? b.x : b.x + b.width;
    });
    const hasRuleBefore = (word: string): boolean =>
      xs.some((x) => Math.abs(x - wordAt(word).originX) < 4);
    // The slope runs 60 pt on past the head's own 48: over the next edge, not the last.
    expect(['next', 'under', 'end'].map(hasRuleBefore)).toEqual([false, false, true]);
    const order = items.map((i) => (i.type === 'line' ? textOf(i) : i.type));
    expect(order.indexOf('fill')).toBeLessThan(order.indexOf('next'));
  });

  it('is a polygon in SVG and a path in PDF', async () => {
    const doc = Ream.parse(book([['head', lean]]));
    const svg = new TextDecoder().decode(await doc.convert('svg', { fonts: FONTS }));
    expect(svg).toMatch(/<polygon points="[^"]+" fill="#FFFF99"\/>/);
    const { losses } = await doc.convertWithReport('pdf', { fonts: FONTS });
    expect(losses).toEqual([]);
  });
});

describe('turned text in other formats', () => {
  it('is set by a writing mode in HTML at a quarter turn and in a stack', async () => {
    const html = await htmlOf(
      sheet(
        [
          [
            ['up', { align: 'textRotation="90"' }],
            ['down', { align: 'textRotation="180"' }],
            ['pile', { align: 'textRotation="255"' }],
          ],
        ],
        [60],
      ),
    );
    const styleOf = (word: string): string => {
      const before = html.slice(0, html.indexOf(`>${word}<`));
      return before.slice(before.lastIndexOf('<td'));
    };
    expect(styleOf('up')).toContain('writing-mode:vertical-rl');
    expect(styleOf('up')).toContain('rotate(180deg)');
    expect(styleOf('down')).toContain('writing-mode:vertical-rl');
    expect(styleOf('down')).not.toContain('rotate(');
    expect(styleOf('pile')).toContain('text-orientation:upright');
    // The row keeps its height.
    expect(styleOf('up')).toMatch(/height:5\d(\.\d+)?pt/);
  });

  it('is a rotated line in HTML at a slant, its leaned ground behind the words', async () => {
    const lean = { align: 'textRotation="45"', fill: true, rules: true } as const;
    const html = await htmlOf(sheet([[['head', lean], ['next']]], [40]));
    expect(html).toContain('rotate(-45deg)');
    expect(html).toMatch(/z-index:-1;[^"]*skewX\(-45deg\)[^"]*background-color:#FFFF99/);
    expect(html).not.toMatch(/<td[^>]*background-color:#FFFF99/);
    const level = await htmlOf(sheet([[['head', { align: 'vertical="top"', fill: true }]]], [40]));
    expect(level).toMatch(/<td[^>]*background-color:#FFFF99/);
    // Nothing leaned stands past the sheet's own sides, or over them.
    expect(html).toMatch(/<table[^>]*clip-path:inset\(/);
    expect(level).not.toContain('clip-path');
  });

  it('goes over the white ground of the next cell in a frozen row', async () => {
    const slant = { align: 'textRotation="45"' };
    const html = await htmlOf(
      sheet(
        [
          [
            ['one', slant],
            ['two', slant],
          ],
          [['a'], ['b']],
        ],
        [40, 20],
        {
          freeze: { rows: 1 },
        },
      ),
    );
    const levels = [...html.matchAll(/position:sticky[^"]*z-index:(\d+)/g)].map((m) =>
      Number(m[1]),
    );
    expect(levels[0]).toBeGreaterThan(levels[1]!);
  });

  it('is a turned cell in a Word table at a quarter, and level otherwise', async () => {
    const doc = Ream.parse(
      sheet(
        [
          [
            ['up', { align: 'textRotation="90" horizontal="left"' }],
            ['down', { align: 'textRotation="180" horizontal="left"' }],
            ['slant', { align: 'textRotation="45" horizontal="center"' }],
          ],
        ],
        [60],
      ),
    );
    const { bytes, losses } = await doc.convertWithReport('docx');
    const xml = new TextDecoder().decode(unzipSync(bytes)['word/document.xml']);
    const cells = xml.split('<w:tc>').slice(1);
    expect(cells[0]).toMatch(/<w:textDirection w:val="btLr"\/>.*<w:vAlign w:val="top"\/>/);
    expect(cells[1]).toMatch(/<w:textDirection w:val="tbRl"\/>.*<w:vAlign w:val="bottom"\/>/);
    expect(cells[2]).not.toContain('textDirection');
    expect(cells[2]).toContain('<w:jc w:val="center"/>');
    expect(losses.filter((l) => /set level/.test(l.detail))).toHaveLength(1);
  });

  it('reads as words in Markdown', async () => {
    const md = new TextDecoder().decode(
      await Ream.parse(sheet([[['stacked head', { align: 'textRotation="255"' }]]], [60])).convert(
        'md',
      ),
    );
    expect(md).toContain('stacked head');
  });
});
