// Where an .xls's drawings stand, and what is said of those that are not drawn.
// The places are Excel's: tests/fixtures/xls holds sheets of our own probes as
// Excel for Mac saved them (its README says how), and what is expected of them
// is where the .xlsx it saved them from put every drawing.

import { readFileSync } from 'node:fs';
import { inflateSync } from 'node:zlib';

import { describe, expect, it } from 'vitest';

import {
  buildXls,
  chartRecords,
  externSheetRec,
  fontRec,
  msoDrawingGroupRec,
  msoDrawingRec,
  msoDrawingShapesRec,
  numberRec,
  rec,
  selfSupBookRec,
  txoRecs,
} from './fixtures/build-xls';
import type { ChartShape, ShapeBlock } from '@/core/document-model';
import type { SheetDoc } from '@/core/ir/sheet';
import { turnedBox } from '@/core/ole/art-place';
import { columnUnitTwips } from '@/excel/print-model';
import { makeColWidthPt } from '@/excel/sheet-drawing';
import { readXlsToSheetDoc } from '@/excel/xls/biff-reader';

type Sheet = SheetDoc['sheets'][number];

const read = (
  records: ReadonlyArray<Uint8Array>,
  globals: ReadonlyArray<Uint8Array> = [],
): { doc: SheetDoc; sheet: Sheet; losses: Array<string> } => {
  const losses: Array<string> = [];
  const doc = readXlsToSheetDoc(
    buildXls({
      styleRecords: [fontRec({ name: 'Calibri', sizePt: 11 }), ...globals],
      globalRecords: [selfSupBookRec(2), externSheetRec([1])],
      sheets: [
        { name: 'Drawings', records },
        {
          name: 'Data',
          records: [1, 2, 3, 4, 5, 6].flatMap((n) => [
            numberRec(n - 1, 0, n),
            numberRec(n - 1, 1, 2 * n),
          ]),
        },
      ],
    }),
    (loss) => losses.push(`${loss.severity} ${loss.feature}: ${loss.detail}`),
  );
  return { doc, sheet: doc.sheets[0]!, losses };
};

const saved = (name: string): Uint8Array =>
  new Uint8Array(inflateSync(readFileSync(new URL(`./fixtures/xls/${name}.bin`, import.meta.url))));

/**
 * From a place across on Excel for Mac's sheet to the one on ours: it counts a
 * column in digits 6 pt wide, Excel for Windows and Ream in ones of 7 px, and a
 * drawing goes with its cells.
 */
const across = ({ doc, sheet }: { doc: SheetDoc; sheet: Sheet }): ((x: number) => number) => {
  const { grid } = sheet;
  const ours = makeColWidthPt(grid, columnUnitTwips(doc.styles));
  const mac = (c: number): number => {
    const own = grid.columns.find((k) => c >= k.min - 1 && c <= k.max - 1);
    const chars = own?.widthChars ?? grid.defaultColWidthChars;
    return chars === undefined ? (grid.baseColWidthChars ?? 0) * 6 + 5 : Math.round(chars * 6);
  };
  return (x) => {
    let left = x;
    let at = 0;
    for (let c = 0; ; c++) {
      if (left <= mac(c)) return at + (left / mac(c)) * ours(c);
      left -= mac(c);
      at += ours(c);
    }
  };
};

/** A drawing of the probe: its box as it is anchored, its turn and its words. */
type Place = readonly [
  what: string,
  x: number,
  y: number,
  w: number,
  h: number,
  turn?: string,
  words?: string,
];

// Every drawing of the probe's sheets, in points from the sheet's corner. One
// turned a quarter is anchored by the box it takes up as it lies on its side.
const PLACES: ReadonlyArray<Place> = [
  ['rtTriangle', 20, 20, 80, 40, '', 'one'],
  ['rtTriangle', 130, 27, 80, 40, 'H'],
  ['rtTriangle', 240, 33, 80, 40, 'V', 'down'],
  ['rtTriangle', 20, 100, 80, 40, '30'],
  ['rtTriangle', 130, 100, 80, 40, '90'],
  ['rtTriangle', 240, 100, 80, 40, '30H', 'turned'],
  ['rtTriangle', 350, 100, 80, 40, '90V'],
  ['line', 350, 33, 80, 0],
  ['line', 350, 45, 80, 20, 'V'],
  ['line', 445, 27, 0, 60],
  // A group, one half the size of its members' space, one mirrored.
  ['rtTriangle', 30, 190, 60, 30],
  ['rightArrow', 100, 220, 30, 60],
  ['rtTriangle', 175, 185, 30, 15],
  ['rightArrow', 210, 200, 15, 30],
  ['rtTriangle', 450, 190, 60, 30, 'H'],
  ['rightArrow', 410, 220, 30, 60, 'H'],
  // A group with two others in it, the second turned a quarter.
  ['ellipse', 20, 310, 40, 40],
  ['rtTriangle', 125, 325, 30, 15],
  ['rightArrow', 160, 340, 15, 30],
  ['rtTriangle', 225, 340, 15, 30, '90'],
  ['rightArrow', 195, 375, 30, 15, '90'],
  ['wedgeRectCallout', 300, 310, 100, 60, '', 'after the groups'],
  ['rect', 420, 310, 80, 60, '', 'last'],
];
// The members of the group turned 30° stand 15th and 16th: Excel for Mac turned
// them on its own, wider columns, so that only about where they are can be told.
const IN_TURNED = [14, 15];

// An anchor's ends lie on 256ths of a row, up to 41.25 pt high here, and on
// 1024ths of a column; a member of a group takes the rounding of both of its ends.
const NEAR = 0.25;

const wordsOf = (b: ShapeBlock): string =>
  (b.text?.content ?? [])
    .flatMap((el) =>
      el.kind === 'paragraph' ? el.paragraph.runs.map((r) => ('text' in r ? r.text : '')) : [],
    )
    .join('');

const placeOf = (b: ShapeBlock): Place => {
  const t = b.transform ?? {};
  const own = {
    x: b.float?.posH?.offsetPt ?? NaN,
    y: b.float?.posV?.offsetPt ?? NaN,
    w: b.width,
    h: b.height,
  };
  const { x, y, w, h } = turnedBox(own, t);
  const turn = `${(t.rotation60k ?? 0) / 60000 || ''}${t.flipH ? 'H' : ''}${t.flipV ? 'V' : ''}`;
  const { geometry } = b;
  const what = (geometry.kind === 'preset' ? geometry.preset : undefined) ?? geometry.kind;
  return [what, x, y, w, h, turn, wordsOf(b)];
};

describe('drawings of a sheet as Excel saves them', () => {
  it.each(['width', 'rows'])('%s: each stands on the cells it was drawn over', (name) => {
    const book = read([saved(name)]);
    const map = across(book);
    const all = (book.sheet.shapes ?? []).map(placeOf);
    expect(all).toHaveLength(25);
    const found = all.filter((_, i) => !IN_TURNED.includes(i));
    PLACES.forEach(([what, x, y, w, h, turn = '', words = ''], i) => {
      const [kind, ...at] = found[i]!;
      const where = `${name} ${i} ${what}`;
      expect([kind, at[4], at[5]], where).toEqual([what, turn, words]);
      expect(Math.abs(at[0] - map(x)), `${where} x`).toBeLessThan(NEAR);
      expect(Math.abs(at[1] - y), `${where} y`).toBeLessThan(NEAR);
      expect(Math.abs(at[0] + at[2] - map(x + w)), `${where} right`).toBeLessThan(NEAR);
      expect(Math.abs(at[3] - h), `${where} height`).toBeLessThan(NEAR);
    });
    // The triangle of the turned group: 10, 10 in a group at 260, 180 of 120 × 100.
    const [, x, y, w, h, turn] = all[14]!;
    expect([Math.round(h), turn]).toEqual([30, '30']);
    expect(Math.abs(x + w / 2 - map(315.2))).toBeLessThan(3);
    expect(Math.abs(y + h / 2 - 198.3)).toBeLessThan(3);
    expect(book.losses).toEqual([]);
  });

  it('a drawing after a chart, whose place goes on in CONTINUE records', () => {
    const book = read([saved('charts')]);
    const map = across(book);
    const charts = (book.sheet.charts ?? []).map((c): [string, ...Array<number>] => [
      'chart',
      c.order ?? NaN,
      c.xPt ?? NaN,
      c.yPt ?? NaN,
      c.widthPt,
      c.heightPt,
    ]);
    const shapes = (book.sheet.shapes ?? []).map((s, i): [string, ...Array<number>] => {
      const [what, x, y, w, h] = placeOf(s);
      return [what, book.sheet.shapeOrder?.[i] ?? NaN, x, y, w, h];
    });
    const all = [...charts, ...shapes].sort((a, b) => a[1]! - b[1]!);
    const expected: ReadonlyArray<Place> = [
      ['chart', 10, 30, 200, 160],
      ['chart', 230, 30, 200, 160],
      ['rect', 210, 100, 20, 20],
      ['chart', 10, 210, 100, 80],
      ['chart', 120, 210, 100, 80],
      ['straightConnector1', 240, 210, 60, 0],
      ['bentConnector3', 240, 230, 60, 30],
      ['curvedConnector3', 320, 210, 60, 30],
      ['line', 320, 250, 60, 30],
      ['line', 240, 270, 60, 20],
      ['rect', 400, 270, 15, 20],
    ];
    expect(all.map((d) => d[0])).toEqual(expected.map((d) => d[0]));
    expected.forEach(([what, x, y, w, h], i) => {
      const [, , ...at] = all[i]!;
      const want = [map(x), y, map(x + w) - map(x), h];
      want.forEach((v, k) => {
        expect(Math.abs(at[k]! - v), `${i} ${what} ${k}`).toBeLessThan(NEAR);
      });
    });
    expect(book.losses).toEqual([]);
  });
});

// A shape's anchor counts a column in 1024ths and a row in 256ths of its own.
const anchored = (at: ReadonlyArray<number>): ReadonlyArray<Uint8Array> => {
  const drawing = msoDrawingShapesRec([{ shapeType: 1 }]);
  // The ClientAnchor is the drawing's last record: flags, then the eight numbers.
  const v = new DataView(drawing.buffer, drawing.byteOffset + drawing.length - 16);
  at.forEach((n, i) => {
    v.setUint16(i * 2, n, true);
  });
  return [drawing];
};
const defaultRow = (flags: number, twips: number): Uint8Array =>
  rec(0x0225, Uint8Array.of(flags, 0, twips & 0xff, twips >> 8));

describe('the grid an .xls drawing is counted on', () => {
  it('counts a row in 256ths and a column in 1024ths', () => {
    const { sheet } = read([
      defaultRow(1, 800),
      rec(0x0055, Uint8Array.of(10, 0)),
      ...anchored([0, 512, 0, 128, 1, 512, 1, 64]),
    ]);
    const [, x, y, w, h] = placeOf(sheet.shapes![0]!);
    // 40 pt rows; columns of ten digits of 7 px and 5 px beside them, in whole eights: 80 px.
    expect([x, y, w, h].map((n) => Math.round(n * 100) / 100)).toEqual([30, 20, 60, 30]);
  });

  it('takes the default row and column the sheet states', () => {
    const { grid } = read([
      defaultRow(0, 330),
      rec(0x0055, Uint8Array.of(12, 0)),
      rec(0x0099, Uint8Array.of(0x80, 14)),
    ]).sheet;
    expect(grid).toMatchObject({
      defaultRowHeightPt: 16.5,
      baseColWidthChars: 12,
      defaultColWidthChars: 14.5,
    });
    // §2.4.87 fDyZero: the height is that of hidden rows, no height to lay out by.
    expect(read([defaultRow(2, 330)]).sheet.grid.defaultRowHeightPt).toBeUndefined();
  });

  it('finds the words of a text object that go over several records', () => {
    const [txo, first] = txoRecs('one and ');
    const long = new Uint8Array(txo!);
    new DataView(long.buffer).setUint16(4 + 10, 'one and two'.length, true);
    const { sheet } = read([
      msoDrawingShapesRec([
        { shapeType: 1, hasText: true },
        { shapeType: 1, hasText: true, anchorCells: [0, 5, 2, 8] },
      ]),
      long,
      first!,
      rec(0x003c, Uint8Array.of(1, 0x74, 0, 0x77, 0, 0x6f, 0)),
      ...txoRecs('next'),
    ]);
    expect(sheet.shapes!.map((s) => placeOf(s)[6])).toEqual(['one and two', 'next']);
  });
});

describe('what of an .xls sheet is not drawn is reported', () => {
  const obj = (kind: number): Uint8Array =>
    rec(0x005d, Uint8Array.of(0x15, 0, 0x12, 0, kind, 0, 1, 0, ...new Array<number>(14).fill(0)));
  // An OfficeArt record, and a shape whose object the sheet states.
  const art = (head: number, type: number, data: Uint8Array): Uint8Array => {
    const out = new Uint8Array(8 + data.length);
    const v = new DataView(out.buffer);
    v.setUint16(0, head, true);
    v.setUint16(2, type, true);
    v.setUint32(4, data.length, true);
    out.set(data, 8);
    return out;
  };
  const join = (...parts: ReadonlyArray<Uint8Array>): Uint8Array =>
    Uint8Array.from(parts.flatMap((p) => [...p]));
  const control = (words: boolean): Uint8Array =>
    rec(
      0x00ec,
      art(
        0x000f,
        0xf003,
        art(
          0x000f,
          0xf004,
          join(
            art((201 << 4) | 2, 0xf00a, new Uint8Array(8)),
            art(0, 0xf010, Uint8Array.of(0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 2, 0, 0, 0, 2, 0, 0, 0)),
            art(0, 0xf011, new Uint8Array(0)),
            ...(words ? [art(0, 0xf00d, new Uint8Array(0))] : []),
          ),
        ),
      ),
    );

  it('a control, with words or without', () => {
    expect(read([control(true), obj(0x0b), ...txoRecs('Yes')]).losses).toEqual([
      'degraded shapes: a check box is drawn as its words',
    ]);
    expect(read([control(false), obj(0x11)]).losses).toEqual([
      'dropped shapes: a scroll bar is not drawn',
    ]);
    expect(read([control(true), obj(0x1e), ...txoRecs('Yes')]).losses).toEqual([]);
  });

  it('a picture whose image cannot be read, but not one that is cropped', () => {
    expect(read([msoDrawingRec([{ blipIndex: 3 }])]).losses).toEqual([
      'dropped images: a picture whose image cannot be read is not drawn',
    ]);
    const png = Uint8Array.of(0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a);
    const cropped = msoDrawingShapesRec([
      {
        shapeType: 75,
        props: [
          [0x4104, 1],
          [0x0100, 0x4000],
        ],
      },
    ]);
    const book = read([cropped], [msoDrawingGroupRec([png])]);
    expect(book.sheet.images).toHaveLength(1);
    expect(book.sheet.images?.[0]?.crop).toEqual({ left: 0, top: 0.25, right: 0, bottom: 0 });
    expect(book.losses).toEqual([]);
  });

  it('a chart without a series', () => {
    const host = msoDrawingShapesRec([{ shapeType: 201 }]);
    const [bof, , , , ...end] = chartRecords({ values: { r0: 0, r1: 3, c0: 0, c1: 0 } });
    expect(read([host, bof!, ...end]).losses).toEqual([
      'dropped charts: a chart without a series that can be read is not drawn',
    ]);
  });

  it('a drawing that breaks off', () => {
    const whole = msoDrawingShapesRec([{ shapeType: 1 }, { shapeType: 3 }]);
    const { sheet, losses } = read([rec(0x00ec, whole.slice(4, -50))]);
    expect(sheet.shapes).toHaveLength(1);
    expect(losses).toEqual([
      'dropped shapes: the drawing breaks off: what stood after that is not drawn',
    ]);
  });
});

describe('what is drawn over a chart of an .xls', () => {
  // A chart's drawing, in 4000ths of the chart, among the chart's own records.
  const over = (
    drawing: ReadonlyArray<Uint8Array>,
    globals: ReadonlyArray<Uint8Array> = [],
  ): { shapes: ReadonlyArray<ChartShape> | undefined; losses: Array<string>; doc: SheetDoc } => {
    const [bof, ...rest] = chartRecords({ values: { r0: 0, r1: 3, c0: 0, c1: 0 } });
    const host = msoDrawingShapesRec([{ shapeType: 201 }]);
    const { doc, sheet, losses } = read([host, bof!, ...drawing, ...rest], globals);
    const path = sheet.charts?.[0]?.chartPartPath;
    return { doc, losses, shapes: path ? doc.chartData?.get(path)?.shapesOver : undefined };
  };

  it('a callout with its words, by shares of the chart', () => {
    const { shapes, losses } = over([
      msoDrawingShapesRec([
        { shapeType: 61, hasText: true, anchorCells: [1000, 2000, 3000, 2500] },
        { shapeType: 1, fillRgb: [255, 0, 0], anchorCells: [0, 0, 500, 4000] },
      ]),
      ...txoRecs('Why it fell'),
    ]);
    expect(losses).toEqual([]);
    expect(shapes?.map(({ x, y, width, height }) => [x, y, width, height])).toEqual([
      [0.25, 0.5, 0.5, 0.125],
      [0, 0, 0.125, 1],
    ]);
    expect(shapes?.map(({ shape }) => wordsOf(shape))).toEqual(['Why it fell', '']);
    expect(shapes?.[0]?.shape.geometry).toMatchObject({ preset: 'wedgeRectCallout' });
    expect(shapes?.[1]?.shape.fill).toMatchObject({ kind: 'solid' });
  });

  it('a picture, and nothing of a hidden shape', () => {
    const png = Uint8Array.of(0x89, 0x50, 0x4e, 0x47, 13, 10, 26, 10, 0, 0, 0, 0);
    const { shapes, losses } = over(
      [
        msoDrawingShapesRec([
          { shapeType: 1, groupShapeBools: 0x00020002, anchorCells: [0, 0, 4000, 4000] },
          { shapeType: 75, props: [[0x4104, 1]], anchorCells: [2000, 1000, 4000, 3000] },
        ]),
      ],
      [msoDrawingGroupRec([png])],
    );
    expect(losses).toEqual([]);
    expect(shapes).toHaveLength(1);
    expect(shapes?.[0]).toMatchObject({ x: 0.5, y: 0.25, width: 0.5, height: 0.5 });
    expect(shapes?.[0]?.shape.fill.kind).toBe('picture');
  });

  it('the members of a group, where the group puts them', () => {
    const { shapes } = over([
      msoDrawingShapesRec([{ shapeType: 1, childAnchor: [50, 0, 100, 100] }], {
        box: [0, 0, 100, 100],
        cells: [1000, 1000, 3000, 2000],
      }),
    ]);
    expect(shapes).toHaveLength(1);
    expect(shapes?.[0]?.x).toBeCloseTo(0.5, 6);
    expect(shapes?.[0]?.width).toBeCloseTo(0.25, 6);
    expect(shapes?.[0]?.height).toBeCloseTo(0.25, 6);
  });

  it('nothing where nothing is drawn, and a picture without its image is told of', () => {
    expect(over([])).toMatchObject({ shapes: undefined, losses: [] });
    const lost = over([msoDrawingShapesRec([{ shapeType: 75, props: [[0x4104, 1]] }])]);
    expect(lost.shapes).toBeUndefined();
    expect(lost.losses).toEqual([
      'dropped images: a picture whose image cannot be read is not drawn',
    ]);
  });
});
