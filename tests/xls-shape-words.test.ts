// The words of an .xls's shapes ([MS-XLS] §2.4.329 TxO, [MS-ODRAW] §2.3.21): the
// workbook's fonts, stretch by stretch, the side they stand against, and their
// margins. Held to the .xlsx twins of our probes prs1, cg1, xp1 and grp3; the
// margins Excel sets itself are those it wrote into .xlsx files of the corpus.

import { describe, expect, it } from 'vitest';

import {
  buildXls,
  fontRec,
  labelSstRec,
  msoDrawingGroupRec,
  msoDrawingShapesRec,
  numberRec,
  txoRecs,
  xfRec,
} from './fixtures/build-xls';
import type { ArtProp } from './fixtures/build-xls';
import type { Run, ShapeTextBody } from '@/core/document-model';
import { readXlsToSheetDoc } from '@/excel/xls/biff-reader';

const MARGINS = { left: 0x81, top: 0x82, right: 0x83, bottom: 0x84 };
const WRAP = 0x85;
const DIRECTION = 0x8b;
const TEXT_BOOLS = 0xbf;
const AUTOMATIC = 0x00080008;

// Fonts 0 to 3, then 5 and 6: the index 4 is in no BIFF8 file (§2.5.129).
const FONTS = [
  fontRec({ name: 'Arial', sizePt: 10 }),
  fontRec({ name: 'Arial', sizePt: 10, bold: true }),
  fontRec({ name: 'Arial', sizePt: 10, italic: true }),
  fontRec({ name: 'Arial', sizePt: 10 }),
  fontRec({ name: 'Tahoma', sizePt: 8 }),
  fontRec({ name: 'Tahoma', sizePt: 8, underline: true, strike: true }),
  fontRec({ name: 'Verdana', sizePt: 12 }),
];
const TAHOMA = 5;
const UNDERLINED = 6;
const LARGE = 7;

function wordsOf(
  text: string,
  look: Parameters<typeof txoRecs>[1] = {},
  props: ReadonlyArray<ArtProp> = [],
  ofDrawing: ReadonlyArray<ArtProp> = [],
  tertiary: ReadonlyArray<ArtProp> = [],
): ShapeTextBody {
  const doc = readXlsToSheetDoc(
    buildXls({
      styleRecords: [...FONTS, msoDrawingGroupRec([], ofDrawing)],
      sheets: [
        {
          name: 'S',
          records: [
            numberRec(0, 0, 1),
            msoDrawingShapesRec([{ shapeType: 202, hasText: true, props, tertiary }]),
            ...txoRecs(text, look),
          ],
        },
      ],
    }),
  );
  return doc.sheets[0]!.shapes![0]!.text!;
}

const linesOf = (body: ShapeTextBody): Array<ReadonlyArray<Run>> =>
  body.content.flatMap((b) => (b.kind === 'paragraph' ? [b.paragraph.runs] : []));
const marginsOf = (body: ShapeTextBody): Array<number | undefined> => [
  body.insetLeft,
  body.insetTop,
  body.insetRight,
  body.insetBottom,
];

describe('the words of an .xls shape', () => {
  it('are set in the fonts the file names, stretch by stretch', () => {
    const [runs] = linesOf(
      wordsOf('inforce, adjusted for', {
        runs: [
          [0, TAHOMA],
          [9, UNDERLINED],
          [17, TAHOMA],
        ],
      }),
    );
    expect(runs!.map((r) => r.text)).toEqual(['inforce, ', 'adjusted', ' for']);
    expect(runs!.map((r) => r.properties.fontFamily?.ascii)).toEqual(Array(3).fill('Tahoma'));
    expect(runs!.map((r) => r.properties.fontSizePt)).toEqual([8, 8, 8]);
    expect(runs!.map((r) => r.properties.underline)).toEqual([undefined, 'single', undefined]);
    expect(runs!.map((r) => r.properties.strike)).toEqual([undefined, true, undefined]);
  });

  it('are a paragraph for every line their author ended', () => {
    const lines = linesOf(
      wordsOf('one\n\ntwo', {
        runs: [
          [0, TAHOMA],
          [6, LARGE],
        ],
      }),
    );
    expect(lines.map((runs) => runs.map((r) => r.text))).toEqual([['one'], [''], ['t', 'wo']]);
    // An empty line is as tall as the font it stands in.
    expect(lines.map((runs) => runs.map((r) => r.properties.fontSizePt))).toEqual([
      [8],
      [8],
      [8, 12],
    ]);
  });

  it('stand against the side and at the height the record gives', () => {
    const at = (across: number, down: number): [unknown, unknown] => {
      const body = wordsOf('x', { across, down });
      const [first] = body.content;
      return [first?.kind === 'paragraph' && first.paragraph.properties.alignment, body.anchor];
    };
    expect(at(1, 1)).toEqual(['left', 't']);
    expect(at(2, 2)).toEqual(['center', 'ctr']);
    expect(at(3, 3)).toEqual(['right', 'b']);
    expect(at(4, 4)).toEqual(['both', 'ctr']);
    expect(at(7, 7)).toEqual(['distribute', 'ctr']);
  });

  it('are turned as the record says', () => {
    expect(wordsOf('x').vertical).toBeUndefined();
    expect(wordsOf('x', { turn: 2 }).vertical).toBe('vert270');
    expect(wordsOf('x', { turn: 3 }).vertical).toBe('vert');
  });

  it('are fitted to the box where Excel has fitted the box to them', () => {
    // In a stand-in for their font they may be a hair wider than in their own.
    expect(wordsOf('x').shrinkToFit).toBeUndefined();
    expect(wordsOf('x', {}, [[TEXT_BOOLS, 0x00020002]]).shrinkToFit).toBe('in stand-in');
    expect(wordsOf('x', {}, [[TEXT_BOOLS, 0x00020000]]).shrinkToFit).toBeUndefined();
  });

  it('do not wrap where the shape says so', () => {
    expect(wordsOf('x', {}, [[WRAP, 0]]).noWrap).toBeUndefined();
    expect(wordsOf('x', {}, [[WRAP, 2]]).noWrap).toBe(true);
  });

  it('read from the right where the shape says so, or their letters do', () => {
    const reads = (props: ReadonlyArray<ArtProp>): unknown => {
      const [first] = wordsOf('x', { across: 3 }, props).content;
      if (first?.kind !== 'paragraph') return undefined;
      return [first.paragraph.properties.bidi, first.paragraph.properties.alignment];
    };
    expect(reads([])).toEqual([false, 'right']);
    // The right is where such a line begins: the paragraph's "left".
    expect(reads([[DIRECTION, 1]])).toEqual([true, 'left']);
    expect(reads([[DIRECTION, 2]])).toEqual([false, 'right']);
  });
});

describe('the margins of an .xls text box', () => {
  const stated: ReadonlyArray<ArtProp> = [
    [MARGINS.left, 0],
    [MARGINS.top, 12700],
    [MARGINS.right, 25400],
    [MARGINS.bottom, 0],
  ];

  it('are those the shape states, though the drawing leaves margins to Excel', () => {
    expect(marginsOf(wordsOf('x', {}, stated))).toEqual([0, 1, 2, 0]);
    expect(marginsOf(wordsOf('x', {}, stated, [[TEXT_BOOLS, AUTOMATIC]]))).toEqual([0, 1, 2, 0]);
  });

  it('are the usual ones where nothing is said of them', () => {
    expect(marginsOf(wordsOf('x'))).toEqual(Array(4).fill(undefined));
  });

  it('are narrow, and on the sides the words stand against, where they are left to Excel', () => {
    const automatic = (across: number, down: number, font = TAHOMA): unknown =>
      marginsOf(wordsOf('x', { across, down, runs: [[0, font]] }, [[TEXT_BOOLS, AUTOMATIC]]));
    expect(automatic(1, 1)).toEqual([2.16, 1.44, 0, 0]);
    expect(automatic(1, 2)).toEqual([2.16, 1.44, 0, 1.44]);
    expect(automatic(2, 2)).toEqual([2.16, 1.44, 2.16, 1.44]);
    expect(automatic(3, 3)).toEqual([0, 0, 2.16, 1.44]);
    expect(automatic(2, 1, LARGE)).toEqual([2.88, 1.8, 2.88, 0]);
    // A shape that states margins and leaves them to Excel leaves them to Excel.
    const both = wordsOf('x', { across: 1, down: 1 }, [...stated, [TEXT_BOOLS, AUTOMATIC]]);
    expect(marginsOf(both)).toEqual([2.16, 1.44, 0, 0]);
  });

  it('are the usual ones where an Excel that knows DrawingML leaves them to itself', () => {
    // Excel for Mac prints such a box at 7.2 and 3.6 pt (probe mar1).
    const copy: ReadonlyArray<ArtProp> = [[0x03a9, new Uint8Array([0x50, 0x4b])]];
    const body = wordsOf('x', { across: 1, down: 1 }, [[TEXT_BOOLS, AUTOMATIC]], [], copy);
    expect(marginsOf(body)).toEqual(Array(4).fill(undefined));
  });
});

describe('a cell of an .xls in a font that is struck out', () => {
  it('is struck out', () => {
    const doc = readXlsToSheetDoc(
      buildXls({
        styleRecords: [fontRec({ sizePt: 10, strike: true }), xfRec({ fontId: 0 })],
        sst: ['gone'],
        sheets: [{ name: 'S', records: [labelSstRec(0, 0, 0)] }],
      }),
    );
    expect(doc.styles.fonts[0]!.strike).toBe(true);
  });
});
