// The notes of an .xls: a box in the sheet's drawing, shown or not, that belongs
// to the Note record of its cell by the number of its object. It prints only
// where the sheet's Setup record asks for the notes, as an .xlsx's does.

import { describe, expect, it } from 'vitest';

import {
  buildXls,
  commentObjRec,
  fontRec,
  msoDrawingGroupRec,
  msoDrawingShapesRec,
  noteRec,
  numberRec,
  setupRec,
  txoRecs,
} from './fixtures/build-xls';
import { sheetDrawings } from './fixtures/sheet-drawings';
import type { ArtProp } from './fixtures/build-xls';
import type { ShapeBlock } from '@/core/document-model';
import type { Loss } from '@/core/ir/loss';
import type { SheetDoc } from '@/core/ir/sheet';
import { projectSheetDoc } from '@/excel/sheet-to-flow';
import { readXlsToSheetDoc } from '@/excel/xls/biff-reader';
import { readXlsxToSheetDoc } from '@/excel/xlsx-reader';
import { writeXlsx } from '@/excel/xlsx-writer';

const HIDDEN: ArtProp = [0x03bf, 0x00020002];
const SHADOW: ArtProp = [0x023f, 0x00030003];
const YELLOW: ArtProp = [0x0181, 0x00e1ffff];

interface Book {
  readonly notes?: 'asDisplayed' | 'atEnd';
  readonly text?: string;
  readonly props?: ReadonlyArray<ArtProp>;
  /** The number of the object the cell's note names; its box is number 7. */
  readonly object?: number;
}

// A note of B3 in a box over D5:E7, columns of 48 points and rows of 15.
const book = ({
  notes,
  text = 'Hello',
  props = [YELLOW, SHADOW],
  object = 7,
}: Book = {}): SheetDoc =>
  readXlsToSheetDoc(
    buildXls({
      styleRecords: [fontRec({ name: 'Arial', sizePt: 10 }), msoDrawingGroupRec([], [])],
      sheets: [
        {
          name: 'S',
          records: [
            setupRec(notes ? { notes } : {}),
            numberRec(0, 0, 1),
            msoDrawingShapesRec([
              { shapeType: 202, hasText: true, hasObject: true, anchorCells: [3, 4, 5, 7], props },
            ]),
            commentObjRec(7),
            ...txoRecs(text, { across: 1, down: 1, runs: [[0, 0]] }),
            noteRec({ row: 2, col: 1, idObj: object, author: 'Q' }),
          ],
        },
      ],
    }),
  );

const drawn = (doc: SheetDoc, screen = false): Array<ShapeBlock> =>
  sheetDrawings(projectSheetDoc(doc, { screen }).body).flatMap((el) =>
    el.kind === 'shape' ? [el.shape] : [],
  );
const lost = (doc: SheetDoc): Array<string> => {
  const losses: Array<Loss> = [];
  projectSheetDoc(doc, { losses });
  return losses.filter((l) => l.feature === 'comments').map((l) => l.detail);
};

describe('a note of an .xls that is shown', () => {
  it('prints in its place where the sheet asks for its notes', () => {
    const [line, box, ...others] = drawn(book({ notes: 'asDisplayed' }));
    expect(others).toEqual([]);
    expect(box).toMatchObject({
      width: 96,
      height: 45,
      fill: { kind: 'solid', colorHex: 'FFFFE1' },
      shadow: { dxPt: 2, dyPt: 2 },
      float: { posH: { offsetPt: 144 }, posV: { offsetPt: 60 } },
    });
    // From 2 pt inside the corner of B3, 96 and 30, to 4 pt under the box's top.
    expect(line).toMatchObject({
      geometry: { preset: 'line' },
      float: { posH: { offsetPt: 98 }, posV: { offsetPt: 32 } },
      width: 46,
      height: 32,
      line: { tailEnd: { type: 'triangle' } },
    });
    expect(lost(book({ notes: 'asDisplayed' }))).toEqual([]);
  });

  it('does not print where the sheet does not, and the report says so', () => {
    expect(drawn(book())).toEqual([]);
    expect(lost(book())).toEqual([
      '1 cell note(s) not printed — <pageSetup cellComments> is "none"',
    ]);
  });

  it('stands on a screen either way', () => {
    expect(drawn(book(), true)).toHaveLength(2);
  });

  it('is listed after a sheet that prints its notes there', () => {
    const doc = book({ notes: 'atEnd' });
    expect(drawn(doc)).toEqual([]);
    const words = projectSheetDoc(doc).body.flatMap((el) =>
      el.kind === 'paragraph' ? el.paragraph.runs.map((r) => r.text) : [],
    );
    expect(words.join('')).toContain('Hello');
    expect(lost(doc)).toEqual([]);
  });

  it('is there without a word too, and casts no shadow it does not state', () => {
    const box = drawn(book({ notes: 'asDisplayed', text: '', props: [YELLOW] })).at(-1);
    expect(box?.width).toBe(96);
    expect(box?.shadow).toBeUndefined();
  });

  it('is a shape like another where no cell’s note names it', () => {
    const doc = book({ object: 8 });
    expect(doc.sheets[0]?.comments).toBeUndefined();
    expect(drawn(doc)).toHaveLength(1);
  });
});

describe('a note of an .xls that is not shown', () => {
  it('is not drawn anywhere, and is counted where the notes print', () => {
    const doc = book({ notes: 'asDisplayed', props: [HIDDEN] });
    expect(drawn(doc)).toEqual([]);
    expect(drawn(doc, true)).toEqual([]);
    expect(lost(doc)).toEqual([
      '1 cell note(s) not printed — "asDisplayed" prints the notes the sheet shows',
    ]);
  });
});

describe('a note of an .xls written as .xlsx', () => {
  // Bold up to the colon, then not; in the middle of its box.
  const doc = readXlsToSheetDoc(
    buildXls({
      styleRecords: [
        fontRec({ name: 'Arial', sizePt: 10 }),
        fontRec({ name: 'Tahoma', sizePt: 8, bold: true }),
        fontRec({ name: 'Tahoma', sizePt: 8 }),
        msoDrawingGroupRec([], []),
      ],
      sheets: [
        {
          name: 'S',
          records: [
            numberRec(0, 0, 1),
            msoDrawingShapesRec([
              {
                shapeType: 202,
                hasText: true,
                hasObject: true,
                anchorCells: [3, 4, 5, 7],
                props: [HIDDEN, YELLOW, SHADOW],
              },
            ]),
            commentObjRec(7),
            ...txoRecs('Q: Why', {
              across: 2,
              down: 3,
              runs: [
                [0, 1],
                [2, 2],
              ],
            }),
            noteRec({ row: 2, col: 1, idObj: 7, author: 'Q' }),
          ],
        },
      ],
    }),
  );
  const written = readXlsxToSheetDoc(writeXlsx(doc).bytes);

  it('keeps its fonts, and the box a pointer over its cell brings up', () => {
    const [note] = written.sheets[0]!.comments!;
    expect(note).toMatchObject({
      ref: 'B3',
      author: 'Q',
      runs: [
        { text: 'Q:', bold: true, fontName: 'Tahoma', sizePt: 8 },
        { text: ' Why', fontName: 'Tahoma', sizePt: 8 },
      ],
      hiddenBox: { fillHex: 'FFFFE1', shadow: true, textAlign: 'center', textAnchor: 'b' },
    });
    expect(note?.shown).toBeUndefined();
    const { xPt, yPt, widthPt, heightPt } = doc.sheets[0]!.comments![0]!.hiddenBox!;
    expect(note?.hiddenBox?.xPt).toBeCloseTo(xPt, 0);
    expect(note?.hiddenBox?.yPt).toBeCloseTo(yPt, 0);
    expect(note?.hiddenBox?.widthPt).toBeCloseTo(widthPt, 0);
    expect(note?.hiddenBox?.heightPt).toBeCloseTo(heightPt, 0);
  });
});
