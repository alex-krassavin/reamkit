// The words of an .xls's text box and of a shown note where they are too many
// for it: Excel shows the lines that fit, the first always, and sets what it
// shows by the box's anchor (Excel for Mac, our probe old1). The lines left out
// are in the page's text all the same, unseen. And a note's margins and its
// alignment, from the same probe.

import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import {
  buildXls,
  fontRec,
  msoDrawingGroupRec,
  msoDrawingShapesRec,
  numberRec,
  txoRecs,
} from './fixtures/build-xls';
import { buildXlsx } from './fixtures/build-xlsx';
import { sheetDrawings } from './fixtures/sheet-drawings';
import type { ArtProp } from './fixtures/build-xls';
import type { ShapeBlock } from '@/core/document-model';
import type { SheetDoc } from '@/core/ir/sheet';
import type { TextLineItem } from '@/layout/page-doc';
import type { StyledRenderOptions } from '@/layout/styled-layout';
import { pt } from '@/core/ir';
import { flowRenderOptions } from '@/core/converter/project';
import { FontRegistry } from '@/core/font';
import { projectSheetDoc } from '@/excel/sheet-to-flow';
import { automaticMargins } from '@/excel/text-margins';
import { readXlsToSheetDoc } from '@/excel/xls/biff-reader';
import { readXlsxToSheetDoc } from '@/excel/xlsx-reader';
import { layoutStyledDocument } from '@/layout/styled-layout';

const registry = FontRegistry.fromBytes({
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Arimo-Regular.ttf')),
});
const SIX = 'one\ntwo\nthree\nfour\nfive\nsix';
const FITTED = 0x00020002;
const COPY: ReadonlyArray<ArtProp> = [[0x03a9, new Uint8Array([0x50, 0x4b])]];

const textOf = (item: TextLineItem): string =>
  item.line.tokens.map((t) => (t.kind === 'text' ? t.text : '')).join('');

type Line = { readonly text: string; readonly unseen: boolean; readonly y: number };

function laid(doc: SheetDoc, options: Partial<StyledRenderOptions> = {}): Array<Line> {
  const flow = projectSheetDoc(doc, { textRooms: true });
  const pages = layoutStyledDocument(flow.body, {
    ...flowRenderOptions(flow),
    registry,
    ...options,
  }).pages;
  return pages
    .flatMap((p) => p.commands)
    .filter((c): c is TextLineItem => c.type === 'line')
    .map((c) => ({ text: textOf(c).trim(), unseen: c.unseen === true, y: c.baselineY }))
    .filter((c) => c.text !== '1');
}

const seen = (lines: ReadonlyArray<Line>): Array<string> =>
  lines.filter((l) => !l.unseen).map((l) => l.text);
const unseen = (lines: ReadonlyArray<Line>): string =>
  lines
    .filter((l) => l.unseen)
    .map((l) => l.text.replace(/\s/gu, ''))
    .join('');

// An .xls with one text box over rows of 15 pt, three of them unless told: 45 pt.
function xlsBox(
  text: string,
  o: {
    down?: number;
    rows?: number;
    face?: string;
    props?: ReadonlyArray<ArtProp>;
    tertiary?: ReadonlyArray<ArtProp>;
  } = {},
): SheetDoc {
  const { down = 1, rows = 3, face = 'Arial', props = [], tertiary = [] } = o;
  return readXlsToSheetDoc(
    buildXls({
      styleRecords: [fontRec({ name: face, sizePt: 10 }), msoDrawingGroupRec([], [])],
      sheets: [
        {
          name: 'S',
          records: [
            numberRec(0, 0, 1),
            msoDrawingShapesRec([
              { shapeType: 202, hasText: true, anchorCells: [1, 1, 3, 1 + rows], props, tertiary },
            ]),
            ...txoRecs(text, { across: 1, down, runs: [[0, 0]] }),
          ],
        },
      ],
    }),
  );
}

describe('the words of an .xls text box that has no room for them', () => {
  it('are the lines that fit, the rest in the text alone', () => {
    const lines = laid(xlsBox(SIX));
    // Of 37.8 pt between the insets a line of Arial 10 takes 11.5.
    expect(seen(lines)).toEqual(['one', 'two', 'three']);
    expect(unseen(lines)).toBe('fourfivesix');
  });

  it('stand by the box’s anchor as though they were all of them', () => {
    const top = laid(xlsBox(SIX)).find((l) => l.text === 'one')!.y;
    const middle = laid(xlsBox(SIX, { down: 2 })).find((l) => l.text === 'one')!.y;
    const foot = laid(xlsBox(SIX, { down: 3 })).find((l) => l.text === 'one')!.y;
    expect(foot - top).toBeCloseTo(2 * (middle - top), 5);
    expect(foot - top).toBeCloseTo(37.8 - 34.5, 1);
  });

  it('are the first line at least', () => {
    const lines = laid(xlsBox('one\ntwo', { rows: 1 }));
    expect(seen(lines)).toEqual(['one']);
    expect(unseen(lines)).toBe('two');
  });

  it('are all of them where Excel fitted the box to them', () => {
    expect(seen(laid(xlsBox(SIX, { props: [[0xbf, FITTED]] })))).toHaveLength(6);
  });

  it('are all of them where an Excel that knows DrawingML left its own copy', () => {
    expect(seen(laid(xlsBox(SIX, { tertiary: COPY })))).toHaveLength(6);
  });

  it('are all of them in LibreOffice', () => {
    expect(seen(laid(xlsBox(SIX), { layoutProfile: 'libreoffice' }))).toHaveLength(6);
  });

  it('are set narrower where only our stand-in for their font makes a line too many', () => {
    const words = Array(8).fill('seven').join(' ');
    const two = 'seven seven';
    const three = 'seven seven seven';
    // In Arial they take four lines, three of which fit…
    const inItsOwn = laid(xlsBox(words));
    expect(seen(inItsOwn)).toEqual([two, two, two]);
    expect(unseen(inItsOwn)).toBe('sevenseven');
    // …and in a face we have not, which may be a tenth narrower, all of them.
    const inStandIn = laid(xlsBox(words, { face: 'Nobody Has This' }));
    expect(seen(inStandIn)).toEqual([three, three, two]);
    expect(unseen(inStandIn)).toBe('');
  });
});

/** A workbook whose one note stands shown on the sheet, 96 pt wide, and prints there. */
function noted(text: string, o: { rows?: number; noteXml?: string } = {}): SheetDoc {
  const { rows = 2 } = o;
  return readXlsxToSheetDoc(
    buildXlsx({
      sheets: [{ name: 'S', rows: [['1']], pageSetup: { cellComments: 'asDisplayed' } }],
      comments: [
        {
          ref: 'A1',
          author: '',
          text,
          shownAnchor: `2, 0, 1, 0, 4, 0, ${String(1 + rows)}, 0`,
          ...(o.noteXml ? { noteXml: o.noteXml } : {}),
        },
      ],
    }),
  );
}

function noteOf(doc: SheetDoc): ShapeBlock {
  const shapes = sheetDrawings(projectSheetDoc(doc).body).flatMap((b) =>
    b.kind === 'shape' && b.shape.text ? [b.shape] : [],
  );
  expect(shapes).toHaveLength(1);
  return shapes[0]!;
}

describe('a shown note', () => {
  it('shows the lines it has room for, the rest in the text alone', () => {
    const lines = laid(noted(SIX));
    expect(seen(lines)).toEqual(['one', 'two']);
    expect(unseen(lines)).toBe('threefourfivesix');
  });

  it('is shown whole by LibreOffice', () => {
    expect(seen(laid(noted(SIX), { layoutProfile: 'libreoffice' }))).toHaveLength(6);
  });

  it('stands to the side and at the height it says, its margins there alone', () => {
    const { text } = noteOf(
      noted('Hxg', {
        noteXml: '<x:TextHAlign>Center</x:TextHAlign><x:TextVAlign>Bottom</x:TextVAlign>',
      }),
    );
    expect(text!.anchor).toBe('b');
    const [el] = text!.content;
    expect(el?.kind === 'paragraph' && el.paragraph.properties.alignment).toBe('center');
    expect([text!.insetLeft, text!.insetTop, text!.insetRight, text!.insetBottom]).toEqual([
      2.16, 0, 2.16, 1.44,
    ]);
    const plain = noteOf(noted('Hxg')).text!;
    expect([plain.anchor, plain.insetLeft, plain.insetRight]).toEqual(['t', pt(2.16), 0]);
  });
});

describe('the margins Excel leaves round such words', () => {
  const side = (face: string | undefined, sizePt: number): number =>
    automaticMargins({ face, sizePt, left: true, right: false, top: true, bottom: false })
      .insetLeft;

  it('are at the sides what a digit of the font asks for', () => {
    // What Excel states where it writes such a box into an .xlsx.
    expect(side('Arial', 10)).toBe(2.16);
    expect(side('Tahoma', 8)).toBe(2.16);
    expect(side('Times New Roman', 9)).toBe(2.16);
    expect(side('Calibri', 11)).toBe(2.16);
    expect(side('Arial', 12)).toBe(2.88);
    // By the rule: twelve pixels a digit, and four.
    expect(side('Verdana', 14)).toBe(2.88);
    expect(side('Arial', 5)).toBe(1.44);
    expect(side(undefined, 8)).toBe(2.16);
  });
});
