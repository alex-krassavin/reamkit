// Legacy `.doc` files Microsoft Word wrote (tests/fixtures/doc): what the reader
// lost on them — a floating picture, a merged cell's span in one row only, a cell
// of two paragraphs, text colour, repeated header rows and where a list level
// puts its items — and the same structures built byte by byte, so each sprm is
// pinned on its own.

import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildDoc } from './fixtures/build-doc';
import type { BodyElement, ImageBlock, Paragraph, Run, Table } from '@/core/document-model';

import { writeMarkdown } from '@/markdown/markdown-writer';
import { readDoc } from '@/word/doc/doc-reader';
import { readDocx } from '@/word/docx-reader';
import { writeDocx } from '@/word/docx-writer';

const CM = String.fromCharCode(0x07); // table cell mark

function load(name: string): ReturnType<typeof readDoc> {
  return readDoc(new Uint8Array(readFileSync(`tests/fixtures/doc/${name}`)));
}

const F10 = load('F10-word-images.doc');
const F11 = load('F11-word-merged-cells.doc');

function tables(body: ReadonlyArray<BodyElement>): Array<Table> {
  return body.flatMap((el) => (el.kind === 'table' ? [el.table] : []));
}

function images(body: ReadonlyArray<BodyElement>): Array<ImageBlock> {
  return body.flatMap((el) => (el.kind === 'image' ? [el.image] : []));
}

function runs(body: ReadonlyArray<BodyElement>): Array<Run> {
  return body.flatMap((el) => (el.kind === 'paragraph' ? el.paragraph.runs : []));
}

// The list item whose number (its first run) reads `marker`.
function listItem(body: ReadonlyArray<BodyElement>, marker: string): Paragraph {
  const hit = body.find((el) => el.kind === 'paragraph' && el.paragraph.runs[0]?.text === marker);
  if (hit?.kind !== 'paragraph') throw new Error(`no list item numbered "${marker}"`);
  return hit.paragraph;
}

// The text of each paragraph of a cell (or any body), without the
// zero-width space an empty paragraph carries.
function paragraphTexts(body: ReadonlyArray<BodyElement>): Array<string> {
  return body.flatMap((el) =>
    el.kind === 'paragraph'
      ? [
          el.paragraph.runs
            .map((r) => r.text)
            .join('')
            .replace(/\u200b/g, ''),
        ]
      : [],
  );
}

describe('legacy .doc files written by Word', () => {
  it('reads the floating JPEG as a float wrapped square at the right of the column', () => {
    const pics = images(F10.doc.body);
    expect(pics).toHaveLength(2);
    // The inline PNG stays inline.
    expect(pics[0]?.float).toBeUndefined();
    expect(pics[0]?.width).toBeCloseTo(324, 1);
    const jpeg = pics[1];
    expect(jpeg?.width).toBeCloseTo(151.2, 1);
    expect(jpeg?.height).toBeCloseTo(108, 1);
    expect(jpeg?.float).toMatchObject({
      wrap: 'square',
      wrapSide: 'bothSides',
      posH: { relativeFrom: 'column', align: 'right' },
      posV: { relativeFrom: 'paragraph', offsetPt: 0 },
      wrapDist: { leftPt: 9, rightPt: 9, topPt: 0, bottomPt: 0 },
    });
  });

  it('puts the floating picture before the paragraph it is anchored in', () => {
    const body = F10.doc.body;
    const at = body.findIndex((el) => el.kind === 'image' && el.image.float !== undefined);
    const next = body[at + 1];
    expect(next?.kind).toBe('paragraph');
    expect(paragraphTexts([next!])[0]).toMatch(/^Картинка JPEG справа/);
  });

  it('takes each row its own cell edges: the total row spans four columns', () => {
    const t = tables(F10.doc.body)[0]!;
    expect(t.grid).toHaveLength(5);
    const total = t.rows.at(-1)!;
    expect(total.cells).toHaveLength(2);
    expect(total.cells[0]?.properties.colSpan).toBe(4);
    expect(paragraphTexts(total.cells[0]!.content)).toEqual(['Итого']);
    expect(total.cells[1]?.properties.colSpan).toBeUndefined();
    // The rows above keep five cells and their vertical merge.
    expect(t.rows[0]?.cells).toHaveLength(5);
    expect(t.rows[1]?.cells[1]?.properties.merge).toBe('start');
    expect(t.rows[2]?.cells[1]?.properties.merge).toBe('end');
  });

  it('keeps a merged cell of two paragraphs in one cell', () => {
    const row = tables(F11.doc.body)[1]!.rows[4]!;
    expect(row.cells).toHaveLength(2);
    expect(row.cells[0]?.properties.colSpan).toBe(2);
    expect(paragraphTexts(row.cells[0]!.content)).toEqual(['4', 'Строка 04 — Құрылыс жұмысы']);
    expect(paragraphTexts(row.cells[1]!.content)).toEqual(['05.12.2026']);
  });

  it('does not let a row declaring more cells than it holds break the table', () => {
    // F11's total row declares five cells over two cell marks; the three extra
    // edges are left unused.
    const t = tables(F11.doc.body)[0]!;
    const total = t.rows.at(-1)!;
    expect(total.cells).toHaveLength(2);
    expect(paragraphTexts(total.cells[0]!.content)).toEqual(['Итого']);
  });

  it('reads the cells’ vertical alignment', () => {
    const cells = tables(F11.doc.body).flatMap((t) => t.rows.flatMap((r) => r.cells));
    expect(cells.length).toBeGreaterThan(0);
    expect(cells.every((c) => c.properties.verticalAlign === 'center')).toBe(true);
  });

  it('reads the text colour', () => {
    const red = runs(F10.doc.body).find((r) => r.text.includes('красный'));
    expect(red?.properties.colorHex).toBe('C00000');
    const red11 = runs(F11.doc.body).find((r) => r.text.startsWith('НАЧАЛО F2'));
    expect(red11?.properties.colorHex).toBe('FF0000');
    // Automatic colour is black that follows the background.
    const plain = runs(F10.doc.body).find((r) => r.text.startsWith('Картинка JPEG справа'));
    expect(plain?.properties).toMatchObject({ colorHex: '000000', colorAuto: true });
  });

  it('marks the repeated header rows, including those stated in the Data stream', () => {
    const ts = tables(F10.doc.body);
    // The landscape table's row properties live in a sprmPHugePapx: read, it
    // stays one table of ten columns.
    expect(ts[2]?.rows).toHaveLength(2);
    expect(ts[2]?.grid).toHaveLength(10);
    const headers = ts.flatMap((t, i) =>
      t.rows.flatMap((r, j) => (r.properties.isHeader ? [`${i}:${j}`] : [])),
    );
    expect(headers).toEqual(['0:0', '1:0', '2:0']);
    expect(ts[1]?.rows.every((r) => r.properties.cantSplit)).toBe(true);
  });

  it('puts each list item where its level indents it', () => {
    // F10's items state no indent of their own: level 0 hangs its text at
    // 567 twips with the number at the margin, level 1 a level further in.
    const head = listItem(F10.doc.body, '1.\t');
    expect(head.runs[1]?.text).toBe('Предмет договора');
    expect(head.properties.indentLeft).toBeCloseTo(28.35, 2);
    expect(head.properties.indentFirstLine).toBeCloseTo(-28.35, 2);
    const item = listItem(F10.doc.body, '1.2.\t');
    expect(item.runs[1]?.text).toMatch(/^Орындаушы осы шартқа/);
    expect(item.properties.indentLeft).toBeCloseTo(56.7, 2);
    expect(item.properties.indentFirstLine).toBeCloseTo(-28.35, 2);
  });

  it('reports what it does not read in terms of the drawing layer', () => {
    expect(F10.losses).toHaveLength(1);
    const detail = F10.losses[0]!.detail;
    expect(detail).toMatch(/floating pictures/);
    expect(detail).toMatch(/text boxes, autoshapes and comments are not/);
    expect(detail).not.toMatch(/drawing shapes/);
  });
});

describe('legacy .doc structures built byte by byte', () => {
  it('reads sprmCCv over sprmCIco, and auto as automatic colour', () => {
    const doc = readDoc(
      buildDoc([{ text: 'redbluauto', compressed: false }], {
        formatRuns: [
          { length: 3, colorIco: 6, colorCv: 'C00000' }, // ico 6 is red (FF0000)
          { length: 3, colorIco: 2 }, // blue
          { length: 4, colorCv: 'auto' },
        ],
      }),
    ).doc;
    const [red, blue, auto] = runs(doc.body);
    expect(red?.properties.colorHex).toBe('C00000');
    expect(blue?.properties.colorHex).toBe('0000FF');
    expect(auto?.properties).toMatchObject({ colorHex: '000000', colorAuto: true });
  });

  it('reads the highlight and the run shading', () => {
    const doc = readDoc(
      buildDoc([{ text: 'markshadnone', compressed: false }], {
        formatRuns: [
          { length: 4, highlightIco: 7 }, // yellow
          { length: 4, shadingFill: 'D9D9D9' },
          { length: 4, highlightIco: 0 },
        ],
      }),
    ).doc;
    const [mark, shad, none] = runs(doc.body);
    expect(mark?.properties.highlightColorHex).toBe('FFFF00');
    expect(shad?.properties.shadingColorHex).toBe('D9D9D9');
    expect(none?.properties.highlightColorHex).toBeUndefined();
  });

  it('builds the grid from every row’s edges', () => {
    // Row 1: three cells of 1440; row 2: one cell over the first two, then one.
    const doc = readDoc(
      buildDoc([{ text: `a${CM}b${CM}c${CM}${CM}ab${CM}c${CM}${CM}`, compressed: false }], {
        paraRuns: [
          { length: 2, inTable: true },
          { length: 2, inTable: true },
          { length: 2, inTable: true },
          { length: 1, inTable: true, rowEnd: true, cellEdgesTwips: [0, 1440, 2880, 4320] },
          { length: 3, inTable: true },
          { length: 2, inTable: true },
          { length: 1, inTable: true, rowEnd: true, cellEdgesTwips: [0, 2880, 4320] },
        ],
      }),
    ).doc;
    const t = tables(doc.body)[0]!;
    expect(t.grid).toEqual([72, 72, 72]);
    expect(t.rows[0]?.cells).toHaveLength(3);
    expect(t.rows[1]?.cells.map((c) => c.properties.colSpan ?? 1)).toEqual([2, 1]);
  });

  it('folds a Word 97 horizontal merge into the first cell', () => {
    const doc = readDoc(
      buildDoc([{ text: `ab${CM}${CM}c${CM}${CM}`, compressed: false }], {
        paraRuns: [
          { length: 3, inTable: true },
          { length: 1, inTable: true },
          { length: 2, inTable: true },
          {
            length: 1,
            inTable: true,
            rowEnd: true,
            cellEdgesTwips: [0, 1440, 2880, 4320],
            cellTc: [{ hMerge: 'first' }, { hMerge: 'merged' }, {}],
          },
        ],
      }),
    ).doc;
    const row = tables(doc.body)[0]!.rows[0]!;
    expect(row.cells.map((c) => c.properties.colSpan ?? 1)).toEqual([2, 1]);
    expect(paragraphTexts(row.cells[0]!.content)).toEqual(['ab']);
    expect(paragraphTexts(row.cells[1]!.content)).toEqual(['c']);
  });

  it('reads the header row, cannot-split and the row height', () => {
    const doc = readDoc(
      buildDoc([{ text: `h${CM}${CM}b${CM}${CM}`, compressed: false }], {
        paraRuns: [
          { length: 2, inTable: true },
          {
            length: 1,
            inTable: true,
            rowEnd: true,
            cellEdgesTwips: [0, 1440],
            rowHeader: true,
            rowCantSplit: true,
            rowHeightTwips: -400,
          },
          { length: 2, inTable: true },
          {
            length: 1,
            inTable: true,
            rowEnd: true,
            cellEdgesTwips: [0, 1440],
            rowHeightTwips: 300,
          },
        ],
      }),
    ).doc;
    const [head, body] = tables(doc.body)[0]!.rows;
    expect(head?.properties).toMatchObject({
      isHeader: true,
      cantSplit: true,
      height: 20,
      heightRule: 'exact',
    });
    expect(body?.properties.isHeader).toBeUndefined();
    expect(body?.properties).toMatchObject({ height: 15, heightRule: 'atLeast' });
  });

  // A list whose level 0 hangs its items at 720 twips, 360 of them for the
  // number, and whose level 1 states its indents as Word 2000 does.
  const LISTS = {
    lfos: [7],
    lstfs: [
      {
        lsid: 7,
        levels: [
          {
            nfc: 0,
            xst: [0x0000, 0x2e],
            indentLeftTwips: 720,
            indentFirstTwips: -360,
            markerBold: true,
          },
          {
            nfc: 4,
            xst: [0x0001, 0x29],
            indentLeftTwips: 1440,
            indentFirstTwips: -360,
            indent2000: true,
          },
        ],
      },
    ],
  };

  it('takes a list item’s indents from its level, over its style’s and under its own', () => {
    const doc = readDoc(
      buildDoc([{ text: 'one\rtwo\rthree\r', compressed: false }], {
        styles: [{ istd: 0, kind: 'paragraph', para: { indentLeftTwips: 2880 } }],
        paraRuns: [
          { length: 4, listIlfo: 1, listIlvl: 0 },
          { length: 4, listIlfo: 1, listIlvl: 0, indentLeftTwips: 1080 },
          { length: 6, listIlfo: 1, listIlvl: 1 },
        ],
        lists: LISTS,
      }),
    ).doc;
    const ps = doc.body.flatMap((el) => (el.kind === 'paragraph' ? [el.paragraph] : []));
    expect(ps.map((p) => p.runs[0]?.text)).toEqual(['1.\t', '2.\t', 'a)\t']);
    expect(ps.map((p) => [p.properties.indentLeft, p.properties.indentFirstLine])).toEqual([
      [36, -18], // the level's, not the style's 144
      [54, -18], // its own left indent, the level's hanging one
      [72, -18], // the Word 2000 sprms
    ]);
  });

  it('sets a list item’s number in its mark’s properties with its level’s over them', () => {
    const doc = readDoc(
      buildDoc([{ text: 'one\rtwo\r', compressed: false }], {
        formatRuns: [{ length: 8, sizeHalfPts: 28 }],
        paraRuns: [
          { length: 4, listIlfo: 1, listIlvl: 0 },
          { length: 4, listIlfo: 1, listIlvl: 1 },
        ],
        lists: LISTS,
      }),
    ).doc;
    const markers = doc.body.flatMap((el) =>
      el.kind === 'paragraph' ? [el.paragraph.runs[0]!] : [],
    );
    expect(markers.map((r) => [r.text, r.listMarker])).toEqual([
      ['1.\t', true],
      ['a)\t', true],
    ]);
    expect(markers[0]?.properties).toMatchObject({ bold: true, fontSizePt: 14 });
    expect(markers[1]?.properties.bold).not.toBe(true);
    expect(markers[1]?.properties.fontSizePt).toBe(14);
  });

  // Three items of LISTS: level 0, level 1, level 0.
  const listed = (): ReturnType<typeof readDoc>['doc'] =>
    readDoc(
      buildDoc([{ text: 'one\rtwo\rthree\r', compressed: false }], {
        paraRuns: [
          { length: 4, listIlfo: 1, listIlvl: 0 },
          { length: 4, listIlfo: 1, listIlvl: 1 },
          { length: 6, listIlfo: 1, listIlvl: 0 },
        ],
        lists: LISTS,
      }),
    ).doc;

  it('names each list item’s list and level, and nests them so in markdown', () => {
    const doc = listed();
    const refs = doc.body.flatMap((el) =>
      el.kind === 'paragraph' ? [el.paragraph.properties.numbering] : [],
    );
    expect(refs).toEqual([
      { numId: '1', ilvl: 0 },
      { numId: '1', ilvl: 1 },
      { numId: '1', ilvl: 0 },
    ]);
    expect(new TextDecoder().decode(writeMarkdown(doc).bytes)).toBe('1. one\n   - two\n2. three\n');
  });

  it('writes a list item’s number to .docx as text, with no numbering to name', () => {
    // A .doc gives no Numbering: the writer has none to regenerate the number
    // from, so the number stays and no w:numPr points at a list never written.
    const again = readDocx(writeDocx(listed()).bytes).doc;
    const ps = again.body.flatMap((el) => (el.kind === 'paragraph' ? [el.paragraph] : []));
    expect(ps.map((p) => p.runs.map((r) => r.text).join(''))).toEqual([
      '1.\tone',
      'a)\ttwo',
      '2.\tthree',
    ]);
    expect(ps.map((p) => p.properties.numbering)).toEqual([undefined, undefined, undefined]);
    expect(ps.map((p) => p.properties.indentLeft)).toEqual([36, 72, 36]);
  });
});
