// Legacy `.doc` files Microsoft Word wrote (tests/fixtures/doc): what the reader
// lost on them — a floating picture, a merged cell's span in one row only, a cell
// of two paragraphs, text colour, repeated header rows and where a list level
// puts its items — and the same structures built byte by byte, so each sprm is
// pinned on its own.

import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildDoc } from './fixtures/build-doc';
import type { DocLfoInput, DocListLevel, DocStyleDef } from './fixtures/build-doc';
import type {
  BodyElement,
  Border,
  CellBorders,
  ImageBlock,
  Paragraph,
  Run,
  Table,
} from '@/core/document-model';
import type { FlowDoc } from '@/core/ir/flow';

import { pt } from '@/core/ir/units';
import { flowAsTypeset, flowRenderOptions } from '@/core/converter/project';
import { FontRegistry } from '@/core/font';
import { OpcPackage } from '@/core/opc';
import { layoutStyledDocument } from '@/layout/styled-layout';
import { writeMarkdown } from '@/markdown/markdown-writer';
import { readDoc } from '@/word/doc/doc-reader';
import { readDocx } from '@/word/docx-reader';
import { writeDocx } from '@/word/docx-writer';
import { stBorderRule } from '@/word/st-border';

const FONTS = {
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
};
const CM = String.fromCharCode(0x07); // table cell mark

function load(name: string): ReturnType<typeof readDoc> {
  return readDoc(new Uint8Array(readFileSync(`tests/fixtures/doc/${name}`)));
}

const F10 = load('F10-word-images.doc');
const F17 = load('F17-word-complex-script.doc');
const F18 = load('F18-word-languages.doc');
const F19 = load('F19-word-notes.doc');
const F20 = load('F20-word-table-borders.doc');
const F22 = load('F22-word-font-table.doc');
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

// Every paragraph of a body, those in its tables' cells included, in order.
function allParagraphs(body: ReadonlyArray<BodyElement>): Array<Paragraph> {
  return body.flatMap((el) =>
    el.kind === 'paragraph'
      ? [el.paragraph]
      : el.kind === 'table'
        ? el.table.rows.flatMap((row) => row.cells.flatMap((cell) => allParagraphs(cell.content)))
        : [],
  );
}

// What a list item's number reads: its marker runs, and what follows them.
function markerOf(p: Paragraph): string {
  return p.runs
    .filter((r) => r.listMarker === true)
    .map((r) => r.text)
    .join('');
}

// A .doc written as a .docx, and the .docx read back.
function viaDocx(doc: FlowDoc): { readonly again: FlowDoc; readonly numberingXml: string } {
  const { bytes } = writeDocx(doc);
  const part = OpcPackage.open(bytes).getPart('word/numbering.xml');
  return {
    again: readDocx(bytes).doc,
    numberingXml: part ? new TextDecoder().decode(part) : '',
  };
}

// The list items of a body as the numbers, references and indents they stand
// at, and what their numbers are set in.
function listItems(body: ReadonlyArray<BodyElement>) {
  return allParagraphs(body)
    .filter((p) => p.properties.numbering !== undefined)
    .map((p) => {
      const marker = p.runs.find((r) => r.listMarker === true)?.properties;
      return {
        marker: markerOf(p),
        ref: p.properties.numbering,
        left: p.properties.indentLeft,
        firstLine: p.properties.indentFirstLine,
        bold: marker?.bold === true,
        size: marker?.fontSizePt,
      };
    });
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

  it('writes its numbered headings to .docx as Word lists, 1. and 1.1. as they were', () => {
    const items = listItems(F10.doc.body);
    expect(items.map((i) => i.marker)).toEqual([
      '1.\t',
      '1.1.\t',
      '1.2.\t',
      '2.\t',
      '2.1.\t',
      '2.2.\t',
    ]);
    const { again, numberingXml } = viaDocx(F10.doc);
    expect(numberingXml).toContain('<w:lvlText w:val="%1."/>');
    expect(numberingXml).toContain('<w:lvlText w:val="%1.%2."/>');
    expect(listItems(again.body)).toEqual(items);
  });

  it('reports what it does not read in terms of the drawing layer', () => {
    expect(F10.losses).toHaveLength(1);
    const detail = F10.losses[0]!.detail;
    expect(detail).toMatch(/floating pictures/);
    expect(detail).toMatch(/text boxes and autoshapes \(/);
    expect(detail).toMatch(
      /comments, WordArt and a shape's adjust handles, shadow and 3-D are not/,
    );
    expect(detail).not.toMatch(/drawing shapes/);
  });

  // F22's rows are ten letters in a font of the probe's, then " X<row>": Word
  // set each font it lacks in the face its FFN picks, measured by where the X
  // stands (see the fixture's README).
  const fontOfRow = (body: ReadonlyArray<BodyElement>, row: string): string | undefined =>
    body.flatMap((el) =>
      el.kind === 'paragraph' && el.paragraph.runs.some((r) => r.text.endsWith(` Xa${row}`))
        ? [el.paragraph.runs[0]!.properties.fontFamily?.ascii]
        : [],
    )[0];

  it('reads what the font table says of each font: family, charset and alternate name', () => {
    const table = F22.doc.fontTable!;
    expect(table.get('panswisstimesj')).toEqual({
      altName: 'Georgia',
      family: 'swiss',
      charset: '00',
    });
    expect(table.get('panswissarialj')).toEqual({ family: 'roman', charset: '00' });
    expect(table.get('panscriptcomicq')).toEqual({
      altName: 'Calibri',
      family: 'script',
      charset: '00',
    });
    expect(table.get('autofamq')).toEqual({ altName: 'Calibri', family: 'auto', charset: '00' });
    expect(table.get('cyrswissj')).toEqual({ family: 'roman', charset: 'CC' });
    expect(table.get('ms mincho')).toEqual({
      altName: 'ＭＳ 明朝',
      family: 'modern',
      charset: '80',
    });
    expect(fontOfRow(F22.doc.body, 'PA')).toBe('PanSwissArialJ');
  });

  it("under 'word', sets a font Word lacks in the face its font table picks, as Word does", () => {
    const body = flowAsTypeset(F22.doc, 'word').body;
    const rows = [
      'PA',
      'PB',
      'PC',
      'PD',
      'PF',
      'PH',
      'PJ',
      'TR',
      'CR',
      'N6',
      'NG',
      'PI',
      'AU',
      'N7',
    ];
    expect(Object.fromEntries(rows.map((row) => [row, fontOfRow(body, row)]))).toEqual({
      // the FFNs patched: no alternate name, so the family; or an alternate
      // name Word has; or one it lacks, passed over for the family
      PA: 'Cambria',
      PB: 'Calibri',
      PC: 'Georgia',
      PD: 'Verdana',
      PF: 'Calibri',
      PH: 'Cambria',
      PJ: 'Cambria',
      TR: 'Cambria',
      CR: 'Cambria',
      N6: 'Calibri',
      NG: 'Cambria',
      // as Word saved them: the face it set the font in, as the alternate name
      PI: 'Calibri',
      AU: 'Cambria',
      // a name Word takes for one of its own fonts
      N7: 'Times New Roman',
    });
    expect(fontOfRow(flowAsTypeset(F22.doc, undefined).body, 'PA')).toBe('PanSwissArialJ');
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

  it('reads a TC80 edge of no line as none, and one all zero as unset', () => {
    // brcType 0 with a width, and brcNil (type 0xFF): the cell takes the
    // table's border away there, as Word draws it; all four bytes 0 state
    // nothing, and the table's border holds.
    const doc = readDoc(
      buildDoc([{ text: `a${CM}${CM}`, compressed: false }], {
        paraRuns: [
          { length: 2, inTable: true },
          {
            length: 1,
            inTable: true,
            rowEnd: true,
            cellEdgesTwips: [0, 1440],
            cellTc: [
              {
                borders: {
                  top: { widthEighthPt: 4, brcType: 0, ico: 0 },
                  left: { widthEighthPt: 255, brcType: 255, ico: 255 },
                  bottom: { widthEighthPt: 4, brcType: 1, ico: 6 },
                },
              },
            ],
          },
        ],
      }),
    ).doc;
    const t = tables(doc.body)[0]!;
    expect(t.properties.borders).toBeUndefined();
    expect(t.rows[0]?.cells[0]?.properties.borders).toEqual({
      top: { style: 'none' },
      left: { style: 'none' },
      bottom: { style: 'single', width: 0.5, colorHex: 'FF0000' },
    });
  });

  it('takes a cell border’s type from sprmTCellBrcType over its TC80', () => {
    // Word writes an outset (26) or inset (27) edge as thickThinLargeGap (18)
    // or thinThickLargeGap (17) in the TC80, and the true type of every side
    // in sprmTCellBrcType, top, left, bottom, right, leaving out the cells
    // after the last that needs it. Word draws outset and inset as a single
    // line; the second cell keeps its TC80's types.
    const doc = readDoc(
      buildDoc([{ text: `a${CM}b${CM}${CM}`, compressed: false }], {
        paraRuns: [
          { length: 4, inTable: true },
          {
            length: 1,
            inTable: true,
            rowEnd: true,
            cellEdgesTwips: [0, 1440, 2880],
            cellTc: [
              {
                borders: {
                  top: { widthEighthPt: 12, brcType: 18, ico: 1 },
                  left: { widthEighthPt: 12, brcType: 17, ico: 1 },
                  bottom: { widthEighthPt: 12, brcType: 1, ico: 1 },
                  right: { widthEighthPt: 12, brcType: 6, ico: 1 },
                },
              },
              {
                borders: {
                  top: { widthEighthPt: 12, brcType: 7, ico: 1 },
                  left: { widthEighthPt: 12, brcType: 18, ico: 1 },
                },
              },
            ],
            cellBrcTypes: [[26, 27, 1, 6]],
          },
        ],
      }),
    ).doc;
    const [a, b] = tables(doc.body)[0]!.rows[0]!.cells;
    const line = (style: Border['style'], width = 1.5): Border => ({
      style,
      width: pt(width),
      colorHex: '000000',
    });
    expect(a!.properties.borders).toEqual({
      top: line('single'),
      left: line('single'),
      bottom: line('single'),
      right: line('dotted'),
    });
    // A thickThinLargeGap at w:sz 12: a 0.75 pt line, a 1.5 pt gap, a 1.5 pt line.
    expect(b!.properties.borders).toEqual({
      top: line('dashed'),
      left: {
        style: 'double',
        width: pt(3.75),
        parts: [0.75, 1.5, 1.5],
        spelled: { val: 'thickThinLargeGap', sz: 12 },
        colorHex: '000000',
      },
    });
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
    // The second level is lettered, which markdown numbers as it does a
    // .docx's: in digits, with the loss reported.
    const md = writeMarkdown(doc);
    expect(new TextDecoder().decode(md.bytes)).toBe('1. one\n   1. two\n2. three\n');
    expect(md.losses.map((l) => l.detail)).toContain('lowerLetter list markers render as decimal');
  });

  it('writes its lists to .docx as Word lists that number back the same', () => {
    const doc = listed();
    const { again, numberingXml } = viaDocx(doc);
    // The numbers come back from numbering.xml, not from the text.
    expect(numberingXml).toContain('<w:lvlText w:val="%1."/>');
    expect(numberingXml).toContain('<w:numFmt w:val="lowerLetter"/><w:lvlText w:val="%2)"/>');
    expect(numberingXml).toContain('<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>');
    expect(listItems(again.body)).toEqual(listItems(doc.body));
    expect(listItems(again.body).map((i) => [i.marker, i.left, i.bold])).toEqual([
      ['1.\t', 36, true],
      ['a)\t', 72, false],
      ['2.\t', 36, true],
    ]);
    // Each number once: the marker is not written as text beside the list.
    const texts = allParagraphs(again.body).map((p) => p.runs.map((r) => r.text).join(''));
    expect(texts).toEqual(['1.\tone', 'a)\ttwo', '2.\tthree']);
  });

  it('keeps an item’s own indents over its level’s through .docx, the ones at zero too', () => {
    const doc = readDoc(
      buildDoc([{ text: 'one\rtwo\rthree\r', compressed: false }], {
        styles: [{ istd: 0, kind: 'paragraph', para: { indentLeftTwips: 2880 } }],
        paraRuns: [
          { length: 4, listIlfo: 1, listIlvl: 0 },
          { length: 4, listIlfo: 1, listIlvl: 0, indentLeftTwips: 0, indentFirstTwips: 0 },
          { length: 6, listIlfo: 1, listIlvl: 1, indentLeftTwips: 1080 },
        ],
        lists: LISTS,
      }),
    ).doc;
    const items = listItems(doc.body);
    expect(items.map((i) => [i.left, i.firstLine])).toEqual([
      [36, -18],
      [0, 0],
      [54, -18],
    ]);
    expect(listItems(viaDocx(doc).again.body)).toEqual(items);
  });

  it('sets the number in the mark’s size through .docx, as Word does', () => {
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
    const items = listItems(doc.body);
    expect(items.map((i) => [i.bold, i.size])).toEqual([
      [true, 14],
      [false, 14],
    ]);
    expect(listItems(viaDocx(doc).again.body)).toEqual(items);
  });

  // A list of one level 0 numbered "1.", and its items: the LFO each names.
  const DECIMAL: DocListLevel = { nfc: 0, xst: [0x0000, 0x2e] };
  const itemsOf = (lfos: ReadonlyArray<DocLfoInput>, ilfos: ReadonlyArray<number>): FlowDoc => {
    const text = ilfos.map((_, i) => `i${i}\r`).join('');
    return readDoc(
      buildDoc([{ text, compressed: false }], {
        paraRuns: ilfos.map((ilfo, i) => ({ length: `i${i}\r`.length, listIlfo: ilfo })),
        lists: { lfos, lstfs: [{ lsid: 7, levels: [DECIMAL] }] },
      }),
    ).doc;
  };
  const markers = (doc: FlowDoc): Array<string> => listItems(doc.body).map((i) => i.marker);

  it('numbers the items of two LFOs over one list as one list, through .docx too', () => {
    // Word counts a list, not an LFO: the two are its w:nums over one w:abstractNum.
    const doc = itemsOf([7, 7], [1, 2, 1, 2]);
    expect(markers(doc)).toEqual(['1.\t', '2.\t', '3.\t', '4.\t']);
    const { again, numberingXml } = viaDocx(doc);
    expect(numberingXml).toContain('<w:num w:numId="2"><w:abstractNumId w:val="0"/></w:num>');
    expect(markers(again)).toEqual(markers(doc));
  });

  it('starts a level again where an LFO that says so is first used (LFOLVL fStartAt)', () => {
    const doc = itemsOf([7, { lsid: 7, overrides: [{ ilvl: 0, startAt: 5 }] }], [1, 1, 2, 2, 1]);
    expect(markers(doc)).toEqual(['1.\t', '2.\t', '5.\t', '6.\t', '7.\t']);
    const { again, numberingXml } = viaDocx(doc);
    expect(numberingXml).toContain(
      '<w:lvlOverride w:ilvl="0"><w:startOverride w:val="5"/></w:lvlOverride>',
    );
    expect(markers(again)).toEqual(markers(doc));
  });

  it('numbers an LFO’s items by the level it redefines (LFOLVL fFormatting)', () => {
    // As 53379.doc's LFO 2 does, with the bits Word leaves set beside the flag.
    const roman: DocListLevel = { nfc: 1, xst: [0x28, 0x0000, 0x29], follow: 1 };
    const doc = itemsOf([7, { lsid: 7, overrides: [{ ilvl: 0, lvl: roman }] }], [1, 2, 1]);
    expect(markers(doc)).toEqual(['1.\t', '(II) ', '3.\t']);
    const { again, numberingXml } = viaDocx(doc);
    expect(numberingXml).toMatch(
      /<w:lvlOverride w:ilvl="0"><w:lvl w:ilvl="0"><w:start w:val="1"\/><w:numFmt w:val="upperRoman"\/><w:suff w:val="space"\/><w:lvlText w:val="\(%1\)"\/>/,
    );
    expect(markers(again)).toEqual(markers(doc));
  });

  it('numbers the levels above a legal level in digits (LVLF.fLegal)', () => {
    const doc = readDoc(
      buildDoc([{ text: 'a\rb\r', compressed: false }], {
        paraRuns: [
          { length: 2, listIlfo: 1, listIlvl: 0 },
          { length: 2, listIlfo: 1, listIlvl: 1 },
        ],
        lists: {
          lfos: [7],
          lstfs: [
            {
              lsid: 7,
              levels: [
                { nfc: 1, xst: [0x0000, 0x2e] },
                { nfc: 0, xst: [0x0000, 0x2e, 0x0001], legal: true },
              ],
            },
          ],
        },
      }),
    ).doc;
    expect(markers(doc)).toEqual(['I.\t', '1.1\t']);
    const { again, numberingXml } = viaDocx(doc);
    expect(numberingXml).toContain('<w:isLgl/>');
    expect(markers(again)).toEqual(markers(doc));
  });

  it('numbers a simple list’s items at its one level, whatever level they say', () => {
    const doc = readDoc(
      buildDoc([{ text: 'a\rb\r', compressed: false }], {
        paraRuns: [
          { length: 2, listIlfo: 1, listIlvl: 0 },
          { length: 2, listIlfo: 1, listIlvl: 3 },
        ],
        lists: { lfos: [7], lstfs: [{ lsid: 7, simple: true, levels: [DECIMAL] }] },
      }),
    ).doc;
    expect(listItems(doc.body).map((i) => [i.marker, i.ref?.ilvl])).toEqual([
      ['1.\t', 0],
      ['2.\t', 0],
    ]);
    expect(markers(viaDocx(doc).again)).toEqual(markers(doc));
  });

  it('writes the numbering of a list that stands in a table cell', () => {
    const doc = readDoc(
      buildDoc([{ text: `one${CM}two${CM}${CM}`, compressed: false }], {
        paraRuns: [
          { length: 4, inTable: true, listIlfo: 1 },
          { length: 4, inTable: true, listIlfo: 1 },
          { length: 1, inTable: true, rowEnd: true, cellEdgesTwips: [0, 2000, 4000] },
        ],
        lists: { lfos: [7], lstfs: [{ lsid: 7, levels: [DECIMAL] }] },
      }),
    ).doc;
    expect(markers(doc)).toEqual(['1.\t', '2.\t']);
    const { again, numberingXml } = viaDocx(doc);
    expect(numberingXml).not.toBe('');
    expect(markers(again)).toEqual(markers(doc));
  });
});

// What Word prints as each list item's number in F13–F15, read from Word for
// Mac (`list string` by AppleScript): [the paragraph's text, Word's marker].
const WORD_LIST_STRINGS = JSON.parse(
  readFileSync('tests/fixtures/doc/word-list-strings.json', 'utf8'),
) as Record<string, ReadonlyArray<readonly [string, string]>>;

// Each list item of a body as [its text, its number without the tab or the
// space after it] — what Word's `list string` reads.
function numbersByText(body: ReadonlyArray<BodyElement>): Array<readonly [string, string]> {
  return allParagraphs(body)
    .filter((p) => p.properties.numbering !== undefined)
    .map((p) => [
      p.runs
        .filter((r) => r.listMarker !== true)
        .map((r) => r.text)
        .join(''),
      p.runs
        .filter((r) => r.listMarker === true && r.listMarkerSpace !== true)
        .map((r) => r.text)
        .join('')
        .replace(/\t$/, ''),
    ]);
}

describe('the numbers of a .doc, as Word prints them', () => {
  // F13: a list in each number format Word writes to a .doc (MSONFC 0–59 and
  // none), items started at 1, 2, 28, 1234 and 0.
  it('numbers every item of Word’s .doc in each format as Word does, through .docx too', () => {
    const name = 'F13-word-number-formats.doc';
    const { doc } = load(name);
    const word = WORD_LIST_STRINGS[name]!;
    expect(word).toHaveLength(350);
    expect(numbersByText(doc.body)).toEqual(word);
    expect(numbersByText(viaDocx(doc).again.body)).toEqual(word);
  });

  // F14: Word's own .doc with its levels' nfc patched in place to the codes
  // Word never writes from a .docx: 40, its own formats 60–68 (Greek, padded,
  // Turkish, Bulgarian), the codes of no format (69, 100, 254) and none (255),
  // each level numbered "(%1)".
  it('numbers the codes Word does not write from a .docx as Word does, through .docx too', () => {
    const name = 'F14-word-number-codes.doc';
    const { doc } = load(name);
    const word = WORD_LIST_STRINGS[name]!;
    expect(word).toHaveLength(476);
    expect(numbersByText(doc.body)).toEqual(word);
    const { again, numberingXml } = viaDocx(doc);
    expect(numbersByText(again.body)).toEqual(word);
    // Word's own formats go out as Word writes them, decimal for any other reader.
    expect(numberingXml).toContain(
      '<mc:AlternateContent><mc:Choice Requires="w14"><w:numFmt w:val="custom" w:format="α, β, γ, ..."/></mc:Choice><mc:Fallback><w:numFmt w:val="decimal"/></mc:Fallback></mc:AlternateContent>',
    );
    // A code of no format prints nothing, as Word writes it: none, no text.
    expect(numberingXml).toContain('<w:numFmt w:val="none"/><w:lvlText w:val=""/>');
    expect(numberingXml).toContain('<w:numFmt w:val="none"/><w:lvlText w:val="(%1)"/>');
  });

  // F15: four LFOs over one list, the third starting it again at 5 and the
  // fourth redefining its level as "(%1)" in capital Roman numerals.
  it('numbers the items of Word’s four LFOs over one list as Word does', () => {
    const name = 'F15-word-list-overrides.doc';
    const { doc } = load(name);
    const word = WORD_LIST_STRINGS[name]!;
    expect(word.map(([, n]) => n)).toEqual([
      '1.',
      '2.',
      '3.',
      '4.',
      '5.',
      '6.',
      '7.',
      '(VIII)',
      '9.',
    ]);
    expect(numbersByText(doc.body)).toEqual(word);
    expect(numbersByText(viaDocx(doc).again.body)).toEqual(word);
  });

  // F16: lists in the body and in every band of a section (even, default and
  // first-page header and footer), then a section with a header of its own
  // that takes the rest from the first. Word counts the bands' items in one
  // count of their own, band after band in the order a .doc keeps them; a
  // band two sections share prints the same numbers in both.
  it('numbers the list items of every header and footer as Word does, through .docx too', () => {
    const { doc } = load('F16-word-band-lists.doc');
    const word = [
      ['s1-header-even', [['eh', '1.']]],
      [
        's1-header-default',
        [
          ['dh-a', '2.'],
          ['dh-b', 'A.'],
          ['dh-c', '3.'],
        ],
      ],
      ['s1-header-first', [['fh', '6.']]],
      ['s1-footer-even', [['ef', '4.']]],
      ['s1-footer-default', [['df', '5.']]],
      ['s1-footer-first', [['ff', '7.']]],
      ['s2-header-even', [['eh', '1.']]],
      ['s2-header-default', [['dh2', '8.']]],
      ['s2-header-first', [['fh', '6.']]],
      ['s2-footer-even', [['ef', '4.']]],
      ['s2-footer-default', [['df', '5.']]],
      ['s2-footer-first', [['ff', '7.']]],
    ];
    const body = [
      ['body-a', '1.'],
      ['body-b', '2.'],
      ['body-c', 'A.'],
      ['body-d', '3.'],
    ];
    expect(numbersByText(doc.body)).toEqual(body);
    expect(bandNumbers(doc)).toEqual(word);
    const { again } = viaDocx(doc);
    expect(numbersByText(again.body)).toEqual(body);
    expect(bandNumbers(again)).toEqual(word);
  });
});

// Each section's bands, read as Word's AppleScript reads them: for each, the
// [text, number] of its list items.
function bandNumbers(doc: FlowDoc): Array<readonly [string, Array<readonly [string, string]>]> {
  const sections =
    doc.sections.length > 0
      ? doc.sections.map((s) => s.properties)
      : doc.section
        ? [doc.section]
        : [];
  return sections.flatMap((s, i) =>
    (['header', 'footer'] as const).flatMap((kind) =>
      (['even', 'default', 'first'] as const).map((type) => {
        const ref = (kind === 'header' ? s.headers : s.footers).find((r) => r.type === type);
        const band = ref ? doc.headersFooters?.get(ref.relationshipId) : undefined;
        return [`s${i + 1}-${kind}-${type}`, band ? numbersByText(band) : []] as const;
      }),
    ),
  );
}

// [MS-DOC] §2.6.1 sprmCHps: by default the font size is 20 half-points. A run
// or mark whose CHPX and style chain state no size is 10 pt under every
// layout profile, not the cascade root's 11. Word for Mac reads F13, its own
// .doc of a .docx that states no size, at 10 pt (`font size of font object`
// of its paragraphs and of its Normal style, 2026-12-14), and LibreOffice
// writes F13's Normal style back as w:sz 20.
describe('the size of text a .doc states none for', () => {
  // The sizes of a body's runs, and of its list items' marks.
  const sizes = (body: ReadonlyArray<BodyElement>): Array<number | undefined> => [
    ...new Set(
      allParagraphs(body).flatMap((p) => [
        ...p.runs.map((r) => r.properties.fontSizePt),
        ...(p.properties.numbering ? [p.properties.runProperties?.fontSizePt] : []),
      ]),
    ),
  ];

  it('is 10 pt in Word’s own .doc, through .docx too', () => {
    const { doc } = load('F13-word-number-formats.doc');
    expect(sizes(doc.body)).toEqual([10]);
    expect(sizes(viaDocx(doc).again.body)).toEqual([10]);
  });

  // "ten", an empty paragraph, then "big" at 12 pt.
  const built = (styles?: ReadonlyArray<DocStyleDef>): FlowDoc =>
    readDoc(
      buildDoc([{ text: 'ten\r\rbig\r', compressed: false }], {
        formatRuns: [{ length: 5 }, { length: 4, sizeHalfPts: 24 }],
        ...(styles ? { styles } : {}),
      }),
    ).doc;
  // Each run's text and size; an empty paragraph's, its mark's.
  const textSizes = (doc: FlowDoc): Array<[string, number | undefined]> =>
    allParagraphs(doc.body).flatMap(
      (p): Array<[string, number | undefined]> =>
        p.runs.length > 0
          ? p.runs.map((r) => [r.text, r.properties.fontSizePt])
          : [['', p.properties.runProperties?.fontSizePt]],
    );

  it('is 10 pt under a style sheet that states none, and with no style sheet', () => {
    const want = [
      ['ten', 10],
      ['', 10],
      ['big', 12],
    ];
    expect(textSizes(built([{ istd: 0, kind: 'paragraph' }]))).toEqual(want);
    expect(textSizes(built())).toEqual(want);
  });

  it('is its style’s size when its style states one', () => {
    expect(textSizes(built([{ istd: 0, kind: 'paragraph', chars: { sizeHalfPts: 28 } }]))).toEqual([
      ['ten', 14],
      ['', 14],
      ['big', 12],
    ]);
  });
});

describe('F17: which runs Word marks right-to-left and complex script', () => {
  // Word's own .doc of four runs, each naming Courier New for ASCII and Tahoma
  // for complex script: Arabic under w:rtl, Thai under w:cs, Arabic under
  // neither, Hebrew under both. sprmCFBiDi and sprmCFComplexScripts say which:
  // the slot of the run's fonts its letters are set in turns on them.
  it('reads sprmCFBiDi as w:rtl and sprmCFComplexScripts as w:cs', () => {
    const marked = runs(F17.doc.body)
      .filter((r) => r.text.trim().length > 1)
      .map((r) => [r.text, r.properties.rtl === true, r.properties.complexScript === true]);
    expect(marked).toEqual([
      ['بببببسسسسس', true, false],
      ['กขคงจฉชซญฎ', false, true],
      ['بببببسسسسس', false, false],
      ['שששששםםםםם', true, true],
    ]);
    expect(runs(F17.doc.body)[0]!.properties.fontFamily).toMatchObject({
      ascii: 'Courier New',
      cs: 'Tahoma',
    });
  });
});

describe('F18: the language a .doc spells its list numbers in', () => {
  // Word's own .doc of a list in words and one in ordinal words, over marks
  // in Russian, German and no language, and one item Russian only through its
  // paragraph style. Word for Mac prints each number in its mark's language,
  // the language-less in English, and reads the .doc so as it read the .docx.
  it('spells each number in the language of its paragraph mark, as Word does', () => {
    expect(listItems(F18.doc.body).map((i) => i.marker)).toEqual([
      'Один\t',
      'Два\t',
      'Drei\t',
      'Four\t',
      'Пять\t',
      'Первый\t',
      'Zweite\t',
      'Третий\t',
    ]);
  });

  it("reads sprmCRgLid0 as the runs' language", () => {
    const langs = runs(F18.doc.body)
      .filter((r) => r.listMarker !== true && r.text.length > 0)
      .map((r) => [r.text, r.properties.lang]);
    expect(langs).toEqual([
      ['ru-a', 'ru-RU'],
      ['ru-b', 'ru-RU'],
      ['de-c', 'de-DE'],
      ['none-d', undefined],
      ['style-e', 'ru-RU'],
      ['ru-f', 'ru-RU'],
      ['de-g', 'de-DE'],
      ['ru-h', 'ru-RU'],
    ]);
  });
});

describe('F19: footnotes and endnotes, as Word keeps them in a .doc', () => {
  // Word's own .doc of a .docx with an automatic footnote, one marked "*",
  // one referred to from a table cell, one of two paragraphs with a bold word,
  // one holding a numbered list, and two endnotes, one with a list item. Word
  // for Mac prints the references Alpha1 beta* gamma, Cell2, Deltai epsilon3
  // zetaii, and the notes 1, *, 2, 3 and i, ii.
  const refs = allParagraphs(F19.doc.body).flatMap((p) =>
    p.runs.flatMap((r) =>
      r.footnoteRef !== undefined || r.endnoteRef !== undefined
        ? [[r.footnoteRef ?? `e${r.endnoteRef}`, r.text, r.customMark === true]]
        : [],
    ),
  );
  const noteText = (els: ReadonlyArray<BodyElement> | undefined): Array<string> =>
    allParagraphs(els ?? []).map((p) => p.runs.map((r) => (r.noteNumber ? '#' : r.text)).join(''));

  it('reads each reference where the text makes it, a custom mark as its mark', () => {
    expect(refs).toEqual([
      ['1', '', false],
      ['2', '*', true],
      ['3', '', false],
      ['e1', '', false],
      ['4', '', false],
      ['e2', '', false],
    ]);
  });

  it("reads each note's text, its own number where Word keeps it, and its lists counted as Word counts them", () => {
    expect([...(F19.doc.footnotes?.keys() ?? [])]).toEqual(['1', '2', '3', '4']);
    expect(noteText(F19.doc.footnotes?.get('1'))).toEqual([
      '# First note.',
      'Its second paragraph, with bold in it.',
    ]);
    expect(noteText(F19.doc.footnotes?.get('2'))).toEqual(['* Custom-marked note.']);
    expect(noteText(F19.doc.footnotes?.get('3'))).toEqual(['# Note from a cell.']);
    expect(noteText(F19.doc.footnotes?.get('4'))).toEqual([
      '# A note with a list:',
      '1.\titem one',
      '2.\titem two',
    ]);
    expect(noteText(F19.doc.endnotes?.get('1'))).toEqual(['# First endnote.']);
    expect(noteText(F19.doc.endnotes?.get('2'))).toEqual(['# Second endnote:', '1.\tend item']);
    const bold = runs(F19.doc.footnotes?.get('1') ?? []).find((r) => r.text === 'bold');
    expect(bold?.properties.bold).toBe(true);
    // No numerals named: Word's own, 1, 2, 3 and i, ii, iii.
    expect([F19.doc.footnoteFormat, F19.doc.endnoteFormat]).toEqual([undefined, undefined]);
  });

  it('reads what its notes open with, a paragraph of its own style and size', () => {
    // Word for Mac sets the first endnote 49.9 pt under the last line of the
    // text: that line's 24.95 and as much again for the separator, a paragraph
    // of the document's Normal, where the one Word has for a file that states
    // none is 12.5 pt tall.
    for (const separators of [F19.doc.footnoteSeparators, F19.doc.endnoteSeparators]) {
      for (const kind of ['separator', 'continuationSeparator'] as const) {
        const story = allParagraphs(separators?.get(kind) ?? []);
        expect(story.map((p) => p.runs.map((r) => r.noteSeparator))).toEqual([[kind]]);
      }
    }
    const laid = layoutStyledDocument(F19.doc.body, {
      registry: FontRegistry.fromBytes(FONTS),
      ...flowRenderOptions(F19.doc),
      layoutProfile: 'word',
    });
    const at = (text: string): number =>
      laid.pages[0]!.commands.flatMap((c) =>
        c.type === 'line' &&
        c.line.tokens
          .map((t) => (t.kind === 'text' ? t.text : ''))
          .join('')
          .includes(text)
          ? [c.baselineY]
          : [],
      )[0]!;
    const step = at('Second endnote') - at('First endnote');
    expect(at('First endnote') - at('Last line')).toBeCloseTo(2 * step, 1);
  });

  it('reads the bit that lays footnotes out as Word 97 did', () => {
    // [MS-DOC] Copts fFtnLayoutLikeWW8: Word's own .doc of a .docx states it
    // where the .docx has w:footnoteLayoutLikeWW8.
    expect([F10, F11, F19].map((f) => f.doc.footnoteLayoutLikeWW8)).toEqual([
      true,
      true,
      undefined,
    ]);
  });

  it('keeps its notes through .docx', () => {
    const { again } = viaDocx(F19.doc);
    expect([...(again.footnoteSeparators?.keys() ?? [])]).toEqual([
      'separator',
      'continuationSeparator',
    ]);
    expect([...(again.footnotes?.keys() ?? [])]).toHaveLength(4);
    expect(noteText(again.footnotes?.get('2'))).toEqual(['* Custom-marked note.']);
    expect(noteText(again.endnotes?.get('2'))).toEqual(['# Second endnote:', '1.\tend item']);
    const custom = runs(again.body).find((r) => r.footnoteRef === '2');
    expect(custom).toMatchObject({ text: '*', customMark: true });
  });
});

describe('F20: the borders of a .doc’s tables, as Word keeps them', () => {
  // Word's own .doc of a .docx with five 3-column tables: one with no
  // borders; one with green 2.25 pt top and bottom and grey rules between
  // its rows; one with every edge whose cells take some away (and one an
  // orange 3 pt bottom); one with borders of cells only; and one whose last
  // two rows state no table borders (a w:tblPrEx), the first of them a 1 pt
  // bottom to each cell. Word for Mac prints them so: no grid where none is
  // stated, an edge one cell takes away drawn by the cell across it.
  const ts = tables(F20.doc.body);
  const line = (width: number, colorHex = '000000', style = 'single'): Border => ({
    style: style as Border['style'],
    width: pt(width),
    colorHex,
  });
  const none: Border = { style: 'none' };
  const cellBorders = (t: Table): Array<Array<CellBorders | undefined>> =>
    t.rows.map((r) => r.cells.map((c) => c.properties.borders));
  const every = (b: Border): CellBorders => ({
    top: b,
    right: b,
    bottom: b,
    left: b,
    insideH: b,
    insideV: b,
  });

  it('draws no grid a table does not state, nor one in F19', () => {
    expect(ts).toHaveLength(5);
    expect(ts[0]!.properties.borders).toBeUndefined();
    expect(
      cellBorders(ts[0]!)
        .flat()
        .every((b) => b === undefined),
    ).toBe(true);
    // F19's 1×2 table, Word's .doc of a .docx table with no borders.
    const t19 = tables(F19.doc.body)[0]!;
    expect(t19.properties.borders).toBeUndefined();
    expect(
      cellBorders(t19)
        .flat()
        .every((b) => b === undefined),
    ).toBe(true);
  });

  it('reads the table’s own borders, their exact colours, and no side it does not state', () => {
    expect(ts[1]!.properties.borders).toEqual({
      top: line(2.25, '00B050'),
      bottom: line(2.25, '00B050'),
      insideH: line(0.5, '808080'),
    });
    expect(ts[2]!.properties.borders).toEqual(every(line(0.5)));
    // F10's tables state theirs (sprmTTableBorders): every edge, 0.5 pt.
    expect(tables(F10.doc.body).every((t) => t.properties.borders?.insideV?.width === 0.5)).toBe(
      true,
    );
  });

  it('reads a cell edge that takes the table’s border away as none, an unset one as unset', () => {
    expect(cellBorders(ts[2]!)).toEqual([
      [{ bottom: none }, { top: none, right: none }, { bottom: none }],
      [{ left: none }, { top: none }, { top: none }],
      // ico 7 is yellow; sprmTCellBottomColor says FFC000, which Word draws.
      [undefined, undefined, { bottom: line(3, 'FFC000') }],
    ]);
  });

  it('reads the borders of cells in a table that states none', () => {
    expect(ts[3]!.properties.borders).toBeUndefined();
    const blue = line(1, '0000FF');
    expect(cellBorders(ts[3]!)).toEqual([
      [{ bottom: line(1.5, 'FF0000') }, undefined, undefined],
      [undefined, { top: blue, left: blue, bottom: blue, right: blue }, undefined],
      // A double's w:sz 4 is each of its two lines: 1.5 pt in all.
      [undefined, undefined, { right: line(1.5, '000000', 'double') }],
    ]);
  });

  it('gives the rows that state other table borders theirs, cell by cell', () => {
    expect(ts[4]!.properties.borders).toEqual(every(line(0.5)));
    const plain = { top: none, bottom: none, left: none, right: none };
    expect(cellBorders(ts[4]!)).toEqual([
      [undefined, undefined, undefined],
      [undefined, undefined, undefined],
      Array(3).fill({ ...plain, bottom: line(1) }),
      Array(3).fill(plain),
    ]);
  });
});

describe('F21: every line pattern of a .doc’s cell borders', () => {
  // Word's own .doc of a .docx whose table boxes a cell in each of the 25
  // patterns Word draws in a cell, at w:sz 4 (column 2) and 12 (column 4).
  // Word writes each as the brcType of the same pattern, and the .doc reads as
  // the .docx does (stBorderRule): the dash-dot pair as dash-dot rules; a
  // double three times w:sz wide, w:sz being one of its lines; a compound or
  // 3-D pattern line by line, as deep as its lines and gaps; a wave, a double
  // wave and a hatched rule in strokes; outset and inset (their true type in
  // sprmTCellBrcType) as a single line.
  const F21 = load('F21-word-border-styles.doc');
  const table = tables(F21.doc.body)[0]!;
  const drawnAs: Record<string, Border['style']> = {
    single: 'single',
    thick: 'thick',
    double: 'double',
    dotted: 'dotted',
    dashed: 'dashed',
    dotDash: 'dashDot',
    dotDotDash: 'dashDotDot',
    triple: 'double',
    thinThickSmallGap: 'double',
    thickThinSmallGap: 'double',
    thinThickThinSmallGap: 'double',
    thinThickMediumGap: 'double',
    thickThinMediumGap: 'double',
    thinThickThinMediumGap: 'double',
    thinThickLargeGap: 'double',
    thickThinLargeGap: 'double',
    thinThickThinLargeGap: 'double',
    wave: 'single',
    doubleWave: 'single',
    dashSmallGap: 'dashSmallGap',
    dashDotStroked: 'single',
    threeDEmboss: 'single',
    threeDEngrave: 'single',
    outset: 'single',
    inset: 'single',
  };
  const cellText = (c: Table['rows'][number]['cells'][number]): string =>
    c.content
      .flatMap((b) => (b.kind === 'paragraph' ? b.paragraph.runs.map((r) => r.text) : []))
      .join('');

  it('reads each pattern as the .docx reads it', () => {
    const rows = table.rows.filter((r) => cellText(r.cells[0]!) !== '');
    expect(rows.map((r) => cellText(r.cells[0]!))).toEqual(Object.keys(drawnAs));
    for (const r of rows) {
      const name = cellText(r.cells[0]!);
      for (const [col, sz] of [
        [1, 4],
        [3, 12],
      ] as const) {
        const box: Border = { ...stBorderRule(name, sz, '000000'), colorHex: '000000' };
        expect(box.style).toBe(drawnAs[name]);
        expect(r.cells[col]!.properties.borders, `${cellText(r.cells[0]!)} at sz ${sz}`).toEqual({
          top: box,
          left: box,
          bottom: box,
          right: box,
        });
      }
    }
  });
});

describe('legacy .doc note numerals built byte by byte', () => {
  it('reads sprmSNfcFtnRef and sprmSNfcEdnRef as the numerals the notes print in', () => {
    // Word's own .doc of fn3.docx, which asks for lowerLetter footnotes and
    // decimal endnotes, states them so in its section: 0x5040 = 4, 0x5042 = 0.
    const text = 'Text\r';
    const doc = readDoc(
      buildDoc([{ text, compressed: false }], {
        sections: [{ length: text.length, noteNumbers: { footnoteNfc: 4, endnoteNfc: 0 } }],
      }),
    ).doc;
    expect([doc.footnoteFormat, doc.endnoteFormat]).toEqual(['lowerLetter', 'decimal']);
    expect(doc.section?.footnoteFormat).toBe('lowerLetter');
  });

  it("reads sprmSNFtn, sprmSRncFtn, sprmSNEdn and sprmSRncEdn as each section's start and restart", () => {
    // Word's own .doc of our probe nstd: its second section starts its notes
    // again at 10 and 6, 0x303C = 0x303E = 1, 0x503F = 10, 0x5041 = 6 (20.12).
    const mark = String.fromCharCode(0x0c); // a section's mark
    const [a, b, c] = [`One${mark}`, `Two${mark}`, 'Three\r'];
    const doc = readDoc(
      buildDoc([{ text: a + b + c, compressed: false }], {
        sections: [
          { length: a.length, bkc: 2, noteNumbers: { footnoteStart: 4, endnoteStart: 2 } },
          {
            length: b.length,
            bkc: 2,
            noteNumbers: { footnoteRnc: 1, footnoteStart: 10, endnoteRnc: 1, endnoteStart: 6 },
          },
          { length: c.length, bkc: 2, noteNumbers: { footnoteRnc: 2, endnoteRnc: 0 } },
        ],
      }),
    ).doc;
    expect(
      doc.sections.map(({ properties: p }) => [
        p.footnoteNumberStart,
        p.footnoteNumberRestart,
        p.endnoteNumberStart,
        p.endnoteNumberRestart,
      ]),
    ).toEqual([
      [4, undefined, 2, undefined],
      [10, 'eachSect', 6, 'eachSect'],
      [undefined, 'eachPage', undefined, 'continuous'],
    ]);
  });
});
