// DOC-1 — legacy `.doc` text extraction. A Word 97–2003 binary file is a CFB
// holding a `WordDocument` stream; its text lives in pieces (the piece table /
// CLX) that are either 16-bit Unicode or 8-bit Windows-1252. These build a
// fixture `.doc` and assert the reader walks the FIB → piece table → pieces back
// to the original text, splits it into paragraphs, and renders to PDF.

import { readFileSync } from 'node:fs';

import { zlibSync } from 'fflate';
import { describe, expect, it } from 'vitest';

import { buildDoc, buildFopt, buildFramePicf, buildPicf } from './fixtures/build-doc';
import type { DocSepMargins, DocShapeInput, DocShapeProp } from './fixtures/build-doc';
import type { BodyElement } from '@/core/document-model';
import type { FlowDoc } from '@/core/ir/flow';
import type { TextLineItem } from '@/layout/page-doc';

import { docReader, readDoc } from '@/word/doc/doc-reader';
import { readDocx } from '@/word/docx-reader';
import { buildShapePaths } from '@/core/drawingml/shape-render';
import { writeDocx } from '@/word/docx-writer';
import { OpcPackage } from '@/core/opc';
import { Ream } from '@/core/converter/ream';
import { FontRegistry } from '@/core/font';
import { flowRenderOptions } from '@/core/converter/project';
import { layoutStyledDocument } from '@/layout/styled-layout';

const CM = String.fromCharCode(0x07); // table cell mark
const PIC = String.fromCharCode(0x01); // picture placeholder char

// A bare WMF (MS-WMF §2.3.2.2 META_HEADER, no placeable header): a window
// extent, one rectangle, the end record.
function bareWmf(): Uint8Array {
  const words = [
    ...[1, 9, 0x0300, 0, 0, 0, 0, 5, 0], // META_HEADER (size patched below)
    ...[5, 0, 0x020c, 100, 200], // META_SETWINDOWEXT 200 × 100
    ...[7, 0, 0x041b, 90, 190, 10, 10], // META_RECTANGLE
    ...[3, 0, 0x0000], // META_EOF
  ];
  words[3] = words.length; // FileSize, in words
  const out = new Uint8Array(words.length * 2);
  words.forEach((w, i) => new DataView(out.buffer).setUint16(i * 2, w, true));
  return out;
}

// [MS-ODRAW] §2.2.25 OfficeArtBlipWMF — one UID, the metafile header, and the
// metafile deflated.
function wmfBlip(metafile: Uint8Array): Uint8Array {
  const packed = zlibSync(metafile);
  const body = new Uint8Array(16 + 34 + packed.length);
  const dv = new DataView(body.buffer);
  dv.setUint32(16, metafile.length, true); // cbSize
  dv.setUint32(16 + 24, packed.length, true); // cbSave
  body[16 + 32] = 0x00; // compression: deflate
  body[16 + 33] = 0xfe; // filter: none
  body.set(packed, 16 + 34);
  return artRecord(0x0, 0x216, 0xf01b, body);
}

// §2.9.165 OfficeArtInlineSpContainer — the shape, then the FBSE whose BLIP it
// draws, the BLIP inside it.
function inlineShape(blip: Uint8Array): Uint8Array {
  const fbse = new Uint8Array(36 + blip.length);
  fbse[0] = 3; // btWin32: WMF
  fbse[1] = 4; // btMacOS: PICT
  new DataView(fbse.buffer).setUint32(20, blip.length, true); // size
  new DataView(fbse.buffer).setUint32(24, 1, true); // cRef
  fbse.set(blip, 36);
  return concatBytes(
    artRecord(0xf, 0, 0xf004, new Uint8Array(0)), // OfficeArtSpContainer
    artRecord(0x2, 3, 0xf007, fbse), // OfficeArtFBSE
  );
}

function artRecord(ver: number, inst: number, type: number, body: Uint8Array): Uint8Array {
  const out = new Uint8Array(8 + body.length);
  const dv = new DataView(out.buffer);
  dv.setUint16(0, ver | (inst << 4), true);
  dv.setUint16(2, type, true);
  dv.setUint32(4, body.length, true);
  out.set(body, 8);
  return out;
}

function concatBytes(...parts: Array<Uint8Array>): Uint8Array {
  const out = new Uint8Array(parts.reduce((n, p) => n + p.length, 0));
  let at = 0;
  for (const p of parts) {
    out.set(p, at);
    at += p.length;
  }
  return out;
}
const F13 = String.fromCharCode(0x13); // field begin
const F14 = String.fromCharCode(0x14); // field separator
const F15 = String.fromCharCode(0x15); // field end
const PB = String.fromCharCode(0x0c); // page break — or, closing a section, its section mark
const COL = String.fromCharCode(0x0e); // column break
const ZWSP = '\u200b'; // the text of an empty paragraph
const FONTS = {
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
  bold: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Bold.ttf')),
};
// The smallest image the decoder accepts — a 1×1 transparent PNG.
const PNG_1x1 = Uint8Array.from(
  Buffer.from(
    'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==',
    'base64',
  ),
);

// The visible text of each paragraph in the FlowDoc body.
function paragraphTexts(doc: FlowDoc): Array<string> {
  return doc.body
    .filter((el) => el.kind === 'paragraph')
    .map((el) => el.paragraph.runs.map((r) => r.text).join(''));
}

// The runs (text + resolved properties) of the document's first paragraph.
function firstParagraphRuns(doc: FlowDoc) {
  const p = doc.body.find((el) => el.kind === 'paragraph');
  return p ? p.paragraph.runs : [];
}

// The paragraph elements of the FlowDoc body.
function paragraphs(doc: FlowDoc) {
  return doc.body.filter((el) => el.kind === 'paragraph');
}

// The text of each line on each page, laid out the way the PDF is.
function pageTexts(doc: FlowDoc): Array<Array<string>> {
  const laid = layoutStyledDocument(doc.body, {
    registry: FontRegistry.fromBytes(FONTS),
    ...flowRenderOptions(doc),
  });
  return laid.pages.map((page) =>
    page.commands
      .filter((c): c is TextLineItem => c.type === 'line')
      .map((l) => l.line.tokens.map((t) => (t.kind === 'text' ? t.text : '')).join('')),
  );
}

// The concatenated text of a table cell's paragraphs.
function cellText(content: ReadonlyArray<BodyElement>): string {
  return content
    .flatMap((el) => (el.kind === 'paragraph' ? el.paragraph.runs.map((r) => r.text) : []))
    .join('');
}

describe('doc reader (DOC-1)', () => {
  it('reads UTF-16 piece text and splits paragraphs at the CR mark', () => {
    const doc = readDoc(buildDoc([{ text: 'Hello world\rSecond line\r', compressed: false }])).doc;
    expect(paragraphTexts(doc)).toEqual(['Hello world', 'Second line']);
  });

  it('reads the section page size from the SEP (landscape Letter, F4)', () => {
    // sprmSXaPage/sprmSYaPage in the first section's Sepx → the FlowDoc section.
    // Landscape Letter: width 15840 twips (11"), height 12240 (8.5") → 792×612pt.
    const doc = readDoc(
      buildDoc([{ text: 'Hi\r', compressed: true }], {
        pageSizeTwips: { width: 15840, height: 12240 },
      }),
    ).doc;
    expect(Math.round(doc.section!.pageSize!.width)).toBe(792);
    expect(Math.round(doc.section!.pageSize!.height)).toBe(612);
    expect(doc.section!.pageSize!.orientation).toBe('landscape');
  });

  it('defaults to US Letter when the section gives no page size', () => {
    const doc = readDoc(buildDoc([{ text: 'Hi\r', compressed: true }])).doc;
    expect(Math.round(doc.section!.pageSize!.width)).toBe(612);
    expect(Math.round(doc.section!.pageSize!.height)).toBe(792);
  });

  it('decodes a compressed (Windows-1252) piece, not Latin-1', () => {
    // 0x97 → em dash (—), 0x92 → right single quote (’) — the cp1252 high range.
    const doc = readDoc(buildDoc([{ text: 'Café — déjà’\r', compressed: true }])).doc;
    expect(paragraphTexts(doc)).toEqual(['Café — déjà’']);
  });

  it('concatenates a compressed and an uncompressed piece in CP order', () => {
    const doc = readDoc(
      buildDoc([
        { text: 'ASCII part ', compressed: true },
        { text: 'Unicode π\r', compressed: false }, // π is only encodable as UTF-16
      ]),
    ).doc;
    expect(paragraphTexts(doc)).toEqual(['ASCII part Unicode π']);
  });

  it('reads the piece table from 0Table when fWhichTblStm is clear', () => {
    const doc = readDoc(
      buildDoc([{ text: 'Zero table stream\r', compressed: false }], { whichTable: '0Table' }),
    ).doc;
    expect(paragraphTexts(doc)).toEqual(['Zero table stream']);
  });

  it('drops control characters and keeps a tab a tab', () => {
    const doc = readDoc(buildDoc([{ text: 'a\tbc\r', compressed: false }])).doc;
    expect(paragraphTexts(doc)).toEqual(['a\tbc']); // the layout sets it on a stop
  });

  it('reads a line break (0x0B) as the end of a line within the paragraph', () => {
    // Word: "Latin" and "Second" on two lines of one paragraph; two breaks leave
    // an empty line between them.
    const LB = String.fromCharCode(0x0b);
    const one = readDoc(buildDoc([{ text: `Latin${LB}Second\r`, compressed: false }])).doc;
    expect(paragraphTexts(one)).toEqual(['Latin\nSecond']);
    expect(pageTexts(one)).toEqual([['Latin', 'Second']]);
    const two = readDoc(buildDoc([{ text: `Latin${LB}${LB}Second\r`, compressed: false }])).doc;
    expect(pageTexts(two)).toEqual([['Latin', '', 'Second']]);
  });

  it('reports the formatting loss and reads no text from an encrypted file', () => {
    const result = readDoc(
      buildDoc([{ text: 'secret\r', compressed: false }], { encrypted: true }),
    );
    expect(paragraphTexts(result.doc)).toEqual(['']); // one empty paragraph
    expect(result.losses[0]).toMatchObject({ severity: 'dropped', feature: 'text' });
    expect(result.losses[0]?.detail).toContain('encrypted');
  });

  it('records a degraded text loss for a normal .doc', () => {
    const result = readDoc(buildDoc([{ text: 'plain\r', compressed: false }]));
    expect(result.losses[0]).toMatchObject({ severity: 'degraded', feature: 'text' });
  });

  it('sniffs a .doc but not a docx zip or random bytes', () => {
    expect(docReader.sniff(buildDoc([{ text: 'x\r', compressed: false }]))).toBe(true);
    expect(docReader.sniff(new Uint8Array([0x50, 0x4b, 0x03, 0x04, 1, 2, 3, 4]))).toBe(false);
    expect(docReader.sniff(new Uint8Array([1, 2, 3, 4, 5, 6, 7, 8]))).toBe(false);
  });

  it('exposes the .doc format id through Ream', () => {
    expect(Ream.parse(buildDoc([{ text: 'hi\r', compressed: false }])).format).toBe('doc');
  });

  it('reads bold/italic run formatting and splits runs at the boundaries', () => {
    // "Bold " bold, "then " plain, "italic" italic, then the paragraph mark.
    const doc = readDoc(
      buildDoc([{ text: 'Bold then italic\r', compressed: false }], {
        formatRuns: [
          { length: 5, bold: true },
          { length: 5 },
          { length: 6, italic: true },
          { length: 1 },
        ],
      }),
    ).doc;
    const runs = firstParagraphRuns(doc);
    expect(runs.map((r) => r.text)).toEqual(['Bold ', 'then ', 'italic']);
    // Properties are post-cascade, so unset toggles resolve to false (not absent).
    expect(runs[0]?.properties.bold).toBe(true);
    expect(runs[0]?.properties.italic).toBeFalsy();
    expect(runs[1]?.properties.bold).toBeFalsy();
    expect(runs[1]?.properties.italic).toBeFalsy();
    expect(runs[2]?.properties.italic).toBe(true);
    expect(runs[2]?.properties.bold).toBeFalsy();
  });

  it('reads font size (half-points) and underline from the CHPX', () => {
    const doc = readDoc(
      buildDoc([{ text: 'x\r', compressed: false }], {
        formatRuns: [{ length: 1, sizeHalfPts: 48, underlineKul: 1 }, { length: 1 }],
      }),
    ).doc;
    const runs = firstParagraphRuns(doc);
    expect(runs).toHaveLength(1);
    expect(runs[0]?.properties.fontSizePt).toBe(24); // 48 half-points
    expect(runs[0]?.properties.underline).toBe('single');
  });

  // 52420.doc's form sets «ЗАДАНИЕ» 3pt apart (sprmCDxaSpace 60) and the
  // caption under a blank «(фамилия, имя, отчество)» as a superscript
  // (sprmCIss 1). Read past, the heading set solid and the caption full size.
  it('reads strike, capitals, raised and lowered text, spacing and scale', () => {
    const doc = readDoc(
      buildDoc([{ text: 'abcdefgh\r', compressed: false }], {
        formatRuns: [
          { length: 1, strike: true },
          { length: 1, caps: true },
          { length: 1, smallCaps: true },
          { length: 1, iss: 1 },
          { length: 1, iss: 2 },
          { length: 1, dxaSpaceTwips: 60 },
          { length: 1, dxaSpaceTwips: -10, charScale: 150 },
          { length: 2, iss: 0, charScale: 100 },
        ],
      }),
    ).doc;
    const runs = firstParagraphRuns(doc);
    expect(runs.map((r) => r.text)).toEqual(['a', 'b', 'c', 'd', 'e', 'f', 'g', 'h']);
    const [a, b, c, d, e, f, g, h] = runs.map((r) => r.properties);
    expect(a?.strike).toBe(true);
    expect(b?.caps).toBe(true);
    expect(c?.smallCaps).toBe(true);
    expect(d?.verticalAlign).toBe('superscript');
    expect(e?.verticalAlign).toBe('subscript');
    expect(f?.letterSpacingPt).toBe(3);
    expect(g?.letterSpacingPt).toBe(-0.5);
    expect(g?.widthScale).toBe(1.5);
    expect(h?.verticalAlign ?? 'baseline').toBe('baseline');
    expect(h?.widthScale ?? 1).toBe(1);
    expect(h?.strike).toBeFalsy();
  });

  it('reads the size a run is kerned from (sprmCHpsKern)', () => {
    const doc = readDoc(
      buildDoc([{ text: 'abc\r', compressed: false }], {
        formatRuns: [{ length: 1, kernHalfPts: 32 }, { length: 1, kernHalfPts: 0 }, { length: 2 }],
      }),
    ).doc;
    const runs = firstParagraphRuns(doc);
    expect(runs.map((r) => [r.text, r.properties.kerningMinPt])).toEqual([
      ['a', 16],
      ['b', 0],
      ['c', undefined],
    ]);
  });

  it('reads paragraph alignment from the PAPX', () => {
    const doc = readDoc(
      buildDoc([{ text: 'Centered\r', compressed: false }], {
        paraRuns: [{ length: 9, jc: 1 }], // jc 1 = center
      }),
    ).doc;
    expect(paragraphs(doc)[0]?.paragraph.properties.alignment).toBe('center');
  });

  it('reads paragraph indents and spacing (twips → points) from the PAPX', () => {
    const doc = readDoc(
      buildDoc([{ text: 'Indented\r', compressed: false }], {
        paraRuns: [
          {
            length: 9,
            indentLeftTwips: 720, // 36pt
            indentFirstTwips: -360, // -18pt (hanging)
            spaceBeforeTwips: 240, // 12pt
            spaceAfterTwips: 120, // 6pt
          },
        ],
      }),
    ).doc;
    const props = paragraphs(doc)[0]?.paragraph.properties;
    expect(props?.indentLeft).toBe(36);
    expect(props?.indentFirstLine).toBe(-18);
    expect(props?.spacingBefore).toBe(12);
    expect(props?.spacingAfter).toBe(6);
  });

  it('reads line spacing from the PAPX: a multiple, at least, or exactly', () => {
    // [MS-DOC] sprmPDyaLine's LSPD: 360 with fMultLinespace is one and a half
    // lines; without it 300 is at least 15pt and −280 exactly 14pt.
    const doc = readDoc(
      buildDoc([{ text: 'Half\rLeast\rExact\rNone\r', compressed: false }], {
        paraRuns: [
          { length: 5, lineSpacing: { dyaLine: 360, multiple: true } },
          { length: 6, lineSpacing: { dyaLine: 300 } },
          { length: 6, lineSpacing: { dyaLine: -280 } },
          { length: 5 },
        ],
      }),
    ).doc;
    expect(
      paragraphs(doc).map(({ paragraph: { properties: p } }) => [p.spacingLine, p.spacingLineRule]),
    ).toEqual([
      [18, 'auto'],
      [15, 'atLeast'],
      [14, 'exact'],
      [12, 'auto'], // single, where the PAPX says nothing
    ]);
  });

  it('gives a paragraph the line spacing of its style, and sets its lines that far apart', () => {
    // 53379.doc sets its notes exactly 9.6pt apart in a style; read as single
    // spacing, they stood 10.3pt apart.
    const doc = readDoc(
      buildDoc([{ text: 'one\vtwo\vthree\r', compressed: false }], {
        styles: [{ istd: 0, kind: 'paragraph', para: { lineSpacing: { dyaLine: -192 } } }],
        paraRuns: [{ length: 14 }],
      }),
    ).doc;
    const props = paragraphs(doc)[0]?.paragraph.properties;
    expect([props?.spacingLine, props?.spacingLineRule]).toEqual([9.6, 'exact']);
    const laid = layoutStyledDocument(doc.body, {
      registry: FontRegistry.fromBytes(FONTS),
      ...flowRenderOptions(doc),
    });
    const ys = laid.pages[0]!.commands.filter((c): c is TextLineItem => c.type === 'line').map(
      (l) => l.baselineY,
    );
    expect(ys).toHaveLength(3);
    expect(ys[1]! - ys[0]!).toBeCloseTo(9.6, 1);
    expect(ys[2]! - ys[1]!).toBeCloseTo(9.6, 1);
  });

  it('reads widow control from the PAPX, on where it says nothing', () => {
    // [MS-DOC] sprmPFWidowControl — Word's Normal sets it, and a paragraph that
    // turns it off says so with a zero.
    const doc = readDoc(
      buildDoc([{ text: 'Off\rOn\r', compressed: false }], {
        paraRuns: [{ length: 4, widowControl: false }, { length: 3 }],
      }),
    ).doc;
    const [off, on] = paragraphs(doc);
    expect(off?.paragraph.properties.widowControl).toBe(false);
    expect(on?.paragraph.properties.widowControl).toBe(true);
  });

  it('applies CHPX run formatting and PAPX paragraph formatting together', () => {
    const doc = readDoc(
      buildDoc([{ text: 'Title\r', compressed: false }], {
        formatRuns: [{ length: 6, bold: true }],
        paraRuns: [{ length: 6, jc: 1 }],
      }),
    ).doc;
    expect(firstParagraphRuns(doc)[0]?.properties.bold).toBe(true);
    expect(paragraphs(doc)[0]?.paragraph.properties.alignment).toBe('center');
  });

  it('gives each paragraph its own PAPX alignment', () => {
    const doc = readDoc(
      buildDoc([{ text: 'Left\rRight\r', compressed: false }], {
        paraRuns: [
          { length: 5, jc: 0 }, // left (default)
          { length: 6, jc: 2 }, // right
        ],
      }),
    ).doc;
    const ps = paragraphs(doc);
    expect(ps[0]?.paragraph.properties.alignment).not.toBe('right');
    expect(ps[1]?.paragraph.properties.alignment).toBe('right');
  });

  it('groups in-table paragraphs into a 2×2 Table (cell mark 0x07, TTP row end)', () => {
    const doc = readDoc(
      buildDoc([{ text: `A${CM}B${CM}C${CM}D${CM}`, compressed: false }], {
        paraRuns: [
          { length: 2, inTable: true }, // "A" + cell mark
          { length: 2, inTable: true, rowEnd: true }, // "B" + cell mark, ends row 1
          { length: 2, inTable: true }, // "C"
          { length: 2, inTable: true, rowEnd: true }, // "D", ends row 2
        ],
      }),
    ).doc;
    const tableEl = doc.body.find((el) => el.kind === 'table');
    expect(tableEl).toBeDefined();
    const t = tableEl?.table;
    expect(t?.rows).toHaveLength(2);
    expect(t?.rows[0]?.cells).toHaveLength(2);
    expect(cellText(t!.rows[0]!.cells[0]!.content)).toBe('A');
    expect(cellText(t!.rows[0]!.cells[1]!.content)).toBe('B');
    expect(cellText(t!.rows[1]!.cells[0]!.content)).toBe('C');
    expect(cellText(t!.rows[1]!.cells[1]!.content)).toBe('D');
  });

  it('keeps the paragraphs before and after a table', () => {
    const doc = readDoc(
      buildDoc([{ text: `Before\rA${CM}B${CM}After\r`, compressed: false }], {
        paraRuns: [
          { length: 7 }, // "Before" + CR — not in a table
          { length: 2, inTable: true }, // "A"
          { length: 2, inTable: true, rowEnd: true }, // "B", ends the row
          { length: 6 }, // "After" + CR — not in a table
        ],
      }),
    ).doc;
    expect(doc.body.map((el) => el.kind)).toEqual(['paragraph', 'table', 'paragraph']);
  });

  it('reads per-cell borders from the TC80 array (DOC-11)', () => {
    const doc = readDoc(
      buildDoc([{ text: `A${CM}B${CM}`, compressed: false }], {
        paraRuns: [
          { length: 2, inTable: true }, // cell A
          {
            length: 2,
            inTable: true,
            rowEnd: true,
            cellEdgesTwips: [0, 1440, 2880], // 2 cells
            // cell A: a 2pt (16/8) red (ico 6) single top border; cell B: no borders.
            cellTc: [{ borders: { top: { widthEighthPt: 16, brcType: 1, ico: 6 } } }, {}],
          },
        ],
      }),
    ).doc;
    const t = doc.body.find((el) => el.kind === 'table')?.table;
    expect(t?.rows[0]?.cells[0]?.properties.borders?.top).toEqual({
      style: 'single',
      width: 2,
      colorHex: 'FF0000',
    });
    expect(t?.rows[0]?.cells[1]?.properties.borders).toBeUndefined();
  });

  it('reads per-cell background shading from sprmTDefTableShd (DOC-11)', () => {
    const doc = readDoc(
      buildDoc([{ text: `A${CM}B${CM}`, compressed: false }], {
        paraRuns: [
          { length: 2, inTable: true },
          {
            length: 2,
            inTable: true,
            rowEnd: true,
            cellEdgesTwips: [0, 1440, 2880],
            cellShadings: ['FFFF00', undefined], // cell A yellow fill, cell B no fill
          },
        ],
      }),
    ).doc;
    const t = doc.body.find((el) => el.kind === 'table')?.table;
    expect(t?.rows[0]?.cells[0]?.properties.shading).toEqual({ colorHex: 'FFFF00' });
    expect(t?.rows[0]?.cells[1]?.properties.shading).toBeUndefined();
  });

  it('resolves a vertical merge into start/end cell roles (DOC-11)', () => {
    const doc = readDoc(
      buildDoc([{ text: `A${CM}B${CM}`, compressed: false }], {
        paraRuns: [
          {
            length: 2,
            inTable: true,
            rowEnd: true,
            cellEdgesTwips: [0, 1440],
            cellTc: [{ vMerge: 'restart' }],
          },
          {
            length: 2,
            inTable: true,
            rowEnd: true,
            cellEdgesTwips: [0, 1440],
            cellTc: [{ vMerge: 'continue' }],
          },
        ],
      }),
    ).doc;
    const t = doc.body.find((el) => el.kind === 'table')?.table;
    expect(t?.rows[0]?.cells[0]?.properties.merge).toBe('start');
    expect(t?.rows[1]?.cells[0]?.properties.merge).toBe('end');
  });

  it('suppresses field codes and keeps the cached result (DOC-6)', () => {
    // "Page {PAGE→1} of {NUMPAGES→3}" — the codes are dropped, the results kept.
    const doc = readDoc(
      buildDoc([
        {
          text: `Page ${F13} PAGE ${F14}1${F15} of ${F13}NUMPAGES${F14}3${F15}\r`,
          compressed: false,
        },
      ]),
    ).doc;
    expect(paragraphTexts(doc)).toEqual(['Page 1 of 3']);
  });

  it('suppresses the whole code of a nested field', () => {
    // An outer field whose code contains a nested field; only the outer result shows.
    const doc = readDoc(
      buildDoc([{ text: `${F13}IF ${F13}A${F14}B${F15} ${F14}RESULT${F15}\r`, compressed: false }]),
    ).doc;
    expect(paragraphTexts(doc)).toEqual(['RESULT']);
  });

  it('reads an inline picture into an image block (DOC-5)', () => {
    const doc = readDoc(
      buildDoc([{ text: `${PIC}\r`, compressed: false }], {
        formatRuns: [
          { length: 1, picOffset: 0 }, // the picture placeholder char
          { length: 1 }, // the CR
        ],
        data: buildPicf(PNG_1x1, 1440, 720), // 72pt × 36pt
      }),
    ).doc;
    const img = doc.body.find((el) => el.kind === 'image');
    expect(img).toBeDefined();
    expect(doc.resources.get(img!.image.resource!)).toEqual(PNG_1x1);
    expect(img!.image.width).toBe(72); // 1440 twips / 20
    expect(img!.image.height).toBe(36); // 720 twips / 20
  });

  it('keeps what the run of a picture alone in its paragraph states', () => {
    // Its line is no lower than one of that run's text in Word (probe ilb).
    const doc = readDoc(
      buildDoc([{ text: `${PIC}\r`, compressed: false }], {
        formatRuns: [{ length: 1, picOffset: 0, sizeHalfPts: 80, hpsPos: 24 }, { length: 1 }],
        data: buildPicf(PNG_1x1, 1440, 720),
      }),
    ).doc;
    const [img] = doc.body;
    if (img?.kind !== 'image') throw new Error('no picture');
    expect(img.image.runProperties).toMatchObject({ fontSizePt: 40, raisePt: 12 });
  });

  it('sets an inline picture in the line its character stands in', () => {
    // As a .docx's: a picture alone is its paragraph; beside text, in a list
    // item or two together, each is a run of the line. After the text, as they
    // were, 53446.doc's two footer logos stood one under the other, and its
    // nine pages took ten.
    const picture = { length: 1, picOffset: 0 };
    const doc = readDoc(
      buildDoc(
        [{ text: `ab${PIC}cd\r${PIC}\t${PIC}\r${PIC}${PIC}\r${PIC}\r${PIC}\r`, compressed: false }],
        {
          formatRuns: [
            ...[{ length: 2 }, picture, { length: 3 }], // ab▣cd¶
            ...[picture, { length: 1 }, picture, { length: 1 }], // ▣ tab ▣¶
            ...[picture, picture, { length: 1 }], // ▣▣¶
            ...[picture, { length: 1 }], // ▣¶
            ...[picture, { length: 1 }], // a list item's ▣¶
          ],
          paraRuns: [
            ...[{ length: 6 }, { length: 4 }, { length: 3 }, { length: 2 }],
            { length: 2, listIlfo: 1, listIlvl: 0 },
          ],
          data: buildPicf(PNG_1x1, 1440, 720),
        },
      ),
    ).doc;
    const lines = doc.body.map((el) =>
      el.kind === 'paragraph'
        ? el.paragraph.runs.map((r) =>
            r.inlineImage ? `[${r.inlineImage.width}x${r.inlineImage.height}]` : r.text,
          )
        : el.kind,
    );
    expect(lines.slice(0, 4)).toEqual([
      ['ab', '[72x36]', 'cd'],
      ['[72x36]', '\t', '[72x36]'],
      ['[72x36]', '[72x36]'],
      'image',
    ]);
    expect(lines[4]).toHaveLength(2); // the marker, then the picture
    expect(lines[4]?.[1]).toBe('[72x36]');
  });

  it('reads an inline metafile from the OfficeArt BLIP its PICF holds', () => {
    // 53379.doc's crest and flow diagram: PICF mm = MM_SHAPE, an
    // OfficeArtInlineSpContainer whose FBSE carries a deflated WMF BLIP.
    const metafile = bareWmf();
    const doc = readDoc(
      buildDoc([{ text: `${PIC}\r`, compressed: false }], {
        formatRuns: [{ length: 1, picOffset: 0 }, { length: 1 }],
        data: buildPicf(inlineShape(wmfBlip(metafile)), 1440, 720),
      }),
    ).doc;
    const img = doc.body.find((el) => el.kind === 'image');
    expect(img).toBeDefined();
    expect(doc.resources.get(img!.image.resource!)).toEqual(metafile);
  });

  it('counts an inline picture it cannot decode among the drawings not read', () => {
    const result = readDoc(
      buildDoc([{ text: `${PIC}Body\r`, compressed: false }], {
        formatRuns: [{ length: 1, picOffset: 0 }, { length: 5 }],
        data: buildPicf(new Uint8Array(64).fill(0x5a), 1440, 720),
      }),
    );
    expect(paragraphTexts(result.doc)).toEqual(['Body']);
    expect(result.losses.map((l) => l.detail).join('\n')).toContain(
      '1 picture that could not be decoded',
    );
  });

  it('drops a picture whose Data stream is absent, without failing', () => {
    const doc = readDoc(
      buildDoc([{ text: `${PIC}Body\r`, compressed: false }], {
        formatRuns: [{ length: 1, picOffset: 0 }, { length: 5 }],
        // no `data` — the picture cannot be resolved
      }),
    ).doc;
    expect(doc.body.find((el) => el.kind === 'image')).toBeUndefined();
    expect(paragraphTexts(doc)).toEqual(['Body']);
  });

  it('renders a .doc with an image to a valid PDF', async () => {
    const pdf = await Ream.parse(
      buildDoc([{ text: `${PIC}\r`, compressed: false }], {
        formatRuns: [{ length: 1, picOffset: 0 }, { length: 1 }],
        data: buildPicf(PNG_1x1, 1440, 1440),
      }),
    ).convert('pdf', {
      fonts: {
        regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
        bold: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Bold.ttf')),
      },
    });
    expect(new TextDecoder().decode(pdf.subarray(0, 5))).toBe('%PDF-');
  });

  it('reads cell widths from sprmTDefTable and stays aligned past it (DOC-7)', () => {
    const doc = readDoc(
      buildDoc([{ text: `A${CM}B${CM}`, compressed: false }], {
        paraRuns: [
          { length: 2, inTable: true },
          // The TTP carries the long sprmTDefTable before the table flags.
          { length: 2, inTable: true, rowEnd: true, cellEdgesTwips: [0, 2880, 4320] },
        ],
      }),
    ).doc;
    const t = doc.body.find((el) => el.kind === 'table')?.table;
    expect(t).toBeDefined();
    // The row was still detected — sprmPFTtp is read after the 2-byte-length sprm.
    expect(t!.rows).toHaveLength(1);
    expect(t!.rows[0]!.cells).toHaveLength(2);
    // 2880 and 1440 twips → 144 and 72 points.
    expect(t!.grid).toEqual([144, 72]);
    expect(t!.rows[0]!.cells[0]!.properties.width).toBe(144);
    expect(t!.rows[0]!.cells[1]!.properties.width).toBe(72);
  });

  it('reads the default header and footer stories (DOC-8)', () => {
    const doc = readDoc(
      buildDoc([{ text: 'Body\r', compressed: false }], {
        headerFooter: { defaultHeader: 'My header', defaultFooter: 'Page footer' },
      }),
    ).doc;
    expect(doc.section?.headers.map((h) => h.type)).toEqual(['default']);
    expect(doc.section?.footers.map((f) => f.type)).toEqual(['default']);
    const hdrId = doc.section!.headers[0]!.relationshipId;
    const ftrId = doc.section!.footers[0]!.relationshipId;
    expect(cellText(doc.headersFooters!.get(hdrId)!)).toBe('My header');
    expect(cellText(doc.headersFooters!.get(ftrId)!)).toBe('Page footer');
    expect(paragraphTexts(doc)).toEqual(['Body']); // the body is unaffected
  });

  it('classifies a first-page header as type "first"', () => {
    const doc = readDoc(
      buildDoc([{ text: 'Body\r', compressed: false }], {
        headerFooter: { firstHeader: 'Cover header' },
      }),
    ).doc;
    expect(doc.section?.headers.map((h) => h.type)).toEqual(['first']);
    const id = doc.section!.headers[0]!.relationshipId;
    expect(cellText(doc.headersFooters!.get(id)!)).toBe('Cover header');
  });

  it('has no header/footer references when the doc has none', () => {
    const doc = readDoc(buildDoc([{ text: 'Body\r', compressed: false }])).doc;
    expect(doc.section?.headers).toEqual([]);
    expect(doc.headersFooters).toBeUndefined();
  });

  it('renders list items with a bullet marker and per-level indent (DOC-9)', () => {
    const doc = readDoc(
      buildDoc([{ text: 'First\rSecond\r', compressed: false }], {
        paraRuns: [
          { length: 6, listIlfo: 1, listIlvl: 0 }, // "First" — list item, level 0
          { length: 7, listIlfo: 1, listIlvl: 1 }, // "Second" — list item, level 1
        ],
      }),
    ).doc;
    const ps = paragraphs(doc);
    expect(ps[0]?.paragraph.runs.map((r) => r.text)).toEqual(['• ', 'First']);
    expect(ps[0]?.paragraph.properties.indentLeft).toBe(18); // level 0 → 18pt
    expect(ps[1]?.paragraph.runs.map((r) => r.text)).toEqual(['◦ ', 'Second']);
    expect(ps[1]?.paragraph.properties.indentLeft).toBe(36); // level 1 → 36pt
  });

  it('renders an arabic numbered list with a running counter (DOC-10)', () => {
    const doc = readDoc(
      buildDoc([{ text: 'A\rB\rC\r', compressed: false }], {
        paraRuns: [
          { length: 2, listIlfo: 1, listIlvl: 0 },
          { length: 2, listIlfo: 1, listIlvl: 0 },
          { length: 2, listIlfo: 1, listIlvl: 0 },
        ],
        // lsid 100: a simple list, level 0 = arabic, template "%0." → 0x0000 + '.'.
        lists: {
          lfos: [100],
          lstfs: [
            { lsid: 100, simple: true, levels: [{ nfc: 0, iStartAt: 1, xst: [0x0000, 0x2e] }] },
          ],
        },
      }),
    ).doc;
    const ps = paragraphs(doc);
    expect(ps[0]?.paragraph.runs.map((r) => r.text)).toEqual(['1.\t', 'A']);
    expect(ps[1]?.paragraph.runs.map((r) => r.text)).toEqual(['2.\t', 'B']);
    expect(ps[2]?.paragraph.runs.map((r) => r.text)).toEqual(['3.\t', 'C']);
  });

  it('renders a lower-letter list (nfc 4) (DOC-10)', () => {
    const doc = readDoc(
      buildDoc([{ text: 'A\rB\r', compressed: false }], {
        paraRuns: [
          { length: 2, listIlfo: 1, listIlvl: 0 },
          { length: 2, listIlfo: 1, listIlvl: 0 },
        ],
        lists: {
          lfos: [7],
          lstfs: [
            { lsid: 7, simple: true, levels: [{ nfc: 4, iStartAt: 1, xst: [0x0000, 0x29] }] },
          ],
        },
      }),
    ).doc;
    const ps = paragraphs(doc);
    expect(ps[0]?.paragraph.runs[0]?.text).toBe('a)\t');
    expect(ps[1]?.paragraph.runs[0]?.text).toBe('b)\t');
  });

  it('renders a multi-level "1.1." numbered list (DOC-10)', () => {
    const doc = readDoc(
      buildDoc([{ text: 'A\rB\r', compressed: false }], {
        paraRuns: [
          { length: 2, listIlfo: 1, listIlvl: 0 },
          { length: 2, listIlfo: 1, listIlvl: 1 },
        ],
        lists: {
          lfos: [5],
          lstfs: [
            {
              lsid: 5,
              simple: false,
              levels: [
                { nfc: 0, iStartAt: 1, xst: [0x0000, 0x2e] }, // "%0."
                { nfc: 0, iStartAt: 1, xst: [0x0000, 0x2e, 0x0001, 0x2e] }, // "%0.%1."
              ],
            },
          ],
        },
      }),
    ).doc;
    const ps = paragraphs(doc);
    expect(ps[0]?.paragraph.runs[0]?.text).toBe('1.\t');
    expect(ps[1]?.paragraph.runs[0]?.text).toBe('1.1.\t');
  });

  it('keeps a bullet (nfc 23) as its glyph, not a number (DOC-10)', () => {
    const doc = readDoc(
      buildDoc([{ text: 'A\r', compressed: false }], {
        paraRuns: [{ length: 2, listIlfo: 1, listIlvl: 0 }],
        lists: {
          lfos: [9],
          lstfs: [{ lsid: 9, simple: true, levels: [{ nfc: 23, xst: [0x2022] }] }], // '•'
        },
      }),
    ).doc;
    expect(paragraphs(doc)[0]?.paragraph.runs[0]?.text).toBe('•\t');
  });

  it('ends each marker in what its level puts after it (ixchFollow)', () => {
    // [MS-DOC] §2.9.150 — 0 a tab, 1 a space, 2 nothing; a bullet as a number.
    // The space is a marker run of its own, as a .docx's `w:suff="space"` is.
    const doc = readDoc(
      buildDoc([{ text: 'A\rB\rC\rD\r', compressed: false }], {
        paraRuns: [
          { length: 2, listIlfo: 1, listIlvl: 0 },
          { length: 2, listIlfo: 2, listIlvl: 0 },
          { length: 2, listIlfo: 3, listIlvl: 0 },
          { length: 2, listIlfo: 4, listIlvl: 0 },
        ],
        lists: {
          lfos: [1, 2, 3, 4],
          lstfs: [
            { lsid: 1, simple: true, levels: [{ nfc: 0, xst: [0x0000, 0x2e], follow: 0 }] },
            { lsid: 2, simple: true, levels: [{ nfc: 0, xst: [0x0000, 0x2e], follow: 1 }] },
            { lsid: 3, simple: true, levels: [{ nfc: 0, xst: [0x0000, 0x2e], follow: 2 }] },
            { lsid: 4, simple: true, levels: [{ nfc: 23, xst: [0x2022], follow: 1 }] },
          ],
        },
      }),
    ).doc;
    expect(paragraphs(doc).map((p) => p.paragraph.runs.map((r) => r.text))).toEqual([
      ['1.\t', 'A'],
      ['1.', ' ', 'B'],
      ['1.', 'C'],
      ['•', ' ', 'D'],
    ]);
    const spaced = paragraphs(doc)[1]!.paragraph.runs[1]!;
    expect([spaced.listMarker, spaced.listMarkerSpace]).toEqual([true, true]);
  });

  it('renders a .doc with a table to a valid PDF', async () => {
    const pdf = await Ream.parse(
      buildDoc([{ text: `A${CM}B${CM}C${CM}D${CM}`, compressed: false }], {
        paraRuns: [
          { length: 2, inTable: true },
          { length: 2, inTable: true, rowEnd: true },
          { length: 2, inTable: true },
          { length: 2, inTable: true, rowEnd: true },
        ],
      }),
    ).convert('pdf', {
      fonts: {
        regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
        bold: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Bold.ttf')),
      },
    });
    expect(new TextDecoder().decode(pdf.subarray(0, 5))).toBe('%PDF-');
  });

  it('renders a formatted .doc to a valid PDF', async () => {
    const pdf = await Ream.parse(
      buildDoc([{ text: 'Bold title\rbody text\r', compressed: false }], {
        formatRuns: [{ length: 11, bold: true, sizeHalfPts: 36 }, { length: 10 }],
        paraRuns: [
          { length: 11, jc: 1 }, // centered title
          { length: 10, indentLeftTwips: 360 },
        ],
      }),
    ).convert('pdf', {
      fonts: {
        regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
        bold: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Bold.ttf')),
      },
    });
    expect(new TextDecoder().decode(pdf.subarray(0, 5))).toBe('%PDF-');
  });

  it('renders a .doc to a valid PDF', async () => {
    const pdf = await Ream.parse(
      buildDoc([{ text: 'Hello from a legacy doc\rSecond paragraph\r', compressed: false }]),
    ).convert('pdf', {
      fonts: {
        regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
        bold: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Bold.ttf')),
      },
    });
    expect(new TextDecoder().decode(pdf.subarray(0, 5))).toBe('%PDF-');
  });
});

describe('doc reader: page and column breaks', () => {
  // [MS-DOC] §2.8.26 — 0x0C is a manual page break, except as the last character
  // of a section (each but the last), where it is that section's mark. The pages
  // are Word for Mac's, counted on .doc files that carry these very characters.

  it('reads a page break as a run of its own, where it stands among the words', () => {
    const doc = readDoc(buildDoc([{ text: `Latin${PB}Second\r`, compressed: false }])).doc;
    expect(firstParagraphRuns(doc).map((r) => [r.text, r.pageBreak === true])).toEqual([
      ['Latin', false],
      ['', true],
      ['Second', false],
    ]);
    // Word: "Latin" on page 1, "Second" at the top of page 2.
    expect(pageTexts(doc)).toEqual([['Latin'], ['Second']]);
  });

  it('breaks the page before a paragraph that opens with one, and twice for two', () => {
    // Word: "Second" at the top of page 2; with two breaks in a row, three pages
    // and nothing but an empty line on the second.
    const opening = readDoc(buildDoc([{ text: `one\r${PB}Second\r`, compressed: false }])).doc;
    expect(pageTexts(opening)).toEqual([['one'], ['Second']]);
    const twice = readDoc(buildDoc([{ text: `Latin${PB}${PB}Second\r`, compressed: false }])).doc;
    expect(pageTexts(twice)).toEqual([['Latin'], [''], ['Second']]);
  });

  it('sets the mark of a paragraph that ends in a break at the head of the next page', () => {
    // Word's .doc, whatever Copts.fSplitPgBreakAndParaMark says: "one", a break,
    // then "two" on the second line of page 2, under the mark's line; the same
    // after a column break; and a last paragraph of nothing but a break makes
    // a page of its own.
    const pages = (text: string) => pageTexts(readDoc(buildDoc([{ text, compressed: false }])).doc);
    expect(pages(`one${PB}\rtwo\r`)).toEqual([['one'], [ZWSP, 'two']]);
    expect(pages(`one${COL}\rtwo\r`)).toEqual([['one'], [ZWSP, 'two']]);
    expect(pages(`one\r${PB}\r`)).toEqual([['one'], [ZWSP]]);
  });

  it('reads a column break, which starts the next page in a section of one column', () => {
    const doc = readDoc(buildDoc([{ text: `Latin${COL}Second\r`, compressed: false }])).doc;
    expect(firstParagraphRuns(doc).map((r) => [r.text, r.columnBreak === true])).toEqual([
      ['Latin', false],
      ['\n', true],
      ['Second', false],
    ]);
    // Word: "Second" at the top of page 2.
    expect(pageTexts(doc)).toEqual([['Latin'], ['Second']]);
  });

  it('reads a section mark alone in its paragraph as the break, not a line', () => {
    // "one", a paragraph of the section mark alone, then "two" in a section
    // that runs on. Word: "two" on the line under "one" (our probe csi, 22.12,
    // saved as .doc).
    const doc = readDoc(
      buildDoc([{ text: `one\r${PB}two\r`, compressed: false }], {
        sections: [{ length: 5 }, { length: 4, bkc: 0 }],
      }),
    ).doc;
    expect(paragraphs(doc).map((el) => el.paragraph.properties.sectionBreak === true)).toEqual([
      false,
      true,
      false,
    ]);
    expect(pageTexts(doc)).toEqual([['one', 'two']]);
  });

  it('ends the paragraph at a section mark, and breaks no page there', () => {
    // "one", the first section's mark, then "two" in a section that runs on
    // (sprmSBkc 0). Word: one page, "two" on the line under "one".
    const doc = readDoc(
      buildDoc([{ text: `one${PB}two\r`, compressed: false }], {
        sections: [{ length: 4 }, { length: 4, bkc: 0 }],
      }),
    ).doc;
    expect(paragraphTexts(doc)).toEqual(['one', 'two']);
    expect(paragraphs(doc).flatMap((el) => el.paragraph.runs.filter((r) => r.pageBreak))).toEqual(
      [],
    );
    expect(pageTexts(doc)).toEqual([['one', 'two']]);
  });

  it('reads a section mark alone after a paragraph mark as an empty paragraph', () => {
    const doc = readDoc(
      buildDoc([{ text: `one\r${PB}two\r`, compressed: false }], {
        sections: [{ length: 5 }, { length: 4, bkc: 0 }],
      }),
    ).doc;
    expect(paragraphTexts(doc)).toEqual(['one', '', 'two']);
    // Nothing but its mark: no character, which a .docx would carry to Word.
    expect(paragraphs(doc)[1]!.paragraph.runs).toEqual([]);
    const xml = new TextDecoder().decode(
      OpcPackage.open(writeDocx(doc).bytes).getPart('word/document.xml'),
    );
    expect(xml).not.toContain('\u200b');
  });

  it('starts a new page at a paragraph marked to break before, unless it is the first', () => {
    // sprmPFPageBreakBefore — how LibreOffice writes every page break into a .doc.
    // Word: "Second" at the top of page 2; on the first paragraph, one page.
    const doc = readDoc(
      buildDoc([{ text: 'one\rSecond\r', compressed: false }], {
        paraRuns: [{ length: 4 }, { length: 7, pageBreakBefore: true }],
      }),
    ).doc;
    expect(paragraphs(doc).map((el) => el.paragraph.properties.pageBreakBefore === true)).toEqual([
      false,
      true,
    ]);
    expect(pageTexts(doc)).toEqual([['one'], ['Second']]);
    const first = readDoc(
      buildDoc([{ text: 'one\rtwo\r', compressed: false }], {
        paraRuns: [{ length: 4, pageBreakBefore: true }, { length: 4 }],
      }),
    ).doc;
    expect(pageTexts(first)).toEqual([['one', 'two']]);
  });
});

describe('doc reader: sections', () => {
  // [MS-DOC] §2.8.26 — each section runs up to its section mark, and the next one
  // starts where its own sprmSBkc says. Pages as Word for Mac sets the same
  // sections in .doc files LibreOffice wrote.
  const sectioned = (
    text: string,
    sections: ReadonlyArray<{
      length: number;
      bkc?: number;
      pageSizeTwips?: { width: number; height: number };
      marginsTwips?: DocSepMargins;
      sprms?: Uint8Array;
    }>,
  ): FlowDoc => readDoc(buildDoc([{ text, compressed: false }], { sections })).doc;

  it('starts a section on a new page when its SEP says nothing', () => {
    // Word: "two" at the top of page 2.
    const doc = sectioned(`one${PB}two\r`, [{ length: 4 }, { length: 4 }]);
    expect(doc.sections.map((s) => s.endIndex)).toEqual([1, 2]);
    expect(pageTexts(doc)).toEqual([['one'], ['two']]);
  });

  it('starts it on the page in hand, on an odd page or on an even one, as bkc says', () => {
    // Word: "two" under "one" (0); on page 3 after a blank page 2 (4, odd); on
    // page 2 (3, even).
    const at = (bkc: number) =>
      pageTexts(sectioned(`one${PB}two\r`, [{ length: 4 }, { length: 4, bkc }]));
    expect(at(0)).toEqual([['one', 'two']]);
    expect(at(4)).toEqual([['one'], [], ['two']]);
    expect(at(3)).toEqual([['one'], ['two']]);
  });

  it('lays out three sections each as its own bkc says', () => {
    // Word: "one" on page 1; "two" and "three" on page 2, the third section
    // running on from the second.
    const doc = sectioned(`one${PB}two${PB}three\r`, [
      { length: 4 },
      { length: 4 },
      { length: 6, bkc: 0 },
    ]);
    expect(pageTexts(doc)).toEqual([['one'], ['two', 'three']]);
  });

  it('reads its columns: how many, how far apart, how wide, and the rule between them', () => {
    // [MS-DOC] §2.6.4 — sprmSCcolumns (one less than there are),
    // sprmSDxaColumns, sprmSLBetween; and with sprmSFEvenlySpaced 0 each
    // column's sprmSDxaColWidth and sprmSDxaColSpacing, its number first.
    // Word for Mac prints our probes csi to cst so, saved as .doc from .docx.
    const bytes = (hex: string): Uint8Array =>
      Uint8Array.from(hex.match(/[0-9a-f]{2}/gu) ?? [], (b) => parseInt(b, 16));
    const columns = (hex: string): unknown =>
      sectioned(`one${PB}two\r`, [{ length: 4, sprms: bytes(hex) }, { length: 4 }]).sections[0]
        ?.properties.columns;
    expect(columns('')).toBeUndefined();
    expect(columns('0b50 0000')).toBeUndefined();
    // Half an inch between them where the section does not say.
    expect(columns('0b50 0100')).toMatchObject({ count: 2, spacePt: 36 });
    expect(columns('0b50 0200 0c90 e001 1930 01')).toMatchObject({
      count: 3,
      spacePt: 24,
      separator: true,
    });
    expect(columns('0b50 0100 0530 00 03f2 00 100e 04f2 00 6801 03f2 01 0807')).toMatchObject({
      count: 2,
      explicit: [
        { widthPt: 180, spacePt: 18 },
        { widthPt: 90, spacePt: 0 },
      ],
    });
    // More than the 44 there may be are no columns.
    expect(columns('0b50 2c00')).toBeUndefined();
  });

  it('starts it in the next column where bkc is 1 and the columns are as many', () => {
    const two = Uint8Array.of(0x0b, 0x50, 0x01, 0x00);
    const text = `one${PB}two\r`;
    const doc = sectioned(text, [
      { length: 4, sprms: two },
      { length: 4, bkc: 1, sprms: two },
    ]);
    expect(doc.sections[1]?.properties.sectionStart).toBe('nextColumn');
    expect(pageTexts(doc)).toEqual([['one', 'two']]);
    expect(pageTexts(sectioned(text, [{ length: 4 }, { length: 4, bkc: 1 }]))).toEqual([
      ['one'],
      ['two'],
    ]);
  });

  it('gives each section its own page size', () => {
    // Word: page 1 is 612×792, page 2 (the landscape section) 792×612.
    const doc = sectioned(`one${PB}two\r`, [
      { length: 4 },
      { length: 4, pageSizeTwips: { width: 15840, height: 12240 } },
    ]);
    const laid = layoutStyledDocument(doc.body, {
      registry: FontRegistry.fromBytes(FONTS),
      ...flowRenderOptions(doc),
    });
    expect(laid.pages.map((p) => [p.width, p.height])).toEqual([
      [612, 792],
      [792, 612],
    ]);
  });

  it('sets each section within its own margins', () => {
    // Word: "one" at x 162.2 (a two-inch margin and a quarter-inch gutter), its
    // line's top at 108.4; "two", in the next section, at 36.4 and 36.4. A top
    // margin stored negative is the same size.
    const doc = sectioned(`one${PB}two\r`, [
      { length: 4, marginsTwips: { left: 2880, right: 720, top: 2160, bottom: 1440, gutter: 360 } },
      { length: 4, marginsTwips: { left: 720, right: 2880, top: -720, bottom: 720 } },
    ]);
    expect(doc.sections.map((s) => s.properties.margins)).toEqual([
      { top: 108, right: 36, bottom: 72, left: 144, gutter: 18 },
      { top: 36, right: 144, bottom: 36, left: 36 },
    ]);
    const laid = layoutStyledDocument(doc.body, {
      registry: FontRegistry.fromBytes(FONTS),
      ...flowRenderOptions(doc),
    });
    const first = laid.pages.map((p) => p.commands.find((c) => c.type === 'line')!);
    expect(first.map((l) => l.originX)).toEqual([162, 36]);
    expect(first[0]!.baselineY - first[1]!.baselineY).toBeCloseTo(72, 3);
  });

  it('gives each section its own header and footer, or the one before', () => {
    // Word: "Head A" and "Foot A" on page 1; "Head B" on page 2, over the
    // footer the second section takes from the first ("same as previous", which
    // Word writes as a story of no characters).
    const doc = readDoc(
      buildDoc([{ text: `one${PB}two\r`, compressed: false }], {
        sections: [{ length: 4 }, { length: 4 }],
        headerFooter: [
          { defaultHeader: 'Head A', defaultFooter: 'Foot A' },
          { defaultHeader: 'Head B' },
        ],
      }),
    ).doc;
    expect(pageTexts(doc)).toEqual([
      ['Head A', 'one', 'Foot A'],
      ['Head B', 'two', 'Foot A'],
    ]);
  });

  it('shows no line for the paragraph mark that closes every story', () => {
    // LibreOffice writes a one-line header as "Head", CR, CR; Word shows one line.
    const doc = readDoc(
      buildDoc([{ text: 'one\r', compressed: false }], {
        headerFooter: { defaultHeader: 'Head\r' },
      }),
    ).doc;
    expect(pageTexts(doc)).toEqual([['Head', 'one']]);
  });

  it('shows the first page its own header when the section asks', () => {
    // sprmSFTitlePage. Word: "Cover" over page 1 and no footer under it, "Head"
    // and "Foot" on page 2.
    const doc = readDoc(
      buildDoc([{ text: `one${PB}two\r`, compressed: false }], {
        sections: [{ length: 8, titlePage: true }],
        headerFooter: { firstHeader: 'Cover', defaultHeader: 'Head', defaultFooter: 'Foot' },
      }),
    ).doc;
    expect(pageTexts(doc)).toEqual([
      ['Cover', 'one'],
      ['Head', 'two', 'Foot'],
    ]);
  });

  it('shows the even pages their own header when the document has facing pages', () => {
    // Dop.fFacingPages. Word: "Odd", "Even", "Odd" over three pages.
    const bands = { defaultHeader: 'Odd', evenHeader: 'Even' };
    const text = `one${PB}two${PB}three\r`;
    const facing = readDoc(
      buildDoc([{ text, compressed: false }], { headerFooter: bands, facingPages: true }),
    ).doc;
    expect(pageTexts(facing).map((lines) => lines[0])).toEqual(['Odd', 'Even', 'Odd']);
    const single = readDoc(buildDoc([{ text, compressed: false }], { headerFooter: bands })).doc;
    expect(pageTexts(single).map((lines) => lines[0])).toEqual(['Odd', 'Odd', 'Odd']);
  });

  it("numbers each page in a footer's PAGE and NUMPAGES fields, not as Word cached them", () => {
    // The codes LibreOffice writes; Word saved "9" and "9" as the results.
    // Word: "Page 1 of 3", "Page 2 of 3", "Page 3 of 3".
    const footer = `Page ${F13} PAGE ${F14}9${F15} of ${F13} NUMPAGES \\* MERGEFORMAT ${F14}9${F15}`;
    const doc = readDoc(
      buildDoc([{ text: `one${PB}two${PB}three\r`, compressed: false }], {
        headerFooter: { defaultFooter: footer },
      }),
    ).doc;
    expect(pageTexts(doc).map((lines) => lines[lines.length - 1])).toEqual([
      'Page 1 of 3',
      'Page 2 of 3',
      'Page 3 of 3',
    ]);
    const id = doc.section!.footers[0]!.relationshipId;
    const [band] = doc.headersFooters!.get(id)!;
    const runs = band?.kind === 'paragraph' ? band.paragraph.runs : [];
    expect(runs.map((r) => [r.text, r.field])).toEqual([
      ['Page ', undefined],
      ['9', 'PAGE'],
      [' of ', undefined],
      ['9', 'NUMPAGES'],
    ]);
  });

  it("numbers a section's pages again where its SEP starts the count again", () => {
    // LibreOffice writes `w:pgNumType w:start="1" w:fmt="lowerRoman"` on the
    // second section as sprmSFPgnRestart, sprmSPgnStart97 1 and sprmSNfcPgn 2.
    // Word: "p1", "p2", then "pi", "pii".
    const page = `p${F13} PAGE ${F14}9${F15}`;
    const doc = readDoc(
      buildDoc([{ text: `one${PB}two${PB}three${PB}four\r`, compressed: false }], {
        sections: [{ length: 8 }, { length: 11, pageNumbers: { nfc: 2, restartAt: 1 } }],
        headerFooter: [{ defaultFooter: page }, { defaultFooter: page }],
      }),
    ).doc;
    expect(pageTexts(doc).map((lines) => lines[lines.length - 1])).toEqual([
      'p1',
      'p2',
      'pi',
      'pii',
    ]);
  });

  it('prints a section’s page numbers in any MSONFC numerals, and writes them as Word does', () => {
    // Word writes a section's pgNumType numberInDash to a .doc as sprmSNfcPgn
    // 57, as it writes a list level's; 60 is its own Greek format, which it
    // writes back to a .docx section as a decimal pgNumType.
    const page = `p${F13} PAGE ${F14}9${F15}`;
    const doc = readDoc(
      buildDoc([{ text: `one${PB}two${PB}three${PB}four\r`, compressed: false }], {
        sections: [
          { length: 8, pageNumbers: { nfc: 57 } },
          { length: 11, pageNumbers: { nfc: 60, restartAt: 1 } },
        ],
        headerFooter: [{ defaultFooter: page }, { defaultFooter: page }],
      }),
    ).doc;
    expect(doc.sections.map((sec) => sec.properties.pageNumberFormat)).toEqual([
      'numberInDash',
      'greekLower',
    ]);
    expect(pageTexts(doc).map((lines) => lines[lines.length - 1])).toEqual([
      'p- 1 -',
      'p- 2 -',
      'pα',
      'pβ',
    ]);
    const docx = writeDocx(doc).bytes;
    const xml = new TextDecoder().decode(OpcPackage.open(docx).getPart('word/document.xml'));
    expect(xml.match(/<w:pgNumType[^>]*>/g)).toEqual([
      '<w:pgNumType w:fmt="numberInDash"/>',
      '<w:pgNumType w:fmt="decimal" w:start="1"/>',
    ]);
  });

  it('keeps the cached result of every other field in a band', () => {
    // A page's reference, a date, and a PAGE inside another field's code: what
    // Word cached is all the reader has of them.
    const footer =
      `${F13} PAGEREF _Toc1 ${F14}5${F15}/${F13} DATE ${F14}1.2.99${F15}/` +
      `${F13} IF ${F13} PAGE ${F14}1${F15} = 1 "a" "b" ${F14}a${F15}`;
    const doc = readDoc(
      buildDoc([{ text: `one${PB}two\r`, compressed: false }], {
        headerFooter: { defaultFooter: footer },
      }),
    ).doc;
    expect(pageTexts(doc).map((lines) => lines[lines.length - 1])).toEqual([
      '5/1.2.99/a',
      '5/1.2.99/a',
    ]);
    const id = doc.section!.footers[0]!.relationshipId;
    const [band] = doc.headersFooters!.get(id)!;
    expect(band?.kind === 'paragraph' && band.paragraph.runs.some((r) => r.field)).toBe(false);
  });

  it('marks a PAGE field in the body, in the formatting Word prints it in', () => {
    // The code's, of the first letter of its name, as from a docx (our probe
    // pg3), or the cached result's where the code asks to keep it.
    const read = (code: string, boldAt: number): unknown => {
      const text = `Page ${F13} ${code} ${F14}7${F15}\r`;
      const doc = readDoc(
        buildDoc([{ text, compressed: false }], {
          formatRuns: [
            { length: boldAt },
            { length: 1, bold: true },
            { length: text.length - boldAt - 1 },
          ],
        }),
      ).doc;
      return firstParagraphRuns(doc).map((r) => [
        r.text,
        r.field,
        r.fieldSwitches,
        r.properties.bold === true,
      ]);
    };
    const page = ['Page ', undefined, undefined, false];
    const merge = 'page \\* MERGEFORMAT';
    expect(read('page', 13)).toEqual([page, ['7', 'PAGE', undefined, false]]);
    expect(read('page', 7)).toEqual([page, ['7', 'PAGE', undefined, true]]);
    expect(read(merge, 9 + merge.length)).toEqual([page, ['7', 'PAGE', '\\* MERGEFORMAT', true]]);
  });

  it('counts the pages of a section in its SECTIONPAGES field', () => {
    const footer = `${F13} SECTIONPAGES ${F14}5${F15}/${F13} SECTION ${F14}9${F15}`;
    const doc = readDoc(
      buildDoc([{ text: `one${PB}two\r`, compressed: false }], {
        headerFooter: { defaultFooter: footer },
      }),
    ).doc;
    expect(pageTexts(doc).map((lines) => lines[lines.length - 1])).toEqual(['2/1', '2/1']);
  });

  it('keeps an inch on every side where the SEP states no margin, as Word does', () => {
    const doc = sectioned(`one${PB}two\r`, [{ length: 4 }, { length: 4 }]);
    expect(doc.sections[0]!.properties.margins).toEqual({
      top: 72,
      right: 72,
      bottom: 72,
      left: 72,
    });
  });
});

describe('doc reader: styles', () => {
  // §2.9.271 STSH. Measured in Word for Mac on a .doc LibreOffice wrote from a
  // .docx of these styles: each word's size, weight and slant, and each
  // paragraph's alignment, spacing and keep, as Word reports them.
  const NORMAL = {
    istd: 0,
    kind: 'paragraph',
    para: { spaceAfterTwips: 240 },
    chars: { sizeHalfPts: 24 },
  } as const;
  const HEADING = {
    istd: 1,
    kind: 'paragraph',
    base: 0,
    para: { jc: 1, spaceBeforeTwips: 480, keepNext: true },
    chars: { bold: true, sizeHalfPts: 32 },
  } as const;
  const EMPH = { istd: 10, kind: 'character', chars: { italic: true, sizeHalfPts: 20 } } as const;
  const runsOf = (doc: FlowDoc) =>
    paragraphs(doc).map((el) =>
      el.paragraph.runs.map((r) => [
        r.text,
        r.properties.fontSizePt,
        r.properties.bold === true,
        r.properties.italic === true,
      ]),
    );

  it('gives a paragraph the properties of its style and of the one that is based on', () => {
    // Word: "Title" 16 pt bold, centred, 24 pt before and 12 after (Normal's),
    // kept with the next; "Body" 12 pt, 12 after.
    const doc = readDoc(
      buildDoc([{ text: 'Title\rBody\r', compressed: false }], {
        styles: [NORMAL, HEADING],
        paraRuns: [{ length: 6, istd: 1 }, { length: 5 }],
      }),
    ).doc;
    const [title, body] = paragraphs(doc).map((el) => el.paragraph.properties);
    expect(title).toMatchObject({
      alignment: 'center',
      spacingBefore: 24,
      spacingAfter: 12,
      keepNext: true,
    });
    expect(body).toMatchObject({ alignment: 'left', spacingAfter: 12 });
    expect(runsOf(doc)).toEqual([[['Title', 16, true, false]], [['Body', 12, false, false]]]);
  });

  it('reads whether the spaces between paragraphs add up from the Dop', () => {
    // [MS-DOC] Copts fDontUseHTMLParagraphAutoSpacing. LibreOffice adds the two
    // up in 53379.doc, whose Dop sets it, and in a file of Word 97 (53446.doc),
    // whose Dop ends before it.
    const read = (dop: { copts?: number; dxaTab?: number }): FlowDoc =>
      readDoc(
        buildDoc([{ text: 'a\rb\r', compressed: false }], {
          ...dop,
          paraRuns: [{ length: 2, spaceBeforeAuto: true, spaceAfterAuto: false }, { length: 2 }],
        }),
      ).doc;
    const said = (flow: FlowDoc): ReadonlyArray<unknown> => [
      flow.doNotUseHTMLParagraphAutoSpacing,
      paragraphs(flow)[0]!.paragraph.properties.spacingBeforeAuto,
    ];
    expect(said(read({ copts: 0x04 }))).toEqual([true, undefined]);
    expect(said(read({ copts: 0x02 }))).toEqual([undefined, 14]);
    expect(said(read({ dxaTab: 720 }))).toEqual([true, undefined]);
    expect(said(read({}))).toEqual([undefined, 14]);
  });

  it('knows two paragraphs of one style, for the space their style drops between them', () => {
    // sprmPFContextualSpacing, and the automatic spaces of sprmPFDyaBeforeAuto
    // and sprmPFDyaAfterAuto; a .docx says the same.
    const TIGHT = {
      ...HEADING,
      istd: 2,
      chars: {},
      para: { contextualSpacing: true, spaceBeforeTwips: 80 },
    };
    const file = buildDoc([{ text: 'a\rb\rc\rd\re\r', compressed: false }], {
      styles: [NORMAL, HEADING, TIGHT, { ...TIGHT, istd: 3, base: 2, para: {} }],
      paraRuns: [
        { length: 2, istd: 2 },
        { length: 2, istd: 2 },
        { length: 2, istd: 3 },
        { length: 2, istd: 2, contextualSpacing: false },
        { length: 2, spaceBeforeAuto: true, spaceAfterAuto: false },
      ],
    });
    const { doc } = readDoc(file);
    const copy = readDocx(writeDocx(doc).bytes).doc;
    for (const flow of [doc, copy]) {
      const props = paragraphs(flow).map((el) => el.paragraph.properties);
      expect(props.map((p) => p.contextualSpacing)).toEqual([true, true, true, false, false]);
      const ids = props.map((p) => p.styleId);
      expect(ids[1]).toBe(ids[0]);
      expect(ids[3]).toBe(ids[0]);
      expect(new Set(ids).size).toBe(3);
      expect(props.map((p) => p.spacingBeforeAuto)).toEqual([
        undefined,
        undefined,
        undefined,
        undefined,
        14,
      ]);
      expect(props[4]!.spacingAfter).toBe(12);
    }
    expect([...copy.styles.styles.values()].map((s) => s.name)).toEqual(
      expect.arrayContaining(['S2', 'S3']),
    );
    const laid = layoutStyledDocument(doc.body, {
      registry: FontRegistry.fromBytes({
        regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
      }),
      ...flowRenderOptions(doc),
    });
    const ys = laid.pages[0]!.commands.flatMap((c) => (c.type === 'line' ? [c.baselineY] : []));
    const gaps = ys.slice(1).map((y, i) => y - ys[i]!);
    // None between a and b alone; the 12 after b and c, and e's 14 over d's 12.
    expect(gaps[1]! - gaps[0]!).toBeCloseTo(12, 3);
    expect(gaps[2]! - gaps[1]!).toBeCloseTo(0, 3);
    expect(gaps[3]! - gaps[2]!).toBeCloseTo(2, 3);
  });

  it('lays a character style over the paragraph style, and the run formatting over both', () => {
    // Word: "Body " 12 pt, "emph" 10 pt italic, "bold" 12 pt bold.
    const doc = readDoc(
      buildDoc([{ text: 'Body emphbold\r', compressed: false }], {
        styles: [NORMAL, EMPH],
        paraRuns: [{ length: 14 }],
        formatRuns: [{ length: 5 }, { length: 4, charStyle: 10 }, { length: 5, bold: true }],
      }),
    ).doc;
    expect(runsOf(doc)).toEqual([
      [
        ['Body ', 12, false, false],
        ['emph', 10, false, true],
        ['bold', 12, true, false],
      ],
    ]);
  });

  it('reads a toggle against what the style says', () => {
    // [MS-DOC] ToggleOperand: 0x80 is the style's value, 0x81 its opposite, the
    // way Word 97's heading styles make themselves bold over Normal. "Head "
    // bold and "plain" not in a bold heading; "body" bold in a Normal paragraph.
    const doc = readDoc(
      buildDoc([{ text: 'Head plain\rbody\r', compressed: false }], {
        styles: [NORMAL, HEADING],
        paraRuns: [{ length: 11, istd: 1 }, { length: 5 }],
        formatRuns: [
          { length: 5, bold: 0x80 },
          { length: 6, bold: 0x81 },
          { length: 5, bold: 0x81 },
        ],
      }),
    ).doc;
    expect(runsOf(doc)).toEqual([
      [
        ['Head ', 16, true, false],
        ['plain', 16, false, false],
      ],
      [['body', 12, true, false]],
    ]);
  });

  it('keeps an empty paragraph in the spacing of its style and the size of its mark', () => {
    // Word: the empty paragraph between "one" and "two" has 12 pt after it, as
    // they do.
    const doc = readDoc(
      buildDoc([{ text: 'one\r\rtwo\r', compressed: false }], {
        styles: [NORMAL],
        paraRuns: [{ length: 4 }, { length: 1 }, { length: 4 }],
      }),
    ).doc;
    expect(paragraphs(doc).map((el) => el.paragraph.properties.spacingAfter)).toEqual([12, 12, 12]);
    // No runs: the line stands in its mark's properties, as a .docx's does.
    expect(runsOf(doc)[1]).toEqual([]);
    expect(paragraphs(doc)[1]!.paragraph.properties.runProperties).toMatchObject({
      fontSizePt: 12,
      bold: false,
      italic: false,
    });
    // …and so it does through a .docx, with no character in it.
    const bytes = writeDocx(doc).bytes;
    const again = paragraphs(readDocx(bytes).doc)[1]!.paragraph;
    expect(again.runs).toEqual([]);
    expect(again.properties.runProperties?.fontSizePt).toBe(12);
  });

  it('reads a list level past the ninth as the first', () => {
    // Word 97's "List Bullet" style says level 10 over a list of the old kind
    // (53446.doc); read as it stands, it indented the item eleven levels.
    const doc = readDoc(
      buildDoc([{ text: 'item\r', compressed: false }], {
        paraRuns: [{ length: 5, listIlfo: 1, listIlvl: 10 }],
      }),
    ).doc;
    expect(paragraphs(doc)[0]!.paragraph.properties.indentLeft).toBe(18);
  });
});

describe('doc reader: languages', () => {
  // [MS-DOC] sprmCRgLid0 / sprmCRgLid1: a run's language and that of its East
  // Asian text, as LCIDs, which a .docx names in w:lang @w:val and @w:eastAsia.
  const langsOf = (doc: FlowDoc) =>
    paragraphs(doc).flatMap((el) =>
      el.paragraph.runs.map((r) => [r.text, r.properties.lang, r.properties.eastAsianLang]),
    );

  it('reads the language of each run and of its East Asian text, and parts runs by them', () => {
    const doc = readDoc(
      buildDoc([{ text: 'privet hello\r', compressed: false }], {
        formatRuns: [
          { length: 7, lid: 0x0419, lidEastAsia: 0x0411 },
          { length: 6, lid: 0x0409 },
        ],
      }),
    ).doc;
    expect(langsOf(doc)).toEqual([
      ['privet ', 'ru-RU', 'ja-JP'],
      ['hello', 'en-US', undefined],
    ]);
  });

  it("takes Word 2000's sprm over Word 97's, and a language's own where its region is not known", () => {
    const doc = readDoc(
      buildDoc([{ text: 'a b c d\r', compressed: false }], {
        formatRuns: [
          { length: 2, lid80: 0x0407, lid: 0x0419 },
          { length: 2, lid80: 0x0407 },
          { length: 2, lid: 0x500a },
          { length: 2, lid: 0x0400 },
        ],
      }),
    ).doc;
    // Spanish of Puerto Rico is not listed, so it is Spanish; 0x0400 is Word's
    // "no proofing", no language.
    expect(langsOf(doc).map(([t, lang]) => [t, lang])).toEqual([
      ['a ', 'ru-RU'],
      ['b ', 'de-DE'],
      ['c ', 'es'],
      ['d', undefined],
    ]);
  });

  it("spells a list number in words in its mark's language, its style's too", () => {
    // Word prints 1, 2 and 3 of a cardinalText list over marks in Russian,
    // German and English as these (tests/fixtures/numbering).
    const list = {
      lfos: [5],
      lstfs: [{ lsid: 5, simple: true, levels: [{ nfc: 6, iStartAt: 1, xst: [0x0000] }] }],
    };
    const items = { length: 2, listIlfo: 1, listIlvl: 0 };
    const marks = readDoc(
      buildDoc([{ text: 'A\rB\rC\r', compressed: false }], {
        paraRuns: [items, items, items],
        formatRuns: [
          { length: 1 },
          { length: 1, lid: 0x0419 },
          { length: 1 },
          { length: 1, lid80: 0x0407 },
          { length: 1 },
          { length: 1, lid: 0x0409 },
        ],
        lists: list,
      }),
    ).doc;
    expect(paragraphs(marks).map((el) => el.paragraph.runs[0]?.text)).toEqual([
      'Один\t',
      'Zwei\t',
      'Three\t',
    ]);
    const styled = readDoc(
      buildDoc([{ text: 'A\r', compressed: false }], {
        styles: [{ istd: 0, kind: 'paragraph', chars: { lid: 0x0419 } }],
        paraRuns: [items],
        lists: list,
      }),
    ).doc;
    expect(paragraphs(styled)[0]?.paragraph.runs[0]?.text).toBe('Один\t');
  });
});

describe('doc reader: fonts', () => {
  // [MS-DOC] SttbfFfn: a run's font sprms and the style sheet name a font by
  // its index in the font table. Measured in Word for Mac on .docs LibreOffice
  // wrote from a .docx of these fonts, some bytes patched in place: each word's
  // ASCII, other, East Asian and complex-script font, as Word reports them.
  const FACES = ['Times New Roman', 'Arial', 'Courier New', 'SimSun', 'Georgia'];
  const fontsOf = (doc: FlowDoc) =>
    paragraphs(doc).map((el) => el.paragraph.runs.map((r) => [r.text, r.properties.fontFamily]));

  it("names each run's font from the font table, and parts runs that differ in it alone", () => {
    // Word: "plain " in no font of its own, "arial " in Arial, "courier" in Courier New.
    const doc = readDoc(
      buildDoc([{ text: 'plain arial courier\r', compressed: false }], {
        fonts: FACES,
        formatRuns: [
          { length: 6 },
          { length: 6, fontAscii: 1, fontOther: 1 },
          { length: 8, fontAscii: 2, fontOther: 2 },
        ],
      }),
    ).doc;
    expect(fontsOf(doc)).toEqual([
      [
        ['plain ', {}],
        ['arial ', { ascii: 'Arial', hAnsi: 'Arial' }],
        ['courier', { ascii: 'Courier New', hAnsi: 'Courier New' }],
      ],
    ]);
  });

  it('reads the font of each kind of character into its slot of w:rFonts', () => {
    // Word: a word in Verdana for ASCII and Courier New for the other
    // characters sets its Cyrillic in Courier New, which is w:hAnsi; East Asian
    // characters take sprmCRgFtc1's font, complex-script ones sprmCFtcBi's.
    const doc = readDoc(
      buildDoc([{ text: 'mixed\r', compressed: false }], {
        fonts: FACES,
        formatRuns: [{ length: 6, fontAscii: 4, fontOther: 2, fontEastAsia: 3, fontBi: 1 }],
      }),
    ).doc;
    expect(fontsOf(doc)).toEqual([
      [['mixed', { ascii: 'Georgia', hAnsi: 'Courier New', eastAsia: 'SimSun', cs: 'Arial' }]],
    ]);
  });

  it('takes the font of the paragraph style, then of the character style, then of the run', () => {
    // Word: "Title words" in heading 1's Arial, "body " in Normal's Times New
    // Roman, "code " in the Code style's Courier New, "override" in its own
    // Georgia; each in Normal's East Asian font.
    const doc = readDoc(
      buildDoc([{ text: 'Title words\rbody code override\r', compressed: false }], {
        fonts: FACES,
        styles: [
          { istd: 0, kind: 'paragraph', chars: { fontAscii: 0, fontOther: 0, fontEastAsia: 3 } },
          { istd: 1, kind: 'paragraph', base: 0, chars: { fontAscii: 1, fontOther: 1 } },
          { istd: 10, kind: 'character', chars: { fontAscii: 2, fontOther: 2 } },
        ],
        paraRuns: [{ length: 12, istd: 1 }, { length: 19 }],
        formatRuns: [
          { length: 12 },
          { length: 5 },
          { length: 5, charStyle: 10 },
          { length: 9, charStyle: 10, fontAscii: 4, fontOther: 4 },
        ],
      }),
    ).doc;
    const face = (name: string) => ({ ascii: name, hAnsi: name, eastAsia: 'SimSun' });
    expect(fontsOf(doc)).toEqual([
      [['Title words', face('Arial')]],
      [
        ['body ', face('Times New Roman')],
        ['code ', face('Courier New')],
        ['override', face('Georgia')],
      ],
    ]);
  });

  it("sets a run in the style sheet's default fonts where no style or run names one", () => {
    // Word: with a Normal style that names no ASCII or other font and a Stshi
    // that names Georgia and Courier New, "plain" is in Georgia, in Courier New
    // past ASCII, and so is the empty line; "Title" in its style's Arial. Word
    // 2007 on writes its .docs so, with Calibri there. The complex-script
    // default (ftcBi, a Stshi longer than LibreOffice writes) is the spec's.
    const doc = readDoc(
      buildDoc([{ text: 'plain\r\rTitle\r', compressed: false }], {
        fonts: FACES,
        styles: [
          { istd: 0, kind: 'paragraph' },
          { istd: 1, kind: 'paragraph', base: 0, chars: { fontAscii: 1, fontOther: 1 } },
        ],
        styleFonts: { ascii: 4, eastAsia: 3, other: 2, bi: 1 },
        paraRuns: [{ length: 6 }, { length: 1 }, { length: 6, istd: 1 }],
      }),
    ).doc;
    const defaults = { ascii: 'Georgia', hAnsi: 'Courier New', eastAsia: 'SimSun', cs: 'Arial' };
    expect(fontsOf(doc)).toEqual([
      [['plain', defaults]],
      [],
      [['Title', { ...defaults, ascii: 'Arial', hAnsi: 'Arial' }]],
    ]);
    // The empty line's mark is in them too.
    expect(paragraphs(doc)[1]!.paragraph.properties.runProperties?.fontFamily).toEqual(defaults);
  });

  it('names no font for an index past the end of the table, nor for one with no name', () => {
    const doc = readDoc(
      buildDoc([{ text: 'past nameless\r', compressed: false }], {
        fonts: ['Arial', ''],
        formatRuns: [
          { length: 5, fontAscii: 7 },
          { length: 9, fontAscii: 1 },
        ],
      }),
    ).doc;
    expect(fontsOf(doc)).toEqual([[['past nameless', {}]]]);
  });
});

describe('doc reader: text boxes and autoshapes', () => {
  const DRAWN = String.fromCharCode(0x08); // a drawn object's anchor character
  const shapesOf = (doc: FlowDoc) =>
    doc.body.flatMap((el) => (el.kind === 'shape' ? [el.shape] : []));
  // Each paragraph's words; an empty one holds a zero-width space, read as nothing.
  const textOf = (els: ReadonlyArray<BodyElement> | undefined): Array<string> =>
    (els ?? []).flatMap((el) =>
      el.kind === 'paragraph'
        ? [el.paragraph.runs.map((r) => r.text.split(ZWSP).join('')).join('')]
        : [],
    );

  it('draws a text box as Word writes one, with its story inside and the defaults it leaves unsaid', () => {
    // msosptTextBox with no fill or line of its own: Word draws it white, in a
    // black three-quarter-point line, its words a tenth of an inch in from the
    // sides and a twentieth from the top and bottom.
    const { doc, losses } = readDoc(
      buildDoc([{ text: `Before ${DRAWN}after\r`, compressed: false }], {
        shapes: [
          {
            cp: 7,
            rectTwips: [1440, 2880, 5760, 4320],
            type: 202,
            text: 'In the box\rSecond line\r',
          },
        ],
      }),
    );
    const [box] = shapesOf(doc);
    expect(box).toMatchObject({
      width: 216,
      height: 72,
      geometry: { kind: 'preset', preset: 'rect' },
      fill: { kind: 'solid', colorHex: 'FFFFFF' },
      line: { width: 0.75, colorHex: '000000' },
      float: {
        wrap: 'none',
        posH: { relativeFrom: 'page', offsetPt: 72 },
        posV: { relativeFrom: 'page', offsetPt: 144 },
      },
      text: { insetLeft: 7.2, insetTop: 3.6, insetRight: 7.2, insetBottom: 3.6, anchor: 't' },
    });
    expect(textOf(box?.text?.content)).toEqual(['In the box', 'Second line']);
    // The anchor's paragraph keeps its own words, and nothing is reported missing.
    expect(paragraphs(doc).map((p) => p.paragraph.runs.map((r) => r.text).join(''))).toEqual([
      'Before after',
    ]);
    expect(losses.some((l) => l.severity === 'dropped')).toBe(false);
  });

  it('leaves a brace unfilled, and reads how opaque a fill is and how a line ends', () => {
    const { doc } = readDoc(
      buildDoc([{ text: `${DRAWN}${DRAWN}\r`, compressed: false }], {
        shapes: [
          { cp: 0, rectTwips: [0, 0, 300, 1440], type: 87, props: [[0x01c0, 0x0000ff]] },
          {
            cp: 1,
            rectTwips: [0, 1440, 1440, 2880],
            type: 1,
            props: [
              [0x0182, 0x4000],
              [0x01d7, 1],
            ],
          },
        ],
      }),
    );
    const [brace, pane] = shapesOf(doc);
    expect(brace?.fill).toEqual({ kind: 'none' });
    expect(brace?.line?.colorHex).toBe('FF0000');
    expect(pane?.fill).toEqual({ kind: 'solid', colorHex: 'FFFFFF', alpha: 0.25 });
    expect(pane?.line?.cap).toBe('square');
  });

  it('draws an autoshape in its own fill and outline: dashes, arrowheads, a shaded fill, none at all', () => {
    const { doc } = readDoc(
      buildDoc([{ text: `${DRAWN}${DRAWN}${DRAWN}${DRAWN}\r`, compressed: false }], {
        shapes: [
          // An ellipse in red (a COLORREF is 0x00BBGGRR), outlined 2 pt green.
          {
            cp: 0,
            rectTwips: [0, 0, 1440, 720],
            type: 3,
            props: [
              [0x0181, 0x0000ff],
              [0x01c0, 0x00ff00],
              [0x01cb, 25400],
            ],
          },
          // A line, dashed (msolineDashGEL), with an open arrowhead at its end.
          {
            cp: 1,
            rectTwips: [0, 1440, 2880, 1440],
            type: 20,
            props: [
              [0x01ce, 6],
              [0x01d1, 5],
              [0x01d4, 2],
            ],
          },
          // A rectangle with its fill and its line turned off.
          {
            cp: 2,
            rectTwips: [0, 2880, 1440, 3600],
            type: 1,
            props: [
              [0x01bf, 0x00100000],
              [0x01ff, 0x00080000],
            ],
          },
          // A rounded rectangle shaded from white to blue, top to bottom.
          {
            cp: 3,
            rectTwips: [0, 4320, 1440, 5040],
            type: 2,
            props: [
              [0x0180, 4],
              [0x0181, 0xff0000],
            ],
          },
        ],
      }),
    );
    const [ellipse, line, bare, shaded] = shapesOf(doc);
    expect(ellipse).toMatchObject({
      geometry: { preset: 'ellipse' },
      fill: { kind: 'solid', colorHex: 'FF0000' },
      line: { width: 2, colorHex: '00FF00' },
    });
    expect(line).toMatchObject({
      geometry: { preset: 'line' },
      fill: { kind: 'none' },
      line: { dash: 'dash', tailEnd: { type: 'arrow', width: 'lg', length: 'med' } },
    });
    expect(line?.line?.headEnd).toBeUndefined();
    expect(bare?.fill).toEqual({ kind: 'none' });
    expect(bare?.line).toBeUndefined();
    expect(shaded).toMatchObject({
      geometry: { preset: 'roundRect' },
      fill: {
        kind: 'gradient',
        gradient: {
          kind: 'linear',
          angle: 90,
        },
      },
    });
    const stops = shaded?.fill.kind === 'gradient' ? shaded.fill.gradient?.stops : undefined;
    expect([stops?.[0]?.colorHex, stops?.at(-1)?.colorHex]).toEqual(['FFFFFF', '0000FF']);
  });

  it("lays a group's members out in the group's own box, scaled to the anchor", () => {
    // A group 1000 units square drawn over an inch: its members' anchors are
    // in those units, a text box among them.
    const { doc } = readDoc(
      buildDoc([{ text: `${DRAWN}\r`, compressed: false }], {
        shapes: [
          {
            cp: 0,
            rectTwips: [1440, 1440, 2880, 2880],
            type: 0,
            group: {
              box: [0, 0, 1000, 1000],
              members: [
                { anchor: [0, 0, 500, 500], type: 3 },
                { anchor: [500, 500, 1000, 1000], type: 202, text: 'Label\r' },
              ],
            },
          },
        ],
      }),
    );
    const [group] = shapesOf(doc);
    expect(group).toMatchObject({ width: 72, height: 72, fill: { kind: 'none' } });
    expect(group?.line).toBeUndefined();
    expect(group?.children?.map((c) => [c.xPt, c.yPt, c.shape.width, c.shape.height])).toEqual([
      [0, 0, 36, 36],
      [36, 36, 36, 36],
    ]);
    expect(group?.children?.[0]?.shape.geometry.preset).toBe('ellipse');
    expect(textOf(group?.children?.[1]?.shape.text?.content)).toEqual(['Label']);
  });

  it('turns a shape, its box the anchor’s with width and height swapped when it is turned a quarter', () => {
    // [MS-ODRAW] — a shape turned 45° to 135° is anchored by the box it fills
    // once turned: a 2-inch-wide anchor of a shape turned 90° holds a shape an
    // inch wide and two tall, about the same centre.
    const { doc } = readDoc(
      buildDoc([{ text: `${DRAWN}\r`, compressed: false }], {
        shapes: [
          {
            cp: 0,
            rectTwips: [1440, 1440, 4320, 2880],
            type: 1,
            props: [[0x0004, 90 * 65536]],
            fspFlags: 0x40,
          },
        ],
      }),
    );
    const [shape] = shapesOf(doc);
    expect(shape).toMatchObject({
      width: 72,
      height: 144,
      transform: { rotation60k: 16200000, flipH: true },
      float: { posH: { offsetPt: 108 }, posV: { offsetPt: 36 } },
    });
  });

  it('stands a trapezoid on its short side, as Word draws msosptTrapezoid', () => {
    const { doc } = readDoc(
      buildDoc([{ text: `${DRAWN}\r`, compressed: false }], {
        shapes: [{ cp: 0, rectTwips: [0, 0, 2880, 1440], type: 8 }],
      }),
    );
    const [shape] = shapesOf(doc);
    expect(shape?.geometry.kind).toBe('custom');
    // Drawn from the foot up, in a box of 144 by 72: the long side is the upper one.
    expect(buildShapePaths(shape!.geometry, 144, 72)[0]?.segments.slice(0, 4)).toEqual([
      { op: 'move', x: 0, y: 72 },
      { op: 'line', x: 144, y: 72 },
      { op: 'line', x: 108, y: 0 },
      { op: 'line', x: 36, y: 0 },
    ]);
  });

  it('counts posrelh and posrelv from 0, as Word reads them: 0 the margin, 1 the page', () => {
    const { doc } = readDoc(
      buildDoc([{ text: `${DRAWN}${DRAWN}\r`, compressed: false }], {
        shapes: [
          {
            cp: 0,
            rectTwips: [0, 0, 720, 720],
            type: 1,
            props: [
              [0x0390, 0],
              [0x0392, 0],
            ],
            fspaFlags: (2 << 1) | (2 << 3) | (3 << 5),
          },
          {
            cp: 1,
            rectTwips: [0, 0, 720, 720],
            type: 1,
            props: [
              [0x0390, 1],
              [0x0392, 1],
            ],
            fspaFlags: (2 << 1) | (2 << 3) | (3 << 5),
          },
        ],
      }),
    );
    expect(
      shapesOf(doc).map((s) => [s.float?.posH?.relativeFrom, s.float?.posV?.relativeFrom]),
    ).toEqual([
      ['margin', 'margin'],
      ['page', 'page'],
    ]);
  });

  it('tells the words of a text box from those of another shape', () => {
    // LibreOffice makes a frame of the first alone (probes twi and twj as .doc).
    const boxed = (cp: number, type: number): DocShapeInput => ({
      cp,
      rectTwips: [0, 0, 720, 720],
      type,
      text: 'in\r',
    });
    const { doc } = readDoc(
      buildDoc([{ text: `${DRAWN}${DRAWN}\r`, compressed: false }], {
        shapes: [boxed(0, 202), boxed(1, 1)],
      }),
    );
    expect(shapesOf(doc).map((s) => s.text?.frame)).toEqual(['box', 'none']);
  });

  it('reads the outline that text hugs, in 21600ths of the drawing', () => {
    // pWrapPolygonVertices: a count, the count held, four bytes a point; then the points.
    const points = [10800, 0, 21600, 21600, -100, 21600];
    const outline = new Uint8Array(new Int16Array([3, 3, 4, ...points]).buffer);
    const shape = (cp: number, wr: number, bytes = outline): DocShapeInput => ({
      cp,
      rectTwips: [0, 0, 720, 720],
      type: 1,
      props: [[0x0383, bytes]],
      fspaFlags: (2 << 1) | (2 << 3) | (wr << 5),
    });
    const { doc } = readDoc(
      buildDoc([{ text: `${DRAWN.repeat(4)}\r`, compressed: false }], {
        shapes: [shape(0, 4), shape(1, 5), shape(2, 2), shape(3, 4, outline.slice(0, 14))],
      }),
    );
    const hugged = [
      [10800, 0],
      [21600, 21600],
      [-100, 21600],
    ];
    expect(shapesOf(doc).map((s) => [s.float?.wrap, s.float?.wrapPolygon])).toEqual([
      ['tight', hugged],
      ['through', hugged],
      ['square', undefined],
      ['tight', undefined],
    ]);
  });

  it('reports a shape it has nothing to draw by, and a text box whose story is not there', () => {
    // msosptNotPrimitive with no path of its own; a text box naming a second
    // story the document does not have.
    const { doc, losses } = readDoc(
      buildDoc([{ text: `${DRAWN}${DRAWN}\r`, compressed: false }], {
        shapes: [
          { cp: 0, rectTwips: [0, 0, 720, 720], type: 0 },
          { cp: 1, rectTwips: [0, 0, 720, 720], type: 202, props: [[0x0080, 2 << 16]] },
        ],
      }),
    );
    expect(shapesOf(doc)).toHaveLength(1);
    const dropped = losses.find((l) => l.severity === 'dropped')?.detail;
    expect(dropped).toContain('1 text box whose words were not found');
    expect(dropped).toContain('1 shape that could not be drawn');
  });

  it('sets a shape in line where Word saves an inline one: a SHAPE field round its anchor', () => {
    // Word for Mac saves an inline wps:wsp as `SHAPE  \* MERGEFORMAT`, its
    // result the shape's anchor (at the character and the line, wrapped
    // "none") and a picture frame of its size. Word lays the shape out in
    // line, 30 pt on its own line; read as a float, it took no room. A shape
    // anchored outside such a field still floats.
    const head = `\x13 SHAPE  \\* MERGEFORMAT \x14${DRAWN}`;
    const text = `Before\r${head}\x01\x15\r${DRAWN}after\r`;
    const atFrame = text.indexOf('\x01');
    const { doc, losses } = readDoc(
      buildDoc([{ text, compressed: false }], {
        formatRuns: [
          { length: atFrame },
          { length: 1, picOffset: 0 },
          { length: text.length - atFrame - 1 },
        ],
        data: buildFramePicf(600, 600),
        shapes: [
          {
            cp: text.indexOf(DRAWN),
            rectTwips: [0, 0, 600, 600],
            type: 1,
            props: [
              [0x0390, 3],
              [0x0392, 3],
            ],
            fspaFlags: (2 << 1) | (2 << 3) | (3 << 5),
          },
          { cp: text.lastIndexOf(DRAWN), rectTwips: [0, 0, 720, 720], type: 1 },
        ],
      }),
    );
    expect(doc.body.map((el) => el.kind)).toEqual(['paragraph', 'shape', 'shape', 'paragraph']);
    const [inLine, floating] = shapesOf(doc);
    expect(inLine).toMatchObject({ width: 30, height: 30 });
    expect(inLine?.float).toBeUndefined();
    expect(floating?.float).toMatchObject({ wrap: 'none' });
    // The picture frame standing in for the shape is not a picture lost.
    expect(losses.some((l) => l.severity === 'dropped')).toBe(false);
  });

  it('reads the shapes LibreOffice writes into a .doc, each where Word puts it', () => {
    // F12: LibreOffice's text box is a rectangle with a text box over it, and
    // its ellipse a path built from formulas; Word puts every shape against
    // the page, at 90/150, 320/150 and 260/280.
    const { doc, losses } = readDoc(
      new Uint8Array(readFileSync('tests/fixtures/doc/F12-lo-shapes.doc')),
    );
    const shapes = shapesOf(doc);
    expect(
      shapes.map((s) => [
        s.geometry.preset,
        s.float?.posH?.relativeFrom,
        s.float?.posH?.offsetPt,
        s.float?.posV?.offsetPt,
        s.width,
        s.height,
      ]),
    ).toEqual([
      ['rect', 'page', 320, 150, 150, 80],
      ['line', 'page', 260, 280, 200, 0.05],
      ['rect', 'page', 90, 150, 200, 60],
      ['rect', 'page', 90, 150, 200, 60],
    ]);
    expect(shapes[0]).toMatchObject({
      fill: { kind: 'solid', colorHex: 'FF0000' },
      line: { colorHex: '0000FF' },
    });
    expect(shapes[1]?.line?.colorHex).toBe('0070C0');
    expect(textOf(shapes[3]?.text?.content)).toEqual(['Box line one', 'Box line two', '']);
    expect(losses.find((l) => l.severity === 'dropped')?.detail).toContain(
      '1 shape that could not be drawn',
    );
  });

  // [MS-ODRAW] §2.3.22 — a text path. Word for Mac prints it as VML's of the same
  // words (our probe wmkf1, a .doc by LibreOffice with its flags patched).
  const art = (...props: ReadonlyArray<DocShapeProp>): DocShapeInput => ({
    cp: 0,
    rectTwips: [1440, 1440, 7440, 3440],
    type: 136,
    props: [[0x00c0, 'DRAFT'], [0x00c3, 0x10000], [0x00c5, 'Calibri'], ...props],
  });
  const readArt = (shape: DocShapeInput) => {
    const { doc, losses } = readDoc(
      buildDoc([{ text: `${DRAWN}\r`, compressed: false }], { shapes: [shape] }),
    );
    const [drawn] = shapesOf(doc);
    const [first] = drawn?.text?.content ?? [];
    const run = first?.kind === 'paragraph' ? first.paragraph.runs[0] : undefined;
    return { drawn, run, losses };
  };

  it('reads WordArt: its words, stretched to its box, in its fill and line', () => {
    const { drawn, run, losses } = readArt(
      art([0x0181, 0xc0c0c0], [0x0182, 0x8000], [0x01c0, 0x800000], [0x01cb, 19050]),
    );
    expect(drawn).toMatchObject({ width: 300, height: 100, fill: { kind: 'none' }, vml: true });
    expect(drawn?.line).toBeUndefined();
    expect(drawn?.text?.warp).toEqual({ preset: 'textPlain' });
    expect(run?.text).toBe('DRAFT');
    expect(run?.properties).toMatchObject({
      fontFamily: { ascii: 'Calibri' },
      colorHex: 'C0C0C0',
      textAlpha: 0.5,
      textOutline: { colorHex: '000080', widthPt: 1.5 },
    });
    expect(losses.some((l) => l.severity === 'dropped')).toBe(false);
  });

  it('goes by its flags, those it states: bold, italic, trimmed, and whether it is one', () => {
    const plain = readArt(art());
    expect(plain.run?.properties.bold).not.toBe(true);
    expect(plain.drawn?.text?.insetLeft).toBeUndefined();
    const stated = readArt(art([0x00ff, 0x02300230]));
    expect(stated.run?.properties).toMatchObject({ bold: true, italic: true });
    expect(stated.drawn?.text?.insetLeft).toBe(0);
    // A value whose flag is not set is not stated.
    expect(readArt(art([0x00ff, 0x0230])).run?.properties.bold).not.toBe(true);
    expect(readArt(art([0x00ff, 0x40000000])).drawn?.text).toBeUndefined();
    const rect = { ...art([0x00ff, 0x40004000]), type: 1 };
    expect(readArt(rect).run?.text).toBe('DRAFT');
  });

  it('bends it by its type, fills it in no colour, and breaks its lines', () => {
    expect(readArt({ ...art(), type: 156 }).drawn?.text?.warp?.preset).toBe('textWave1');
    expect(readArt(art([0x01bf, 0x100000])).run?.properties.textAlpha).toBe(0);
    const two = readArt({ ...art(), props: [[0x00c0, 'HEAD\rTWO']] });
    expect(textOf(two.drawn?.text?.content)).toEqual(['HEAD', 'TWO']);
  });

  it('reads WordArt that stands in its line, and the washout of a picture there', () => {
    // A PICF's shape with no picture of its own, as [MS-DOC] §2.9.192 has it:
    // no Word file of ours holds one.
    const inLineOf = (type: number, props: ReadonlyArray<DocShapeProp>, blip: Uint8Array) => {
      const fsp = new Uint8Array(8);
      new DataView(fsp.buffer).setUint32(0, 1026, true);
      const sp = concatBytes(artRecord(2, type, 0xf00a, fsp), buildFopt(props));
      const region = concatBytes(artRecord(0xf, 0, 0xf004, sp), blip);
      const { doc, losses } = readDoc(
        buildDoc([{ text: `${PIC}\r`, compressed: true }], {
          formatRuns: [{ length: 1, picOffset: 0 }, { length: 1 }],
          data: buildPicf(region, 6000, 2000),
        }),
      );
      expect(losses.some((l) => l.severity === 'dropped')).toBe(false);
      return doc.body[0];
    };
    const drawn = inLineOf(136, [[0x00c0, 'HEAD']], new Uint8Array(0));
    expect(drawn?.kind === 'shape' && drawn.shape).toMatchObject({ width: 300, height: 100 });
    expect(drawn?.kind === 'shape' && textOf(drawn.shape.text?.content)).toEqual(['HEAD']);
    expect(drawn?.kind === 'shape' && drawn.shape.float).toBeUndefined();
    const picture = inLineOf(
      75,
      [
        [0x0108, 0x4000],
        [0x0109, 0x4000],
      ],
      PNG_1x1,
    );
    expect(picture?.kind === 'image' && picture.image.wash).toEqual({ gain: 0.25, black: 0.25 });
  });

  it("sets a shape beside a page's first words on that page, not on one more", () => {
    const text = `Before\r\x13 SHAPE  \\* MERGEFORMAT \x14${DRAWN}\x01\x15beside\r`;
    const at = text.indexOf('\x01');
    const { doc } = readDoc(
      buildDoc([{ text, compressed: false }], {
        formatRuns: [{ length: at }, { length: 1, picOffset: 0 }, { length: text.length - at - 1 }],
        paraRuns: [{ length: 7 }, { length: text.length - 7, pageBreakBefore: true }],
        data: buildFramePicf(600, 600),
        shapes: [{ ...art(), cp: text.indexOf(DRAWN) }],
      }),
    );
    const breaks = doc.body.map((el) =>
      el.kind === 'paragraph'
        ? el.paragraph.properties.pageBreakBefore === true
        : el.kind === 'shape' && el.shape.paragraphProperties.pageBreakBefore === true,
    );
    expect(doc.body.map((el) => el.kind)).toEqual(['paragraph', 'paragraph', 'shape']);
    expect(breaks).toEqual([false, true, false]);
  });

  it('reads the watermarks of a .doc, in each header and behind its text', () => {
    // F23: our probe wmk15 as LibreOffice writes it. Word prints each where the
    // .docx has it, the picture washed out, and the text turned as VML's is.
    const { doc } = readDoc(
      new Uint8Array(readFileSync('tests/fixtures/doc/F23-lo-watermarks.doc')),
    );
    const header = (section: number, type: string): ReadonlyArray<BodyElement> => {
      const ref = doc.sections[section]?.properties.headers.find((h) => h.type === type);
      return doc.headersFooters?.get(ref?.relationshipId ?? '') ?? [];
    };
    const marks = (type: string): Array<string> =>
      header(0, type).flatMap((el) =>
        el.kind === 'shape' ? [textOf(el.shape.text?.content).join('|')] : [],
      );
    expect(['first', 'even', 'default'].map(marks)).toEqual([['FIRST'], ['EVEN'], ['ODD']]);
    const picture = header(2, 'default').find((el) => el.kind === 'image');
    const wash = picture?.kind === 'image' ? picture.image.wash : undefined;
    expect(wash?.gain).toBeCloseTo(0.3, 3);
    expect(wash?.black).toBeCloseTo(0.35, 2);
    const turned = header(7, 'default').find((el) => el.kind === 'shape');
    expect(turned?.kind === 'shape' && turned.shape).toMatchObject({
      transform: { rotation60k: 330 * 60000, flipH: true },
      float: { behind: true, wrap: 'none' },
    });
  });
});

describe('doc reader: the paragraph mark', () => {
  // [MS-DOC] §2.4.6.1 — the CHPX of a paragraph's CR is its mark's, which the
  // paragraph carries as a .docx one carries its `w:pPr/w:rPr`, list or not.
  // The mark makes the line a trailing break leaves (§17.3.3.1): Word for Mac
  // sets "Hamburg" and a break over a 24pt mark 13.80 + 27.60pt tall, over a
  // 6pt one 13.80 + 6.90pt, in a .doc it saved itself (Times New Roman,
  // positions by AppleScript, 2026-12-14), and what a spacing of more lines
  // adds to a picture alone on its line is the mark's too. The mark counts
  // for nothing on a line with text.
  const LB = String.fromCharCode(0x0b);
  // Word's Courier New line is 2320/2048 of the size.
  const L = (sizePt: number): number => (sizePt * 2320) / 2048;
  // "A", then `text` in 12pt over a mark of `markPt`, then "B", in Courier New.
  const built = (text: string, markPt: number): FlowDoc =>
    readDoc(
      buildDoc([{ text: `A\r${text}\rB\r`, compressed: false }], {
        fonts: ['Courier New'],
        formatRuns: [
          { length: 2 + text.length, fontAscii: 0, sizeHalfPts: 24 },
          { length: 1, fontAscii: 0, sizeHalfPts: markPt * 2 },
          { length: 2, fontAscii: 0, sizeHalfPts: 24 },
        ],
      }),
    ).doc;
  // How far the middle paragraph reaches: from "A" above it to "B" below.
  const height = (doc: FlowDoc, layoutProfile?: 'word'): number => {
    const laid = layoutStyledDocument(doc.body, {
      registry: FontRegistry.fromBytes(FONTS),
      ...flowRenderOptions(doc),
      ...(layoutProfile ? { layoutProfile } : {}),
    });
    const lines = laid.pages[0]!.commands.filter((c): c is TextLineItem => c.type === 'line');
    const at = (text: string): number => {
      const hit = lines.find((l) =>
        l.line.tokens.some((t) => t.kind === 'text' && t.text.includes(text)),
      );
      if (!hit) throw new Error(`no line holds ${text}`);
      return hit.baselineY;
    };
    return at('B') - at('A') - L(12);
  };

  // "A", a 72 × 36pt picture alone at 1.5 lines over a mark of `markPt`, then "B".
  const pictured = (markPt: number): FlowDoc =>
    readDoc(
      buildDoc([{ text: `A\r${PIC}\rB\r`, compressed: false }], {
        fonts: ['Courier New'],
        formatRuns: [
          { length: 2, fontAscii: 0, sizeHalfPts: 24 },
          { length: 1, picOffset: 0 },
          { length: 1, fontAscii: 0, sizeHalfPts: markPt * 2 },
          { length: 2, fontAscii: 0, sizeHalfPts: 24 },
        ],
        paraRuns: [
          { length: 2 },
          { length: 2, lineSpacing: { dyaLine: 360, multiple: true } },
          { length: 2 },
        ],
        data: buildPicf(PNG_1x1, 1440, 720),
      }),
    ).doc;

  it('is carried on a paragraph that is no list item', () => {
    const p = paragraphs(built('P01', 24))[1];
    expect(p?.kind === 'paragraph' && p.paragraph.properties.runProperties).toMatchObject({
      fontSizePt: 24,
      fontFamily: { ascii: 'Courier New' },
    });
  });

  it.each([undefined, 'word'] as const)(
    'sets the line a trailing break leaves in its size (profile %s)',
    (profile) => {
      expect(height(built(`P02${LB}`, 24), profile)).toBeCloseTo(L(12) + L(24), 3);
      expect(height(built(`P03${LB}`, 6), profile)).toBeCloseTo(L(12) + L(6), 3);
      // …and counts for nothing on a line with text.
      expect(height(built('P04', 24), profile)).toBeCloseTo(L(12), 3);
    },
  );

  it.each([undefined, 'word'] as const)(
    'gives a picture alone on its line what a spacing of more lines adds (profile %s)',
    (profile) => {
      // Word: a 30pt picture at 1.5 lines and a 12pt line stand 57.76pt apart
      // over a 24pt mark, 48.46 over an 8pt one (57.60 and 48.40 reckoned).
      expect(height(pictured(24), profile)).toBeCloseTo(36 + L(24) / 2, 3);
      expect(height(pictured(8), profile)).toBeCloseTo(36 + L(8) / 2, 3);
    },
  );

  // §17.3.1.29 — written as a .docx, every mark is the paragraph's `w:pPr/w:rPr`,
  // a picture's alone on its line as well. Left off the picture's paragraph,
  // the line a spacing of more lines adds to it came back the package's 11pt.
  it.each([undefined, 'word'] as const)('stands as tall through .docx (profile %s)', (profile) => {
    const viaDocx = (doc: FlowDoc): FlowDoc => readDocx(writeDocx(doc).bytes).doc;
    for (const doc of [built(`P05${LB}`, 24), built(`P06${LB}`, 6), pictured(24), pictured(8)]) {
      expect(height(viaDocx(doc), profile)).toBeCloseTo(height(doc, profile), 3);
    }
  });
});
