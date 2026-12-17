// §17.3.2.26 `w:hint="eastAsia"` and the faces of cells, measured in Word for
// Mac's PDFs of our probes hint1 to hint6, cells1 and cells2 (16.12), and pcells1 (17.12).
//
// Under the hint Word sets ¡ α – → ① in the run's eastAsia face — the face
// the slot names where Word has it with Han, MS Mincho where it names Arial —
// and leaves ASCII where it was; where the slot is unset or names Times New
// Roman it moves nothing. MS Gothic, SimSun and BatangChe set each character
// at half an em or a whole one, by the code page they were made for: α → ‘ ”
// are an em wide in MS Gothic, which Shift_JIS writes in two bytes.

import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import type { SubstituteKey } from '@/core/fonts';
import type { TextLineItem, TextToken } from '@/layout/page-doc';
import { Ream } from '@/core/converter/ream';
import { flowRenderOptions } from '@/core/converter/project';
import { FontRegistry } from '@/core/font';
import { parseTtf } from '@/core/font/ttf-parser';
import { subsetTtf } from '@/core/font/ttf-subset';
import { fontSlotOf } from '@/core/fonts/scripts';
import { wordCellEm } from '@/core/fonts/word-cell-widths';
import { wordBlankWidth } from '@/core/fonts/word-bold';
import { layoutStyledDocument } from '@/layout/styled-layout';
import { readDocx } from '@/word/docx-reader';
import { writeDocx } from '@/word/docx-writer';

const ALPHA = 0x3b1;
const ARROW = 0x2192;
const ARIMO_BYTES = new Uint8Array(readFileSync('tests/fixtures/fonts/Arimo-Regular.ttf'));

// Arimo stands in for Arial and, squeezed to half an em, for MS Gothic and
// MS Mincho, whose stand-in is Cousine's key.
const ARIMO = FontRegistry.fromBytes({ regular: ARIMO_BYTES });
const registries = new Map<SubstituteKey, FontRegistry>([
  ['arimo', ARIMO],
  ['cousine', ARIMO],
]);
const SQUEEZE = 1024 / 1229;

/** The width of one 12 pt paragraph of `text` whose run's `w:rFonts` has `fonts` and whose `w:rPr` `rPr`. */
const paragraph = (text: string, fonts: string, rPr: string): number => {
  const body =
    `<w:p><w:r><w:rPr><w:rFonts ${fonts}/>${rPr}<w:sz w:val="24"/></w:rPr>` +
    `<w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
  const flow = Ream.parse(buildDocxFromBody(body)).flow;
  return layoutStyledDocument(flow.body, {
    registry: registries.get('arimo')!,
    registriesByFamily: registries,
    ...flowRenderOptions(flow),
    layoutProfile: 'word',
  })
    .pages.flatMap((page) => page.commands.filter((c): c is TextLineItem => c.type === 'line'))
    .flatMap((l) => l.line.tokens.filter((t): t is TextToken => t.kind === 'text'))
    .reduce((w, t) => w + t.widthPt, 0);
};

/** The width of `cp` between two x's in such a paragraph, under 'word'. */
const width = (cp: number, fonts: string, rPr = ''): number =>
  paragraph(`x${String.fromCodePoint(cp)}x`, fonts, rPr) - paragraph('xx', fonts, rPr);

/** Arimo's advance of `cp` at 12 pt. */
const arimo = (cp: number): number => {
  const face = parseTtf(ARIMO_BYTES);
  return (12 * face.advanceWidths[face.glyphForCodepoint(cp)]!) / face.unitsPerEm;
};

const ARIAL_GOTHIC = 'w:ascii="Arial" w:hAnsi="Arial" w:eastAsia="MS Gothic"';

describe('w:hint="eastAsia"', () => {
  it('moves what Western and East Asian text share to the eastAsia slot', () => {
    for (const cp of [0xa1, 0xb0, 0xd7, ALPHA, 0x416, 0x2014, 0x201c, ARROW, 0x2460, 0xe000]) {
      expect(fontSlotOf(cp, false, false, 'eastAsia'), cp.toString(16)).toBe('eastAsia');
      expect(fontSlotOf(cp), cp.toString(16)).not.toBe('eastAsia');
    }
    // Not ASCII, the no-break space, combining marks, ϐ, Ԁ, ἀ, à.
    for (const cp of [0x41, 0xa0, 0x301, 0x3d0, 0x500, 0x1f00, 0xe0]) {
      expect(fontSlotOf(cp, false, false, 'eastAsia'), cp.toString(16)).not.toBe('eastAsia');
    }
    // The letters of pinyin go too where the run's East Asian language is Chinese.
    for (const cp of [0xe0, 0x101, 0x1ce, 0x251, 0x1e3f]) {
      expect(fontSlotOf(cp, false, false, 'chinese'), cp.toString(16)).toBe('eastAsia');
    }
  });

  it("sets an α in the eastAsia slot's face, an em wide in MS Gothic", () => {
    // Word: 1.004 em, MS Gothic's; Arial's 0.578 without the hint.
    expect(width(ALPHA, `${ARIAL_GOTHIC} w:hint="eastAsia"`)).toBeCloseTo(12, 6);
    expect(width(ALPHA, ARIAL_GOTHIC)).toBeCloseTo(arimo(ALPHA), 6);
  });

  it('sets it in MS Mincho where the slot names a Latin face', () => {
    // Word: α and → 1.004 em, MS Mincho's, the slot naming Arial or Georgia.
    const georgia = 'w:ascii="Arial" w:hAnsi="Arial" w:eastAsia="Georgia" w:hint="eastAsia"';
    expect(width(ALPHA, georgia)).toBeCloseTo(12, 6);
    expect(width(ARROW, georgia)).toBeCloseTo(12, 6);
  });

  it('moves nothing where the slot names Times New Roman or nothing', () => {
    const tnr = 'w:ascii="Arial" w:hAnsi="Arial" w:eastAsia="Times New Roman" w:hint="eastAsia"';
    expect(width(ALPHA, tnr)).toBeCloseTo(arimo(ALPHA), 6);
    expect(width(ALPHA, 'w:ascii="Arial" w:hAnsi="Arial" w:hint="eastAsia"')).toBeCloseTo(
      arimo(ALPHA),
      6,
    );
  });

  it('moves the letters of pinyin under a Chinese language only', () => {
    // Word: à is MS Gothic's half em under zh-CN, Arial's 0.556 under ja-JP.
    const hinted = `${ARIAL_GOTHIC} w:hint="eastAsia"`;
    expect(width(0xe0, hinted, '<w:lang w:val="en-US" w:eastAsia="zh-CN"/>')).toBeCloseTo(
      arimo(0xe0) * SQUEEZE,
      6,
    );
    expect(width(0xe0, hinted, '<w:lang w:val="en-US" w:eastAsia="ja-JP"/>')).toBeCloseTo(
      arimo(0xe0),
      6,
    );
  });

  it('comes back from a .docx Ream writes', () => {
    const body =
      `<w:p><w:r><w:rPr><w:rFonts ${ARIAL_GOTHIC} w:hint="eastAsia"/></w:rPr>` +
      '<w:t>x</w:t></w:r></w:p>';
    const again = readDocx(writeDocx(Ream.parse(buildDocxFromBody(body)).flow).bytes).doc;
    const para = again.body.find((e) => e.kind === 'paragraph');
    expect(
      para?.kind === 'paragraph' ? para.paragraph.runs[0]?.properties.fontHint : undefined,
    ).toBe('eastAsia');
  });
});

describe('the faces of cells', () => {
  it('set at an em what their code page writes in two bytes', () => {
    for (const face of ['MS Gothic', 'MS Mincho', 'SimSun', 'NSimSun', 'SimHei', 'BatangChe']) {
      for (const cp of [ALPHA, ARROW, 0x201c, 0xd7, 0x2460]) {
        expect(wordCellEm(face, cp), `${face} ${cp.toString(16)}`).toBe(1);
      }
      // é, and Han, which the faces drawing Han set.
      expect(wordCellEm(face, 0xe9), face).toBeUndefined();
      expect(wordCellEm(face, 0x65e5), face).toBeUndefined();
    }
    // SimSun's pinyin is half an em though GBK writes it in two bytes.
    expect(wordCellEm('SimSun', 0xe0)).toBeUndefined();
    expect(wordCellEm('SimSun', 0x1ce)).toBeUndefined();
    // MS Gothic's dingbats are an em, its suits half.
    expect(wordCellEm('MS Gothic', 0x2702)).toBe(1);
    expect(wordCellEm('MS Gothic', 0x2660)).toBe(0.5);
    // BatangChe's ® and euro.
    expect(wordCellEm('BatangChe', 0xae)).toBe(1);
    expect(wordCellEm('MingLiU', ALPHA)).toBeUndefined();
    expect(wordCellEm('Arial', ALPHA)).toBeUndefined();
  });

  it("set MS Gothic's α an em wide, and in a bold its own bold wider", () => {
    const gothic = 'w:ascii="MS Gothic" w:hAnsi="MS Gothic" w:eastAsia="MS Gothic"';
    expect(width(ALPHA, gothic)).toBeCloseTo(12, 6);
    // Word's own bold: 40/2048 em wider.
    expect(width(ALPHA, gothic, '<w:b/>')).toBeCloseTo((12 * (2048 + 40)) / 2048, 6);
  });

  // Our probe pcells1 (17.12): cells2's Shift_JIS characters in each face.
  it("set MS PGothic's, MS PMincho's and MS UI Gothic's as MS Gothic's, ten at half an em, the suits their own", () => {
    for (const face of ['MS PGothic', 'MS PMincho', 'MS UI Gothic', 'ＭＳ Ｐゴシック']) {
      for (const cp of [ALPHA, ARROW, 0xb0, 0xd7, 0x2702, 0x2460]) {
        expect(wordCellEm(face, cp), `${face} ${cp.toString(16)}`).toBe(1);
      }
      for (const cp of [0xa8, 0xb4, 0xb6, 0x2010, 0x2018, 0x201d, 0x2020, 0x2021, 0x263c]) {
        expect(wordCellEm(face, cp), `${face} ${cp.toString(16)}`).toBe(0.5);
      }
      for (const cp of [0x263a, 0x2660, 0x2669, 0x266e, 0xe9]) {
        expect(wordCellEm(face, cp), `${face} ${cp.toString(16)}`).toBeUndefined();
      }
    }
    const pgothic = 'w:ascii="MS PGothic" w:hAnsi="MS PGothic" w:eastAsia="MS PGothic"';
    expect(width(ALPHA, pgothic)).toBeCloseTo(12, 6);
    expect(width(0x2018, pgothic)).toBeCloseTo(6, 6);
    expect(width(0x2660, pgothic)).toBeCloseTo(arimo(0x2660), 6);
  });

  it("set MS Gothic's three-per-em space at a sixth, MS PGothic's figure space as a digit", () => {
    expect(wordBlankWidth('MS Gothic', 0x2004, false)).toBeCloseTo(1 / 6, 9);
    expect(wordBlankWidth('MS PGothic', 0x2007, false)).toBeCloseTo(160 / 256, 9);
  });
});

/** The advance of each glyph in a font program's `hmtx`, by its `hhea`. */
const advancesOf = (font: Uint8Array): Array<number> => {
  const view = new DataView(font.buffer, font.byteOffset, font.byteLength);
  const tables = new Map<string, number>();
  for (let i = 0; i < view.getUint16(4); i++) {
    const at = 12 + 16 * i;
    tables.set(String.fromCharCode(...font.subarray(at, at + 4)), view.getUint32(at + 8));
  }
  const longs = view.getUint16(tables.get('hhea')! + 34);
  const glyphs = view.getUint16(tables.get('maxp')! + 4);
  const hmtx = tables.get('hmtx')!;
  return Array.from({ length: glyphs }, (_, g) =>
    view.getUint16(hmtx + Math.min(g, longs - 1) * 4),
  );
};

describe('a subset of a face whose advances are not its program', () => {
  it("carries the face's advances in its hmtx", () => {
    const face = parseTtf(ARIMO_BYTES);
    const a = face.glyphForCodepoint(ALPHA);
    const x = face.glyphForCodepoint(0x78);
    const widths = [...face.advanceWidths];
    widths[a] = face.unitsPerEm;
    const out = advancesOf(subsetTtf({ ...face, advanceWidths: widths }, [a, x]));
    expect(out[a]).toBe(face.unitsPerEm);
    expect(out[x]).toBe(face.advanceWidths[x]);
    // A face with the program's own advances keeps them.
    expect(advancesOf(subsetTtf(face, [a, x]))[a]).toBe(face.advanceWidths[a]);
  });
});
