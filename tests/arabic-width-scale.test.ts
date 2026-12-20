// Word draws a run's Arabic in the face the run names, joined, at that face's
// own widths: each line of our probe arw1 (Word for Mac, 20.12) stands within
// 0.07 pt of Arial's, Times New Roman's and Courier New's shaped advances. The
// metric twins have no Arabic, so Ream draws it in Noto Sans Arabic, whose
// letters run a fifth wider than Arial's and narrower than Courier New's. One
// factor per cut, summed over running Arabic; Word draws an italic run's
// Arabic upright, in the regular face.
import { readFileSync } from 'node:fs';
import { dirname, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import type { SubstituteKey } from '@/core/fonts';
import type { LayoutProfile } from '@/layout/styled-layout';
import type { TextLineItem, TextToken } from '@/layout/page-doc';
import { Ream } from '@/core/converter/ream';
import { flowRenderOptions } from '@/core/converter/project';
import { FontRegistry, parseTtf, shapeText } from '@/core/font';
import { scriptFaceWidthScale } from '@/core/fonts';
import { layoutStyledDocument } from '@/layout/styled-layout';

const here = dirname(fileURLToPath(import.meta.url));
const LATIN = FontRegistry.fromBytes({
  regular: new Uint8Array(readFileSync(resolve(here, 'fixtures/fonts/Arimo-Regular.ttf'))),
});
const ARABIC_BYTES = new Uint8Array(
  readFileSync(resolve(here, 'fixtures/fonts/NotoSansArabic-subset.ttf')),
);
const ARABIC = parseTtf(ARABIC_BYTES);
const registries = new Map<SubstituteKey, FontRegistry>([
  ['arimo', LATIN],
  ['tinos', LATIN],
  ['cousine', LATIN],
  ['arabic', FontRegistry.fromBytes({ regular: ARABIC_BYTES })],
]);

const WORD = 'صحيح';

/** Noto Sans Arabic's own width of `text`, joined, at 12 pt. */
const own = (text: string): number =>
  (shapeText(
    text,
    ARABIC.glyphForCodepoint,
    ARABIC.advanceWidths,
    ARABIC.ligatures,
    ARABIC.kerning,
    ARABIC.joiningForms,
  ).advances.reduce((a, b) => a + b, 0) /
    ARABIC.unitsPerEm) *
  12;

/**
 * The width of the text tokens of one 12 pt right-to-left paragraph holding a
 * run of `text` whose Latin slots name `latin` and whose complex-script slot
 * names `cs`, with the run properties `extra`, set right to left if `rtl`.
 */
const width = (
  text: string,
  {
    latin,
    cs = latin,
    extra = '',
    rtl = true,
  }: { latin: string; cs?: string; extra?: string; rtl?: boolean },
  profile?: LayoutProfile,
): number => {
  const body =
    `<w:p><w:pPr><w:bidi/></w:pPr><w:r><w:rPr>` +
    `<w:rFonts w:ascii="${latin}" w:hAnsi="${latin}" w:cs="${cs}"/>${extra}` +
    `<w:sz w:val="24"/><w:szCs w:val="24"/>${rtl ? '<w:rtl/>' : ''}</w:rPr>` +
    `<w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
  const flow = Ream.parse(buildDocxFromBody(body)).flow;
  return layoutStyledDocument(flow.body, {
    registry: LATIN,
    registriesByFamily: registries,
    ...flowRenderOptions(flow),
    ...(profile ? { layoutProfile: profile } : {}),
  })
    .pages.flatMap((page) => page.commands.filter((c): c is TextLineItem => c.type === 'line'))
    .flatMap((l) => l.line.tokens.filter((t): t is TextToken => t.kind === 'text'))
    .reduce((w, t) => w + t.widthPt, 0);
};

describe('scriptFaceWidthScale', () => {
  it("is Word's face over Noto Sans Arabic, per cut, for Arabic only", () => {
    expect(scriptFaceWidthScale('Arial', 0x0635, 'regular')).toBe(0.79);
    expect(scriptFaceWidthScale('arial ', 0xfeb3, 'bold')).toBe(0.807);
    // Word draws an italic run's Arabic in the upright face.
    expect(scriptFaceWidthScale('Arial', 0x0635, 'italic')).toBe(0.79);
    expect(scriptFaceWidthScale('Arial', 0x0635, 'boldItalic')).toBe(0.807);
    // Times New Roman draws Arial's Arabic letters.
    expect(scriptFaceWidthScale('Times New Roman', 0x0644, 'regular')).toBe(0.79);
    expect(scriptFaceWidthScale('Courier New', 0x0644, 'bold')).toBe(1.283);
    // Not Arabic, or a face that has none.
    expect(scriptFaceWidthScale('Arial', 0x05d0, 'regular')).toBeUndefined();
    expect(scriptFaceWidthScale('Arial', 0x61, 'regular')).toBeUndefined();
    expect(scriptFaceWidthScale('Calibri', 0x0635, 'regular')).toBeUndefined();
    expect(scriptFaceWidthScale(undefined, 0x0635, 'regular')).toBeUndefined();
  });
});

describe("a run's Arabic at the width of the face it names", () => {
  for (const profile of [undefined, 'word', 'libreoffice'] as const) {
    const name = profile ?? 'ream';

    it(`sets Arial, Times New Roman and Courier New Arabic at Word's widths, under '${name}'`, () => {
      expect(width(WORD, { latin: 'Arial' }, profile)).toBeCloseTo(own(WORD) * 0.79, 2);
      expect(width(WORD, { latin: 'Times New Roman' }, profile)).toBeCloseTo(own(WORD) * 0.79, 2);
      expect(width(WORD, { latin: 'Courier New' }, profile)).toBeCloseTo(own(WORD) * 1.283, 2);
    });

    it(`takes the cut the run is drawn in, italic upright, under '${name}'`, () => {
      const bold = '<w:b/><w:bCs/>';
      const italic = '<w:i/><w:iCs/>';
      expect(width(WORD, { latin: 'Arial', extra: bold }, profile)).toBeCloseTo(
        own(WORD) * 0.807,
        2,
      );
      expect(width(WORD, { latin: 'Arial', extra: italic }, profile)).toBeCloseTo(
        own(WORD) * 0.79,
        2,
      );
      expect(width(WORD, { latin: 'Arial', extra: bold + italic }, profile)).toBeCloseTo(
        own(WORD) * 0.807,
        2,
      );
    });

    it(`scales the Arabic of the words alone, joined, and no other face's, under '${name}'`, () => {
      // كتب joins kaf, teh and beh: the factor rides on the joined forms.
      expect(width('كتب', { latin: 'Arial' }, profile)).toBeCloseTo(own('كتب') * 0.79, 2);
      expect(width('abc', { latin: 'Arial' }, profile)).toBeCloseTo(
        width('abc', { latin: 'Arial', cs: 'Calibri' }, profile),
        2,
      );
      // A face Word has no Arabic in leaves Noto Sans Arabic as it is.
      expect(width(WORD, { latin: 'Calibri' }, profile)).toBeCloseTo(own(WORD), 2);
    });
  }

  it("takes the face of the slot Word draws the letters from, under 'word'", () => {
    // A run without w:rtl draws its Arabic from its Latin slot: Courier New's,
    // though the complex-script slot names Arial (arw1, last row).
    expect(width(WORD, { latin: 'Courier New', cs: 'Arial', rtl: false }, 'word')).toBeCloseTo(
      own(WORD) * 1.283,
      2,
    );
    expect(width(WORD, { latin: 'Courier New', cs: 'Arial' }, 'word')).toBeCloseTo(
      own(WORD) * 0.79,
      2,
    );
  });
});
