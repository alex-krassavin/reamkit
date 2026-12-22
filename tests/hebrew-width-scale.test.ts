// Word draws a run's Hebrew in the face the run names, at that face's widths:
// its lines of Times New Roman and Arial Hebrew in our probe shy6 stand within
// 0.02 pt of those faces' advances (Word for Mac's own DFonts, 17.12). Tinos
// and Arimo, metric twins for Latin, set their Hebrew 13 % and 8 % wider, so
// a line of Hebrew held fewer words than Word's in every profile. One factor
// per cut, summed over running Hebrew; Courier New's Hebrew is Cousine's.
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
import { FontRegistry } from '@/core/font';
import { parseTtf } from '@/core/font/ttf-parser';
import { scriptWidthScale } from '@/core/fonts';
import { layoutStyledDocument } from '@/layout/styled-layout';

const here = dirname(fileURLToPath(import.meta.url));
const BYTES = new Uint8Array(readFileSync(resolve(here, 'fixtures/fonts/Arimo-Regular.ttf')));
const FACE = FontRegistry.fromBytes({ regular: BYTES });
const PARSED = parseTtf(BYTES);
const registries = new Map<SubstituteKey, FontRegistry>([
  ['arimo', FACE],
  ['tinos', FACE],
  ['cousine', FACE],
]);

const HEBREW = 'שלום';

/** The face's own width of `text` at 12 pt. */
const own = (text: string): number =>
  [...text].reduce(
    (w, c) =>
      w +
      (PARSED.advanceWidths[PARSED.glyphForCodepoint(c.codePointAt(0)!)]! / PARSED.unitsPerEm) * 12,
    0,
  );

/** The width of `text` in one 12 pt paragraph of `font`, right to left if `bidi`. */
const width = (font: string, text: string, profile?: LayoutProfile, bidi = false): number => {
  const body =
    `<w:p>${bidi ? '<w:pPr><w:bidi/></w:pPr>' : ''}<w:r><w:rPr><w:rFonts w:ascii="${font}" w:hAnsi="${font}" w:cs="${font}"/>` +
    `<w:sz w:val="24"/><w:szCs w:val="24"/></w:rPr>` +
    `<w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
  const flow = Ream.parse(buildDocxFromBody(body)).flow;
  return layoutStyledDocument(flow.body, {
    registry: FACE,
    registriesByFamily: registries,
    ...flowRenderOptions(flow),
    ...(profile ? { layoutProfile: profile } : {}),
  })
    .pages.flatMap((page) => page.commands.filter((c): c is TextLineItem => c.type === 'line'))
    .flatMap((l) => l.line.tokens.filter((t): t is TextToken => t.kind === 'text'))
    .reduce((w, t) => w + t.widthPt, 0);
};

describe('scriptWidthScale', () => {
  it("is Word's face over its twin, per cut, in the Hebrew blocks only", () => {
    expect(scriptWidthScale('Times New Roman', 0x05d0, 'regular')).toBe(0.883);
    expect(scriptWidthScale('times new roman ', 0xfb2a, 'boldItalic')).toBe(0.923);
    expect(scriptWidthScale('Arial', 0x05e9, 'bold')).toBe(0.895);
    expect(scriptWidthScale('Arial', 0x05e9, 'italic')).toBe(0.918);
    // Latin is metric-compatible, and Courier New's Hebrew is Cousine's.
    expect(scriptWidthScale('Arial', 0x61, 'regular')).toBeUndefined();
    expect(scriptWidthScale('Courier New', 0x05d0, 'regular')).toBeUndefined();
    expect(scriptWidthScale(undefined, 0x05d0, 'regular')).toBeUndefined();
  });
});

describe("a run's Hebrew at the width of the face it names", () => {
  for (const profile of [undefined, 'word', 'libreoffice'] as const) {
    it(`sets Times New Roman and Arial Hebrew at Word's widths, under '${profile ?? 'ream'}'`, () => {
      expect(width('Times New Roman', HEBREW, profile)).toBeCloseTo(own(HEBREW) * 0.883, 2);
      expect(width('Arial', HEBREW, profile)).toBeCloseTo(own(HEBREW) * 0.918, 2);
    });

    it(`leaves the Latin beside it, and Courier New's Hebrew, as they are, under '${profile ?? 'ream'}'`, () => {
      expect(width('Arial', 'abc', profile)).toBeCloseTo(own('abc'), 2);
      expect(width('Courier New', HEBREW, profile)).toBeCloseTo(own(HEBREW), 2);
      // A face that maps to the same twin but is not one Word has: Liberation
      // Sans, which Word draws as Arial, so at Arial's width under 'word' alone.
      expect(width('Liberation Sans', HEBREW, profile)).toBeCloseTo(
        own(HEBREW) * (profile === 'word' ? 0.918 : 1),
        2,
      );
    });

    it(`keeps the scale on a Hebrew word led by a mark or a quote, under '${profile ?? 'ream'}'`, () => {
      // A right-to-left word took the width of its first character's face:
      // led by an RLM (F13's hebrew2 list markers) or a quotation mark, its
      // letters were set at Tinos's width.
      const RLM = '\u200f';
      expect(width('Times New Roman', `${RLM}${HEBREW}`, profile)).toBeCloseTo(
        own(RLM) + own(HEBREW) * 0.883,
        2,
      );
      expect(width('Times New Roman', `"${HEBREW}"`, profile, true)).toBeCloseTo(
        own('""') + own(HEBREW) * 0.883,
        2,
      );
    });
  }
});
