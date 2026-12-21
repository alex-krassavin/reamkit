/**
 * LRM, RLM and ALM order the text and are then left out under 'word': Word's
 * PDF has none of them, and gives none of them room (our probe rlm1, 21.12:
 * each between Latin letters, digits and Hebrew letters, in Arial and Times
 * New Roman, in a left-to-right and a `w:bidi` paragraph; and probe lvq2, whose
 * `hebrew2` list numbers Word opens with an RLM). The other profiles draw them
 * in the glyphs the face has for them, and read them back.
 */
import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import type { LayoutProfile } from '@/layout/styled-layout';
import type { ParsedTtf } from '@/core/font/ttf-parser';
import { Ream } from '@/core/converter/ream';
import { createFontMeasure } from '@/core/font/measure';
import { parseTtf } from '@/core/font/ttf-parser';
import { clearFontCache } from '@/core/fonts';

const ARIMO_BYTES = new Uint8Array(readFileSync('tests/fixtures/fonts/Arimo-Regular.ttf'));
const ARIMO = parseTtf(ARIMO_BYTES);
const DEVANAGARI = parseTtf(
  new Uint8Array(readFileSync('tests/fixtures/fonts/NotoSansDevanagari-shaping.ttf')),
);

const LRM = String.fromCharCode(0x200e);
const RLM = String.fromCharCode(0x200f);
const ALM = String.fromCharCode(0x061c);

/**
 * Arimo, its cmap also giving ALM a glyph that takes room (its "x"), as Noto
 * Sans Arabic's does: 0.6 em.
 */
const withRoomyAlm: ParsedTtf = {
  ...ARIMO,
  glyphForCodepoint: (cp: number) =>
    cp === 0x061c ? ARIMO.glyphForCodepoint(0x78) : ARIMO.glyphForCodepoint(cp),
};

describe('a bidi mark in the measure', () => {
  it('takes no room and draws no glyph where the marks go undrawn', () => {
    const undrawn = createFontMeasure(withRoomyAlm, false, withRoomyAlm, false);
    for (const mark of [LRM, RLM, ALM]) {
      expect(undrawn.textWidthPt(`ab${mark}cd`, 12)).toBe(undrawn.textWidthPt('abcd', 12));
      expect(undrawn.encodeTextAsCidHex(`ab${mark}cd`)).toBe(undrawn.encodeTextAsCidHex('abcd'));
      expect(undrawn.textWidthPt(`ab${mark}cd`, 12, true)).toBe(
        undrawn.textWidthPt('abcd', 12, true),
      );
      expect(undrawn.spacingSlots(`ab${mark}cd`)).toBe(4);
    }
  });

  it('is drawn in the glyph the face has for it by default', () => {
    const drawn = createFontMeasure(withRoomyAlm, false);
    expect(drawn.textWidthPt(`ab${ALM}cd`, 12)).toBeGreaterThan(drawn.textWidthPt('abcd', 12));
    expect(drawn.encodeTextAsCidHex(`ab${RLM}cd`)).not.toBe(drawn.encodeTextAsCidHex('abcd'));
    expect(drawn.spacingSlots(`ab${RLM}cd`)).toBe(5);
  });

  it('keeps the characters a shaped cluster stands for where they are written', () => {
    // कि: the vowel sign is drawn before its consonant, and stands for the
    // character after the mark.
    const undrawn = createFontMeasure(DEVANAGARI, false, DEVANAGARI, false);
    const ka = String.fromCharCode(0x0915);
    const i = String.fromCharCode(0x093f);
    expect(undrawn.glyphSources(`${ka}${i}`)).toEqual([1, 0]);
    expect(undrawn.glyphSources(`${ka}${RLM}${i}`)).toEqual([2, 0]);
    expect(undrawn.glyphRun(`${ka}${RLM}${i}`).gids).toEqual(undrawn.glyphRun(`${ka}${i}`).gids);
  });
});

/** The text layer of "ab<RLM>cd ef<LRM>gh" in Arial. */
const readBack = async (profile: LayoutProfile): Promise<string> => {
  clearFontCache();
  const docx = buildDocxFromBody(
    '<w:p><w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/></w:rPr>' +
      `<w:t xml:space="preserve">ab${RLM}cd ef${LRM}gh</w:t></w:r></w:p>`,
  );
  const pdf = await Ream.parse(docx).convert('pdf', {
    fonts: { regular: ARIMO_BYTES },
    layoutProfile: profile,
  });
  return new TextDecoder().decode(await Ream.parse(pdf).convert('md'));
};

describe('a bidi mark on the page', () => {
  it("is not in the text layer under 'word', as it is not in Word's PDF", async () => {
    const text = await readBack('word');
    expect(text).toContain('abcd efgh');
  });

  for (const profile of ['ream', 'libreoffice'] as const) {
    it(`is read back under '${profile}'`, async () => {
      expect(await readBack(profile)).toContain(`ab${RLM}cd ef${LRM}gh`);
    });
  }
});
