/**
 * A character no face draws is the face's missing glyph on the page, and in
 * the text layer the character itself, as LibreOffice's PDF reads it back
 * (our probe miss1, 21.12: U+0378, U+E000, U+F0000 and U+1D11E between
 * letters, each read back as itself by pdftotext). Under 'word' it reads as
 * U+FFFD, as Word's PDF does.
 */
import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import type { LayoutProfile } from '@/layout/styled-layout';
import { Ream } from '@/core/converter/ream';
import { clearFontCache } from '@/core/fonts';

const ARIMO = new Uint8Array(readFileSync('tests/fixtures/fonts/Arimo-Regular.ttf'));

/** The text layer of a paragraph "a?b c?d" in Arial, its ? characters Arimo lacks. */
const readBack = async (profile: LayoutProfile): Promise<string> => {
  clearFontCache();
  const docx = buildDocxFromBody(
    '<w:p><w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/></w:rPr>' +
      '<w:t xml:space="preserve">a͸b cd e\u{1D11E}f</w:t></w:r></w:p>',
  );
  const pdf = await Ream.parse(docx).convert('pdf', {
    fonts: { regular: ARIMO },
    layoutProfile: profile,
  });
  return new TextDecoder().decode(await Ream.parse(pdf).convert('md'));
};

describe('the text layer of a missing glyph', () => {
  for (const profile of ['ream', 'libreoffice'] as const) {
    it(`reads back as the character it stands for, under '${profile}'`, async () => {
      expect(await readBack(profile)).toContain('a͸b cd e\u{1D11E}f');
    });
  }

  it("reads back as no character of the document's under 'word', as Word's PDF does", async () => {
    const text = await readBack('word');
    expect(text).not.toMatch(/[͸\u{1D11E}]/u);
    expect(text).toContain('a');
  });
});
