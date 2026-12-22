/**
 * A symbol font's code, typed or a `w:sym` (or a .doc's sprmCSymbol), is drawn
 * as what its font draws at it, and under 'libreoffice' its text layer names it
 * by the code itself, as LibreOffice 26.8's PDF does (our probe sym1, 21.12:
 * U+F0E0, F0FC, F04A and F020 in Wingdings, F0DE, F061, F0B3 and F020 in
 * Symbol, F061 and F0FB in Webdings, typed and as a `w:sym`, in the .docx and
 * in Word's .doc of it, each read back by pdftotext and MuPDF as its code).
 * The other profiles read it as the character it is drawn as.
 */
import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildDoc } from './fixtures/build-doc';
import { buildDocxFromBody } from './fixtures/build-docx';
import type { LayoutProfile } from '@/layout/styled-layout';
import { Ream } from '@/core/converter/ream';
import { clearFontCache } from '@/core/fonts';

const ARIMO = new Uint8Array(readFileSync('tests/fixtures/fonts/Arimo-Regular.ttf'));

const CHECK_CODE = String.fromCharCode(0xf0fc);
const ARROW_CODE = String.fromCharCode(0xf0e0);
const BLANK_CODE = String.fromCharCode(0xf020);
const CHECK = String.fromCharCode(0x2713);

/** The text layer of a document, laid out under a profile. */
const readBack = async (source: Uint8Array, profile: LayoutProfile): Promise<string> => {
  clearFontCache();
  const pdf = await Ream.parse(source).convert('pdf', {
    fonts: { regular: ARIMO },
    layoutProfile: profile,
  });
  return new TextDecoder().decode(await Ream.parse(pdf).convert('md'));
};

const arial = '<w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/></w:rPr>';
const wingdings =
  '<w:rPr><w:rFonts w:ascii="Wingdings" w:hAnsi="Wingdings" w:cs="Wingdings"/></w:rPr>';

/** "a", a typed Wingdings check, "b c", Wingdings' arrow as a w:sym, "d e", Symbol's blank, "f". */
const DOCX = buildDocxFromBody(
  '<w:p>' +
    `<w:r>${arial}<w:t>a</w:t></w:r>` +
    `<w:r>${wingdings}<w:t>${CHECK_CODE}</w:t></w:r>` +
    `<w:r>${arial}<w:t xml:space="preserve">b c</w:t></w:r>` +
    '<w:r><w:sym w:font="Wingdings" w:char="F0E0"/></w:r>' +
    `<w:r>${arial}<w:t xml:space="preserve">d e</w:t></w:r>` +
    '<w:r><w:sym w:font="Symbol" w:char="F020"/></w:r>' +
    `<w:r>${arial}<w:t>f</w:t></w:r>` +
    '</w:p>',
);

describe("a symbol font's code in the text layer", () => {
  it("is the code itself under 'libreoffice', typed or a w:sym", async () => {
    const text = await readBack(DOCX, 'libreoffice');
    expect(text).toContain(`a${CHECK_CODE}b c${ARROW_CODE}d e${BLANK_CODE}f`);
  });

  for (const profile of ['ream', 'word'] as const) {
    it(`is the character it is drawn as under '${profile}'`, async () => {
      const text = await readBack(DOCX, profile);
      expect(text).not.toMatch(/[\uF020-\uF0FF]/u);
    });
  }

  it("is the code of a .doc's sprmCSymbol under 'libreoffice'", async () => {
    const doc = buildDoc([{ text: 'a(b\r', compressed: false }], {
      fonts: ['Arial', 'Wingdings'],
      formatRuns: [{ length: 1 }, { length: 1, symbol: { font: 1, code: 0xf0fc } }, { length: 2 }],
    });
    expect(await readBack(doc, 'libreoffice')).toContain(`a${CHECK_CODE}b`);
    expect(await readBack(doc, 'ream')).toContain(`a${CHECK}b`);
  });
});
