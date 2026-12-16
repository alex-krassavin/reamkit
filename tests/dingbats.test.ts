// Monotype Sorts, which Word ships, and ZapfDingbats are one face under two
// names, ITC Zapf Dingbats' 201 pictures at the same bytes. The PDF reader read
// it whole; the rest of the library read it through nineteen bytes shared with
// every symbol face, most of them the wrong picture: `o` a white square where it
// is ❏, `s` a small square where it is ▲.

import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import { Ream } from '@/core/converter/ream';
import { flowAsTypeset } from '@/core/converter/project';
import { zapfDingbatsChar } from '@/core/fonts/dingbats';
import { wordSymbolChar } from '@/core/fonts/word-substitute';
import { fromSymbolFont, symbolGeometryOf } from '@/core/metafile/symbol-fonts';

const u = (...cps: Array<number>): string => String.fromCodePoint(...cps);
const pua = (low: number): string => String.fromCharCode(0xf000 + low);
const FACES = ['Monotype Sorts', 'ZapfDingbats', 'Zapf Dingbats'];

describe('Monotype Sorts and Zapf Dingbats', () => {
  it('read every byte as the picture ITC Zapf Dingbats has there, spelled either way', () => {
    for (const face of FACES) {
      for (let byte = 0x21; byte <= 0xfe; byte++) {
        const ch = zapfDingbatsChar(byte);
        if (ch === undefined) continue;
        expect(
          fromSymbolFont(String.fromCharCode(byte), face),
          `${face} ${byte.toString(16)}`,
        ).toBe(ch);
        expect(fromSymbolFont(pua(byte), face), `${face} ${byte.toString(16)}`).toBe(ch);
      }
    }
    // Monotype Sorts' own glyph names, byte by byte (Word for Mac's font).
    expect(fromSymbolFont('opqrstwx', 'Monotype Sorts')).toBe(
      u(0x274f, 0x2750, 0x2751, 0x2752, 0x25b2, 0x25bc, 0x25d7, 0x2758),
    );
    expect(fromSymbolFont('§ü', 'Monotype Sorts')).toBe(u(0x2767, 0x27bc));
    // A byte the face has no glyph at is left as it is.
    expect(fromSymbolFont('ÿ', 'Monotype Sorts')).toBe('ÿ');
  });

  it('draw as a shape only the circle, the square and the diamond', () => {
    expect(symbolGeometryOf('lnu', 'Monotype Sorts')).toEqual(['circle', 'square', 'diamond']);
    // Squares with a shadow, triangles, a half-filled circle.
    for (const ch of 'oqrstw') {
      expect(symbolGeometryOf(ch, 'Monotype Sorts'), ch).toBeUndefined();
      expect(symbolGeometryOf(ch, 'ZapfDingbats'), ch).toBeUndefined();
    }
  });

  it("are read in a run's text as Word reads them", () => {
    // Monotype Sorts is Word's own: its glyph at the byte, or at its own code.
    expect(wordSymbolChar(0x6c, 'Monotype Sorts', false)).toBe(u(0x25cf));
    expect(wordSymbolChar(0xf06e, 'Monotype Sorts', false)).toBe(u(0x25a0));
    // Zapf Dingbats it has no face of: the byte's picture, drawn elsewhere —
    // but its own code is no character of it, U+FFFD in Word's PDF.
    expect(wordSymbolChar(0x78, 'Zapf Dingbats', false)).toBe(u(0x2758));
    expect(wordSymbolChar(0xfc, 'ZapfDingbats', false)).toBe(u(0x27bc));
    expect(wordSymbolChar(0xf06c, 'Zapf Dingbats', false)).toBeUndefined();
    // Past Latin-1 the character is looked for elsewhere, and a name Word does
    // not know is read as letters.
    expect(wordSymbolChar(0x2192, 'Monotype Sorts', false)).toBeUndefined();
    expect(wordSymbolChar(0x6c, 'ITC Zapf Dingbats', false)).toBeUndefined();
  });

  it('are read so in a document set as Word sets it, under either name of Zapf Dingbats', () => {
    const run = (face: string, text: string): string =>
      `<w:p><w:r><w:rPr><w:rFonts w:ascii="${face}" w:hAnsi="${face}"/></w:rPr>` +
      `<w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
    const faces = ['Monotype Sorts', 'Zapf Dingbats', 'ZapfDingbats', 'ITC Zapf Dingbats'];
    const flow = Ream.parse(buildDocxFromBody(faces.map((f) => run(f, 'lnu')).join(''))).flow;
    const texts: Array<string> = [];
    for (const el of flowAsTypeset(flow, 'word').body) {
      if (el.kind === 'paragraph') texts.push(el.paragraph.runs.map((r) => r.text).join(''));
    }
    const pictures = u(0x25cf, 0x25a0, 0x25c6);
    // Word for Mac's PDF: ●■◆ in the first three, letters in a name it does not know.
    expect(texts).toEqual([pictures, pictures, pictures, 'lnu']);
  });
});
