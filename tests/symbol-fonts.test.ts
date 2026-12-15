import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import type { FetchLike } from '@/core/fonts';
import { Ream } from '@/core/converter/ream';
import { clearFontCache } from '@/core/fonts';
import { buildTrueType } from '@/core/font/ttf-build';
import { scriptForCodepoint } from '@/core/fonts/scripts';
import { fromSymbolFont, symbolGeometryOf } from '@/core/metafile/symbol-fonts';
import { readDocx } from '@/word/docx-reader';

// The private-use spelling Word writes a symbol-font code in: the low byte
// plus 0xF000.
const pua = (low: number): string => String.fromCharCode(0xf000 + low);

describe('Symbol codes are the signs SymbolMT draws', () => {
  it('reads 0x2D as the minus sign, in either spelling', () => {
    expect(fromSymbolFont(pua(0x2d), 'Symbol')).toBe('−');
    expect(fromSymbolFont('-', 'Symbol')).toBe('−');
  });

  it('reads 0xB4 as the times sign and 0xD7 as the dot operator', () => {
    expect(fromSymbolFont(pua(0xb4), 'Symbol')).toBe('×');
    expect(fromSymbolFont(pua(0xd7), 'Symbol')).toBe('⋅');
  });

  it('reads every glyph SymbolMT has, by its name', () => {
    // A bullet list in Symbol's diamond (form_footnotes.docx) printed dots;
    // the suits are the black ones, as SymbolMT draws them.
    expect([0xa7, 0xa8, 0xa9, 0xaa].map((b) => fromSymbolFont(pua(b), 'Symbol')).join('')).toBe(
      '♣♦♥♠',
    );
    expect(fromSymbolFont('"$Ce', 'Symbol')).toBe('∀∃Χε');
    expect(fromSymbolFont(pua(0xce) + pua(0xe1) + pua(0xf2), 'Symbol')).toBe('∈⟨∫');
    // Where it has no glyph, the code is kept.
    expect(fromSymbolFont(pua(0x80) + pua(0xf0), 'Symbol')).toBe(pua(0x80) + pua(0xf0));
  });

  it('leaves a hyphen in an ordinary font alone', () => {
    expect(fromSymbolFont('-', 'Times New Roman')).toBe('-');
  });

  it('reads a w:sym minus as the minus sign', () => {
    const body =
      '<w:p><w:r><w:t>a</w:t><w:sym w:font="Symbol" w:char="F02D"/><w:t>b</w:t></w:r></w:p>';
    const { doc } = readDocx(buildDocxFromBody(body));
    const text = doc.body.flatMap((b) =>
      b.kind === 'paragraph' ? b.paragraph.runs.map((r) => r.text) : [],
    );
    expect(text.join('')).toBe('a−b');
  });
});

// Wingdings, Wingdings 2 and 3 and Webdings: every glyph read as the character
// Unicode encoded for it, and the faces that draw those characters fetched.
// Before, the four shared a table of nineteen bullets and boxes, so Wingdings 2
// `l` was read as Wingdings' circle where it is ③, and everything else, the
// smiley Wingdings `J` and every Webdings picture, was set as the letter.
const u = (...cps: Array<number>): string => String.fromCodePoint(...cps);
const byte = (b: number): string => String.fromCharCode(b);
const range = (from: number, to: number): Array<number> =>
  Array.from({ length: to - from + 1 }, (_, i) => from + i);

describe('the pictures of the symbol faces Office documents name', () => {
  // The bytes each face has no glyph at, or a glyph Unicode has no character
  // for: Wingdings `ÿ` is the Windows logo.
  const BLANK: Record<string, ReadonlyArray<number>> = {
    Wingdings: [0x7f, 0xff],
    'Wingdings 2': [0x7f, ...range(0xfa, 0xff)],
    'Wingdings 3': [0x7f, ...range(0xf1, 0xff)],
    Webdings: [0x7f],
  };

  it('reads every glyph of the four as a character, spelled either way', () => {
    for (const [face, blank] of Object.entries(BLANK)) {
      for (const b of range(0x21, 0xff)) {
        const read = fromSymbolFont(byte(b), face);
        // A (3,0) cmap has the same glyph at U+F0xx.
        expect(fromSymbolFont(pua(b), face), `${face} ${b.toString(16)}`).toBe(
          blank.includes(b) ? pua(b) : read,
        );
        if (blank.includes(b)) expect(read, `${face} ${b.toString(16)}`).toBe(byte(b));
        else expect(read, `${face} ${b.toString(16)}`).not.toBe(byte(b));
      }
    }
  });

  it('reads each face as its own, as Unicode names its pictures', () => {
    // Wingdings: the smiley `J`, the pencil `!`, the arrowhead `Ø` Word's list
    // gallery offers, the shadowed square `q` and the check mark `ü`.
    expect(fromSymbolFont('J!Øqü', 'Wingdings')).toBe(u(0x263a, 0x1f589, 0x2b9a, 0x2751, 0x2713));
    // Wingdings 2 `l` is ③, not Wingdings' circle; `P` the light check mark.
    expect(fromSymbolFont('lPR', 'Wingdings 2')).toBe(u(0x2462, 0x1f5f8, 0x2611));
    // Wingdings 3: triangles and arrows.
    expect(fromSymbolFont('p!', 'Wingdings 3')).toBe(u(0x25b2, 0x2b60));
    // Webdings: the spider `!`, the large circle `n`, the check mark `a`.
    expect(fromSymbolFont('!na', 'Webdings')).toBe(u(0x1f577, 0x2b24, 0x2714));
  });

  it('reads a plain circle or square as the plain one', () => {
    // Wingdings `l`, `n` and `o` are MEDIUM BLACK CIRCLE, BLACK MEDIUM SQUARE
    // and MEDIUM WHITE SQUARE, and Webdings `g` and `c` BLACK and WHITE LARGE
    // SQUARE: emoji on a page, or a face whose line is half as tall again.
    expect(fromSymbolFont('lno', 'Wingdings')).toBe(u(0x25cf, 0x25a0, 0x25a1));
    expect(fromSymbolFont('gc', 'Webdings')).toBe(u(0x25a0, 0x25a1));
  });

  it('draws as a shape only what is one', () => {
    expect(symbolGeometryOf('lnuw', 'Wingdings')).toEqual([
      'circle',
      'square',
      'diamond',
      'diamond',
    ]);
    expect(symbolGeometryOf('gn', 'Webdings')).toEqual(['square', 'circle']);
    // White squares, a lozenge, a pinwheel star, and the circled digits and
    // arrows of Wingdings 2 and 3 at the bytes of Wingdings' shapes.
    for (const ch of 'ors') expect(symbolGeometryOf(ch, 'Wingdings'), ch).toBeUndefined();
    expect(symbolGeometryOf('l', 'Webdings')).toBeUndefined();
    expect(symbolGeometryOf('l', 'Wingdings 2')).toBeUndefined();
    expect(symbolGeometryOf('l', 'Wingdings 3')).toBeUndefined();
  });

  it('sends their characters to the symbol faces', () => {
    expect(scriptForCodepoint(0x1f577)).toBe('symbols2'); // Webdings `!`
    expect(scriptForCodepoint(0x1f8a0)).toBe('symbols2'); // Wingdings 3 `Z`
    expect(scriptForCodepoint(0x1f10b)).toBe('symbols1'); // Wingdings 0x80
    expect(scriptForCodepoint(0x2423)).toBe('symbols2'); // Wingdings 3 `V`
    // Mathematical Symbols-B is the math face's: Symbols 2 has 3 of its 128.
    expect(scriptForCodepoint(0x29eb)).toBe('math'); // Wingdings `t`
  });

  it("fetches the symbol faces for a Webdings picture under 'word'", async () => {
    // Every download answers with the one face the repo carries: the test is
    // about WHICH faces are asked for.
    const roboto = new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf'));
    const asked: Array<string> = [];
    const fontFetch: FetchLike = (url) => {
      asked.push(url.split('/').pop() ?? url);
      return Promise.resolve({
        ok: true,
        arrayBuffer: () =>
          Promise.resolve(
            roboto.buffer.slice(roboto.byteOffset, roboto.byteOffset + roboto.byteLength),
          ),
      });
    };
    const docx = buildDocxFromBody(
      '<w:p><w:r><w:rPr><w:rFonts w:ascii="Webdings" w:hAnsi="Webdings"/></w:rPr>' +
        '<w:t>!</w:t></w:r></w:p>',
    );
    clearFontCache();
    await Ream.parse(docx).convert('pdf', { fontFetch, layoutProfile: 'word' });
    expect(asked.some((f) => f.startsWith('NotoSansSymbols2'))).toBe(true);
  });

  it('keeps a picture beyond the BMP in the text of the page', async () => {
    // The spider is U+1F577, and the /ToUnicode map named only what the BMP
    // reaches: the page read back U+FFFD where it drew one.
    const BOX = [
      { op: 'move', x: 50, y: 0 },
      { op: 'line', x: 450, y: 0 },
      { op: 'line', x: 450, y: 700 },
      { op: 'line', x: 50, y: 700 },
      { op: 'close' },
    ] as const;
    const symbols = buildTrueType({
      family: 'Test Symbols',
      bold: false,
      italic: false,
      postScriptName: 'TestSymbols',
      glyphs: [
        { codePoints: [0x20], outline: [], advance: 250 },
        { codePoints: [0x1f577], outline: BOX, advance: 500 },
      ],
      ascent: 800,
      descent: -200,
      fsType: 0,
    });
    const roboto = new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf'));
    const fontFetch: FetchLike = (url) => {
      const face = url.includes('NotoSansSymbols2') ? symbols : roboto;
      return Promise.resolve({
        ok: true,
        arrayBuffer: () => Promise.resolve(face.slice().buffer),
      });
    };
    const docx = buildDocxFromBody(
      '<w:p><w:r><w:rPr><w:rFonts w:ascii="Webdings" w:hAnsi="Webdings"/></w:rPr>' +
        '<w:t>!</w:t></w:r></w:p>',
    );
    clearFontCache();
    const pdf = await Ream.parse(docx).convert('pdf', { fontFetch, layoutProfile: 'word' });
    clearFontCache();
    expect(new TextDecoder('latin1').decode(pdf)).toContain('+TestSymbols');
    const text = new TextDecoder().decode(await Ream.parse(pdf).convert('md'));
    expect(text.trim()).toBe(u(0x1f577));
  });
});
