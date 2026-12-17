import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildDoc } from './fixtures/build-doc';
import { buildDocxFromBody } from './fixtures/build-docx';
import type { FetchLike } from '@/core/fonts';
import { Ream } from '@/core/converter/ream';
import { clearFontCache } from '@/core/fonts';
import { buildTrueType } from '@/core/font/ttf-build';
import { scriptForCodepoint } from '@/core/fonts/scripts';
import { fromSymbolFont, symbolFaceLacks, symbolGeometryOf } from '@/core/metafile/symbol-fonts';
import { readDoc } from '@/word/doc/doc-reader';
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

// A `w:sym` read through the same tables. Its own table of 25 Wingdings bytes
// read Wingdings 2 and 3 and Webdings as Wingdings, the rest as nothing drawn,
// and 20 of its 25 as other signs than the face draws (its ☑ was Wingdings'
// 🗶). Word draws each byte in the face named, and a bare byte (`00E8`) as its
// private-use spelling (our probe wsym1, 16.12).
describe("a w:sym's character, as the face it names draws it", () => {
  const symText = (font: string, chars: ReadonlyArray<string>): string => {
    const syms = chars.map((c) => `<w:sym w:font="${font}" w:char="${c}"/>`).join('');
    const { doc } = readDocx(buildDocxFromBody(`<w:p><w:r>${syms}</w:r></w:p>`));
    return doc.body
      .flatMap((b) => (b.kind === 'paragraph' ? b.paragraph.runs.map((r) => r.text) : []))
      .join('');
  };
  const code = (b: number): string => `F0${b.toString(16).toUpperCase().padStart(2, '0')}`;

  it('reads every byte of the five faces through their tables', () => {
    for (const font of ['Wingdings', 'Wingdings 2', 'Wingdings 3', 'Webdings', 'Symbol']) {
      const bytes = range(0x20, 0xff);
      // A byte a picture face has no glyph at is its missing glyph (below).
      const missing = (b: number): boolean => font !== 'Symbol' && symbolFaceLacks(font, b);
      expect(symText(font, bytes.map(code)), font).toBe(
        bytes.map((b) => (missing(b) ? u(0xfffd) : fromSymbolFont(pua(b), font))).join(''),
      );
    }
  });

  it('knows the bytes each face has no glyph at, as Word draws them', () => {
    const empty = (font: string): Array<number> =>
      range(0x20, 0xff).filter((b) => symbolFaceLacks(font, b));
    expect(empty('Wingdings')).toEqual([0x7f]);
    expect(empty('Wingdings 2')).toEqual([0x7f, ...range(0xfa, 0xff)]);
    expect(empty('Wingdings 3')).toEqual([0x7f, ...range(0xf1, 0xff)]);
    expect(empty('Webdings')).toEqual([0x7f]);
    expect(empty('Symbol')).toEqual([0x7f, ...range(0x80, 0xa0), 0xf0, 0xff]);
    expect(empty('Monotype Sorts')).toEqual([]);
  });

  it("reads a code outside Symbol's bytes at its byte in a Windows code page", () => {
    // Word draws `w:char="03B1"` of Symbol as ⟨, the glyph at byte E1, where
    // code page 1253 holds α; • at byte 95 of 1252, where Symbol has no glyph;
    // → in no code page as Symbol's missing glyph (our probe wsym2, 16.12).
    // Ream drew α, • and → as themselves.
    const body =
      '<w:p><w:r>' +
      ['03B1', '0391', '2022', '2192']
        .map((c) => `<w:sym w:font="Symbol" w:char="${c}"/>`)
        .join('') +
      '</w:r></w:p>';
    const { doc } = readDocx(buildDocxFromBody(body));
    const runs = doc.body.flatMap((b) => (b.kind === 'paragraph' ? b.paragraph.runs : []));
    expect(runs.map((r) => [r.text, r.properties.fontFamily?.ascii])).toEqual([
      [fromSymbolFont(pua(0xe1), 'Symbol'), undefined],
      [fromSymbolFont(pua(0xc1), 'Symbol'), undefined],
      [pua(0x95), 'Symbol'],
      [u(0xfffd), 'Symbol'],
    ]);
    expect(runs[0]!.text).toBe(u(0x27e8));
  });

  it('reads a code a picture face has no glyph for as U+FFFD, set in that face', () => {
    // Word draws the face's missing glyph for a byte it leaves empty and for
    // a code outside its bytes, and its PDF reads it as U+FFFD (our probes
    // wsym2 and wsym3, 16.12). Ream drew the code in the run's font, an arrow
    // or a box. The Windows logo, Wingdings' FF, is a glyph of its own.
    const syms = [
      ['Wingdings', '2192'],
      ['Webdings', '0391'],
      ['Wingdings 2', 'F0FB'],
      ['Wingdings 3', 'F0F1'],
      ['Webdings', 'F07F'],
      ['Wingdings', 'F0FF'],
      ['Wingdings', 'F0E8'],
    ];
    const body =
      '<w:p><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/></w:rPr>' +
      syms.map(([f, c]) => `<w:sym w:font="${f}" w:char="${c}"/>`).join('') +
      '</w:r></w:p>';
    const { doc } = readDocx(buildDocxFromBody(body));
    const runs = doc.body.flatMap((b) => (b.kind === 'paragraph' ? b.paragraph.runs : []));
    expect(runs.map((r) => [r.text, r.properties.fontFamily?.ascii])).toEqual([
      [u(0xfffd), 'Wingdings'],
      [u(0xfffd), 'Webdings'],
      [u(0xfffd), 'Wingdings 2'],
      [u(0xfffd), 'Wingdings 3'],
      [u(0xfffd), 'Webdings'],
      [u(0xf0ff), 'Wingdings'],
      [u(0x1f87a), 'Calibri'],
    ]);
  });

  it("reads Wingdings' ticks and boxes as the face draws them", () => {
    expect(symText('Wingdings', ['F0FB', 'F0FC', 'F0FD', 'F0FE'])).toBe(
      u(0x1f5f6, 0x2713, 0x1f5f7, 0x1f5f9),
    );
  });

  it('reads a bare byte as its private-use spelling, and a PostScript name as its face', () => {
    expect(symText('Wingdings', ['00E8'])).toBe(symText('Wingdings', ['F0E8']));
    expect(symText('SymbolMT', ['F061'])).toBe(u(0x3b1));
    expect(symText('Wingdings-Regular', ['F06C'])).toBe(u(0x25cf));
  });

  it('keeps a code in an ordinary face as the character it is', () => {
    expect(symText('Segoe UI Symbol', ['2714'])).toBe(u(0x2714));
  });

  it("keeps a symbol after a note's reference as the reference's own mark", () => {
    // tdf129912.docx: a footnote marked ♣ in Symbol, by w:customMarkFollows.
    const body =
      '<w:p><w:r><w:footnoteReference w:customMarkFollows="1" w:id="1"/>' +
      '<w:sym w:font="Symbol" w:char="F0A7"/></w:r></w:p>';
    const { doc } = readDocx(buildDocxFromBody(body));
    const runs = doc.body.flatMap((b) => (b.kind === 'paragraph' ? b.paragraph.runs : []));
    expect(runs.map((r) => [r.text, r.footnoteRef, r.customMark])).toEqual([
      [u(0x2663), '1', true],
    ]);
  });

  it('sets a code of an ordinary face in that face, a run of its own', () => {
    const body =
      '<w:p><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/></w:rPr>' +
      '<w:t>a</w:t><w:sym w:font="Arial" w:char="2192"/><w:sym w:font="Wingdings" w:char="F0FC"/>' +
      '<w:t>b</w:t></w:r></w:p>';
    const { doc } = readDocx(buildDocxFromBody(body));
    const runs = doc.body.flatMap((b) => (b.kind === 'paragraph' ? b.paragraph.runs : []));
    expect(runs.map((r) => [r.text, r.properties.fontFamily?.ascii, r.symbolsRead])).toEqual([
      ['a', 'Calibri', undefined],
      [u(0x2192), 'Arial', true],
      [u(0x2713), 'Calibri', true],
      ['b', 'Calibri', undefined],
    ]);
  });
});

// The .doc form of a w:sym: a `(` in the text, under sprmCSymbol, which names
// the font and the code. The reader took the sprm for nothing, so every symbol
// a .doc held was set as `(` in the run's own font. Word keeps the sprm when
// it names an ordinary face, and draws the code there as the character it is
// (our probes wsym1 and wsym2, saved by Word as .doc, 16.12).
describe("a .doc's symbol character, as the face it names draws it", () => {
  // Times New Roman, Wingdings, Symbol, Arial.
  const FONTS = ['Times New Roman', 'Wingdings', 'Symbol', 'Arial'];
  const DOC = buildDoc([{ text: 'a(b((c(d (x)\r', compressed: false }], {
    fonts: FONTS,
    formatRuns: [
      { length: 1 },
      { length: 1, symbol: { font: 1, code: 0xf0fc } },
      { length: 1 },
      { length: 2, symbol: { font: 2, code: 0xf061 } },
      { length: 1 },
      { length: 1, symbol: { font: 3, code: 0x2192 } },
      { length: 7 },
    ],
  });
  const runs = () =>
    readDoc(DOC).doc.body.flatMap((b) => (b.kind === 'paragraph' ? b.paragraph.runs : []));

  it('reads each `(` under sprmCSymbol as its face draws the code, and leaves a plain one', () => {
    expect(
      runs()
        .map((r) => r.text)
        .join(''),
    ).toBe(`a${u(0x2713)}b${u(0x3b1, 0x3b1)}c${u(0x2192)}d (x)`);
  });

  it('sets a code of an ordinary face in that face', () => {
    const fonts = runs().map((r) => [r.text, r.properties.fontFamily?.ascii]);
    expect(fonts).toContainEqual([u(0x2192), 'Arial']);
    expect(fonts).not.toContainEqual([u(0x2713), 'Wingdings']);
  });

  it('marks the symbol runs read, so their own fonts read them no further', () => {
    expect(
      runs()
        .filter((r) => r.symbolsRead === true)
        .map((r) => r.text),
    ).toEqual([u(0x2713), u(0x3b1, 0x3b1), u(0x2192)]);
  });

  it('puts no `(` in their place in Markdown', async () => {
    const md = new TextDecoder().decode(await Ream.parse(DOC).convert('md'));
    expect(md).toContain(`a${u(0x2713)}b${u(0x3b1, 0x3b1)}c${u(0x2192)}d (x)`);
  });

  it('reads a code a picture face has no glyph for as U+FFFD, set in that face', () => {
    const doc = buildDoc([{ text: '((x\r', compressed: false }], {
      fonts: ['Times New Roman', 'Wingdings', 'Wingdings 3'],
      formatRuns: [
        { length: 1, symbol: { font: 1, code: 0x2192 } },
        { length: 1, symbol: { font: 2, code: 0xf0f5 } },
        { length: 2 },
      ],
    });
    // …and Symbol's Greek at its code-page byte, as in a w:sym.
    const greek = buildDoc([{ text: '(\r', compressed: false }], {
      fonts: ['Times New Roman', 'Symbol'],
      formatRuns: [{ length: 1, symbol: { font: 1, code: 0x3b1 } }, { length: 1 }],
    });
    expect(
      readDoc(greek)
        .doc.body.flatMap((b) => (b.kind === 'paragraph' ? b.paragraph.runs : []))
        .map((r) => r.text)
        .join(''),
    ).toBe(u(0x27e8));
    const read = readDoc(doc).doc.body.flatMap((b) =>
      b.kind === 'paragraph' ? b.paragraph.runs : [],
    );
    expect(read.map((r) => [r.text, r.properties.fontFamily?.ascii]).slice(0, 2)).toEqual([
      [u(0xfffd), 'Wingdings'],
      [u(0xfffd), 'Wingdings 3'],
    ]);
  });
});
