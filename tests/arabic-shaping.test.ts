// Arabic letters join: each takes its initial, medial, final or isolated form
// from the letters it is written between (ArabicShaping.txt), from the face's
// own single substitutions where it has them and else from the presentation
// forms its cmap reaches (U+FE70–FEFC, and U+FB50–FDFF for Persian and Urdu
// letters), with lam and alef one ligature ahead of either. Every letter of
// Noto Sans Arabic was drawn isolated: its forms are multiple substitutions
// (a dotless skeleton and its dots, set by GPOS) that Ream does not read.
//
// The glyphs and widths expected of the real face are what `hb-shape` 15.0.0
// gives on the same file wherever HarfBuzz draws one glyph where Ream does.
import { readFileSync } from 'node:fs';

import { unzlibSync } from 'fflate';
import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import type { FetchLike } from '@/core/fonts';
import { Ream } from '@/core/converter/ream';
import { analyzeString } from '@/core/bidi';
import { parseTtf, shapeText } from '@/core/font';
import { presentationLetters } from '@/core/font/arabic-joining';

const ARABIC = new Uint8Array(readFileSync('tests/fixtures/fonts/NotoSansArabic-subset.ttf'));
const FACE = parseTtf(ARABIC);
const gid = (cp: number): number => FACE.glyphForCodepoint(cp);
const shape = (text: string) =>
  shapeText(
    text,
    FACE.glyphForCodepoint,
    FACE.advanceWidths,
    FACE.ligatures,
    FACE.kerning,
    FACE.joiningForms,
  );
const width = (text: string): number => shape(text).advances.reduce((a, b) => a + b, 0);

const ZWNJ = '‌';
const ZWJ = '‍';

describe('Arabic letters in Noto Sans Arabic', () => {
  it('take their forms from the letters around them', () => {
    // كتب: kaf initial, teh medial, beh final. What single substitutions the
    // face files under init and medi move only its dots.
    expect(shape('كتب').gids).toEqual([gid(0xfedb), gid(0xfe98), gid(0xfe90)]);
    expect(width('كتب')).toBe(1878);
    expect(width('صحيح')).toBe(2562);
  });

  it('join lam and alef into one ligature, isolated or final, across a vowel mark', () => {
    expect(shape('لا').gids).toEqual([gid(0xfefb)]);
    expect(shape('لأ').gids).toEqual([gid(0xfef7)]);
    expect(shape('لإ').gids).toEqual([gid(0xfef9)]);
    expect(shape('لآ').gids).toEqual([gid(0xfef5)]);
    expect(shape('علا').gids).toEqual([gid(0xfecb), gid(0xfefc)]);
    expect(width('علا')).toBe(1102);
    // The fatha is transparent to joining, and rides on the ligature.
    expect(shape('لَا').gids).toEqual([gid(0xfefb), gid(0x064e)]);
  });

  it('give Persian and Urdu letters their forms from Presentation Forms-A', () => {
    const shaped = shape('پژوهشگاه').gids;
    expect(shaped[0]).toBe(gid(0xfb58)); // peh initial
    expect(shaped[1]).toBe(gid(0xfb8b)); // jeh final
    expect(shaped[5]).toBe(gid(0xfb95)); // gaf medial
    expect(shape('چای').gids).toEqual([gid(0xfb7c), gid(0xfe8e), gid(0x06cc)]);
  });

  it('join through a tatweel and a ZWJ, and break at a ZWNJ', () => {
    expect(shape('كـتـاب').gids).toEqual([
      gid(0xfedb),
      gid(0x0640),
      gid(0xfe98),
      gid(0x0640),
      gid(0xfe8e),
      gid(0x0628),
    ]);
    expect(width('كـتـاب')).toBe(2609);
    expect(shape(`ب${ZWJ}`).gids).toEqual([gid(0xfe91), gid(0x200d)]);
    expect(shape(`${ZWJ}ب${ZWJ}`).gids).toEqual([gid(0x200d), gid(0xfe92), gid(0x200d)]);
    // می‌خواهم: the yeh ends the first part, and the khah starts the second.
    const shaped = shape(`می${ZWNJ}خواهم`).gids;
    expect(shaped.slice(0, 4)).toEqual([gid(0xfee3), gid(0xfbfd), gid(0x200c), gid(0xfea7)]);
    expect(width(`می${ZWNJ}خواهم`)).toBe(3696);
  });
});

describe('the face’s own substitutions first', () => {
  const gidOf = (cp: number): number =>
    ({ 0x0628: 10, 0x0627: 20, 0x0644: 30, 0x0647: 40, 0xfe91: 50, 0xfefb: 60 })[cp] ?? 0;
  const advances = new Array(80).fill(100);

  it('over the presentation forms, isolated forms too', () => {
    const forms = {
      init: new Map([[10, 11]]),
      medi: new Map<number, number>(),
      fina: new Map([[20, 21]]),
      isol: new Map([[40, 41]]),
    };
    expect(shapeText('با', gidOf, advances, new Map(), new Map(), forms).gids).toEqual([11, 21]);
    expect(shapeText('ه', gidOf, advances, new Map(), new Map(), forms).gids).toEqual([41]);
  });

  it('over the lam-alef of Forms-B, where the face makes its own', () => {
    const forms = {
      init: new Map([[30, 31]]),
      medi: new Map<number, number>(),
      fina: new Map([[20, 21]]),
    };
    const own = new Map([['31,21', 70]]);
    expect(shapeText('لا', gidOf, advances, own, new Map(), forms).gids).toEqual([70]);
    expect(shapeText('لا', gidOf, advances, new Map(), new Map(), forms).gids).toEqual([60]);
  });
});

describe('ZWJ and ZWNJ are boundary neutrals (UAX #9)', () => {
  it('stand at the level of the character before them', () => {
    // A ZWJ classed left to right cut a beh in a right-to-left paragraph off
    // the word it joins, and the beh stood isolated.
    expect(analyzeString(`ب${ZWJ} ${ZWJ}ب`, 'rtl').levels).toEqual([1, 1, 1, 1, 1]);
    expect(analyzeString(`ab${ZWJ}c`, 'rtl').levels).toEqual([2, 2, 2, 2]);
    expect(analyzeString(`می${ZWNJ}خواهم`, 'rtl').levels).toEqual([1, 1, 1, 1, 1, 1, 1, 1]);
  });
});

const latin1 = new TextDecoder('latin1');
const offline: FetchLike = () => Promise.reject(new Error('offline'));
const body = (...lines: Array<string>): string =>
  lines
    .map(
      (text) =>
        `<w:p><w:pPr><w:bidi/></w:pPr><w:r><w:rPr><w:rtl/></w:rPr>` +
        `<w:t xml:space="preserve">${text}</w:t></w:r></w:p>`,
    )
    .join('');

async function pdfOf(...lines: Array<string>): Promise<Uint8Array> {
  return Ream.parse(buildDocxFromBody(body(...lines))).convert('pdf', {
    fonts: { regular: ARABIC },
    fontFetch: offline,
  });
}

/** Every Flate stream of a PDF, inflated. */
function inflated(pdf: Uint8Array): Array<string> {
  const text = latin1.decode(pdf);
  const out: Array<string> = [];
  const re = /\/FlateDecode[^]*?stream\r?\n/gu;
  for (let m = re.exec(text); m; m = re.exec(text)) {
    const start = m.index + m[0].length;
    const end = text.indexOf('endstream', start);
    try {
      out.push(latin1.decode(unzlibSync(pdf.subarray(start, end))));
    } catch {
      // Not a stream this test reads.
    }
  }
  return out;
}

const hex4 = (n: number): string => n.toString(16).padStart(4, '0').toUpperCase();
const ucs = (text: string): string => [...text].map((c) => hex4(c.codePointAt(0)!)).join('');

describe('an Arabic paragraph on a PDF page', () => {
  it('is drawn from the end of each word, in its joined forms', async () => {
    const pdf = await pdfOf('كتب');
    // A stream this short is written as it is.
    const streams = [latin1.decode(pdf), ...inflated(pdf)];
    // Shown left to right: the final beh first, the initial kaf last.
    const shown = [gid(0xfe90), gid(0xfe98), gid(0xfedb)].map(hex4).join('');
    expect(streams.some((s) => s.includes(`<${shown}> Tj`))).toBe(true);
  });

  it('names each joined form after its letters, the lam-alef after both', async () => {
    const cmap = inflated(await pdfOf('علا لا صحيح')).find((s) => s.includes('begincmap'))!;
    expect(cmap).toContain(`<${hex4(gid(0xfefc))}> <${ucs('لا')}>`);
    expect(cmap).toContain(`<${hex4(gid(0xfefb))}> <${ucs('لا')}>`);
    expect(cmap).toContain(`<${hex4(gid(0xfebb))}> <${ucs('ص')}>`);
    expect(presentationLetters(0xfefb)).toBe('لا');
  });

  it('names a form two letters share after the one the document draws it for most', async () => {
    // Noto Sans Arabic's medial yeh is ي's (U+FEF4) and ی's (U+FBFF) alike.
    expect(gid(0xfef4)).toBe(gid(0xfbff));
    const medial = hex4(gid(0xfef4));
    const arabic = inflated(await pdfOf('صحيح بيت')).find((s) => s.includes('begincmap'))!;
    expect(arabic).toContain(`<${medial}> <${ucs('ي')}>`);
    const persian = inflated(await pdfOf('بیت تیر')).find((s) => s.includes('begincmap'))!;
    expect(persian).toContain(`<${medial}> <${ucs('ی')}>`);
  });

  it('carries every glyph a word cut at the end of its line draws', async () => {
    // Too long for its line, the word is cut into its letters, each shaped
    // alone: drawn isolated, they were glyphs the subset, built from the whole
    // word's joined forms, did not have, and the page showed gaps (tdf87533).
    const pdf = await pdfOf('بتسملك'.repeat(30));
    const text = [latin1.decode(pdf), ...inflated(pdf)];
    const cmap = text.find((s) => s.includes('begincmap'))!;
    const mapped = new Set([...cmap.matchAll(/^<([0-9A-F]{4})> </gmu)].map((m) => m[1]));
    // The glyphs the page shows: the strings of each Tj, and of each TJ array.
    const shown = new Set<string>();
    for (const shows of text.flatMap((s) => [...s.matchAll(/(<[0-9A-F]+>|\[[^\]]*\]) ?T[jJ]/gu)])) {
      for (const m of shows[1]!.matchAll(/<([0-9A-F]+)>/gu)) {
        for (let i = 0; i < m[1]!.length; i += 4) shown.add(m[1]!.slice(i, i + 4));
      }
    }
    expect(shown.size).toBeGreaterThan(6);
    expect([...shown].filter((g) => !mapped.has(g))).toEqual([]);
  });

  it('reads back as written, the lam-alef and the ZWNJ too', async () => {
    const words = ['علا', 'لا', 'كتب', `می${ZWNJ}خواهم`, 'صحيح'];
    const md = new TextDecoder().decode(await Ream.parse(await pdfOf(...words)).convert('md'));
    for (const word of words) expect(md).toContain(word);
  });
});

describe('an Arabic paragraph in an SVG page', () => {
  it('draws the joined forms, hides the ZWNJ and keeps the text as written', async () => {
    const svg = new TextDecoder().decode(
      await Ream.parse(buildDocxFromBody(body('كتب', `می${ZWNJ}خواهم`))).convert('svg', {
        fonts: { regular: ARABIC },
        fontFetch: offline,
      }),
    );
    expect(svg).toMatch(new RegExp(`href="#g\\d+-${String(gid(0xfe98))}"`, 'u'));
    // Noto Sans Arabic draws a ZWNJ as a bar, for editors that show controls.
    expect(svg).not.toMatch(new RegExp(`href="#g\\d+-${String(gid(0x200c))}"`, 'u'));
    expect(svg).toContain('كتب');
    expect(svg).toContain(`می${ZWNJ}خواهم`);
  });
});
