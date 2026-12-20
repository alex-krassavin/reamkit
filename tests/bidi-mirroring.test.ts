// UAX #9 L4: a character Unicode mirrors, set right to left, is drawn as its
// mirror. "אב (גד) הו" in a right-to-left paragraph was drawn "וה )דג( בא",
// every bracket facing away from the text it encloses; Word for Mac draws
// "וה (דג) בא", and mirrors ≤ ≥ « » < > [ ] { } the same way, not ∑, which
// has no mirror among the characters (our probe l4a, 20.12). The page still
// reads as written: the mirror's glyph is shown under a code of its own,
// named after the character written — Word names it after the glyph, and its
// "(גד)" reads back ")גד(".
import { readFileSync } from 'node:fs';

import { unzlibSync } from 'fflate';
import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import type { FetchLike } from '@/core/fonts';
import type { LayoutProfile } from '@/layout/styled-layout';
import { Ream } from '@/core/converter/ream';
import { parseTtf } from '@/core/font';

const ARIMO = new Uint8Array(readFileSync('tests/fixtures/fonts/Arimo-Regular.ttf'));
const FACE = parseTtf(ARIMO);
const gid = (ch: string): number => FACE.glyphForCodepoint(ch.codePointAt(0)!);
const offline: FetchLike = () => Promise.reject(new Error('offline'));
const latin1 = new TextDecoder('latin1');

/** A right-to-left paragraph of runs: `[text, rtl]` each. */
const paragraph = (...runs: Array<[string, boolean]>): Uint8Array =>
  buildDocxFromBody(
    `<w:p><w:pPr><w:bidi/></w:pPr>${runs
      .map(
        ([text, rtl]) =>
          `<w:r>${rtl ? '<w:rPr><w:rtl/></w:rPr>' : ''}<w:t xml:space="preserve">${text}</w:t></w:r>`,
      )
      .join('')}</w:p>`,
  );

const pdfOf = (docx: Uint8Array, profile: LayoutProfile, pdfA?: 'PDF/A-1b'): Promise<Uint8Array> =>
  Ream.parse(docx).convert('pdf', {
    fonts: { regular: ARIMO },
    fontFetch: offline,
    layoutProfile: profile,
    ...(pdfA ? { pdfA } : {}),
  });

/** The bytes of object `id`'s stream, inflated. */
function objectStream(pdf: Uint8Array, id: number): Uint8Array {
  const text = latin1.decode(pdf);
  const head = new RegExp(`(?:^|\\s)${id} 0 obj[^]*?stream\\r?\\n`, 'u').exec(text)!;
  const start = head.index + head[0].length;
  return unzlibSync(pdf.subarray(start, text.indexOf('endstream', start)));
}

/** Every Flate stream of a PDF, inflated, as Latin-1 text. */
function inflated(pdf: Uint8Array): Array<string> {
  const text = latin1.decode(pdf);
  const out: Array<string> = [text];
  const re = /\/FlateDecode[^]*?stream\r?\n/gu;
  for (let m = re.exec(text); m; m = re.exec(text)) {
    const start = m.index + m[0].length;
    try {
      out.push(latin1.decode(unzlibSync(pdf.subarray(start, text.indexOf('endstream', start)))));
    } catch {
      // Not a stream this test reads.
    }
  }
  return out;
}

/** What a reader needs of a one-font page: the codes each show draws, and their names and glyphs. */
function readPage(pdf: Uint8Array): {
  shows: Array<Array<number>>;
  names: Map<number, string>;
  glyphOf: (code: number) => number;
} {
  const streams = inflated(pdf);
  const shows: Array<Array<number>> = [];
  for (const s of streams) {
    for (const show of s.matchAll(/(<[0-9A-F]+>|\[[^\]]*\]) ?T[jJ]/gu)) {
      const codes: Array<number> = [];
      for (const hex of show[1]!.matchAll(/<([0-9A-F]+)>/gu)) {
        for (let i = 0; i < hex[1]!.length; i += 4)
          codes.push(parseInt(hex[1]!.slice(i, i + 4), 16));
      }
      shows.push(codes);
    }
  }
  const names = new Map<number, string>();
  const cmap = streams.find((s) => s.includes('begincmap'))!;
  for (const m of cmap.matchAll(/^<([0-9A-F]{4})> <([0-9A-F]+)>$/gmu)) {
    const units = m[2]!.match(/.{4}/gu)!.map((u) => parseInt(u, 16));
    names.set(parseInt(m[1]!, 16), String.fromCharCode(...units));
  }
  const map = /\/CIDToGIDMap (\d+) 0 R/u.exec(latin1.decode(pdf));
  const bytes = map ? objectStream(pdf, Number(map[1])) : undefined;
  const glyphOf = (code: number): number =>
    bytes ? (bytes[code * 2]! << 8) | bytes[code * 2 + 1]! : code;
  return { shows, names, glyphOf };
}

/**
 * The glyphs an SVG page draws, left to right, as the characters they are
 * the glyphs of; a space between them is not a glyph, and is left out.
 */
async function svgShapes(docx: Uint8Array, profile: LayoutProfile): Promise<string> {
  const svg = new TextDecoder().decode(
    await Ream.parse(docx).convert('svg', {
      fonts: { regular: ARIMO },
      fontFetch: offline,
      layoutProfile: profile,
    }),
  );
  const charOf = new Map<number, string>();
  for (let cp = 0x20; cp < 0x3000; cp++) {
    const g = FACE.glyphForCodepoint(cp);
    if (g !== 0 && !charOf.has(g)) charOf.set(g, String.fromCodePoint(cp));
  }
  const groups = [
    ...svg.matchAll(/<g transform="matrix\([^ ]+ 0 0 [^ ]+ ([^ ]+) [^)]+\)"[^>]*>(.*?)<\/g>/gu),
  ]
    .map((m) => ({
      x: Number(m[1]),
      text: [...m[2]!.matchAll(/href="#g\d+-(\d+)"/gu)]
        .map((u) => charOf.get(Number(u[1])))
        .join(''),
    }))
    .sort((a, b) => a.x - b.x);
  return groups.map((g) => g.text).join('');
}

describe('a mirrored character set right to left', () => {
  it.each<LayoutProfile>(['word', 'ream'])(
    'is drawn as its mirror and named as written (%s)',
    async (profile) => {
      const page = readPage(await pdfOf(paragraph(['אב (גד) הו', true]), profile));
      const show = page.shows.find((codes) => codes.includes(gid('ד')))!;
      // Drawn from the word's end: the "(" first, its glyph the ")".
      expect(show.map(page.glyphOf)).toEqual([gid('('), gid('ד'), gid('ג'), gid(')')]);
      // Each bracket under a code past the font's glyphs, named after the
      // character written: the show reads ")דג(", "(גד)" from its end.
      expect(show[0]).toBeGreaterThanOrEqual(FACE.numGlyphs);
      expect(show[3]).toBeGreaterThanOrEqual(FACE.numGlyphs);
      expect(show.map((code) => page.names.get(code)).join('')).toBe(')דג(');
    },
  );

  it('is drawn mirrored on an SVG page too', async () => {
    expect(await svgShapes(paragraph(['אב (גד) הו', true]), 'word')).toBe('וה(דג)בא');
  });

  it('is every sign Unicode pairs, ≤ and ≥ among them, but not ∑', async () => {
    // ≤ and ≥ were strong left-to-right letters, and ran left to right
    // between the Hebrew letters; ∑ is mirrored with no counterpart.
    expect(await svgShapes(paragraph(['אב [גד] «ח» ≤ט≥ ∑ל', true]), 'word')).toBe('ל∑≤ט≥«ח»[דג]בא');
  });

  it('is not one in a run Word sets left to right, under Word', async () => {
    // A run that does not say it runs right to left is an embedding of its
    // own in Word, left to right: its brackets are not mirrored. Unicode sets
    // them at the paragraph's level, between the Hebrew and the period.
    const docx = paragraph(['אב ', true], ['(Reboot).', false]);
    expect(await svgShapes(docx, 'word')).toBe('(Reboot).בא');
    expect(await svgShapes(docx, 'ream')).toBe('.(Reboot)בא');
    const word = readPage(await pdfOf(docx, 'word'));
    expect(word.shows.flat().filter((code) => code >= FACE.numGlyphs)).toEqual([]);
  });

  it('is in the CIDSet of a PDF/A-1 page', async () => {
    const pdf = await pdfOf(paragraph(['אב (גד) הו', true]), 'word', 'PDF/A-1b');
    const page = readPage(pdf);
    const codes = page.shows.flat().filter((code) => code >= FACE.numGlyphs);
    expect(codes).toHaveLength(2);
    const set = objectStream(pdf, Number(/\/CIDSet (\d+) 0 R/u.exec(latin1.decode(pdf))![1]));
    for (const code of codes) expect(set[code >> 3]! & (0x80 >> (code & 7))).not.toBe(0);
  });
});
