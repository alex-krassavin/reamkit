/**
 * The emoji no face Ream fetches for other text draws (😀 🎉 🧡, the skin
 * tones, a flag's letters) are drawn in Noto Emoji, fetched only for a
 * document that holds one and tried after every other face.
 */
import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import { buildXlsx } from './fixtures/build-xlsx';
import type { FetchLike, SubstituteKey } from '@/core/fonts';
import type { TextLineItem, TextToken } from '@/layout/page-doc';
import { Ream } from '@/core/converter/ream';
import { flowRenderOptions } from '@/core/converter/project';
import { FontRegistry } from '@/core/font';
import { buildTrueType } from '@/core/font/ttf-build';
import { clearFontCache } from '@/core/fonts';
import { isEmojiGap } from '@/core/fonts/emoji-gap';
import { layoutStyledDocument } from '@/layout/styled-layout';

/** A box `w` thousandths of an em wide. */
const box = (w: number) => [
  { op: 'move' as const, x: 0.05, y: 0 },
  { op: 'line' as const, x: w / 1000 - 0.05, y: 0 },
  { op: 'line' as const, x: w / 1000 - 0.05, y: 0.7 },
  { op: 'close' as const },
];
const face = (name: string, glyphs: ReadonlyArray<[number, number]>): Uint8Array =>
  buildTrueType({
    family: name,
    bold: false,
    italic: false,
    postScriptName: name.replace(/ /g, ''),
    glyphs: [
      { codePoints: [0x20], outline: [], advance: 250 },
      ...glyphs.map(([cp, w]) => ({ codePoints: [cp], outline: box(w), advance: w })),
    ],
    ascent: 900,
    descent: -300,
    fsType: 0,
  });

describe('which emoji call for Noto Emoji', () => {
  it('is those no face fetched for other text draws', () => {
    for (const cp of [0x1f600, 0x1f389, 0x1f9e1, 0x1fae0, 0x1f1f0, 0x1f3fd, 0x2705]) {
      expect(isEmojiGap(cp)).toBe(true);
    }
    // 👍 and 🀄 are Noto Sans Symbols 2's, ‼ Arimo's, ↩ Noto Sans Math's, ♥ a letter.
    for (const cp of [0x1f44d, 0x1f004, 0x203c, 0x21a9, 0x2665, 0x41]) {
      expect(isEmojiGap(cp)).toBe(false);
    }
  });

  // Every download answers with the one face the repo carries: the test is
  // about which faces are asked for.
  const asking = (asked: Array<string>): FetchLike => {
    const bytes = new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf'));
    return (url) => {
      asked.push(url.split('/').slice(-3).join('/'));
      return Promise.resolve({
        ok: true,
        arrayBuffer: () =>
          Promise.resolve(
            bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength),
          ),
      });
    };
  };
  const fetched = async (text: string): Promise<Array<string>> => {
    clearFontCache();
    const asked: Array<string> = [];
    await Ream.parse(buildXlsx([[text]])).convert('pdf', { fontFetch: asking(asked) });
    return asked.filter((f) => f.includes('noto-emoji'));
  };

  it('is fetched, its regular cut alone, for a document that holds one', async () => {
    expect(await fetched('party 🎉')).toEqual(['noto-emoji/400Regular/NotoEmoji_400Regular.ttf']);
  });

  it('is not fetched for a document without one', async () => {
    expect(await fetched('hello ❤ 👍')).toEqual([]);
  });
});

describe('a face tried after every other', () => {
  const ARIMO = FontRegistry.fromBytes({
    regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Arimo-Regular.ttf')),
  });
  const SYMBOLS2 = FontRegistry.fromBytes({ regular: face('Test Symbols Two', [[0x1f44d, 700]]) });
  const EMOJI = FontRegistry.fromBytes({
    regular: face('Test Emoji', [
      [0x1f44d, 900],
      [0x1f600, 1100],
    ]),
  });

  it('draws what no other face has, and a symbol face draws its own', () => {
    // Noto Emoji first in the map, as a document's order may put it.
    const registries = new Map<SubstituteKey, FontRegistry>([
      ['emoji', EMOJI],
      ['arimo', ARIMO],
      ['symbols2', SYMBOLS2],
    ]);
    const flow = Ream.parse(
      buildDocxFromBody(
        '<w:p><w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="20"/></w:rPr>' +
          '<w:t>a\u{1F600}b\u{1F44D}c</w:t></w:r></w:p>',
      ),
    ).flow;
    for (const profile of ['ream', 'word'] as const) {
      const line = layoutStyledDocument(flow.body, {
        registry: ARIMO,
        registriesByFamily: registries,
        ...flowRenderOptions(flow),
        layoutProfile: profile,
      }).pages[0]!.commands.find((c): c is TextLineItem => c.type === 'line')!;
      const of = (ch: string) =>
        line.line.tokens.find((t): t is TextToken => t.kind === 'text' && t.text === ch);
      const parsedOf = (reg: FontRegistry) => reg.resolveByStyle(false, false).parsed;
      expect(of('\u{1F600}')?.font.parsed).toBe(parsedOf(EMOJI));
      // Its own width, but an em under 'word', where Word draws it in Apple
      // Color Emoji: 12.0 pt at 12 pt (our probe emo2, 21.12).
      expect(of('\u{1F600}')?.widthPt).toBeCloseTo(profile === 'word' ? 10 : 11, 5);
      expect(of('\u{1F44D}')?.font.parsed).toBe(parsedOf(SYMBOLS2));
      // …and so is 👍, which a symbol face draws, under 'word'.
      expect(of('\u{1F44D}')?.widthPt).toBeCloseTo(profile === 'word' ? 10 : 7, 5);
    }
  });
});
