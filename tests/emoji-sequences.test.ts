/**
 * An emoji written as several characters — a flag's two regional indicators,
 * a skin tone after its emoji, a keycap, a family joined by U+200D, an emoji
 * asked for by U+FE0F — is one picture: drawn whole in one face, and as one
 * glyph where the face's own substitutions make it one. Word for Mac draws
 * each one of our probe emoseq1's as one glyph an em wide (21.12).
 */
import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import { buildXlsx } from './fixtures/build-xlsx';
import type { FetchLike, SubstituteKey } from '@/core/fonts';
import type { TextLineItem, TextToken } from '@/layout/page-doc';
import type { LayoutProfile } from '@/layout/styled-layout';
import { flowRenderOptions } from '@/core/converter/project';
import { Ream } from '@/core/converter/ream';
import { FontRegistry } from '@/core/font';
import { emojiSequences, emojiUnits, shapeEmoji } from '@/core/font/emoji-sequences';
import { createFontMeasure } from '@/core/font/measure';
import { buildTrueType } from '@/core/font/ttf-build';
import { clearFontCache } from '@/core/fonts';
import { layoutStyledDocument } from '@/layout/styled-layout';

const s = (...cps: Array<number>): string => String.fromCodePoint(...cps);
const [ZWJ, VS15, VS16, KEYCAP] = [0x200d, 0xfe0e, 0xfe0f, 0x20e3];
const [THUMB, TONE, MAN, WOMAN, GIRL, BOY, HEART] = [
  0x1f44d, 0x1f3fd, 0x1f468, 0x1f469, 0x1f467, 0x1f466, 0x2764,
];
const [RI_K, RI_Z, RI_A] = [0x1f1f0, 0x1f1ff, 0x1f1e6];

const TONED = s(THUMB, TONE);
const FLAG = s(RI_K, RI_Z);
const KEYCAP_1 = s(0x31, VS16, KEYCAP);
const FAMILY = s(MAN, ZWJ, WOMAN, ZWJ, GIRL, ZWJ, BOY);

describe('the emoji sequences of a text', () => {
  const units = (text: string) => emojiUnits(text).filter((u) => [...u].length > 1);

  it('are a flag, a skin tone, a keycap, a family, a subdivision flag and an emoji with U+FE0F', () => {
    const england = s(0x1f3f4, 0xe0067, 0xe0062, 0xe0065, 0xe006e, 0xe0067, 0xe007f);
    const text = `a${FLAG}b${TONED}c${KEYCAP_1}d${FAMILY}e${england}f${s(HEART, VS16)}g`;
    expect(units(text)).toEqual([FLAG, TONED, KEYCAP_1, FAMILY, england, s(HEART, VS16)]);
    expect(emojiUnits(text).join('')).toBe(text);
  });

  it('pair regional indicators from the first of a row, and leave the odd one alone', () => {
    expect(units(s(RI_K, RI_Z, RI_A))).toEqual([FLAG]);
    expect(emojiSequences(s(RI_A))).toEqual([]);
  });

  it('are not a keycap without U+FE0F, a lone tone, nor a joiner between letters', () => {
    expect(emojiSequences(s(0x31, KEYCAP))).toEqual([]);
    expect(emojiSequences(s(TONE))).toEqual([]);
    // क्‍ष and a beh before ZWJ: the joiner shapes letters, not emoji.
    expect(emojiSequences(s(0x0915, 0x094d, ZWJ, 0x0937))).toEqual([]);
    expect(emojiSequences(s(0x0628, ZWJ))).toEqual([]);
    // …nor a tone after an emoji no tone modifies.
    expect(emojiSequences(s(HEART, TONE))).toEqual([]);
  });

  it('keep a joined emoji whole only where an emoji follows the joiner', () => {
    expect(units(s(THUMB, ZWJ, THUMB, ZWJ, 0x41))).toEqual([s(THUMB, ZWJ, THUMB)]);
  });
});

/** A box `w` thousandths of an em wide. */
const box = (w: number) => [
  { op: 'move' as const, x: 0.05, y: 0 },
  { op: 'line' as const, x: w / 1000 - 0.05, y: 0 },
  { op: 'line' as const, x: w / 1000 - 0.05, y: 0.7 },
  { op: 'close' as const },
];
const face = (
  name: string,
  glyphs: ReadonlyArray<[number, number]>,
  ligatures: ReadonlyArray<[ReadonlyArray<number>, number]> = [],
): Uint8Array =>
  buildTrueType({
    family: name,
    bold: false,
    italic: false,
    postScriptName: name.replace(/ /g, ''),
    glyphs: [
      { codePoints: [0x20], outline: [], advance: 250 },
      ...glyphs.map(([cp, w]) => ({ codePoints: [cp], outline: box(w), advance: w })),
    ],
    ligatures: ligatures.map(([codePoints, w]) => ({ codePoints, outline: box(w), advance: w })),
    ascent: 900,
    descent: -300,
    fsType: 0,
  });

const ARIMO = FontRegistry.fromBytes({
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Arimo-Regular.ttf')),
});
// 👍 is a symbol face's, as Noto Sans Symbols 2 has it, and so is ❤.
const SYMBOLS2 = FontRegistry.fromBytes({
  regular: face('Test Symbols Two', [
    [THUMB, 700],
    [HEART, 800],
  ]),
});
// The emoji face draws every part, and makes the sequences one glyph each.
// Seven parts make the family: more than a text face's ligature ever joins.
const EMOJI_BYTES = face(
  'Test Emoji',
  [
    [THUMB, 1270],
    [TONE, 1270],
    [RI_K, 1270],
    [RI_Z, 1270],
    [RI_A, 1270],
    [0x31, 1270],
    [KEYCAP, 1270],
    [HEART, 1270],
    [MAN, 1270],
    [WOMAN, 1270],
    [GIRL, 1270],
    [BOY, 1270],
    [ZWJ, 0],
    [VS16, 0],
  ],
  [
    [[THUMB, TONE], 1271],
    [[RI_K, RI_Z], 1272],
    [[0x31, KEYCAP], 1273],
    [[MAN, ZWJ, WOMAN, ZWJ, GIRL, ZWJ, BOY], 1274],
  ],
);
const EMOJI = FontRegistry.fromBytes({ regular: EMOJI_BYTES });
const emojiParsed = EMOJI.resolveByStyle(false, false).parsed;

const registries = (): Map<SubstituteKey, FontRegistry> =>
  new Map<SubstituteKey, FontRegistry>([
    ['arimo', ARIMO],
    ['symbols2', SYMBOLS2],
    ['emoji', EMOJI],
  ]);

/** The text tokens of a one-line paragraph of Arial at 10 pt, laid out under a profile. */
const tokens = (text: string, profile: LayoutProfile, pPr = ''): Array<TextToken> => {
  const flow = Ream.parse(
    buildDocxFromBody(
      `<w:p>${pPr}<w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:cs="Arial"/>` +
        `<w:sz w:val="20"/></w:rPr><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`,
    ),
  ).flow;
  const line = layoutStyledDocument(flow.body, {
    registry: ARIMO,
    registriesByFamily: registries(),
    ...flowRenderOptions(flow),
    layoutProfile: profile,
  }).pages[0]!.commands.find((c): c is TextLineItem => c.type === 'line')!;
  return line.line.tokens.filter((t): t is TextToken => t.kind === 'text');
};

describe('an emoji sequence on the page', () => {
  it('is one token in the emoji face, one glyph wide, where the face makes it one', () => {
    for (const seq of [TONED, FLAG, KEYCAP_1, FAMILY]) {
      const all = tokens(`a${seq}b`, 'ream');
      const tok = all.find((t) => t.text === seq);
      expect(tok?.font.parsed, seq).toBe(emojiParsed);
      expect(tok!.font.measure.glyphRun(seq).gids).toHaveLength(1);
      // 1.27 em at 10 pt, the ligature's own advance.
      expect(tok!.widthPt).toBeCloseTo(12.7, 1);
      // The letters beside it stay the run's own.
      expect(all.map((t) => t.text).join('')).toBe(`a${seq}b`);
    }
  });

  it('is never cut between faces: the thumb goes with its tone, not to the symbol face', () => {
    const all = tokens(`${s(THUMB)} ${TONED}`, 'ream');
    expect(all.find((t) => t.text === s(THUMB))?.font.parsed).toBe(
      SYMBOLS2.resolveByStyle(false, false).parsed,
    );
    expect(all.find((t) => t.text === TONED)?.font.parsed).toBe(emojiParsed);
  });

  it("leaves a digit beside a keycap in the run's face", () => {
    const all = tokens(`1 ${KEYCAP_1}`, 'ream');
    expect(all.find((t) => t.text === '1')?.font.parsed).toBe(
      ARIMO.resolveByStyle(false, false).parsed,
    );
    expect(all.find((t) => t.text === KEYCAP_1)?.font.parsed).toBe(emojiParsed);
  });

  it('is drawn in the emoji face for U+FE0F, and in the face of the symbol alone for U+FE0E', () => {
    const symbols = SYMBOLS2.resolveByStyle(false, false).parsed;
    expect(tokens(s(HEART, VS16), 'ream')[0]?.font.parsed).toBe(emojiParsed);
    const text = tokens(s(HEART, VS15), 'ream');
    expect(text).toHaveLength(1);
    expect(text[0]?.font.parsed).toBe(symbols);
  });

  it('is drawn part by part in one face where no face makes it one', () => {
    // 👍‍👍: two thumbs, as Word draws them, both the symbol face's.
    const all = tokens(s(THUMB, ZWJ, THUMB), 'ream');
    expect(all).toHaveLength(1);
    expect(all[0]?.font.parsed).toBe(SYMBOLS2.resolveByStyle(false, false).parsed);
  });

  it("is an em wide under 'word', as Word draws it in Apple Color Emoji", () => {
    for (const seq of [TONED, FLAG, KEYCAP_1, FAMILY]) {
      const tok = tokens(`a${seq}b`, 'word').find((t) => t.text === seq);
      expect(tok?.font.parsed, seq).toBe(emojiParsed);
      expect(tok!.widthPt).toBeCloseTo(10, 5);
    }
  });

  it("leaves a lone regional indicator an em wide under 'word', and a lone tone its own", () => {
    const all = tokens(`${s(RI_A)} ${s(TONE)}`, 'word');
    expect(all.find((t) => t.text === s(RI_A))?.widthPt).toBeCloseTo(10, 5);
    // Word draws a skin tone alone as no emoji at all (emoseq1, 21.12).
    expect(all.find((t) => t.text === s(TONE))?.widthPt).toBeCloseTo(12.7, 5);
  });

  it('is one glyph in a right-to-left paragraph too', () => {
    const he = s(0x05d0, 0x05d1);
    const all = tokens(`${he} ${TONED} ${he}`, 'ream', '<w:pPr><w:bidi/></w:pPr>');
    const tok = all.find((t) => t.text === TONED);
    expect(tok?.font.parsed).toBe(emojiParsed);
    expect(tok!.font.measure.glyphRunRtl(TONED).gids).toHaveLength(1);
  });
});

describe('the shaping of an emoji sequence', () => {
  it('leaves a variation selector out, so that the keycap meets its ligature', () => {
    const run = shapeEmoji(emojiParsed, KEYCAP_1)!;
    expect(run.gids).toHaveLength(1);
    expect(run.gids[0]).toBe(
      emojiParsed.ligatures.get(
        [0x31, KEYCAP].map((cp) => emojiParsed.glyphForCodepoint(cp)).join(','),
      ),
    );
  });

  it('keeps each sequence one cluster, and says which characters its glyph stands for', () => {
    const run = shapeEmoji(emojiParsed, `${FLAG}${s(RI_A)}`)!;
    expect(run.clusters).toEqual([0, 2]);
    expect(run.sources).toEqual([[0, 1], [2]]);
  });

  it('is read back as written', () => {
    const measure = createFontMeasure(emojiParsed);
    // Shown as one glyph and bracketed as one cluster: its text comes from
    // what was written.
    expect(measure.clustered(FAMILY)).toBe(true);
    expect(measure.glyphRun(FAMILY).gids).toHaveLength(1);
  });
});

describe('which documents call for Noto Emoji', () => {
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
  const fetched = async (text: string): Promise<boolean> => {
    clearFontCache();
    const asked: Array<string> = [];
    await Ream.parse(buildXlsx([[text]])).convert('pdf', { fontFetch: asking(asked) });
    return asked.some((f) => f.includes('noto-emoji'));
  };

  it('is one that holds a sequence, a keycap or ❤️ among them', async () => {
    expect(await fetched(`key ${KEYCAP_1}`)).toBe(true);
    expect(await fetched(`love ${s(HEART, VS16)}`)).toBe(true);
  });

  it('is not one whose symbol asks to be text', async () => {
    expect(await fetched(`love ${s(HEART, VS15)}`)).toBe(false);
  });
});
