// Noto Sans KR, which stands in for every face of Hangul, sets a syllable at
// 0.92 em. Word sets it at one em in Malgun Gothic, the face it draws Hangul
// in for a run whose face has none, and in Batang, Gulim, Dotum, Gungsuh and
// Arial Unicode MS; a line of Korean set under 'word' ran 8 % short of Word's.

import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import type { SubstituteKey } from '@/core/fonts';
import type { TextLineItem, TextToken } from '@/layout/page-doc';
import type { LayoutProfile } from '@/layout/styled-layout';
import { Ream } from '@/core/converter/ream';
import { flowRenderOptions } from '@/core/converter/project';
import { FontRegistry } from '@/core/font';
import { buildTrueType } from '@/core/font/ttf-build';
import { wordHangulWidth } from '@/core/fonts/word-bold';
import { layoutStyledDocument } from '@/layout/styled-layout';

const GA = String.fromCodePoint(0xac00); // 가, a syllable
const KIYEOK = String.fromCodePoint(0x3131); // ㄱ, a compatibility jamo
const HALF = String.fromCodePoint(0xffa1); // ﾡ, a halfwidth jamo

const square = [
  { op: 'move' as const, x: 50, y: 0 },
  { op: 'line' as const, x: 850, y: 0 },
  { op: 'line' as const, x: 850, y: 800 },
  { op: 'close' as const },
];
/** Noto Sans KR as far as these tests need it: each of the three at 920 units of 1000. */
const KR = buildTrueType({
  family: 'Test KR',
  bold: false,
  italic: false,
  postScriptName: 'TestKR',
  glyphs: [
    { codePoints: [0x20], outline: [], advance: 224 },
    { codePoints: [0xac00], outline: square, advance: 920 },
    { codePoints: [0x3131], outline: square, advance: 920 },
    { codePoints: [0xffa1], outline: square, advance: 920 },
  ],
  ascent: 1160,
  descent: -288,
  fsType: 0,
});

const registries = new Map<SubstituteKey, FontRegistry>([
  [
    'arimo',
    FontRegistry.fromBytes({
      regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Arimo-Regular.ttf')),
    }),
  ],
  ['kr', FontRegistry.fromBytes({ regular: KR })],
]);

/** Syllables, compatibility jamo and halfwidth jamo. */
const isHangul = (cp: number): boolean =>
  (cp >= 0xac00 && cp <= 0xd7a3) ||
  (cp >= 0x3131 && cp <= 0x318e) ||
  (cp >= 0xffa0 && cp <= 0xffdc);

/** The Hangul tokens of one 12 pt paragraph in `face`, every slot of it. */
const hangul = (
  text: string,
  face: string,
  bold = false,
  profile?: LayoutProfile,
): Array<TextToken> => {
  const body =
    `<w:p><w:r><w:rPr><w:rFonts w:ascii="${face}" w:hAnsi="${face}" w:eastAsia="${face}"/>` +
    `${bold ? '<w:b/>' : ''}<w:sz w:val="24"/></w:rPr><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
  const flow = Ream.parse(buildDocxFromBody(body)).flow;
  return layoutStyledDocument(flow.body, {
    registry: registries.get('arimo')!,
    registriesByFamily: registries,
    ...flowRenderOptions(flow),
    ...(profile ? { layoutProfile: profile } : {}),
  })
    .pages.flatMap((page) => page.commands.filter((c): c is TextLineItem => c.type === 'line'))
    .flatMap((l) => l.line.tokens.filter((t): t is TextToken => t.kind === 'text'))
    .filter((t) => [...t.text].some((c) => isHangul(c.codePointAt(0)!)));
};
const width = (tokens: ReadonlyArray<TextToken>): number =>
  tokens.reduce((w, t) => w + t.widthPt, 0);

describe("Hangul under 'word'", () => {
  it('is as wide as in the face Word draws it in', () => {
    expect(wordHangulWidth('Arial', 0xac00)).toBe(1);
    expect(wordHangulWidth('Batang', 0x3131)).toBe(1);
    expect(wordHangulWidth('Apple SD Gothic Neo', 0xac00)).toBe(0.865);
    expect(wordHangulWidth('AppleMyungjo', 0xac00)).toBeCloseTo(1024 / 1025, 9);
    expect(wordHangulWidth('Malgun Gothic', 0xffa1)).toBe(0.5);
    expect(wordHangulWidth('Arial', 0x61)).toBeUndefined();
  });

  it("sets a syllable and a jamo at Malgun Gothic's em in a face without Hangul", () => {
    // Word for Mac: 12.000 pt a syllable in an Arial run, in Malgun Gothic.
    expect(width(hangul(`${GA}${GA}${KIYEOK}`, 'Arial', false, 'word'))).toBeCloseTo(36, 6);
    expect(width(hangul(`${GA}${GA}`, 'Gulim', false, 'word'))).toBeCloseTo(24, 6);
    // Apple SD Gothic Neo's are its own 865/1000.
    expect(width(hangul(GA, 'Apple SD Gothic Neo', false, 'word'))).toBeCloseTo(12 * 0.865, 6);
  });

  it('sets a halfwidth jamo at half an em, a token apart from the syllable beside it', () => {
    const tokens = hangul(`${GA}${HALF}`, 'Arial', false, 'word');
    expect(tokens.map((t) => t.text)).toEqual([GA, HALF]);
    expect(tokens.map((t) => +t.widthPt.toFixed(6))).toEqual([12, 6]);
  });

  it("widens Word's own bold of a face from that em", () => {
    // Gulim has no bold: Word sets 가 40/2048 em wider, 12.234 pt.
    expect(width(hangul(GA, 'Gulim', true, 'word'))).toBeCloseTo(12 + (12 * 40) / 2048, 6);
    // Malgun Gothic has one, as wide as its regular.
    expect(width(hangul(GA, 'Arial', true, 'word'))).toBeCloseTo(12, 6);
  });

  it("leaves the default profile at the stand-in's own width", () => {
    expect(width(hangul(`${GA}${GA}`, 'Arial'))).toBeCloseTo(24 * 0.92, 6);
  });
});
