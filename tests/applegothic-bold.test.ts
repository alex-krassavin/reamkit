// AppleGothic, the system's, has Hangul, Han and Kana of its own, and Word for
// Mac draws them in it, making its bold itself: 1000 units per em, so each
// glyph 20 units (41/2048 em) wider. Its family is named only in the Mac
// platform's records, which kept it out of the faces Word draws Hangul and
// Han in: a bold AppleGothic run's Hangul fell to Malgun Gothic's own bold,
// no wider, and stood on Malgun Gothic's line, where Word sets AppleGothic's
// 1.3 × (891 + 325) / 1000 em, 18.96 pt at 12 pt. STSong's Han and Kana were
// left out the same way. Word for Mac's PDF of our probes hangul3 and agothic1
// (16.12): AppleGothic 2048 and 2089 of 2048, plain and bold; STSong's Han
// 2048 and 2089.

import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import type { SubstituteKey } from '@/core/fonts';
import type { TextLineItem, TextToken } from '@/layout/page-doc';
import { Ream } from '@/core/converter/ream';
import { flowRenderOptions } from '@/core/converter/project';
import { FontRegistry } from '@/core/font';
import { buildTrueType } from '@/core/font/ttf-build';
import { wordBoldWidening } from '@/core/fonts/word-bold';
import { layoutStyledDocument } from '@/layout/styled-layout';

const HANGUL = 0xd55c;
const HAN = 0x6f22;
const KANA = 0x304b;

const square = [
  { op: 'move' as const, x: 50, y: 0 },
  { op: 'line' as const, x: 850, y: 0 },
  { op: 'line' as const, x: 850, y: 800 },
  { op: 'close' as const },
];
/** Noto Sans KR as far as these tests need it: a syllable, 920 units of 1000. */
const KR = buildTrueType({
  family: 'Test KR',
  bold: false,
  italic: false,
  postScriptName: 'TestKR',
  glyphs: [
    { codePoints: [0x20], outline: [], advance: 224 },
    { codePoints: [HANGUL], outline: square, advance: 920 },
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

const STYLES =
  '<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/>' +
  '<w:sz w:val="24"/><w:szCs w:val="24"/><w:lang w:val="en-US"/></w:rPr></w:rPrDefault>' +
  '<w:pPrDefault><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr></w:pPrDefault>' +
  '</w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>';

/** Three 12 pt paragraphs of eight syllables in AppleGothic: the step between their baselines, and the width of each. */
const appleGothic = (bold: boolean): { step: number; width: number } => {
  const p =
    '<w:p><w:r><w:rPr><w:rFonts w:ascii="AppleGothic" w:hAnsi="AppleGothic" w:eastAsia="AppleGothic"/>' +
    `${bold ? '<w:b/>' : ''}</w:rPr><w:t>${String.fromCodePoint(HANGUL).repeat(8)}</w:t></w:r></w:p>`;
  const flow = Ream.parse(buildDocxFromBody(p + p + p, { stylesXml: STYLES })).flow;
  const lines = layoutStyledDocument(flow.body, {
    registry: registries.get('arimo')!,
    registriesByFamily: registries,
    ...flowRenderOptions(flow),
    layoutProfile: 'word',
  }).pages[0]!.commands.filter((c): c is TextLineItem => c.type === 'line');
  const width = lines[0]!.line.tokens
    .filter((t): t is TextToken => t.kind === 'text')
    .reduce((w, t) => w + t.widthPt, 0);
  return { step: lines[1]!.baselineY - lines[0]!.baselineY, width };
};

describe("Word's own bold of AppleGothic and STSong", () => {
  it('widens their Hangul, Han and Kana by a fiftieth of their em', () => {
    for (const cp of [HANGUL, HAN, KANA]) expect(wordBoldWidening('AppleGothic', cp)).toBe(0.02);
    for (const cp of [HAN, KANA]) expect(wordBoldWidening('STSong', cp)).toBe(0.02);
  });
});

describe("AppleGothic's Hangul under 'word'", () => {
  it("stands on AppleGothic's line", () => {
    expect(appleGothic(false).step).toBeCloseTo((12 * (891 + 182 + 325 + 182)) / 1000, 6);
  });

  it('is one em a syllable, a fiftieth of an em wider in bold', () => {
    expect(appleGothic(false).width).toBeCloseTo(96, 6);
    expect(appleGothic(true).width).toBeCloseTo(96 + 8 * 12 * 0.02, 6);
  });
});
