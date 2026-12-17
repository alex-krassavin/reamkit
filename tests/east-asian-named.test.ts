// Where a run's eastAsia slot NAMES a face without Hangul, Word for Mac draws
// it in Malgun Gothic, but in Batang after Times New Roman and after the
// proportional Mincho, Song and Ming faces (MS PMincho, SimSun, PMingLiU, Yu
// Mincho, STSong), and in Malgun Gothic Semilight after the light Gothics.
// Their monospaced siblings (MS Mincho, NSimSun, MingLiU, KaiTi) go to Malgun
// Gothic, and so do Georgia and Cambria: no class of the face says it, so the
// names are a measured list (Word for Mac's PDF of our probe named1, 614
// names, 16.12). Ream sent all but Times New Roman to Malgun Gothic, on its
// 20.75 pt line at 12 pt where Word sets Batang's 15.6.

import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import type { SubstituteKey } from '@/core/fonts';
import type { TextLineItem, TextToken } from '@/layout/page-doc';
import { Ream } from '@/core/converter/ream';
import { flowRenderOptions } from '@/core/converter/project';
import { FontRegistry } from '@/core/font';
import { buildTrueType } from '@/core/font/ttf-build';
import { wordBoldWidening, wordEastAsianFace } from '@/core/fonts/word-bold';
import { layoutStyledDocument } from '@/layout/styled-layout';

const HANGUL = 0xd55c;
const HAN = 0x6f22;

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

/** Three 12 pt paragraphs of eight syllables in a run that names `face` in every slot: the step between their baselines, and the width of each. */
const hangulIn = (face: string, bold: boolean): { step: number; width: number } => {
  const p =
    `<w:p><w:r><w:rPr><w:rFonts w:ascii="${face}" w:hAnsi="${face}" w:eastAsia="${face}"/>` +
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

describe('the Hangul of a named eastAsia face that has none', () => {
  it('is Batang, Malgun Gothic Semilight or Malgun Gothic, by the name', () => {
    for (const face of ['SimSun', 'MS PMincho', 'PMingLiU', 'Yu Mincho', 'STSong', '宋体'])
      expect(wordEastAsianFace(face, HANGUL, 'Arial'), face).toBe('batang');
    for (const face of ['Hiragino Sans W3', 'Yu Gothic Light'])
      expect(wordEastAsianFace(face, HANGUL, 'Arial'), face).toBe('malgun gothic semilight');
    for (const face of ['MS Mincho', 'NSimSun', 'MingLiU', 'KaiTi', 'Georgia', 'Hiragino Sans W6'])
      expect(wordEastAsianFace(face, HANGUL, 'Times New Roman'), face).toBe('malgun gothic');
  });

  it('leaves Han to MS Mincho, but after Noto Sans Yi to MS Gothic', () => {
    expect(wordEastAsianFace('Georgia', HAN, 'Georgia')).toBe('ms mincho');
    expect(wordEastAsianFace('Noto Sans Yi', HAN, 'Arial')).toBe('ms gothic');
  });

  it("stands on Batang's line after SimSun, and is widened as Batang's own bold", () => {
    expect(hangulIn('STSong', false).step).toBeCloseTo(15.6, 1);
    expect(hangulIn('MS Mincho', false).step).toBeCloseTo(20.75, 1);
    expect(wordBoldWidening('SimSun', HANGUL)).toBe(40 / 1024 / 2);
    expect(hangulIn('STSong', true).width).toBeCloseTo(96 + (8 * 12 * 40) / 2048, 6);
  });
});
