// Where no layer of a run's cascade names its eastAsia slot, Word draws the
// Han, Kana and Hangul its Latin face lacks by that face's class: after a roman
// face (Times New Roman, Georgia, Helvetica) Hangul in Batang, which has no
// bold, on Batang's line; after a sans face Han and Kana in MS Gothic and
// Hangul in Malgun Gothic; after a monospaced one MS Mincho and Malgun Gothic.
// A slot that names a face, or that points at the empty theme font of Word's
// own Office theme, falls to MS Mincho and Malgun Gothic as before, but for
// Times New Roman's Hangul, which is Batang's. Ream set every such line on
// Noto's 17.4 pt at 12 pt, where Word sets Batang's and MS Mincho's 15.6 and
// Malgun Gothic's 20.75 (Word for Mac's PDF of our probes hangul4 and
// eaunset1, 52 Latin faces, 16.12).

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

// The probe's defaults: a Latin face and no eastAsia slot anywhere.
const STYLES =
  '<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/>' +
  '<w:sz w:val="24"/><w:szCs w:val="24"/><w:lang w:val="en-US"/></w:rPr></w:rPrDefault>' +
  '<w:pPrDefault><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr></w:pPrDefault>' +
  '</w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>';

// Word's own Office theme, as far as these tests need it: its East Asian fonts
// are empty, the script fonts aside.
const THEME =
  '<?xml version="1.0"?>\n<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Office">' +
  '<a:themeElements><a:fontScheme name="Office">' +
  '<a:majorFont><a:latin typeface="Aptos Display"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont>' +
  '<a:minorFont><a:latin typeface="Aptos"/><a:ea typeface=""/><a:cs typeface=""/>' +
  '<a:font script="Hang" typeface="맑은 고딕"/><a:font script="Jpan" typeface="游ゴシック"/></a:minorFont>' +
  '</a:fontScheme></a:themeElements></a:theme>';

/** Three 12 pt paragraphs of eight syllables in `fonts`: the step between their baselines, and the width of each. */
const hangulLines = (fonts: string, bold: boolean): { step: number; width: number } => {
  const syllables = String.fromCodePoint(HANGUL).repeat(8);
  const p =
    `<w:p><w:r><w:rPr><w:rFonts ${fonts}/>${bold ? '<w:b/>' : ''}</w:rPr>` +
    `<w:t>${syllables}</w:t></w:r></w:p>`;
  const flow = Ream.parse(
    buildDocxFromBody(p + p + p, { stylesXml: STYLES, themeXml: THEME }),
  ).flow;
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

// Batang's line at 12 pt, 1.3 times its 879 + 145 of 1024, and Malgun Gothic's,
// 1.3 times its 2229 + 495 of 2048 (`eastAsianLine`).
const BATANG_LINE = 15.6;
const MALGUN_LINE = 20.75;

describe('the East Asian face Word falls back to', () => {
  it('follows the class of the Latin face where the eastAsia slot is unset', () => {
    for (const latin of ['Times New Roman', 'Georgia', 'Helvetica', 'Helvetica Neue', 'Monaco']) {
      expect(wordEastAsianFace(undefined, HANGUL, latin), latin).toBe('batang');
      expect(wordEastAsianFace(undefined, HAN, latin), latin).toBe('ms mincho');
    }
    for (const latin of ['Arial', 'Calibri', 'Lucida Grande', 'Futura', 'Segoe UI']) {
      expect(wordEastAsianFace(undefined, HANGUL, latin), latin).toBe('malgun gothic');
      expect(wordEastAsianFace(undefined, KANA, latin), latin).toBe('ms gothic');
    }
    for (const latin of ['Courier New', 'Menlo', 'Consolas', 'Courier']) {
      expect(wordEastAsianFace(undefined, HANGUL, latin), latin).toBe('malgun gothic');
      expect(wordEastAsianFace(undefined, HAN, latin), latin).toBe('ms mincho');
    }
    // No Latin face either: Times New Roman's.
    expect(wordEastAsianFace(undefined, HANGUL, undefined)).toBe('batang');
  });

  it('is MS Mincho and Malgun Gothic where the slot names a face or an empty theme font', () => {
    for (const named of ['', 'Georgia', 'Arial'])
      for (const latin of ['Times New Roman', 'Arial']) {
        expect(wordEastAsianFace(named, HANGUL, latin), `${named}/${latin}`).toBe('malgun gothic');
        expect(wordEastAsianFace(named, HAN, latin), `${named}/${latin}`).toBe('ms mincho');
      }
    // …but Batang for Times New Roman's Hangul.
    expect(wordEastAsianFace('Times New Roman', HANGUL, 'Arial')).toBe('batang');
  });

  it("widens a bold run's Hangul as Batang's own bold, not Malgun Gothic's", () => {
    expect(wordBoldWidening(undefined, HANGUL, 'Times New Roman')).toBe(40 / 2048);
    expect(wordBoldWidening(undefined, HANGUL, 'Arial')).toBe(0);
    expect(wordBoldWidening('', HANGUL, 'Times New Roman')).toBe(0);
  });
});

describe("Hangul with the eastAsia slot unset, under 'word'", () => {
  it("stands on Batang's line after a roman face, Malgun Gothic's after a sans one", () => {
    expect(
      hangulLines('w:ascii="Times New Roman" w:hAnsi="Times New Roman"', false).step,
    ).toBeCloseTo(BATANG_LINE, 1);
    expect(hangulLines('w:ascii="Arial" w:hAnsi="Arial"', false).step).toBeCloseTo(MALGUN_LINE, 1);
    // A slot that names a Latin face keeps Malgun Gothic's.
    expect(
      hangulLines('w:ascii="Georgia" w:hAnsi="Georgia" w:eastAsia="Georgia"', false).step,
    ).toBeCloseTo(MALGUN_LINE, 1);
  });

  it('is set one em a syllable, 40/2048 em wider in a bold after a roman face', () => {
    expect(hangulLines('w:ascii="Georgia" w:hAnsi="Georgia"', false).width).toBeCloseTo(96, 6);
    expect(hangulLines('w:ascii="Georgia" w:hAnsi="Georgia"', true).width).toBeCloseTo(
      96 + (8 * 12 * 40) / 2048,
      6,
    );
    expect(hangulLines('w:ascii="Arial" w:hAnsi="Arial"', true).width).toBeCloseTo(96, 6);
  });

  it("stands on Malgun Gothic's line where the slot points at an empty theme font", () => {
    // Word: Times New Roman's and Georgia's Hangul in Malgun Gothic, 18.90 and
    // 20.88 apart from the rows above (probe eaunset1, part C), where the
    // unset slot gives Batang's 15.6; no widening of a bold.
    const pointer = 'w:eastAsiaTheme="minorEastAsia"';
    for (const latin of ['Times New Roman', 'Georgia'])
      expect(
        hangulLines(`w:ascii="${latin}" w:hAnsi="${latin}" ${pointer}`, false).step,
        latin,
      ).toBeCloseTo(MALGUN_LINE, 1);
    expect(hangulLines(`w:ascii="Georgia" w:hAnsi="Georgia" ${pointer}`, true).width).toBeCloseTo(
      96,
      6,
    );
  });
});
