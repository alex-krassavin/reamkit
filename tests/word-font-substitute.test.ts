// §17.8.3 — a font Word for Mac does not have is set in a face the document's
// font table picks. Measured in Word for Mac 16 on our own probes, by where ten
// letters at 20 pt put the word after them: no entry → Cambria; an East Asian
// character set → a face of its script, by the family and the alternative;
// names Word reads as its own (Tms Rmn, Liberation Sans, Arial Bold,
// Verdana-Bold) → that face; an entry's w:altName → that face, when Word has
// it; a Hebrew, Arabic, Thai or Vietnamese set → a face of its script; else
// w:family roman → Cambria and every other family (swiss, modern, script,
// decorative, auto, none) → Calibri; w:panose1 and w:pitch change nothing.
//
// Under layoutProfile 'word' Ream set every such name in its sans default, so a
// document whose roman face neither Ream nor Word had came out in Arimo where
// Word sets it in Cambria, a narrower face of other widths and other breaks;
// and a name Ream had its own stand-in for (Liberation Mono → Cousine) kept it
// where Word, which has no such font, sets it by the same rule.

import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import type { FamilyKey, SubstituteKey } from '@/core/fonts';
import type { FontAnswer, FontProvider } from '@/core/fonts/provider';
import type { FlowDoc } from '@/core/ir/flow';
import type { TextLineItem, TextToken } from '@/layout/page-doc';
import type { LayoutProfile } from '@/layout/styled-layout';
import type { WordFontEntry } from '@/core/fonts/word-substitute';
import { convertDocxToPdfSync } from '@/core/converter';
import { Ream } from '@/core/converter/ream';
import { flowAsTypeset, flowRenderOptions } from '@/core/converter/project';
import { FontRegistry } from '@/core/font';
import { NO_FONT, remoteFontProvider } from '@/core/fonts/provider';
import { namesWithOwnFaces } from '@/core/fonts/chain-faces';
import { familiesInFlow } from '@/core/fonts/families';
import {
  wordBoxFace,
  wordHasFont,
  wordSubstituteFont,
  wordSymbolChar,
} from '@/core/fonts/word-substitute';
import {
  wordBoldUnwidened,
  wordBoldWidening,
  wordHasNoBold,
  wordOwnBoldWidening,
} from '@/core/fonts/word-bold';
import { detectDocxFamilyKeys } from '@/word/docx-to-pdf';
import { layoutStyledDocument } from '@/layout/styled-layout';
import { createFontMeasure } from '@/core/font/measure';
import { parseTtf } from '@/core/font/ttf-parser';

const font = (name: string): Uint8Array =>
  new Uint8Array(readFileSync(`tests/fixtures/fonts/${name}.ttf`));

describe('wordSubstituteFont', () => {
  const entry = (family?: string, altName?: string, charset?: string): WordFontEntry => ({
    ...(family === undefined ? {} : { family }),
    ...(altName === undefined ? {} : { altName }),
    ...(charset === undefined ? {} : { charset }),
  });
  const pick = (name: string, e?: WordFontEntry, own = false): string | undefined =>
    wordSubstituteFont(name, new Map(e === undefined ? [] : [[name.toLowerCase(), e]]), () => own);

  it.each<[string, WordFontEntry | undefined, string]>([
    ['no entry', undefined, 'Cambria'],
    ['swiss', entry('swiss'), 'Calibri'],
    ['roman', entry('roman'), 'Cambria'],
    ['modern', entry('modern'), 'Calibri'],
    ['script', entry('script'), 'Calibri'],
    ['decorative', entry('decorative'), 'Calibri'],
    ['auto', entry('auto'), 'Calibri'],
    ['an entry with no family', entry(), 'Calibri'],
  ])('sets a font Word lacks with %s by its family', (_what, e, face) => {
    expect(pick('Kelvane', e)).toBe(face);
  });

  it('takes the alternative name when Word has a font of it, and passes over any other', () => {
    expect(pick('Kelvane', entry('swiss', 'Georgia'))).toBe('Georgia');
    expect(pick('Kelvane', entry('roman', 'Arial'))).toBe('Arial');
    expect(pick('Kelvane', entry('roman', 'Nowhere'))).toBe('Cambria');
    expect(pick('Kelvane', entry('swiss', ''))).toBe('Calibri');
    // A list is no alternative to Word, nor a name it only reads as its own.
    expect(pick('Kelvane', entry('swiss', 'Georgia,Arial'))).toBe('Calibri');
    expect(pick('Kelvane', entry('swiss', 'Tms Rmn'))).toBe('Calibri');
  });

  it('reads the names Word takes for its own fonts first, whatever a Latin entry says', () => {
    expect(pick('Tms Rmn', entry('swiss', 'Georgia'))).toBe('Times New Roman');
    expect(pick('Thorndale')).toBe('Times New Roman');
    expect(pick('Helv', entry('roman'))).toBe('Arial');
    expect(pick('Segoe')).toBe('Segoe UI');
    expect(pick('System')).toBe('Calibri');
    // LibreOffice's fonts, by their openings.
    expect(pick('Liberation Sans', entry('swiss', 'Arial', '01'))).toBe('Arial');
    expect(pick('Liberation Serif', entry('roman', undefined, 'EE'))).toBe('Times New Roman');
    expect(pick('Liberation Sans Narrow')).toBe('Arial');
    expect(pick('DejaVu Sans Mono', entry('roman', 'Times New Roman'))).toBe('Verdana');
    expect(pick('Myriad Pro', entry('swiss', 'Arial'))).toBe('Segoe UI');
    expect(pick('Adobe Garamond Pro Bold', entry('roman', 'Adobe Garamond Pro Bold'))).toBe(
      'Garamond',
    );
  });

  it("reads a face's name and the openings of its own families as the family's upright face", () => {
    expect(pick('Arial Bold', entry('roman'))).toBe('Arial');
    expect(pick('Times New Roman Bold')).toBe('Times New Roman');
    expect(pick('Calibri Bold')).toBe('Calibri');
    expect(pick('Calibri Light Italic')).toBe('Calibri Light');
    expect(pick('Open Sans Italic')).toBe('Open Sans');
    expect(pick('Verdana-Bold')).toBe('Verdana');
    expect(pick('Calibri-Light')).toBe('Calibri');
    expect(pick('Arial CYR', entry('swiss', undefined, 'CC'))).toBe('Arial');
    expect(pick('Arial;Arial', entry('roman', 'Times New Roman'))).toBe('Arial');
    expect(pick('TimesNewRomanPSMT')).toBe('Times New Roman');
    // Word reads Courier itself as Courier New.
    expect(pick('Courier-Bold')).toBe('Courier New');
    expect(pick('HelveticaNeueLT Std Lt', entry('swiss', 'Arial'))).toBe('Arial');
    // Neither a localized face word nor a PostScript name of Office's own.
    expect(pick('Calibri Fett')).toBe('Cambria');
    expect(pick('CenturySchoolbook-Bold', entry('roman'))).toBe('Cambria');
    expect(pick('GillSans', entry('auto'))).toBe('Calibri');
  });

  it('sets the fonts Ream has a face for and Word lacks as any font Word lacks', () => {
    expect(pick('Liberation Mono')).toBe('Cambria');
    expect(pick('Liberation Mono', entry('roman', 'Courier New', '01'))).toBe('Courier New');
    expect(pick('Carlito', entry('swiss'))).toBe('Calibri');
    expect(pick('Caladea', entry('swiss'))).toBe('Calibri');
    expect(pick('Arimo')).toBe('Cambria');
    expect(pick('DejaVu Serif', entry('roman'))).toBe('Cambria');
    expect(pick('Linux Libertine G', entry('auto', 'Times New Roman', '01'))).toBe(
      'Times New Roman',
    );
    expect(pick('OpenSymbol', entry('auto', 'Arial Unicode MS', '01'))).toBe('Arial Unicode MS');
    expect(pick('Frutiger 45 Light', entry('swiss'))).toBe('Calibri');
    expect(pick('Univers 45 Light', entry('auto', 'Courier New'))).toBe('Courier New');
  });

  it.each<[string, WordFontEntry, string | undefined]>([
    ['Shift-JIS', entry('roman', undefined, '80'), 'Yu Gothic'],
    ['Shift-JIS swiss', entry('swiss', undefined, '80'), 'Yu Gothic'],
    ['Hangul roman', entry('roman', undefined, '81'), 'Batang'],
    ['Hangul swiss', entry('swiss', undefined, '81'), 'Malgun Gothic'],
    ['GB2312 roman', entry('roman', undefined, '86'), 'SimSun'],
    ['GB2312 swiss', entry('swiss', undefined, '86'), 'Microsoft YaHei'],
    ['Big5 roman', entry('roman', undefined, '88'), 'PMingLiU'],
    ['Big5 auto', entry('auto', undefined, '88'), 'Microsoft JhengHei'],
    ['Shift-JIS with a serif alternative', entry('roman', 'Georgia', '80'), 'Hiragino Mincho ProN'],
    ['Hangul with a sans alternative', entry('swiss', 'Verdana', '81'), 'Dotum'],
    ['Big5 with a sans alternative', entry('swiss', 'Calibri', '88'), 'Microsoft JhengHei'],
    [
      'Shift-JIS with an East Asian alternative',
      entry('auto', 'Arial Unicode MS', '80'),
      'Arial Unicode MS',
    ],
    ['GB2312 with a sans alternative', entry('swiss', 'Verdana', '86'), 'Microsoft YaHei Light'],
    ['Shift-JIS with a monospaced alternative', entry('modern', 'Courier New', '80'), 'MS Mincho'],
    ['Vietnamese', entry('roman', undefined, 'A3'), 'Arial'],
    ['Hebrew roman', entry('roman', undefined, 'B1'), 'Times New Roman'],
    ['Hebrew modern', entry('modern', undefined, 'B1'), 'Tahoma'],
    ['Hebrew swiss', entry('swiss', undefined, 'B1'), 'Arial'],
    ['Arabic roman', entry('roman', undefined, 'B2'), 'Sakkal Majalla'],
    ['Arabic auto', entry('auto', undefined, 'B2'), 'Arial'],
    ['Thai roman', entry('roman', undefined, 'DE'), 'Angsana New'],
    ['Thai swiss', entry('swiss', undefined, 'DE'), 'Browallia New'],
    ['Hebrew with an alternative', entry('roman', 'Verdana', 'B1'), 'Verdana'],
    ['Johab', entry('roman', undefined, '82'), 'Cambria'],
    ['Cyrillic', entry('swiss', undefined, 'CC'), 'Calibri'],
    ['Mac', entry('roman', undefined, '4D'), 'Cambria'],
    ['symbol', entry('auto', 'Arial Unicode MS', '02'), undefined],
    ['symbol with a symbol alternative', entry('roman', 'Wingdings', '02'), 'Wingdings'],
    ['symbol with Symbol for its alternative', entry('swiss', 'Symbol', '02'), 'Symbol'],
  ])('sets a font Word lacks by its %s entry in a face of its script', (_what, e, face) => {
    expect(pick('Kelvane', e)).toBe(face);
  });

  it('pairs an East Asian entry with a Latin alternative by its family alone', () => {
    // Measured in Word for Mac: the alternative's kind and the pitch play no part.
    const paired = {
      '80': [
        'Hiragino Mincho ProN',
        'Yu Gothic',
        'MS Mincho',
        'MS Mincho',
        'MS Mincho',
        'Heiti TC Light',
      ],
      '81': ['Batang', 'Dotum', 'BatangChe', 'Batang', 'Batang', 'AppleGothic'],
      '86': ['SimSun', 'Microsoft YaHei Light', 'SimHei', 'Brush Script MT', 'SimSun', 'SimSun'],
      '88': [
        'PMingLiU',
        'Microsoft JhengHei',
        'MingLiU',
        'PMingLiU',
        'PMingLiU',
        'Songti TC Light',
      ],
    };
    const families = ['roman', 'swiss', 'modern', 'script', 'decorative', 'auto'];
    for (const [charset, expected] of Object.entries(paired)) {
      for (const alt of ['Verdana', 'Georgia', 'Courier New']) {
        expect(families.map((family) => pick('Kelvane', entry(family, alt, charset)))).toEqual(
          expected,
        );
      }
      // …and an entry that writes no family is an `auto` one.
      expect(pick('Kelvane', entry(undefined, 'Verdana', charset))).toBe(expected[5]);
    }
  });

  it('draws a symbol entry with no symbol font for its alternative as boxes', () => {
    const box = (e: WordFontEntry, name = 'Kelvane'): string | undefined =>
      wordBoxFace(name, new Map([[name.toLowerCase(), e]]), () => false);
    for (const family of ['roman', 'swiss', 'modern', 'script', 'decorative', 'auto', undefined]) {
      expect(box(entry(family, undefined, '02'))).toBe('Arial');
    }
    // An alternative Word lacks is passed over; one it has is the face of the boxes…
    expect(box(entry('auto', 'Zorbexine Glyphs', '02'))).toBe('Arial');
    expect(box(entry('roman', 'Georgia', '02'))).toBe('Georgia');
    expect(box(entry('auto', 'Arial Unicode MS', '02'))).toBe('Arial Unicode MS');
    expect(box(entry('auto', 'Segoe UI Symbol', '02'))).toBe('Segoe UI Symbol');
    // …unless it is a symbol font, which draws the text.
    expect(box(entry('roman', 'Wingdings', '02'))).toBeUndefined();
    expect(box(entry('swiss', 'Webdings', '02'))).toBeUndefined();
    // No other character set, and no name Word has, is drawn so.
    expect(box(entry('roman', undefined, '00'))).toBeUndefined();
    expect(box(entry('roman', undefined, '02'), 'Wingdings')).toBeUndefined();
  });

  it('reads an East Asian character set ahead of the names Word reads as its own', () => {
    // fdo47669.docx: LibreOffice writes Liberation Serif for Shift-JIS.
    expect(pick('Liberation Serif', entry('roman', 'Times New Roman', '80'))).toBe(
      'Hiragino Mincho ProN',
    );
    expect(pick('Liberation Sans', entry('swiss', 'Arial', '88'))).toBe('Microsoft JhengHei');
    expect(pick('Liberation Serif', entry('roman', 'MS Gothic', '80'))).toBe('MS Gothic');
    expect(pick('DejaVu Sans', entry('swiss', undefined, '81'))).toBe('Malgun Gothic');
  });

  it('leaves a font Word has, or the caller has a face for', () => {
    // Castellar and Algerian are Office cloud fonts, Noto Sans and Open Sans
    // fonts Office serves, Courier and Times the system's.
    for (const name of [
      'Arial',
      'Aptos',
      'Wingdings',
      'Symbol',
      'Segoe UI',
      'Segoe UI Semibold',
      'Calibri Light',
      'Gill Sans Light',
      'Helvetica Neue Light',
      'Castellar',
      'Algerian',
      'Noto Sans',
      'Open Sans',
      'Hiragino Kaku Gothic ProN W3',
    ])
      expect(pick(name, entry('roman', undefined, '80'))).toBeUndefined();
    expect(pick('Kelvane', entry('roman'), true)).toBeUndefined();
    expect(pick('Liberation Mono', entry('roman'), true)).toBeUndefined();
    expect(pick('新細明體', entry('roman'))).toBeUndefined();
    expect(pick('  ', entry('roman'))).toBeUndefined();
  });

  it('sets a name in another script as Word does: its own where Office names a face so', () => {
    // Our probes named1, nonascii1 and namedline1 to 3 (16.12): Word finds
    // Office's faces by their names in their languages, not the system's
    // faces by theirs. With no font table entry it sets a name in Han, Kana,
    // Hangul or full-width letters it lacks in Yu Gothic, and any other in
    // Cambria; an entry decides as it does for any name.
    for (const name of ['メイリオ', '宋体', '바탕', 'ＭＳ 明朝', 'HG明朝E', '新細明體-ExtB'])
      expect(wordHasFont(name), name).toBe(true);
    for (const name of [
      'ヒラギノ角ゴシック W3',
      '宋體-簡',
      '冬青黑體簡體中文',
      'Apple SD 산돌고딕 Neo',
      '맑은 고딕 Semilight',
      '微软雅黑 Light',
      'بغداد',
    ])
      expect(wordHasFont(name), name).toBe(false);
    for (const name of ['宋體-簡', '存在しない書体', '없는글꼴', 'Ｚｚｑｘ', 'ｱｲｳｴｵ', 'Zzqx 漢'])
      expect(pick(name), name).toBe('Yu Gothic');
    for (const name of ['Несуществующий', 'Ανύπαρκτη', 'بغداد', 'गुरुमुखी एमटी', 'Zzqx·Sans'])
      expect(pick(name), name).toBe('Cambria');
    expect(pick('宋体-简')).toBe('宋体');
    expect(pick('未知字体一', entry('roman', undefined, '00'))).toBe('Cambria');
    expect(pick('未知字体二', entry('swiss', 'Arial', '00'))).toBe('Arial');
    expect(pick('テスト書体', entry('swiss', undefined, '80'))).toBe('Yu Gothic');
    expect(pick('Неизвестный', entry('swiss', undefined, '00'))).toBe('Calibri');
    expect(pick('微软雅黑-粗', entry('swiss', undefined, '86'))).toBe('Microsoft YaHei');
  });

  it('counts only the fonts Word has by their very names as its own', () => {
    for (const name of ['Arial', 'Calibri Light', 'Gill Sans Light', 'Lato'])
      expect(wordHasFont(name)).toBe(true);
    for (const name of ['Liberation Sans', 'Liberation Mono', 'Carlito', 'Arial CYR', 'Arial Bold'])
      expect(wordHasFont(name)).toBe(false);
  });

  it('counts a name its lists give only where Word set it in a face of that name', () => {
    // Word's list names Heiti SC, PingFang SC and Hiragino Sans GB, the system
    // has Hiragino Kaku Gothic ProN and Athelas, and Office ships Georgia
    // Italic and Calibri Italic: each was Cambria to Word. Of Hiragino's
    // family it finds only the faces, and it reads Times and Courier as Times
    // New Roman and Courier New.
    for (const name of [
      'Heiti SC',
      'PingFang SC',
      'Hiragino Sans GB',
      'Hiragino Kaku Gothic ProN',
      'Athelas',
      'Georgia Italic',
      'Calibri Italic',
      'Avenir Next Regular',
      'Times',
      'Courier',
    ])
      expect(wordHasFont(name), name).toBe(false);
    for (const name of ['Hiragino Kaku Gothic ProN W3', 'Hiragino Mincho ProN', 'Avenir Next'])
      expect(wordHasFont(name), name).toBe(true);
    // A font with no Latin letters is not settled by the probe's Latin line: kept.
    expect(wordHasFont('Al Bayan')).toBe(true);
  });

  it('sets the names its lists give as Word set them: in its reading, or as a name it lacks', () => {
    expect(pick('Heiti SC', entry('swiss'))).toBe('Calibri');
    expect(pick('Times')).toBe('Times New Roman');
    expect(pick('Courier')).toBe('Courier New');
    expect(pick('Avenir Roman')).toBe('Avenir Book');
    // A cloud font's face name is still its upright face.
    expect(pick('Segoe UI Bold')).toBe('Segoe UI');
  });

  it('keeps the readings a freshly started Word makes again (probe readfresh1)', () => {
    // A style word after a name Word has, where Word does not read the name:
    // its 15.12 readings, made again by a Word that had met no names (16.12).
    expect(pick('American Typewriter Condensed Bold')).toBe('Courier New');
    expect(pick('Helvetica Neue UltraLight Italic')).toBe('Arial');
    expect(pick('Helvetica Neue Light Italic')).toBe('Helvetica Neue Light');
    // …and Word sets one 15.12 had in Arial in that very face.
    expect(wordHasFont('Helvetica Neue Condensed Bold')).toBe(true);
    expect(pick('Helvetica Neue Condensed Bold')).toBeUndefined();
  });

  it("reads a style word after a name it has as that name's upright face, by a space or a comma (probes italname1, namevar1 to namevar7)", () => {
    expect(pick('Georgia Italic')).toBe('Georgia');
    expect(pick('Georgia BoldItalic')).toBe('Georgia');
    expect(pick('Georgia Italic Bold')).toBe('Georgia');
    expect(pick('Calibri,Bold')).toBe('Calibri');
    expect(pick('Calibri, Italic')).toBe('Calibri');
    expect(pick('Calibri Italic', entry('swiss'))).toBe('Calibri');
    expect(pick('Garamond Bold', entry('roman'))).toBe('Garamond');
    expect(pick('Tahoma Oblique')).toBe('Tahoma');
    expect(pick('Verdana Regular')).toBe('Verdana');
    expect(pick('Skia Normal')).toBe('Skia');
    expect(pick('Arial Narrow,BoldItalic')).toBe('Arial Narrow');
    expect(pick('Avenir Next Medium Italic')).toBe('Avenir Next Medium');
    expect(pick('Calibri Light Italic')).toBe('Calibri Light');
    expect(pick('Calibri Light Bold Italic')).toBe('Calibri Light');
    expect(pick('Avenir Next Demi Bold Bold')).toBe('Avenir Next Demi Bold');
    // Not Century Gothic, Arial and Verdana, as a probe of 921 names had them.
    expect(pick('Futura Bold')).toBe('Futura');
    expect(pick('PT Sans Bold')).toBe('PT Sans');
    expect(pick('Skia Regular')).toBe('Skia');
    expect(pick('Helvetica Neue Italic')).toBe('Helvetica Neue');
    // Other words are not read past: a name Word lacks.
    expect(pick('Georgia Light')).toBe('Cambria');
    expect(pick('Georgia Roman')).toBe('Cambria');
    expect(pick('Georgia Kursiv')).toBe('Cambria');
    expect(pick('Georgia-Italic')).toBe('Georgia');
  });

  it('sets a name it lacks with a bold and italic style after it, by a space, in Arial (probes namevar8 to namevar10)', () => {
    for (const name of [
      'Qorvane Bold Italic',
      'Qorvanf BoldItalic',
      'Qorvang Bold Oblique',
      'Qorvani Italic Bold',
    ]) {
      expect(pick(name), name).toBe('Arial');
      expect(pick(name, entry('roman')), name).toBe('Arial');
      expect(pick(name, entry('swiss')), name).toBe('Arial');
    }
    expect(pick('Qorvanh,BoldItalic')).toBe('Cambria');
    expect(pick('Qorvanj Bold')).toBe('Cambria');
    expect(pick('Qorvank Italic')).toBe('Cambria');
    expect(pick('Qorvanl-BoldItalic')).toBe('Cambria');
    expect(pick('Qorvcng Bold', entry('swiss'))).toBe('Calibri');
  });
});

// A stand-in per substitute, each a face of its own, so the face a token is
// drawn in says which family drew it.
const STAND_INS = {
  arimo: font('Arimo-Regular'),
  carlito: font('Roboto-Bold'),
  caladea: font('Caladea-subset'),
  tinos: font('Roboto-Italic'),
  cousine: font('Roboto-BoldItalic'),
  gelasio: font('Roboto-Regular'),
} as const;
const REGISTRIES = new Map<FamilyKey, FontRegistry>(
  (Object.keys(STAND_INS) as Array<keyof typeof STAND_INS>).map((k) => [
    k,
    FontRegistry.fromBytes({ regular: STAND_INS[k] }),
  ]),
);

/** Each word-bearing token of the laid-out document, and the family drawing it. */
function faces(flow: FlowDoc, layoutProfile?: LayoutProfile): Array<[string, string]> {
  return wordTokens(flow, layoutProfile).map((t) => [t.text, familyOfToken(t)]);
}

/** The family a token is drawn in, by its stand-in's font program (Word's own bold widens a face as a face of its own). */
function familyOfToken(t: TextToken): string {
  for (const [key, reg] of REGISTRIES)
    if (reg.resolveByStyle(false, false).parsed.raw === t.font.parsed.raw) return key;
  return '?';
}

/** Each word-bearing token of the laid-out document. */
function wordTokens(flow: FlowDoc, layoutProfile?: LayoutProfile): Array<TextToken> {
  const laid = layoutStyledDocument(flow.body, {
    registry: REGISTRIES.get('arimo')!,
    registriesByFamily: REGISTRIES,
    ...flowRenderOptions(flow),
    ...(layoutProfile ? { layoutProfile } : {}),
  });
  return laid.pages
    .flatMap((page) => page.commands.filter((c): c is TextLineItem => c.type === 'line'))
    .flatMap((l) => l.line.tokens)
    .filter((t): t is TextToken => t.kind === 'text' && !t.isSpace && t.text.trim() !== '');
}

const STYLES =
  '<w:docDefaults><w:rPrDefault><w:rPr><w:sz w:val="24"/></w:rPr></w:rPrDefault>' +
  '<w:pPrDefault/></w:docDefaults>' +
  '<w:style w:type="paragraph" w:default="1" w:styleId="a"><w:name w:val="Normal"/></w:style>';
const FONT_TABLE =
  '<w:font w:name="Zentrum"><w:panose1 w:val="020B0604020202020204"/><w:charset w:val="00"/>' +
  '<w:family w:val="swiss"/><w:pitch w:val="variable"/></w:font>' +
  '<w:font w:name="Kelvane"><w:charset w:val="CC"/><w:family w:val="roman"/></w:font>' +
  '<w:font w:name="Nadir"><w:altName w:val="Georgia"/><w:family w:val="swiss"/></w:font>' +
  '<w:font w:name="Arial"><w:family w:val="swiss"/></w:font>';
/** One run per [font, word], in a document with {@link FONT_TABLE}. */
const docx = (runs: ReadonlyArray<[string, string]>, fontTableXml = FONT_TABLE): Uint8Array =>
  buildDocxFromBody(
    '<w:p>' +
      runs
        .map(
          ([name, text]) =>
            `<w:r><w:rPr><w:rFonts w:ascii="${name}" w:hAnsi="${name}"/></w:rPr>` +
            `<w:t xml:space="preserve">${text} </w:t></w:r>`,
        )
        .join('') +
      '</w:p>',
    { stylesXml: STYLES, fontTableXml },
  );
const RUNS: ReadonlyArray<[string, string]> = [
  ['Zentrum', 'Plain'],
  ['Kelvane', 'words'],
  ['Moravik', 'drawn'],
  ['Nadir', 'rain'],
  ['Arial', 'lions'],
];

describe("under 'word', a font neither Ream nor Word has is set in Word's substitute", () => {
  it('sets each in the face the font table picks, and in the sans default under any other profile', () => {
    const flow = Ream.parse(docx(RUNS)).flow;
    expect(faces(flow, 'word')).toEqual([
      ['Plain', 'carlito'],
      ['words', 'caladea'],
      ['drawn', 'caladea'],
      ['rain', 'gelasio'],
      ['lions', 'arimo'],
    ]);
    for (const profile of [undefined, 'libreoffice'] as const)
      expect(faces(flow, profile)).toEqual(RUNS.map(([, word]) => [word, 'arimo']));
  });

  it('sets the fonts Ream has a face for and Word lacks in that substitute too', () => {
    const table =
      '<w:font w:name="Liberation Mono"><w:charset w:val="00"/><w:family w:val="modern"/></w:font>' +
      '<w:font w:name="Caladea"><w:charset w:val="00"/><w:family w:val="swiss"/></w:font>' +
      '<w:font w:name="Frutiger 45 Light"><w:charset w:val="00"/><w:family w:val="swiss"/></w:font>' +
      '<w:font w:name="Calibri Light"><w:charset w:val="00"/><w:family w:val="roman"/></w:font>';
    const runs: ReadonlyArray<[string, string]> = [
      ['Carlito', 'Plain'],
      ['Liberation Mono', 'words'],
      ['Caladea', 'drawn'],
      ['Frutiger 45 Light', 'rain'],
      ['Calibri Light', 'lions'],
    ];
    const flow = Ream.parse(docx(runs, table)).flow;
    expect(faces(flow, 'word')).toEqual([
      ['Plain', 'caladea'],
      ['words', 'carlito'],
      ['drawn', 'carlito'],
      ['rain', 'carlito'],
      ['lions', 'carlito'],
    ]);
    expect(faces(flow).map(([, f]) => f)).toEqual([
      'carlito',
      'cousine',
      'caladea',
      'arimo',
      'carlito',
    ]);
  });

  it('sets Word’s serif East Asian substitutes in a roman, a half-width one at half an em', () => {
    // fdo47669.docx: LibreOffice's Liberation Serif with a Shift-JIS character
    // set, which Word sets in Hiragino Mincho ProN, a roman; its Liberation
    // Sans in Yu Gothic, a sans. MS Mincho sets each Latin letter half an em.
    const table =
      '<w:font w:name="Liberation Serif"><w:altName w:val="Times New Roman"/>' +
      '<w:charset w:val="80"/><w:family w:val="roman"/></w:font>' +
      '<w:font w:name="Liberation Sans"><w:altName w:val="Arial"/>' +
      '<w:charset w:val="80"/><w:family w:val="swiss"/></w:font>';
    const runs: ReadonlyArray<[string, string]> = [
      ['Liberation Serif', 'Plain'],
      ['Liberation Sans', 'words'],
      ['MS Mincho', 'drawn'],
      ['Courier New', 'drawn'],
    ];
    const flow = Ream.parse(docx(runs, table)).flow;
    expect(faces(flow, 'word')).toEqual([
      ['Plain', 'tinos'],
      ['words', 'arimo'],
      ['drawn', 'cousine'],
      ['drawn', 'cousine'],
    ]);
    const [, , mincho, courier] = wordTokens(flow, 'word');
    expect(mincho!.widthPt / courier!.widthPt).toBeCloseTo(1024 / 1229, 6);
  });

  it('sets a half-width Gothic’s Latin at half an em too, a bold one as Word emboldens it', () => {
    // Word for Mac draws MS Gothic's, SimHei's and GulimChe's Latin half an em
    // wide, and a bold run of a face with no bold 40/2048 em wider a glyph:
    // 10.39 pt at 20 pt (our probes, 16.12). Ream set them in the sans.
    const bold = (name: string, text: string, b: boolean): string =>
      `<w:r><w:rPr><w:rFonts w:ascii="${name}" w:hAnsi="${name}"/>${b ? '<w:b/>' : ''}</w:rPr>` +
      `<w:t xml:space="preserve">${text} </w:t></w:r>`;
    const flow = Ream.parse(
      buildDocxFromBody(
        '<w:p>' +
          bold('MS Gothic', 'Plain', false) +
          bold('SimHei', 'Plain', false) +
          bold('GulimChe', 'Plain', true) +
          bold('Courier New', 'Plain', false) +
          '</w:p>',
        { stylesXml: STYLES, fontTableXml: FONT_TABLE },
      ),
    ).flow;
    expect(faces(flow, 'word').map(([, f]) => f)).toEqual([
      'cousine',
      'cousine',
      'cousine',
      'cousine',
    ]);
    const [gothic, simhei, gulim, courier] = wordTokens(flow, 'word');
    expect(gothic!.widthPt / courier!.widthPt).toBeCloseTo(1024 / 1229, 6);
    expect(simhei!.widthPt / courier!.widthPt).toBeCloseTo(1024 / 1229, 6);
    // 12 pt: five letters, each 40/2048 em wider than the face sets it.
    expect(gulim!.widthPt).toBeCloseTo((courier!.widthPt * 1024) / 1229 + (5 * 12 * 40) / 2048, 6);
    // Only Word's emboldening is wider.
    const [, , plainGulim, plainCourier] = wordTokens(flow);
    expect(plainGulim!.widthPt / plainCourier!.widthPt).toBeCloseTo(1024 / 1229, 6);
  });

  it('sets a font named in a document with no font table in Cambria', () => {
    const flow = Ream.parse(
      buildDocxFromBody(
        '<w:p><w:r><w:rPr><w:rFonts w:ascii="Zentrum" w:hAnsi="Zentrum"/></w:rPr>' +
          '<w:t>Plain</w:t></w:r></w:p>',
        { stylesXml: STYLES },
      ),
    ).flow;
    expect(faces(flow, 'word')).toEqual([['Plain', 'caladea']]);
  });

  it('fetches those substitutes, and only under ‘word’', () => {
    const bytes = docx(RUNS);
    const flow = Ream.parse(bytes).flow;
    expect([...familiesInFlow(flowAsTypeset(flow, 'word'))].sort()).toEqual([
      'arimo',
      'caladea',
      'carlito',
      'gelasio',
      'tinos',
    ]);
    expect([...familiesInFlow(flowAsTypeset(flow, undefined))]).toEqual(['arimo']);
    expect([...detectDocxFamilyKeys(bytes, 'word')].sort()).toEqual([
      'arimo',
      'caladea',
      'carlito',
      'gelasio',
    ]);
    expect([...detectDocxFamilyKeys(bytes)]).toEqual(['arimo']);
  });

  it('keeps a font a provider answers by its own name', async () => {
    const own: FontAnswer = {
      kind: 'bytes',
      bytes: font('Roboto-Regular'),
      faceName: 'Zentrum',
      providerId: 'mine',
    };
    const mine: FontProvider = {
      id: 'mine',
      resolve: (req) => Promise.resolve(req.family === 'Zentrum' ? own : NO_FONT),
    };
    const fetch = (url: string) => {
      const name = url.includes('Caladea')
        ? 'Caladea-subset'
        : url.includes('Carlito')
          ? 'Roboto-Bold'
          : url.includes('Tinos')
            ? 'Roboto-Italic'
            : 'Arimo-Regular';
      const bytes = font(name);
      return Promise.resolve({
        ok: true,
        status: 200,
        arrayBuffer: () => Promise.resolve(new Uint8Array(bytes).buffer),
      });
    };
    const providers = [mine, remoteFontProvider({ fetch })];
    expect(await namesWithOwnFaces(providers, ['Zentrum', 'Kelvane'])).toEqual(
      new Set(['zentrum']),
    );
    const baseFonts = (pdf: Uint8Array): Set<string> =>
      new Set(
        [
          ...new TextDecoder('latin1').decode(pdf).matchAll(/\/BaseFont \/[A-Z]{6}\+([A-Za-z-]+)/g),
        ].map((m) => m[1]!),
      );
    const pdf = await Ream.parse(docx(RUNS.slice(0, 2))).convert('pdf', {
      fontProviders: providers,
      layoutProfile: 'word',
    });
    expect([...baseFonts(pdf)].sort()).toEqual(['Caladea-Regular', 'Roboto-Regular']);
  });

  it('leaves a document other than Word’s as it is', () => {
    const { typesetBy: _word, ...flow } = Ream.parse(docx(RUNS)).flow;
    expect(faces(flow, 'word')).toEqual(RUNS.map(([, word]) => [word, 'arimo']));
  });
});

describe("under 'word', a symbol font Word has no face of", () => {
  const table =
    '<w:font w:name="Dingbatz"><w:charset w:val="02"/><w:family w:val="decorative"/></w:font>' +
    '<w:font w:name="Glyphique"><w:altName w:val="Symbol"/><w:charset w:val="02"/>' +
    '<w:family w:val="roman"/></w:font>';

  it("is drawn as Arial's missing-glyph box, spaces too, each 0.75 em", () => {
    const flow = Ream.parse(
      docx(
        [
          ['Dingbatz', 'ab'],
          ['Arial', 'lions'],
        ],
        table,
      ),
    ).flow;
    const [ab, lions] = wordTokens(flow, 'word');
    expect(ab!.text).toBe('ab');
    expect(ab!.font.parsed.glyphForCodepoint(0x61)).toBe(0);
    expect(ab!.widthPt).toBeCloseTo(2 * 0.75 * 12, 6);
    expect(lions!.font.parsed.glyphForCodepoint(0x6c)).not.toBe(0);
    // A space between its words is a box as wide.
    const spaced = Ream.parse(docx([['Dingbatz', 'ab cd']], table)).flow;
    const laid = layoutStyledDocument(spaced.body, {
      registry: REGISTRIES.get('arimo')!,
      registriesByFamily: REGISTRIES,
      ...flowRenderOptions(flowAsTypeset(spaced, 'word')),
      layoutProfile: 'word',
    });
    const space = laid.pages[0]!.commands.filter((c): c is TextLineItem => c.type === 'line')
      .flatMap((l) => l.line.tokens)
      .find((t): t is TextToken => t.kind === 'text' && t.isSpace);
    expect(space!.widthPt).toBeCloseTo(0.75 * 12, 6);
    // Under any other profile it is text in the sans default.
    const [plain] = wordTokens(flow);
    expect(plain!.font.parsed.glyphForCodepoint(0x61)).not.toBe(0);
  });

  it('keeps its text in the PDF, as Word keeps it', async () => {
    const pdf = convertDocxToPdfSync(
      docx(
        [
          ['Dingbatz', 'ab cd'],
          ['Arial', 'lions'],
        ],
        table,
      ),
      {
        fonts: { regular: font('Arimo-Regular') },
        layoutProfile: 'word',
      },
    );
    expect(new TextDecoder().decode(await Ream.parse(pdf).convert('md'))).toBe('ab cd lions\n');
  });

  it('looks for what the symbol encoding cannot hold elsewhere, and boxes the rest', () => {
    // Word draws a box for each character with a byte in a Windows code page
    // (Greek, Cyrillic, Latin-1…) and looks for any other in a face that has
    // it: ŵ in Arial, Han in MS Mincho (our probes, 16.12). Ream boxed them all.
    const registries = new Map<SubstituteKey, FontRegistry>(REGISTRIES).set(
      'jp',
      FontRegistry.fromBytes({ regular: font('NotoSansJP-subset') }),
    );
    const flow = flowAsTypeset(Ream.parse(docx([['Dingbatz', 'ŵ α 中']], table)).flow, 'word');
    const laid = layoutStyledDocument(flow.body, {
      registry: REGISTRIES.get('arimo')!,
      registriesByFamily: registries,
      ...flowRenderOptions(flow),
      layoutProfile: 'word',
    });
    const drawn = laid.pages[0]!.commands.filter((c): c is TextLineItem => c.type === 'line')
      .flatMap((l) => l.line.tokens)
      .filter((t): t is TextToken => t.kind === 'text' && !t.isSpace && t.text.trim() !== '')
      .map((t) => [t.text, t.font.parsed.glyphForCodepoint(t.text.codePointAt(0)!) !== 0]);
    expect(drawn).toEqual([
      ['ŵ', true],
      ['α', false],
      ['中', true],
    ]);
  });

  it('draws a list marker in the face its boxes are made of, a private-use bullet as a box', async () => {
    // Word draws "1.", "•" and "§" set in such a font as Arial's own glyphs,
    // and only U+F0B7 as Arial's box. Ream drew every marker as boxes.
    const numbering =
      '<w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/>' +
      '<w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/>' +
      '<w:rPr><w:rFonts w:ascii="Dingbatz" w:hAnsi="Dingbatz"/></w:rPr></w:lvl></w:abstractNum>' +
      [
        ['1', '•'],
        ['2', '\uf0b7'],
      ]
        .map(
          ([id, text]) =>
            `<w:abstractNum w:abstractNumId="${id}"><w:lvl w:ilvl="0"><w:numFmt w:val="bullet"/>` +
            `<w:lvlText w:val="${text}"/>` +
            '<w:rPr><w:rFonts w:ascii="Dingbatz" w:hAnsi="Dingbatz"/></w:rPr></w:lvl></w:abstractNum>',
        )
        .join('') +
      [0, 1, 2]
        .map((id) => `<w:num w:numId="${id + 1}"><w:abstractNumId w:val="${id}"/></w:num>`)
        .join('');
    const item = (numId: number): string =>
      `<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="${numId}"/></w:numPr></w:pPr>` +
      '<w:r><w:t>Item</w:t></w:r></w:p>';
    const flow = Ream.parse(
      buildDocxFromBody(item(1) + item(2) + item(3), {
        stylesXml: STYLES,
        fontTableXml: table,
        numberingXml: numbering,
      }),
    ).flow;
    const markers = wordTokens(flow, 'word')
      .filter((t) => t.text !== 'Item')
      .map((t) => [t.text, t.font.parsed.glyphForCodepoint(t.text.codePointAt(0)!) !== 0]);
    expect(markers).toEqual([
      ['1.', true],
      ['•', true],
      ['\uf0b7', false],
    ]);
    // The box's text in the PDF is the bullet such a code is read as.
    const pdf = convertDocxToPdfSync(
      buildDocxFromBody(item(3), {
        stylesXml: STYLES,
        fontTableXml: table,
        numberingXml: numbering,
      }),
      { fonts: { regular: font('Arimo-Regular') }, layoutProfile: 'word' },
    );
    expect(new TextDecoder().decode(await Ream.parse(pdf).convert('md'))).not.toMatch(/\uf0b7/u);
  });

  it('reads a bullet in the symbol font its alternative names', () => {
    // A Wingdings-alternative bullet U+F0A7 is Wingdings' square in Word, not
    // the dot a private-use code no table knows becomes.
    const wing =
      '<w:font w:name="Wingdingz"><w:altName w:val="Wingdings"/><w:charset w:val="02"/>' +
      '<w:family w:val="auto"/></w:font>';
    const numbering =
      '<w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:numFmt w:val="bullet"/>' +
      '<w:lvlText w:val="\uf0a7"/>' +
      '<w:rPr><w:rFonts w:ascii="Wingdingz" w:hAnsi="Wingdingz"/></w:rPr></w:lvl></w:abstractNum>' +
      '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>';
    const flow = Ream.parse(
      buildDocxFromBody(
        '<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr>' +
          '<w:r><w:t>Item</w:t></w:r></w:p>',
        { stylesXml: STYLES, fontTableXml: wing, numberingXml: numbering },
      ),
    ).flow;
    expect(wordTokens(flow, 'word')[0]!.text).toBe('\u25aa');
    expect(wordTokens(flow)[0]!.text).toBe('•');
  });

  it('is set in the symbol font its alternative names', () => {
    const flow = Ream.parse(docx([['Glyphique', 'ab']], table)).flow;
    const [first] = flowAsTypeset(flow, 'word').body;
    if (first?.kind !== 'paragraph') throw new Error('no paragraph');
    expect(first.paragraph.runs[0]!.properties.fontFamily?.ascii).toBe('Symbol');
  });
});

describe("under 'word', text in a symbol font Word has", () => {
  // Word for Mac's PDFs of our probes (16.12): Symbol's own codes are its
  // glyphs, and any other character a Windows code page holds is the glyph at
  // its byte there — α is byte E1 of 1253, Symbol's ⟨; Ą byte A5 of 1250, ∞.
  // Wingdings named by the document reads no further than Latin-1.
  const table =
    '<w:font w:name="Glyphique"><w:altName w:val="Symbol"/><w:charset w:val="02"/>' +
    '<w:family w:val="roman"/></w:font>' +
    '<w:font w:name="Pictoral"><w:altName w:val="Wingdings"/><w:charset w:val="02"/>' +
    '<w:family w:val="auto"/></w:font>';

  it('reads a character as the glyph Word draws for it', () => {
    expect(wordSymbolChar(0x61, 'Symbol', false)).toBe('α');
    expect(wordSymbolChar(0xf041, 'Symbol', false)).toBe('Α');
    expect(wordSymbolChar(0x3b1, 'Symbol', false)).toBe('⟨');
    expect(wordSymbolChar(0x104, 'Symbol', false)).toBe('∞');
    // ā is in 1257 alone (E2, Symbol's sans ®); Ş takes 1250's AA over 1254's DE.
    expect(wordSymbolChar(0x101, 'Symbol', false)).toBe('®');
    expect(wordSymbolChar(0x15e, 'Symbol', false)).toBe('♠');
    // Digits are themselves; € is byte 80, where Symbol has no glyph, and is
    // read as Symbol's own code there, which is drawn as its box; ŵ has no byte.
    expect(wordSymbolChar(0x31, 'Symbol', false)).toBeUndefined();
    expect(wordSymbolChar(0x20ac, 'Symbol', false)).toBe('\uf080');
    expect(wordSymbolChar(0xf080, 'Symbol', false)).toBeUndefined();
    expect(wordSymbolChar(0x175, 'Symbol', false)).toBeUndefined();
    // Ÿ is byte 9F of 1252: Wingdings' bullet where it stands in for a font
    // Word lacks, and not read at all where the document names it. Wingdings'
    // check mark is CHECK MARK, as Unicode has it (Webdings' is the heavy one).
    expect(wordSymbolChar(0xfc, 'Wingdings', false)).toBe('✓');
    expect(wordSymbolChar(0x178, 'Wingdings', true)).toBe('•');
    expect(wordSymbolChar(0x178, 'Wingdings', false)).toBeUndefined();
    expect(wordSymbolChar(0x61, 'Arial', false)).toBeUndefined();
  });

  it("lays Symbol's own codes out as Greek, and Greek as the glyphs at its bytes", () => {
    const flow = Ream.parse(
      docx(
        [
          ['Symbol', 'abc'],
          ['Symbol', 'αΩ'],
          ['Glyphique', 'pq'],
          ['Arial', 'lions'],
        ],
        table,
      ),
    ).flow;
    // (A token is cut where the face drawing it changes.)
    expect(
      wordTokens(flow, 'word')
        .map((t) => t.text)
        .join(''),
    ).toBe('αβχ⟨∧πθlions');
    // Under any other profile the text is as written.
    expect(
      wordTokens(flow)
        .map((t) => t.text)
        .join(''),
    ).toBe('abcαΩpqlions');
  });

  it("draws a character at a byte Symbol has no glyph at as Symbol's box, 0.6 em wide", () => {
    // € and – are bytes 80 and 96 of 1252, the no-break space A0, ÿ FF: none
    // has a glyph in Symbol, and Word draws SymbolMT's box, 1229/2048 em.
    const flow = Ream.parse(docx([['Symbol', 'a€a–a\u00a0aÿ\uf0f0']], table)).flow;
    const boxes = wordTokens(flow, 'word').filter((t) => /[\uf020-\uf0ff]/u.test(t.text));
    expect(boxes.map((t) => t.text).join('')).toBe('\uf080\uf096\uf0a0\uf0ff\uf0f0');
    for (const t of boxes) {
      expect(t.font.boxes).toBe(true);
      expect(t.widthPt / [...t.text].length / t.fontSizePt).toBeCloseTo(1229 / 2048, 5);
    }
    // A bold one is Word's own bold of it, 41/2048 em wider (a fiftieth of the em).
    const bold = Ream.parse(
      buildDocxFromBody(
        '<w:p><w:r><w:rPr><w:rFonts w:ascii="Symbol" w:hAnsi="Symbol"/><w:b/></w:rPr>' +
          '<w:t>a€a</w:t></w:r></w:p>',
        { stylesXml: STYLES, fontTableXml: table },
      ),
    ).flow;
    const box = wordTokens(bold, 'word').find((t) => t.text === '\uf080')!;
    expect(box.font.boxes).toBe(true);
    expect(box.widthPt / box.fontSizePt).toBeCloseTo((1229 + 41) / 2048, 5);
    // Under any other profile the text is as written; only Symbol's own code
    // at a byte it has no glyph at is its stand-in's missing glyph, blank.
    const plain = wordTokens(flow);
    expect(plain.filter((t) => t.font.boxes === true).map((t) => t.text)).toEqual(['\uf0f0']);
    expect(plain.map((t) => t.text).join('')).toMatch(/^a€a–a/u);
  });

  it("reads a symbol font's own code under 'ream' too, and only that", () => {
    // tdf129912's footnote holds U+F0A7 in Symbol: Word draws ♣, the glyph at
    // byte A7, as it draws a w:sym of it, and Ream drew it under 'word' only.
    // U+F0F0 stays the code of an empty byte, the face's missing glyph; the
    // text as written stays as it is under 'ream'.
    const flow = Ream.parse(docx([['Symbol', 'a\uf0a7\uf0f0b']], table)).flow;
    const runText = (f: FlowDoc): string =>
      f.body
        .flatMap((b) => (b.kind === 'paragraph' ? b.paragraph.runs : []))
        .map((r) => r.text)
        .join('');
    expect(runText(flow)).toBe('a\uf0a7\uf0f0b ');
    expect(runText(flowAsTypeset(flow, 'ream'))).toBe('a\u2663\uf0f0b ');
    const ream = wordTokens(flow, 'ream');
    expect(ream.map((t) => t.text).join('')).toBe('a\u2663\uf0f0b');
    expect(ream.find((t) => t.text === '\uf0f0')?.font.boxes).toBe(true);
    expect(
      wordTokens(flow, 'word')
        .map((t) => t.text)
        .join(''),
    ).toBe('\u03b1\u2663\uf0f0\u03b2');
  });

  it('reads a U+FFFD typed in Symbol as its byte FD, the middle of its brace', () => {
    // Word draws byte FD's glyph for it (our probe wsym3, 16.12), where Ream
    // drew Symbol's missing glyph; a w:sym read as U+FFFD stays that.
    const flow = Ream.parse(docx([['Symbol', 'a\ufffdb']], table)).flow;
    const tokens = wordTokens(flow, 'word');
    expect(tokens.map((t) => t.text).join('')).toBe('\u03b1\u23ac\u03b2');
    expect(tokens.some((t) => t.font.boxes === true)).toBe(false);
  });

  it("gives a box of Symbol's U+FFFD in the text layer, as Word's PDF does", async () => {
    // Word's PDF of our probe wsym3 reads Symbol's missing glyph as U+FFFD
    // (16.12), not as the character code page 1252 has at its byte.
    const bytes = docx([['Symbol', 'a€a–aÿ']], table);
    const pdf = await Ream.parse(bytes).convert('pdf', {
      fonts: { regular: font('Arimo-Regular') },
      layoutProfile: 'word',
    });
    const text = new TextDecoder('latin1').decode(pdf);
    expect(text.match(/\/ActualText <FEFFFFFD>/gu)).toHaveLength(3);
    const md = new TextDecoder().decode(await Ream.parse(pdf).convert('md'));
    expect(md).toMatch(/^α\s?α\s?α\s*\n$/u);
  });

  it('reads the text once, though the typeset step and the layout both fill it', async () => {
    const bytes = docx(
      [
        ['Symbol', 'abc'],
        ['Arial', 'lions'],
      ],
      table,
    );
    const pdf = await Ream.parse(bytes).convert('pdf', {
      fonts: { regular: font('Arimo-Regular') },
      layoutProfile: 'word',
    });
    expect(new TextDecoder().decode(await Ream.parse(pdf).convert('md'))).toBe('αβχ lions\n');
  });

  it("keeps a w:sym's character, read in its own font, whatever the run names", () => {
    const flow = Ream.parse(
      buildDocxFromBody(
        '<w:p><w:r><w:rPr><w:rFonts w:ascii="Symbol" w:hAnsi="Symbol"/></w:rPr>' +
          '<w:sym w:font="Symbol" w:char="F061"/></w:r></w:p>',
        { stylesXml: STYLES, fontTableXml: table },
      ),
    ).flow;
    expect(wordTokens(flow, 'word').map((t) => t.text)).toEqual(['α']);
  });

  it('reads Wingdings no further than Latin-1, but a font it stands in for further', () => {
    const flow = Ream.parse(
      docx(
        [
          ['Wingdings', 'lŸ'],
          ['Pictoral', 'lŸ'],
        ],
        table,
      ),
    ).flow;
    expect(wordTokens(flow, 'word').map((t) => t.text)).toEqual(['●Ÿ', '●•']);
  });
});

describe("under 'word', a bold run in a face Word has no bold of", () => {
  // Word for Mac makes the bold of a face it has no bold of itself, each glyph
  // a fiftieth of the face's em wider than the face sets it, to a unit of the
  // face, but the blanks (our probes, one line per face plain and bold,
  // 16.12): MS PGothic, Gulim, Century, KaiTi… and Han that falls to MS
  // Mincho in a bold Arial run.
  it('reads which faces Word widens, and for which characters', () => {
    const em = 40 / 2048;
    for (const [name, ch] of [
      ['MS PGothic', 'x'],
      ['ＭＳ Ｐゴシック', 'x'],
      ['Gulim', 'A'],
      ['MS PGothic', '中'],
      ['MS Gothic', 'あ'],
      ['Gulim', '가'],
      // Han and Kana in a face without them fall to MS Mincho, which has no bold.
      ['Arial', '中'],
      [undefined, 'あ'],
    ] as const)
      expect(wordBoldWidening(name, ch.codePointAt(0)!), `${name} ${ch}`).toBe(em);
    for (const [name, ch] of [
      ['Century', 'x'],
      ['Lucida Console', 'x'],
    ] as const)
      expect(wordBoldWidening(name, ch.codePointAt(0)!), `${name} ${ch}`).toBe(41 / 2048);
    for (const [name, ch] of [
      ['Arial', 'x'],
      ['Times New Roman', 'x'],
      ['Yu Gothic', '中'],
      // Hangul in a face without it falls to Malgun Gothic, which has a bold.
      ['Arial', '가'],
      ['MS Gothic', ' '],
      ['MS PGothic', ' '],
      ['Century', '　'],
      ['Lucida Console', ' '],
    ] as const)
      expect(wordBoldWidening(name, ch.codePointAt(0)!), `${name} ${ch}`).toBe(0);
    expect(wordHasNoBold('KaiTi')).toBe(true);
    expect(wordHasNoBold('Calibri')).toBe(false);
  });

  it("widens by a fiftieth of the face's em, to a unit of the face", () => {
    // Our probe: each face's bold against its own advances, in its own units.
    for (const [name, units, unitsPerEm] of [
      ['Century', 41, 2048],
      ['Arial Unicode MS', 41, 2048],
      ['Gabriola', 82, 4096],
      ['MS Gothic', 5, 256],
      ['SimHei', 5, 256],
      ['Gulim', 20, 1024],
      ['Batang', 20, 1024],
      ['Haettenschweiler', 20, 1000],
      ['PT Serif Caption', 20, 1000],
      // 20.5 units, half a unit up.
      ['AppleMyungjo', 21, 1025],
      ['Chalkduster', 18, 905],
    ] as const)
      expect(wordOwnBoldWidening(name), name).toBe(units / unitsPerEm);
    // The system's faces with no bold Word makes its own bold of, and those
    // whose bold is their own or a variable face's.
    for (const name of ['AppleMyungjo', 'Arial Unicode MS', 'Impact', 'Andale Mono', 'Luminari'])
      expect(wordHasNoBold(name), name).toBe(true);
    for (const name of ['Helvetica Neue', 'STIX Two Text', 'Arial', 'Hiragino Maru Gothic ProN'])
      expect(wordOwnBoldWidening(name), name).toBe(0);
  });

  it('widens the en and em spaces by the face Word draws them in', () => {
    const en = 0x2002;
    const em = 0x2003;
    // A face that has them widens them as any glyph…
    expect(wordBoldWidening('Arial Unicode MS', em)).toBe(41 / 2048);
    expect(wordBoldWidening('MS Gothic', en)).toBe(5 / 256);
    // …one that has none has them drawn in Times New Roman or Arial, which have
    // a bold, or in Cambria Math, which has none: a monospaced face's.
    for (const name of ['Century', 'Stencil', 'AppleMyungjo', 'SimSun', 'Gulim', 'Impact']) {
      expect(wordBoldWidening(name, em), name).toBe(0);
      expect(wordBoldUnwidened(name).has(en), name).toBe(true);
    }
    for (const name of ['Lucida Console', 'SimHei', 'GulimChe', 'Andale Mono']) {
      expect(wordBoldWidening(name, en), name).toBe(41 / 2048);
      expect(wordBoldUnwidened(name).has(em), name).toBe(false);
    }
    // The thin space is left in every face.
    expect(wordBoldWidening('Arial Unicode MS', 0x2009)).toBe(0);
  });

  // Arimo with a bold of its own wider than its regular, and a Han face.
  const registries = new Map<SubstituteKey, FontRegistry>([
    [
      'arimo',
      FontRegistry.fromBytes({ regular: font('Arimo-Regular'), bold: font('Roboto-Bold') }),
    ],
    ['cousine', FontRegistry.fromBytes({ regular: font('Roboto-BoldItalic') })],
    ['jp', FontRegistry.fromBytes({ regular: font('NotoSansJP-subset') })],
  ]);
  const run = (name: string, text: string, bold: boolean): string =>
    `<w:r><w:rPr><w:rFonts w:ascii="${name}" w:hAnsi="${name}" w:eastAsia="${name}"/>` +
    `${bold ? '<w:b/>' : ''}</w:rPr><w:t xml:space="preserve">${text}</w:t></w:r>`;
  /** One paragraph per run. */
  const flowOf = (runs: ReadonlyArray<[string, string, boolean]>): FlowDoc =>
    Ream.parse(
      buildDocxFromBody(runs.map(([n, t, b]) => `<w:p>${run(n, t, b)}</w:p>`).join(''), {
        stylesXml: STYLES,
        fontTableXml: FONT_TABLE,
      }),
    ).flow;
  /** Each line's text tokens, spaces too. */
  const lines = (flow: FlowDoc, layoutProfile?: LayoutProfile): Array<Array<TextToken>> =>
    layoutStyledDocument(flow.body, {
      registry: registries.get('arimo')!,
      registriesByFamily: registries,
      ...flowRenderOptions(flow),
      ...(layoutProfile ? { layoutProfile } : {}),
    })
      .pages.flatMap((page) => page.commands.filter((c): c is TextLineItem => c.type === 'line'))
      .map((l) => l.line.tokens.filter((t): t is TextToken => t.kind === 'text'));
  const width = (tokens: ReadonlyArray<TextToken>): number =>
    tokens.reduce((sum, t) => sum + t.widthPt, 0);
  // 12 pt text (STYLES): 40/2048 em is this many points a glyph.
  const wider = (12 * 40) / 2048;

  it('leaves the em space of a face with none as wide as the face it is drawn in sets it', () => {
    const text = `x${String.fromCodePoint(0x2003)}x`;
    const flow = flowOf([
      ['Century', text, true],
      ['Century', text, false],
      ['Lucida Console', text, true],
      ['Lucida Console', text, false],
    ]);
    const [century, centuryPlain, lucida, lucidaPlain] = lines(flow, 'word');
    const widened = (12 * 41) / 2048;
    // Century's own glyphs 41/2048 em wider, its em space Times New Roman's…
    expect(century!.map((t) => t.widthPt)).toEqual(
      centuryPlain!.map((t, i) => expect.closeTo(t.widthPt + (i === 1 ? 0 : widened), 6)),
    );
    // …Lucida Console's Cambria Math's, which Word widens too.
    expect(lucida!.map((t) => t.widthPt)).toEqual(
      lucidaPlain!.map((t) => expect.closeTo(t.widthPt + widened, 6)),
    );
  });

  it('sets a proportional face’s bold as Word makes it: its regular, each glyph wider, but the space', () => {
    const flow = flowOf([
      ['MS PGothic', 'Plain Plain', true],
      ['MS PGothic', 'Plain Plain', false],
      ['Gulim', 'Plain Plain', true],
      ['Arial', 'Plain Plain', true],
    ]);
    const [pgBold, pgPlain, gulim, arial] = lines(flow, 'word');
    const regular = registries.get('arimo')!.resolveByStyle(false, false).parsed.raw;
    const bold = registries.get('arimo')!.resolveByStyle(true, false).parsed.raw;
    // Word draws the face's own letters, stroked: not Arimo Bold's wider ones.
    expect([...pgBold!, ...gulim!].every((t) => t.font.parsed.raw === regular)).toBe(true);
    expect(arial!.every((t) => t.font.parsed.raw === bold)).toBe(true);
    const [word, space] = pgBold!;
    const [plainWord, plainSpace] = pgPlain!;
    expect(word!.widthPt).toBeCloseTo(plainWord!.widthPt + 5 * wider, 6);
    expect(space!.widthPt).toBeCloseTo(plainSpace!.widthPt, 6);
    expect(width(gulim!)).toBeCloseTo(width(pgPlain!) + 10 * wider, 6);
    // A face with a bold of its own sets it at that bold's widths.
    const [, , , arialDefault] = lines(flow);
    expect(width(arial!)).toBeCloseTo(width(arialDefault!), 6);
    // Word's alone: the default profile draws the substitute's bold.
    const [pgDefault] = lines(flow);
    expect(pgDefault!.every((t) => t.font.parsed.raw === bold)).toBe(true);
  });

  it('widens Han as Word draws it: in a face with no bold, or falling to MS Mincho', () => {
    const flow = flowOf([
      ['MS Gothic', '中文あ', true],
      ['MS Gothic', '中文あ', false],
      ['Arial', '中文あ', true],
      ['Yu Gothic', '中文あ', true],
    ]);
    const [gothicBold, plain, arial, yu] = lines(flow, 'word');
    // A half-width Gothic's Han and Kana, as its Latin…
    expect(width(gothicBold!)).toBeCloseTo(width(plain!) + 3 * wider, 6);
    // …a bold Arial run's, which Word draws in MS Mincho…
    expect(width(arial!)).toBeCloseTo(width(plain!) + 3 * wider, 6);
    // …but not Yu Gothic's, whose bold is its own.
    expect(width(yu!)).toBeCloseTo(width(plain!), 6);
    const [defaultBold] = lines(flow);
    expect(width(defaultBold!)).toBeCloseTo(width(plain!), 6);
  });
  it("draws the bold from the face's own program, under one width table", async () => {
    const runXml = (bold: boolean, text: string): string =>
      '<w:r><w:rPr><w:rFonts w:ascii="Century" w:hAnsi="Century"/>' +
      (bold ? '<w:b/>' : '') +
      `</w:rPr><w:t xml:space="preserve">${text}</w:t></w:r>`;
    const bytes = buildDocxFromBody(
      `<w:p>${runXml(false, 'Plain ')}${runXml(true, 'Bold')}</w:p>`,
      {
        stylesXml: STYLES,
      },
    );
    const pdf = await Ream.parse(bytes).convert('pdf', {
      fonts: { regular: font('Arimo-Regular') },
      layoutProfile: 'word',
    });
    // One program of the face, where Word's own bold of it was a second, its
    // widths wider than the program's.
    const text = new TextDecoder('latin1').decode(pdf);
    expect(text.match(/\/FontName \/[A-Z]{6}\+Arimo-Regular/gu)).toHaveLength(1);
    expect(new TextDecoder().decode(await Ream.parse(pdf).convert('md'))).toMatch(
      /^Plain \**Bold\**\n$/u,
    );
  });

  it('moves each glyph of the bold on by its widening, in the text state', () => {
    const face = parseTtf(font('Arimo-Regular'));
    const space = face.glyphForCodepoint(0x20);
    // Each glyph 40 units wider but the space, as Word's own bold widens it.
    const bold = {
      ...face,
      advanceWidths: face.advanceWidths.map((w, g) => (g === space ? w : w + 40)),
    };
    const hex = (ch: string): string =>
      face.glyphForCodepoint(ch.codePointAt(0)!).toString(16).padStart(4, '0').toUpperCase();
    // Drawn from the face's own program, under its widths: the character
    // spacing adds the 40 units to each glyph, and the space takes them back.
    const drawn = createFontMeasure(bold, false, face);
    expect(drawn.spacingUnits).toBe(40);
    expect(drawn.showText('a b')).toBe(`[<${hex('a')}${hex(' ')}> 19.53 <${hex('b')}>] TJ`);
    expect(drawn.pdfWidthForGid(face.glyphForCodepoint(0x61))).toBe(
      Math.round((face.advanceWidths[face.glyphForCodepoint(0x61)]! * 1000) / 2048),
    );
    // A widening under a squeeze is a fraction of a unit, the same for each.
    const squeezed = {
      ...face,
      advanceWidths: face.advanceWidths.map((w, g) => (g === space ? w : w + 40 / 1.0325)),
    };
    const under = createFontMeasure(squeezed, false, face);
    expect(under.spacingUnits).toBeCloseTo(40 / 1.0325, 9);
    expect(under.showText('ab')).toBe(`<${hex('a')}${hex('b')}> Tj`);
    // From a program of its own, nothing to make up.
    const own = createFontMeasure(bold, false);
    expect(own.spacingUnits).toBe(0);
    expect(own.showText('a b')).toBe(`<${hex('a')}${hex(' ')}${hex('b')}> Tj`);
  });
});

describe('a Lucida face, set as wide as Word sets it', () => {
  // fdo69649.docx's table of contents: a bold Lucida Sans Unicode entry, a
  // hanging indent whose stop the text passes, and a dotted right tab. Word's
  // face ends "Headin 2:" at 201.66 pt, past the indent's stop at 198, so the
  // tab reaches the right one and draws its leader; Arimo, a tenth narrower,
  // ended it short of the stop, and the tab stopped there.
  it('ends a table-of-contents entry past the indent’s stop, as Word does', () => {
    const flow = Ream.parse(
      buildDocxFromBody(
        '<w:p><w:pPr><w:tabs><w:tab w:val="right" w:leader="dot" w:pos="9000"/></w:tabs>' +
          '<w:ind w:left="1800" w:hanging="1080"/></w:pPr>' +
          '<w:r><w:rPr><w:rFonts w:ascii="Lucida Sans Unicode" w:hAnsi="Lucida Sans Unicode"/><w:b/></w:rPr>' +
          '<w:t>Headin 2:</w:t><w:tab/><w:t>2</w:t></w:r></w:p>',
        { stylesXml: STYLES, fontTableXml: FONT_TABLE },
      ),
    ).flow;
    for (const profile of ['word', undefined] as const) {
      const laid = layoutStyledDocument(flow.body, {
        registry: REGISTRIES.get('arimo')!,
        registriesByFamily: REGISTRIES,
        ...flowRenderOptions(flow),
        ...(profile ? { layoutProfile: profile } : {}),
      });
      const line = laid.pages[0]!.commands.find((c): c is TextLineItem => c.type === 'line')!;
      const tokens = line.line.tokens;
      const at = tokens.findIndex((t) => t.kind === 'text' && t.text === '2');
      const x = tokens.slice(0, at).reduce((sum, t) => sum + t.widthPt, 0);
      // The page number sits at the right tab (450 pt from the indent's start
      // at 36 pt, less its width), not at the hanging indent's 90 pt.
      expect(x, String(profile)).toBeGreaterThan(400);
      // …and its leader fills the way there and no further: its dots counted as
      // the stretched face draws them, not at the face's bare width.
      const tab = tokens[at - 1] as TextToken;
      expect(tab.text, String(profile)).toMatch(/^\.+$/u);
      const dot =
        tab.font.measure.textWidthPt('.', tab.fontSizePt) * (tab.synthetic?.widthScale ?? 1);
      expect(tab.synthetic?.widthScale, String(profile)).toBeGreaterThan(1);
      expect(tab.text.length * dot, String(profile)).toBeLessThanOrEqual(tab.widthPt);
      expect(tab.text.length * dot, String(profile)).toBeGreaterThan(tab.widthPt - dot);
    }
  });
});

// A face's missing glyph, where Word draws one: Word's PDFs leave it blank,
// as wide as the face's, though Arial's and SymbolMT's glyph is a box (our
// probes symbox1 and wsym1 to wsym3, 16.12). A symbol font's code pasted into
// Arial text, U+F0B7, is Arial's missing glyph, 0.75 em; Wingdings 2 has no
// glyph at FA, Wingdings 3 none at F1, and their missing glyph is half an em.
describe("under 'word', a face's missing glyph", () => {
  const table = '<w:font w:name="Arial"><w:family w:val="swiss"/></w:font>';

  it("is a text face's own for a symbol font's code it has no glyph for", () => {
    const flow = Ream.parse(docx([['Arial', 'a\uf0b7\uf0e8b']], table)).flow;
    const box = wordTokens(flow, 'word').find((t) => t.text.includes('\uf0b7'))!;
    expect(box.text).toBe('\uf0b7\uf0e8');
    expect(box.font.boxes).toBe(true);
    expect(box.widthPt).toBeCloseTo(2 * 0.75 * 12, 6);
    // Under any other profile nothing is a box.
    expect(wordTokens(flow).some((t) => t.font.boxes === true)).toBe(false);
  });

  it("is a text face's own for U+FFFD, unless Word's face has a glyph for it", () => {
    // Word draws U+FFFD in the run's face alone (our probes wsym3 and
    // symline1, 16.12): Arial's missing glyph, blank, 0.75 em; Cambria's,
    // 1348 of 2048 units, where Ream's stand-in's is 0.617; Georgia's, an em;
    // Verdana's own glyph, which it has. Ream drew Arimo's visible one.
    const flow = Ream.parse(
      docx(
        [
          ['Arial', 'a\ufffdb'],
          ['Cambria', 'c\ufffdd'],
          ['Georgia', 'e\ufffdf'],
          ['Verdana', 'g\ufffdh'],
        ],
        table,
      ),
    ).flow;
    const boxes = wordTokens(flow, 'word').filter((t) => t.font.boxes === true);
    expect(boxes.map((t) => t.text)).toEqual(['\ufffd', '\ufffd', '\ufffd']);
    expect(boxes.map((t) => t.widthPt / t.fontSizePt)).toEqual([
      expect.closeTo(0.75, 6),
      expect.closeTo(1348 / 2048, 6),
      expect.closeTo(1, 6),
    ]);
    // Under any other profile it is the stand-in's glyph.
    expect(wordTokens(flow, 'ream').some((t) => t.font.boxes === true)).toBe(false);
  });

  it('is half an em in Wingdings 2 and 3, at a byte they have no glyph at', () => {
    const flow = Ream.parse(
      docx(
        [
          ['Wingdings 2', 'ú'],
          ['Wingdings 3', 'ñ'],
        ],
        table,
      ),
    ).flow;
    const boxes = wordTokens(flow, 'word').filter((t) => t.font.boxes === true);
    expect(boxes.map((t) => t.text)).toEqual(['\uf0fa', '\uf0f1']);
    for (const t of boxes) expect(t.widthPt / t.fontSizePt).toBeCloseTo(0.5, 6);
  });

  it("is blank under 'ream' too in a symbol face, at its stand-in's width", () => {
    // Symbol's byte 94 is empty: Word draws a blank. Under 'ream' Arimo
    // stands in for Symbol, whose missing glyph is a box.
    const body =
      '<w:p><w:r><w:t>a</w:t><w:sym w:font="Symbol" w:char="F094"/><w:t>b</w:t></w:r></w:p>';
    const flow = Ream.parse(
      buildDocxFromBody(body, { stylesXml: STYLES, fontTableXml: table }),
    ).flow;
    const ream = wordTokens(flow, 'ream').filter((t) => t.font.boxes === true);
    expect(ream.map((t) => t.text)).toEqual(['\uf094']);
    expect(ream[0]!.widthPt / ream[0]!.fontSizePt).toBeCloseTo(0.75, 6);
    const word = wordTokens(flow, 'word').filter((t) => t.font.boxes === true);
    expect(word[0]!.widthPt / word[0]!.fontSizePt).toBeCloseTo(1229 / 2048, 6);
  });

  it("is Symbol's own, 0.6 em, for a w:sym no code page holds", () => {
    const body =
      '<w:p><w:r><w:t>a</w:t><w:sym w:font="Symbol" w:char="2192"/>' +
      '<w:sym w:font="Symbol" w:char="2022"/><w:t>b</w:t></w:r></w:p>';
    const flow = Ream.parse(
      buildDocxFromBody(body, { stylesXml: STYLES, fontTableXml: table }),
    ).flow;
    const boxes = wordTokens(flow, 'word').filter((t) => t.font.boxes === true);
    expect(boxes.map((t) => t.text)).toEqual(['\ufffd', '\uf095']);
    for (const t of boxes) expect(t.widthPt / t.fontSizePt).toBeCloseTo(1229 / 2048, 6);
  });

  it("is a picture face's own for a w:sym it cannot draw", () => {
    const body =
      '<w:p><w:r><w:t>a</w:t><w:sym w:font="Wingdings" w:char="2192"/>' +
      '<w:sym w:font="Webdings" w:char="F07F"/><w:t>b</w:t></w:r></w:p>';
    const flow = Ream.parse(
      buildDocxFromBody(body, { stylesXml: STYLES, fontTableXml: table }),
    ).flow;
    const boxes = wordTokens(flow, 'word').filter((t) => t.text === '\ufffd');
    expect(boxes).toHaveLength(2);
    for (const t of boxes) {
      expect(t.font.boxes).toBe(true);
      expect(t.widthPt / t.fontSizePt).toBeCloseTo(0.5, 6);
    }
  });

  it('reads as U+FFFD in the text layer, in a text face and a symbol face alike', async () => {
    const bytes = docx(
      [
        ['Arial', 'a\uf0e8b'],
        ['Wingdings 2', 'ú'],
      ],
      table,
    );
    const pdf = await Ream.parse(bytes).convert('pdf', {
      fonts: { regular: font('Arimo-Regular') },
      layoutProfile: 'word',
    });
    // Both boxes are U+FFFD, as Word's PDF reads them (our probe wsym3,
    // 16.12); read back, it is a glyph no character stands for, and is left
    // out. Ream read U+F0E8 as è, the byte's character in code page 1252, and
    // Wingdings 2's empty FA as ú.
    const text = new TextDecoder('latin1').decode(pdf);
    expect(text.match(/\/ActualText <FEFFFFFD>/gu)).toHaveLength(2);
    const md = new TextDecoder().decode(await Ream.parse(pdf).convert('md'));
    expect(md).not.toContain('è');
    expect(md).not.toContain('ú');
  });
});
