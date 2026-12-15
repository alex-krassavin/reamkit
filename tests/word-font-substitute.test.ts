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
import type { FamilyKey } from '@/core/fonts';
import type { FontAnswer, FontProvider } from '@/core/fonts/provider';
import type { FlowDoc } from '@/core/ir/flow';
import type { TextLineItem, TextToken } from '@/layout/page-doc';
import type { LayoutProfile } from '@/layout/styled-layout';
import type { WordFontEntry } from '@/core/fonts/word-substitute';
import { Ream } from '@/core/converter/ream';
import { flowAsTypeset, flowRenderOptions } from '@/core/converter/project';
import { FontRegistry } from '@/core/font';
import { NO_FONT, remoteFontProvider } from '@/core/fonts/provider';
import { namesWithOwnFaces } from '@/core/fonts/chain-faces';
import { familiesInFlow } from '@/core/fonts/families';
import { wordHasFont, wordSubstituteFont } from '@/core/fonts/word-substitute';
import { detectDocxFamilyKeys } from '@/word/docx-to-pdf';
import { layoutStyledDocument } from '@/layout/styled-layout';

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
    ['GB2312 with a sans alternative', entry('swiss', 'Verdana', '86'), undefined],
    ['Shift-JIS with a monospaced alternative', entry('modern', 'Courier New', '80'), undefined],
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
  ])('sets a font Word lacks by its %s entry in a face of its script', (_what, e, face) => {
    expect(pick('Kelvane', e)).toBe(face);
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
    expect(pick('Georgia Italic')).toBe('Cambria');
    expect(pick('Calibri Italic', entry('swiss'))).toBe('Calibri');
    expect(pick('Garamond Bold', entry('roman', 'Garamond'))).toBe('Garamond');
    expect(pick('Heiti SC', entry('swiss'))).toBe('Calibri');
    expect(pick('Futura Bold')).toBe('Century Gothic');
    expect(pick('PT Sans Bold')).toBe('Arial');
    expect(pick('Skia Regular')).toBe('Verdana');
    expect(pick('Times')).toBe('Times New Roman');
    expect(pick('Courier')).toBe('Courier New');
    // A cloud font's face name is still its upright face.
    expect(pick('Segoe UI Bold')).toBe('Segoe UI');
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

/** The family a token is drawn in, by its stand-in. */
function familyOfToken(t: TextToken): string {
  for (const [key, reg] of REGISTRIES)
    if (reg.resolveByStyle(false, false).parsed === t.font.parsed) return key;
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
      ['rain', 'tinos'],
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
      'arimo',
      'cousine',
      'arimo',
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
      'tinos',
    ]);
    expect([...familiesInFlow(flowAsTypeset(flow, undefined))]).toEqual(['arimo']);
    expect([...detectDocxFamilyKeys(bytes, 'word')].sort()).toEqual([
      'arimo',
      'caladea',
      'carlito',
      'tinos',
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
