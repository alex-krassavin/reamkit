// §17.8.3 — a font Word for Mac does not have is set in a face the document's
// font table picks. Measured in Word for Mac 16 on our own probes, by where ten
// letters at 20 pt put the word after them: no entry → Cambria; an entry's
// w:altName → that face, when Word has it; else w:family roman → Cambria and
// every other family (swiss, modern, script, decorative, auto, none) →
// Calibri; w:panose1 and w:pitch change nothing. A few names Word reads as its
// own fonts before any of that (Tms Rmn → Times New Roman, Helv → Arial).
//
// Under layoutProfile 'word' Ream set every such name in its sans default, so a
// document whose roman face neither Ream nor Word had came out in Arimo where
// Word sets it in Cambria, a narrower face of other widths and other breaks.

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
    wordSubstituteFont(
      name,
      new Map(e === undefined ? [] : [[name.toLowerCase(), e]]),
      (n) => own || wordHasFont(n),
    );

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

  it('takes the alternative name when Word has that face, and passes over one it lacks', () => {
    expect(pick('Kelvane', entry('swiss', 'Georgia'))).toBe('Georgia');
    expect(pick('Kelvane', entry('roman', 'Arial'))).toBe('Arial');
    expect(pick('Kelvane', entry('roman', 'Nowhere'))).toBe('Cambria');
    expect(pick('Kelvane', entry('swiss', ''))).toBe('Calibri');
    // A list is no alternative to Word, nor a name it would read as its own.
    expect(pick('Kelvane', entry('swiss', 'Georgia,Arial'))).toBe('Calibri');
    expect(pick('Kelvane', entry('swiss', 'Tms Rmn'))).toBe('Calibri');
  });

  it('reads the names Word takes for its own fonts first, whatever the entry says', () => {
    expect(pick('Tms Rmn', entry('swiss', 'Georgia'))).toBe('Times New Roman');
    expect(pick('Thorndale')).toBe('Times New Roman');
    expect(pick('Helv', entry('roman'))).toBe('Arial');
    expect(pick('Segoe')).toBe('Segoe UI');
    expect(pick('System')).toBe('Calibri');
  });

  it('applies the family only to a Latin, Greek, Cyrillic or central European character set', () => {
    expect(pick('Kelvane', entry('swiss', undefined, 'CC'))).toBe('Calibri');
    expect(pick('Kelvane', entry('roman', undefined, 'CC'))).toBe('Cambria');
    expect(pick('Kelvane', entry('swiss', undefined, 'A1'))).toBe('Calibri');
    expect(pick('Kelvane', entry('roman', undefined, '4D'))).toBe('Cambria');
    expect(pick('Kelvane', entry('swiss', undefined, 'EE'))).toBe('Calibri');
    // Word sets these in a face of their script, which Ream does not model.
    expect(pick('Kelvane', entry('swiss', undefined, '80'))).toBeUndefined();
    expect(pick('Kelvane', entry('roman', undefined, 'B1'))).toBeUndefined();
  });

  it('leaves a font Word has, Ream knows, or the caller has a face for', () => {
    // Castellar and Algerian are Office cloud fonts Word drew in their own faces.
    for (const name of [
      'Arial',
      'Aptos',
      'Wingdings',
      'Symbol',
      'Segoe UI',
      'Liberation Mono',
      'Castellar',
      'Algerian',
    ])
      expect(pick(name, entry('roman'))).toBeUndefined();
    expect(pick('Kelvane', entry('roman'), true)).toBeUndefined();
    expect(pick('新細明體', entry('roman'))).toBeUndefined();
    expect(pick('  ', entry('roman'))).toBeUndefined();
  });
});

// A stand-in per substitute, each a face of its own, so the face a token is
// drawn in says which family drew it.
const STAND_INS = {
  arimo: font('Arimo-Regular'),
  carlito: font('Roboto-Bold'),
  caladea: font('Caladea-subset'),
  tinos: font('Roboto-Italic'),
} as const;
const REGISTRIES = new Map<FamilyKey, FontRegistry>(
  (Object.keys(STAND_INS) as Array<keyof typeof STAND_INS>).map((k) => [
    k,
    FontRegistry.fromBytes({ regular: STAND_INS[k] }),
  ]),
);

/** Each word-bearing token of the laid-out document, and the family drawing it. */
function faces(flow: FlowDoc, layoutProfile?: LayoutProfile): Array<[string, string]> {
  const laid = layoutStyledDocument(flow.body, {
    registry: REGISTRIES.get('arimo')!,
    registriesByFamily: REGISTRIES,
    ...flowRenderOptions(flow),
    ...(layoutProfile ? { layoutProfile } : {}),
  });
  const familyOf = (t: TextToken): string => {
    for (const [key, reg] of REGISTRIES)
      if (reg.resolveByStyle(false, false).parsed === t.font.parsed) return key;
    return '?';
  };
  return laid.pages
    .flatMap((page) => page.commands.filter((c): c is TextLineItem => c.type === 'line'))
    .flatMap((l) => l.line.tokens)
    .filter((t): t is TextToken => t.kind === 'text' && !t.isSpace && t.text.trim() !== '')
    .map((t) => [t.text, familyOf(t)]);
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
