// Faces Word for Mac has that carry no Latin letters (Geeza Pro, Al Bayan,
// Arial Hebrew, the Noto faces of other scripts): Word draws what such a face
// lacks, its letters and the digits and punctuation it lacks too, in Cambria,
// Calibri or Calibri Light by the name, on that face's line, the run's bold
// and italic kept (our probes nolatin1 to nolatin4, 16.12). Ream drew them in
// its fallback, Arimo, on Arimo's line. Such a face's own script Word sets on
// one line a face, whichever face draws it (nolines1, 16.12); Ream stood it on
// the line of the face that drew it. MT Extra stands at 0.8 of an em above
// and 0.5 below, Marlett at its hhea line and nothing below (symline2, 16.12).
import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import type { SubstituteKey } from '@/core/fonts';
import type { TextLineItem, TextToken } from '@/layout/page-doc';
import { Ream } from '@/core/converter/ream';
import { flowRenderOptions } from '@/core/converter/project';
import { FontRegistry } from '@/core/font';
import { familyNamesInFlow } from '@/core/fonts/families';
import { wordLatinFrom, wordLatinFromFace } from '@/core/fonts/word-bold';
import { layoutStyledDocument } from '@/layout/styled-layout';

const cp = (c: string): number => c.codePointAt(0) ?? 0;

const ARIMO = FontRegistry.fromBytes({
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Arimo-Regular.ttf')),
});
const registries = new Map<SubstituteKey, FontRegistry>([
  ['arimo', ARIMO],
  [
    'caladea',
    FontRegistry.fromBytes({
      regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Caladea-subset.ttf')),
    }),
  ],
]);

const STYLES =
  '<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/>' +
  '<w:sz w:val="24"/><w:szCs w:val="24"/><w:lang w:val="en-US"/></w:rPr></w:rPrDefault>' +
  '<w:pPrDefault><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr></w:pPrDefault>' +
  '</w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>';

/**
 * Three 12 pt paragraphs of `text` in a run that names `face`: the step
 * between their baselines, and the PostScript name of the face each token of
 * the first is drawn in.
 */
const lay = (
  face: string,
  text: string,
  word = true,
): { step: number; faces: Array<[string, string]> } => {
  const p =
    `<w:p><w:r><w:rPr><w:rFonts w:ascii="${face}" w:hAnsi="${face}"/></w:rPr>` +
    `<w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
  const flow = Ream.parse(buildDocxFromBody(p + p + p, { stylesXml: STYLES })).flow;
  const lines = layoutStyledDocument(flow.body, {
    registry: ARIMO,
    registriesByFamily: registries,
    ...flowRenderOptions(flow),
    ...(word ? { layoutProfile: 'word' as const } : {}),
  }).pages[0]!.commands.filter((c): c is TextLineItem => c.type === 'line');
  const faces = lines[0]!.line.tokens.filter(
    (t): t is TextToken => t.kind === 'text' && !t.isSpace,
  );
  return {
    step: lines[1]!.baselineY - lines[0]!.baselineY,
    faces: faces.map((t) => [t.text, t.font.parsed.postScriptName]),
  };
};

describe('a face Word has without Latin letters, as Word for Mac sets it', () => {
  it('lends what it lacks to Cambria, Calibri or Calibri Light, by the name', () => {
    expect(wordLatinFrom('Geeza Pro', cp('x'))).toBe('Cambria');
    expect(wordLatinFrom('geeza pro', cp('0'))).toBe('Cambria');
    expect(wordLatinFrom('Al Bayan', cp('a'))).toBe('Cambria');
    expect(wordLatinFrom('Noto Sans Javanese', cp('x'))).toBe('Calibri');
    expect(wordLatinFrom('Noto Sans Myanmar Light', cp('x'))).toBe('Calibri Light');
    // A name Word lacks sets all of it in Cambria, its space too.
    expect(wordLatinFrom('Noto Sans Armenian', cp(' '))).toBe('Cambria');
  });

  it("keeps what the face has, and what Word's rule does not judge", () => {
    expect(wordLatinFrom('Geeza Pro', cp('.'))).toBeUndefined();
    expect(wordLatinFrom('Geeza Pro', cp(' '))).toBeUndefined();
    expect(wordLatinFrom('Arial Hebrew', cp('0'))).toBeUndefined();
    expect(wordLatinFrom('Geeza Pro', 0x628)).toBeUndefined();
    expect(wordLatinFrom('Arial', cp('x'))).toBeUndefined();
    expect(wordLatinFrom(undefined, cp('x'))).toBeUndefined();
  });

  it('asks for the face it lends to, beside its own', () => {
    expect(wordLatinFromFace('Geeza Pro')).toBe('Cambria');
    expect(wordLatinFromFace('Arial')).toBeUndefined();
    const flow = Ream.parse(
      buildDocxFromBody(
        '<w:p><w:r><w:rPr><w:rFonts w:ascii="Geeza Pro" w:hAnsi="Geeza Pro"/></w:rPr><w:t>x</w:t></w:r></w:p>',
        { stylesXml: STYLES },
      ),
    ).flow;
    expect([...familyNamesInFlow(flow)]).toContain('Cambria');
  });

  it("draws the letters in Cambria's stand-in, on Cambria's line, and its own full stop on its", () => {
    // Our probe nolatin2 (16.12): Geeza Pro's `x` row stands on Cambria's
    // line; its full stop's, which Geeza Pro draws, on Geeza Pro's, 2096
    // over 689 (12.21 and 3.96 pt at 12 pt).
    const { step, faces } = lay('Geeza Pro', 'xa.');
    expect(faces).toEqual([
      ['xa', 'Caladea-Regular'],
      ['.', 'Arimo-Regular'],
    ]);
    expect(step).toBeCloseTo((12 * (2096 + 689)) / 2048, 6);
    expect(lay('Geeza Pro', 'xa').step).toBeCloseTo((12 * (1946 + 455)) / 2048, 2);
  });

  it("keeps the 'ream' profile's faces", () => {
    const { faces } = lay('Geeza Pro', 'xa.', false);
    expect(faces.map(([, face]) => face)).toEqual(['Arimo-Regular']);
  });

  it('stands its own script on the line Word sets it at, whatever face draws it', () => {
    // Our probe nolines1 (16.12): rows of each such face's script at 36 pt
    // between Aptos rows. Arial Hebrew's Hebrew stands at 1499 over 686, not
    // at its hhea 1610 over 571, and here Arimo draws it, whose line Ream
    // took (13.41 pt at 12 pt); Devanagari MT's at 1895 over 1395, which
    // Arimo has no glyph of.
    const hebrew = String.fromCodePoint(0x5e9, 0x5dc, 0x5d5, 0x5dd);
    const he = lay('Arial Hebrew', hebrew);
    expect(he.faces.map(([, face]) => face)).toEqual(['Arimo-Regular']);
    expect(he.step).toBeCloseTo((12 * (1499 + 686)) / 2048, 6);
    const devanagari = String.fromCodePoint(0x915, 0x92e, 0x932);
    expect(lay('Devanagari MT', devanagari).step).toBeCloseTo((12 * (1895 + 1395)) / 2048, 6);
  });

  it('keeps its Latin on the line of the face Word draws it in', () => {
    // Al Tarikh's Arabic stands at 1130 over 918, lower than Cambria's line:
    // the line of the two is Cambria's above and Al Tarikh's below.
    const arabic = String.fromCodePoint(0x628, 0x627, 0x628);
    expect(lay('Al Tarikh', `x ${arabic}`).step).toBeCloseTo((12 * (1946 + 918)) / 2048, 6);
  });
});

describe("a symbol face's line, as Word for Mac sets it", () => {
  it('stands MT Extra at 0.8 of an em above and 0.5 below', () => {
    expect(lay('MT Extra', 'x').step).toBeCloseTo((12 * (1638 + 1024)) / 2048, 2);
  });

  it('stands Marlett at its hhea line, nothing below', () => {
    expect(lay('Marlett', 'x').step).toBeCloseTo((12 * 1920) / 2048, 2);
  });
});
