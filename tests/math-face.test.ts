// The mathematical characters the Latin substitutes lack — ∈ ∀ ⟨ ⨁ — were a
// box in every one of them. Word draws them in Cambria Math, and Noto Sans
// Math, fetched as the faces of other writing systems are, stands in for it.

import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import { buildXlsx } from './fixtures/build-xlsx';
import type { FetchLike, SubstituteKey } from '@/core/fonts';
import type { TextLineItem, TextToken } from '@/layout/page-doc';
import type { LayoutProfile } from '@/layout/styled-layout';
import { Ream } from '@/core/converter/ream';
import { flowRenderOptions } from '@/core/converter/project';
import { FontRegistry } from '@/core/font';
import { buildTrueType } from '@/core/font/ttf-build';
import { clearFontCache } from '@/core/fonts';
import { scriptForCodepoint, scriptsInFlow } from '@/core/fonts/scripts';
import { layoutStyledDocument } from '@/layout/styled-layout';

const ELEMENT = 0x2208; // ∈
const FOR_ALL = 0x2200; // ∀
const ANGLE = 0x27e8; // ⟨
const CIRCLED_PLUS = 0x2a01; // ⨁
const WHITE_CURLY = 0x2983; // ⦃
const ch = (cp: number): string => String.fromCodePoint(cp);

/** Noto Sans Math as far as these tests need it: ∈ on its own tall line. */
const MATH = buildTrueType({
  family: 'Test Math',
  bold: false,
  italic: false,
  postScriptName: 'TestMath',
  glyphs: [
    { codePoints: [0x20], outline: [], advance: 250 },
    {
      codePoints: [ELEMENT],
      outline: [
        { op: 'move', x: 50, y: 0 },
        { op: 'line', x: 650, y: 0 },
        { op: 'line', x: 650, y: 600 },
        { op: 'close' },
      ],
      advance: 699,
    },
  ],
  ascent: 1069,
  descent: -423,
  fsType: 0,
});
const roboto = new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf'));

describe('the mathematical characters', () => {
  it('are sent to the math face, block by block', () => {
    for (const cp of [ELEMENT, FOR_ALL, ANGLE, CIRCLED_PLUS, WHITE_CURLY, 0x27f6, 0x2934]) {
      expect(scriptForCodepoint(cp), cp.toString(16)).toBe('math');
    }
  });

  it('fetch it only for what the Latin faces lack', () => {
    const asked = (text: string): ReadonlySet<string> =>
      scriptsInFlow(Ream.parse(buildXlsx([[text]])).flow).scripts;
    // A minus sign, ≤ and ∑ are in Arimo, Tinos, Cousine and Carlito alike…
    expect(asked(`x ${ch(0x2212)} y ${ch(0x2264)} ${ch(0x2211)}`).has('math')).toBe(false);
    // …∈ and ⟨ in none of them.
    expect(asked(`x ${ch(ELEMENT)} y`).has('math')).toBe(true);
    expect(asked(`${ch(ANGLE)}x${ch(0x27e9)}`).has('math')).toBe(true);
  });

  it('are drawn from Noto Sans Math, fetched once', async () => {
    clearFontCache();
    const asked: Array<string> = [];
    const fontFetch: FetchLike = (url) => {
      asked.push(url.split('/').pop() ?? url);
      const face = url.includes('NotoSansMath') ? MATH : roboto;
      return Promise.resolve({ ok: true, arrayBuffer: () => Promise.resolve(face.slice().buffer) });
    };
    const pdf = await Ream.parse(buildXlsx([[`x ${ch(ELEMENT)} y`]])).convert('pdf', { fontFetch });
    clearFontCache();
    expect(asked.filter((f) => f.startsWith('NotoSansMath'))).toEqual([
      'NotoSansMath_400Regular.ttf',
    ]);
    expect(new TextDecoder('latin1').decode(pdf)).toContain('+TestMath');
  });

  // Arimo for Arial, and the stand-in for Cambria Math.
  const registries = new Map<SubstituteKey, FontRegistry>([
    [
      'arimo',
      FontRegistry.fromBytes({
        regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Arimo-Regular.ttf')),
      }),
    ],
    ['math', FontRegistry.fromBytes({ regular: MATH })],
  ]);
  /** One 12 pt Arial paragraph per [text, bold]; each line's height and text tokens. */
  const lines = (
    paragraphs: ReadonlyArray<[string, boolean]>,
    layoutProfile?: LayoutProfile,
  ): Array<{ height: number | undefined; tokens: Array<TextToken> }> => {
    const body = paragraphs
      .map(
        ([text, bold]) =>
          `<w:p><w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/>${bold ? '<w:b/>' : ''}` +
          `<w:sz w:val="24"/></w:rPr><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`,
      )
      .join('');
    const flow = Ream.parse(buildDocxFromBody(body)).flow;
    return layoutStyledDocument(flow.body, {
      registry: registries.get('arimo')!,
      registriesByFamily: registries,
      ...flowRenderOptions(flow),
      ...(layoutProfile ? { layoutProfile } : {}),
    })
      .pages.flatMap((page) => page.commands.filter((c): c is TextLineItem => c.type === 'line'))
      .map((l) => ({
        height: l.line.metricHeightPt,
        tokens: l.line.tokens.filter((t): t is TextToken => t.kind === 'text'),
      }));
  };

  it("stand on Cambria Math's line under 'word', not on the stand-in's", () => {
    const [plain, math] = lines(
      [
        ['xa ax', false],
        [`xa${ch(ELEMENT)}ax`, false],
      ],
      'word',
    );
    // Arial's line is 1854 + 67 over 434; Cambria Math's 1946 over 455, which
    // Word's line takes where it draws ∈ (Word for Mac: Arial's grows, never by
    // the 1.49 em Noto Sans Math stands).
    expect(plain!.height).toBeCloseTo((12 * (1854 + 67 + 434)) / 2048, 6);
    expect(math!.height).toBeCloseTo((12 * (1946 + 455)) / 2048, 6);
    const element = math!.tokens.find((t) => t.text.includes(ch(ELEMENT)));
    const stand = registries.get('math')!.resolveByStyle(false, false).parsed.raw;
    expect(element?.font.parsed.raw).toBe(stand);
  });

  it("are widened as Word's own bold of Cambria Math, which has none", () => {
    const element = (bold: boolean): TextToken =>
      lines([[ch(ELEMENT), bold]], 'word')[0]!.tokens.find((t) => t.text === ch(ELEMENT))!;
    // Word: 7.477 pt plain, 7.717 bold at 12 pt — 41/2048 em wider.
    expect(element(true).widthPt).toBeCloseTo(element(false).widthPt + (12 * 41) / 2048, 6);
    // The default profile strokes it, no wider.
    const [plainDefault] = lines([[ch(ELEMENT), false]]);
    const [boldDefault] = lines([[ch(ELEMENT), true]]);
    expect(boldDefault!.tokens[0]!.widthPt).toBeCloseTo(plainDefault!.tokens[0]!.widthPt, 6);
  });
});
