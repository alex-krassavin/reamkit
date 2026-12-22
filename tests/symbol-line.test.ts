// A w:sym in a symbol face (Wingdings' ●, Symbol's α) is a character Word
// draws in that face, on that face's line: three rows of Wingdings' ● in a
// Calibri run step 13.20 to 13.44 pt at 12 pt in Word for Mac's PDF of our
// probe symline1, Wingdings' line, as rows of the same characters typed in
// Wingdings do (16.12). Ream read the character as Unicode in the run's own
// faces and stood it on Calibri's line, 14.65.

import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import type { SubstituteKey } from '@/core/fonts';
import type { TextLineItem, TextToken } from '@/layout/page-doc';
import { Ream } from '@/core/converter/ream';
import { flowRenderOptions } from '@/core/converter/project';
import { FontRegistry } from '@/core/font';
import { buildTrueType } from '@/core/font/ttf-build';
import { wordEmojiStretches, wordFaceHasArrow } from '@/core/fonts/word-bold';
import { layoutStyledDocument } from '@/layout/styled-layout';

const ARIMO = FontRegistry.fromBytes({
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Arimo-Regular.ttf')),
});

const STYLES =
  '<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/>' +
  '<w:sz w:val="24"/><w:szCs w:val="24"/><w:lang w:val="en-US"/></w:rPr></w:rPrDefault>' +
  '<w:pPrDefault><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr></w:pPrDefault>' +
  '</w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>';

/** Three paragraphs of a Calibri run holding `w:sym`s of `font` at `codes`. */
const symbols = (font: string, codes: ReadonlyArray<string>): Uint8Array => {
  const p =
    '<w:p><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/></w:rPr>' +
    codes.map((c) => `<w:sym w:font="${font}" w:char="${c}"/>`).join('') +
    '</w:r></w:p>';
  return buildDocxFromBody(p + p + p, { stylesXml: STYLES });
};

/** The step between the first two baselines, and the tokens of the first line. */
const lay = (
  bytes: Uint8Array,
  profile: 'word' | 'ream',
): { step: number; tokens: Array<TextToken> } => {
  const flow = Ream.parse(bytes).flow;
  const lines = layoutStyledDocument(flow.body, {
    registry: ARIMO,
    ...flowRenderOptions(flow),
    layoutProfile: profile,
  }).pages[0]!.commands.filter((c): c is TextLineItem => c.type === 'line');
  const tokens = lines[0]!.line.tokens.filter((t): t is TextToken => t.kind === 'text');
  return { step: lines[1]!.baselineY - lines[0]!.baselineY, tokens };
};

describe("a w:sym in a symbol face, on that face's line", () => {
  it("stands on Wingdings' line, and on Webdings', under either profile", () => {
    for (const profile of ['word', 'ream'] as const) {
      const wingdings = lay(symbols('Wingdings', ['F041', 'F06C', 'F0A7']), profile);
      expect(wingdings.step, profile).toBeCloseTo((12 * (1841 + 432)) / 2048, 6);
      const webdings = lay(symbols('Webdings', ['F041', 'F06C', 'F0A7']), profile);
      expect(webdings.step, profile).toBeCloseTo((12 * (1638 + 410)) / 2048, 6);
    }
  });

  it("is its own font's character in a run hinted eastAsia", () => {
    // Our probe hintline1 (16.12): Wingdings' smiley and Arial's arrow, each a
    // w:sym in an Arial run hinted eastAsia, stood in Wingdings and Arial, on
    // their lines (13.20 to 13.44 and 13.92 pt at 12 pt); the hint moved the
    // arrow typed beside them to MS Mincho (15.60).
    const hinted = (font: string, code: string): Uint8Array => {
      const p =
        '<w:p><w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:eastAsia="Arial" ' +
        `w:cs="Arial" w:hint="eastAsia"/></w:rPr><w:sym w:font="${font}" w:char="${code}"/></w:r></w:p>`;
      return buildDocxFromBody(p + p + p, { stylesXml: STYLES });
    };
    for (const profile of ['word', 'ream'] as const) {
      const wingdings = lay(hinted('Wingdings', 'F04A'), profile);
      expect(wingdings.step, profile).toBeCloseTo((12 * (1841 + 432)) / 2048, 6);
      const arial = lay(hinted('Arial', '2192'), profile);
      expect(arial.step, profile).toBeCloseTo((12 * (1854 + 434 + 67)) / 2048, 6);
    }
  });

  it('keeps the faces the run names in the document', () => {
    const run = Ream.parse(symbols('Wingdings', ['F06C'])).flow.body[0]!;
    expect(run.kind).toBe('paragraph');
    if (run.kind !== 'paragraph') return;
    const [first] = run.paragraph.runs;
    expect(first?.properties.fontFamily?.ascii).toBe('Calibri');
    expect(first?.symbolFont).toBe('Wingdings');
  });

  it("draws Symbol's arrow at byte AB as Symbol's, not as an emoji", () => {
    // ↔ is an emoji arrow where the face lacks it or what follows it, on
    // Apple Color Emoji's line (15.75 pt at 12 pt); Symbol's is the glyph at
    // its byte, on its line, whatever stands after it.
    for (const face of ['Symbol', 'Wingdings']) {
      expect(wordFaceHasArrow(face, 0x2194, false, false)).toBe(true);
      expect(
        wordEmojiStretches(
          '\u2194\u2196',
          () => face,
          false,
          false,
          () => true,
        ).size,
      ).toBe(0);
    }
    const { tokens, step } = lay(symbols('Symbol', ['F0AB']), 'word');
    expect(tokens.some((t) => t.text.includes(String.fromCodePoint(0x2194)))).toBe(true);
    expect(step).toBeCloseTo((12 * (2059 + 450)) / 2048, 6);
  });
});

describe("a symbol face's character Ream draws in its math face", () => {
  // Noto Sans Math as far as these tests need it: ⦸, on a line of two ems.
  const MATH = FontRegistry.fromBytes({
    regular: buildTrueType({
      family: 'Test Math',
      bold: false,
      italic: false,
      postScriptName: 'TestMath',
      glyphs: [
        { codePoints: [0x20], outline: [], advance: 260 },
        {
          codePoints: [0x29b8],
          outline: [
            { op: 'move' as const, x: 100, y: 0 },
            { op: 'line' as const, x: 600, y: 0 },
            { op: 'line' as const, x: 600, y: 600 },
            { op: 'close' as const },
          ],
          advance: 700,
        },
      ],
      ascent: 1500,
      descent: -500,
      fsType: 0,
    }),
  });
  const registriesByFamily = new Map<SubstituteKey, FontRegistry>([
    ['arimo', ARIMO],
    ['math', MATH],
  ]);
  const step = (p: string): { step: number; text: string } => {
    const flow = Ream.parse(buildDocxFromBody(p + p + p, { stylesXml: STYLES })).flow;
    const lines = layoutStyledDocument(flow.body, {
      registry: ARIMO,
      registriesByFamily,
      ...flowRenderOptions(flow),
      layoutProfile: 'word',
    }).pages[0]!.commands.filter((c): c is TextLineItem => c.type === 'line');
    const text = lines[0]!.line.tokens
      .filter((t): t is TextToken => t.kind === 'text')
      .map((t) => t.text)
      .join('');
    return { step: lines[1]!.baselineY - lines[0]!.baselineY, text };
  };

  it("stands on the symbol face's line, not Cambria Math's (probe symline2)", () => {
    // Webdings' `x` is ⦸ to Word, drawn in Webdings at its 1638 over 410;
    // Ream draws it in its math face, and stood it at Cambria Math's 1946
    // over 455, 14.07 pt at 12 pt.
    const ring = String.fromCodePoint(0x29b8);
    const typed = step(
      '<w:p><w:r><w:rPr><w:rFonts w:ascii="Webdings" w:hAnsi="Webdings"/></w:rPr><w:t>x</w:t></w:r></w:p>',
    );
    expect(typed.text).toBe(ring);
    expect(typed.step).toBeCloseTo((12 * (1638 + 410)) / 2048, 6);
    const sym = step(
      '<w:p><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/></w:rPr><w:sym w:font="Webdings" w:char="F078"/></w:r></w:p>',
    );
    expect(sym.text).toBe(ring);
    expect(sym.step).toBeCloseTo((12 * (1638 + 410)) / 2048, 6);
  });

  it("leaves a mathematical character a text face lacks on Cambria Math's line", () => {
    const ring = String.fromCodePoint(0x29b8);
    const { step: s } = step(
      `<w:p><w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/></w:rPr><w:t>${ring}</w:t></w:r></w:p>`,
    );
    expect(s).toBeCloseTo((12 * (1946 + 455)) / 2048, 6);
  });
});
