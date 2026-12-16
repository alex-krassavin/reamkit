// The emoji arrows (↔ ↕ ↖ ↗ ↘ ↙ ↩ ↪), which Word for Mac draws in Apple Color
// Emoji, an em wide and on that face's line (1.3125 of the size), where the
// run's face has not all eight: Arial's ↔ and ↕ too, and Cambria Bold's, but
// not regular Cambria's, Menlo's or MS Gothic's (our probes arrows1 and
// emoji1, 16.12). Ream set them at its stand-ins' widths, Arimo's ↕ half an
// em, on the run's line.

import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import type { SubstituteKey } from '@/core/fonts';
import type { TextLineItem, TextToken } from '@/layout/page-doc';
import { Ream } from '@/core/converter/ream';
import { flowRenderOptions } from '@/core/converter/project';
import { FontRegistry } from '@/core/font';
import { buildTrueType } from '@/core/font/ttf-build';
import { wordDrawsEmoji } from '@/core/fonts/word-bold';
import { layoutStyledDocument } from '@/layout/styled-layout';

const UP_DOWN = String.fromCodePoint(0x2195); // ↕, half an em in Arimo
const NORTH_WEST = String.fromCodePoint(0x2196); // ↖, which Arimo has not

const square = [
  { op: 'move' as const, x: 50, y: 0 },
  { op: 'line' as const, x: 650, y: 0 },
  { op: 'line' as const, x: 650, y: 600 },
  { op: 'close' as const },
];
/** Noto Sans Symbols as far as these tests need it: ↖, 700 units of 1000. */
const SYMBOLS = buildTrueType({
  family: 'Test Symbols',
  bold: false,
  italic: false,
  postScriptName: 'TestSymbols',
  glyphs: [
    { codePoints: [0x20], outline: [], advance: 260 },
    { codePoints: [0x2196], outline: square, advance: 700 },
  ],
  ascent: 900,
  descent: -300,
  fsType: 0,
});

/** Noto Sans Math as far as these tests need it: ↩, 900 units of 1000, two em tall. */
const MATH = buildTrueType({
  family: 'Test Math',
  bold: false,
  italic: false,
  postScriptName: 'TestMath',
  glyphs: [
    { codePoints: [0x20], outline: [], advance: 260 },
    { codePoints: [0x21a9], outline: square, advance: 900 },
  ],
  ascent: 1500,
  descent: -500,
  fsType: 0,
});

const ARIMO = FontRegistry.fromBytes({
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Arimo-Regular.ttf')),
});
const registries = new Map<SubstituteKey, FontRegistry>([
  ['arimo', ARIMO],
  ['symbols1', FontRegistry.fromBytes({ regular: SYMBOLS })],
  ['math', FontRegistry.fromBytes({ regular: MATH })],
]);

const STYLES =
  '<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/>' +
  '<w:sz w:val="24"/><w:szCs w:val="24"/><w:lang w:val="en-US"/></w:rPr></w:rPrDefault>' +
  '<w:pPrDefault><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr></w:pPrDefault>' +
  '</w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>';

/**
 * Three 12 pt paragraphs of `text` in a run that names `face`: the step
 * between their baselines, and the width of the first token that holds
 * `arrow` (the arrow alone, where `text` is).
 */
const lay = (
  face: string,
  text: string,
  arrow: string,
  bold = false,
  word = true,
): { step: number; width: number | undefined } => {
  const p =
    `<w:p><w:r><w:rPr><w:rFonts w:ascii="${face}" w:hAnsi="${face}"/>${bold ? '<w:b/>' : ''}</w:rPr>` +
    `<w:t>${text}</w:t></w:r></w:p>`;
  const flow = Ream.parse(buildDocxFromBody(p + p + p, { stylesXml: STYLES })).flow;
  const lines = layoutStyledDocument(flow.body, {
    registry: ARIMO,
    registriesByFamily: registries,
    ...flowRenderOptions(flow),
    ...(word ? { layoutProfile: 'word' as const } : {}),
  }).pages[0]!.commands.filter((c): c is TextLineItem => c.type === 'line');
  const token = lines[0]!.line.tokens.find(
    (t): t is TextToken => t.kind === 'text' && t.text.includes(arrow),
  );
  return { step: lines[1]!.baselineY - lines[0]!.baselineY, width: token?.widthPt };
};

describe('an emoji arrow, as Word for Mac sets it', () => {
  it('is drawn in Apple Color Emoji unless the cut has all eight', () => {
    expect(wordDrawsEmoji('Arial', 0x2194, false, false)).toBe(true);
    expect(wordDrawsEmoji('Calibri', 0x21a9, false, false)).toBe(true);
    expect(wordDrawsEmoji('Cambria', 0x2194, false, false)).toBe(false);
    expect(wordDrawsEmoji('Cambria', 0x2194, true, false)).toBe(true);
    expect(wordDrawsEmoji('Cambria', 0x2194, false, true)).toBe(true);
    expect(wordDrawsEmoji('MS Gothic', 0x2196, true, false)).toBe(false);
    expect(wordDrawsEmoji('Menlo', 0x21aa, true, true)).toBe(false);
    expect(wordDrawsEmoji('STIXGeneral', 0x2197, false, true)).toBe(true);
    // ← → are not emoji: the run's own face draws them.
    expect(wordDrawsEmoji('Arial', 0x2192, false, false)).toBe(false);
  });

  it('is an em wide, and a fiftieth more in bold, whatever face draws it', () => {
    expect(lay('Arial', UP_DOWN, UP_DOWN).width).toBeCloseTo(12, 6);
    expect(lay('Arial', NORTH_WEST, NORTH_WEST).width).toBeCloseTo(12, 6);
    expect(lay('Arial', UP_DOWN, UP_DOWN, true).width).toBeCloseTo(12.24, 6);
  });

  it('is judged in the face Word sets a name it lacks in, not by the name', () => {
    // Hiragino Sans GB is a name Word for Mac has no font of: it sets the run
    // in Cambria, whose regular has all eight and whose bold has not (our probe
    // hira1, 16.12). Hiragino Sans it has (has2, 15.12: HiraginoSans-W3), and
    // that face has none of them.
    expect(lay('Hiragino Sans GB', UP_DOWN, UP_DOWN).width).toBeCloseTo(6, 6);
    expect(lay('Hiragino Sans GB', UP_DOWN, UP_DOWN, true).width).toBeCloseTo(12.24, 6);
    expect(lay('Hiragino Sans', UP_DOWN, UP_DOWN).width).toBeCloseTo(12, 6);
  });

  it("keeps the face's width where the face draws it, and under the 'ream' profile", () => {
    expect(lay('Cambria', UP_DOWN, UP_DOWN).width).toBeCloseTo(6, 6);
    expect(lay('Arial', UP_DOWN, UP_DOWN, false, false).width).toBeCloseTo(6, 6);
  });

  it("stands on Apple Color Emoji's line", () => {
    // 800 above and 250 below, of 800 units; Arial's line is 13.8 pt.
    expect(lay('Arial', `a${UP_DOWN}b`, UP_DOWN).step).toBeCloseTo(15.75, 2);
    expect(lay('Arial', 'ab', 'a').step).toBeCloseTo(13.8, 1);
  });
});

describe('an emoji arrow a face draws itself, as Word for Mac sets it', () => {
  const HOOK = String.fromCodePoint(0x21a9); // ↩, drawn in the math face

  it("stands on that face's line, not on the line of the face Ream draws it in", () => {
    // Word's steps on our probe emoji1 (16.12): Menlo 13.92 to 14.16, Apple
    // Symbols 12.0, STIX Two Math 14.88 to 15.12, Segoe UI Symbol 15.84 to
    // 16.08: each face's own line, as Word reads it (see WORD_LINE_METRICS).
    // Ream stood them on the line of the face it drew them in, Noto Sans
    // Symbols' (24.6 pt) or Cambria Math's.
    const lines: ReadonlyArray<readonly [string, number]> = [
      ['Menlo', 1901 + 483],
      ['Apple Symbols', 1365 + 171 + 512],
      ['STIX Two Math', 1561 + 512 + 487],
      ['Segoe UI Symbol', 2210 + 514],
    ];
    for (const [face, line] of lines) {
      for (const arrow of [NORTH_WEST, HOOK]) {
        expect(lay(face, arrow, arrow).step).toBeCloseTo((12 * line) / 2048, 6);
      }
    }
  });

  it("leaves an arrow Word draws in Apple Color Emoji on that face's line", () => {
    // Cambria Bold has not all eight: Word draws its ↩ in Apple Color Emoji.
    expect(lay('Cambria', HOOK, HOOK, true).step).toBeCloseTo(15.75, 6);
  });

  it('is as wide as the face draws all eight, where it draws them at one width', () => {
    // Word's widths on our probe arrows2 (16.12): every arrow of Menlo 7.22 pt
    // at 12 pt, regular and bold (its cell, 1233 of 2048 units), of Arial
    // Unicode MS 8.55 (1460), of MS Gothic 6.0, and 6.23 in Word's own bold of
    // it (40 of 2048 more). Ream drew them at its stand-ins': 0.9 em here.
    expect(lay('Menlo', NORTH_WEST, NORTH_WEST).width).toBeCloseTo((12 * 1233) / 2048, 6);
    expect(lay('Menlo', HOOK, HOOK, true).width).toBeCloseTo((12 * 1233) / 2048, 6);
    expect(lay('Arial Unicode MS', HOOK, HOOK).width).toBeCloseTo((12 * 1460) / 2048, 6);
    expect(lay('MS Gothic', NORTH_WEST, NORTH_WEST).width).toBeCloseTo(6, 6);
    expect(lay('MS Gothic', NORTH_WEST, NORTH_WEST, true).width).toBeCloseTo(
      6 + (12 * 40) / 2048,
      6,
    );
  });

  it("keeps the stand-in's width where the face's arrows differ, and under 'ream'", () => {
    // Segoe UI Symbol's are 0.47 to 0.86 em: one width would not be its.
    expect(lay('Segoe UI Symbol', HOOK, HOOK).width).toBeCloseTo(10.8, 6);
    expect(lay('Menlo', HOOK, HOOK, false, false).width).toBeCloseTo(10.8, 6);
  });
});
