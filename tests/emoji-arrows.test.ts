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

const ARIMO = FontRegistry.fromBytes({
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Arimo-Regular.ttf')),
});
const registries = new Map<SubstituteKey, FontRegistry>([
  ['arimo', ARIMO],
  ['symbols1', FontRegistry.fromBytes({ regular: SYMBOLS })],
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
