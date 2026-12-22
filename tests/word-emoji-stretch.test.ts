// An emoji the run's face has — ♥ ▪ ☺ ♠ in Arial, ™ and ‼ — Word for Mac
// draws as it draws the emoji arrows: in Apple Color Emoji, an em wide and on
// that face's line, where the face lacks the character right after it or an
// emoji beside it in the stretch, and in the face otherwise. `♥☿`, `♥⌟` and
// `☹♥` draw the ♥ an emoji, `☿♥`, `♥ ☿` and `♥a☿` Arial's; `™☿` the ™ an
// emoji, `©☿` Arial's © (our probes pull1 and pull5, Arial, Calibri and Times
// New Roman, 20.12). Ream kept every such ♥ in the face, at Arimo's 7.13 pt
// on Arial's line, and drew the emoji the face lacks, ☹, at its stand-in's
// width where Word sets it an em wide.
import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import type { SubstituteKey } from '@/core/fonts';
import type { TextLineItem, TextToken } from '@/layout/page-doc';
import { Ream } from '@/core/converter/ream';
import { flowRenderOptions } from '@/core/converter/project';
import { FontRegistry } from '@/core/font';
import { buildTrueType } from '@/core/font/ttf-build';
import { isWordEmoji, wordEmojiStretches } from '@/core/fonts/word-bold';
import { layoutStyledDocument } from '@/layout/styled-layout';

const HEART = '\u2665'; // ♥, Arimo's 1216 of 2048 units
const MERCURY = '\u263f'; // ☿, Segoe UI Symbol's where Arial lacks it
const FROWN = '\u2639'; // ☹, an emoji Arial lacks
const CORNER = '\u231f'; // ⌟, Cambria Math's where Arial lacks it

const square = [
  { op: 'move' as const, x: 50, y: 0 },
  { op: 'line' as const, x: 650, y: 0 },
  { op: 'line' as const, x: 650, y: 600 },
  { op: 'close' as const },
];
/** Noto Sans Symbols as far as these tests need it: ☿ ☹ ⌟, 700 units of 1000. */
const SYMBOLS = buildTrueType({
  family: 'Test Symbols',
  bold: false,
  italic: false,
  postScriptName: 'TestSymbols',
  glyphs: [
    { codePoints: [0x20], outline: [], advance: 260 },
    { codePoints: [0x263f], outline: square, advance: 700 },
    { codePoints: [0x2639], outline: square, advance: 700 },
    { codePoints: [0x231f], outline: square, advance: 700 },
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
 * Three 12 pt Arial paragraphs of `text`: the step between their baselines,
 * and the width of the first token that holds `ch`.
 */
const lay = (
  text: string,
  ch: string,
  word = true,
): { step: number; width: number | undefined } => {
  const p = `<w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
  const flow = Ream.parse(buildDocxFromBody(p + p + p, { stylesXml: STYLES })).flow;
  const lines = layoutStyledDocument(flow.body, {
    registry: ARIMO,
    registriesByFamily: registries,
    ...flowRenderOptions(flow),
    ...(word ? { layoutProfile: 'word' as const } : {}),
  }).pages[0]!.commands.filter((c): c is TextLineItem => c.type === 'line');
  const token = lines[0]!.line.tokens.find(
    (t): t is TextToken => t.kind === 'text' && t.text.includes(ch),
  );
  return { step: lines[1]!.baselineY - lines[0]!.baselineY, width: token?.widthPt };
};

/** Arimo's ♥ at 12 pt. */
const ARIMO_HEART = (1216 / 2048) * 12;

describe('an emoji the face has, as Word for Mac sets it', () => {
  /** The emoji of `text` drawn in Apple Color Emoji, in an Arial run that lacks ☿ ☹ ⌟. */
  const emoji = (text: string): string =>
    [
      ...wordEmojiStretches(
        text,
        () => 'Arial',
        false,
        false,
        (cp) => cp === 0x263f || cp === 0x2639 || cp === 0x231f,
      ),
    ]
      .map((cp) => String.fromCodePoint(cp))
      .join('');

  it('is an emoji before or beside a character the face lacks, by its stretch', () => {
    expect(emoji(HEART + MERCURY)).toBe(HEART);
    expect(emoji(HEART + CORNER)).toBe(HEART);
    expect(emoji(HEART + HEART + MERCURY)).toBe(HEART);
    expect(emoji(FROWN + HEART)).toBe(FROWN + HEART);
    expect(emoji('\u25aa' + MERCURY)).toBe('\u25aa');
    expect(emoji(MERCURY + HEART)).toBe('');
    expect(emoji(CORNER + HEART)).toBe('');
    expect(emoji(HEART + ' ' + MERCURY)).toBe('');
    expect(emoji(HEART + 'a' + MERCURY)).toBe('');
    expect(emoji(MERCURY + HEART + HEART)).toBe('');
  });

  it('counts the trade mark and the double exclamation among the emoji, not the copyright sign', () => {
    expect(isWordEmoji(0x2122)).toBe(true);
    expect(isWordEmoji(0x203c)).toBe(true);
    expect(isWordEmoji(0xa9)).toBe(false);
    expect(isWordEmoji(0xae)).toBe(false);
    expect(emoji('\u2122' + MERCURY)).toBe('\u2122');
    expect(emoji('\u203c' + MERCURY)).toBe('\u203c');
    expect(emoji('\u00a9' + MERCURY)).toBe('');
    expect(emoji(MERCURY + '\u2122')).toBe('');
  });

  it('draws an Arial \u2665 before \u231f an em wide, on the emoji face line', () => {
    const before = lay(HEART + CORNER, HEART);
    const after = lay(CORNER + HEART, HEART);
    // ♥⌟ stands on Apple Color Emoji's line as ♥☹ does, deeper than the
    // Cambria Math line ⌟♥ stands on.
    expect(before.width).toBeCloseTo(12, 6);
    expect(before.step).toBeCloseTo(lay(HEART + FROWN, HEART).step, 6);
    expect(after.width).toBeCloseTo(ARIMO_HEART, 6);
    expect(after.step).toBeLessThan(before.step - 1);
  });

  it('draws an emoji the face lacks an em wide', () => {
    expect(lay(FROWN, FROWN).width).toBeCloseTo(12, 6);
  });

  it('leaves the \u2665 in the face under the ream profile', () => {
    expect(lay(HEART + CORNER, HEART, false).width).toBeCloseTo(ARIMO_HEART, 6);
  });
});
