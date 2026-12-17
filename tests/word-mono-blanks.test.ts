// The blanks of two monospaced faces Word has with a bold of its own. Courier
// New has neither an en nor an em space, and Word draws them in Cambria Math,
// which has no bold: a bold run's are 41/2048 em wider, where the stand-in's
// fallback drew Arimo Bold's, no wider. Consolas has all four, each at its
// cell, 1126 of 2048 units, where the fallback drew Arimo's whole em, half an
// em, a fifth and a twelfth (Word for Mac's PDF of our probes, 16.12).

import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import type { SubstituteKey } from '@/core/fonts';
import type { TextLineItem, TextToken } from '@/layout/page-doc';
import { Ream } from '@/core/converter/ream';
import { flowRenderOptions } from '@/core/converter/project';
import { FontRegistry } from '@/core/font';
import { buildTrueType } from '@/core/font/ttf-build';
import { wordBlankWidth, wordBoldWidening } from '@/core/fonts/word-bold';
import { layoutStyledDocument } from '@/layout/styled-layout';

const EN = 0x2002;
const EM = 0x2003;
const THIN = 0x2009;
const HAIR = 0x200a;

/** Cousine as far as these tests need it: a cell of 0.6 em, and no blank but the space. */
const MONO = buildTrueType({
  family: 'Test Mono',
  bold: false,
  italic: false,
  postScriptName: 'TestMono',
  glyphs: [
    { codePoints: [0x20], outline: [], advance: 600 },
    {
      codePoints: [0x78],
      outline: [
        { op: 'move', x: 50, y: 0 },
        { op: 'line', x: 550, y: 0 },
        { op: 'line', x: 550, y: 500 },
        { op: 'close' },
      ],
      advance: 600,
    },
  ],
  ascent: 833,
  descent: -300,
  fsType: 0,
});

const registries = new Map<SubstituteKey, FontRegistry>([
  [
    'arimo',
    FontRegistry.fromBytes({
      regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Arimo-Regular.ttf')),
    }),
  ],
  ['cousine', FontRegistry.fromBytes({ regular: MONO })],
]);

/** The width of `cp` between two x's in one 12 pt paragraph of `face`, under 'word'. */
const blank = (cp: number, face: string, bold = false): number => {
  const body =
    `<w:p><w:r><w:rPr><w:rFonts w:ascii="${face}" w:hAnsi="${face}" w:eastAsia="${face}"/>` +
    `${bold ? '<w:b/>' : ''}<w:sz w:val="24"/></w:rPr>` +
    `<w:t xml:space="preserve">x${String.fromCodePoint(cp)}x</w:t></w:r></w:p>`;
  const flow = Ream.parse(buildDocxFromBody(body)).flow;
  const tokens = layoutStyledDocument(flow.body, {
    registry: registries.get('arimo')!,
    registriesByFamily: registries,
    ...flowRenderOptions(flow),
    layoutProfile: 'word',
  })
    .pages.flatMap((page) => page.commands.filter((c): c is TextLineItem => c.type === 'line'))
    .flatMap((l) => l.line.tokens.filter((t): t is TextToken => t.kind === 'text'));
  const x = tokens.find((t) => t.text === 'x')!;
  return tokens.reduce((w, t) => w + t.widthPt, 0) - 2 * x.widthPt;
};

describe("the blanks of the monospaced faces with a bold, under 'word'", () => {
  it("of Courier New are widened in a bold as Cambria Math's own bold widens them", () => {
    expect(wordBoldWidening('Courier New', EM)).toBe(41 / 2048);
    expect(wordBoldWidening('Lucida Sans Typewriter', EN)).toBe(41 / 2048);
    expect(wordBoldWidening('Courier New', 0x78)).toBe(0);
    expect(blank(EM, 'Courier New')).toBeCloseTo(12, 6);
    // Word: 2089 and 1065 of 2048.
    expect(blank(EM, 'Courier New', true)).toBeCloseTo((12 * 2089) / 2048, 6);
    expect(blank(EN, 'Courier New', true)).toBeCloseTo((12 * 1065) / 2048, 6);
  });

  it('of Consolas are its cell, bold or not', () => {
    for (const cp of [EN, EM, THIN, HAIR]) {
      expect(wordBlankWidth('Consolas', cp, false)).toBe(1126 / 2048);
      expect(blank(cp, 'Consolas'), cp.toString(16)).toBeCloseTo((12 * 1126) / 2048, 6);
      expect(blank(cp, 'Consolas', true), cp.toString(16)).toBeCloseTo((12 * 1126) / 2048, 6);
    }
    expect(wordBlankWidth('Consolas', 0x20, false)).toBeUndefined();
  });
});
