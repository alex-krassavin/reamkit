// Word sets the blanks of the Japanese faces at widths their stand-ins do not
// have: MS Gothic's thin space at its half-em cell where Arimo has a fifth of an
// em, its em space at half an em in a bold, and MS PGothic's em space at its em
// dash's 171/256 where Arimo has a whole em (Word for Mac's PDF of our probes,
// 8 to 48 pt, plain and bold, 16.12).

import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import type { SubstituteKey } from '@/core/fonts';
import type { TextLineItem, TextToken } from '@/layout/page-doc';
import { Ream } from '@/core/converter/ream';
import { flowRenderOptions } from '@/core/converter/project';
import { FontRegistry } from '@/core/font';
import { WORD_BOLD_UNWIDENED, wordBlankWidth } from '@/core/fonts/word-bold';
import { layoutStyledDocument } from '@/layout/styled-layout';

const EN = 0x2002;
const EM = 0x2003;
const THIN = 0x2009;
const HAIR = 0x200a;
const IDEOGRAPHIC = 0x3000;
// MS Gothic's Japanese name, as Word reads it too.
const GOTHIC_JA = `${String.fromCodePoint(0xff2d, 0xff33)} ${String.fromCodePoint(0x30b4, 0x30b7, 0x30c3, 0x30af)}`;

const registries = new Map<SubstituteKey, FontRegistry>([
  [
    'arimo',
    FontRegistry.fromBytes({
      regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Arimo-Regular.ttf')),
    }),
  ],
]);

/** The width of `cp` between two x's in one 12 pt paragraph of `face`. */
const blank = (cp: number, face: string, bold = false, word = true): number => {
  const body =
    `<w:p><w:r><w:rPr><w:rFonts w:ascii="${face}" w:hAnsi="${face}" w:eastAsia="${face}"/>` +
    `${bold ? '<w:b/>' : ''}<w:sz w:val="24"/></w:rPr>` +
    `<w:t xml:space="preserve">x${String.fromCodePoint(cp)}x</w:t></w:r></w:p>`;
  const flow = Ream.parse(buildDocxFromBody(body)).flow;
  const tokens = layoutStyledDocument(flow.body, {
    registry: registries.get('arimo')!,
    registriesByFamily: registries,
    ...flowRenderOptions(flow),
    ...(word ? { layoutProfile: 'word' as const } : {}),
  })
    .pages.flatMap((page) => page.commands.filter((c): c is TextLineItem => c.type === 'line'))
    .flatMap((l) => l.line.tokens.filter((t): t is TextToken => t.kind === 'text'));
  const x = tokens.find((t) => t.text === 'x')!;
  const all = tokens.reduce((w, t) => w + t.widthPt, 0);
  return all - 2 * x.widthPt;
};

describe("the blanks of the Japanese faces under 'word'", () => {
  it('are the widths Word sets them at', () => {
    for (const face of ['MS Gothic', 'MS Mincho', GOTHIC_JA]) {
      expect(wordBlankWidth(face, THIN, false), face).toBe(0.5);
      expect(wordBlankWidth(face, EM, false), face).toBe(1);
      expect(wordBlankWidth(face, EM, true), face).toBe(0.5);
    }
    for (const face of ['MS PGothic', 'MS PMincho', 'MS UI Gothic']) {
      expect(wordBlankWidth(face, EM, false), face).toBe(171 / 256);
      expect(wordBlankWidth(face, EN, true), face).toBe(129 / 256);
      expect(wordBlankWidth(face, IDEOGRAPHIC, false), face).toBe(170 / 256);
    }
    expect(wordBlankWidth('Arial', THIN, false)).toBeUndefined();
    expect(wordBlankWidth('MS Gothic', 0x20, false)).toBeUndefined();
  });

  it("set MS Gothic's thin and hair spaces at its cell, its em space at one em", () => {
    expect(blank(THIN, 'MS Gothic')).toBeCloseTo(6, 6);
    expect(blank(HAIR, 'MS Gothic')).toBeCloseTo(6, 6);
    expect(blank(EN, GOTHIC_JA)).toBeCloseTo(6, 6);
    expect(blank(EM, 'MS Mincho')).toBeCloseTo(12, 6);
  });

  it("set MS Gothic's bold em space at half an em, widened as Word's own bold", () => {
    // Word: 1064/2048 em, the en space's width; the thin and hair spaces unwidened.
    expect(blank(EM, 'MS Gothic', true)).toBeCloseTo((12 * (1024 + 40)) / 2048, 6);
    expect(blank(THIN, 'MS Gothic', true)).toBeCloseTo(6, 6);
    expect(blank(HAIR, 'MS Gothic', true)).toBeCloseTo(6, 6);
    expect(WORD_BOLD_UNWIDENED.has(HAIR)).toBe(true);
  });

  it("set MS PGothic's em and en spaces at the width of its dashes", () => {
    expect(blank(EM, 'MS PGothic')).toBeCloseTo((12 * 171) / 256, 6);
    expect(blank(EN, 'MS PGothic')).toBeCloseTo((12 * 129) / 256, 6);
    expect(blank(EM, 'MS PGothic', true)).toBeCloseTo((12 * (1368 + 40)) / 2048, 6);
  });

  it("leave the default profile at the stand-in's widths", () => {
    // Arimo's thin space, 410 of its 2048 units, squeezed to MS Gothic's half-em cell.
    expect(blank(THIN, 'MS Gothic', false, false)).toBeCloseTo(
      ((12 * 410) / 2048) * (1024 / 1229),
      6,
    );
  });
});
