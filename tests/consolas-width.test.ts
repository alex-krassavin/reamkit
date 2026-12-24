// Consolas is fixed-pitch at 1126 of 2048 units in every cut, and Cousine,
// which stands in for it, at 1229: a line of Consolas ran 9 % longer than
// Word's under both profiles (Word for Mac's own Consola*.ttf, 16.12).

import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import type { SubstituteKey } from '@/core/fonts';
import type { TextLineItem, TextToken } from '@/layout/page-doc';
import { Ream } from '@/core/converter/ream';
import { flowRenderOptions } from '@/core/converter/project';
import { FontRegistry } from '@/core/font';
import { buildTrueType } from '@/core/font/ttf-build';
import { resolveFamilyStyle } from '@/core/fonts/remote-fonts';
import { layoutStyledDocument } from '@/layout/styled-layout';

const SCALE = 1126 / 1229;

/** Cousine as far as these tests need it: a cell of 0.6 em. */
const MONO = FontRegistry.fromBytes({
  regular: buildTrueType({
    family: 'Cousine',
    bold: false,
    italic: false,
    postScriptName: 'Cousine-Regular',
    glyphs: [
      { codePoints: [0x20], outline: [], advance: 600 },
      ...[...'abcdefghijklmnopqrstuvwxyz();='].map((c) => ({
        codePoints: [c.codePointAt(0)!],
        outline: [
          { op: 'move' as const, x: 50, y: 0 },
          { op: 'line' as const, x: 550, y: 0 },
          { op: 'line' as const, x: 550, y: 500 },
          { op: 'close' as const },
        ],
        advance: 600,
      })),
    ],
    ascent: 833,
    descent: -300,
    fsType: 0,
  }),
});
const registries = new Map<SubstituteKey, FontRegistry>([
  ['arimo', MONO],
  ['cousine', MONO],
]);

/** The width of `text` in one 12 pt paragraph of Consolas. */
const width = (text: string, bold: boolean, word: boolean): number => {
  const body =
    '<w:p><w:r><w:rPr><w:rFonts w:ascii="Consolas" w:hAnsi="Consolas"/>' +
    `${bold ? '<w:b/>' : ''}<w:sz w:val="24"/></w:rPr>` +
    `<w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
  const flow = Ream.parse(buildDocxFromBody(body)).flow;
  return layoutStyledDocument(flow.body, {
    registry: MONO,
    registriesByFamily: registries,
    ...flowRenderOptions(flow),
    ...(word ? { layoutProfile: 'word' as const } : {}),
  })
    .pages.flatMap((page) => page.commands.filter((c): c is TextLineItem => c.type === 'line'))
    .flatMap((l) => l.line.tokens.filter((t): t is TextToken => t.kind === 'text'))
    .reduce((w, t) => w + t.widthPt, 0);
};

describe('Consolas, as wide as it is', () => {
  it('scales Cousine to its cell in every cut', () => {
    expect(resolveFamilyStyle('Consolas')).toEqual({
      key: 'cousine',
      widthScales: { regular: SCALE, bold: SCALE, italic: SCALE, boldItalic: SCALE },
    });
  });

  it('sets a line of code at 1126 of 2048 units a character, under either profile', () => {
    const code = 'let x = f(y);';
    for (const word of [true, false])
      for (const bold of [false, true])
        expect(width(code, bold, word), `${word} ${bold}`).toBeCloseTo(
          code.length * 12 * 0.6 * SCALE,
          6,
        );
  });
});
