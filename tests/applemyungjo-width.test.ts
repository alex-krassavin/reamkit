// AppleMyungjo's Latin, which Word sets in the face itself, proportionally in a
// roman: 17 % wider than Tinos, which drew it at Tinos's widths. Word for
// Mac's PDF of our probe set "The chair promised a revised draft by June 5." at
// 254.97 pt in 12 pt, where Tinos sets it at 216.93, and its bold 21 of 1025
// units wider a glyph (16.12).

import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import { renamedFace } from './fixtures/renamed-face';
import type { SubstituteKey } from '@/core/fonts';
import type { TextLineItem, TextToken } from '@/layout/page-doc';
import { Ream } from '@/core/converter/ream';
import { flowRenderOptions } from '@/core/converter/project';
import { FontRegistry } from '@/core/font';
import { resolveFamilyStyle } from '@/core/fonts/remote-fonts';
import { layoutStyledDocument } from '@/layout/styled-layout';

const SCALES = { regular: 1.1711, bold: 1.1011, italic: 1.1658, boldItalic: 1.1383 };

// Arimo stands in for Tinos here: the test is of the squeeze, not the face.
const REGULAR = new Uint8Array(readFileSync('tests/fixtures/fonts/Arimo-Regular.ttf'));
const ARIMO = FontRegistry.fromBytes({ regular: REGULAR });
const registries = new Map<SubstituteKey, FontRegistry>([
  ['arimo', ARIMO],
  ['tinos', FontRegistry.fromBytes({ regular: renamedFace(REGULAR, 'Arimo', 'Tinos') })],
]);

/** The width of `text` in one 12 pt paragraph of `face`, and its width in the face the run is drawn in, unscaled. */
const widths = (text: string, face: string, bold: boolean, word: boolean): [number, number] => {
  const body =
    `<w:p><w:r><w:rPr><w:rFonts w:ascii="${face}" w:hAnsi="${face}"/>` +
    `${bold ? '<w:b/>' : ''}<w:sz w:val="24"/></w:rPr>` +
    `<w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
  const flow = Ream.parse(buildDocxFromBody(body)).flow;
  const tokens = layoutStyledDocument(flow.body, {
    registry: ARIMO,
    registriesByFamily: registries,
    ...flowRenderOptions(flow),
    ...(word ? { layoutProfile: 'word' as const } : {}),
  })
    .pages.flatMap((page) => page.commands.filter((c): c is TextLineItem => c.type === 'line'))
    .flatMap((l) => l.line.tokens.filter((t): t is TextToken => t.kind === 'text'));
  const bare = tokens[0]!.font.measure.textWidthPt(text, 12);
  return [tokens.reduce((w, t) => w + t.widthPt, 0), bare];
};

describe("AppleMyungjo's Latin, as wide as Word sets it", () => {
  it('scales Tinos by the cut it draws', () => {
    expect(resolveFamilyStyle('AppleMyungjo')).toEqual({ key: 'tinos', widthScales: SCALES });
  });

  it("sets a line at the face's width under either profile", () => {
    for (const word of [true, false]) {
      const [laid, bare] = widths('draft', 'AppleMyungjo', false, word);
      expect(laid, String(word)).toBeCloseTo(bare * SCALES.regular, 6);
    }
  });

  it("widens a bold run's glyphs as Word's own bold, on top of the face's width", () => {
    // Word has no bold of AppleMyungjo: the upright, 21 of its 1025 units wider a glyph.
    // The bare width from the upright run: a bold run's face is already widened.
    const [, bare] = widths('draft', 'AppleMyungjo', false, true);
    const [laid] = widths('draft', 'AppleMyungjo', true, true);
    expect(laid).toBeCloseTo(bare * SCALES.regular + (5 * 12 * 21) / 1025, 6);
  });
});
