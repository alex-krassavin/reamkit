// The Latin of AppleGothic and STSong, which Word for Mac sets in the face
// itself: AppleGothic's 4 % wider than Arimo, which drew it, and STSong's 2 %
// wider than Tinos, over the prose of the guides. Word has no bold or italic
// of either; its PDF of our probes agothic2 and stsong2 sets the italic at the
// upright's width and the bold a fiftieth of an em wider a glyph (16.12).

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

const FACES = {
  AppleGothic: {
    key: 'arimo',
    scales: { regular: 1.0414, bold: 0.9692, italic: 1.0414, boldItalic: 0.9692 },
  },
  STSong: {
    key: 'tinos',
    scales: { regular: 1.018, bold: 0.9569, italic: 1.0132, boldItalic: 0.9894 },
  },
} as const;

// Arimo stands in for Tinos here: the test is of the scale, not the face.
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

describe('the Latin of AppleGothic and STSong, as wide as Word sets it', () => {
  for (const [face, { key, scales }] of Object.entries(FACES)) {
    it(`scales ${key} by the cut it draws, for ${face}`, () => {
      expect(resolveFamilyStyle(face)).toEqual({ key, widthScales: scales });
    });

    it(`sets a line at ${face}'s width under either profile`, () => {
      for (const word of [true, false]) {
        const [laid, bare] = widths('draft', face, false, word);
        expect(laid, String(word)).toBeCloseTo(bare * scales.regular, 6);
      }
    });

    it(`widens a bold ${face} run's glyphs as Word's own bold, on top of the face's width`, () => {
      // 20 of the face's 1000 units a glyph. The bare width from the upright
      // run: a bold run's face is already widened.
      const [, bare] = widths('draft', face, false, true);
      const [laid] = widths('draft', face, true, true);
      expect(laid).toBeCloseTo(bare * scales.regular + 5 * 12 * 0.02, 6);
    });
  }
});
