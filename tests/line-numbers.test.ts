// §17.6.8 — a section with w:lnNumType numbers its lines in the margin, each
// number in the face of the line's first word. Its digits may appear nowhere
// else in the document, so the subset has to carry them in that face: it asked
// for them only in the document's default font, and a line set in any other
// face drew its number as glyphs the font object lacks — tdf131594.docx, whose
// lines are all SimSun, lost every number.

import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import type { FamilyKey } from '@/core/fonts';
import { convertDocxToPdfSync } from '@/core/converter';
import { Ream } from '@/core/converter/ream';
import { FontRegistry } from '@/core/font';

const font = (name: string): Uint8Array =>
  new Uint8Array(readFileSync(`tests/fixtures/fonts/${name}.ttf`));

// A face of its own per family, so a number drawn in the wrong subset shows.
const REGISTRIES = new Map<FamilyKey, FontRegistry>([
  ['arimo', FontRegistry.fromBytes({ regular: font('Arimo-Regular') })],
  ['cousine', FontRegistry.fromBytes({ regular: font('Roboto-Regular') })],
]);

/** The text of a one-page PDF of a numbered section whose one line is in `face`. */
async function numberedText(face: string): Promise<string> {
  const docx = buildDocxFromBody(
    `<w:p><w:r><w:rPr><w:rFonts w:ascii="${face}" w:hAnsi="${face}"/></w:rPr>` +
      '<w:t>test</w:t></w:r></w:p>' +
      '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/>' +
      '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/>' +
      '<w:lnNumType w:countBy="1" w:restart="newPage"/></w:sectPr>',
  );
  const pdf = convertDocxToPdfSync(docx, {
    fonts: { regular: font('Arimo-Regular') },
    registriesByFamily: REGISTRIES,
  });
  return new TextDecoder().decode(await Ream.parse(pdf).convert('md'));
}

describe('line numbers', () => {
  it('carry their digits in the face of the line they number', async () => {
    expect(await numberedText('Arial')).toBe('1 test\n');
    expect(await numberedText('Courier New')).toBe('1 test\n');
  });
});
