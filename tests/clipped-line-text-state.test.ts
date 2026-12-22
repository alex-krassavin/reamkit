import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import { convertDocxToPdfSync } from '@/core/converter';

// ISO 32000-1 §9.3.1 — the text state is part of the graphics state: `q`
// carries it into a clipped line and `Q` brings back what stood before it.
// The emitter took both for the default, so a regular line clipped after a
// faked bold one (a drop cap's letter, a frame's words) left out its `0 Tr`
// and was stroked as though bold: checkboxes.docx's framed line was drawn
// heavier once frames were clipped.

// No bold face: every bold run is faked, in `2 Tr` strokes.
const FONTS = {
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
};
const SECT =
  '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>';
const bold = (text: string): string =>
  `<w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">${text}</w:t></w:r>`;
const p = (inner: string, pPr = ''): string => `<w:p><w:pPr>${pPr}</w:pPr>${inner}</w:p>`;
const latin1 = new TextDecoder('latin1');

describe('a clipped line after a faked bold one', () => {
  // Everything bold but a drop cap's letter, which Word cuts to its frame.
  const body =
    p(bold('Bold before the letter')) +
    p(
      '<w:r><w:rPr><w:sz w:val="120"/></w:rPr><w:t>W</w:t></w:r>',
      '<w:keepNext/><w:framePr w:dropCap="drop" w:lines="3" w:wrap="around" w:vAnchor="text" w:hAnchor="text"/>' +
        '<w:spacing w:before="0" w:after="0" w:line="1200" w:lineRule="exact"/>',
    ) +
    p(bold('One') + '<w:r><w:br/></w:r>' + bold('Two') + '<w:r><w:br/></w:r>' + bold('Three'));
  const pdf = latin1.decode(convertDocxToPdfSync(buildDocxFromBody(body + SECT), { fonts: FONTS }));

  it('states its own text rendering mode inside the clip', () => {
    const clip = pdf.indexOf(' re W n');
    expect(clip).toBeGreaterThan(0);
    // From the clip to the letter's show: the regular letter sets `0 Tr`.
    const show = pdf.slice(clip).search(/\]\s*TJ|\)\s*Tj|>\s*Tj/u);
    expect(show).toBeGreaterThan(0);
    expect(pdf.slice(clip, clip + show)).toMatch(/(^|\s)0 Tr(\s|$)/u);
  });
});
