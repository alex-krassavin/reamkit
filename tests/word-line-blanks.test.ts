// The blanks Word for Mac stands on a line, measured in its PDFs of our probes
// blankline1, blanks2 and blanks3 (16.12): a blank in a larger size than the
// text around it, between two 12 pt Arial lines. Word sets a line's height
// without the space, the en, em and four-per-em spaces and the ideographic
// space; every other blank stands on it as a character does, in the face Word
// draws it in. A 72 pt no-break space lifts 12 pt Arial to its own line
// (82.80 pt after a 12 pt line, where an em space leaves 13.92), and a thin
// space Courier New has none of stands on Cambria Math's line (1949 of 2048
// above the baseline, Cambria Math's 1946; Courier New's own 1710).

import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import type { TextLineItem } from '@/layout/page-doc';
import { Ream } from '@/core/converter/ream';
import { flowRenderOptions } from '@/core/converter/project';
import { FontRegistry } from '@/core/font';
import { layoutStyledDocument } from '@/layout/styled-layout';

const ARIMO = FontRegistry.fromBytes({
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Arimo-Regular.ttf')),
});

const STYLES =
  '<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/>' +
  '<w:sz w:val="24"/><w:szCs w:val="24"/><w:lang w:val="en-US"/></w:rPr></w:rPrDefault>' +
  '<w:pPrDefault><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr></w:pPrDefault>' +
  '</w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>';

const run = (face: string, text: string, halfPoints: number): string =>
  `<w:r><w:rPr><w:rFonts w:ascii="${face}" w:hAnsi="${face}" w:eastAsia="${face}"/>` +
  `<w:sz w:val="${halfPoints}"/></w:rPr><w:t xml:space="preserve">${text}</w:t></w:r>`;

/**
 * The part above and the part below the baseline of a line of 12 pt Arial `x`s
 * around `text` in `face` at 72 pt, in 2048ths of 72 pt, between two lines of
 * 12 pt Arial (whose below and above parts are 434 and 1921 of 2048).
 */
const line = (face: string, text: string): { above: number; below: number } => {
  const small = `<w:p>${run('Arial', 'x', 24)}</w:p>`;
  const body =
    small +
    `<w:p>${run('Arial', 'x', 24)}${run(face, text, 144)}${run('Arial', 'x', 24)}</w:p>` +
    small;
  const flow = Ream.parse(buildDocxFromBody(body, { stylesXml: STYLES })).flow;
  const ys = layoutStyledDocument(flow.body, {
    registry: ARIMO,
    ...flowRenderOptions(flow),
    layoutProfile: 'word',
  })
    .pages[0]!.commands.filter((c): c is TextLineItem => c.type === 'line')
    .map((l) => l.baselineY);
  const units = (pt: number): number => (pt * 2048) / 72;
  return {
    above: units(ys[1]! - ys[0]! - (434 * 12) / 2048),
    below: units(ys[2]! - ys[1]! - (1921 * 12) / 2048),
  };
};

describe('the blanks Word stands on a line', () => {
  it('are every blank but its spaces, at their own size', () => {
    // Word: 1921 above and 434 below, Arial's line at 72 pt.
    expect(line('Arial', '\u00a0')).toEqual({
      above: expect.closeTo(1921, 0),
      below: expect.closeTo(434, 0),
    });
    expect(line('Arial', '\u2009').above).toBeCloseTo(1921, 0);
    expect(line('Arial', '\u202f').above).toBeCloseTo(1921, 0);
  });

  it('are not the space, the en, em and four-per-em spaces, nor the ideographic space', () => {
    // Word: the 12 pt line, 1921 and 434 of 2048 at 12 pt.
    for (const blank of [' ', '\u2002', '\u2003', '\u2005', '\u3000']) {
      expect(line('Arial', blank).above).toBeCloseTo((1921 * 12) / 72, 0);
    }
  });

  it("stand on the line of the face Word draws them in where the run's face has none", () => {
    // Word: 1949 above Courier New's thin space (Cambria Math's 1946), its own
    // 1710 above a space; Franklin Gothic Book's in Arial, 1928.
    expect(line('Courier New', 'x\u2009x').above).toBeCloseTo(1946, 0);
    expect(line('Courier New', 'x x').above).toBeCloseTo(1705, 0);
    expect(line('Lucida Console', 'x\u2009x').below).toBeCloseTo(455, 0);
    expect(line('Franklin Gothic Book', 'x\u2009x').above).toBeCloseTo(1921, 0);
    // …but its no-break space in the face: Courier New's 1705.
    expect(line('Courier New', 'x\u00a0x').above).toBeCloseTo(1705, 0);
  });

  it('stand the Ogham space mark on Segoe UI Historic and a math space on Cambria Math', () => {
    // Word: 2215 above Arial's Ogham space mark, Segoe UI Historic's 2210;
    // Cambria Math's 1946 above Arial's medium mathematical space, and Times
    // New Roman's own 1912 above its own.
    expect(line('Arial', '\u1680').above).toBeCloseTo(2210, 0);
    expect(line('Arial', '\u205f').above).toBeCloseTo(1946, 0);
    expect(line('Times New Roman', '\u205f').above).toBeCloseTo(1825 + 87, 0);
  });
});
