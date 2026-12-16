// The step between two lines of faces whose lines differ, as Word for Mac
// sets it: the part of the upper line below its baseline, then the part of
// the lower line above its own, each face's own split of its line. Measured
// at 72 pt in Word's PDFs of our probes split1 and split2 (16.12), to within
// its grid of 1/300 inch (seven 2048ths at 72 pt): MS Gothic into Segoe UI
// Symbol 2806 of 2048 (74 of 256 below, 2210 of 2048 above: 2802), back
// 2574 (2578); STIX Two Math into Segoe UI Symbol 2697, back 2587. From 9 to
// 30 pt (probe sweep2), with MS Gothic regular and in Word's own bold, every
// step falls within 0.31 pt of this, and over 55 rows the baselines never
// drift more than 0.26 pt from it: Word places each on the nearest 1/300 inch.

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

/** The steps between the baselines of 72 pt paragraphs in `faces`, in 2048ths of the size. */
const steps = (faces: ReadonlyArray<string>, bold = false): Array<number> => {
  const body = faces
    .map(
      (face) =>
        `<w:p><w:r><w:rPr><w:rFonts w:ascii="${face}" w:hAnsi="${face}" w:eastAsia="${face}"/>` +
        `${bold ? '<w:b/>' : ''}<w:sz w:val="144"/></w:rPr><w:t>x</w:t></w:r></w:p>`,
    )
    .join('');
  const flow = Ream.parse(buildDocxFromBody(body, { stylesXml: STYLES })).flow;
  const lines = layoutStyledDocument(flow.body, {
    registry: ARIMO,
    ...flowRenderOptions(flow),
    layoutProfile: 'word',
  }).pages[0]!.commands.filter((c): c is TextLineItem => c.type === 'line');
  return lines.slice(1).map((l, i) => ((l.baselineY - lines[i]!.baselineY) * 2048) / 72);
};

describe('the step between lines of two faces, as Word for Mac sets it', () => {
  it("is the upper line's part below and the lower line's part above", () => {
    // Word: 2806 and 2574; 2697 and 2587, each within its grid's 7.
    expect(steps(['MS Gothic', 'Segoe UI Symbol', 'MS Gothic'])).toEqual([
      expect.closeTo(592 + 2210, 6),
      expect.closeTo(514 + 2064, 6),
    ]);
    expect(steps(['STIX Two Math', 'Segoe UI Symbol', 'STIX Two Math'])).toEqual([
      expect.closeTo(487 + 2210, 6),
      expect.closeTo(514 + 1561 + 512, 6),
    ]);
  });

  it("is the same with Word's own bold of a face", () => {
    // Word: bold MS Gothic's rows stand where its regular rows stand, 2499,
    // 2656 and 2512 from and into Arial (probe bold1).
    expect(steps(['Arial', 'MS Gothic', 'MS Gothic', 'Arial'], true)).toEqual([
      expect.closeTo(434 + 2064, 6),
      expect.closeTo(592 + 2064, 6),
      expect.closeTo(592 + 1854 + 67, 6),
    ]);
  });
});
