import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import { buildXlsx } from './fixtures/build-xlsx';
import { convertDocxToPdfSync, convertXlsxToPdfSync } from '@/core/converter';

// ISO 32000-1 §9.3.1 — the text state (`Tr`, `Tz`, `Tc`) outlives `ET`. A page whose
// drawings stand over its words is written in layers, and each took the state for the
// default: a box over the cells of 15228.xls was squeezed as the footer in Arial Narrow
// before it, and one after a faked bold line was stroked as though bold.

// No bold face: every bold run is faked, in `2 Tr` strokes.
const FONTS = {
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
};

/** The text state each show of a page's glyphs is drawn in, in order. */
function states(pdf: Uint8Array): Array<string> {
  const text = new TextDecoder('latin1').decode(pdf);
  const streams = [...text.matchAll(/(?<!end)stream\r?\n([^]*?)endstream/gu)].map(
    ([, one]) => one!,
  );
  const content = streams.find((one) => / Tf\s/.test(one))!;
  let now = { Tr: '0', Tz: '100', Tc: '0' };
  const kept: Array<typeof now> = [];
  const out: Array<string> = [];
  for (const [, value, op] of content.matchAll(
    /(?:([-\d.]+) )?(?<![\w/])(q|Q|Tr|Tz|Tc|Tj|TJ)\b/gu,
  )) {
    if (op === 'q') kept.push(now);
    else if (op === 'Q') now = kept.pop()!;
    else if (op === 'Tj' || op === 'TJ') out.push(`${now.Tr} ${now.Tz} ${now.Tc}`);
    else now = { ...now, [op!]: value };
  }
  return out;
}

const PLAIN = '0 100 0';

describe('the words of a drawing over a page’s own', () => {
  const box =
    '<w:r><w:drawing><wp:anchor xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="2" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/>' +
    '<wp:positionH relativeFrom="page"><wp:posOffset>900000</wp:posOffset></wp:positionH><wp:positionV relativeFrom="page"><wp:posOffset>900000</wp:posOffset></wp:positionV>' +
    '<wp:extent cx="2540000" cy="1905000"/><wp:wrapNone/><wp:docPr id="5" name="b"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">' +
    '<wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:cNvSpPr txBox="1"/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="2540000" cy="1905000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="FFFF00"/></a:solidFill></wps:spPr>' +
    '<wps:txbx><w:txbxContent><w:p><w:r><w:t>Boxed</w:t></w:r></w:p></w:txbxContent></wps:txbx><wps:bodyPr><a:noAutofit/></wps:bodyPr></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>';
  const over = (rPr: string): Array<string> =>
    states(
      convertDocxToPdfSync(
        buildDocxFromBody(`<w:p>${box}<w:r><w:rPr>${rPr}</w:rPr><w:t>Last words</w:t></w:r></w:p>`),
        { fonts: FONTS },
      ),
    );

  it.each([
    ['faked bold', '<w:b/>', /^2 /],
    ['narrowed', '<w:w w:val="66"/>', / 66 /],
    ['spaced out', '<w:spacing w:val="60"/>', / 3$/],
  ])('are plain in a document whose last ones are %s', (_, rPr, own) => {
    const drawn = over(rPr);
    expect(drawn[0]).toMatch(own);
    expect(drawn.at(-1)).toBe(PLAIN);
  });

  it('are plain over a sheet whose footer is in Arial Narrow', () => {
    const drawn = states(
      convertXlsxToPdfSync(
        buildXlsx({
          rows: [['Cell']],
          sheetShape: { text: 'Boxed', anchor: { from: [1, 1], to: [4, 6] } },
          headerFooter: { oddFooter: '&L&"Arial Narrow,Regular"Narrow' },
        }),
        { fonts: FONTS },
      ),
    );
    expect(drawn).toContain('0 82 0');
    expect(drawn.at(-1)).toBe(PLAIN);
  });
});
