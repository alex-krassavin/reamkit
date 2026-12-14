// ECMA-376 Part 1 §17.3.1.37 — a paragraph's tab stops join the ones its
// style (and its list level) give it: a stop of its own at the same place
// replaces the inherited one, and a `clear` stop (§17.18.90) takes one away.
// Word writes `clear` for exactly that, and LibreOffice reads it so.

import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import type { Paragraph } from '@/core/document-model';
import { Ream } from '@/core/converter/ream';
import { twipsToPt } from '@/core/ir';

/** The resolved stops of the first paragraph, as [alignment, twips] pairs. */
function stops(body: string, options: Parameters<typeof buildDocxFromBody>[1] = {}): Array<string> {
  const flow = Ream.parse(buildDocxFromBody(body, options)).flow;
  const first = flow.body.find((el) => el.kind === 'paragraph') as
    | { kind: 'paragraph'; paragraph: Paragraph }
    | undefined;
  return (first?.paragraph.properties.tabs ?? []).map(
    (t) => `${t.alignment} ${Math.round((t.positionPt / twipsToPt(1)) * 1) / 1}`,
  );
}

const HEADER_STYLE =
  '<w:style w:type="paragraph" w:styleId="Header"><w:name w:val="header"/>' +
  '<w:pPr><w:tabs><w:tab w:val="center" w:pos="4680"/><w:tab w:val="right" w:pos="9360"/>' +
  '</w:tabs></w:pPr></w:style>';

describe('tab stops a paragraph inherits (§17.3.1.37)', () => {
  it("keeps the style's stops beside the paragraph's own", () => {
    // FDO77715.docx's header: the style's centre stop stays, its right stop
    // at 9360 is cleared, and the paragraph's right stop at 10440 replaces it.
    expect(
      stops(
        '<w:p><w:pPr><w:pStyle w:val="Header"/><w:tabs><w:tab w:val="clear" w:pos="9360"/>' +
          '<w:tab w:val="right" w:pos="10440"/></w:tabs></w:pPr><w:r><w:t>x</w:t></w:r></w:p>',
        { stylesXml: HEADER_STYLE },
      ),
    ).toEqual(['center 4680', 'right 10440']);
  });

  it('replaces a stop of the style at the same place', () => {
    expect(
      stops(
        '<w:p><w:pPr><w:pStyle w:val="Header"/><w:tabs><w:tab w:val="left" w:pos="4680"/>' +
          '</w:tabs></w:pPr><w:r><w:t>x</w:t></w:r></w:p>',
        { stylesXml: HEADER_STYLE },
      ),
    ).toEqual(['left 4680', 'right 9360']);
  });

  it("takes a list level's stops too, under the paragraph's own", () => {
    // 2120112713_OpenBrace.docx: a numbered formula whose level sets a `num`
    // stop at 357 twips, in a style with a centre and a right stop.
    const numberingXml =
      '<w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/>' +
      '<w:numFmt w:val="decimal"/><w:lvlText w:val="(%1)"/>' +
      '<w:pPr><w:tabs><w:tab w:val="num" w:pos="357"/><w:tab w:val="left" w:pos="2000"/>' +
      '</w:tabs><w:ind w:left="0" w:firstLine="0"/></w:pPr></w:lvl></w:abstractNum>' +
      '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>';
    const stylesXml =
      '<w:style w:type="paragraph" w:styleId="Formula"><w:name w:val="Formula"/>' +
      '<w:pPr><w:tabs><w:tab w:val="center" w:pos="4962"/><w:tab w:val="right" w:pos="10206"/>' +
      '</w:tabs></w:pPr></w:style>';
    expect(
      stops(
        '<w:p><w:pPr><w:pStyle w:val="Formula"/><w:numPr><w:ilvl w:val="0"/>' +
          '<w:numId w:val="1"/></w:numPr><w:tabs><w:tab w:val="clear" w:pos="2000"/></w:tabs>' +
          '</w:pPr><w:r><w:tab/><w:t>x</w:t></w:r></w:p>',
        { stylesXml, numberingXml },
      ),
    ).toEqual(['left 357', 'center 4962', 'right 10206']);
  });
});
