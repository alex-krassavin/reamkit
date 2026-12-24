import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import { Ream } from '@/core/converter/ream';

const htmlOf = async (body: string): Promise<string> =>
  new TextDecoder().decode(await Ream.parse(buildDocxFromBody(body)).convert('html'));

const EMU = 12700;
const text = (words: string): string => `<w:p><w:r><w:t>${words}</w:t></w:r></w:p>`;
const cell = (content: string): string =>
  `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc>${content}</w:tc></w:tr></w:tbl>`;

/** A text box 386 pt wide, anchored in a paragraph or standing in its line. */
function box(isAnchored: boolean): string {
  const size = `cx="${String(386 * EMU)}" cy="${String(34 * EMU)}"`;
  const shape =
    `<wp:docPr id="1" name="b"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">` +
    '<a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">' +
    `<wps:cNvSpPr txBox="1"/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext ${size}/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr>` +
    `<wps:txbx><w:txbxContent>${text('Glossary')}</w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic>`;
  const ns =
    'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" distT="0" distB="0" distL="0" distR="0"';
  const placed = isAnchored
    ? `<wp:anchor ${ns} simplePos="0" relativeHeight="1" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/>` +
      '<wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>' +
      `<wp:extent ${size}/><wp:wrapNone/>${shape}</wp:anchor>`
    : `<wp:inline ${ns}><wp:extent ${size}/>${shape}</wp:inline>`;
  return `<w:p><w:r><w:drawing>${placed}</w:drawing></w:r></w:p>`;
}

/** What stands out of the flow takes the column's width and asks for none. */
const APART = '<div style="width:0;min-width:100%">';

describe('what floats in a cell of a table in HTML', () => {
  it('has no part in the width of the column where it is a drawing (§20.4.2.3)', async () => {
    const html = await htmlOf(cell(box(true) + text('Acting area')));
    expect(html).toMatch(new RegExp(`<td [^>]*>\\s*${APART}\\s*<figure`, 'u'));
    expect(html.split(APART)).toHaveLength(2);
    expect(html).toMatch(/<\/figure>\s*<\/div>[^]*Acting area[^]*<\/td>/u);
  });

  it('nor where it is a table (§17.4.58)', async () => {
    const inner = cell(text('Floating')).replace(
      '<w:tblPr>',
      '<w:tblPr><w:tblpPr w:leftFromText="141" w:rightFromText="141" w:vertAnchor="text" w:tblpY="1"/>',
    );
    expect(await htmlOf(cell(inner + text('After')))).toMatch(
      new RegExp(`<td [^>]*>\\s*${APART}\\s*<table`, 'u'),
    );
    expect(await htmlOf(cell(cell(text('Not')) + text('After')))).not.toContain(APART);
  });

  it('and one that stands in the line has, as before; so has none outside a table', async () => {
    expect(await htmlOf(cell(box(false) + text('Acting area')))).not.toContain(APART);
    expect(await htmlOf(box(true) + text('Acting area'))).not.toContain(APART);
  });
});
