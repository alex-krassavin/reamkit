import { describe, expect, it } from 'vitest';
import { strFromU8, unzipSync } from 'fflate';

import { buildPptx } from './fixtures/build-pptx';

import { Ream } from '@/index';

// A slide's drawings stand at their places, and Word's by rules of its own: a
// deck written as a Word document states them so that Word sets them in place.

const EMU = 12700;
const paragraph = (text: string): string =>
  `<a:p>` + `<a:r><a:rPr lang="en-US" sz="1800"/><a:t>${text}</a:t></a:r></a:p>`;
const box = (paragraphs: string): string =>
  `<p:sp><p:nvSpPr><p:cNvPr id="2" name="Box"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>` +
  `<p:spPr><a:xfrm><a:off x="${72 * EMU}" y="${72 * EMU}"/><a:ext cx="${300 * EMU}" cy="${200 * EMU}"/></a:xfrm>` +
  `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>` +
  `<p:txBody><a:bodyPr/>${paragraphs}</p:txBody></p:sp>`;
const table = (cells: ReadonlyArray<string>, margins = ''): string =>
  `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="4" name="Table"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>` +
  `<p:xfrm><a:off x="${36 * EMU}" y="${126 * EMU}"/><a:ext cx="${400 * EMU}" cy="${60 * EMU}"/></p:xfrm>` +
  `<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr/>` +
  `<a:tblGrid>${cells.map(() => `<a:gridCol w="${200 * EMU}"/>`).join('')}</a:tblGrid><a:tr h="${30 * EMU}">` +
  cells
    .map((text) => `<a:tc><a:txBody><a:bodyPr/>${text}</a:txBody><a:tcPr${margins}/></a:tc>`)
    .join('') +
  `</a:tr></a:tbl></a:graphicData></a:graphic></p:graphicFrame>`;

const documentOf = async (...slides: ReadonlyArray<string>): Promise<string> =>
  strFromU8(unzipSync(await Ream.parse(buildPptx(slides)).convert('docx'))['word/document.xml']!);
describe('a deck written as a Word document', () => {
  it('keeps a table that ends its slide on that slide’s page', async () => {
    const xml = await documentOf(table([paragraph('one')]), box(paragraph('next')));
    // Word hangs it off the paragraph after it: not the one that opens the next page.
    const after = xml.slice(xml.indexOf('</w:tbl>') + '</w:tbl>'.length);
    expect(after).toMatch(
      /^<w:p><w:pPr><w:spacing [^>]*w:line="20" w:lineRule="exact"\/><\/w:pPr><\/w:p><w:p><w:pPr><w:pageBreakBefore\/>/u,
    );
  });

  it('keeps the widths of a table’s columns, whatever their words', async () => {
    const xml = await documentOf(table([paragraph('one'), paragraph('two')]));
    expect(xml).toContain('<w:tblLayout w:type="fixed"/>');
    expect(xml).toContain('<w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid>');
  });

  it('stands a table at its place by its first cell’s text, as Word does', async () => {
    const xml = await documentOf(table([paragraph('one')], ` marL="${10 * EMU}"`));
    // 36 and 10 points across, 126 down, and the twip Word takes off.
    expect(xml).toContain('w:tblpX="921" w:tblpY="2521"');
  });

  it('hangs a table that something follows on its slide off that', async () => {
    const xml = await documentOf(table([paragraph('one')]) + box(paragraph('two')), box(''));
    expect(xml.slice(xml.indexOf('</w:tbl>'))).toMatch(/^<\/w:tbl><w:p><w:r><w:drawing>/u);
  });
});
