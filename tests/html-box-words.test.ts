import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import { buildPptx } from './fixtures/build-pptx';
import { buildXlsx } from './fixtures/build-xlsx';
import { Ream } from '@/core/converter/ream';

const htmlOf = async (bytes: Uint8Array): Promise<string> =>
  new TextDecoder().decode(await Ream.parse(bytes).convert('html'));

/** The looks of a box, of what holds its drawing and of what holds its words. */
async function boxOf(bytes: Uint8Array): Promise<{ box: string; drawing: string; words: string }> {
  const html = await htmlOf(bytes);
  const figure = html.slice(0, html.indexOf('>words<')).split('<figure').at(-1)!;
  const [box, drawing, words] = [...figure.matchAll(/<div style="([^"]*)"/gu)].map((m) => m[1]!);
  return { box: box!, drawing: drawing!, words: words! };
}

const EMU = 12700;
const place = `<a:xfrm><a:off x="0" y="0"/><a:ext cx="${200 * EMU}" cy="${50 * EMU}"/></a:xfrm>`;
const rect = `${place}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>`;
const words = '<a:p><a:r><a:rPr lang="en-US" sz="1800"/><a:t>words</a:t></a:r></a:p>';

const slide = (bodyPr = ''): Uint8Array =>
  buildPptx([
    '<p:sp><p:nvSpPr><p:cNvPr id="2" name="Box"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>' +
      `<p:spPr>${rect}</p:spPr><p:txBody><a:bodyPr lIns="12700" tIns="25400" rIns="38100" bIns="50800"${bodyPr}/>${words}</p:txBody></p:sp>`,
  ]);

const sheet = (bodyPr = ''): Uint8Array =>
  buildXlsx({
    sheets: [{ name: 'Sheet1', rows: [['a']] }],
    sheetShape: {
      rawShapeXml:
        '<xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="2" name="Box"/><xdr:cNvSpPr txBox="1"/></xdr:nvSpPr>' +
        `<xdr:spPr>${rect}</xdr:spPr><xdr:txBody><a:bodyPr${bodyPr}/>${words}</xdr:txBody></xdr:sp>`,
    },
  });

const wordBox = (fit: string): Uint8Array =>
  buildDocxFromBody(
    '<w:p><w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing">' +
      `<wp:extent cx="${200 * EMU}" cy="${50 * EMU}"/><wp:docPr id="1" name="b"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">` +
      '<a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">' +
      `<wps:cNvSpPr txBox="1"/><wps:spPr>${rect}</wps:spPr><wps:txbx><w:txbxContent><w:p><w:r><w:t>words</w:t></w:r></w:p></w:txbxContent></wps:txbx>` +
      `<wps:bodyPr>${fit}</wps:bodyPr></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>`,
  );

describe('words that do not fit their box in HTML', () => {
  it('make a box on a slide higher, the insets kept (§21.1.2.1.1)', async () => {
    const { box, words: held } = await boxOf(slide());
    expect(box).toBe('position:relative;display:grid;width:200pt;min-height:50pt;max-width:100%');
    expect(held).toMatch(/^position:relative;min-width:0;padding:2pt 3pt 4pt 1pt;/u);
    expect(held).not.toContain('overflow');
  });

  it('run past its drawing where the page has them, by the anchor', async () => {
    const drawingAt = async (anchor: string): Promise<string> =>
      (await boxOf(slide(` anchor="${anchor}"`))).drawing;
    expect(await drawingAt('t')).toBe('position:absolute;left:0;top:0');
    expect(await drawingAt('ctr')).toBe(
      'position:absolute;left:0;top:0;bottom:0;display:flex;align-items:center',
    );
    expect(await drawingAt('b')).toBe('position:absolute;left:0;bottom:0');
  });

  it('run past a box on a sheet, which stays in its place, but for one that cuts them', async () => {
    const { box, words: held } = await boxOf(sheet());
    expect(box).toMatch(/^position:relative;width:[\d.]+pt;height:[\d.]+pt;/u);
    expect(held).not.toContain('overflow');
    expect((await boxOf(sheet(' vertOverflow="clip"'))).words).toMatch(/;overflow:hidden$/u);
  });

  it('make a Word text box higher too, whatever height it has', async () => {
    for (const fit of ['<a:noAutofit/>', '<a:spAutoFit/>']) {
      const { box, words: held } = await boxOf(wordBox(fit));
      expect(box).toContain('min-height:50pt');
      expect(held).not.toContain('overflow');
    }
  });
});
