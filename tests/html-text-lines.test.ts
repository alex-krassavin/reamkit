import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import { buildPptx } from './fixtures/build-pptx';
import { buildXlsx } from './fixtures/build-xlsx';
import { Ream } from '@/core/converter/ream';

const htmlOf = async (bytes: Uint8Array): Promise<string> =>
  new TextDecoder().decode(await Ream.parse(bytes).convert('html'));

/** The looks of the paragraph that holds a text, and of the span that text is in. */
function looksOf(html: string, text: string): { paragraph: string; letters: string } {
  const at = html.indexOf(`>${text}<`);
  const before = html.slice(0, at);
  const styleOf = (tag: string): string =>
    /style="([^"]*)"/u.exec(before.slice(before.lastIndexOf(tag)))![1]!;
  return { paragraph: styleOf('<p '), letters: styleOf('<span ') };
}

const run = (text: string, halfPoints: number, face = 'Calibri'): string =>
  `<w:r><w:rPr><w:rFonts w:ascii="${face}" w:hAnsi="${face}"/><w:sz w:val="${halfPoints}"/></w:rPr>` +
  `<w:t xml:space="preserve">${text}</w:t></w:r>`;

const paragraph = (runs: string, line = 240): string =>
  `<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="${line}" w:lineRule="auto"/></w:pPr>${runs}</w:p>`;

describe('a line of a Word text in HTML is as high as its letters make it', () => {
  it('and spaced in lines of the face (§17.3.1.33), outside tables as in them', async () => {
    const html = await htmlOf(
      buildDocxFromBody(paragraph(run('single', 16)) + paragraph(run('wide', 22), 276)),
    );
    expect(looksOf(html, 'single').paragraph).toMatch(/Calibri.*font-size:8pt;line-height:1.22$/u);
    expect(looksOf(html, 'wide').paragraph).toMatch(/Calibri.*font-size:11pt;line-height:1.4$/u);
  });

  it('whatever the size of the blanks beside them, but for those that stand as letters do', async () => {
    const html = await htmlOf(
      buildDocxFromBody(
        paragraph(run(' ', 144) + run('spaces', 22)) +
          paragraph(run('\u00a0', 144) + run('fixed', 22)),
      ),
    );
    expect(looksOf(html, 'spaces').paragraph).toMatch(/font-size:11pt/u);
    expect(html).toMatch(/font-size:72pt;line-height:0"> <\/span>/u);
    expect(html).not.toMatch(/font-size:72pt;line-height:0">\u00a0<\/span>/u);
  });

  it('by the face of most of its letters, where two of one size would make it higher', async () => {
    const html = await htmlOf(
      buildDocxFromBody(paragraph(run('*', 22, 'Symbol') + run('of a list', 22))),
    );
    const { paragraph: own, letters } = looksOf(html, 'of a list');
    expect(own).toMatch(/^font-family:'Calibri'/u);
    expect(letters).not.toContain('line-height');
    expect(html).toMatch(/<span style="font-family:'Symbol'[^"]*;line-height:0">/u);
  });
});

describe('a line of a slide in HTML', () => {
  const EMU = 12700;
  const box = (paragraphs: string): Uint8Array =>
    buildPptx([
      '<p:sp><p:nvSpPr><p:cNvPr id="2" name="Box"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr>' +
        `<a:xfrm><a:off x="0" y="0"/><a:ext cx="${300 * EMU}" cy="${200 * EMU}"/></a:xfrm>` +
        `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr/>${paragraphs}</p:txBody></p:sp>`,
    ]);
  const words = (text: string): string =>
    `<a:r><a:rPr lang="en-US" sz="1800"/><a:t>${text}</a:t></a:r>`;

  it('is 1.2 of its letters high, spaced in shares of that (§21.1.2.2.5)', async () => {
    const spaced = '<a:pPr><a:lnSpc><a:spcPct val="90000"/></a:lnSpc></a:pPr>';
    const html = await htmlOf(
      box(`<a:p>${words('plain')}</a:p><a:p>${spaced}${words('close')}</a:p>`),
    );
    expect(looksOf(html, 'plain').paragraph).toMatch(/font-size:18pt;line-height:1.2$/u);
    expect(looksOf(html, 'close').paragraph).toMatch(/font-size:18pt;line-height:1.08$/u);
  });

  it('however large its bullet is', async () => {
    const bullet = '<a:pPr><a:buSzPct val="300000"/><a:buChar char="•"/></a:pPr>';
    const html = await htmlOf(box(`<a:p>${bullet}${words('item')}</a:p>`));
    expect(looksOf(html, 'item').paragraph).toMatch(/font-size:18pt;line-height:1.2$/u);
    expect(html).toMatch(/font-size:54pt[^"]*line-height:0">•/u);
  });
});

describe('a line of a text box on a sheet in HTML', () => {
  it('is as high as Excel sets the face, of Times New Roman without the gap Word leaves', async () => {
    const words = (text: string, face: string): string =>
      `<a:p><a:r><a:rPr lang="en-US" sz="2000"><a:latin typeface="${face}"/></a:rPr><a:t>${text}</a:t></a:r></a:p>`;
    const body =
      '<xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="2" name="Box"/><xdr:cNvSpPr txBox="1"/></xdr:nvSpPr><xdr:spPr>' +
      '<a:xfrm><a:off x="0" y="0"/><a:ext cx="2540000" cy="1270000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr>' +
      `<xdr:txBody><a:bodyPr/>${words('sans', 'Calibri')}${words('roman', 'Times New Roman')}</xdr:txBody></xdr:sp>`;
    const sheet = { name: 'Sheet1', rows: [['a']] };
    const html = await htmlOf(buildXlsx({ sheets: [sheet], sheetShape: { rawShapeXml: body } }));
    expect(looksOf(html, 'sans').paragraph).toMatch(/font-size:20pt;line-height:1.22$/u);
    expect(looksOf(html, 'roman').paragraph).toMatch(/font-size:20pt;line-height:1.11$/u);
  });
});
