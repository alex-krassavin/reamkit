// Several blanks in a row, and those a line begins with, are shown in HTML as on the page. A
// browser shows one of several and none at a line's beginning (CSS Text 3 §4.1.1, §4.1.2).

import { describe, expect, it } from 'vitest';
import { buildDocxFromBody } from './fixtures/build-docx';
import { buildPptx } from './fixtures/build-pptx';
import { buildXlsx } from './fixtures/build-xlsx';
import { Ream } from '@/core/converter/ream';

const KEEPS = 'white-space-collapse:preserve';

const run = (text: string, look = ''): string =>
  `<w:r><w:rPr>${look}</w:rPr><w:t xml:space="preserve">${text}</w:t></w:r>`;
const para = (runs: string, jc = 'left'): string =>
  `<w:p><w:pPr><w:jc w:val="${jc}"/></w:pPr>${runs}</w:p>`;

const textBox = (paragraphs: string): string =>
  '<p:sp><p:nvSpPr><p:cNvPr id="2" name="Box"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>' +
  '<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="3600000" cy="900000"/></a:xfrm>' +
  '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>' +
  `<p:txBody><a:bodyPr/>${paragraphs}</p:txBody></p:sp>`;

const htmlOf = async (bytes: Uint8Array): Promise<string> =>
  new TextDecoder().decode(await Ream.parse(bytes).convert('html'));

/** The paragraph's style and what is in it, without its marks. */
async function paragraph(body: string): Promise<{ style: string; text: string }> {
  const html = await htmlOf(buildDocxFromBody(body));
  const [, style = '', inner = ''] = /<p(?: style="([^"]*)")?>(.*?)<\/p>/u.exec(html) ?? [];
  return { style, text: inner.replaceAll('<br/>', '\n').replace(/<[^>]*>/gu, '') };
}

describe('blanks in HTML', () => {
  it('keeps several in a row, in one run or in two', async () => {
    const form = await paragraph(para(run('Name (          )')));
    expect(form.style).toContain(KEEPS);
    expect(form.text).toBe('Name (          )');
    expect((await paragraph(para(run('20 ') + run(' g.')))).style).toContain(KEEPS);
  });

  it('keeps those a paragraph or a line begins with', async () => {
    expect((await paragraph(para(run('   ahead')))).style).toContain(KEEPS);
    const second = run('one').replace('</w:r>', '<w:br/></w:r>') + run(' two');
    expect((await paragraph(para(second))).style).toContain(KEEPS);
  });

  it('leaves a paragraph with single ones as it was, whatever it ends in', async () => {
    expect((await paragraph(para(run('one two three  ')))).style).not.toContain('white-space');
  });

  it('keeps those at the end that have a line under them', async () => {
    const line = await paragraph(para(run('Name: ') + run('        ', '<w:u w:val="single"/>')));
    expect(line.style).toContain(KEEPS);
    expect(line.text).toBe('Name:         ');
  });

  it('leaves out those at the end of a centred line, where they would move it', async () => {
    const centred = await paragraph(para(run('one   two') + run('      '), 'center'));
    expect(centred.style).toContain(KEEPS);
    expect(centred.text).toBe('one   two');
  });

  it('gives the blanks a bullet of a slide ends in no room', async () => {
    const slide = (words: string): string =>
      textBox(
        `<a:p><a:pPr marL="0" indent="0"><a:buChar char="•"/></a:pPr><a:r><a:t>${words}</a:t></a:r></a:p>`,
      );
    const single = await htmlOf(buildPptx([slide('Who is it')]));
    expect(single).toContain('Who is it');
    expect(single).not.toContain(KEEPS);
    const several = await htmlOf(buildPptx([slide('Who   is it')]));
    expect(several).toContain(KEEPS);
    expect(several).toMatch(/•<\/span>/u);
  });

  it('does not let the text of a cell wrap that keeps to one line', async () => {
    const html = await htmlOf(buildXlsx({ sheets: [{ name: 'S', rows: [['a   b']] }] }));
    expect(html).toMatch(
      new RegExp(`<td[^>]*white-space:nowrap[^>]*>.*?${KEEPS}[^>]*>.*?a {3}b`, 'su'),
    );
  });
});
