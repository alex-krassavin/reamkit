import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import { buildXlsx } from './fixtures/build-xlsx';
import { Ream } from '@/core/converter/ream';

const htmlOf = async (file: Uint8Array): Promise<string> =>
  new TextDecoder().decode(await Ream.parse(file).convert('html'));

/** The tag and its size, then how far off the line the letters in it stand and their size. */
function smallLetters(html: string, text: string): ReadonlyArray<string> {
  const found = new RegExp(
    `<(su[pb])[^>]*font-size:([^;"]*)(?:;line-height:0)?"[^>]*>(?:<a [^>]*>)?` +
      `<span[^>]*vertical-align:([^;"]*)[^>]*font-size:([^;"]*)[^>]*>${text}<`,
    'u',
  ).exec(html);
  return found ? found.slice(1) : [];
}

const run = (family: string, halfPoints: number, align: string, text: string): string =>
  `<w:r><w:rPr><w:rFonts w:ascii="${family}" w:hAnsi="${family}"/><w:sz w:val="${halfPoints}"/>` +
  `<w:vertAlign w:val="${align}"/></w:rPr><w:t>${text}</w:t></w:r>`;

describe('raised and lowered letters in HTML stand as on the page', () => {
  it('of a Word document at the size and the distance of their face (§17.3.2.42)', async () => {
    const html = await htmlOf(
      buildDocxFromBody(
        `<w:p>${run('Arial', 22, 'superscript', 'up')}${run('Arial', 22, 'subscript', 'down')}` +
          `${run('Cambria', 24, 'superscript', 'low')}${run('No Such Face', 22, 'superscript', 'any')}</w:p>`,
      ),
    );
    // Word's own: 7 of 11 pt, held to 4 by the line's top; Cambria's 503 of 2048.
    expect(smallLetters(html, 'up')).toEqual(['sup', '11pt', '4pt', '7pt']);
    expect(smallLetters(html, 'down')).toEqual(['sub', '11pt', '-1pt', '7pt']);
    expect(smallLetters(html, 'low')).toEqual(['sup', '12pt', '3pt', '8pt']);
    expect(smallLetters(html, 'any')).toEqual(['sup', '11pt', '4pt', '7pt']);
  });

  it("and leave their line as high as their run's own size makes it", async () => {
    const html = await htmlOf(
      buildDocxFromBody(`<w:p>${run('Arial', 22, 'superscript', 'x')}</w:p>`),
    );
    expect(html).toMatch(/<sup style="font-family:[^"]*Arial[^"]*;font-size:11pt"><span/u);
    expect(html).toContain('sup,sub{vertical-align:baseline}sup span,sub span{line-height:0}');
  });

  it("of a note's mark in its run's own looks", async () => {
    const html = await htmlOf(
      buildDocxFromBody(
        '<w:p><w:r><w:t>text</w:t></w:r><w:r><w:rPr><w:color w:val="C00000"/><w:sz w:val="40"/></w:rPr>' +
          '<w:footnoteReference w:id="1"/></w:r></w:p>',
        {
          footnotesXml: '<w:footnote w:id="1"><w:p><w:r><w:t>note</w:t></w:r></w:p></w:footnote>',
        },
      ),
    );
    expect(html).toMatch(
      /<sup style="[^"]*font-size:20pt"><a href="#fn-1"[^>]*><span style="[^"]*font-size:13pt;color:#C00000">1</u,
    );
  });

  it('of a sheet at two thirds of the size, a third of it up', async () => {
    const html = await htmlOf(
      buildXlsx({
        rows: [['H up']],
        sharedStringsXml:
          '<si><r><t>H</t></r><r><rPr><vertAlign val="superscript"/><sz val="12"/><rFont val="Calibri"/></rPr>' +
          '<t>up</t></r></si>',
      }),
    );
    expect(smallLetters(html, 'up')).toEqual(['sup', '12pt', '4pt', '7.92pt']);
  });
});
