// §17.3.1.37 `w:tab` — words after a tab begin at its stop in HTML, as on the page, and what a
// leader fills, a table of contents' dots, is filled. Every tab was a gap of 18 pt.

import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import { buildPptx } from './fixtures/build-pptx';
import { buildXlsx } from './fixtures/build-xlsx';
import { Ream } from '@/core/converter/ream';

const htmlOf = async (bytes: Uint8Array): Promise<string> =>
  new TextDecoder().decode(await Ream.parse(bytes).convert('html'));
const TIMES =
  '<w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/><w:sz w:val="20"/></w:rPr>';
/** A paragraph of Times at 10 pt, "\t" in it a tab. */
const para = (pPr: string, text: string, rPr = ''): string =>
  `<w:p><w:pPr>${pPr}</w:pPr><w:r>${TIMES.replace('<w:sz', `${rPr}<w:sz`)}` +
  `${text
    .split('\t')
    .map((part) => `<w:t xml:space="preserve">${part}</w:t>`)
    .join('<w:tab/>')}</w:r></w:p>`;
/** The boxes before the tabs: how wide each is, with its words. */
const boxes = (html: string): Array<[number, string]> =>
  [
    ...html.matchAll(
      /<span class="(?:tab|mark)" style="min-inline-size:(?:min\()?([\d.]+)pt[^"]*">(.*?)<\/span><\/span>/gu,
    ),
  ].map(([, wide, inner]) => [Number(wide), `${inner!}</span>`.replaceAll(/<[^>]*>/gu, '')]);

describe('tab stops in HTML', () => {
  it("begins the words at the paragraph's own stops", async () => {
    const tabs =
      '<w:tabs><w:tab w:val="left" w:pos="1440"/><w:tab w:val="left" w:pos="4000"/></w:tabs>';
    const html = await htmlOf(buildDocxFromBody(para(tabs, 'One\tTwo\tThree')));
    expect(boxes(html)).toEqual([
      [72, 'One'],
      [128, 'Two'],
    ]);
  });

  it("begins a list's words at the hanging indent", async () => {
    const ind = '<w:ind w:left="720" w:hanging="360"/>';
    const html = await htmlOf(
      buildDocxFromBody(para(ind, '1.\tWords') + para(ind, '10.10.\tWords')),
    );
    // The second number is longer than the indent: its words go on to the next automatic stop.
    expect(boxes(html)).toEqual([
      [18, '1.'],
      [54, '10.10.'],
    ]);
  });

  it("goes by the document's own automatic stops", async () => {
    const settingsXml = '<w:defaultTabStop w:val="708"/>';
    const html = await htmlOf(buildDocxFromBody(para('', 'Word\tWord\t\tWord'), { settingsXml }));
    expect(boxes(html).map(([wide]) => wide)).toEqual([35.4, 35.4]);
    expect(html).toContain('<span class="tab" style="min-inline-size:35.4pt"></span>');
  });

  it('fills the way to a right stop with its leader, and ends the number there', async () => {
    const tabs = '<w:tabs><w:tab w:val="right" w:leader="dot" w:pos="9000"/></w:tabs>';
    const html = await htmlOf(buildDocxFromBody(para(tabs, 'Chapter\t12')));
    expect(html).toMatch(
      /<span class="tab way" style="min-inline-size:min\(450pt,100%\)"><span>.*?Chapter.*?<\/span><\/span><span class="gap" aria-hidden="true" style="[^"]*" data-fill="\.{225}"><\/span><span class="end">.*?12.*?<\/span><\/span>/u,
    );
  });

  it('ends a right stop past the margin at the margin', async () => {
    const tabs = '<w:tabs><w:tab w:val="right" w:pos="12000"/></w:tabs>';
    const html = await htmlOf(buildDocxFromBody(para(tabs, 'Left\tRight')));
    const column = /<article style="max-width: ([\d.]+)pt">/u.exec(html)![1]!;
    expect(html).toContain(`<span class="tab way" style="min-inline-size:min(${column}pt,100%)"`);
  });

  it('puts words about a centre stop, and a number with its point at a decimal one', async () => {
    const at = (val: string): string => `<w:tabs><w:tab w:val="${val}" w:pos="4000"/></w:tabs>`;
    const body = para(at('center'), 'A\tnnnn') + para(at('decimal'), 'A\t1111.5');
    const [centre, decimal] = boxes(await htmlOf(buildDocxFromBody(body)));
    // Four letters of half an em each: 20 pt, of which 10 stand before the stop, or all four.
    expect(centre![0]).toBeCloseTo(190, 0);
    expect(decimal![0]).toBeCloseTo(180, 0);
  });

  it('draws the line of an underlined tab', async () => {
    const html = await htmlOf(buildDocxFromBody(para('', 'Name:\t', '<w:u w:val="single"/>')));
    expect(html).toMatch(
      /<span class="gap" aria-hidden="true" style="[^"]*underline[^"]*" data-fill="\u00a0+"><\/span>/u,
    );
  });

  it('takes a tab no stop is left for to the next line', async () => {
    const right = '<w:ind w:right="7000"/>';
    const words = 'n'.repeat(22);
    const html = await htmlOf(buildDocxFromBody(para(right, `${words}\tWord`)));
    // The words stand in line, the way to the first stop of the next one after them.
    expect(boxes(html)).toEqual([]);
    expect(html).toMatch(
      new RegExp(`${words}</span><span class="tab" style="min-inline-size:36pt"></span>`, 'u'),
    );
  });

  it("begins a slide's words the indent's length from where the bullet does", async () => {
    const pPr = '<a:pPr marL="342900" indent="-342900"><a:buChar char="•"/></a:pPr>';
    const slide =
      '<p:sp><p:nvSpPr><p:cNvPr id="2" name="t"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="0" y="0"/>' +
      '<a:ext cx="5000000" cy="2000000"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr><p:txBody><a:bodyPr/>' +
      `<a:p>${pPr}<a:r><a:rPr lang="en-US" sz="1800"/><a:t>Words</a:t></a:r></a:p></p:txBody></p:sp>`;
    const html = await htmlOf(buildPptx([slide]));
    expect(html).toMatch(
      /<span class="mark" style="min-inline-size:27pt">.*?•.*?<\/span><\/span>/u,
    );
  });

  it('leaves a page without tabs, and a tab in a cell of a sheet, as they were', async () => {
    const plain = await htmlOf(buildDocxFromBody(para('', 'Words')));
    expect(plain).not.toContain('class="tab"');
    expect(plain).not.toContain('.way{');
    const sheet = await htmlOf(buildXlsx({ sheets: [{ name: 'S', rows: [['a\tb']] }] }));
    expect(sheet).toContain('a<span class="tab"></span>b');
  });
});
