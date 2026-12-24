// The spaces round a paragraph that the page leaves out are left out of HTML too: an automatic
// one (§17.3.1.1, §17.3.1.3) at the document's beginning, at the edges of a cell and between the
// items of a list. They stood there, 14 pt each, and rows of a table were 28 pt too high.

import { describe, expect, it } from 'vitest';
import { buildDocxFromBody } from './fixtures/build-docx';
import { Ream } from '@/core/converter/ream';

const AUTO = '<w:spacing w:beforeAutospacing="1" w:afterAutospacing="1"/>';
const ITEM = '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>';
const LIST = {
  numberingXml:
    '<w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/>' +
    '<w:lvlText w:val="%1."/></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>',
};

const para = (text: string, properties = AUTO): string =>
  `<w:p><w:pPr>${properties}</w:pPr><w:r><w:t>${text}</w:t></w:r></w:p>`;
const cell = (words: string): string =>
  `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc>${words}</w:tc></w:tr></w:tbl>`;

/** The spaces before and after each paragraph, by its words. */
async function spacesOf(body: string, parts = {}): Promise<Record<string, string>> {
  const bytes = await Ream.parse(buildDocxFromBody(body, parts)).convert('html');
  const html = new TextDecoder().decode(bytes);
  const found: Record<string, string> = {};
  for (const [, style = '', inner = ''] of html.matchAll(/<p(?: style="([^"]*)")?>(.*?)<\/p>/gu)) {
    const words = /[A-Z]\w+/u.exec(inner.replace(/<[^>]*>/gu, ''))?.[0];
    const side = (name: string): string =>
      new RegExp(`margin-${name}:([\\d.]+)pt`, 'u').exec(style)?.[1] ?? '0';
    if (words) found[words] = `${side('top')} ${side('bottom')}`;
  }
  return found;
}

describe('automatic spaces in HTML', () => {
  it('leaves them out over the first paragraph of a cell and under its last', async () => {
    const table = cell(para('First') + para('Middle') + para('Last'));
    expect(await spacesOf(para('Above', '') + table)).toMatchObject({
      First: '0 14',
      Middle: '14 14',
      Last: '14 0',
    });
  });

  it('keeps the one under a list item that ends a cell', async () => {
    const table = cell(para('Only', ITEM + AUTO));
    expect(await spacesOf(para('Above', '') + table, LIST)).toMatchObject({ Only: '0 14' });
  });

  it('leaves out the one over the document, and keeps those in it', async () => {
    expect(await spacesOf(para('First') + para('Second'))).toEqual({
      First: '0 14',
      Second: '14 14',
    });
  });

  it('gives none between two items of one list', async () => {
    const items = para('One', ITEM + AUTO) + para('Two', ITEM + AUTO);
    expect(await spacesOf(para('Above', '') + items + para('Below'), LIST)).toMatchObject({
      One: '14 0',
      Two: '0 14',
      Below: '14 14',
    });
  });

  it('keeps a stated space at the edges of a cell', async () => {
    const table = cell(para('Only', '<w:spacing w:before="120" w:after="240"/>'));
    expect(await spacesOf(para('Above', '') + table)).toMatchObject({ Only: '6 12' });
  });
});

describe('contextual spacing in HTML', () => {
  const asks = (style: string): string =>
    `<w:pStyle w:val="${style}"/><w:spacing w:before="120" w:after="240"/><w:contextualSpacing/>`;

  it('leaves out the spaces between paragraphs of one style', async () => {
    const body = para('Above', '') + para('One', asks('L')) + para('Two', asks('L'));
    expect(await spacesOf(body + para('Other', asks('M')))).toMatchObject({
      One: '6 0',
      Two: '0 12',
      Other: '6 12',
    });
  });

  it('leaves the space of the one that does not ask', async () => {
    const plain = '<w:pStyle w:val="L"/><w:spacing w:before="120" w:after="240"/>';
    expect(await spacesOf(para('One', asks('L')) + para('Two', plain))).toEqual({
      One: '6 0',
      Two: '6 12',
    });
  });

  it('goes by it in a cell as well', async () => {
    const table = cell(para('One', asks('L')) + para('Two', asks('L')));
    expect(await spacesOf(para('Above', '') + table)).toMatchObject({ One: '6 0', Two: '0 12' });
  });
});
