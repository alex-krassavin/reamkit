import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import { Ream } from '@/core/converter/ream';

const htmlOf = async (body: string): Promise<string> =>
  new TextDecoder().decode(await Ream.parse(buildDocxFromBody(body)).convert('html'));

const paragraph = (words = ''): string => `<w:p>${words && `<w:r><w:t>${words}</w:t></w:r>`}</w:p>`;
const cell = (content: string, isHidden = true): string =>
  `<w:tc><w:tcPr>${isHidden ? '<w:hideMark/>' : ''}</w:tcPr>${content}</w:tc>`;
const table = (height: string, ...rows: ReadonlyArray<string>): string =>
  '<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid>' +
  `${rows.map((cells) => `<w:tr><w:trPr>${height}</w:trPr>${cells}</w:tr>`).join('')}</w:tbl>`;

/** Whether each paragraph of a document's cells asks for a height, in their order. */
const asked = (html: string): ReadonlyArray<boolean> =>
  [...html.matchAll(/(<div style="height:0;overflow:hidden">)?\s*<p[ >]/gu)].map((m) => !m[1]);

describe('a low row of a Word table in HTML', () => {
  it('is as low as it says where its cells hide their marks (§17.4.20)', async () => {
    const low = '<w:trHeight w:val="23"/>';
    const rows = [paragraph('text'), paragraph(), paragraph() + paragraph()];
    const html = await htmlOf(table(low, ...rows.map((content) => cell(content))));
    // The last one alone is hidden, and only where nothing is in it.
    expect(asked(html)).toEqual([true, false, true, false]);
    expect(asked(await htmlOf(table(low, cell(paragraph(), false))))).toEqual([true]);
  });

  it('but for the mark of the first cell of the document, which counts', async () => {
    const two = table('', cell(paragraph()) + cell(paragraph()), cell(paragraph()));
    expect(asked(await htmlOf(two))).toEqual([true, false, false]);
    expect(asked(await htmlOf(paragraph('text') + two))).toEqual([true, false, false, false]);
  });

  it('is as low where its height is an exact one and nothing is in it (§17.4.81)', async () => {
    const exact = '<w:trHeight w:val="23" w:hRule="exact"/>';
    const empty = cell(paragraph() + paragraph(), false);
    expect(asked(await htmlOf(table(exact, empty)))).toEqual([false, false]);
    // Its words are still to be read, though the page cuts them.
    expect(asked(await htmlOf(table(exact, cell(paragraph('text'), false))))).toEqual([true]);
    expect(asked(await htmlOf(table('<w:trHeight w:val="23"/>', empty)))).toEqual([true, true]);
  });
});
