import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import { Ream } from '@/core/converter/ream';

const GRID =
  '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:docGrid w:type="lines" w:linePitch="360"/></w:sectPr>';

const paragraph = (halfPoints: number, line = 240, rule = 'auto', more = ''): string =>
  `<w:p><w:pPr>${more}<w:spacing w:before="0" w:after="0" w:line="${line}" w:lineRule="${rule}"/></w:pPr>` +
  `<w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:sz w:val="${halfPoints}"/></w:rPr><w:t>x</w:t></w:r></w:p>`;

const cell = `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc>${paragraph(22)}</w:tc></w:tr></w:tbl>`;

/** The line height of every paragraph of a document whose section has a grid of 18 pt. */
async function linesOf(body: string, settings = ''): Promise<Array<string>> {
  const doc = buildDocxFromBody(body + GRID, settings ? { settingsXml: settings } : {});
  const html = new TextDecoder().decode(await Ream.parse(doc).convert('html'));
  return [...html.matchAll(/<p [^>]*line-height:([^;"]*)/gu)].map((m) => m[1]!);
}

describe('a line on the document grid in HTML (§17.6.5)', () => {
  it('is as many rows high as its letters need, or as its spacing makes of one', async () => {
    const body = paragraph(22) + paragraph(32) + paragraph(22, 276) + paragraph(32, 276);
    expect(await linesOf(body)).toEqual(['18pt', '36pt', '20.7pt', '36pt']);
  });

  it('or as high as it says, where that is more or stated exactly', async () => {
    const body = paragraph(22, 480, 'atLeast') + paragraph(22, 300, 'exact');
    expect(await linesOf(body)).toEqual(['24pt', '15pt']);
  });

  it('but not where its paragraph is off the grid, nor in a table', async () => {
    const off = paragraph(22, 240, 'auto', '<w:snapToGrid w:val="0"/>');
    expect(await linesOf(off + cell + paragraph(22))).toEqual(['1.22', '1.22', '18pt']);
  });

  it('unless the document sets its tables on it (§17.15.3)', async () => {
    const settings = '<w:compat><w:adjustLineHeightInTable/></w:compat>';
    expect(await linesOf(cell + paragraph(22), settings)).toEqual(['18pt', '18pt']);
  });
});
