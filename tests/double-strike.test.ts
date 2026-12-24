import { readFileSync } from 'node:fs';

import { strFromU8, unzipSync } from 'fflate';
import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import { buildXlsx } from './fixtures/build-xlsx';
import type { RunProperties } from '@/core/document-model';
import { Ream } from '@/core/converter/ream';

// §17.3.2.9 `w:dstrike` — two lines through the words, where §17.3.2.37
// `w:strike` has one. tdf131776_StrikeoutGroupShapeText.docx strikes words of a
// group so; they had no line at all.

const FONTS = {
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
  bold: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Bold.ttf')),
};
const docx = (rPr: string): Uint8Array =>
  buildDocxFromBody(
    `<w:p><w:r><w:rPr>${rPr}<w:sz w:val="40"/></w:rPr><w:t>gone</w:t></w:r></w:p>`,
    {
      stylesXml:
        '<w:style w:type="character" w:styleId="Twice"><w:name w:val="Twice"/>' +
        '<w:rPr><w:dstrike/></w:rPr></w:style>',
    },
  );
const wordOf = (file: Uint8Array): RunProperties => {
  const [el] = Ream.parse(file).flow.body;
  return el?.kind === 'paragraph' ? el.paragraph.runs[0]!.properties : {};
};
/** The lines through the word, on the page. */
const linesOf = async (rPr: string): Promise<Array<number>> => {
  const pages = await Ream.parse(docx(rPr)).convert('svg', { fonts: FONTS });
  const svg = typeof pages === 'string' ? pages : new TextDecoder().decode(pages);
  return [...svg.matchAll(/<rect [^>]*?y="([\d.]+)" width="[\d.]+" height="1\.2" fill/gu)].map(
    ([, y]) => Number(y),
  );
};

describe('words struck through twice', () => {
  it('are so read from Word', () => {
    expect(wordOf(docx('<w:dstrike/>'))).toMatchObject({ strike: true, doubleStrike: true });
    expect(wordOf(docx('<w:strike/>')).doubleStrike).toBeUndefined();
    expect(wordOf(docx('<w:dstrike w:val="0"/>')).strike ?? false).toBe(false);
  });

  it('have two lines through them, one at either side of the place of one', async () => {
    const [one, ...none] = await linesOf('<w:strike/>');
    expect(none).toEqual([]);
    const [over, below] = await linesOf('<w:dstrike/>');
    expect((over! + below!) / 2).toBeCloseTo(one!, 1);
    expect(below! - over!).toBeCloseTo(2.4, 1);
  });

  it('take both from a style, and give both back', async () => {
    const styled = '<w:rStyle w:val="Twice"/>';
    expect(await linesOf(styled)).toHaveLength(2);
    expect(await linesOf(`${styled}<w:dstrike w:val="0"/>`)).toHaveLength(0);
  });

  it('are so written to a .docx and an HTML page', async () => {
    const out = await Ream.parse(docx('<w:dstrike/>')).convert('docx');
    const xml = strFromU8(unzipSync(out)['word/document.xml']!);
    expect(xml).toContain('<w:dstrike');
    expect(xml).not.toContain('<w:strike');
    expect(wordOf(out)).toMatchObject({ strike: true, doubleStrike: true });
    const html = await Ream.parse(docx('<w:dstrike/>')).convert('html');
    const page = typeof html === 'string' ? html : new TextDecoder().decode(html);
    expect(page).toContain('text-decoration-line:line-through;text-decoration-style:double');
  });

  it('are so written to an .xlsx, in a box of a sheet', async () => {
    const struck = (kind: string): string =>
      `<a:p><a:r><a:rPr lang="en-US" sz="2000" strike="${kind}"/><a:t>gone</a:t></a:r></a:p>`;
    const rawAnchorXml =
      '<xdr:absoluteAnchor><xdr:pos x="0" y="0"/><xdr:ext cx="2000000" cy="900000"/>' +
      '<xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="2" name="B"/><xdr:cNvSpPr txBox="1"/>' +
      '</xdr:nvSpPr><xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="2000000" cy="900000"/></a:xfrm>' +
      '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr><xdr:txBody><a:bodyPr/><a:lstStyle/>' +
      `${struck('dblStrike')}${struck('sngStrike')}</xdr:txBody></xdr:sp><xdr:clientData/>` +
      '</xdr:absoluteAnchor>';
    const out = await Ream.parse(
      buildXlsx({ rows: [['x']], sheetShape: { rawAnchorXml } }),
    ).convert('xlsx');
    const drawing = Object.entries(unzipSync(out)).find(([name]) =>
      /drawing\d*\.xml$/u.test(name),
    )!;
    expect([...strFromU8(drawing[1]).matchAll(/strike="(\w+)"/gu)].map(([, kind]) => kind)).toEqual(
      ['dblStrike', 'sngStrike'],
    );
  });
});
