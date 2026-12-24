import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import { buildPptx } from './fixtures/build-pptx';
import { Ream } from '@/core/converter/ream';

const htmlOf = async (bytes: Uint8Array): Promise<string> =>
  new TextDecoder().decode(await Ream.parse(bytes).convert('html'));

/** The looks of a table's first paragraph. */
async function paragraphIn(bytes: Uint8Array): Promise<string> {
  const table = /<table.*<\/table>/su.exec(await htmlOf(bytes))![0];
  return /<p style="([^"]*)"/u.exec(table)![1]!;
}

const letters = (face: string, halfPoints: number, text = 'x'): string =>
  `<w:r><w:rPr>${face && `<w:rFonts w:ascii="${face}" w:hAnsi="${face}"/>`}` +
  `<w:sz w:val="${halfPoints}"/></w:rPr><w:t>${text}</w:t></w:r>`;

const spaced = (line: number, rule = 'auto'): string =>
  `<w:spacing w:before="0" w:after="0" w:line="${line}" w:lineRule="${rule}"/>`;

const wordCell = (pPr: string, runs: string): Uint8Array =>
  buildDocxFromBody(
    '<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc>' +
      `<w:p><w:pPr>${pPr}</w:pPr>${runs}</w:p></w:tc></w:tr></w:tbl><w:p/>`,
  );

describe('a line of a Word table in HTML is as high as its letters make it', () => {
  it('not as a browser has its own 12 pt, and in lines of the face (§17.3.1.33)', async () => {
    expect(await paragraphIn(wordCell(spaced(240), letters('Calibri', 16)))).toBe(
      "font-family:'Calibri',Carlito,sans-serif;font-size:8pt;line-height:1.22",
    );
    expect(await paragraphIn(wordCell(spaced(360), letters('Arial', 16)))).toBe(
      "font-family:'Arial',sans-serif;font-size:8pt;line-height:1.72",
    );
  });

  it('as high as the largest, where the paragraph has the size of the smallest', async () => {
    const mixed = letters('Calibri', 16) + letters('Arial', 40);
    expect(await paragraphIn(wordCell(spaced(240), mixed))).toMatch(
      /font-size:8pt;line-height:1.15$/u,
    );
  });

  it("an empty one as its mark's letters (§17.3.1.29)", async () => {
    const mark = '<w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:sz w:val="12"/></w:rPr>';
    expect(await paragraphIn(wordCell(spaced(240) + mark, ''))).toMatch(
      /font-size:6pt;line-height:1.22$/u,
    );
  });

  it("one of a face Word does not know as Times New Roman's", async () => {
    expect(await paragraphIn(wordCell(spaced(240), letters('No Such Face', 16)))).toMatch(
      /line-height:1.15$/u,
    );
  });

  it('or as high as it says at least, where its letters are lower', async () => {
    const least = spaced(300, 'atLeast');
    expect(await paragraphIn(wordCell(least, letters('Calibri', 22)))).toMatch(
      /line-height:15pt$/u,
    );
    expect(await paragraphIn(wordCell(least, letters('Calibri', 48)))).toMatch(
      /line-height:1.22$/u,
    );
  });

  it('and as high as it says, where it says so in points', async () => {
    expect(await paragraphIn(wordCell(spaced(300, 'exact'), letters('Calibri', 16)))).toMatch(
      /font-size:8pt;line-height:15pt$/u,
    );
  });
});

describe("a line of a slide's table in HTML", () => {
  const EMU = 12700;
  const slideCell = (pPr: string): Uint8Array =>
    buildPptx([
      '<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="4" name="Table"/><p:cNvGraphicFramePr/><p:nvPr/>' +
        `</p:nvGraphicFramePr><p:xfrm><a:off x="0" y="0"/><a:ext cx="${200 * EMU}" cy="${30 * EMU}"/></p:xfrm>` +
        '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr/>' +
        `<a:tblGrid><a:gridCol w="${200 * EMU}"/></a:tblGrid><a:tr h="${30 * EMU}"><a:tc><a:txBody><a:bodyPr/>` +
        `<a:p><a:pPr>${pPr}</a:pPr><a:r><a:rPr lang="en-US" sz="800"/><a:t>x</a:t></a:r></a:p></a:txBody><a:tcPr/>` +
        '</a:tc></a:tr></a:tbl></a:graphicData></a:graphic></p:graphicFrame>',
    ]);

  it('is 1.2 of the size high in every face, and spaced in shares of that (§21.1.2.2.5)', async () => {
    expect(await paragraphIn(slideCell(''))).toMatch(/font-size:8pt;line-height:1.2$/u);
    const spacing = '<a:lnSpc><a:spcPct val="90000"/></a:lnSpc>';
    expect(await paragraphIn(slideCell(spacing))).toMatch(/font-size:8pt;line-height:1.08$/u);
  });
});
