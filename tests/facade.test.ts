import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import { buildXlsx } from './fixtures/build-xlsx';
import { convertDocxToPdfSync } from '@/core/converter';
import { createConverter } from '@/core/converter/facade';
import { Ream } from '@/core/converter/ream';
import { docxReader, readDocx } from '@/word/docx-reader';
import { xlsxReader } from '@/excel/xlsx-reader';

const FONTS = {
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
  bold: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Bold.ttf')),
};

const DOCX = buildDocxFromBody('<w:p><w:r><w:t>facade</w:t></w:r></w:p>');

describe('reader sniffing', () => {
  it('docxReader sniffs docx and rejects xlsx', () => {
    expect(docxReader.sniff(DOCX)).toBe(true);
    const xlsx = buildXlsx([['a']]);
    expect(docxReader.sniff(xlsx)).toBe(false);
    expect(xlsxReader.sniff(xlsx)).toBe(true);
    expect(xlsxReader.sniff(DOCX)).toBe(false);
  });

  it('rejects non-zip bytes', () => {
    expect(docxReader.sniff(new Uint8Array([1, 2, 3, 4]))).toBe(false);
  });
});

describe('readDocx → FlowDoc', () => {
  it('produces a flow tree with body and sections', () => {
    const { doc, losses } = readDocx(DOCX);
    expect(doc.kind).toBe('flow');
    expect(doc.body.length).toBeGreaterThan(0);
    expect(doc.sections.length).toBeGreaterThan(0);
    expect(losses).toEqual([]);
  });
});

describe('createConverter facade', () => {
  it('detects the format and produces the exact bytes of the direct converter', async () => {
    const ream = createConverter();
    expect(ream.detect(DOCX)?.id).toBe('docx');

    const viaFacade = await ream.convert(DOCX, { fonts: FONTS });
    const direct = convertDocxToPdfSync(DOCX, { fonts: FONTS });
    expect(viaFacade.losses).toEqual([]);
    expect(Buffer.from(viaFacade.bytes).equals(Buffer.from(direct))).toBe(true);
  });

  it('throws on unrecognized input', async () => {
    const ream = createConverter();
    await expect(ream.convert(new Uint8Array([9, 9, 9]), { fonts: FONTS })).rejects.toThrow(
      /Unrecognized input format/,
    );
  });
});

describe('svg writer (stage-6 crash test)', () => {
  it('converts docx → SVG through FlowDoc → layout → svgWriter', async () => {
    const docx = buildDocxFromBody(`
      <w:p><w:r><w:t>svg smoke</w:t></w:r></w:p>
      <w:tbl>
        <w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid>
        <w:tr><w:tc>
          <w:tcPr><w:shd w:val="clear" w:fill="FFCC00"/></w:tcPr>
          <w:p><w:r><w:t>cell</w:t></w:r></w:p>
        </w:tc></w:tr>
      </w:tbl>`);
    const ream = createConverter();
    const r = await ream.convert(docx, { to: 'svg', fonts: FONTS });
    const svg = new TextDecoder().decode(r.bytes);
    expect(svg.startsWith('<svg ')).toBe(true);
    // The glyphs are drawn from the face's outlines, and the line's words ride
    // over them unseen, for search and selection.
    expect(svg).toMatch(/<use href="#g\d+-\d+"/u);
    expect(svg).toContain('>svg smoke</text>');
    expect(svg).toContain('cell');
    expect(svg).toContain('fill="#FFCC00"'); // table shading → <rect>
    expect(svg).toContain('data-page="1"');
    expect(svg).toContain('</svg>');
  });
});

describe('svg target, laid out as Ream lays it out', () => {
  // The facade's SVG path laid the document out with the flow's own options
  // alone: a caller's layoutProfile, hyphenation or any other layout option
  // never reached it, and under 'word' a Word document came out as under the
  // default profile, its unsized text in 11 pt where Word sets 10 (the
  // package writes its run defaults, stating no size in them).
  const docx = buildDocxFromBody(
    '<w:p><w:r><w:t>A paragraph long enough to run onto a second line of the page, ' +
      'where the profile decides the size of the text and so where the line breaks.</w:t>' +
      '</w:r></w:p>',
    { stylesXml: '<w:docDefaults><w:rPrDefault/><w:pPrDefault/></w:docDefaults>' },
  );

  it.each([undefined, 'word', 'libreoffice'] as const)(
    'draws the SVG Ream.convert draws under the %s profile',
    async (layoutProfile) => {
      const options = { fonts: FONTS, ...(layoutProfile ? { layoutProfile } : {}) };
      const viaFacade = await createConverter().convert(docx, { to: 'svg', ...options });
      const viaReam = await Ream.parse(docx).convert('svg', options);
      expect(new TextDecoder().decode(viaFacade.bytes)).toBe(new TextDecoder().decode(viaReam));
    },
  );

  it('draws a workbook as Ream.convert draws it, its columns in the face’s digits', async () => {
    const xlsx = buildXlsx([
      ['Quarterly revenue by region', 1234567.891],
      ['North', 42],
    ]);
    const viaFacade = await createConverter().convert(xlsx, { to: 'svg', fonts: FONTS });
    const viaReam = await Ream.parse(xlsx).convert('svg', { fonts: FONTS });
    expect(new TextDecoder().decode(viaFacade.bytes)).toBe(new TextDecoder().decode(viaReam));
  });

  it("sets a Word document's unsized text in 10 pt under 'word'", async () => {
    const size = async (layoutProfile?: 'word'): Promise<string | undefined> => {
      const r = await createConverter().convert(docx, {
        to: 'svg',
        fonts: FONTS,
        ...(layoutProfile ? { layoutProfile } : {}),
      });
      return /font-size="([\d.]+)"/u.exec(new TextDecoder().decode(r.bytes))?.[1];
    };
    expect(await size('word')).toBe('10');
    expect(await size()).not.toBe('10');
  });
});
