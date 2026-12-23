import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildDoc } from './fixtures/build-doc';
import { buildDocxFromBody } from './fixtures/build-docx';
import { buildPpt } from './fixtures/build-ppt';
import { buildPptx } from './fixtures/build-pptx';
import { buildXls, labelSstRec, rec } from './fixtures/build-xls';
import { buildXlsx } from './fixtures/build-xlsx';
import { convertDocxToPdfSync } from '@/core/converter';
import { createConverter } from '@/core/converter/facade';
import { Ream } from '@/core/converter/ream';
import { ConversionLossError } from '@/core/ir';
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

describe('pdf target, laid out as Ream lays it out', () => {
  // The facade had a way of its own to PDF. It took whatever was no workbook
  // for a .docx: a deck came out as one blank page with nothing said, a .doc, a
  // .ppt and a PDF threw. And whatever the reader had lost went untold, so
  // `strict` let it pass.
  const textBox =
    '<p:sp><p:nvSpPr><p:cNvPr id="2" name="Box"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>' +
    '<p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="5486400" cy="914400"/></a:xfrm>' +
    '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>' +
    '<p:txBody><a:bodyPr/><a:p><a:r><a:t>seven ways</a:t></a:r></a:p></p:txBody></p:sp>';
  const words = '<w:p><w:r><w:t>seven ways</w:t></w:r></w:p>';
  const sources: Record<string, () => Uint8Array | Promise<Uint8Array>> = {
    docx: () => buildDocxFromBody(words),
    doc: () => buildDoc([{ text: 'seven ways\r', compressed: true }]),
    xlsx: () => buildXlsx([['seven ways']]),
    xls: () =>
      buildXls({
        sst: ['seven ways'],
        sheets: [{ name: 'Sheet1', records: [labelSstRec(0, 0, 0)] }],
      }),
    pptx: () => buildPptx([textBox]),
    ppt: () => buildPpt([{ text: 'seven ways' }]),
    pdf: () => Ream.parse(buildDocxFromBody(words)).convert('pdf', { fonts: FONTS }),
  };

  it.each(Object.keys(sources))('draws a .%s as Ream.convert draws it', async (format) => {
    const bytes = await sources[format]!();
    expect(createConverter().detect(bytes)?.id).toBe(format);
    for (const to of ['pdf', 'svg'] as const) {
      const viaFacade = await createConverter().convert(bytes, { to, fonts: FONTS });
      const viaReam = await Ream.parse(bytes).convertWithReport(to, { fonts: FONTS });
      expect(Buffer.from(viaFacade.bytes).equals(Buffer.from(viaReam.bytes)), to).toBe(true);
      expect(viaFacade.losses, to).toEqual(viaReam.losses);
    }
    const { bytes: pdf } = await createConverter().convert(bytes, { fonts: FONTS });
    const read = new TextDecoder().decode(await Ream.parse(pdf).convert('md'));
    expect(read).toContain('seven ways');
  });

  // An autofilter's criteria are among what the reader does not keep ([MS-XLS] AutoFilterInfo).
  const filteredXls = (): Uint8Array =>
    buildXls({
      sst: ['kept'],
      sheets: [{ name: 'S', records: [labelSstRec(0, 0, 0), rec(0x009d, Uint8Array.of(1, 0))] }],
    });

  it('tells what the reader lost, and strict stops at it', async () => {
    const xls = filteredXls();
    const lost = Ream.parse(xls).losses;
    expect(lost).not.toEqual([]);
    const { losses } = await createConverter().convert(xls, { fonts: FONTS });
    expect(losses).toEqual(lost);
    await expect(createConverter().convert(xls, { fonts: FONTS, strict: true })).rejects.toThrow(
      ConversionLossError,
    );
  });

  it('gives a sink the caller passes the losses it returns', async () => {
    const sink: Array<unknown> = [];
    const { losses } = await createConverter().convert(filteredXls(), {
      fonts: FONTS,
      losses: sink as never,
    });
    expect(losses).not.toEqual([]);
    expect(sink).toEqual(losses);
  });

  it('reads the bytes with the readers it was given', async () => {
    const ream = createConverter({ readers: [docxReader] });
    const { bytes } = await ream.convert(DOCX, { fonts: FONTS });
    expect(bytes.length).toBeGreaterThan(0);
    await expect(ream.convert(buildXlsx([['a']]), { fonts: FONTS })).rejects.toThrow(
      /Unrecognized input format/,
    );
  });

  it('fetches the faces for an SVG as for a PDF when none are given', async () => {
    const asked: Array<string> = [];
    const { bytes } = await createConverter().convert(DOCX, {
      to: 'svg',
      fontFetch: (url: string) => {
        asked.push(url);
        const face = FONTS.regular;
        return Promise.resolve({
          ok: true,
          status: 200,
          arrayBuffer: () =>
            Promise.resolve(face.buffer.slice(face.byteOffset, face.byteOffset + face.byteLength)),
        });
      },
    });
    expect(asked.length).toBeGreaterThan(0);
    expect(new TextDecoder().decode(bytes)).toContain('>facade</text>');
  });
});
