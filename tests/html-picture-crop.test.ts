// A cropped picture in HTML: §20.1.8.55 `a:srcRect`, [MS-ODRAW] §2.3.23.1 to .4
// `cropFrom…`. It was the whole picture squeezed into its frame, and nothing said so.

import { describe, expect, it } from 'vitest';

import { buildXls, msoDrawingGroupRec, msoDrawingShapesRec, numberRec } from './fixtures/build-xls';
import { buildDocxFromBody } from './fixtures/build-docx';
import { buildPptx } from './fixtures/build-pptx';
import { buildTinyPng } from './fixtures/build-png';
import { buildXlsx } from './fixtures/build-xlsx';
import { Ream } from '@/core/converter/ream';

const A = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"';
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const WP = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
const PIC = 'http://schemas.openxmlformats.org/drawingml/2006/picture';
const PNG = buildTinyPng(2, 2, [255, 0, 0, 255]);
/** 72 points. */
const INCH = 914400;

/** A quarter off the left, half off the foot: the picture is 96 by 144, 24 left of its window. */
const CROP = '<a:srcRect l="25000" b="50000"/>';
const CUT =
  '<span style="display:inline-block;overflow:hidden;width:72pt;height:72pt">' +
  '<img src="…" style="display:block;max-width:none;width:96pt;height:144pt;margin:0pt 0 0 -24pt" alt=""/></span>';
const WHOLE = '<img src="…" style="width:72pt;height:72pt" alt=""/>';

/** The pictures of a document's HTML, each with its window, and without its bytes. */
async function pictures(file: Uint8Array): Promise<Array<string>> {
  const html = new TextDecoder().decode(await Ream.parse(file).convert('html'));
  const found = html.match(/(?:<span style="display:inline-block[^>]*>)?<img [^>]*>(?:<\/span>)?/g);
  return (found ?? []).map((img) =>
    img.replace(/data:[^"]*/, '…').replace(/alt="[^"]*"/, 'alt=""'),
  );
}

const docx = (srcRect: string, before = ''): Uint8Array =>
  buildDocxFromBody(
    `<w:p>${before}<w:r><w:drawing><wp:inline xmlns:wp="${WP}"><wp:extent cx="${String(INCH)}" cy="${String(INCH)}"/>` +
      `<wp:docPr id="1" name="P"/><a:graphic ${A}><a:graphicData uri="${PIC}"><pic:pic xmlns:pic="${PIC}">` +
      `<pic:blipFill><a:blip r:embed="rId20"/>${srcRect}</pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/>` +
      `<a:ext cx="${String(INCH)}" cy="${String(INCH)}"/></a:xfrm></pic:spPr></pic:pic></a:graphicData></a:graphic>` +
      '</wp:inline></w:drawing></w:r></w:p>',
    { images: { rId20: { contentType: 'image/png', bytes: PNG, extension: 'png' } } },
  );

const place =
  `<a:xfrm><a:off x="0" y="0"/><a:ext cx="${String(INCH)}" cy="${String(INCH)}"/></a:xfrm>` +
  '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>';
const blip = `<a:blip r:embed="rId7"/>${CROP}<a:stretch><a:fillRect/></a:stretch>`;

describe('a cropped picture in HTML', () => {
  it('stands behind a window of its frame, alone in its paragraph or in a line', async () => {
    expect(await pictures(docx(CROP))).toEqual([CUT]);
    expect(await pictures(docx(CROP, '<w:r><w:t>before </w:t></w:r>'))).toEqual([CUT]);
  });

  it('leaves its frame free where the crop goes past it', async () => {
    const window = '<span style="display:inline-block;overflow:hidden;width:72pt;height:72pt">';
    const look = 'display:block;max-width:none;width:48pt;height:96pt;margin:0pt 0 0 24pt';
    expect(await pictures(docx('<a:srcRect l="-50000" b="25000"/>'))).toEqual([
      `${window}<img src="…" style="${look}" alt=""/></span>`,
    ]);
  });

  it('is as it was where nothing is cut off it, or everything', async () => {
    expect(await pictures(docx(''))).toEqual([WHOLE]);
    expect(await pictures(docx('<a:srcRect l="60000" r="40000"/>'))).toEqual([WHOLE]);
  });

  it('does so on a slide', async () => {
    const pic =
      '<p:pic><p:nvPicPr><p:cNvPr id="4" name="P"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>' +
      `<p:blipFill>${blip}</p:blipFill><p:spPr>${place}</p:spPr></p:pic>`;
    const deck = buildPptx([pic], {
      media: { 'ppt/media/image1.png': PNG },
      slideRels: [`<Relationship Id="rId7" Type="${REL}/image" Target="../media/image1.png"/>`],
    });
    expect(await pictures(deck)).toEqual([CUT]);
  });

  it('has the line and the shadow of its shape round the window', async () => {
    const line = '<a:ln w="25400"><a:solidFill><a:srgbClr val="0000FF"/></a:solidFill></a:ln>';
    const pic =
      '<p:pic><p:nvPicPr><p:cNvPr id="4" name="P"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>' +
      `<p:blipFill>${blip}</p:blipFill><p:spPr>${place}${line}</p:spPr></p:pic>`;
    const deck = buildPptx([pic], {
      media: { 'ppt/media/image1.png': PNG },
      slideRels: [`<Relationship Id="rId7" Type="${REL}/image" Target="../media/image1.png"/>`],
    });
    const html = new TextDecoder().decode(await Ream.parse(deck).convert('html'));
    expect(html.replace(/data:[^"]*/, '…').replace(/alt="[^"]*"/, 'alt=""')).toContain(
      '<span style="display:inline-block;border:2pt solid #0000FF">' +
        `${CUT.replace('display:inline-block', 'display:block')}</span>`,
    );
  });

  it('does so on a sheet of an .xlsx', async () => {
    const corner = (tag: string, at: number): string =>
      `<xdr:${tag}><xdr:col>${String(at)}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${String(at)}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:${tag}>`;
    const anchorsAfter =
      `<xdr:twoCellAnchor>${corner('from', 5)}${corner('to', 7)}<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="9" name="P"/>` +
      `<xdr:cNvPicPr/></xdr:nvPicPr><xdr:blipFill>${blip.replace('rId7', 'rId1')}</xdr:blipFill><xdr:spPr>${place}</xdr:spPr>` +
      '</xdr:pic><xdr:clientData/></xdr:twoCellAnchor>';
    const book = buildXlsx({ rows: [['x']], sheetImage: { pngBytes: PNG, anchorsAfter } });
    const [, cut] = await pictures(book);
    expect(cut).toMatch(/^<span style="display:inline-block;overflow:hidden;.*margin:0pt 0 0 -\d/);
  });

  it('does so on a sheet of an .xls', async () => {
    const props = [
      [0x0104, 1],
      [0x0102, 0x4000],
    ] as const;
    const book = buildXls({
      styleRecords: [msoDrawingGroupRec([PNG])],
      sheets: [
        {
          name: 'S',
          records: [numberRec(0, 0, 1), msoDrawingShapesRec([{ shapeType: 75, props }])],
        },
      ],
    });
    const [cut] = await pictures(book);
    expect(cut).toMatch(/^<span style="display:inline-block;overflow:hidden;.*margin:0pt 0 0 -\d/);
  });
});
