// A turned or mirrored picture in HTML: §20.1.7.6 `a:xfrm @rot`, `@flipH`, `@flipV`. It stood
// upright, and nothing said so.

import { describe, expect, it } from 'vitest';

import { buildWmf, meta, u16, u32 } from './fixtures/build-wmf';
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

const RASTER = { contentType: 'image/png', bytes: PNG, extension: 'png' };
/** A red box. */
const METAFILE = {
  contentType: 'image/x-wmf',
  extension: 'wmf',
  bytes: buildWmf(
    meta(0x02fc, [...u16(0), ...u32(0x0000ff), ...u16(0)]),
    meta(0x012d, u16(0)),
    meta(0x041b, u16(100, 50, 0, 0)),
  ),
};

/** 72 points across and 144 down. */
const EXT = 'cx="914400" cy="1828800"';
const place = (attrs: string): string =>
  `<a:xfrm ${attrs}><a:off x="0" y="0"/><a:ext ${EXT}/></a:xfrm>` +
  '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>';

async function htmlOf(file: Uint8Array): Promise<string> {
  const html = new TextDecoder().decode(await Ream.parse(file).convert('html'));
  return html.replaceAll(/src="data:[^"]*"/g, 'src="…"').replaceAll(/ alt="[^"]*"/g, '');
}

/** A picture in a line of a document. */
const inline = (attrs: string, srcRect = '', file = RASTER): Promise<string> =>
  htmlOf(
    buildDocxFromBody(
      `<w:p><w:r><w:t>before </w:t></w:r><w:r><w:drawing><wp:inline xmlns:wp="${WP}"><wp:extent ${EXT}/>` +
        `<wp:docPr id="1" name="P"/><a:graphic ${A}><a:graphicData uri="${PIC}"><pic:pic xmlns:pic="${PIC}">` +
        `<pic:blipFill><a:blip r:embed="rId20"/>${srcRect}</pic:blipFill><pic:spPr>${place(attrs)}</pic:spPr>` +
        '</pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>',
      { images: { rId20: file } },
    ),
  );

/** A picture on a slide, with a frame or an effect of its own. */
const onSlide = (attrs: string, own: string): Promise<string> =>
  htmlOf(
    buildPptx(
      [
        '<p:pic><p:nvPicPr><p:cNvPr id="4" name="P"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>' +
          '<p:blipFill><a:blip r:embed="rId7"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>' +
          `<p:spPr>${place(attrs)}${own}</p:spPr></p:pic>`,
      ],
      {
        media: { 'ppt/media/image1.png': PNG },
        slideRels: [`<Relationship Id="rId7" Type="${REL}/image" Target="../media/image1.png"/>`],
      },
    ),
  );

const SIZE = 'width:72pt;height:144pt';
const room = (w: string, h: string): string =>
  `<span style="display:inline-block;position:relative;width:${w}pt;height:${h}pt">`;
const turned = (moves: string): string =>
  `position:absolute;left:50%;top:50%;transform:translate(-50%,-50%) ${moves}`;

describe('a turned or mirrored picture in HTML', () => {
  it('has the room it reaches over', async () => {
    expect(await inline('rot="5400000"')).toContain(
      `${room('144', '72')}<img src="…" style="${SIZE};${turned('rotate(90deg)')}"/></span>`,
    );
  });

  it('is mirrored first and turned then', async () => {
    expect(await inline('rot="1800000" flipV="1"')).toContain(
      `${room('134.35', '160.71')}<img src="…" style="${SIZE};${turned('rotate(30deg) scale(1,-1)')}"/></span>`,
    );
  });

  it('only mirrored, keeps its place', async () => {
    expect(await inline('flipH="1"')).toContain(
      `<img src="…" style="${SIZE};transform:scale(-1,1)"/>`,
    );
  });

  it('is as it was where it is turned all the way round', async () => {
    expect(await inline('rot="21600000"')).toContain(`<img src="…" style="${SIZE}"/>`);
  });

  it('turns with the window of its crop', async () => {
    expect(await inline('rot="10800000"', '<a:srcRect l="50000"/>')).toContain(
      `${room('72', '144')}<span style="display:inline-block;overflow:hidden;${SIZE};${turned('rotate(180deg)')}">` +
        '<img src="…" style="display:block;max-width:none;width:144pt;height:144pt;margin:0pt 0 0 -72pt"/></span></span>',
    );
  });

  it('turns as a metafile too', async () => {
    const html = await inline('rot="5400000" flipH="1"', '', METAFILE);
    expect(html).toContain(`${room('144', '72')}<svg `);
    expect(html).toContain(`style="${SIZE};${turned('rotate(90deg) scale(-1,1)')}"`);
  });

  const shadow = (held: string): string =>
    `<a:ln w="25400"><a:solidFill><a:srgbClr val="0000FF"/></a:solidFill></a:ln><a:effectLst><a:outerShdw dist="25400" dir="0" ${held}>` +
    '<a:srgbClr val="000000"/></a:outerShdw></a:effectLst>';
  it.each([
    ['and the shadow it casts', '', '2pt 0pt 0pt'],
    ['but not the shadow that is held to the page', 'rotWithShape="0"', '0pt -2pt 0pt'],
  ])('turns with its frame, %s', async (_what, held, cast) => {
    const html = await onSlide('rot="5400000"', shadow(held));
    expect(html).toContain(
      `<img src="…" style="${SIZE};border:2pt solid #0000FF;filter:drop-shadow(${cast} #000000);${turned('rotate(90deg)')}"/></span>`,
    );
  });

  it('stays where the sheet has it', async () => {
    const corner = (tag: string, at: number): string =>
      `<xdr:${tag}><xdr:col>${String(at)}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${String(at)}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:${tag}>`;
    const anchorsAfter =
      `<xdr:twoCellAnchor>${corner('from', 5)}${corner('to', 7)}<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="9" name="P"/>` +
      '<xdr:cNvPicPr/></xdr:nvPicPr><xdr:blipFill><a:blip r:embed="rId1"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill>' +
      `<xdr:spPr>${place('rot="1800000"')}</xdr:spPr></xdr:pic><xdr:clientData/></xdr:twoCellAnchor>`;
    const html = await htmlOf(
      buildXlsx({ rows: [['x']], sheetImage: { pngBytes: PNG, anchorsAfter } }),
    );
    const found =
      /class="drawing" style="[^"]*(width:[\d.]+pt;height:[\d.]+pt)">\s*<figure>(<span [^>]*>)<img [^>]*rotate\(30deg\)/.exec(
        html,
      );
    expect(found?.[2]).toContain(`${found?.[1] ?? 'none'}"`);
  });
});
