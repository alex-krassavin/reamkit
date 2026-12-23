// A picture that fills a shape, in HTML: §20.1.8.14 `a:blipFill`, and a slide's
// picture with an outline of its own (§19.3.1.37 `p:pic`), which is one. The outline
// was drawn with nothing in it, and nothing said so.

import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import { buildPptx } from './fixtures/build-pptx';
import { buildIndexedPng, buildTinyPng } from './fixtures/build-png';
import { buildWmf } from './fixtures/build-wmf';
import { Ream } from '@/core/converter/ream';

const SOLID = buildIndexedPng(2, 2, 1, [[255, 0, 0]], [0, 0, 0, 0]);
const CLEAR = buildTinyPng(2, 2, [255, 0, 0, 80]);
const INCH = 914400;

const frame = (geometry: string, rot = ''): string =>
  `<a:xfrm${rot}><a:off x="0" y="0"/><a:ext cx="${String(INCH)}" cy="${String(INCH)}"/></a:xfrm>` +
  `<a:prstGeom prst="${geometry}"><a:avLst/></a:prstGeom>`;
const STRETCH = '<a:stretch><a:fillRect/></a:stretch>';

const pic = (geometry: string, crop = ''): string =>
  '<p:pic><p:nvPicPr><p:cNvPr id="4" name="P"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>' +
  `<p:blipFill><a:blip r:embed="rId7"/>${crop}${STRETCH}</p:blipFill>` +
  `<p:spPr>${frame(geometry)}</p:spPr></p:pic>`;
const shape = (fill: string, effects = '', rot = ''): string =>
  '<p:sp><p:nvSpPr><p:cNvPr id="5" name="S"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>' +
  `<p:spPr>${frame('ellipse', rot)}${fill}${effects}</p:spPr></p:sp>`;
const blipFill = (inside = STRETCH, blip = '<a:blip r:embed="rId7"/>', attrs = ''): string =>
  `<a:blipFill${attrs}>${blip}${inside}</a:blipFill>`;

const deck = (body: string, bytes = SOLID, extension = 'png'): Uint8Array =>
  buildPptx([body], {
    media: { [`ppt/media/image1.${extension}`]: bytes },
    slideRels: [
      `<Relationship Id="rId7" Target="../media/image1.${extension}" ` +
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"/>',
    ],
  });

async function html(file: Uint8Array): Promise<{ page: string; told: Array<string> }> {
  const { bytes, losses } = await Ream.parse(file).convertWithReport('html');
  const page = new TextDecoder().decode(bytes).replace(/data:image[^"]*/g, '…');
  return { page, told: losses.map((loss) => `${loss.severity} ${loss.detail}`) };
}

/** What each path that shows a picture is painted with: the pattern, less its name. */
function shown(page: string): Array<string> {
  return [...page.matchAll(/<path [^>]*fill="url\(#(\w+)\)"/g)].map(
    ([, id]) => new RegExp(`<pattern id="${id!}" (.*?)</pattern>`).exec(page)![1]!,
  );
}

describe('a picture that fills a shape in HTML', () => {
  it('stands in the outline a slide’s picture has', async () => {
    const { page, told } = await html(deck(pic('roundRect')));
    expect(shown(page)).toEqual([
      'patternUnits="userSpaceOnUse" x="0" y="0" width="72" height="72" ' +
        'patternTransform="matrix(1 0 0 -1 0 72)"><svg x="0" y="0" width="72" height="72">' +
        '<image x="0" y="0" width="72" height="72" href="…" preserveAspectRatio="none"/></svg>',
    ]);
    expect(told).toEqual([]);
  });

  it('is cut, or leaves its frame free, as its crop says', async () => {
    const cut = await html(deck(pic('ellipse', '<a:srcRect l="25000" b="50000"/>')));
    expect(shown(cut.page)[0]).toContain('<image x="-24" y="0" width="96" height="144"');
    const past = await html(deck(pic('ellipse', '<a:srcRect l="-100000"/>')));
    // The right half of the frame. A browser counts what a pattern holds from the corner of its
    // cell, not from where the page begins: a cell that stands elsewhere takes the picture along.
    expect(shown(past.page)[0]).toContain(
      ' x="0" y="0" width="72" height="72" patternTransform="matrix(1 0 0 -1 0 72)">' +
        '<svg x="36" y="0" width="36" height="72">',
    );
  });

  it('fills a shape of a slide and of a document', async () => {
    expect(shown((await html(deck(shape(blipFill())))).page)).toHaveLength(1);
    const wps = 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape';
    const docx = buildDocxFromBody(
      '<w:p><w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing">' +
        `<wp:extent cx="${String(INCH)}" cy="${String(INCH)}"/><wp:docPr id="1" name="S"/>` +
        '<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">' +
        `<a:graphicData uri="${wps}"><wps:wsp xmlns:wps="${wps}"><wps:cNvSpPr/>` +
        `<wps:spPr>${frame('ellipse')}${blipFill()}</wps:spPr><wps:bodyPr/></wps:wsp>` +
        '</a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>',
      { images: { rId7: { contentType: 'image/png', bytes: SOLID, extension: 'png' } } },
    );
    expect(shown((await html(docx)).page)).toHaveLength(1);
  });

  it('is laid side by side from where its first copy stands', async () => {
    const tile = '<a:tile tx="12700" ty="0" sx="1000000" sy="1000000" algn="br"/>';
    const [paint] = shown((await html(deck(shape(blipFill(tile))))).page);
    // Two pixels are 1.5 points, ten times as large 15.
    expect(paint).toContain('x="0" y="0" width="15" height="15"');
    expect(paint).toContain('matrix(1 0 0 -1 58 15)');
  });

  it('is mirrored in every second copy where the file says so', async () => {
    const tile = (flip: string): string => `<a:tile sx="1000000" sy="1000000" flip="${flip}"/>`;
    const paint = async (flip: string): Promise<string> =>
      shown((await html(deck(shape(blipFill(tile(flip)))))).page)[0]!;
    expect(await paint('none')).not.toContain('<use');
    const across = await paint('x');
    expect(across).toContain('x="0" y="0" width="30" height="15"');
    expect(across.match(/<use [^>]*>/g)).toEqual([
      expect.stringContaining('transform="matrix(-1 0 0 1 30 0)"'),
    ]);
    const both = await paint('xy');
    expect(both).toContain('x="0" y="0" width="30" height="30"');
    expect(both.match(/matrix\((?!1 0 0 -1 0 72)[^)]*/g)).toEqual([
      'matrix(-1 0 0 1 30 0',
      'matrix(1 0 0 -1 0 30',
      'matrix(-1 0 0 -1 30 30',
    ]);
  });

  it('is as see-through as the file says', async () => {
    const faint = '<a:blip r:embed="rId7"><a:alphaModFix amt="40000"/></a:blip>';
    const { page } = await html(deck(shape(blipFill(STRETCH, faint))));
    expect(shown(page)[0]).toContain('opacity="0.4"');
  });

  it('has the colours the file gives it', async () => {
    const grey = '<a:blip r:embed="rId7"><a:grayscl/></a:blip>';
    const { page, told } = await html(deck(shape(blipFill(STRETCH, grey))));
    const [, name] = / filter="url\(#(\w+)\)"/.exec(shown(page)[0]!) ?? [];
    expect(page).toContain(`<filter id="${name!}"`);
    expect(told).toEqual([]);
  });

  it('casts the shadow of what is seen of it', async () => {
    const shadow =
      '<a:effectLst><a:outerShdw dist="38100"><a:srgbClr val="000000"/></a:outerShdw></a:effectLst>';
    const solid = await html(deck(shape(blipFill(), shadow)));
    expect(solid.page).toMatch(/<g opacity="1"><path d="[^"]*" fill="#000000"/);
    expect(shown(solid.page)).toHaveLength(1);
    const clear = await html(deck(shape(blipFill(), shadow), CLEAR));
    expect(shown(clear.page)).toHaveLength(2);
  });

  it('is told where it is not shown, or not as it is', async () => {
    const metafile = await html(deck(shape(blipFill()) + shape(blipFill()), buildWmf(), 'wmf'));
    expect(metafile.told).toEqual(['dropped an EMF or WMF picture is left out']);
    expect(shown(metafile.page)).toEqual([]);
    const level = shape(blipFill(STRETCH, undefined, ' rotWithShape="0"'), '', ' rot="2700000"');
    expect((await html(deck(level))).told).toEqual([
      'degraded a picture held level in a turned shape is turned with it',
    ]);
  });
});
