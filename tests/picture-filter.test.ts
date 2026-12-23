// The colours a document gives a picture, in HTML and SVG: §20.1.8.23 `a:duotone`,
// §20.1.8.34 `a:grayscl`, §20.1.8.11 `a:biLevel`, §20.1.8.42 `a:lum` and §20.1.8.6
// `a:alphaModFix`. HTML showed every photograph in its own colours, and told of it only where
// one fills a shape.

import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import { buildTinyPng } from './fixtures/build-png';
import { buildPptx } from './fixtures/build-pptx';
import { buildWmf } from './fixtures/build-wmf';
import type { PictureColors } from '@/core/drawingml/picture-colors';
import { flowRenderOptions } from '@/core/converter/project';
import { Ream } from '@/core/converter/ream';
import { FontRegistry } from '@/core/font';
import { drawnColor } from '@/core/drawingml/picture-colors';
import { pictureFilter } from '@/core/drawingml/picture-filter';
import { layoutStyledDocument } from '@/layout/styled-layout';
import { writeSvg } from '@/svg/svg-writer';

const PNG = buildTinyPng(4, 4, [200, 60, 60, 255]);
const EMU = 12700;
const GREY = '<a:grayscl/>';
const TONES = '<a:duotone><a:srgbClr val="102030"/><a:srgbClr val="F0E0D0"/></a:duotone>';
const SOLID = '<a:solidFill><a:srgbClr val="00FF00"/></a:solidFill>';

interface Look {
  readonly blip?: string;
  readonly crop?: string;
  readonly spPr?: string;
  readonly geom?: string;
}
const pic = ({ blip = '', crop = '', spPr = '', geom = 'rect' }: Look): string =>
  '<p:pic><p:nvPicPr><p:cNvPr id="6" name="P"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>' +
  `<p:blipFill><a:blip r:embed="rId7">${blip}</a:blip>${crop}<a:stretch><a:fillRect/></a:stretch></p:blipFill>` +
  `<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${String(200 * EMU)}" cy="${String(100 * EMU)}"/></a:xfrm>` +
  `<a:prstGeom prst="${geom}"><a:avLst/></a:prstGeom>${spPr}</p:spPr></p:pic>`;
const deck = (slide: string, bytes = PNG, extension = 'png'): Uint8Array =>
  buildPptx([slide], {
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
const picturesOf = (page: string): Array<string> =>
  [...page.matchAll(/<img [^>]*>/g)].map(([img]) => img);

/** What a browser makes of a colour that goes through a filter. */
function through(filter: string, hex: string): Array<number> {
  let rgb = [0, 2, 4].map((at) => parseInt(hex.slice(at, at + 2), 16) / 255);
  const attribute = (tag: string, name: string): string =>
    new RegExp(` ${name}="([^"]*)"`).exec(tag)?.[1] ?? '';
  for (const [step] of filter.matchAll(
    /<feColorMatrix[^>]*>|<feComponentTransfer>.*?<\/feComponentTransfer>/g,
  )) {
    if (step.startsWith('<feColorMatrix')) {
      const m = attribute(step, 'values').split(' ').map(Number);
      rgb = [0, 5, 10].map(
        (at) => m[at]! * rgb[0]! + m[at + 1]! * rgb[1]! + m[at + 2]! * rgb[2]! + m[at + 4]!,
      );
    } else {
      const functions = [...step.matchAll(/<feFunc[RGB][^>]*>/g)].map(([tag]) => tag);
      rgb = rgb.map((v, i) => {
        const tag = functions[i]!;
        if (attribute(tag, 'type') === 'linear') {
          return v * Number(attribute(tag, 'slope')) + Number(attribute(tag, 'intercept'));
        }
        const [from, to] = attribute(tag, 'tableValues').split(' ').map(Number);
        return from! + (to! - from!) * v;
      });
    }
    rgb = rgb.map((v) => Math.max(0, Math.min(1, v)));
  }
  return rgb.map((v) => v * 255);
}

describe('the filter of a recoloured picture', () => {
  const tones = { shadowHex: '102030', highlightHex: 'F0E0D0' };
  const looks: ReadonlyArray<PictureColors> = [
    { wash: { gain: 0.3, black: 0.35 } },
    { wash: { gain: 2, black: -0.25 } },
    { duotone: tones },
    { duotone: { shadowHex: '000000', highlightHex: 'FFFFFF' } },
    { duotone: { shadowHex: '000000', highlightHex: 'FFFFFF', threshold: 0.25 } },
    { duotone: { ...tones, threshold: 0.5 } },
    { wash: { gain: 0.5, black: 0.1 }, duotone: tones },
  ];

  it('draws a photograph as the lines and words of an EMF are drawn', () => {
    const own = ['000000', 'FFFFFF', 'FF0000', '00FF00', '0000FF', 'C83C3C', '3F3F3F', '414141'];
    for (const look of looks) {
      const filter = pictureFilter('f', look);
      for (const hex of own) {
        const drawn = drawnColor(hex, look)!;
        const wanted = [0, 2, 4].map((at) => parseInt(drawn.slice(at, at + 2), 16));
        through(filter, hex).forEach((v, i) => {
          expect(Math.abs(v - wanted[i]!), `${hex} by ${JSON.stringify(look)}`).toBeLessThan(1);
        });
      }
    }
  });

  it('is none where the colours stay as they are', () => {
    expect(pictureFilter('f', {})).toBe('');
  });
});

describe('a recoloured picture in HTML', () => {
  it('goes through a filter of its own', async () => {
    const { page, told } = await html(deck(pic({ blip: GREY }) + pic({ blip: TONES })));
    const names = picturesOf(page).map((img) => /filter:url\(#(\w+)\)/.exec(img)?.[1]);
    expect(new Set(names).size).toBe(2);
    const filters = names.map(
      (name) => new RegExp(`<filter id="${name!}".*?</filter>`).exec(page)?.[0] ?? '',
    );
    // 0.3 × 200 + 0.59 × 60 + 0.11 × 60 of 255 are 102.
    expect(through(filters[0]!, 'C83C3C').map(Math.round)).toEqual([102, 102, 102]);
    expect(filters[1]).toContain('<feFuncR type="table" tableValues="0.0627 0.9412"/>');
    expect(told).toEqual([]);
  });

  it('takes no room for the filter beside it', async () => {
    const { page } = await html(deck(pic({ blip: GREY })));
    expect(page).toMatch(/<svg style="position:absolute;width:0;height:0"><filter /);
  });

  it('stands so in the shape it fills', async () => {
    const { page, told } = await html(deck(pic({ blip: TONES, geom: 'ellipse' })));
    const [, name] = /<pattern [^>]*>.*?<image [^>]*filter="url\(#(\w+)\)"/.exec(page) ?? [];
    expect(page).toContain(`<filter id="${name!}"`);
    expect(told).toEqual([]);
  });

  it('is as see-through as the file says', async () => {
    const faint = '<a:alphaModFix amt="40000"/>';
    const [photograph] = picturesOf((await html(deck(pic({ blip: faint })))).page);
    expect(photograph).toContain('height:100pt;opacity:0.4"');
    const lines = await html(deck(pic({ blip: faint }), buildWmf(), 'wmf'));
    expect(lines.page).toContain('<g opacity="0.4">');
  });

  it('leaves what stands behind it as it is', async () => {
    const { page } = await html(
      deck(pic({ blip: `<a:alphaModFix amt="40000"/>${GREY}`, spPr: SOLID })),
    );
    // Its fill is on the window round the picture, which the filter does not reach.
    expect(page).toMatch(/<span style="display:inline-block;background[^"]*#00FF00[^"]*"><span /);
    const [img] = picturesOf(page);
    expect(img).toMatch(/filter:url\(#\w+\);opacity:0\.4"/);
    expect(img).not.toContain('00FF00');
  });

  it('is cropped as before', async () => {
    const [img] = picturesOf(
      (await html(deck(pic({ blip: GREY, crop: '<a:srcRect l="50000"/>' })))).page,
    );
    expect(img).toMatch(/width:400pt;height:100pt;margin:0pt 0 0 -200pt;filter:url/);
  });

  it('is written as it was where the file leaves its colours alone', async () => {
    const { page } = await html(deck(pic({})));
    expect(picturesOf(page)).toEqual(['<img src="…" style="width:200pt;height:100pt" alt=""/>']);
    expect(page).not.toContain('<filter');
  });
});

describe('a washed-out picture in a line of words', () => {
  const file = buildDocxFromBody(
    '<w:p><w:r><w:t>Before </w:t></w:r><w:r><w:pict><v:shape style="width:20pt;height:10pt">' +
      '<v:imagedata r:id="rId9" gain="19661f" blacklevel="22938f"/></v:shape></w:pict></w:r></w:p>',
    { images: { rId9: { bytes: PNG, extension: 'png', contentType: 'image/png' } } },
  );

  it('is washed out in HTML', async () => {
    const { page } = await html(file);
    expect(picturesOf(page)[0]).toContain('filter:url(#');
    expect(page).toContain('<feFuncR type="linear" slope="0.3" intercept="0.805"/>');
  });

  it('is washed out in SVG', () => {
    const { flow } = Ream.parse(file);
    const regular = new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf'));
    const registry = FontRegistry.fromBytes({ regular });
    const laid = layoutStyledDocument(flow.body, { ...flowRenderOptions(flow), registry });
    const svg = new TextDecoder().decode(writeSvg(laid).bytes);
    expect(svg).toMatch(/<image [^>]*filter="url\(#tint\d+\)"/);
  });
});
