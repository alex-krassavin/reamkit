import { readFileSync } from 'node:fs';

import { unzipSync, unzlibSync } from 'fflate';
import { describe, expect, it } from 'vitest';

import { buildPpt } from './fixtures/build-ppt';
import { buildIndexedPng, buildTinyPng } from './fixtures/build-png';
import { buildPptx } from './fixtures/build-pptx';
import type { PptBoxInput } from './fixtures/build-ppt';
import type { ImageItem, PageItem, ShapeItem } from '@/layout/page-doc';
import type { PathSegment } from '@/core/vector';
import { FontRegistry } from '@/core/font';
import { Ream } from '@/core/converter/ream';
import { layoutStyledDocument } from '@/layout/styled-layout';
import { silhouetteOf } from '@/pdf/silhouette';

// §19.3.1.37 `p:pic` — a picture on a slide in its frame: what stands behind it and
// round it, which part of it is shown, how it is recoloured and what shadow it
// casts. By LibreOffice's pages of 54542_cropped_bitmap.pptx, 60810.pptx,
// tdf149206.pptx, tdf169088.pptx, tdf89928 and 23884_defense.ppt, and the
// thumbnails PowerPoint left in those that have one.

const FONTS = { regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')) };
const IMAGE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image';
const solid = (hex: string): string => `<a:solidFill><a:srgbClr val="${hex}"/></a:solidFill>`;
const EMU = 12700;

const u16 = (...values: ReadonlyArray<number>): Array<number> =>
  values.flatMap((v) => [v & 0xff, (v >> 8) & 0xff]);
const u32 = (v: number): Array<number> => u16(v & 0xffff, v >>> 16);
const meta = (fn: number, params: ReadonlyArray<number> = []): Array<number> => [
  ...u32(3 + params.length / 2),
  ...u16(fn),
  ...params,
];
/** A WMF of 100 by 100 with these records. */
const wmfOf = (...records: ReadonlyArray<ReadonlyArray<number>>): Uint8Array =>
  Uint8Array.from([
    ...u32(0x9ac6cdd7),
    ...u16(0, 0, 0, 100, 100, 100),
    ...u32(0),
    ...u16(0),
    ...u16(1, 9, 0x0300, 0, 0, 0, 0, 0, 0),
    ...meta(0x020b, u16(0, 0)),
    ...meta(0x020c, u16(100, 100)),
    ...records.flat(),
    ...meta(0),
  ]);
/** Its left half red, its right half blue, with no line. */
const WMF = wmfOf(
  meta(0x02fa, [...u16(5, 0, 0), ...u32(0)]),
  meta(0x012d, u16(0)),
  meta(0x02fc, [...u16(0), ...u32(0x0000ff), ...u16(0)]),
  meta(0x012d, u16(1)),
  meta(0x041b, u16(100, 50, 0, 0)),
  meta(0x02fc, [...u16(0), ...u32(0xff0000), ...u16(0)]),
  meta(0x012d, u16(2)),
  meta(0x041b, u16(100, 100, 0, 50)),
);
const PNG = buildTinyPng(4, 4, [200, 60, 60, 255]);

interface PictureParts {
  readonly blip?: string;
  readonly crop?: string;
  readonly spPr?: string;
  readonly xfrm?: string;
  readonly geom?: string;
}
const pic = ({ blip = '', crop = '', spPr = '', xfrm = '', geom = 'rect' }: PictureParts): string =>
  '<p:pic><p:nvPicPr><p:cNvPr id="6" name="P"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>' +
  `<p:blipFill><a:blip r:embed="rId7">${blip}</a:blip>${crop}<a:stretch><a:fillRect/></a:stretch></p:blipFill>` +
  `<p:spPr><a:xfrm ${xfrm}><a:off x="${100 * EMU}" y="${50 * EMU}"/><a:ext cx="${200 * EMU}" cy="${100 * EMU}"/></a:xfrm>` +
  `<a:prstGeom prst="${geom}"><a:avLst/></a:prstGeom>${spPr}</p:spPr></p:pic>`;
const deck = (slide: string, image: Uint8Array = PNG, ext = 'png'): Uint8Array =>
  buildPptx([slide], {
    media: { [`ppt/media/image1.${ext}`]: image },
    slideRels: [`<Relationship Id="rId7" Target="../media/image1.${ext}" Type="${IMAGE}"/>`],
  });
interface Drawn {
  readonly layoutProfile?: 'libreoffice';
}
const itemsOf = async (file: Uint8Array, by: Drawn = {}): Promise<ReadonlyArray<PageItem>> => {
  const { flow } = Ream.parse(file);
  const registry = FontRegistry.fromBytes(FONTS);
  return (await layoutStyledDocument(flow.body, { ...flow, registry, ...by })).pages[0]!.commands;
};

const picturesOf = async (file: Uint8Array, by?: Drawn): Promise<ReadonlyArray<ImageItem>> =>
  (await itemsOf(file, by)).filter((item): item is ImageItem => item.type === 'image');
/** The box a shape's outline fills on the page, which is not turned here. */
const boxOf = ({ shape }: ShapeItem): ReadonlyArray<number> => {
  const points = shape.paths[0]!.segments.flatMap((s) => (s.op === 'line' ? [s] : []));
  const [xs, ys] = [points.map((p) => p.x), points.map((p) => p.y)];
  const [, , , , tx, ty] = shape.transform;
  const width = Math.max(...xs) - Math.min(0, ...xs);
  const height = Math.max(...ys) - Math.min(0, ...ys);
  return [tx, ty - height, width, height];
};
/** What the page draws, in order: a picture, or the box, fill and line of a shape. */
const drawnOn = async (file: Uint8Array): Promise<ReadonlyArray<unknown>> =>
  (await itemsOf(file)).flatMap((item) => {
    if (item.type === 'image') return [['picture', item.x, item.y, item.width, item.height]];
    if (item.type !== 'shape') return [];
    const { fillColorHex, stroke } = item.shape;
    return [[...boxOf(item), fillColorHex, stroke?.colorHex, stroke?.widthPt]];
  });
const box = (props: Partial<PptBoxInput>): Uint8Array =>
  buildPpt(
    [
      {
        boxes: [
          { anchor: { x: 100, y: 50, w: 200, h: 100 }, imageRef: 1, shapeType: 75, ...props },
        ],
      },
    ],
    { images: [PNG] },
  );
const FRAME = `${solid('FFFF00')}<a:ln w="${4 * EMU}">${solid('FF0000')}</a:ln>`;
const SHADOW =
  `<a:effectLst><a:outerShdw dist="${10 * EMU}" dir="0" blurRad="0" rotWithShape="0">` +
  '<a:srgbClr val="000000"/></a:outerShdw></a:effectLst>';
const convert = (
  file: Uint8Array,
  format: 'pdf' | 'svg' | 'html' | 'docx',
  options: { readonly pdfA?: 'PDF/A-1b' | 'PDF/A-2b' } = {},
): Promise<Uint8Array> => Ream.parse(file).convert(format, { fonts: FONTS, ...options });
const text = (bytes: Uint8Array): string => new TextDecoder('latin1').decode(bytes);

describe('the frame of a picture', () => {
  // [MS-ODRAW] fillStyleBooleanProperties and lineStyleBooleanProperties, both on.
  const framed = box({
    fillColorHex: 'FFFF00',
    lineColorHex: 'FF0000',
    props: [
      [0x01bf, 0x00100010],
      [0x01ff, 0x00080008],
      [0x01cb, 4 * EMU],
    ],
  });

  it.each([
    ['.pptx', deck(pic({ spPr: FRAME }))],
    ['.ppt', framed],
  ])('is its fill behind it and its line outside and over it, in a %s', async (_name, file) => {
    expect(await drawnOn(file)).toEqual([
      [98, 48, 204, 104, 'FFFF00', undefined, undefined],
      ['picture', 100, 50, 200, 100],
      [98, 48, 204, 104, undefined, 'FF0000', 4],
    ]);
  });

  it('is nothing for a picture of a .ppt that says nothing of either', async () => {
    expect(await drawnOn(box({}))).toEqual([['picture', 100, 50, 200, 100]]);
  });

  it('is in HTML the border and the ground of the picture itself', async () => {
    const html = text(await convert(deck(pic({ spPr: FRAME + SHADOW })), 'html'));
    const [style] = /<img [^>]*style="[^"]*"/u.exec(html.replace(/base64,[^"]*/u, ''))!;
    expect(style).toContain('background:#FFFF00');
    expect(style).toContain('border:4pt solid #FF0000');
    expect(style).toContain('box-shadow:10pt 0pt 0pt #000000');
  });

  it('is in a .docx the picture’s own, in one drawing', async () => {
    const crop = '<a:srcRect l="-50000" b="25000"/>';
    const written = await convert(deck(pic({ spPr: FRAME + SHADOW, crop })), 'docx');
    const xml = text(unzipSync(written)['word/document.xml']!);
    const drawings = xml.match(/<wp:anchor.*?<\/wp:anchor>/gsu) ?? [];
    const own = drawings.filter((d) => d.includes('<pic:pic'));
    expect(own).toHaveLength(1);
    expect(drawings.filter((d) => d.includes('FFFF00'))).toEqual(own);
    expect(own[0]).toContain(`<wp:extent cx="${200 * EMU}" cy="${100 * EMU}"/>`);
    expect(own[0]).toContain(`<wp:posOffset>${100 * EMU}</wp:posOffset>`);
    expect(own[0]).toContain('<a:srcRect l="-50000" b="25000"/>');
    expect(own[0]).toMatch(/<pic:spPr>.*FFFF00.*<a:ln w="50800">.*FF0000.*<a:outerShdw/su);
  });
});

describe('the part of a picture its frame shows', () => {
  it.each([
    ['.pptx', deck(pic({ crop: '<a:srcRect l="-50000"/>' }))],
    ['.ppt', box({ crop: { left: -0.5 } })],
  ])('leaves room where the crop goes past the picture, in a %s', async (_name, file) => {
    const [picture] = await picturesOf(file);
    // A third of the frame, for it would show one and a half pictures.
    expect(picture!.x).toBeCloseTo(100 + 200 / 3, 6);
    expect(picture!.width).toBeCloseTo((200 * 2) / 3, 6);
    expect(picture).toMatchObject({ y: 50, height: 100 });
    expect(picture!.crop?.left ?? 0).toBe(0);
  });

  it('turns about the middle of the frame, and is mirrored with it', async () => {
    const crop = '<a:srcRect l="-50000"/>';
    const [down] = await picturesOf(deck(pic({ crop, xfrm: 'rot="5400000"' })));
    // The free third is at the head of the frame once it is turned to the right.
    expect(down!.rotationDeg).toBe(90);
    expect(down!.x + down!.width / 2).toBeCloseTo(200, 6);
    expect(down!.y + down!.height / 2).toBeCloseTo(100 + 200 / 6, 6);
    const [mirrored] = await picturesOf(deck(pic({ crop, xfrm: 'flipH="1"' })));
    expect(mirrored!.x).toBeCloseTo(100, 6);
  });

  it('is cut from a drawing as from a photograph', async () => {
    const file = deck(pic({ crop: '<a:srcRect l="25000" r="25000"/>' }), WMF, 'wmf');
    const halves = (await itemsOf(file)).filter((i): i is ShapeItem => i.type === 'shape');
    expect(halves.map((i) => i.shape.fillColorHex)).toEqual(['FF0000', '0000FF']);
    // The two are 200 points wide each, and the frame shows the half beside their edge.
    for (const half of halves) {
      expect(half.clip).toEqual({ x: 100, y: 50, width: 200, height: 100 });
    }
    expect(halves.map((i) => i.shape.paths[0]!.segments[0])).toEqual([
      { op: 'move', x: -100, y: 100 },
      { op: 'move', x: 100, y: 100 },
    ]);
  });

  it('is cut to the preset its frame has', async () => {
    const [round] = await picturesOf(deck(pic({ geom: 'ellipse' })));
    expect(round!.clip?.paths).toHaveLength(1);
    const [square] = await picturesOf(deck(pic({})));
    expect(square!.clip).toBeUndefined();
  });
});

describe('a picture in a shape', () => {
  const shape = (xfrm: string, attrs = ''): string =>
    '<p:sp><p:nvSpPr><p:cNvPr id="5" name="B"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>' +
    `<a:xfrm ${xfrm}><a:off x="${100 * EMU}" y="${50 * EMU}"/><a:ext cx="${200 * EMU}" cy="${100 * EMU}"/></a:xfrm>` +
    `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:blipFill ${attrs}><a:blip r:embed="rId7"/>` +
    '<a:stretch><a:fillRect/></a:stretch></a:blipFill></p:spPr></p:sp>';

  it('is mirrored with it', async () => {
    const [picture] = await picturesOf(deck(shape('flipH="1"')));
    expect(picture).toMatchObject({ x: 100, y: 50, width: 200, height: 100, flipH: true });
  });

  // §20.1.8.14 `rotWithShape`, as tdf134174.pptx has it.
  it('turns with it, but where the fill says that it does not', async () => {
    const [turned] = await picturesOf(deck(shape('rot="5400000"', 'rotWithShape="1"')));
    expect(turned).toMatchObject({ x: 100, y: 50, width: 200, height: 100, rotationDeg: 90 });
    const [upright] = await picturesOf(deck(shape('rot="5400000"', 'rotWithShape="0"')));
    expect(upright!.rotationDeg ?? 0).toBe(0);
    const { x, y, width, height } = upright!;
    expect([x, y, width, height].map(Math.round)).toEqual([150, 0, 100, 200]);
  });

  // tdf134174.pptx and mirrored-graphic.pptx, as LibreOffice draws them.
  it('turns under libreoffice only where the shape is a picture cut to an outline', async () => {
    const like = { layoutProfile: 'libreoffice' } as const;
    const turn = 'rot="5400000" flipH="1"';
    const [cut] = await picturesOf(deck(pic({ geom: 'ellipse', xfrm: turn })), like);
    expect(cut).toMatchObject({ rotationDeg: 90, flipH: true });
    const [filled] = await picturesOf(deck(shape(turn)), like);
    expect([filled!.rotationDeg, filled!.flipH]).toEqual([undefined, undefined]);
  });

  it('is the one a drawing holds, in SVG as well', async () => {
    const bitmap = [
      ...u32(40),
      ...u32(1),
      ...u32(1),
      ...u16(1, 24),
      ...new Array<number>(24).fill(0),
      ...[60, 60, 200, 0],
    ];
    const blit = meta(0x0f43, [
      ...u32(0x00cc0020),
      ...u16(0, 1, 1, 0, 0, 100, 100, 0, 0),
      ...bitmap,
    ]);
    const image = wmfOf(blit);
    expect(await picturesOf(deck(pic({}), image, 'wmf'))).toHaveLength(1);
    const svg = text(await convert(deck(pic({}), image, 'wmf'), 'svg'));
    expect(svg).toMatch(/<image [^>]*data:image\/png;base64,/u);
  });
});

describe('the colours of a picture', () => {
  const pixelsOf = (pdf: Uint8Array, dict: RegExp): Uint8Array => {
    const at = [...text(pdf).matchAll(/<<[^>]*\/Subtype \/Image[^>]*>>\s*stream\r?\n/gu)].find(
      (m) => dict.test(m[0]),
    )!;
    return unzlibSync(pdf.slice(at.index + at[0].length));
  };

  // §20.1.8.11: (200, 60, 60) is at 0.4 of the way from black to white.
  it.each([
    [30000, 255],
    [60000, 0],
  ])('are black and white about a threshold of %d', async (thresh, tone) => {
    const file = deck(pic({ blip: `<a:biLevel thresh="${thresh}"/>` }));
    for (const pdfA of [undefined, 'PDF/A-1b', 'PDF/A-2b'] as const) {
      const pdf = await convert(file, 'pdf', pdfA ? { pdfA } : {});
      expect([...pixelsOf(pdf, /DeviceRGB/u).slice(0, 3)]).toEqual([tone, tone, tone]);
    }
  });

  it('of a drawing are changed colour by colour', async () => {
    const duotone = '<a:duotone><a:srgbClr val="000000"/><a:srgbClr val="00FF00"/></a:duotone>';
    const file = deck(pic({ blip: duotone }), WMF, 'wmf');
    const fills = (await itemsOf(file)).flatMap((i) =>
      i.type === 'shape' && i.shape.fillColorHex ? [i.shape.fillColorHex] : [],
    );
    expect(fills).toHaveLength(2);
    for (const fill of fills) expect(fill).toMatch(/^00[0-9A-F]{2}00$/u);
    expect(new Set(fills).size).toBe(2);
  });

  it('are washed in the picture itself where a PDF/A allows no space of its own', async () => {
    const file = deck(pic({ blip: '<a:lum bright="70000" contrast="-70000"/>' }));
    const pdf = await convert(file, 'pdf', { pdfA: 'PDF/A-2b' });
    const [r, g, b] = pixelsOf(pdf, /DeviceRGB/u);
    expect(r).toBeGreaterThan(220);
    expect(g).toBe(b);
    expect(g).toBeGreaterThan(200);
  });
});

describe('the shadow of a picture', () => {
  it('is that of its frame, or of what is seen of it where it lets the page through', async () => {
    const casts = async (image: Uint8Array): Promise<string> =>
      text(await convert(deck(pic({ spPr: SHADOW }), image), 'svg'));
    const solidOne = await casts(buildIndexedPng(1, 1, 8, [[200, 60, 60]], [0]));
    const clearOne = await casts(buildTinyPng(4, 4, [200, 60, 60, 128]));
    // The picture itself, and once more in the shadow's colour under it.
    expect(solidOne.match(/<image /gu)).toHaveLength(1);
    expect(clearOne.match(/<image /gu)!.length).toBeGreaterThan(1);
  });
});

describe('the shadow of a picture that repeats', () => {
  it('has every second copy mirrored where the file says so', () => {
    // Ten points a copy, the left half of each solid and the right half clear.
    const mask = { widthPx: 2, heightPx: 1, alpha: Uint8Array.of(255, 0) };
    const castAt = (flip?: 'x'): Array<number> => {
      const [w, h] = [40, 10];
      const segments: ReadonlyArray<PathSegment> = [
        { op: 'move', x: 0, y: 0 },
        { op: 'line', x: w, y: 0 },
        { op: 'line', x: w, y: h },
        { op: 'line', x: 0, y: h },
        { op: 'close' },
      ];
      const seen = silhouetteOf(
        {
          paths: [{ segments }],
          transform: [1, 0, 0, 1, 0, 0],
          shadow: {
            dxPt: 0,
            dyPt: 0,
            blurPt: 0,
            colorHex: '000000',
            alpha: 1,
            fillPicture: {
              resourceName: 'P',
              map: [10, 0, 0, -10, 0, 10],
              repeats: true,
              ...(flip ? { flip } : {}),
            },
          },
        },
        () => mask,
      )!;
      const row = Math.floor((h / 2 - seen.y) / seen.step) * seen.columns;
      return [2.5, 7.5, 12.5, 17.5, 22.5, 27.5].map(
        (x) => seen.values[row + Math.floor((x - seen.x) / seen.step)]!,
      );
    };
    expect(castAt()).toEqual([255, 0, 255, 0, 255, 0]);
    expect(castAt('x')).toEqual([255, 0, 0, 255, 255, 0]);
  });

  it('starts from the copy the file places, whichever way the first one seen lies', async () => {
    const tile = (flip: string): string =>
      `<a:tile sx="1000000" sy="1000000" algn="ctr" flip="${flip}"/>`;
    const shape = (flip: string): string =>
      '<p:sp><p:nvSpPr><p:cNvPr id="5" name="S"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>' +
      `<a:xfrm><a:off x="0" y="0"/><a:ext cx="${String(60 * EMU)}" cy="${String(60 * EMU)}"/></a:xfrm>` +
      '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>' +
      `<a:blipFill><a:blip r:embed="rId7"/>${tile(flip)}</a:blipFill>${SHADOW}</p:spPr></p:sp>`;
    const pattern = async (flip: string): Promise<string> =>
      /patternTransform="([^"]*)"/u.exec(
        text(await convert(deck(shape(flip), buildTinyPng(4, 4, [200, 60, 60, 128])), 'svg')),
      )![1]!;
    // 30 points a copy, the middle one at 15: the first seen is the one before it, at -15.
    expect(await pattern('none')).toContain('matrix(1 0 0 -1 -15 75)');
    expect(await pattern('xy')).toContain('matrix(-1 0 0 1 15 45)');
  });
});

describe('what a picture on a slide does not get', () => {
  const told = (slide: string, image?: Uint8Array, ext?: string): ReadonlyArray<string> =>
    Ream.parse(deck(slide, image, ext)).losses.map((loss) => loss.detail);

  it.each([
    [
      'a frame, a shadow and room past its edge',
      { spPr: FRAME + SHADOW, crop: '<a:srcRect l="-50000"/>' },
    ],
    ['black and white', { blip: '<a:biLevel thresh="50000"/>' }],
    ['shades of grey', { blip: '<a:grayscl/>' }],
    ['a brightness', { blip: '<a:lum bright="20000"/>' }],
    [
      'two colours',
      { blip: '<a:duotone><a:srgbClr val="000000"/><a:srgbClr val="00FF00"/></a:duotone>' },
    ],
  ])('is nothing for %s', (_what, parts) => {
    expect(told(pic(parts))).toEqual([]);
  });

  it('is told of a drawing that is mirrored or casts a shadow', () => {
    expect(told(pic({ xfrm: 'flipH="1"' }), WMF, 'wmf')).toEqual([
      'a mirrored EMF or WMF picture is drawn as it is',
    ]);
    expect(told(pic({ spPr: SHADOW }), WMF, 'wmf')).toEqual([
      'the shadow of an EMF or WMF picture',
    ]);
  });
});
