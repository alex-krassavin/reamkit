// The colours a Word file gives its pictures (§20.1.8.13 `a:blip`): two tones, greys, black
// and white, one colour changed, and how opaque they are, in DrawingML, in VML and in the
// binary files. Only the brightness and the contrast were read.

import { readFileSync } from 'node:fs';

import { unzlibSync } from 'fflate';
import { describe, expect, it } from 'vitest';

import { buildDoc, buildFopt, buildPicf } from './fixtures/build-doc';
import { buildDocxFromBody } from './fixtures/build-docx';
import { buildTinyPng } from './fixtures/build-png';
import { buildPpt } from './fixtures/build-ppt';
import { JPEG } from './fixtures/flat-jpeg';
import { buildWmf, meta, u16, u32 } from './fixtures/build-wmf';
import type { DocShapeProp } from './fixtures/build-doc';
import type { BodyElement, PictureTones } from '@/core/document-model';
import type { PictureLook } from '@/core/drawingml/picture-colors';
import { Ream } from '@/core/converter/ream';
import { pictureLook } from '@/core/drawingml/picture-colors';

const FONTS = {
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
};
const EMU = 12700;
const PNG = buildTinyPng(4, 4, [200, 60, 60, 255]);
/** A red square, [MS-WMF]: a solid brush, taken, and a rectangle. */
const WMF = buildWmf(
  meta(0x02fc, [...u16(0), ...u32(0x0000ff), ...u16(0)]),
  meta(0x012d, u16(0)),
  meta(0x041b, u16(90, 90, 10, 10)),
);

/** A bitmap of one colour blitted over the whole of a drawing, [MS-WMF] §2.3.1.6. */
const BLITTED = buildWmf(
  meta(0x0f43, [
    ...u32(0x00cc0020),
    ...u16(0, 1, 1, 0, 0, 100, 100, 0, 0),
    // [MS-WMF] §2.2.2.3 — a header of 40 bytes, one pixel by one of 24 bits, blue first.
    ...[...u32(40), ...u32(1), ...u32(1), ...u16(1, 24), ...new Array<number>(24).fill(0)],
    ...[60, 60, 200, 0],
  ]),
);

const GREY = { shadowHex: '000000', highlightHex: 'FFFFFF' };
/** Greys LibreOffice does not draw. */
const OF_OFFICE = { ...GREY, byOfficeOnly: true } as const;
const TONES = '<a:duotone><a:srgbClr val="102030"/><a:srgbClr val="F0E0D0"/></a:duotone>';
const CHANGE =
  '<a:clrChange><a:clrFrom><a:srgbClr val="C83C3C"/></a:clrFrom>' +
  '<a:clrTo><a:srgbClr val="00FF00"/></a:clrTo></a:clrChange>';

const file = (body: string, bytes = PNG, extension = 'png'): Uint8Array =>
  buildDocxFromBody(body, {
    images: { rId20: { contentType: `image/${extension}`, bytes, extension } },
  });
const size = `cx="${String(72 * EMU)}" cy="${String(72 * EMU)}"`;
const pic = (blip: string, more = '', spPr = ''): string =>
  '<pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
  '<pic:nvPicPr><pic:cNvPr id="2" name="P"/><pic:cNvPicPr/></pic:nvPicPr>' +
  `<pic:blipFill><a:blip r:embed="rId20">${blip}</a:blip>${more}` +
  '<a:stretch><a:fillRect/></a:stretch></pic:blipFill>' +
  `<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext ${size}/></a:xfrm>` +
  `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>${spPr}</pic:spPr></pic:pic>`;
const inline = (uri: string, graphic: string): string =>
  `<w:r><w:drawing><wp:inline><wp:extent ${size}/><wp:docPr id="1" name="P"/>` +
  '<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">' +
  `<a:graphicData uri="http://schemas.${uri}">${graphic}</a:graphicData></a:graphic>` +
  '</wp:inline></w:drawing></w:r>';
const drawn = (...of: Parameters<typeof pic>): string =>
  inline('openxmlformats.org/drawingml/2006/picture', pic(...of));
const grouped = (...of: Parameters<typeof pic>): string =>
  inline(
    'microsoft.com/office/word/2010/wordprocessingGroup',
    '<wpg:wgp xmlns:wpg="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup">' +
      `<wpg:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext ${size}/>` +
      `<a:chOff x="0" y="0"/><a:chExt ${size}/></a:xfrm></wpg:grpSpPr>${pic(...of)}</wpg:wgp>`,
  );
const alone = (run: string): string => `<w:p>${run}</w:p>`;
const inWords = (run: string): string => `<w:p><w:r><w:t>before</w:t></w:r>${run}</w:p>`;

/** The look of the first picture a document holds: alone, in a line, or in a group. */
function lookOf(body: ReadonlyArray<BodyElement>): PictureLook {
  for (const el of body) {
    if (el.kind === 'image') return pictureLook(el.image);
    if (el.kind === 'shape') return pictureLook(el.shape.children![0]!.shape.fill);
    const run = el.kind === 'paragraph' && el.paragraph.runs.find((r) => r.inlineImage);
    if (run) return pictureLook(run.inlineImage!);
  }
  throw new Error('no picture');
}
const look = (bytes: Uint8Array): PictureLook => lookOf(Ream.parse(bytes).flow.body);

const text = (bytes: Uint8Array): string => new TextDecoder('latin1').decode(bytes);
/** The first colour of the picture a PDF holds. */
function pixelOf(pdf: Uint8Array): Array<number> {
  const at = [...text(pdf).matchAll(/<<[^>]*\/Subtype \/Image[^>]*>>\s*stream\r?\n/gu)].find((m) =>
    m[0].includes('/DeviceRGB'),
  )!;
  return [...unzlibSync(pdf.slice(at.index + at[0].length)).slice(0, 3)];
}
const told = async (body: string, format: 'pdf' | 'html' = 'pdf'): Promise<Array<string>> => {
  const { losses } = await Ream.parse(file(body)).convertWithReport(format, { fonts: FONTS });
  return losses.map((loss) => `${loss.severity} ${loss.detail}`);
};

describe('the colours of a picture in a .docx', () => {
  it.each([
    ['<a:grayscl/>', { duotone: GREY }],
    ['<a:biLevel thresh="25000"/>', { duotone: { ...GREY, threshold: 0.25 } }],
    [TONES, { duotone: { shadowHex: '102030', highlightHex: 'F0E0D0' } }],
    ['<a:alphaModFix amt="40000"/>', { alpha: 0.4 }],
  ])('are what %s says: alone, in a line and in a group', (blip, wanted) => {
    for (const body of [alone(drawn(blip)), inWords(drawn(blip)), alone(grouped(blip))]) {
      expect(look(file(body))).toEqual(wanted);
    }
  });

  it('are its own where it says nothing', () => {
    expect(look(file(alone(drawn(''))))).toEqual({});
  });

  it('go with the part a group shows of it', () => {
    const cut = '<a:srcRect l="25000" b="-25000"/>';
    const [group] = Ream.parse(file(alone(grouped(TONES, cut)))).flow.body;
    expect(group?.kind === 'shape' && group.shape.children?.[0]?.shape.fill).toMatchObject({
      imageCrop: { left: 0.25, top: 0, right: 0, bottom: 0 },
      imageFillRect: { left: 0, top: 0, right: 0, bottom: 0.2 },
      duotone: { shadowHex: '102030' },
    });
  });

  it('are in a line of the PDF those of the picture itself', async () => {
    const doc = Ream.parse(file(inWords(drawn('<a:grayscl/>'))));
    for (const of of [{}, { pdfA: 'PDF/A-1b' }, { pdfA: 'PDF/A-2b' }] as const) {
      // 0.3 × 200 + 0.59 × 60 + 0.11 × 60 of 255 are 102.
      expect(pixelOf(await doc.convert('pdf', { fonts: FONTS, ...of }))).toEqual([102, 102, 102]);
    }
  });

  it('are those of a JPEG in a line too, in its colour space or in its samples', async () => {
    const tones = '<a:duotone><a:srgbClr val="FF0000"/><a:srgbClr val="FF0000"/></a:duotone>';
    const doc = Ream.parse(file(inWords(drawn(tones)), JPEG, 'jpeg'));
    expect(text(await doc.convert('pdf', { fonts: FONTS }))).toContain('/ReamGray');
    const { bytes, losses } = await doc.convertWithReport('pdf', {
      fonts: FONTS,
      pdfA: 'PDF/A-2b',
    });
    expect(pixelOf(bytes)).toEqual([255, 0, 0]);
    expect(losses).toEqual([]);
  });

  it('are in SVG and in HTML a filter, and how opaque it is', async () => {
    const doc = Ream.parse(file(inWords(drawn(`<a:alphaModFix amt="40000"/>${TONES}`))));
    const svg = text(await doc.convert('svg', { fonts: FONTS }));
    expect(svg).toMatch(/<image [^>]*filter="url\(#tint\d+\)"/u);
    expect(svg).toMatch(/<image [^>]*opacity="0\.4"/u);
    const html = text(await doc.convert('html'));
    expect(html).toMatch(/<img [^>]*filter:url\(#\w+\)[^>]*opacity:0\.4/u);
  });

  it('let the page through in a line of the PDF', async () => {
    const pdf = await Ream.parse(file(inWords(drawn('<a:alphaModFix amt="40000"/>')))).convert(
      'pdf',
      { fonts: FONTS },
    );
    expect(text(pdf)).toContain('/ca 0.4');
  });

  it('let nothing through as LibreOffice draws them, but in a group', async () => {
    const drawnIn = async (body: string): Promise<string> =>
      text(
        await Ream.parse(file(body)).convert('pdf', { fonts: FONTS, layoutProfile: 'libreoffice' }),
      );
    const blip = '<a:alphaModFix amt="40000"/>';
    expect(await drawnIn(inWords(drawn(blip)))).not.toContain('/ca 0.4');
    expect(await drawnIn(alone(drawn(blip)))).not.toContain('/ca 0.4');
    expect(await drawnIn(alone(grouped(blip)))).toContain('/ca 0.4');
  });

  it('are those of the bitmap a drawing in a line holds', async () => {
    const doc = Ream.parse(file(inWords(drawn('<a:grayscl/>')), BLITTED, 'wmf'));
    for (const of of [{}, { pdfA: 'PDF/A-1b' }, { pdfA: 'PDF/A-2b' }] as const) {
      expect(pixelOf(await doc.convert('pdf', { fonts: FONTS, ...of }))).toEqual([102, 102, 102]);
    }
    const svg = text(await doc.convert('svg', { fonts: FONTS }));
    expect(svg).toMatch(/<image [^>]*filter="url\(#tint\d+\)"/u);
  });

  it('are solid in a drawing, and that is told', async () => {
    const seen = file(alone(drawn('<a:alphaModFix amt="40000"/>')), WMF, 'wmf');
    const { losses } = await Ream.parse(seen).convertWithReport('pdf', { fonts: FONTS });
    expect(losses.map((l) => l.detail)).toEqual([
      'a see-through EMF or WMF picture is drawn solid',
    ]);
  });

  it('change those of a drawing in a line one by one', async () => {
    const svgOf = async (blip: string): Promise<string> =>
      text(
        await Ream.parse(file(inWords(drawn(blip)), WMF, 'wmf')).convert('svg', { fonts: FONTS }),
      ).toLowerCase();
    expect(await svgOf('')).toContain('#ff0000');
    // 0.3 of the way from the one tone to the other.
    const changed = await svgOf(TONES);
    expect(changed).not.toContain('#ff0000');
    expect(changed).toMatch(/fill="#535a60"/u);
  });
});

describe('the colours of a picture in VML', () => {
  const vml = (attributes: string): Uint8Array =>
    file(
      alone(
        '<w:r><w:pict xmlns:v="urn:schemas-microsoft-com:vml">' +
          `<v:shape style="width:72pt;height:72pt"><v:imagedata r:id="rId20"${attributes}/>` +
          '</v:shape></w:pict></w:r>',
      ),
    );

  it('are greys, or black and white by the half', () => {
    const byHalf = { ...OF_OFFICE, threshold: 0.5 };
    expect(look(vml(' grayscale="t"'))).toEqual({ duotone: OF_OFFICE });
    expect(look(vml(' bilevel="true"'))).toEqual({ duotone: byHalf });
    expect(look(vml(' grayscale="t" bilevel="t"'))).toEqual({ duotone: byHalf });
    expect(look(vml(' grayscale="f" bilevel="f"'))).toEqual({});
  });

  it('are its own as LibreOffice draws it', async () => {
    const doc = Ream.parse(vml(' grayscale="t"'));
    const drawnBy = async (layoutProfile: 'word' | 'libreoffice'): Promise<Array<number>> =>
      pixelOf(await doc.convert('pdf', { fonts: FONTS, layoutProfile, pdfA: 'PDF/A-2b' }));
    expect(await drawnBy('word')).toEqual([102, 102, 102]);
    expect(await drawnBy('libreoffice')).toEqual([200, 60, 60]);
  });
});

describe('the colours of a picture in a binary file', () => {
  // Blip Boolean Properties: which are stated in the upper half, and what they are in the lower.
  const cases: ReadonlyArray<readonly [ReadonlyArray<readonly [number, number]>, PictureLook]> = [
    [[[0x013f, 0x00040004]], { duotone: OF_OFFICE }],
    [[[0x013f, 0x00020002]], { duotone: { ...OF_OFFICE, threshold: 0.5 } }],
    [[[0x013f, 0x00060006]], { duotone: { ...OF_OFFICE, threshold: 0.5 } }],
    [[[0x013f, 0x00060000]], {}],
    [[[0x013f, 0x00000004]], {}],
    [
      [
        [0x0108, 0x8000],
        [0x0109, 0x2000],
      ],
      { wash: { gain: 0.5, black: 0.125 } },
    ],
  ];
  const pib: DocShapeProp = [0x0104, 1];

  it('are those of its shape in a .doc: in a line, floating and in a group', () => {
    for (const [props, wanted] of cases) {
      const fsp = [0xb2, 0x04, 0x0a, 0xf0, 8, 0, 0, 0, 1, 4, 0, 0, 0, 0x0a, 0, 0];
      const shape = Uint8Array.from([...fsp, ...buildFopt(props)]);
      const head = [0x0f, 0, 0x04, 0xf0, shape.length & 0xff, shape.length >> 8, 0, 0];
      const inLine = buildDoc([{ text: '\u0001\r', compressed: true }], {
        formatRuns: [{ length: 1, picOffset: 0 }, { length: 1 }],
        data: buildPicf(Uint8Array.from([...head, ...shape, ...PNG]), 1440, 1440),
      });
      expect(look(inLine)).toEqual(wanted);

      const placed = { cp: 0, rectTwips: [0, 0, 1440, 1440] as const };
      const of = { type: 75, props: [...props, pib] };
      const members = [{ anchor: [0, 0, 1000, 1000] as const, ...of }];
      const group = { box: [0, 0, 1000, 1000] as const, members };
      for (const placedShape of [
        { ...placed, ...of },
        { ...placed, type: 0, group },
      ]) {
        const doc = buildDoc([{ text: '\b\r', compressed: false }], {
          shapes: [placedShape],
          pictures: [PNG],
        });
        expect(look(doc)).toEqual(wanted);
      }
    }
  });

  it('are those of its shape in a .ppt', () => {
    for (const [props, wanted] of cases) {
      const anchor = { x: 100, y: 50, w: 200, h: 100 };
      const boxes = [{ anchor, imageRef: 1, shapeType: 75, props }];
      // LibreOffice reads the greys of a deck, and black and white only beside them.
      const isRead = ((props[0]?.[1] ?? 0) & 4) !== 0;
      const { duotone, ...rest } = wanted;
      const { byOfficeOnly: _not, ...read }: PictureTones = duotone ?? GREY;
      const inDeck = duotone && { duotone: isRead ? read : duotone };
      expect(look(buildPpt([{ boxes }], { images: [PNG] }))).toEqual({ ...rest, ...inDeck });
    }
  });
});

describe('what a picture of a .docx asks for and does not get', () => {
  it('is told: one colour changed, a tint, and what is round it', async () => {
    const kept = 'degraded a photograph keeps the colour the file changes in it';
    for (const body of [
      alone(drawn(CHANGE)),
      inWords(drawn(CHANGE)),
      alone(grouped(CHANGE)),
      alone(drawn(CHANGE)) + alone(grouped(CHANGE)),
    ]) {
      expect(await told(body)).toEqual([kept]);
    }
    const tint = '<a:tint hue="0" amt="50000"/>';
    const mirrored = '<a:effectLst><a:reflection stA="50000" endPos="30000"/></a:effectLst>';
    for (const body of [alone(drawn(tint, '', mirrored)), alone(grouped(tint, '', mirrored))]) {
      expect(await told(body)).toEqual([
        'degraded a picture is drawn without a tint',
        'dropped the reflection of a picture',
      ]);
    }
  });

  it('is told of a picture the file only links to', async () => {
    const linked = drawn('').replace('r:embed', 'r:link');
    expect(await told(alone(linked))).toEqual([
      'dropped a picture the file links to and does not hold',
    ]);
  });

  it('is not told of a drawing that is hidden', async () => {
    const hidden = drawn('<a:tint/>')
      .replace('<wp:inline>', '<wp:anchor behindDoc="0">')
      .replace('</wp:inline>', '</wp:anchor>')
      .replace('<wp:docPr ', '<wp:docPr hidden="1" ');
    expect(await told(alone(hidden))).toEqual([]);
  });
});
