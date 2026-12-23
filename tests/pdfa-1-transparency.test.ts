import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';
import { unzlibSync } from 'fflate';

import { buildDocxFromBody } from './fixtures/build-docx';
import { buildPptx } from './fixtures/build-pptx';
import { buildTinyPng } from './fixtures/build-png';
import type { ImageItem } from '@/layout/page-doc';
import type { Loss } from '@/core/ir';
import { Ream } from '@/core/converter/ream';
import { DotScreens, dotMask } from '@/pdf/dot-screen';
import { PageGround, boxOutline } from '@/pdf/page-ground';
import { PdfDocument } from '@/pdf/writer';

const FONTS = {
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
  bold: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Bold.ttf')),
};
const JPEG = new Uint8Array(
  Buffer.from(
    // A grey 8 by 8 JPEG of one tone.
    '/9j/2wBDABALDA4MChAODQ4SERATGCgaGBYWGDEjJR0oOjM9PDkzODdASFxOQERXRTc4UG1RV19iZ2hnPk1xeXBkeFxlZ2P/' +
      'wAALCAAIAAgBAREA/8QAHwAAAQUBAQEBAQEAAAAAAAAAAAECAwQFBgcICQoL/8QAtRAAAgEDAwIEAwUFBAQAAAF9AQID' +
      'AAQRBRIhMUEGE1FhByJxFDKBkaEII0KxwRVS0fAkM2JyggkKFhcYGRolJicoKSo0NTY3ODk6Q0RFRkdISUpTVFVWV1hZWmNk' +
      'ZWZnaGlqc3R1dnd4eXqDhIWGh4iJipKTlJWWl5iZmqKjpKWmp6ipqrKztLW2t7i5usLDxMXGx8jJytLT1NXW19jZ2uHi4+Tl' +
      '5ufo6erx8vP09fb3+Pn6/9oACAEBAAA/AA//2Q==',
    'base64',
  ),
);

const fill = (hex: string, alpha?: number): string =>
  `<a:solidFill><a:srgbClr val="${hex}">` +
  (alpha === undefined ? '' : `<a:alpha val="${alpha * 100000}"/>`) +
  '</a:srgbClr></a:solidFill>';

/** A rectangle on the slide, at `x`, `y` and of a size, all in points. */
const box = (at: readonly [number, number, number, number], props: string, text = ''): string => {
  const [x, y, w, h] = at.map((v) => v * 12700);
  return (
    '<p:sp><p:nvSpPr><p:cNvPr id="2" name="Box"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>' +
    `<p:spPr><a:xfrm><a:off x="${x}" y="${y}"/><a:ext cx="${w}" cy="${h}"/></a:xfrm>` +
    `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>${props}</p:spPr>` +
    `<p:txBody><a:bodyPr/><a:p>${text}</a:p></p:txBody></p:sp>`
  );
};
const picture = (props = ''): string =>
  '<p:pic><p:nvPicPr><p:cNvPr id="3" name="Pic"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>' +
  `<p:blipFill><a:blip r:embed="rId9">${props}</a:blip><a:stretch><a:fillRect/></a:stretch></p:blipFill>` +
  '<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1270000" cy="1270000"/></a:xfrm>' +
  '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>';

interface Written {
  readonly pdf: string;
  readonly losses: ReadonlyArray<Loss>;
}

const write = async (
  shapes: ReadonlyArray<string>,
  pdfA: 'PDF/A-1a' | 'PDF/A-1b' | 'PDF/A-2b' = 'PDF/A-1b',
  image?: { readonly name: string; readonly bytes: Uint8Array },
): Promise<Written> => {
  const deck = buildPptx(shapes, {
    ...(image
      ? {
          media: { [`ppt/media/${image.name}`]: image.bytes },
          slideRels: [
            '<Relationship Id="rId9" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" ' +
              `Target="../media/${image.name}"/>`,
          ],
        }
      : {}),
  });
  const { bytes, losses } = await Ream.parse(deck).convertWithReport('pdf', { fonts: FONTS, pdfA });
  return { pdf: new TextDecoder('latin1').decode(bytes), losses };
};

/** The colours the slide's shapes are filled in, one after the other, as hexes. */
const fills = (pdf: string): Array<string> =>
  [...pdf.matchAll(/^([\d.]+) ([\d.]+) ([\d.]+) rg$/gm)].map((m) =>
    [m[1], m[2], m[3]]
      .map((v) =>
        Math.round(Number(v) * 255)
          .toString(16)
          .padStart(2, '0'),
      )
      .join('')
      .toUpperCase(),
  );
const inks = (pdf: string): Array<string> =>
  [...pdf.matchAll(/^([\d. ]+) RG$/gm)].map((m) => m[1]!);
const isSolid = (pdf: string): boolean => !/\/(ca|CA|SMask) /.test(pdf);
const told = (losses: ReadonlyArray<Loss>): Array<string> =>
  losses.filter((l) => l.feature === 'pdf.archival').map((l) => `${l.where} ${l.detail}`);
/** What of a one-bit mask is painted, 0…1. */
const share = (mask: Uint8Array): number => {
  const bits = unzlibSync(mask);
  let left = 0;
  for (const byte of bits) for (let b = byte; b > 0; b >>= 1) left += b & 1;
  return 1 - left / (bits.length * 8);
};

// ISO 19005-1 §6.4: no soft mask, no opacity but 1. A file that says it is
// PDF/A-1 and has them is not one: 98 of 1703 corpus files were so.
describe('PDF/A-1 has no transparency', () => {
  const over = box([0, 0, 200, 200], fill('0000FF'));

  it('mixes a see-through fill with the one colour under it, and says nothing', async () => {
    for (const pdfA of ['PDF/A-1a', 'PDF/A-1b'] as const) {
      const onPaper = await write([box([20, 20, 50, 50], fill('FF0000', 0.4))], pdfA);
      expect(isSolid(onPaper.pdf)).toBe(true);
      expect(fills(onPaper.pdf)).toContain('FF9999');
      expect(told(onPaper.losses)).toEqual([]);
      const onBlue = await write([over + box([20, 20, 50, 50], fill('FF0000', 0.4))], pdfA);
      expect(isSolid(onBlue.pdf)).toBe(true);
      expect(fills(onBlue.pdf)).toContain('660099');
      expect(told(onBlue.losses)).toEqual([]);
    }
  });

  it('paints one over several colours as dots, and says so', async () => {
    const half = box([150, 20, 100, 50], fill('FF0000', 0.4));
    const { pdf, losses } = await write([over + half, over, over + half]);
    expect(isSolid(pdf)).toBe(true);
    // The colour itself, through a one-bit mask.
    expect(fills(pdf)).toContain('FF0000');
    expect(/\/Subtype \/Image \/ImageMask true /.test(pdf)).toBe(true);
    expect(/\/Dot0 Do/.test(pdf)).toBe(true);
    expect(told(losses)).toEqual([
      'pages 1, 3 PDF/A-1 has no transparency: a see-through fill over other content is drawn as fine dots',
    ]);
  });

  it('keeps the words under a see-through shape', async () => {
    const words = box([20, 20, 100, 50], '<a:noFill/>', '<a:r><a:t>Under</a:t></a:r>');
    const { pdf, losses } = await write([words + box([0, 0, 200, 200], fill('FF0000', 0.25))]);
    expect(isSolid(pdf)).toBe(true);
    expect(/\/Dot0 Do/.test(pdf)).toBe(true);
    expect(told(losses)).toHaveLength(1);
  });

  it('paints a see-through line in the two colours it has', async () => {
    const line = `<a:ln w="50800">${fill('FF0000', 0.4)}</a:ln>`;
    const { pdf, losses } = await write([box([20, 20, 50, 50], fill('0000FF') + line)]);
    expect(isSolid(pdf)).toBe(true);
    // Half of it on the paper, and half on the shape's own fill.
    expect(inks(pdf)).toEqual(['1 0.6 0.6', '0.4 0 0.6']);
    expect(told(losses)).toEqual([]);
  });

  it('mixes see-through words with what they stand on', async () => {
    // [MS-DOCX] §2.6.1 — w14:alpha is how much is let through.
    const run =
      '<w:r><w:rPr><w:shd w:val="clear" w:fill="FFFF00"/>' +
      '<w14:textFill xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"><w14:solidFill>' +
      '<w14:srgbClr w14:val="000000"><w14:alpha w14:val="60000"/></w14:srgbClr>' +
      '</w14:solidFill></w14:textFill></w:rPr><w:t>Pale</w:t></w:r>';
    const { bytes, losses } = await Ream.parse(
      buildDocxFromBody(`<w:p>${run}</w:p>`),
    ).convertWithReport('pdf', { fonts: FONTS, pdfA: 'PDF/A-1b' });
    const pdf = new TextDecoder('latin1').decode(bytes);
    expect(isSolid(pdf)).toBe(true);
    expect(fills(pdf)).toContain('999900');
    expect(told(losses)).toEqual([]);
  });

  it('paints a shadow in its tones, and as dots over several colours', async () => {
    const cast = (blurRad: number): string =>
      `<a:effectLst><a:outerShdw blurRad="${blurRad}" dist="63500" dir="2700000">` +
      '<a:srgbClr val="000000"><a:alpha val="40000"/></a:srgbClr></a:outerShdw></a:effectLst>';
    const hard = await write([box([20, 20, 50, 50], fill('0000FF') + cast(0))]);
    expect(isSolid(hard.pdf)).toBe(true);
    expect(fills(hard.pdf)).toContain('999999');
    expect(told(hard.losses)).toEqual([]);
    // One with a soft edge is a picture: its greys are looked up in the colours
    // they make with the paper, and where there is no shadow nothing is painted.
    const soft = await write([box([20, 20, 50, 50], fill('0000FF') + cast(63500))]);
    expect(isSolid(soft.pdf)).toBe(true);
    const palette = /\/ColorSpace \[\/Indexed \/DeviceRGB 255 <([0-9A-Fa-f]+)>\]/.exec(
      soft.pdf,
    )?.[1];
    expect(palette?.slice(0, 6).toUpperCase()).toBe('FFFFFF');
    expect(palette?.slice(102 * 6, 102 * 6 + 6)).toBe('999999');
    expect(soft.pdf).toContain('/Mask [0 0]');
    expect(told(soft.losses)).toEqual([]);
    for (const blurRad of [0, 63500]) {
      const across = await write([over + box([170, 20, 50, 50], fill('00FF00') + cast(blurRad))]);
      expect(isSolid(across.pdf)).toBe(true);
      expect(across.pdf).toMatch(/\/ImageMask true/);
      expect(told(across.losses)).toEqual([
        'page 1 PDF/A-1 has no transparency: a shadow over other content is drawn as fine dots',
      ]);
    }
  });

  it('mixes a gradient that fades, and leaves a hard step in one hard', async () => {
    const stop = (at: number, hex: string, alpha: number): string =>
      `<a:gs pos="${at * 1000}"><a:srgbClr val="${hex}"><a:alpha val="${alpha * 1000}"/></a:srgbClr></a:gs>`;
    const shade = (stops: string): string =>
      `<a:gradFill><a:gsLst>${stops}</a:gsLst><a:lin ang="0"/></a:gradFill>`;
    const fading = await write([
      box([20, 20, 50, 50], shade(stop(0, 'FF0000', 100) + stop(100, 'FF0000', 0))),
    ]);
    expect(isSolid(fading.pdf)).toBe(true);
    expect(fading.pdf).toContain('/C0 [1 0 0]');
    expect(fading.pdf).toContain('/C1 [1 1 1]');
    expect(told(fading.losses)).toEqual([]);
    const hard = await write([
      box([20, 20, 50, 50], shade(stop(50, '000000', 50) + stop(50, '0000FF', 100))),
    ]);
    expect(isSolid(hard.pdf)).toBe(true);
    expect((hard.pdf.match(/\/C0 /g) ?? []).length).toBeLessThan(4);
  });

  it('paints the dots of a gradient in plain colours', async () => {
    // Poppler gives a gradient painted through a mask twice its share.
    const shade =
      '<a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="FF0000"><a:alpha val="50000"/></a:srgbClr></a:gs>' +
      '<a:gs pos="100000"><a:srgbClr val="FF4000"><a:alpha val="50000"/></a:srgbClr></a:gs></a:gsLst><a:lin ang="0"/></a:gradFill>';
    const { pdf, losses } = await write([over + box([150, 20, 100, 50], shade)]);
    expect(isSolid(pdf)).toBe(true);
    expect(/\/Pattern/.test(pdf)).toBe(false);
    // The slide's blue, and nine from the one stop to the other: the pieces of
    // the curve Office mixes two colours on, fast at first.
    const greens = fills(pdf)
      .filter((hex) => hex.startsWith('FF'))
      .map((hex) => parseInt(hex.slice(2, 4), 16));
    expect(greens.sort((a, b) => a - b).map((g) => Math.round(g / 16))).toEqual([
      0, 1, 2, 2, 3, 3, 4, 4, 4,
    ]);
    expect(told(losses)).toHaveLength(1);
  });

  it('lays a picture’s soft mask on the paper, and cuts it in dots elsewhere', async () => {
    const png = { name: 'a.png', bytes: buildTinyPng(4, 4, [200, 50, 50, 128]) };
    const onPaper = await write([picture()], 'PDF/A-1b', png);
    expect(isSolid(onPaper.pdf)).toBe(true);
    expect(onPaper.pdf).not.toMatch(/\/Mask /);
    expect(told(onPaper.losses)).toEqual([]);
    const elsewhere = await write(
      [box([50, 50, 200, 200], fill('0000FF')) + picture()],
      'PDF/A-1b',
      png,
    );
    expect(isSolid(elsewhere.pdf)).toBe(true);
    expect(elsewhere.pdf).toMatch(/\/Mask \d+ 0 R/);
    expect(told(elsewhere.losses)).toEqual([
      'page 1 PDF/A-1 has no transparency: a see-through picture over other content is drawn as fine dots',
    ]);
  });

  it('states a see-through JPEG in its colour space, its data as it was', async () => {
    const jpeg = { name: 'a.jpg', bytes: JPEG };
    const { pdf, losses } = await write(
      [picture('<a:alphaModFix amt="50000"/>')],
      'PDF/A-1b',
      jpeg,
    );
    expect(isSolid(pdf)).toBe(true);
    expect(pdf.includes('/Filter /DCTDecode')).toBe(true);
    expect(/\/ColorSpace \[\/DeviceN \[\/ReamGray\] \/DeviceRGB/.test(pdf)).toBe(true);
    expect(told(losses)).toEqual([]);
  });

  it('leaves a JPEG 2000 out, which PDF/A-1 does not allow, and says so', async () => {
    // The signature and the header of a JP2, 128 by 64; its size is all that is read.
    const box2 = (type: string, ...data: ReadonlyArray<number>): Array<number> => [
      ...[0, 0, 0, 8 + data.length],
      ...Array.from(type, (c) => c.charCodeAt(0)),
      ...data,
    ];
    const jp2 = Uint8Array.from([
      ...box2('jP  ', 0x0d, 0x0a, 0x87, 0x0a),
      ...box2('jp2h', ...box2('ihdr', 0, 0, 0, 64, 0, 0, 0, 128, 0, 3, 7, 7, 0, 0)),
    ]);
    const { pdf, losses } = await write([picture()], 'PDF/A-1b', { name: 'a.jp2', bytes: jp2 });
    expect(pdf.includes('/JPXDecode')).toBe(false);
    expect(losses).toContainEqual({
      severity: 'dropped',
      feature: 'images.jp2',
      detail: 'PDF/A-1 does not allow JPEG 2000: the picture is left out',
      where: 'page 1',
    });
  });

  it('leaves PDF/A-2 its opacity', async () => {
    const { pdf, losses } = await write([box([20, 20, 50, 50], fill('FF0000', 0.4))], 'PDF/A-2b');
    expect(pdf.includes('/ca 0.4')).toBe(true);
    expect(told(losses)).toEqual([]);
  });
});

describe('a screen of dots', () => {
  it('paints the share of its dots the opacity asks for, in both patterns', () => {
    for (const pattern of [0, 1] as const) {
      for (const alpha of [0, 0.25, 0.5, 0.75, 1]) {
        expect(share(dotMask(64, 64, () => alpha, pattern))).toBeCloseTo(alpha, 2);
      }
    }
  });

  it('mixes a gradient’s colour and its opacity out of plain colours', () => {
    const doc = new PdfDocument();
    const side = 64 * 0.24;
    for (const pattern of [0, 1] as const) {
      const screens = new DotScreens(doc, () => undefined).shaded(
        { x0: 0, y0: 0, x1: side, y1: side },
        () => ({ rgb: [0, 0, 0], alpha: 0.5, from: [0, 0, 0], to: [64, 0, 0], share: 0.625 }),
        pattern,
      );
      // Halfway between the third and the fourth of four steps.
      expect(screens.map((s) => s.colorHex).sort()).toEqual(['200000', '300000']);
    }
  });

  it('lets a screen of the other pattern show between its dots in its own share', () => {
    const [a, b] = ([0, 1] as const).map((p) => unzlibSync(dotMask(64, 64, () => 0.5, p)));
    let both = 0;
    a!.forEach((byte, i) => {
      for (let bits = ~(byte | b![i]!) & 255; bits > 0; bits >>= 1) both += bits & 1;
    });
    expect(both / (64 * 64)).toBeCloseTo(0.25, 2);
  });
});

describe('what lies under a see-through part of the page', () => {
  it('is the paper where a crop goes past its picture', () => {
    const ground = new PageGround(() => () => ({ rgb: [255, 0, 0], alpha: 1 }));
    // The right two thirds of the frame are the picture, the left third is free.
    const crop = { left: -0.5, top: 0, right: 0, bottom: 0 };
    const at = { x: 0, y: 0, width: 90, height: 90, imageResourceName: 'Im1' };
    ground.add({ type: 'image', ...at, crop } as unknown as ImageItem);
    const under = (x0: number, x1: number): ReadonlyArray<number> =>
      ground.under({ outline: boxOutline({ x0, y0: 10, x1, y1: 80 }) }).rgb;
    expect(under(5, 25)).toEqual([255, 255, 255]);
    expect(under(35, 85)).toEqual([255, 0, 0]);
  });
});
