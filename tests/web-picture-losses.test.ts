// A picture that HTML or Markdown leaves out is told of. EMF and WMF pictures, which
// Markdown has no way to show, those a file only names and those that fill a shape went
// without a word.

import { readFileSync } from 'node:fs';

import { unzlibSync } from 'fflate';
import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import { buildPptx } from './fixtures/build-pptx';
import { buildTinyPng } from './fixtures/build-png';
import { buildWmf, meta, u16, u32 } from './fixtures/build-wmf';
import type { Loss } from '@/core/ir';
import { FEATURES } from '@/core/ir';
import { prepareImage } from '@/core/images';
import { readDocx } from '@/word/docx-reader';
import { Ream } from '@/core/converter/ream';
import { writeHtml } from '@/html/html-writer';
import { writeMarkdown } from '@/markdown/markdown-writer';

const A = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"';
const PIC = 'http://schemas.openxmlformats.org/drawingml/2006/picture';
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const WP = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
const PNG = buildTinyPng(2, 2, [255, 0, 0, 255]);

const drawing = (rel = 'rId20'): string =>
  `<w:r><w:drawing><wp:inline xmlns:wp="${WP}"><wp:extent cx="914400" cy="914400"/><wp:docPr id="1" name="P"/>` +
  `<a:graphic ${A}><a:graphicData uri="${PIC}"><pic:pic xmlns:pic="${PIC}"><pic:blipFill><a:blip r:embed="${rel}"/>` +
  '</pic:blipFill><pic:spPr/></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>';
const word = (body: string, bytes: Uint8Array, extension = 'png'): Uint8Array =>
  buildDocxFromBody(body, {
    images: { rId20: { contentType: `image/${extension}`, bytes, extension } },
  });

const pictures = (losses: ReadonlyArray<Loss>): Array<string> =>
  losses.flatMap(({ feature, severity, detail }) =>
    feature === FEATURES.images ? [`${severity}: ${detail}`] : [],
  );
const FORMATS = ['html', 'md'] as const;
/** What each of the two tells of the pictures of a file. */
const told = async (file: Uint8Array): Promise<Array<Array<string>>> =>
  Promise.all(
    FORMATS.map(async (to) => pictures((await Ream.parse(file).convertWithReport(to)).losses)),
  );
const both = (...details: ReadonlyArray<string>): Array<ReadonlyArray<string>> =>
  FORMATS.map(() => details);

/** One pixel, C8 64 32 and half see-through, as a TIFF 6.0 has it: §2, §18 `ExtraSamples` 2. */
function pixelTiff(): Uint8Array {
  // Tag, kind (3 is a number of two bytes, 4 of four), how many, and the number or its place.
  const entries = [
    [256, 3, 1, 1],
    [257, 3, 1, 1],
    [258, 3, 4, 134],
    [259, 3, 1, 1],
    [262, 3, 1, 2],
    [273, 4, 1, 142],
    [277, 3, 1, 4],
    [278, 3, 1, 1],
    [279, 4, 1, 4],
    [338, 3, 1, 2],
  ] as const;
  const directory = entries.flatMap(([tag, kind, count, value]) => [
    ...u16(tag, kind),
    ...u32(count),
    ...u32(value),
  ]);
  const head = [0x49, 0x49, 42, 0, ...u32(8), ...u16(entries.length)];
  return Uint8Array.from([
    ...[...head, ...directory, ...u32(0)],
    ...u16(8, 8, 8, 8),
    ...[200, 100, 50, 128],
  ]);
}

describe('a picture left out of a PDF and of SVG', () => {
  const regular = new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf'));
  const toldOf = async (bytes: Uint8Array, extension: string): Promise<Array<Array<string>>> => {
    const doc = Ream.parse(word(`<w:p>${drawing()}</w:p>`.repeat(2), bytes, extension));
    return Promise.all(
      (['pdf', 'svg'] as const).map(async (to) =>
        pictures((await doc.convertWithReport(to, { fonts: { regular } })).losses),
      ),
    );
  };
  const twice = (detail: string): Array<Array<string>> => [[detail], [detail]];

  it('is told of when its data cannot be read, once for all of them', async () => {
    const unread = 'dropped: a picture is left out whose data cannot be read';
    const cut = PNG.slice(0, 40);
    const tiff = Uint8Array.of(0x49, 0x49, 42, 0, 8, 0, 0, 0, 0, 0, 0, 0, 0, 0);
    const odd = Uint8Array.from({ length: 40 }, (_, i) => i + 1);
    for (const bytes of [cut, tiff, odd]) expect(await toldOf(bytes, 'png')).toEqual(twice(unread));
  });

  it('is told of when it is a metafile of records Ream does not play, not an empty one', async () => {
    const unread = buildWmf(meta(0x0419, u16(0, 0, 0, 0)));
    const left = 'dropped: an EMF or WMF picture is left out';
    expect(await toldOf(unread, 'wmf')).toEqual(twice(left));
    expect(await toldOf(buildWmf(), 'wmf')).toEqual([[], []]);
    expect(await toldOf(PNG, 'png')).toEqual([[], []]);
  });
});

describe('a TIFF, which few browsers show', () => {
  const doc = Ream.parse(word(`<w:p>${drawing()}</w:p>`, pixelTiff(), 'tiff'));
  const text = (bytes: Uint8Array): string => new TextDecoder().decode(bytes);

  it('goes out as a PNG, and nothing is lost', async () => {
    const regular = new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf'));
    for (const to of ['html', 'svg', 'md'] as const) {
      const { bytes, losses } = await doc.convertWithReport(to, { fonts: { regular } });
      expect(losses).toEqual([]);
      const [, data] = /data:image\/png;base64,([\w+/=]+)/u.exec(text(bytes))!;
      const {
        widthPx,
        heightPx,
        data: rgb,
        smaskData,
      } = prepareImage(Uint8Array.from(Buffer.from(data!, 'base64')));
      expect([widthPx, heightPx]).toEqual([1, 1]);
      // [200, 100, 50] and its opacity, filed line by line.
      expect([...unzlibSync(rgb)].slice(-3)).toEqual([200, 100, 50]);
      expect([...unzlibSync(smaskData!)].slice(-1)).toEqual([128]);
    }
  });

  it('keeps its name in Markdown that only names it, for its bytes are written by the caller', async () => {
    const { bytes, losses } = await doc.convertWithReport('md', { images: 'link' });
    expect(text(bytes)).toContain('(./media/image1.tif)');
    expect(pictures(losses)).toContain(
      'degraded: a TIFF picture is kept as it is, and few browsers show one',
    );
  });
});

describe('a picture left out of HTML and Markdown', () => {
  it('is told of when it is a metafile, once for all of them, where it cannot be drawn', async () => {
    const alone = `<w:p>${drawing()}</w:p>`;
    const inLine = `<w:p><w:r><w:t>words </w:t></w:r>${drawing()}</w:p>`;
    const seen = [[], ['dropped: an EMF or WMF picture is left out']];
    expect(await told(word(alone, buildWmf(), 'wmf'))).toEqual(seen);
    expect(await told(word(inLine, buildWmf(), 'wmf'))).toEqual(seen);
    expect(await told(word(alone + inLine + alone, buildWmf(), 'wmf'))).toEqual(seen);
    // One that is all records Ream does not play: a flood fill.
    const unread = buildWmf(meta(0x0419, u16(0, 0, 0, 0)));
    expect(await told(word(alone + inLine, unread, 'wmf'))).toEqual(both(seen[1]![0]!));
  });

  it('is told of when nothing can be made of its bytes, or there are none', async () => {
    const odd = Uint8Array.from({ length: 40 }, (_, i) => i + 1);
    expect(await told(word(`<w:p>${drawing()}</w:p>`, odd))).toEqual(
      both('dropped: a picture is left out that is in a format no browser shows'),
    );
    expect(await told(word(`<w:p>${drawing('rId99')}</w:p>`, PNG))).toEqual(
      both('dropped: a picture the file names and does not hold'),
    );
    const linked = drawing().replace('r:embed', 'r:link');
    expect(await told(word(`<w:p>${linked}</w:p>`, PNG))).toEqual(
      both('dropped: a picture the file links to and does not hold'),
    );
  });

  it('is told of when it fills a shape, which HTML shows', async () => {
    const shape =
      '<p:sp><p:nvSpPr><p:cNvPr id="2" name="S"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>' +
      '<a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="914400"/></a:xfrm>' +
      '<a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom>' +
      '<a:blipFill><a:blip r:embed="rId7"/><a:stretch><a:fillRect/></a:stretch></a:blipFill></p:spPr></p:sp>';
    const deck = buildPptx([shape], {
      media: { 'ppt/media/image1.png': PNG },
      slideRels: [`<Relationship Id="rId7" Type="${REL}/image" Target="../media/image1.png"/>`],
    });
    expect(await told(deck)).toEqual([[], ['dropped: a picture that fills a shape is left out']]);
  });

  it('is told of when it lies behind the pages, unless no picture is asked for', () => {
    const { doc } = readDocx(word(`<w:p>${drawing()}</w:p>`, PNG));
    const [image] = doc.body.flatMap((el) => (el.kind === 'image' ? [el.image] : []));
    const flow = {
      ...doc,
      pageBackgroundFill: { kind: 'picture' as const, imageResource: image!.resource! },
    };
    const seen = ['dropped: the picture behind the pages is left out'];
    expect(pictures(writeHtml(flow).losses)).toEqual(seen);
    expect(pictures(writeMarkdown(flow).losses)).toEqual(seen);
    expect(pictures(writeMarkdown(flow, { images: 'drop' }).losses)).toEqual([
      'dropped: pictures omitted at the caller’s request',
    ]);
  });

  it('is told of as kept where few browsers show its format', async () => {
    const tiff = Uint8Array.of(0x49, 0x49, 42, 0, 8, 0, 0, 0, 0, 0, 0, 0, 0, 0);
    const file = word(`<w:p>${drawing()}</w:p>`, tiff, 'tiff');
    expect(await told(file)).toEqual(
      both('degraded: a TIFF picture is kept as it is, and few browsers show one'),
    );
    expect(new TextDecoder().decode(await Ream.parse(file).convert('html'))).toContain(
      'src="data:image/tiff;base64,',
    );
  });

  it('is told of in SVG too, and in Markdown that only names it', async () => {
    const fonts = {
      regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
    };
    // A codestream of 64 × 128 (ISO/IEC 15444-1 §A.5.1).
    const siz = [0xff, 0x4f, 0xff, 0x51, 0, 41, 0, 0, 0, 0, 0, 64, 0, 0, 0, 128];
    const jp2 = Uint8Array.from([...siz, ...new Array<number>(40).fill(0)]);
    const kept = 'degraded: a JPEG 2000 picture is kept as it is, and few browsers show one';
    const doc = Ream.parse(word(`<w:p>${drawing()}</w:p>`.repeat(2), jp2, 'jp2'));
    expect(pictures((await doc.convertWithReport('svg', { fonts })).losses)).toEqual([kept]);
    const { losses } = await doc.convertWithReport('md', { images: 'link' });
    expect(pictures(losses)).toContain(kept);
  });

  it('is not made up where every picture is shown', async () => {
    expect(await told(word(`<w:p>${drawing()}</w:p>`, PNG))).toEqual(both());
  });
});
