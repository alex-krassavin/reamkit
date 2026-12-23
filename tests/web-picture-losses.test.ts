// A picture that HTML or Markdown leaves out is told of. EMF and WMF pictures, which
// Markdown has no way to show, those a file only names and those that fill a shape went
// without a word.

import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import { buildPptx } from './fixtures/build-pptx';
import { buildTinyPng } from './fixtures/build-png';
import { buildWmf, meta, u16 } from './fixtures/build-wmf';
import type { Loss } from '@/core/ir';
import { FEATURES } from '@/core/ir';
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

  it('is not made up where every picture is shown', async () => {
    expect(await told(word(`<w:p>${drawing()}</w:p>`, PNG))).toEqual(both());
  });
});
