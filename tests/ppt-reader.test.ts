// PPT-1 — legacy `.ppt` text extraction. A PowerPoint 97–2003 binary file is a
// CFB holding a `PowerPoint Document` stream whose records are reached through the
// Current User → UserEditAtom → PersistDirectoryAtom indirection; each slide's
// text lives in TextCharsAtom (UTF-16) / TextBytesAtom (cp1252) atoms. These build
// a fixture `.ppt` and assert the reader walks that indirection back to the slide
// text, makes one page per slide, and renders to PDF / HTML.

import { readFileSync } from 'node:fs';

import { unzlibSync } from 'fflate';
import { describe, expect, it } from 'vitest';

import { gradientWay } from './fixtures/gradient-way';
import { buildPpt } from './fixtures/build-ppt';
import { buildCfb } from './fixtures/build-cfb';
import type { PptBoxInput, PptParaProps, PptParaStyleRun, PptStyleRun } from './fixtures/build-ppt';
import type { ShapeBlock } from '@/core/document-model';
import type { FlowDoc } from '@/core/ir/flow';
import type { ShapeGradient } from '@/core/vector';
import type { PptRun } from '@/pptx/ppt/ppt-text';

import { extractPptContent, paragraphText } from '@/pptx/ppt/ppt-text';
import { pptReader, readPpt } from '@/pptx/ppt/ppt-reader';
import { buildShapePaths } from '@/core/drawingml/shape-render';
import { prepareImage } from '@/core/images';
import { encodePng } from '@/core/png-encode';
import { Ream } from '@/core/converter/ream';
import { createConverter } from '@/core/converter/facade';
import { pt } from '@/core/ir/units';
import { PdfFile } from '@/pdf-reader/document';
import { extractPageText } from '@/pdf-reader/text';

const ZERO_WIDTH_SPACE = '​';

const fonts = {
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
  bold: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Bold.ttf')),
};

// The smallest image the decoder accepts — a 1×1 transparent PNG.
const PNG_1x1 = Uint8Array.from(
  Buffer.from(
    'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==',
    'base64',
  ),
);

// The image blocks in the FlowDoc body.
function imageBlocks(doc: FlowDoc) {
  return doc.body.filter((el) => el.kind === 'image');
}

// The visible (non-empty, non-anchor) paragraph texts of the FlowDoc body.
function visibleTexts(doc: FlowDoc): Array<string> {
  return doc.body
    .filter((el) => el.kind === 'paragraph')
    .map((el) => el.paragraph.runs.map((r) => r.text).join(''))
    .filter((t) => t.length > 0 && t !== ZERO_WIDTH_SPACE);
}

// One page per slide: the page count is one plus the number of page breaks.
function pageCount(doc: FlowDoc): number {
  return (
    1 +
    doc.body.filter((el) => el.kind === 'paragraph' && el.paragraph.properties.pageBreakBefore)
      .length
  );
}

// The first body paragraph (the first slide's first line).
function firstParagraph(doc: FlowDoc) {
  const p = doc.body.find((el) => el.kind === 'paragraph');
  if (!p) throw new Error('no paragraph');
  return p.paragraph;
}

describe('ppt reader (PPT-1)', () => {
  it('reads inline slide text and makes one page per slide', () => {
    const doc = readPpt(buildPpt([{ text: 'First slide' }, { text: 'Second slide' }])).doc;
    expect(visibleTexts(doc)).toEqual(['First slide', 'Second slide']);
    expect(pageCount(doc)).toBe(2);
  });

  it('splits a slide text run into paragraphs at the CR mark', () => {
    const doc = readPpt(buildPpt([{ text: 'Title\rBullet one\rBullet two' }])).doc;
    expect(visibleTexts(doc)).toEqual(['Title', 'Bullet one', 'Bullet two']);
    expect(pageCount(doc)).toBe(1);
  });

  it('reads a TextBytesAtom (cp1252) as well as TextCharsAtom (UTF-16)', () => {
    // 0x97 is an em dash in cp1252; the high-range bytes must decode, not pass through.
    const doc = readPpt(buildPpt([{ textBytes: 'Plain text — dash' }])).doc;
    expect(visibleTexts(doc)).toEqual(['Plain text — dash']);
  });

  it('finds text nested inside a PPDrawing container (recursive descent)', () => {
    const doc = readPpt(buildPpt([{ text: 'Nested in a drawing', nested: true }])).doc;
    expect(visibleTexts(doc)).toEqual(['Nested in a drawing']);
  });

  it('falls back to the slide-list outline text when a slide stores none inline', () => {
    const doc = readPpt(buildPpt([{ outline: 'Outline only' }])).doc;
    expect(visibleTexts(doc)).toEqual(['Outline only']);
  });

  it('prefers a slide container inline text over the outline text', () => {
    const doc = readPpt(buildPpt([{ text: 'Inline wins', outline: 'Outline loses' }])).doc;
    expect(visibleTexts(doc)).toEqual(['Inline wins']);
  });

  it('emits an empty page for a slide with no text', () => {
    const doc = readPpt(buildPpt([{ text: 'Has text' }, {}])).doc;
    expect(visibleTexts(doc)).toEqual(['Has text']);
    expect(pageCount(doc)).toBe(2);
  });

  it('reads the slide size into the page size (master units → points)', () => {
    const def = readPpt(buildPpt([{ text: 'a' }])).doc;
    // Default 10in × 7.5in deck → 720 × 540 pt.
    expect(def.section!.pageSize).toEqual({ width: 720, height: 540 });
    // 16:9 on-screen deck: 13⅓in × 7.5in → 960 × 540 pt.
    const wide = readPpt(buildPpt([{ text: 'a' }], { slideSizeInches: { w: 40 / 3, h: 7.5 } })).doc;
    expect(wide.section!.pageSize).toEqual({ width: 960, height: 540 });
  });

  it('reads slides when the Current User stream is missing (scan fallback)', () => {
    const content = extractPptContent(
      buildPpt([{ text: 'Found by scan' }], { omitCurrentUser: true }),
    );
    expect(
      content.slides.flatMap((s) =>
        s.shapes.flatMap((sh) => sh.paragraphs ?? []).map(paragraphText),
      ),
    ).toContain('Found by scan');
  });

  it('reports an encrypted deck as a dropped loss and reads no text', () => {
    const { doc, losses } = readPpt(buildPpt([{ text: 'secret' }], { encrypted: true }));
    expect(visibleTexts(doc)).toEqual([]);
    expect(losses.some((l) => l.severity === 'dropped')).toBe(true);
  });

  it('records the text-only loss for a normal deck', () => {
    const { losses } = readPpt(buildPpt([{ text: 'hi' }]));
    expect(losses.some((l) => l.severity === 'degraded' && /legacy \.ppt/.test(l.detail))).toBe(
      true,
    );
  });

  it('sniffs a .ppt and is detected by the converter', () => {
    const ppt = buildPpt([{ text: 'hi' }]);
    expect(pptReader.sniff(ppt)).toBe(true);
    expect(createConverter().detect(ppt)?.id).toBe('ppt');
    expect(Ream.parse(ppt).format).toBe('ppt');
  });

  it('does not sniff a non-PowerPoint compound file', () => {
    const docLike = buildCfb([{ name: 'WordDocument', data: new Uint8Array(2000) }]);
    expect(pptReader.sniff(docLike)).toBe(false);
  });

  it('converts a .ppt to PDF through the public API', async () => {
    const pdf = await Ream.parse(buildPpt([{ text: 'Slide text' }, { text: 'More' }])).convert(
      'pdf',
      { fonts },
    );
    expect(new TextDecoder().decode(pdf.subarray(0, 5))).toBe('%PDF-');
  });

  it('converts a .ppt to HTML carrying the slide text', async () => {
    const html = await Ream.parse(buildPpt([{ text: 'Hello deck' }])).convert('html');
    expect(new TextDecoder().decode(html)).toContain('Hello deck');
  });
});

describe('ppt reader formatting (PPT-2)', () => {
  it('reads bold / italic / underline from the StyleTextPropAtom', () => {
    const doc = readPpt(
      buildPpt([
        { text: 'Styled', charRuns: [{ length: 6, bold: true, italic: true, underline: true }] },
      ]),
    ).doc;
    const run = firstParagraph(doc).runs[0]!;
    expect(run.text).toBe('Styled');
    expect(run.properties.bold).toBe(true);
    expect(run.properties.italic).toBe(true);
    expect(run.properties.underline).toBe('single');
  });

  it('reads the font size (points) of a run', () => {
    const doc = readPpt(buildPpt([{ text: 'Big', charRuns: [{ length: 3, sizePt: 40 }] }])).doc;
    expect(firstParagraph(doc).runs[0]!.properties.fontSizePt).toBe(40);
  });

  it('reads an explicit RGB run colour (ColorIndexStruct index 0xFE)', () => {
    const doc = readPpt(
      buildPpt([{ text: 'Red', charRuns: [{ length: 3, colorHex: 'FF0000' }] }]),
    ).doc;
    expect(firstParagraph(doc).runs[0]!.properties.colorHex).toBe('FF0000');
  });

  it('splits a line into runs at character-run boundaries', () => {
    const doc = readPpt(
      buildPpt([{ text: 'AB', charRuns: [{ length: 1, bold: true }, { length: 1 }] }]),
    ).doc;
    const runs = firstParagraph(doc).runs;
    expect(runs.map((r) => r.text)).toEqual(['A', 'B']);
    expect(runs[0]!.properties.bold).toBe(true);
    expect(runs[1]!.properties.bold).toBeFalsy();
  });

  it('reads paragraph alignment from the paragraph run', () => {
    const doc = readPpt(buildPpt([{ text: 'Centered', paraRuns: [{ length: 8, align: 1 }] }])).doc;
    expect(firstParagraph(doc).properties.alignment).toBe('center');
  });

  it('indents a paragraph by its outline level', () => {
    const doc = readPpt(buildPpt([{ text: 'Indented', paraRuns: [{ length: 8, level: 2 }] }])).doc;
    expect(firstParagraph(doc).properties.indentLeft).toBe(36); // 2 × 18pt
  });

  it('keeps per-paragraph formatting across a CR-split run', () => {
    // "Title\rBody": a centered title then a left body, bold title run.
    const doc = readPpt(
      buildPpt([
        {
          text: 'Title\rBody',
          charRuns: [{ length: 6, bold: true }, { length: 4 }],
          paraRuns: [{ length: 6, align: 1 }, { length: 4 }],
        },
      ]),
    ).doc;
    const paras = doc.body.filter((el) => el.kind === 'paragraph');
    expect(paras[0]!.paragraph.runs.map((r) => r.text).join('')).toBe('Title');
    expect(paras[0]!.paragraph.properties.alignment).toBe('center');
    expect(paras[0]!.paragraph.runs[0]!.properties.bold).toBe(true);
    expect(paras[1]!.paragraph.runs.map((r) => r.text).join('')).toBe('Body');
    expect(paras[1]!.paragraph.runs[0]!.properties.bold).toBeFalsy();
  });

  it('spreads ONE paragraph run over every paragraph its characters cover', () => {
    // §2.9.20 — a paragraph run's count is CHARACTERS, not paragraphs, and a
    // placeholder's whole outline is routinely one run. Taken as one run per
    // paragraph, everything after the first fell through to the master's style:
    // 41246-1.ppt's body came out flush right because its master says so and
    // the slide's own "left" only ever reached its opening bullet.
    const doc = readPpt(
      buildPpt([{ text: 'One\rTwo\rThree', paraRuns: [{ length: 13, align: 1 }] }]),
    ).doc;
    const paras = doc.body.filter((el) => el.kind === 'paragraph');
    expect(paras.map((p) => p.paragraph.runs.map((r) => r.text).join(''))).toEqual([
      'One',
      'Two',
      'Three',
    ]);
    expect(paras.map((p) => p.paragraph.properties.alignment)).toEqual([
      'center',
      'center',
      'center',
    ]);
  });

  it('hangs a bullet on the margins the paragraph states', () => {
    // §2.9.20 leftMargin / indent, in master units — eight to the point. The
    // body sits at 34pt and the first line starts at 8.5pt, so the bullet hangs
    // 25.5pt out and a TAB carries the words back to the body.
    const doc = readPpt(
      buildPpt([
        {
          text: 'Hanging',
          paraRuns: [
            { length: 7, leftMargin: 272, indent: 68, hasBullet: true, bulletChar: 0x2022 },
          ],
        },
      ]),
    ).doc;
    const para = firstParagraph(doc);
    expect(para.properties.indentLeft).toBe(34);
    expect(para.properties.indentFirstLine).toBe(-25.5);
    expect(para.runs[0]!.text).toBe('•\t');
  });

  it('spaces the paragraphs a master states a distance between', () => {
    // §2.9.32 ParaSpacing reads two ways by its SIGN. Negative is a distance in
    // master units — 41246-1.ppt's five body levels state -114 … -23, which
    // LibreOffice writes back as 14.26 … 2.87 pt. Positive is a percentage of
    // the line's height, which lineSpacing states directly.
    const doc = readPpt(
      buildPpt([
        {
          text: 'Spaced',
          paraRuns: [{ length: 6, spaceBefore: -46, spaceAfter: -114, lineSpacing: 95 }],
        },
      ]),
    ).doc;
    const props = firstParagraph(doc).properties;
    expect(props.spacingBefore).toBe(5.75);
    expect(props.spacingAfter).toBe(14.25);
    // 95 % of a line, in the 12pt-to-the-line the `auto` rule counts in.
    expect(props.spacingLineRule).toBe('auto');
    expect(props.spacingLine).toBeCloseTo(11.4, 6);
  });

  it('leaves a spacing stated as a PERCENTAGE of the line alone', () => {
    // A positive spaceBefore is a share of a line whose height is not settled
    // until the line is set; guessed at, it would move every deck that states
    // one. Read as nothing, the paragraph keeps whatever it would inherit.
    const doc = readPpt(
      buildPpt([{ text: 'Pct', paraRuns: [{ length: 3, spaceBefore: 20, spaceAfter: 50 }] }]),
    ).doc;
    const props = firstParagraph(doc).properties;
    // Nothing is stated, so the paragraph sits at the model's own default.
    expect(props.spacingBefore).toBe(0);
    expect(props.spacingAfter).toBe(0);
  });
});

describe('ppt reader images (PPT-3)', () => {
  it('reads an embedded picture referenced by a slide shape', () => {
    const doc = readPpt(buildPpt([{ imageRef: 1 }], { images: [PNG_1x1] })).doc;
    const imgs = imageBlocks(doc);
    expect(imgs).toHaveLength(1);
    expect(imgs[0]!.image.resource).toBeDefined();
    expect(imgs[0]!.image.width).toBeGreaterThan(0);
    expect(imgs[0]!.image.height).toBeGreaterThan(0);
    // The bytes round-trip through the ResourceStore.
    const stored = doc.resources.get(imgs[0]!.image.resource!);
    expect(stored && stored[0]).toBe(0x89); // PNG signature
  });

  it('shows only the part of a picture the shape crops to', () => {
    // §2.3.23 cropFrom* — 16.16 fractions of the SOURCE cut off each edge.
    // 23884's globe is a ninth of its own file's width and a seventh of its
    // height, the rest white ground; drawn whole it was a white square with a
    // speck in the middle of it.
    const doc = readPpt(
      buildPpt(
        [
          {
            boxes: [
              {
                anchor: { x: 10, y: 10, w: 100, h: 80 },
                imageRef: 1,
                crop: { left: 0.25, top: 0.125, right: 0.5, bottom: 0.0625 },
              },
            ],
          },
        ],
        { images: [PNG_1x1] },
      ),
    ).doc;
    expect(imageBlocks(doc)[0]!.image.crop).toEqual({
      left: 0.25,
      top: 0.125,
      right: 0.5,
      bottom: 0.0625,
    });
  });

  it('leaves a crop that states nothing, or keeps nothing, off the picture', () => {
    const box = (crop?: { left?: number; right?: number }): Uint8Array =>
      buildPpt(
        [
          {
            boxes: [
              { anchor: { x: 10, y: 10, w: 100, h: 80 }, imageRef: 1, ...(crop ? { crop } : {}) },
            ],
          },
        ],
        { images: [PNG_1x1] },
      );
    const none = readPpt(box()).doc;
    expect(imageBlocks(none)[0]!.image.crop).toBeUndefined();
    // Left and right together take the whole width: there is no picture left to
    // fit, and the fitting would divide by nothing.
    const all = readPpt(box({ left: 0.5, right: 0.5 })).doc;
    expect(imageBlocks(all)[0]!.image.crop).toBeUndefined();
  });

  it('draws a picture without the colour it names as transparent', () => {
    // §2.3.23 pictureTransparent — clip art of this age states its ground as a
    // colour rather than carrying an alpha channel. 23884's satellite sits on a
    // red field and its globe on a white one.
    const RED_1x1 = encodePng(1, 1, 'rgb', Uint8Array.of(0xff, 0x00, 0x00));
    const deck = (transparentHex?: string): Uint8Array =>
      buildPpt(
        [
          {
            boxes: [
              {
                anchor: { x: 10, y: 10, w: 100, h: 80 },
                imageRef: 1,
                ...(transparentHex !== undefined ? { transparentHex } : {}),
              },
            ],
          },
        ],
        { images: [RED_1x1] },
      );
    const plain = readPpt(deck()).doc;
    const keyed = readPpt(deck('FF0000')).doc;
    const bytesOf = (d: typeof plain): Uint8Array =>
      d.resources.get(imageBlocks(d)[0]!.image.resource!)!;
    // The knocked-out copy is its own resource, and its one pixel is clear.
    expect(bytesOf(keyed)).not.toEqual(bytesOf(plain));
    const out = prepareImage(bytesOf(keyed));
    expect(out.smaskData).toBeDefined();
    expect([...unzlibSync(out.smaskData!)]).toEqual([0]);
    // A picture that names no transparent colour is stored as it arrived.
    expect(bytesOf(plain)).toEqual(RED_1x1);
  });

  it('emits a slide image after the slide text', () => {
    const doc = readPpt(buildPpt([{ text: 'Caption', imageRef: 1 }], { images: [PNG_1x1] })).doc;
    const kinds = doc.body.map((el) => el.kind);
    expect(kinds).toEqual(['paragraph', 'image']);
  });

  it('places each slide image on its own page', () => {
    const doc = readPpt(
      buildPpt([{ imageRef: 1 }, { imageRef: 2 }], { images: [PNG_1x1, PNG_1x1] }),
    ).doc;
    expect(imageBlocks(doc)).toHaveLength(2);
    expect(pageCount(doc)).toBe(2);
  });

  it('skips a picture whose bytes are not a decodable image', () => {
    const doc = readPpt(
      buildPpt([{ imageRef: 1 }], { images: [Uint8Array.of(1, 2, 3, 4, 5, 6, 7, 8)] }),
    ).doc;
    expect(imageBlocks(doc)).toHaveLength(0);
  });

  it('converts a .ppt with an image to PDF', async () => {
    const pdf = await Ream.parse(
      buildPpt([{ text: 'Pic', imageRef: 1 }], { images: [PNG_1x1] }),
    ).convert('pdf', { fonts });
    expect(new TextDecoder().decode(pdf.subarray(0, 5))).toBe('%PDF-');
  });
});

describe('ppt reader placement (PPT-4)', () => {
  it('positions an anchored text box as a floating shape at its rectangle', () => {
    const doc = readPpt(
      buildPpt([{ boxes: [{ anchor: { x: 100, y: 50, w: 200, h: 80 }, text: 'Positioned' }] }]),
    ).doc;
    const shapes = doc.body.filter((el) => el.kind === 'shape');
    expect(shapes).toHaveLength(1);
    const shape = shapes[0]!.shape;
    expect(shape.float?.posH?.offsetPt).toBe(100);
    expect(shape.float?.posV?.offsetPt).toBe(50);
    expect(shape.width).toBe(200);
    expect(shape.height).toBe(80);
    const text = (shape.text?.content ?? [])
      .filter((el) => el.kind === 'paragraph')
      .map((el) => el.paragraph.runs.map((r) => r.text).join(''))
      .join('');
    expect(text).toBe('Positioned');
  });

  it('positions an anchored picture as a floating image at its rectangle', () => {
    const doc = readPpt(
      buildPpt([{ boxes: [{ anchor: { x: 10, y: 20, w: 300, h: 200 }, imageRef: 1 }] }], {
        images: [PNG_1x1],
      }),
    ).doc;
    const imgs = imageBlocks(doc);
    expect(imgs).toHaveLength(1);
    const image = imgs[0]!.image;
    expect(image.float?.posH?.offsetPt).toBe(10);
    expect(image.float?.posV?.offsetPt).toBe(20);
    expect(image.width).toBe(300);
    expect(image.height).toBe(200);
  });

  it('leaves an un-anchored shape in reading-order flow (no float)', () => {
    const doc = readPpt(buildPpt([{ boxes: [{ text: 'No anchor' }] }])).doc;
    expect(doc.body.filter((el) => el.kind === 'shape')).toHaveLength(0);
    expect(visibleTexts(doc)).toContain('No anchor');
  });

  it('gives each floating-only slide its own page', () => {
    const doc = readPpt(
      buildPpt([
        { boxes: [{ anchor: { x: 0, y: 0, w: 100, h: 50 }, text: 'A' }] },
        { boxes: [{ anchor: { x: 0, y: 0, w: 100, h: 50 }, text: 'B' }] },
      ]),
    ).doc;
    expect(doc.body.filter((el) => el.kind === 'shape')).toHaveLength(2);
    expect(pageCount(doc)).toBe(2);
  });

  it('converts a .ppt with positioned shapes to PDF', async () => {
    const pdf = await Ream.parse(
      buildPpt([{ boxes: [{ anchor: { x: 50, y: 50, w: 200, h: 100 }, text: 'Slide' }] }]),
    ).convert('pdf', { fonts });
    expect(new TextDecoder().decode(pdf.subarray(0, 5))).toBe('%PDF-');
  });
});

describe('ppt reader autoshapes (PPT-5)', () => {
  it('reads a filled autoshape as a positioned vector shape', () => {
    const doc = readPpt(
      buildPpt([
        {
          boxes: [
            { anchor: { x: 10, y: 10, w: 100, h: 50 }, shapeType: 1, fillColorHex: 'FF8800' },
          ],
        },
      ]),
    ).doc;
    const shapes = doc.body.filter((el) => el.kind === 'shape');
    expect(shapes).toHaveLength(1);
    const shape = shapes[0]!.shape;
    expect(shape.geometry.preset).toBe('rect');
    expect(shape.fill).toEqual({ kind: 'solid', colorHex: 'FF8800' });
    expect(shape.float?.posH?.offsetPt).toBe(10);
    expect(shape.width).toBe(100);
  });

  it('reads the line colour of an autoshape', () => {
    const doc = readPpt(
      buildPpt([
        { boxes: [{ anchor: { x: 0, y: 0, w: 100, h: 2 }, shapeType: 1, lineColorHex: '0000FF' }] },
      ]),
    ).doc;
    const shape = doc.body.find((el) => el.kind === 'shape')!.shape;
    expect(shape.line?.colorHex).toBe('0000FF');
  });

  it('maps the MSOSPT shape type to a preset geometry', () => {
    const doc = readPpt(
      buildPpt([
        { boxes: [{ anchor: { x: 0, y: 0, w: 80, h: 80 }, shapeType: 3, fillColorHex: '00FF00' }] },
      ]),
    ).doc;
    expect(doc.body.find((el) => el.kind === 'shape')!.shape.geometry.preset).toBe('ellipse');
  });

  it('draws an autoshape that states no property at all in the colours of the format', () => {
    const doc = readPpt(
      buildPpt([{ boxes: [{ anchor: { x: 0, y: 0, w: 100, h: 50 }, shapeType: 1 }] }]),
    ).doc;
    const shape = doc.body.find((el) => el.kind === 'shape')?.shape;
    expect(shape?.fill).toEqual({ kind: 'solid', colorHex: 'FFFFFF' });
    expect(shape?.line?.colorHex).toBe('000000');
  });

  it('converts a .ppt with an autoshape to PDF', async () => {
    const pdf = await Ream.parse(
      buildPpt([
        {
          boxes: [
            {
              anchor: { x: 50, y: 50, w: 200, h: 100 },
              shapeType: 2,
              fillColorHex: '3366CC',
              lineColorHex: '000000',
            },
          ],
        },
      ]),
    ).convert('pdf', { fonts });
    expect(new TextDecoder().decode(pdf.subarray(0, 5))).toBe('%PDF-');
  });
});

describe('ppt reader scheme colours (PPT-6)', () => {
  // Distinct values per slot so a wrong index is detectable; slot 4 = fills.
  const SCHEME = ['000000', '111111', '222222', '808080', '336699', '444444', '555555', '666666'];

  it('resolves a shape fill from the slide colour scheme', () => {
    const doc = readPpt(
      buildPpt([
        {
          colorScheme: SCHEME,
          boxes: [{ anchor: { x: 10, y: 10, w: 100, h: 50 }, shapeType: 1, fillSchemeIndex: 4 }],
        },
      ]),
    ).doc;
    const shape = doc.body.find((el) => el.kind === 'shape')!.shape;
    expect(shape.fill).toEqual({ kind: 'solid', colorHex: '336699' });
  });

  it('resolves a shape line colour from the scheme (slot 1)', () => {
    const doc = readPpt(
      buildPpt([
        {
          colorScheme: SCHEME,
          boxes: [{ anchor: { x: 0, y: 0, w: 100, h: 2 }, shapeType: 1, lineSchemeIndex: 1 }],
        },
      ]),
    ).doc;
    expect(doc.body.find((el) => el.kind === 'shape')!.shape.line?.colorHex).toBe('111111');
  });

  it('follows the master colour scheme when fMasterScheme is set', () => {
    // The master's slot 4 differs from the slide's own — the master must win.
    const master = ['000000', '111111', '222222', '808080', 'aa1122', '444444', '555555', '666666'];
    const doc = readPpt(
      buildPpt(
        [
          {
            colorScheme: SCHEME, // a decoy own scheme
            followMasterScheme: true,
            boxes: [{ anchor: { x: 5, y: 5, w: 90, h: 40 }, shapeType: 1, fillSchemeIndex: 4 }],
          },
        ],
        { masters: [{ colorScheme: master }] },
      ),
    ).doc;
    expect(doc.body.find((el) => el.kind === 'shape')!.shape.fill).toEqual({
      kind: 'solid',
      colorHex: 'AA1122',
    });
  });

  it('drops a scheme colour when no scheme is present (no wrong colour)', () => {
    const doc = readPpt(
      buildPpt([
        { boxes: [{ anchor: { x: 0, y: 0, w: 100, h: 50 }, shapeType: 1, fillSchemeIndex: 4 }] },
      ]),
    ).doc;
    // Its outline, of which it says nothing, is the format's black one.
    expect(doc.body.find((el) => el.kind === 'shape')?.shape.fill).toEqual({ kind: 'none' });
    expect(doc.body.find((el) => el.kind === 'shape')?.shape.line?.colorHex).toBe('000000');
  });

  it('converts a .ppt with a scheme-coloured shape to PDF', async () => {
    const pdf = await Ream.parse(
      buildPpt([
        {
          colorScheme: SCHEME,
          boxes: [
            {
              anchor: { x: 50, y: 50, w: 200, h: 100 },
              shapeType: 2,
              fillSchemeIndex: 4,
              lineSchemeIndex: 1,
            },
          ],
        },
      ]),
    ).convert('pdf', { fonts });
    expect(new TextDecoder().decode(pdf.subarray(0, 5))).toBe('%PDF-');
  });
});

describe('ppt reader custom geometry (PPT-7)', () => {
  // The segment opcodes (top 3 bits = MSOPATHTYPE): moveTo 0x4000, lineTo 0x0001,
  // curveTo 0x2001, close 0x6001.
  const MOVE = 0x4000;
  const LINE = 0x0001;
  const CURVE = 0x2001;
  const CLOSE = 0x6001;

  it('reads a freeform triangle as exact custom geometry', () => {
    const doc = readPpt(
      buildPpt([
        {
          boxes: [
            {
              anchor: { x: 10, y: 10, w: 200, h: 100 },
              shapeType: 0,
              lineColorHex: '0000FF',
              freeform: {
                geoRight: 200,
                geoBottom: 100,
                vertices: [
                  [0, 0],
                  [200, 0],
                  [100, 100],
                ],
                segments: [MOVE, LINE, LINE, CLOSE],
              },
            },
          ],
        },
      ]),
    ).doc;
    const shape = doc.body.find((el) => el.kind === 'shape')!.shape;
    expect(shape.geometry.kind).toBe('custom');
    expect(shape.geometry.custom).toEqual({
      pathWidth: 200,
      pathHeight: 100,
      commands: [
        { cmd: 'move', x: 0, y: 0 },
        { cmd: 'line', x: 200, y: 0 },
        { cmd: 'line', x: 100, y: 100 },
        { cmd: 'close' },
      ],
      evenOdd: true,
    });
  });

  it('reads a curveTo segment as a cubic bezier (three points)', () => {
    const doc = readPpt(
      buildPpt([
        {
          boxes: [
            {
              anchor: { x: 0, y: 0, w: 100, h: 50 },
              shapeType: 0,
              lineColorHex: '000000',
              freeform: {
                geoRight: 100,
                geoBottom: 50,
                vertices: [
                  [0, 0],
                  [10, 50],
                  [90, 50],
                  [100, 0],
                ],
                segments: [MOVE, CURVE],
              },
            },
          ],
        },
      ]),
    ).doc;
    const shape = doc.body.find((el) => el.kind === 'shape')!.shape;
    expect(shape.geometry.custom?.commands).toEqual([
      { cmd: 'move', x: 0, y: 0 },
      { cmd: 'cubic', x1: 10, y1: 50, x2: 90, y2: 50, x: 100, y: 0 },
    ]);
  });

  it('skips a render-hint escape without consuming a vertex', () => {
    // 0xAC00 is an escape (top bits 101) with sub-code 0x0C (auto-line) — a hint
    // that pulls no point; the second lineTo must still land on the third vertex.
    const doc = readPpt(
      buildPpt([
        {
          boxes: [
            {
              anchor: { x: 0, y: 0, w: 100, h: 100 },
              shapeType: 0,
              lineColorHex: '000000',
              freeform: {
                geoRight: 100,
                geoBottom: 100,
                vertices: [
                  [0, 0],
                  [100, 0],
                  [100, 100],
                ],
                segments: [MOVE, LINE, 0xac00, LINE, CLOSE],
              },
            },
          ],
        },
      ]),
    ).doc;
    const shape = doc.body.find((el) => el.kind === 'shape')!.shape;
    expect(shape.geometry.custom?.commands).toEqual([
      { cmd: 'move', x: 0, y: 0 },
      { cmd: 'line', x: 100, y: 0 },
      { cmd: 'line', x: 100, y: 100 },
      { cmd: 'close' },
    ]);
  });

  it('falls back to preset geometry on an unmodelled arc escape (never wrong)', () => {
    // 0xA300 is an escape with sub-code 0x03 (arc-to) — it would consume points for
    // a curve we do not synthesize, so the whole custom path bails to the preset.
    const doc = readPpt(
      buildPpt([
        {
          boxes: [
            {
              anchor: { x: 0, y: 0, w: 100, h: 100 },
              shapeType: 1,
              fillColorHex: 'FF0000',
              freeform: {
                geoRight: 100,
                geoBottom: 100,
                vertices: [
                  [0, 0],
                  [100, 0],
                ],
                segments: [MOVE, 0xa300],
              },
            },
          ],
        },
      ]),
    ).doc;
    const shape = doc.body.find((el) => el.kind === 'shape')!.shape;
    expect(shape.geometry.kind).toBe('preset');
    expect(shape.geometry.preset).toBe('rect');
  });

  it('converts a .ppt freeform to PDF', async () => {
    const pdf = await Ream.parse(
      buildPpt([
        {
          boxes: [
            {
              anchor: { x: 50, y: 50, w: 200, h: 120 },
              shapeType: 0,
              fillColorHex: '3366CC',
              freeform: {
                geoRight: 200,
                geoBottom: 120,
                vertices: [
                  [0, 0],
                  [200, 60],
                  [0, 120],
                ],
                segments: [MOVE, LINE, LINE, CLOSE],
              },
            },
          ],
        },
      ]),
    ).convert('pdf', { fonts });
    expect(new TextDecoder().decode(pdf.subarray(0, 5))).toBe('%PDF-');
  });
});

describe('ppt reader system colours (PPT-8)', () => {
  it('resolves a shape fill from a Windows system colour (windowText → black)', () => {
    const doc = readPpt(
      buildPpt([
        { boxes: [{ anchor: { x: 0, y: 0, w: 80, h: 40 }, shapeType: 1, fillSysColor: 8 }] },
      ]),
    ).doc;
    expect(doc.body.find((el) => el.kind === 'shape')!.shape.fill).toEqual({
      kind: 'solid',
      colorHex: '000000',
    });
  });

  it('skips a procedural system colour (0xF0–0xF7) rather than guess', () => {
    const doc = readPpt(
      buildPpt([
        { boxes: [{ anchor: { x: 0, y: 0, w: 80, h: 40 }, shapeType: 1, fillSysColor: 0xf0 }] },
      ]),
    ).doc;
    // No resolvable colour ⇒ no fill, and the outline it says nothing of.
    expect(doc.body.find((el) => el.kind === 'shape')?.shape.fill).toEqual({ kind: 'none' });
    expect(doc.body.find((el) => el.kind === 'shape')?.shape.line?.colorHex).toBe('000000');
  });
});

describe('ppt outline text (PPT-10)', () => {
  // PowerPoint stores a slide's TITLE AND BODY in the document's slide list, not
  // in the shape that draws it: the placeholder holds an OutlineTextRefAtom
  // naming which of the slide's texts is its own. Read without following it, a
  // whole deck came out as one un-anchored blob at the top-left corner.
  const deck = (): Uint8Array =>
    buildPpt([
      {
        outlineTexts: [
          { textType: 0, text: 'The title' },
          { textType: 1, text: 'The body' },
        ],
        boxes: [
          { anchor: { x: 60, y: 40, w: 500, h: 80 }, outlineRef: 0 },
          { anchor: { x: 60, y: 160, w: 500, h: 300 }, outlineRef: 1 },
        ],
      },
    ]);

  it('puts each outline text in the shape that references it', () => {
    const slide = extractPptContent(deck()).slides[0]!;
    expect(slide.shapes.map((s) => s.paragraphs?.map(paragraphText).join(''))).toEqual([
      'The title',
      'The body',
    ]);
    // …with the shape's own rectangle, instead of falling back to the flow.
    expect(slide.shapes.map((s) => s.rectPt?.y)).toEqual([40, 160]);
  });

  it('counts a text that is empty, and so has a header alone', () => {
    // 2cade576's first slide has an empty title: its list of five lines stood
    // where the title should, and the shape that asked for it had no words.
    const [slide] = extractPptContent(
      buildPpt([
        {
          outlineTexts: [{ textType: 0 }, { textType: 1, text: 'The body' }],
          boxes: [
            { anchor: { x: 60, y: 40, w: 500, h: 80 }, outlineRef: 0 },
            { anchor: { x: 60, y: 160, w: 500, h: 300 }, outlineRef: 1 },
          ],
        },
      ]),
    ).slides;
    const [body, ...others] = slide!.shapes.filter((s) => s.paragraphs?.some(paragraphText));
    expect(body?.paragraphs?.map(paragraphText)).toEqual(['The body']);
    expect(body?.rectPt?.y).toBe(160);
    expect(others).toEqual([]);
  });

  it('renders both as positioned shapes on one page', () => {
    const doc = readPpt(deck()).doc;
    const boxes = doc.body.filter((el) => el.kind === 'shape');
    expect(boxes).toHaveLength(2);
    expect(boxes.map((b) => b.shape.float?.posV?.offsetPt)).toEqual([pt(40), pt(160)]);
  });
});

describe('ppt master text styles (PPT-11)', () => {
  // A `.ppt` title is 44pt because the MASTER says so — the slide's own
  // StyleTextPropAtom usually states no size at all. §2.9.42 TextMasterStyleAtom
  // holds one style per indent level, per text type.
  const deck = (): Uint8Array =>
    buildPpt(
      [
        {
          masterIndex: 0,
          outlineTexts: [
            { textType: 0, text: 'Title' },
            { textType: 1, text: 'First\rSecond' },
          ],
          boxes: [
            { anchor: { x: 10, y: 10, w: 400, h: 60 }, outlineRef: 0 },
            { anchor: { x: 10, y: 90, w: 400, h: 200 }, outlineRef: 1 },
          ],
        },
      ],
      {
        masters: [
          {
            colorScheme: [
              'FFFFFF',
              '000000',
              '808080',
              '000000',
              'FF0000',
              '00FF00',
              '0000FF',
              'FFFF00',
            ],
            textStyles: [
              { textType: 0, sizesPt: [44] },
              { textType: 1, sizesPt: [32, 28] },
            ],
          },
        ],
      },
    );

  it('gives a run the size its level inherits from the master', () => {
    const slide = extractPptContent(deck()).slides[0]!;
    const sizes = slide.shapes.map((s) => s.paragraphs?.map((p) => p.runs[0]?.sizePt));
    expect(sizes).toEqual([[44], [32, 32]]);
  });

  // §2.9.14 — a style's mask says which of its bits are stated, off as well as
  // on. 23884's titles say nothing of their weight and are bold by their master.
  const weighed = (
    texts: ReadonlyArray<{ textType: number; text: string; charRuns?: ReadonlyArray<PptStyleRun> }>,
    textStyles: ReadonlyArray<{
      textType: number;
      sizesPt: ReadonlyArray<number>;
      styleBits: ReadonlyArray<{ mask: number; on: number } | undefined>;
    }>,
  ): Array<Array<[string, boolean, boolean, boolean]>> =>
    extractPptContent(
      buildPpt(
        texts.map((t) => ({ masterIndex: 0, ...t })),
        { masters: [{ colorScheme: Array<string>(8).fill('000000'), textStyles }] },
      ),
    ).slides.map((s) =>
      s.shapes[0]!.paragraphs!.flatMap((p) =>
        p.runs.map((r): [string, boolean, boolean, boolean] => [
          r.text,
          r.bold === true,
          r.italic === true,
          r.underline === true,
        ]),
      ),
    );

  it('gives a run the weight, slant and underline its master states', () => {
    expect(
      weighed(
        [
          { textType: 0, text: 'Title' },
          { textType: 1, text: 'Body' },
        ],
        [
          { textType: 0, sizesPt: [44], styleBits: [{ mask: 1, on: 1 }] },
          { textType: 1, sizesPt: [32], styleBits: [{ mask: 7, on: 6 }] },
        ],
      ),
    ).toEqual([[['Title', true, false, false]], [['Body', false, true, true]]]);
  });

  it('…and keeps plain the run that states them off', () => {
    const [title] = weighed(
      [
        {
          textType: 0,
          text: 'On off',
          charRuns: [{ length: 3 }, { length: 3, bold: false, italic: false, underline: false }],
        },
      ],
      [{ textType: 0, sizesPt: [44], styleBits: [{ mask: 7, on: 7 }] }],
    );
    expect(title).toEqual([
      ['On ', true, true, true],
      ['off', false, false, false],
    ]);
  });

  it('…and a centred title plain where its own style says so', () => {
    // 23884's master: the title bold, the centred title stated not to be.
    const styles = (on: number) => [
      { textType: 0, sizesPt: [44], styleBits: [{ mask: 1, on: 1 }] },
      { textType: 6, sizesPt: [44], styleBits: [{ mask: 1, on }] },
    ];
    expect(weighed([{ textType: 6, text: 'A' }], styles(0))).toEqual([
      [['A', false, false, false]],
    ]);
    expect(weighed([{ textType: 6, text: 'A' }], styles(1))).toEqual([[['A', true, false, false]]]);
  });

  it('takes the centre-title variant from the plain title style it varies', () => {
    // A master that states only the alignment of `centerTitle` still lends the
    // title's size: the styles merge property by property, not whole.
    const slide = extractPptContent(
      buildPpt(
        [
          {
            masterIndex: 0,
            outlineTexts: [{ textType: 6, text: 'Centred' }], // centreTitle
            boxes: [{ anchor: { x: 10, y: 10, w: 400, h: 60 }, outlineRef: 0 }],
          },
        ],
        {
          masters: [
            {
              colorScheme: [
                'FFFFFF',
                '000000',
                '808080',
                '000000',
                'FF0000',
                '00FF00',
                '0000FF',
                'FFFF00',
              ],
              textStyles: [{ textType: 0, sizesPt: [44] }],
            },
          ],
        },
      ),
    ).slides[0]!;
    expect(slide.shapes[0]?.paragraphs?.[0]?.runs[0]?.sizePt).toBe(44);
  });

  it('styles a plain text box from the DECK, not from the outline', () => {
    // §2.13.33 skips 3: the enum runs 0 title, 1 body, 2 notes, then 4 other,
    // 5 centreBody, … 8 quarterBody. "Other" is what a text box drawn on a
    // slide takes, and §2.9.3 keeps its style in the document's own text info,
    // not in any master. 38256.ppt's four captions are all of that kind; read
    // as a body variant they were set in the outline's 32pt instead of the 24
    // they were typed at.
    const bytes = buildPpt(
      [
        {
          masterIndex: 0,
          text: 'Caption',
          boxes: [{ anchor: { x: 10, y: 10, w: 300, h: 40 } }],
        },
      ],
      {
        deckTextStyles: [{ textType: 4, sizesPt: [24] }],
        masters: [
          {
            colorScheme: ['FFFFFF', '000000', '808080', '000000', 'F00', '0F0', '00F', 'FF0'],
            textStyles: [{ textType: 1, sizesPt: [32] }],
          },
        ],
      },
    );
    const para = extractPptContent(bytes).slides[0]?.shapes[0]?.paragraphs?.[0];
    expect(para?.runs[0]?.sizePt).toBe(24);
  });

  it("leaves a master's own 'other' style to the master's text", () => {
    // PowerPoint gives a slide's text box the deck's default style and none of
    // its master's "other" style (a .pptx's p:otherStyle), even for what the
    // default leaves unstated (probe rd4). The master's own text box keeps it.
    const bytes = buildPpt(
      [
        {
          masterIndex: 0,
          followMasterObjects: true,
          boxes: [{ anchor: { x: 10, y: 100, w: 300, h: 40 }, text: 'Caption' }],
        },
      ],
      {
        deckTextStyles: [{ textType: 4, sizesPt: [24] }],
        masters: [
          {
            colorScheme: ['FFFFFF', '000000', '808080', '000000', 'F00', '0F0', '00F', 'FF0'],
            boxes: [{ anchor: { x: 10, y: 10, w: 300, h: 40 }, text: 'Master' }],
            textStyles: [{ textType: 4, sizesPt: [40], textDirections: [1] }],
          },
        ],
      },
    );
    const shapes = extractPptContent(bytes).slides[0]?.shapes ?? [];
    const read = shapes.map((s) => {
      const p = s.paragraphs?.[0];
      return { text: p ? paragraphText(p) : '', sizePt: p?.runs[0]?.sizePt, rtl: p?.rtl };
    });
    expect(read).toEqual([
      { text: 'Master', sizePt: 40, rtl: true },
      { text: 'Caption', sizePt: 24, rtl: undefined },
    ]);
  });
});

describe('ppt slide background (PPT-12)', () => {
  // MS-ODRAW marks the background with `fBackground` on a shape like any other.
  // Read as content it is a rectangle among the slide's shapes; dropped, as it
  // was, a slide PowerPoint paints black comes out white — and on 41246-2 that
  // is 95 % of the page.
  const deck = (): Uint8Array =>
    buildPpt([
      {
        boxes: [
          { shapeType: 1, background: true, fillColorHex: '000000' },
          { anchor: { x: 100, y: 80, w: 200, h: 60 }, text: 'Fin' },
        ],
      },
    ]);

  it('reads it as the slide’s background, not as a shape on the slide', () => {
    const slide = extractPptContent(deck()).slides[0]!;
    expect(slide.background).toEqual({ fillColorHex: '000000' });
    expect(slide.shapes.map((s) => s.paragraphs?.map(paragraphText).join(''))).toEqual(['Fin']);
  });

  it('paints it behind the content, over the whole page', () => {
    const doc = readPpt(deck()).doc;
    const backdrop = doc.body.find((el) => el.kind === 'shape' && el.shape.float?.behind === true);
    expect(backdrop?.kind === 'shape' ? backdrop.shape.fill : undefined).toEqual({
      kind: 'solid',
      colorHex: '000000',
    });
    expect(backdrop?.kind === 'shape' ? backdrop.shape.width : undefined).toEqual(
      doc.section?.pageSize?.width,
    );
  });
});

describe('ppt shape fills the file says are there and are not (PPT-13)', () => {
  const MOVE = 0x4000;
  const LINE = 0x0001;
  const CLOSE = 0x6001;

  it('leaves a shape hollow when its boolean set clears fFilled', () => {
    // A shape states a fill colour whether or not it is filled. 37625's chart
    // states a red one on the outline every reader leaves hollow, and painting
    // it put a red slab over half the plot.
    const doc = readPpt(
      buildPpt([
        {
          boxes: [
            {
              anchor: { x: 0, y: 0, w: 80, h: 40 },
              shapeType: 1,
              fillColorHex: 'FF0000',
              lineColorHex: '000080',
              noFill: true,
            },
          ],
        },
      ]),
    ).doc;
    const shape = doc.body.find((el) => el.kind === 'shape')!.shape;
    expect(shape.fill).toEqual({ kind: 'none' });
    expect(shape.line?.colorHex).toBe('000080'); // …and the outline still draws
  });

  it('draws neither when the set clears fLine too', () => {
    const doc = readPpt(
      buildPpt([
        {
          boxes: [
            {
              anchor: { x: 0, y: 0, w: 80, h: 40 },
              shapeType: 1,
              fillColorHex: 'FF0000',
              lineColorHex: '000080',
              noFill: true,
              noLine: true,
            },
          ],
        },
      ]),
    ).doc;
    // Nothing left to draw ⇒ no shape at all, as for a colour that will not resolve.
    expect(doc.body.filter((el) => el.kind === 'shape')).toHaveLength(0);
  });

  it('reads a freeform whose arrays state their length without the header', () => {
    const geometry = (arrayLenExcludesHeader: boolean): number | undefined => {
      const slide = extractPptContent(
        buildPpt([
          {
            boxes: [
              {
                anchor: { x: 0, y: 0, w: 200, h: 120 },
                shapeType: 0,
                lineColorHex: '000080',
                freeform: {
                  geoRight: 200,
                  geoBottom: 120,
                  vertices: [
                    [0, 0],
                    [200, 60],
                    [0, 120],
                  ],
                  segments: [MOVE, LINE, LINE, CLOSE],
                  arrayLenExcludesHeader,
                },
              },
            ],
          },
        ]),
      ).slides[0]!;
      return slide.shapes[0]?.autoShape?.geometry?.commands.length;
    };
    // Stated either way, the path is the same four commands: the segment array
    // is found where the vertex array actually ends, not where its length says.
    expect(geometry(false)).toBe(4);
    expect(geometry(true)).toBe(4);
  });
});

describe('ppt master decoration (PPT-14)', () => {
  // §2.4.24 fMasterObjects — the rules, logos and footer band a master draws on
  // every slide that follows it. 37625's "teri" logo is one, and no slide of
  // that deck carried it.
  const scheme = ['FFFFFF', '000000', '808080', '000000', 'FF0000', '00FF00', '0000FF', 'FFFF00'];
  const deck = (followMasterObjects: boolean): Uint8Array =>
    buildPpt(
      [
        {
          masterIndex: 0,
          followMasterObjects,
          boxes: [{ anchor: { x: 10, y: 10, w: 300, h: 40 }, text: 'The slide' }],
        },
      ],
      {
        masters: [
          {
            colorScheme: scheme,
            boxes: [
              // Decoration: drawn on the slide.
              {
                anchor: { x: 600, y: 480, w: 60, h: 40 },
                shapeType: 1,
                fillColorHex: 'FF6600',
              },
              // A prototype: its prompt text belongs to no slide.
              { anchor: { x: 10, y: 10, w: 300, h: 40 }, text: 'Click to edit', placeholder: true },
            ],
          },
        ],
      },
    );

  it('draws the master’s shapes under the slide’s own, and not its placeholders', () => {
    const slide = extractPptContent(deck(true)).slides[0]!;
    expect(
      slide.shapes.map((s) => s.autoShape?.fillColorHex ?? paragraphText(s.paragraphs![0]!)),
    ).toEqual(['FF6600', 'The slide']);
  });

  it('…and none of them when the slide does not follow the master', () => {
    const slide = extractPptContent(deck(false)).slides[0]!;
    expect(slide.shapes).toHaveLength(1);
  });
});

describe('ppt grouped shapes and picture fills (PPT-15)', () => {
  // A `.ppt` table IS a group of cell rectangles, each cell's rectangle stated
  // in the GROUP's coordinate space. Read without the group, 119877's five
  // picture-backed cells were five un-anchored words in the corner.
  const tableDeck = (fillType: number): Uint8Array =>
    buildPpt([
      {
        groups: [
          {
            anchor: { x: 100, y: 50, w: 400, h: 200 },
            box: [0, 0, 1000, 1000],
            boxes: [
              {
                childAnchor: [0, 0, 500, 1000],
                shapeType: 1,
                text: 'left',
                pictureFill: { fillType, png: PNG_1x1 },
              },
              { childAnchor: [500, 0, 1000, 1000], shapeType: 1, text: 'right' },
            ],
          },
        ],
      },
    ]);

  it('gives each grouped shape the slide rectangle its group puts it at', () => {
    const shapes = extractPptContent(tableDeck(3)).slides[0]!.shapes;
    expect(shapes.map((s) => s.rectPt)).toEqual([
      { x: 100, y: 50, w: 200, h: 200 },
      { x: 300, y: 50, w: 200, h: 200 },
    ]);
    expect(shapes.map((s) => s.paragraphs?.map(paragraphText).join(''))).toEqual(['left', 'right']);
  });

  it('reads a picture fill carried INLINE, stretched or tiled', () => {
    // 119877 has no Pictures stream at all: every cell holds its own blip as the
    // fillBlip property's complex data.
    const stretched = extractPptContent(tableDeck(3)).slides[0]!.shapes[0]?.autoShape;
    expect(stretched?.image?.bytes.subarray(0, 4)).toEqual(PNG_1x1.subarray(0, 4));
    expect(stretched?.imageTiled).toBeUndefined();
    // MSOFILLTYPE 2 is the same picture, repeated at its own size.
    expect(extractPptContent(tableDeck(2)).slides[0]!.shapes[0]?.autoShape?.imageTiled).toBe(true);
  });

  // An 8×8 one-bit bitmap, half black and half white — the shape a `.ppt`
  // pattern blip always has. Black is palette entry 0, white entry 1.
  const checkerBmp = (): Uint8Array => {
    const out = new Uint8Array(14 + 40 + 8 + 8 * 4);
    const v = new DataView(out.buffer);
    out[0] = 0x42;
    out[1] = 0x4d;
    v.setUint32(2, out.length, true);
    v.setUint32(10, 14 + 40 + 8, true);
    v.setUint32(14, 40, true);
    v.setInt32(18, 8, true);
    v.setInt32(22, 8, true);
    v.setUint16(26, 1, true);
    v.setUint16(28, 1, true);
    v.setUint32(46, 2, true); // biClrUsed
    out.set([0, 0, 0, 0, 255, 255, 255, 0], 14 + 40); // black, then white
    for (let y = 0; y < 8; y++) out[14 + 40 + 8 + y * 4] = y % 2 === 0 ? 0b1010_1010 : 0b0101_0101;
    return out;
  };

  it('paints a PATTERN through the two colours the shape states', () => {
    // §2.3.7.1 MSOFILLTYPE 1 — the blip is a one-bit stencil with no colour of
    // its own: its set bits take `fillColor` and its clear bits
    // `fillBackColor`. 37625.ppt rules every slide with a pale grid this way,
    // and read as a plain picture the whole deck came out on flat colour.
    const stencil = checkerBmp();
    const slide = extractPptContent(
      buildPpt([
        {
          boxes: [
            {
              anchor: { x: 0, y: 0, w: 200, h: 100 },
              shapeType: 1,
              fillColorHex: 'CFDBFD',
              backColorHex: '112233',
              pictureFill: { fillType: 1, png: stencil },
            },
          ],
        },
      ]),
    ).slides[0]!;
    const auto = slide.shapes[0]?.autoShape;
    // A pattern repeats, always — it is a texture, never a single picture.
    expect(auto?.imageTiled).toBe(true);
    // …at eight pattern pixels to eight device ones, which is 6pt at 96 dpi.
    expect(auto?.tileSizePt).toEqual({ widthPt: 6, heightPt: 6 });
    // The tile that comes back is a PNG of the two stated colours and nothing
    // else — the black and white of the stencil are gone.
    const png = auto?.image?.bytes;
    expect(png?.subarray(1, 4)).toEqual(new Uint8Array([0x50, 0x4e, 0x47]));
    const decoded = prepareImage(png!);
    const rgb = unzlibSync(decoded.data);
    const seen = new Set<string>();
    for (let i = 0; i < rgb.length; i += 3) {
      seen.add(
        [rgb[i], rgb[i + 1], rgb[i + 2]].map((c) => c!.toString(16).padStart(2, '0')).join(''),
      );
    }
    expect([...seen].sort()).toEqual(['112233', 'cfdbfd']);
  });

  it('paints the box under the words, not over them', () => {
    const body = readPpt(tableDeck(3)).doc.body;
    const kinds = body.filter((el) => el.kind === 'shape').map((el) => el.shape.fill.kind);
    // The picture-filled cell comes first, its text box after.
    expect(kinds.slice(0, 2)).toEqual(['picture', 'none']);
  });
});

describe('ppt scheme-coloured text (PPT-16)', () => {
  // §2.12.2 ColorIndexStruct: index 0xFE means the three bytes ARE the colour;
  // 0x00–0x07 name a slot in the slide's scheme. Read as "no colour", a run that
  // says "the theme's text colour" fell through to whatever was under it.
  const scheme = ['FFFFFF', '112233', '808080', '000000', 'FF0000', '00FF00', '0000FF', 'FFFF00'];

  it('resolves a run’s colour through the slide’s scheme', () => {
    const slide = extractPptContent(
      buildPpt([
        {
          colorScheme: scheme,
          text: 'Themed',
          charRuns: [{ length: 6, colorSchemeIndex: 1 }],
        },
      ]),
    ).slides[0]!;
    expect(slide.shapes[0]?.paragraphs?.[0]?.runs[0]?.colorHex).toBe('112233');
  });

  it('lends a master’s colour only to the text type that states it', () => {
    // A variant the master does not define takes the plain style's METRICS, not
    // its colour: 41071's subtitle is 36pt because its run says so, and black
    // because no style claims it — lending the body style's navy painted a
    // title every reader draws in black.
    const deck = (textType: number): Uint8Array =>
      buildPpt(
        [
          {
            masterIndex: 0,
            outlineTexts: [{ textType, text: 'Words' }],
            boxes: [{ anchor: { x: 10, y: 10, w: 300, h: 40 }, outlineRef: 0 }],
          },
        ],
        {
          masters: [{ colorScheme: scheme, textStyles: [{ textType: 1, sizesPt: [24] }] }],
        },
      );
    // Exact type: the size comes through. The variant (5 centreBody → body)
    // takes it too…
    expect(runOf(deck(1))?.sizePt).toBe(24);
    expect(runOf(deck(5))?.sizePt).toBe(24);
  });

  const runOf = (bytes: Uint8Array): PptRun | undefined =>
    extractPptContent(bytes).slides[0]?.shapes[0]?.paragraphs?.[0]?.runs[0];
});

describe('ppt master background precedence (PPT-17)', () => {
  // §2.4.24 fMasterBackground: the slide shows the one its MASTER states. The
  // background shape it keeps of its own is a stale copy — 23884's slides hold
  // a white one under a master that paints every one of them blue.
  const scheme = ['FFFFFF', '000000', '808080', '000000', 'FF0000', '00FF00', '0000FF', 'FFFF00'];
  const deck = (followMasterBackground: boolean): Uint8Array =>
    buildPpt(
      [
        {
          masterIndex: 0,
          followMasterBackground,
          boxes: [{ shapeType: 1, background: true, fillColorHex: 'FFFFFF' }],
        },
      ],
      {
        masters: [
          {
            colorScheme: scheme,
            boxes: [{ shapeType: 1, background: true, fillColorHex: '0047FF' }],
          },
        ],
      },
    );

  it('takes the master’s over the copy the slide keeps', () => {
    expect(extractPptContent(deck(true)).slides[0]?.background).toEqual({
      fillColorHex: '0047FF',
    });
  });

  it('…and the slide’s own when the flag does not say to follow', () => {
    expect(extractPptContent(deck(false)).slides[0]?.background).toEqual({
      fillColorHex: 'FFFFFF',
    });
  });
});

describe('ppt bullets (PPT-18)', () => {
  // §2.9.20 states a bullet as a CHARACTER, and most often as one from a symbol
  // font — Wingdings 0x6C is the filled circle every deck uses. Left alone it
  // renders as the letter `l`; dropped, as it was, a list is a stack of lines.
  const bulletDeck = (charCode: number, hasBullet = true): Uint8Array =>
    buildPpt([
      {
        text: 'One\rTwo',
        paraRuns: [
          { length: 3, hasBullet, bulletChar: charCode },
          { length: 3, hasBullet, bulletChar: charCode },
        ],
      },
    ]);

  it('translates a symbol-font bullet into the character it means', () => {
    const paras = extractPptContent(bulletDeck(0x6c)).slides[0]!.shapes[0]!.paragraphs!;
    expect(paras.map((p) => p.bullet)).toEqual(['●', '●']);
    // …and it is drawn in front of the words.
    const doc = readPpt(bulletDeck(0x6c)).doc;
    const first = doc.body.find((el) => el.kind === 'paragraph');
    expect(first?.kind === 'paragraph' ? first.paragraph.runs[0]?.text : undefined).toBe('● ');
  });

  it('keeps a bullet that is already Unicode’s own', () => {
    expect(extractPptContent(bulletDeck(0x2022)).slides[0]!.shapes[0]!.paragraphs![0]?.bullet).toBe(
      '•',
    );
  });

  it('draws none when the paragraph says it has none', () => {
    expect(
      extractPptContent(bulletDeck(0x6c, false)).slides[0]!.shapes[0]!.paragraphs![0]?.bullet,
    ).toBeUndefined();
  });

  it('draws a bullet at the size its bulletSize states (41246-1)', () => {
    // §2.2 BulletSize: 25 to 400 is a percentage of the first run's size, −4000
    // to −1 points. 41246-1's dots are 45% of their 32pt text and its dashes
    // 75%; every one was drawn at its text's size.
    const deck = buildPpt([
      {
        text: 'One\rTwo\rSix',
        charRuns: [{ length: 11, sizePt: 32 }],
        paraRuns: [
          { length: 4, hasBullet: true, bulletChar: 0x2022, bulletSize: 45 },
          { length: 4, hasBullet: true, bulletChar: 0x2022, bulletSize: -10 },
          { length: 3, hasBullet: true, bulletChar: 0x2022 },
        ],
      },
    ]);
    const paras = extractPptContent(deck).slides[0]!.shapes[0]!.paragraphs!;
    expect(paras.map((p) => p.bulletSize)).toEqual([45, -10, undefined]);
    const sizes = readPpt(deck).doc.body.map((el) =>
      el.kind === 'paragraph' ? el.paragraph.runs[0]?.properties.fontSizePt : undefined,
    );
    expect(sizes).toEqual([14.4, 10, 32]);
  });

  // PowerPoint stands a .ppt's line by its text, as a .pptx's: a bullet at
  // 155 to 400 % of its 20 pt text leaves every line of probe i9m 24 pt below
  // the one before, as with none, where 2cade576's 155 % arrows pushed theirs
  // down by their size.
  it("does not raise a line for its bullet's size (2cade576)", async () => {
    const tops = async (bulletSize: number | undefined): Promise<Array<number>> => {
      const deck = buildPpt([
        {
          text: 'First\rSecond\rThird',
          charRuns: [{ length: 18, sizePt: 18 }],
          paraRuns: [6, 7, 5].map((length) =>
            bulletSize === undefined
              ? { length }
              : { length, hasBullet: true, bulletChar: 0x2022, bulletSize },
          ),
        },
      ]);
      const file = PdfFile.parse(await Ream.parse(deck).convert('pdf', { fonts }));
      return extractPageText(file, file.pages()[0]!)
        .filter((r) => /First|Second|Third/.test(r.text))
        .map((r) => r.y);
    };
    const plain = await tops(undefined);
    const bulleted = await tops(300);
    expect(plain).toHaveLength(3);
    expect(bulleted).toHaveLength(3);
    expect(bulleted[0]! - bulleted[1]!).toBeCloseTo(plain[0]! - plain[1]!, 2);
    expect(bulleted[1]! - bulleted[2]!).toBeCloseTo(plain[1]! - plain[2]!, 2);
  });

  it('reads a bullet in the face its bulletFontRef names (2cade576, 41246-2)', () => {
    // §2.9.22 fBulletHasFont: Monotype Sorts' 0xE4 is its arrow and Tahoma's
    // 0x2D a hyphen, drawn in Tahoma; a face the collection does not have reads
    // the character as itself, as LibreOffice 26.8 reads the 12 decks. Every
    // one was read as Wingdings'.
    const deck = buildPpt(
      [
        {
          text: 'One\rTwo\rSix',
          paraRuns: [
            { length: 4, hasBullet: true, bulletChar: 0xe4, bulletFontRef: 1 },
            { length: 4, hasBullet: true, bulletChar: 0x2d, bulletFontRef: 2 },
            { length: 3, hasBullet: true, bulletChar: 0x6c, bulletFontRef: 9 },
          ],
        },
      ],
      { fonts: ['Arial', 'Monotype Sorts', 'Tahoma'] },
    );
    const paras = extractPptContent(deck).slides[0]!.shapes[0]!.paragraphs!;
    expect(paras.map((p) => p.bullet)).toEqual(['\u27a4', '-', 'l']);
    expect(paras.map((p) => p.bulletFont)).toEqual([undefined, 'Tahoma', undefined]);
    const second = readPpt(deck).doc.body.filter((el) => el.kind === 'paragraph')[1];
    expect(
      second?.kind === 'paragraph' ? second.paragraph.runs[0]?.properties.fontFamily : undefined,
    ).toMatchObject({ ascii: 'Tahoma', hAnsi: 'Tahoma' });
  });
});

describe('ppt typefaces (PPT-19)', () => {
  // §2.9.30 — a run names its typeface by an INDEX into the deck's font
  // collection, and the reader kept none of them: every `.ppt` rendered in the
  // default face, which measures nothing like the Times a deck asks for. 23884's
  // body text ran off the bottom of every slide it was laid on.
  const collection = ['Times New Roman', 'Symbol', 'Helvetica'];

  it('resolves a run’s font through the collection', () => {
    const slide = extractPptContent(
      buildPpt([{ text: 'Serif', charRuns: [{ length: 5, fontRef: 0 }] }], { fonts: collection }),
    ).slides[0]!;
    expect(slide.shapes[0]?.paragraphs?.[0]?.runs[0]?.fontFamily).toBe('Times New Roman');
  });

  it('takes the master’s typeface when the run names none', () => {
    const slide = extractPptContent(
      buildPpt(
        [
          {
            masterIndex: 0,
            outlineTexts: [{ textType: 1, text: 'Body' }],
            boxes: [{ anchor: { x: 10, y: 10, w: 300, h: 40 }, outlineRef: 0 }],
          },
        ],
        {
          fonts: collection,
          masters: [
            {
              colorScheme: [
                'FFFFFF',
                '000000',
                '808080',
                '000000',
                'FF0000',
                '00FF00',
                '0000FF',
                'FFFF00',
              ],
              textStyles: [{ textType: 1, sizesPt: [24], fontRef: 2 }],
            },
          ],
        },
      ),
    ).slides[0]!;
    expect(slide.shapes[0]?.paragraphs?.[0]?.runs[0]?.fontFamily).toBe('Helvetica');
  });

  it('sets a level whose style names no face in the face of the level above it', () => {
    // 23884's, 2cade576's and 41246-1's masters name a face for their first
    // level only, and LibreOffice sets every level below it in that face;
    // read level by level, the second to fourth levels took the reader's
    // default face.
    const slide = extractPptContent(
      buildPpt(
        [
          {
            boxes: [
              {
                anchor: { x: 10, y: 10, w: 300, h: 80 },
                text: 'One\rTwo\rThree',
                paraRuns: [
                  { length: 4, level: 0 },
                  { length: 4, level: 1 },
                  { length: 5, level: 2 },
                ],
              },
            ],
          },
        ],
        {
          fonts: collection,
          deckTextStyles: [{ textType: 4, sizesPt: [24, 20, 18], fontRef: [2, undefined, 0] }],
        },
      ),
    ).slides[0]!;
    expect(slide.shapes[0]?.paragraphs?.map((p) => p.runs[0]?.fontFamily)).toEqual([
      'Helvetica',
      'Helvetica',
      'Times New Roman',
    ]);
  });
});

describe('ppt text ruler', () => {
  it("sets a box's levels at the margins its ruler states, and a paragraph's own over them", () => {
    // 42474-2's comparison list states its third level 18 pt in, in the
    // box's own ruler; read from the master alone it stood at 72.
    const slide = extractPptContent(
      buildPpt(
        [
          {
            boxes: [
              {
                anchor: { x: 10, y: 10, w: 300, h: 80 },
                text: 'One\rTwo\rThree',
                paraRuns: [
                  { length: 4, level: 0 },
                  { length: 4, level: 2 },
                  { length: 5, level: 2, leftMargin: 288, indent: 216 },
                ],
                ruler: [
                  { level: 1, left: 72, indent: 72 },
                  { level: 2, left: 144, indent: 144 },
                ],
              },
            ],
          },
        ],
        {
          deckTextStyles: [{ textType: 4, sizesPt: [24, 20, 18] }],
        },
      ),
    ).slides[0]!;
    expect(
      slide.shapes[0]?.paragraphs?.map((p) => [p.level ?? 0, p.leftMarginPt, p.indentPt]),
    ).toEqual([
      [0, undefined, undefined],
      [2, 18, 18],
      [2, 36, 27],
    ]);
  });
});

// A text's tabs go to the stops its ruler, its master or itself states, and past
// the last of them to every multiple of the default size: 23884's table of
// positions has one stop at 67.5 pt and 13.5 after it. They were read as spaces.
describe('ppt tab stops and line breaks', () => {
  const paragraphOf = (
    box: Partial<NonNullable<Parameters<typeof buildPpt>[0][number]['boxes']>[number]>,
    options: Parameters<typeof buildPpt>[1] = {},
  ) => {
    const bytes = buildPpt(
      [{ boxes: [{ anchor: { x: 10, y: 10, w: 300, h: 80 }, ...box }] }],
      options,
    );
    const el = Ream.parse(bytes).flow.body.find((b) => b.kind === 'shape');
    const first = el?.kind === 'shape' ? el.shape.text?.content[0] : undefined;
    return first?.kind === 'paragraph' ? first.paragraph : undefined;
  };

  it('reads the stops and the default size of a ruler', () => {
    const p = paragraphOf({
      text: 'Known:\t\tReceived:',
      rulerTabs: {
        defaultTabSize: 108,
        tabStops: [
          [1200, 2],
          [540, 0],
        ],
      },
    });
    expect(p?.runs.map((r) => r.text).join('')).toBe('Known:\t\tReceived:');
    expect(p?.properties.defaultTabStopPt).toBe(13.5);
    expect(p?.properties.tabs).toEqual([
      { positionPt: 67.5, alignment: 'left' },
      { positionPt: 150, alignment: 'right' },
    ]);
  });

  it("goes by the master's default size, or an inch", () => {
    expect(paragraphOf({ text: 'a\tb' })?.properties.defaultTabStopPt).toBe(72);
    const paragraphs = [{ defaultTabSize: 283 }];
    const master = { deckTextStyles: [{ textType: 4, sizesPt: [18], paragraphs }] };
    expect(paragraphOf({ text: 'a\tb' }, master)?.properties.defaultTabStopPt).toBe(35.375);
    // …and a text without a tab says nothing of them.
    expect(paragraphOf({ text: 'a b' }, master)?.properties.defaultTabStopPt).toBeUndefined();
  });

  it("counts a paragraph's own stops from the margin it states beside them", () => {
    const run = { length: 3, leftMargin: 80, indent: 80, tabStops: [[400, 1]] as const };
    expect(paragraphOf({ text: 'a\tb', paraRuns: [run] })?.properties.tabs).toEqual([
      { positionPt: 60, alignment: 'center' },
    ]);
  });

  it('breaks a line where a vertical tab stands', () => {
    const p = paragraphOf({ text: 'package a;\vpublic class B {' });
    expect(p?.runs.map((r) => r.text).join('')).toBe('package a;\npublic class B {');
  });

  it('gives the line after a break at the end the size of the mark', () => {
    const text = 'One\v';
    const sizes = [
      { length: 4, sizePt: 12 },
      { length: 1, sizePt: 30 },
    ];
    expect(paragraphOf({ text, charRuns: sizes })?.properties.runProperties?.fontSizePt).toBe(30);
  });

  it('never starts a first line outside its box', () => {
    const run = { length: 3, leftMargin: 40, indent: -80 };
    const { indentLeft, indentFirstLine } =
      paragraphOf({ text: 'abc', paraRuns: [run] })?.properties ?? {};
    expect([indentLeft, indentFirstLine]).toEqual([5, -5]);
  });
});

describe('ppt tile size (PPT-20)', () => {
  // MS-ODRAW §2.3.7.11/.12 — `fillWidth` / `fillHeight` state the size ONE copy
  // of a tiled fill occupies. Ignored, a shape that asks for a small repeat gets
  // one copy of the picture at its own resolution and no repeat at all.
  const deck = (tileEmu?: readonly [number, number]): Uint8Array =>
    buildPpt([
      {
        boxes: [
          {
            anchor: { x: 0, y: 0, w: 200, h: 200 },
            shapeType: 1,
            pictureFill: {
              fillType: 2,
              png: PNG_1x1,
              ...(tileEmu ? { tileEmu } : {}),
            },
          },
        ],
      },
    ]);

  it('draws the date and footer the deck states, in the master’s own boxes', () => {
    // §2.4.15 — the strings live in the DOCUMENT and the boxes that draw them
    // are placeholders on the MASTER, so a reader with one and not the other
    // draws an empty band. 37625.ppt signs every slide "Transport CDM
    // Workshop" and dates it "26 August 2004" this way.
    // mask 0x25 = fHasDate | fHasUserDate | fHasFooter — no slide number.
    const signed = (mask: number): Uint8Array =>
      buildPpt(
        [{ text: 'Body', masterIndex: 0, followMasterObjects: true, followMasterScheme: true }],
        {
          headersFooters: { mask, userDate: '26 August 2004', footer: 'Transport CDM Workshop' },
          masters: [
            {
              colorScheme: [
                'FFFFFF',
                '40458C',
                '000000',
                '000000',
                '000000',
                '000000',
                '000000',
                '000000',
              ],
              boxes: [
                { anchor: { x: 6, y: 510, w: 150, h: 36 }, placeholderId: 7 },
                { anchor: { x: 516, y: 510, w: 150, h: 36 }, placeholderId: 8 },
                { anchor: { x: 228, y: 510, w: 228, h: 36 }, placeholderId: 9 },
              ],
            },
          ],
        },
      );
    const drawn = (mask: number): Array<string> =>
      extractPptContent(signed(mask))
        .slides[0]!.shapes.flatMap((sh) => sh.paragraphs ?? [])
        .map((p) => paragraphText(p))
        .filter((t) => t !== '' && t !== 'Body');
    expect(drawn(0x25)).toEqual(['26 August 2004', 'Transport CDM Workshop']);
    // The slide number is its own switch, and its text is the slide's ordinal.
    expect(drawn(0x25 | 0x08)).toEqual(['26 August 2004', '1', 'Transport CDM Workshop']);
    // A deck that shows none of them draws none of the boxes: a master's
    // placeholder is a prototype, not decoration.
    expect(drawn(0)).toEqual([]);
    // …and a date the deck does NOT state for itself is the day the file is
    // opened, which a converter must not answer — it would put a different
    // date in the output every time it ran.
    expect(drawn(0x01 | 0x02)).toEqual([]);
  });

  it('colours the furniture with the scheme’s own text colour', () => {
    // §2.12.2 — slot 1 of a colour scheme IS "text and lines". The master's
    // furniture boxes state a size and an alignment and no colour at all, so
    // left to the default the footer came out black on a deck whose every other
    // word is navy.
    const content = extractPptContent(
      buildPpt(
        [{ text: 'Body', masterIndex: 0, followMasterObjects: true, followMasterScheme: true }],
        {
          headersFooters: { mask: 0x20, footer: 'Signed' },
          masters: [
            {
              colorScheme: [
                'FFFFFF',
                '40458C',
                '000000',
                '000000',
                '000000',
                '000000',
                '000000',
                '000000',
              ],
              boxes: [{ anchor: { x: 228, y: 510, w: 228, h: 36 }, placeholderId: 9 }],
            },
          ],
        },
      ),
    );
    const run = content.slides[0]!.shapes.flatMap((sh) => sh.paragraphs ?? [])
      .flatMap((p) => p.runs)
      .find((r) => r.text === 'Signed');
    expect(run?.colorHex).toBe('40458C');
  });

  it('keeps a rule, which has no area at all', () => {
    // §2.2.39 — a vertical rule is zero wide and a horizontal one zero tall,
    // and both are perfectly good shapes. Demanding area of every child
    // rectangle threw out the hundred-odd rules the master of 37625.ppt draws
    // its pale blue grid with, on all twenty-nine slides.
    const slide = extractPptContent(
      buildPpt([
        {
          groups: [
            {
              anchor: { x: 0, y: 0, w: 400, h: 200 },
              box: [0, 0, 4000, 2000],
              boxes: [
                // A horizontal rule: the same y twice.
                { childAnchor: [0, 1000, 4000, 1000], shapeType: 20, lineColorHex: 'CFDBFD' },
                // …and one with no extent either way, which IS nothing.
                { childAnchor: [500, 500, 500, 500], shapeType: 20, lineColorHex: 'CFDBFD' },
              ],
            },
          ],
        },
      ]),
    ).slides[0]!;
    expect(slide.shapes.map((sh) => sh.rectPt)).toEqual([{ x: 0, y: 100, w: 400, h: 0 }]);
  });

  it('measures a nested group’s children in that group’s own space', () => {
    // A group inside a group is anchored like any other child — by a
    // ChildAnchor in the ENCLOSING group's space — and its own FSPGR is the
    // space ITS children live in. Read only the client anchor, a nested group
    // had no frame and its children were measured against their
    // GRANDPARENT's: 37625's master nests its grid two deep and the rules came
    // out at a fraction of their spacing.
    const slide = extractPptContent(
      buildPpt([
        {
          groups: [
            {
              anchor: { x: 0, y: 0, w: 400, h: 400 },
              box: [0, 0, 4000, 4000],
              boxes: [],
              nested: {
                // The right half of the outer group: 200..400pt across.
                childAnchor: [2000, 0, 4000, 4000],
                // …and its own space is ten times as fine.
                box: [0, 0, 400, 400],
                boxes: [{ childAnchor: [0, 0, 200, 400], shapeType: 1, fillColorHex: 'FF0000' }],
              },
            },
          ],
        },
      ]),
    ).slides[0]!;
    // Half of the nested group, which is itself the right half of the outer
    // one: 200..300pt across, the full 400 down.
    expect(slide.shapes.map((sh) => sh.rectPt)).toEqual([{ x: 200, y: 0, w: 100, h: 400 }]);
  });

  it('centres the grid of copies on the shape, not on its corner', () => {
    // MS-ODRAW §2.3.7.13 — a texture's origin is the shape's CENTRE, where
    // DrawingML pins the grid to the top-left corner (§20.1.8.58 `@algn`).
    // It shows most when one copy is LARGER than the shape: cornered, the box
    // shows the picture's corner, and 119877's tiled photographs came out as a
    // patch of empty sky where every reader shows the middle of the picture.
    const fill = readPpt(deck()).doc.body.flatMap((el) =>
      el.kind === 'shape' && el.shape.fill.kind === 'picture' ? [el.shape.fill] : [],
    )[0];
    expect(fill?.tiled).toBe(true);
    expect(fill?.tileFromCentre).toBe(true);
  });

  it('reads the size the shape states for one copy', () => {
    // 25.4mm × 12.7mm in EMU → 72pt × 36pt.
    const auto = extractPptContent(deck([914400, 457200])).slides[0]!.shapes[0]!.autoShape;
    expect(auto?.tileSizePt).toEqual({ widthPt: 72, heightPt: 36 });
    expect(
      readPpt(deck([914400, 457200])).doc.body.find((el) => el.kind === 'shape')?.shape.fill,
    ).toMatchObject({ tiled: true, tileSizePt: { widthPt: 72, heightPt: 36 } });
  });

  it('leaves the tile at the picture’s own size when the shape states none', () => {
    expect(extractPptContent(deck()).slides[0]!.shapes[0]!.autoShape?.tileSizePt).toBeUndefined();
  });
});

// A shaded fill's two colours, as Word draws the same one in VML (probes grd15,
// grd15b) and as PowerPoint pictured 41246-2.ppt and 2cade576….ppt.
describe('the shaded fill of an old deck', () => {
  type Shade = NonNullable<PptBoxInput['gradientFill']>;
  const shapeWith = (
    gradientFill: Partial<Shade>,
    more: Partial<PptBoxInput> = {},
  ): ShapeBlock | undefined =>
    readPpt(
      buildPpt([
        {
          boxes: [
            {
              anchor: { x: 0, y: 0, w: 200, h: 200 },
              shapeType: 1,
              fillColorHex: '0047FF',
              gradientFill: { fillType: 7, backColorHex: '310080', ...gradientFill },
              ...more,
            },
          ],
        },
      ]),
    ).doc.body.find((el) => el.kind === 'shape')?.shape;
  const gradientOf = (...a: Parameters<typeof shapeWith>): ShapeGradient | undefined => {
    const fill = shapeWith(...a)?.fill;
    return fill?.kind === 'gradient' ? fill.gradient : undefined;
  };
  /** The two colours of the file by where they stand. */
  const read = (...a: Parameters<typeof shapeWith>): string => {
    const g = gradientOf(...a);
    const names: Readonly<Record<string, string>> = { '0047FF': 'first', '310080': 'last' };
    const ends = g?.stops.flatMap((s) =>
      names[s.colorHex] ? [`${names[s.colorHex]!} ${s.offset}`] : [],
    );
    return `${g?.angle ?? ''} ${ends?.join(', ') ?? ''}`;
  };

  it('begins with its last colour where it states no focus', () => {
    expect(read({})).toBe('90 last 0, first 1');
    // 41246-2's title slide: teal at the top, white at the foot.
    expect(read({ focusPct: 100 })).toBe('90 first 0, last 1');
  });

  it('folds about its focus, the last colour there and the first at both ends', () => {
    expect(read({ focusPct: 50 })).toBe('90 first 0, last 0.5, first 1');
    expect(read({ focusPct: -50 })).toBe('90 last 0, first 0.5, last 1');
  });

  it('changes its colours round under a negative angle', () => {
    // 2cade576's rules, whose own colour stands in their middle.
    expect(read({ angleDeg: -90, focusPct: 50 })).toBe('180 last 0, first 0.5, last 1');
    expect(read({ angleDeg: -90 })).toBe('180 first 0, last 1');
  });

  it('runs out of the point it names, in ellipses where its shape is round', () => {
    const centre = { x: 0.5, y: 0.5 };
    const round = gradientOf(
      { fillType: 6, centre, focusPct: 100, angleDeg: -45 },
      { shapeType: 3 },
    );
    expect(round).toMatchObject({ kind: 'radial', sweep: 'oval' });
    expect(round?.stops[0]?.colorHex).toBe('0047FF');
    expect(gradientOf({ fillType: 6, centre })).toMatchObject({ kind: 'radial', sweep: 'rect' });
    expect(gradientOf({ fillType: 5, centre }, { shapeType: 3 })?.sweep).toBe('rect');
    // The corner, where it names none.
    expect(gradientOf({ fillType: 5 })?.center).toEqual({ x: 0, y: 0 });
  });

  it('turns with its shape only where it says so', () => {
    const turned: Partial<PptBoxInput> = { props: [[0x0004, 90 * 65536]] };
    const box = { width: 100, height: 80, rotationDeg: 90 };
    expect(gradientWay(gradientOf({ angleDeg: 90 }, turned), box).degrees).toBe(0);
    const along = gradientOf({ angleDeg: 90, turnsWithShape: true }, turned);
    expect(gradientWay(along, box).degrees).toBe(90);
  });

  it('goes by the proportions of its shape, but one of the plain type', () => {
    // §2.4.11: msofillShadeScale is 7, msofillShade 4.
    const way = (fillType: number): number =>
      gradientWay(gradientOf({ fillType, angleDeg: 45 }), { width: 200, height: 50 }).degrees;
    expect([way(7), way(4)]).toEqual([76, 45]);
  });

  it('takes a colour given by another colour of the shape', () => {
    // 2cade576's rules fade to their own colour, darkened by half.
    const to = (colorRef: number): string | undefined =>
      gradientOf({ focusPct: 100 }, { props: [[0x0183, colorRef]] })?.stops.at(-1)?.colorHex;
    expect(to(0x107f01f0)).toBe('00237F');
    expect(to(0x107f02f0)).toBe('80A3FF');
    expect(to(0x100020f0)).toBe('FFB800');
    expect(to(0x100040f0)).toBe('80C77F');
    expect(to(0x100080f0)).toBe('474747');
    // A line's colour, which is black where the shape states none.
    expect(to(0x10ff02f2)).toBe('000000');
  });
});

describe('ppt WordArt (PPT-21)', () => {
  // MS-ODRAW §2.3.22 — a piece of WordArt states its text, its size and its
  // face as SHAPE properties, not as a text box. Read as an ordinary autoshape
  // it is a coloured rectangle: 41246-2's closing slide says "Fin" and we drew
  // a peach box.
  const deck = (): Uint8Array =>
    buildPpt([
      {
        boxes: [
          {
            anchor: { x: 276, y: 236, w: 134, h: 106 },
            shapeType: 136, // msosptTextPlainText
            fillColorHex: 'FFCC99',
            wordArt: { text: 'Fin', sizePt: 54, font: 'Impact' },
          },
        ],
      },
    ]);

  it('reads the word, its size and its face off the shape', () => {
    const shape = extractPptContent(deck()).slides[0]!.shapes[0]!;
    expect(shape.wordArt).toBe(true);
    expect(shape.autoShape).toBeUndefined(); // …and not as a filled rectangle
    expect(shape.paragraphs?.[0]).toEqual({
      runs: [{ text: 'Fin', sizePt: 54, colorHex: 'FFCC99', fontFamily: 'Impact' }],
      align: 1,
    });
  });

  it('centres it in its box, which is what the box is for', () => {
    const shape = readPpt(deck()).doc.body.find((el) => el.kind === 'shape')?.shape;
    expect(shape?.text?.anchor).toBe('ctr');
    expect(shape?.fill).toEqual({ kind: 'none' });
  });
});

describe('ppt outline bullets from the master (PPT-22)', () => {
  // A master states its outline bullets as a CHARACTER per level, with no
  // fHasBullet flag beside it. Requiring the flag left 23884's second-level
  // sub-points unmarked where the reference draws a dash.
  const scheme = ['FFFFFF', '000000', '808080', '000000', 'FF0000', '00FF00', '0000FF', 'FFFF00'];
  const deck = (paraBullet?: { hasBullet: boolean }): Uint8Array =>
    buildPpt(
      [
        {
          masterIndex: 0,
          text: 'Top\rSub',
          paraRuns: [
            { length: 3, level: 0, ...paraBullet },
            { length: 3, level: 1, ...paraBullet },
          ],
        },
      ],
      {
        masters: [
          {
            colorScheme: scheme,
            // Wingdings 0x6C at level 0, an en dash at level 1. Type 4 is
            // `other` (§2.13.33 skips 3), which is what a box with no text
            // header takes.
            textStyles: [{ textType: 4, sizesPt: [24, 20], bulletChars: [0x6c, 0x2013] }],
          },
        ],
      },
    );

  it('takes a level’s bullet character as the statement that there is one', () => {
    const paras = extractPptContent(deck()).slides[0]!.shapes[0]!.paragraphs!;
    expect(paras.map((p) => p.bullet)).toEqual(['●', '–']);
  });

  it('…and draws none where the paragraph says it has none', () => {
    const paras = extractPptContent(deck({ hasBullet: false })).slides[0]!.shapes[0]!.paragraphs!;
    expect(paras.map((p) => p.bullet)).toEqual([undefined, undefined]);
  });

  it('starts a master level from the whole level above it, and a variant’s from nothing (41246-1)', () => {
    // 41246-1's second outline level states no line spacing and is set at the
    // first level's 95%, as it states no direction here and is set right to
    // left; a half body's second level, stating no face, takes the body's.
    const paras = (textType: number) =>
      extractPptContent(
        buildPpt(
          [
            {
              masterIndex: 0,
              text: 'Top\rSub',
              textType,
              paraRuns: [
                { length: 4, level: 0 },
                { length: 3, level: 1 },
              ],
            },
          ],
          {
            fonts: ['Arial', 'Tahoma', 'Courier New'],
            masters: [
              {
                colorScheme: scheme,
                textStyles: [
                  { textType: 4, sizesPt: [24, 20], textDirections: [1] },
                  { textType: 1, sizesPt: [24, 20], fontRef: [0, undefined] },
                  { textType: 7, sizesPt: [18, 16], fontRef: [2, undefined] },
                ],
              },
            ],
          },
        ),
      ).slides[0]!.shapes[0]!.paragraphs!;
    expect(paras(4).map((p) => p.rtl)).toEqual([true, true]);
    expect(paras(7).map((p) => p.runs[0]?.fontFamily)).toEqual(['Courier New', 'Arial']);
  });

  it('gives a half- or quarter-sized body the body’s bullet under its own size (2cade576)', () => {
    // A master's halfBody and quarterBody styles state only what differs from
    // the body's: 2cade576's two-column slide 3 states its sizes and drew none
    // of the body's bullets. So does a centre body, the title slide's subtitle:
    // with the "no bullet" 42474-2's states taken out of the file, LibreOffice
    // 26.8 draws its body's bullet before both authors.
    const first = (textType: number) =>
      extractPptContent(
        buildPpt(
          [
            {
              masterIndex: 0,
              outlineTexts: [{ textType, text: 'Point' }],
              boxes: [{ anchor: { x: 10, y: 10, w: 300, h: 60 }, outlineRef: 0 }],
            },
          ],
          {
            masters: [
              {
                colorScheme: scheme,
                textStyles: [
                  { textType: 1, sizesPt: [24], bulletChars: [0x6c] },
                  { textType: 5, sizesPt: [20] },
                  { textType: 7, sizesPt: [20] },
                  { textType: 8, sizesPt: [16] },
                ],
              },
            ],
          },
        ),
      ).slides[0]!.shapes[0]!.paragraphs![0]!;
    expect([7, 8, 5].map((t) => first(t).bullet)).toEqual(['\u25cf', '\u25cf', '\u25cf']);
    expect([7, 8, 5].map((t) => first(t).runs[0]?.sizePt)).toEqual([20, 16, 20]);
  });
});

describe('ppt paragraphs by their master (§2.9.20, §2.9.35)', () => {
  const SCHEME = ['FFFFFF', '000000', '808080', '3333CC', 'BBE0E3', '40458C', '6F89F7', '99CC00'];
  const BODY = 1;
  type Style = NonNullable<
    NonNullable<NonNullable<Parameters<typeof buildPpt>[1]>['masters']>[number]['textStyles']
  >[number];
  const deck = (
    styles: ReadonlyArray<Style>,
    text: {
      readonly textType?: number;
      readonly paraRuns?: ReadonlyArray<PptParaStyleRun>;
      readonly charRuns?: ReadonlyArray<PptStyleRun>;
    } = {},
  ) =>
    buildPpt(
      [{ masterIndex: 0, followMasterScheme: true, text: 'Point', textType: BODY, ...text }],
      {
        masters: [{ colorScheme: SCHEME, textStyles: styles }],
      },
    );
  const paragraph = (...args: Parameters<typeof deck>) =>
    extractPptContent(deck(...args)).slides[0]!.shapes[0]!.paragraphs![0]!;
  const properties = (...args: Parameters<typeof deck>) =>
    readPpt(deck(...args)).doc.body.find((el) => el.kind === 'paragraph')!.paragraph;

  it('spaces a paragraph by the share of a line its master states, of its own size', () => {
    // 37625's body states 20 before at 28 pt, and stood solid.
    const styles = [
      { textType: BODY, sizesPt: [28], paragraphs: [{ spaceBefore: 20, spaceAfter: 50 }] },
    ];
    const own = paragraph(styles);
    expect(own.spaceBeforePt).toBeCloseTo(28 * 1.2 * 0.2, 6);
    expect(own.spaceAfterPt).toBeCloseTo(28 * 1.2 * 0.5, 6);
    // Smaller words take a smaller space, as PowerPoint gives a slide's (i8k).
    const small = paragraph(styles, { charRuns: [{ length: 5, sizePt: 18 }] });
    expect(small.spaceBeforePt).toBeCloseTo(4.32, 6);
    expect(properties(styles).properties.spacingBefore).toBeCloseTo(6.72, 6);
  });

  it('takes the paragraph’s own spacing before its master’s, as a share or a distance', () => {
    const styles = [{ textType: BODY, sizesPt: [20], paragraphs: [{ spaceBefore: 20 }] }];
    const before = (spaceBefore: number) =>
      paragraph(styles, { paraRuns: [{ length: 5, spaceBefore }] }).spaceBeforePt;
    expect(before(50)).toBeCloseTo(12, 6);
    expect(before(0)).toBe(0);
    expect(before(-64)).toBe(8);
  });

  it('sets lines at the height a negative line spacing states', () => {
    const { spacingLine, spacingLineRule } = properties([
      { textType: BODY, sizesPt: [20], paragraphs: [{ lineSpacing: -240 }] },
    ]).properties;
    expect([spacingLine, spacingLineRule]).toEqual([30, 'exact']);
  });

  it('draws a bullet in the colour its master gives it, by the slide’s scheme', () => {
    const colour = (level: PptParaProps, own?: PptParaProps) =>
      paragraph(
        [
          {
            textType: BODY,
            sizesPt: [20],
            colors: ['000000'],
            paragraphs: [{ bulletChar: 0x6c, ...level }],
          },
        ],
        own ? { paraRuns: [{ length: 5, ...own }] } : {},
      ).bulletColorHex;
    expect(colour({ bulletColor: 6 })).toBe('6F89F7');
    expect(colour({ bulletColor: 'FF0000' })).toBe('FF0000');
    // Stated and switched off, by the level or by the paragraph: the text's.
    expect(colour({ bulletColor: 6, bulletHasColor: false })).toBeUndefined();
    expect(colour({ bulletColor: 6 }, { bulletHasColor: false })).toBeUndefined();
    expect(colour({ bulletColor: 6 }, { bulletColor: 'FF0000' })).toBe('FF0000');
    expect(colour({})).toBeUndefined();

    const { runs } = properties([
      {
        textType: BODY,
        sizesPt: [20],
        colors: ['000000'],
        paragraphs: [{ bulletChar: 0x6c, bulletColor: 6 }],
      },
    ]);
    expect(runs.map((r) => r.properties.colorHex)).toEqual(['6F89F7', '000000']);
  });

  it('lets a level name a slot under a level that states a colour outright', () => {
    // The level's own statement is the nearer one, whichever way each is made.
    const colourAt = (colors: ReadonlyArray<string | number>) =>
      paragraph([{ textType: BODY, sizesPt: [24, 20], colors }], {
        paraRuns: [{ length: 5, level: 1 }],
      }).runs[0]!.colorHex;
    expect(colourAt(['FF0000', 3])).toBe('3333CC');
    expect(colourAt([3, 'FF0000'])).toBe('FF0000');
  });

  it('gives a centre title and a centre body the rest of the plain style (42474-2)', () => {
    const styles: ReadonlyArray<Style> = [
      { textType: 0, sizesPt: [32], colors: [3], paragraphs: [{ align: 0, lineSpacing: 95 }] },
      {
        textType: BODY,
        sizesPt: [28],
        colors: [5],
        paragraphs: [{ hasBullet: true, bulletChar: 0x6c, spaceBefore: 20, leftMargin: 216 }],
      },
      { textType: 5, sizesPt: [28], paragraphs: [{ hasBullet: false, align: 1, leftMargin: 0 }] },
      { textType: 6, sizesPt: [32], paragraphs: [{ align: 1 }] },
    ];
    const title = paragraph(styles, { textType: 6 });
    expect([title.runs[0]!.colorHex, title.align, title.lineSpacing]).toEqual(['3333CC', 1, 95]);
    const body = paragraph(styles, { textType: 5 });
    expect([body.runs[0]!.colorHex, body.align, body.bullet]).toEqual(['40458C', 1, undefined]);
    expect(body.leftMarginPt).toBe(0);
    expect(body.spaceBeforePt).toBeCloseTo(6.72, 6);
  });

  it('reads a margin left of the box, which is signed (§2.2.15)', () => {
    const { indentPt } = paragraph([
      { textType: BODY, sizesPt: [20], paragraphs: [{ leftMargin: 216, indent: -80 }] },
    ]);
    expect(indentPt).toBe(-10);
  });
});

describe('ppt shape types, flips and turns', () => {
  const shapeOf = (box: PptBoxInput) =>
    readPpt(buildPpt([{ boxes: [box] }])).doc.body.find((el) => el.kind === 'shape')?.shape;

  it('draws each MSOSPT as its DrawingML preset: 13 is an arrow, not a line', () => {
    // msosptRightArrow is 13; read as a connector it was drawn as a stroke,
    // where 23884's five arrows point from each box into the next.
    const arrow = shapeOf({
      anchor: { x: 0, y: 0, w: 40, h: 20 },
      shapeType: 13,
      fillColorHex: '00CC99',
    });
    expect(arrow?.geometry.preset).toBe('rightArrow');
    expect(arrow?.fill).toEqual({ kind: 'solid', colorHex: '00CC99' });
    const elbow = shapeOf({
      anchor: { x: 0, y: 0, w: 60, h: 40 },
      shapeType: 34,
      lineColorHex: 'FFFFFF',
    });
    expect(elbow?.geometry.preset).toBe('bentConnector3');
    expect(elbow?.fill).toEqual({ kind: 'none' });
    expect(
      shapeOf({ anchor: { x: 0, y: 0, w: 20, h: 60 }, shapeType: 87, lineColorHex: '000000' })
        ?.geometry.preset,
    ).toBe('leftBrace');
  });

  it('mirrors a shape as its FSP flags say', () => {
    // An elbow connector drawn from its bottom-left corner climbs where an
    // unflipped one falls.
    const elbow = shapeOf({
      anchor: { x: 0, y: 0, w: 60, h: 40 },
      shapeType: 34,
      lineColorHex: 'FFFFFF',
      fspFlags: 0x80,
    });
    expect(elbow?.transform).toEqual({ flipV: true });
  });

  it('turns a shape, and anchors one turned a quarter by its turned box', () => {
    // [MS-ODRAW]: a 100×20 anchor of a shape turned 90° holds a 20×100 shape
    // about the same centre.
    const bar = shapeOf({
      anchor: { x: 100, y: 100, w: 100, h: 20 },
      shapeType: 1,
      fillColorHex: '6699FF',
      props: [[0x0004, -90 * 65536]],
    });
    expect(bar).toMatchObject({
      width: 20,
      height: 100,
      transform: { rotation60k: 270 * 60000 },
      float: { posH: { offsetPt: 140 }, posV: { offsetPt: 60 } },
    });
    // A turn short of 45° keeps the anchor's own box.
    expect(
      shapeOf({
        anchor: { x: 100, y: 100, w: 100, h: 20 },
        shapeType: 1,
        fillColorHex: '6699FF',
        props: [[0x0004, 30 * 65536]],
      }),
    ).toMatchObject({ width: 100, height: 20, transform: { rotation60k: 30 * 60000 } });
  });

  it('sets a text box at the insets it states, on one line when told not to wrap', async () => {
    // 37625's table is a grid of labels, each in a box sized to its words with
    // no insets and told not to wrap. Read with the default tenth of an inch at
    // each side and wrapped, "London (1990)" broke in two.
    const box: PptBoxInput = {
      anchor: { x: 100, y: 100, w: 50, h: 30 },
      text: 'London (1990)',
      props: [
        [0x0081, 0],
        [0x0082, 12700],
        [0x0083, 0],
        [0x0084, 0],
        [0x0085, 2],
      ],
    };
    expect(shapeOf(box)?.text).toMatchObject({
      insetLeft: 0,
      insetTop: 1,
      insetRight: 0,
      insetBottom: 0,
      noWrap: true,
    });
    const file = PdfFile.parse(
      await Ream.parse(buildPpt([{ boxes: [box] }])).convert('pdf', { fonts }),
    );
    const runs = extractPageText(file, file.pages()[0]!).filter(
      (r) => r.text.replace(/[\s\u200b]/g, '').length > 0,
    );
    expect(runs.map((r) => r.text.trim()).join('')).toBe('London(1990)');
    expect(new Set(runs.map((r) => Math.round(r.y))).size).toBe(1);
    expect(Math.min(...runs.map((r) => r.x))).toBeCloseTo(100, 0);
  });

  it("stands a text box's lines where its anchorText says: top, middle or bottom", () => {
    // 2cade576's title is set at the foot of its box (2), 23884's segment
    // labels in the middle (1, 4) and its atmosphere label at the top on a
    // baseline (6), as LibreOffice reads them; every box stood at the top.
    const anchorOf = (anchorText?: number): unknown =>
      shapeOf({
        anchor: { x: 100, y: 100, w: 200, h: 80 },
        text: 'Segment',
        ...(anchorText !== undefined ? { props: [[0x0087, anchorText]] } : {}),
      })?.text?.anchor;
    expect([undefined, 0, 1, 2, 3, 4, 5, 6, 7, 8, 9].map(anchorOf)).toEqual([
      't',
      't',
      'ctr',
      'b',
      't',
      'ctr',
      'b',
      't',
      'b',
      't',
      'b',
    ]);
  });

  it("stands a box's text in the middle across where its anchorText is a centred kind (41246-2)", async () => {
    // msoanchorMiddleCentered (4): 41246-2's pyramid labels, left-aligned,
    // stand in the middle of their bands, as LibreOffice reads them (its
    // anchorCtr), where we set them at the left.
    const box = (anchorText: number): PptBoxInput => ({
      anchor: { x: 100, y: 100, w: 200, h: 80 },
      text: 'Economiques',
      props: [
        [0x0081, 0],
        [0x0082, 0],
        [0x0083, 0],
        [0x0084, 0],
        [0x0087, anchorText],
      ],
    });
    expect(shapeOf(box(4))?.text?.anchorCtr).toBe(true);
    expect(shapeOf(box(1))?.text?.anchorCtr).toBeUndefined();
    const span = async (anchorText: number): Promise<[number, number]> => {
      const file = PdfFile.parse(
        await Ream.parse(buildPpt([{ boxes: [box(anchorText)] }])).convert('pdf', { fonts }),
      );
      const runs = extractPageText(file, file.pages()[0]!).filter(
        (r) => r.text.replace(/[\s\u200b]/g, '').length > 0,
      );
      return [Math.min(...runs.map((r) => r.x)), Math.max(...runs.map((r) => r.endX))];
    };
    const [left] = await span(1);
    expect(left).toBeCloseTo(100, 0);
    const [from, to] = await span(4);
    expect((from + to) / 2).toBeCloseTo(200, 0);
    expect(from).toBeGreaterThan(110);
  });

  it("stands a placeholder that states no anchorText where its master's placeholder of its kind does", () => {
    // 2cade576's slide titles state none and stand at the foot of their boxes
    // as its master's title does, and 23884's in the middle, as LibreOffice
    // reads them; we stood every one at the top.
    const box = (placeholderId: number, anchorText?: number): PptBoxInput => ({
      anchor: { x: 100, y: 100, w: 200, h: 80 },
      text: 'Placeholder',
      placeholder: true,
      placeholderId,
      ...(anchorText !== undefined ? { props: [[0x0087, anchorText]] } : {}),
    });
    const anchors = readPpt(
      buildPpt(
        [
          {
            masterIndex: 0,
            boxes: [
              box(0x0d), // PT_Title
              box(0x0e), // PT_Body
              box(0x10, 0), // PT_SubTitle, its own top
              { anchor: { x: 0, y: 300, w: 100, h: 40 }, text: 'Box' },
            ],
          },
        ],
        {
          masters: [
            {
              colorScheme: [
                'FFFFFF',
                '000000',
                '808080',
                '000000',
                'BBE0E3',
                '333399',
                '009999',
                '99CC00',
              ],
              boxes: [box(0x01, 2), box(0x02, 1)], // PT_MasterTitle, PT_MasterBody
            },
          ],
        },
      ),
    )
      .doc.body.flatMap((el) => (el.kind === 'shape' ? [el.shape.text?.anchor] : []))
      .filter((a) => a !== undefined);
    expect(anchors).toEqual(['b', 'ctr', 't', 't']);
  });

  it("keeps a box's empty paragraphs, each a line as tall as its mark, and the one a final CR leaves", () => {
    // 41246-2's list keeps a gap of 8 or 10 pt between its pairs and a box set
    // at its foot ends on an empty line, as LibreOffice reads them; every empty
    // paragraph was dropped, so the pairs ran together and the words stood a
    // line lower.
    const text = 'One\r\rTwo\r';
    const box: PptBoxInput = {
      anchor: { x: 100, y: 100, w: 200, h: 120 },
      text,
      props: [[0x0087, 2]],
      charRuns: [
        { length: 4, sizePt: 18 },
        { length: 1, sizePt: 8 },
        { length: 4, sizePt: 20 },
      ],
    };
    const paras = shapeOf(box)?.text?.content ?? [];
    // Each paragraph's words, and an empty one's mark size.
    expect(
      paras.map((el) => {
        if (el.kind !== 'paragraph') return '?';
        const words = el.paragraph.runs.map((r) => r.text).join('');
        return words || el.paragraph.properties.runProperties?.fontSizePt;
      }),
    ).toEqual(['One', 8, 'Two', 20]);
  });

  it('turns a text box with its shape, about the centre of its turned box', () => {
    // 23884's axis labels are boxes turned a quarter; set level, each ran
    // across the plot it labels.
    expect(
      shapeOf({
        anchor: { x: 100, y: 100, w: 20, h: 100 },
        text: 'Normalized amplitude',
        props: [[0x0004, -90 * 65536]],
      }),
    ).toMatchObject({
      width: 100,
      height: 20,
      transform: { rotation60k: 270 * 60000 },
      float: { posH: { offsetPt: 60 }, posV: { offsetPt: 140 } },
    });
  });

  it('keeps a shaded fill running across the page the way the file says, however the shape is turned', () => {
    // 41246-2's frame: bars stood on end, turned a quarter and mirrored, each
    // fading along its length on the slide.
    const bar = shapeOf({
      anchor: { x: 0, y: 0, w: 600, h: 6 },
      shapeType: 1,
      fillColorHex: '00FFFF',
      fspFlags: 0x80,
      props: [[0x0004, -90 * 65536]],
      gradientFill: { fillType: 7, backColorHex: '000000', angleDeg: -90 },
    });
    const t = bar?.transform;
    const box = {
      width: bar!.width,
      height: bar!.height,
      rotationDeg: (t?.rotation60k ?? 0) / 60000,
      flipV: t?.flipV === true,
    };
    expect(box).toEqual({ width: 6, height: 600, rotationDeg: 90, flipV: true });
    // It runs right to left on the page, along the whole of the bar.
    const way = gradientWay(bar?.fill.gradient, box);
    expect(way.degrees).toBe(180);
    expect(way.corners).toEqual([0, 0, 1, 1]);
  });

  it('draws msosptArc as the piece of its own circle that fills its box', () => {
    // 37625's rings: from just left of the top round to the left, in a space of two
    // radii by two. The DrawingML `arc` would be a piece of the ellipse in the box.
    const ring = shapeOf({
      anchor: { x: 0, y: 0, w: 100, h: 50 },
      shapeType: 19,
      lineColorHex: '000000',
      props: [
        [0x0142, 43200],
        [0x0143, 43200],
        [0x0147, -90 * 65536],
        [0x0148, 180 * 65536],
        [0x0149, 21600],
      ],
    });
    expect(ring?.fill).toEqual({ kind: 'none' });
    const [, line] = buildShapePaths(ring!.geometry, 100, 50);
    const places = line!.segments.flatMap((c) => (c.op === 'close' ? [] : [[c.x, c.y]]));
    expect(places).toHaveLength(4);
    for (const [i, [x, y]] of [
      [50, 50],
      [100, 25],
      [50, 0],
      [0, 25],
    ].entries()) {
      expect(places[i]![0]).toBeCloseTo(x!, 6);
      expect(places[i]![1]).toBeCloseTo(y!, 6);
    }
    // One that states nothing is the quarter from the top to the right, all its box.
    const quarter = shapeOf({
      anchor: { x: 0, y: 0, w: 60, h: 40 },
      shapeType: 19,
      lineColorHex: '000000',
    });
    const [face, bow] = buildShapePaths(quarter!.geometry, 60, 40);
    expect(bow!.segments.map((c) => c.op)).toEqual(['move', 'cubic']);
    expect(bow!.segments.at(-1)).toMatchObject({ x: 60 });
    // What is filled, where it is, is the sector.
    expect(face).toMatchObject({ unstroked: true });
    expect(face!.segments.map((c) => c.op)).toEqual(['move', 'cubic', 'line', 'close']);
  });

  it('stands msosptTrapezoid on its short side, set in by its adjust handle', () => {
    // The DrawingML trapezoid stands on its long side; 41246-2's pyramid is
    // made of the binary one turned over.
    const t = shapeOf({
      anchor: { x: 0, y: 0, w: 100, h: 50 },
      shapeType: 8,
      fillColorHex: '9933FF',
      props: [[0x0147, 2700]],
    });
    expect(t?.geometry).toEqual({
      kind: 'custom',
      custom: {
        pathWidth: 21600,
        pathHeight: 21600,
        commands: [
          { cmd: 'move', x: 0, y: 0 },
          { cmd: 'line', x: 21600, y: 0 },
          { cmd: 'line', x: 18900, y: 21600 },
          { cmd: 'line', x: 2700, y: 21600 },
          { cmd: 'close' },
        ],
        evenOdd: true,
      },
    });
  });
});
