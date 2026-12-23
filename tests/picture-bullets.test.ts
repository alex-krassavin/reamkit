// A paragraph led by a picture: ECMA-376 §21.1.2.4.2 `a:buBlip` in a slide's
// text, its layout and its master, in a sheet's shape and in a diagram, and the
// records PowerPoint 2000 keeps it in ([MS-PPT] BlipCollection9Container,
// TextMasterStyle9Atom, StyleTextProp9Atom, OutlineTextProps9Container).

import { describe, expect, it } from 'vitest';

import { buildTinyPng } from './fixtures/build-png';
import { buildPpt } from './fixtures/build-ppt';
import { buildPptx } from './fixtures/build-pptx';
import { buildXlsx } from './fixtures/build-xlsx';
import { sheetDrawings } from './fixtures/sheet-drawings';
import type { BuildPptxLayoutMaster } from './fixtures/build-pptx';
import type { BuildPptOptions, PptProps9, PptSlideInput } from './fixtures/build-ppt';
import type { BodyElement, Paragraph } from '@/core/document-model';
import type { ResourceStore } from '@/core/ir';
import type { PdfImage } from '@/pdf-reader/images';

import { Ream } from '@/core/converter/ream';
import { PdfFile } from '@/pdf-reader/document';
import { collectPageImages } from '@/pdf-reader/images';
import { extractPageText } from '@/pdf-reader/text';
import { readPpt } from '@/pptx/ppt/ppt-reader';
import { readPptx } from '@/pptx/pptx-reader';

const RED = buildTinyPng(8, 4, [255, 0, 0, 255]);
const GREEN = buildTinyPng(4, 4, [0, 255, 0, 255]);
const BLUE = buildTinyPng(4, 4, [0, 0, 255, 255]);
const COLORS = new Map([
  [RED, 'red'],
  [GREEN, 'green'],
  [BLUE, 'blue'],
]);

const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const image = (id: string, name: string): string =>
  `<Relationship Id="${id}" Type="${R}/image" Target="../media/${name}.png"/>`;
const media = {
  'ppt/media/red.png': RED,
  'ppt/media/green.png': GREEN,
  'ppt/media/blue.png': BLUE,
};

const blip = (id = 'rId9'): string => `<a:buBlip><a:blip r:embed="${id}"/></a:buBlip>`;
const HANGING = 'marL="342900" indent="-342900"'; // 27 points
const paragraph = (pPr: string, words = 'Words', size = 2800): string =>
  `<a:p>${pPr}<a:r><a:rPr lang="en-US" sz="${size}"/><a:t>${words}</a:t></a:r></a:p>`;
const box = (paragraphs: string, placeholder = '', bodyPr = '<a:bodyPr/>'): string =>
  `<p:sp><p:nvSpPr><p:cNvPr id="5" name="Body"/><p:cNvSpPr/><p:nvPr>${placeholder}</p:nvPr></p:nvSpPr>` +
  `<p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="7315200" cy="3657600"/></a:xfrm>` +
  `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>` +
  `<p:txBody>${bodyPr}<a:lstStyle/>${paragraphs}</p:txBody></p:sp>`;
const deck = (
  paragraphs: string,
  layoutMaster?: BuildPptxLayoutMaster,
  placeholder = '',
): Uint8Array =>
  buildPptx([box(paragraphs, placeholder)], {
    media,
    slideRels: [image('rId9', 'red')],
    ...(layoutMaster ? { layoutMaster } : {}),
  });

/** The paragraph an empty page is held by. */
const isAnchor = ({ runs }: Paragraph): boolean => runs.every((r) => r.text === '\u200B');
/** What leads a paragraph: the picture's color and size in points, or the character. */
const leads = (p: Paragraph, resources: ResourceStore): unknown => {
  const [first] = p.runs;
  if (first?.listMarker !== true) return undefined;
  if (!first.inlineImage) return first.text.trim();
  const { resource, width, height } = first.inlineImage;
  const bytes = resources.get(resource!)!;
  const color = COLORS.get([...COLORS.keys()].find((b) => same(b, bytes))!);
  return [color, +width.toFixed(2), +height.toFixed(2)];
};
const same = (a: Uint8Array, b: Uint8Array): boolean =>
  a.length === b.length && a.every((v, i) => v === b[i]);
const bullets = (body: ReadonlyArray<BodyElement>, resources: ResourceStore): Array<unknown> =>
  body.flatMap((el) =>
    el.kind === 'paragraph'
      ? isAnchor(el.paragraph)
        ? []
        : [leads(el.paragraph, resources)]
      : el.kind === 'shape' && el.shape.text
        ? bullets(el.shape.text.content, resources)
        : el.kind === 'table'
          ? el.table.rows.flatMap((r) => r.cells.flatMap((c) => bullets(c.content, resources)))
          : [],
  );
const slideBullets = (bytes: Uint8Array): Array<unknown> => {
  const { flow } = Ream.parse(bytes);
  return bullets(flow.body, flow.resources);
};

describe('a picture bullet of a slide', () => {
  it('is 0.7 of the size of the words it leads, by buSzPct, and keeps its proportions', () => {
    const size = (pct: string): string => `<a:pPr ${HANGING}>${pct}${blip()}</a:pPr>`;
    const bytes = deck(
      paragraph(size('')) + paragraph(size('<a:buSzPct val="50000"/>')) + paragraph('<a:pPr/>'),
    );
    expect(slideBullets(bytes)).toEqual([['red', 39.2, 19.6], ['red', 19.6, 9.8], undefined]);
  });

  it('is named by a relationship of the part that states it', () => {
    // The slide, its layout and its master name three pictures by one id.
    const styles = (level: string): string =>
      `<p:txStyles><p:bodyStyle><a:lvl1pPr ${HANGING}><a:buNone/></a:lvl1pPr>` +
      `<a:lvl2pPr ${HANGING}>${level}</a:lvl2pPr></p:bodyStyle></p:txStyles>`;
    const layoutMaster = {
      layoutSpTree: box('<a:p/>', '<p:ph type="body" idx="1"/>').replace(
        '<a:lstStyle/>',
        `<a:lstStyle><a:lvl1pPr ${HANGING}>${blip()}</a:lvl1pPr></a:lstStyle>`,
      ),
      layoutRels: image('rId9', 'green'),
      masterRels: image('rId9', 'blue'),
      txStyles: styles(blip()),
    };
    const text =
      paragraph('<a:pPr/>', 'By the layout') +
      paragraph('<a:pPr lvl="1"/>', 'By the master') +
      paragraph(`<a:pPr>${blip()}</a:pPr>`, 'Its own') +
      paragraph('<a:pPr><a:buNone/></a:pPr>', 'None') +
      paragraph('<a:pPr><a:buChar char="–"/></a:pPr>', 'A dash');
    const bytes = deck(text, layoutMaster, '<p:ph type="body" idx="1"/>');
    expect(slideBullets(bytes)).toEqual([
      ['green', 19.6, 19.6],
      ['blue', 19.6, 19.6],
      ['red', 39.2, 19.6],
      undefined,
      '–',
    ]);
  });

  it('is a dot, and a loss, where its picture cannot be read', () => {
    const { doc, losses } = readPptx(
      deck(paragraph(`<a:pPr ${HANGING}>${blip('rId77')}</a:pPr>`).repeat(2)),
    );
    expect(bullets(doc.body, doc.resources)).toEqual(['•', '•']);
    expect(losses).toEqual([
      {
        severity: 'degraded',
        feature: 'images',
        detail: 'the picture of a bullet cannot be read, and a dot is drawn in its place',
        where: 'slide 1',
      },
    ]);
    expect(readPptx(deck(paragraph(`<a:pPr ${HANGING}>${blip()}</a:pPr>`))).losses).toEqual([]);
    // One that leads no text of the slide is no loss of it.
    const level = `<a:lvl1pPr ${HANGING}>${blip()}</a:lvl1pPr>`;
    const unused = { txStyles: `<p:txStyles><p:bodyStyle>${level}</p:bodyStyle></p:txStyles>` };
    expect(readPptx(deck(paragraph('<a:pPr/>'), unused)).losses).toEqual([]);
  });

  it('leads the text of a table cell too', () => {
    const cell = `<a:tc><a:txBody><a:bodyPr/><a:lstStyle/>${paragraph(`<a:pPr ${HANGING}>${blip()}</a:pPr>`)}</a:txBody><a:tcPr/></a:tc>`;
    const table =
      `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="6" name="T"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>` +
      `<p:xfrm><a:off x="914400" y="914400"/><a:ext cx="3657600" cy="914400"/></p:xfrm>` +
      `<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr/>` +
      `<a:tblGrid><a:gridCol w="3657600"/></a:tblGrid><a:tr h="914400">${cell}</a:tr></a:tbl></a:graphicData></a:graphic></p:graphicFrame>`;
    const bytes = buildPptx([table], { media, slideRels: [image('rId9', 'red')] });
    expect(slideBullets(bytes)).toEqual([['red', 39.2, 19.6]]);
  });
});

describe('a picture bullet on the page', () => {
  interface Page {
    readonly images: ReadonlyArray<PdfImage>;
    readonly words: ReadonlyArray<{ x: number; y: number; text: string }>;
  }
  const page = async (bytes: Uint8Array): Promise<Page> => {
    const file = PdfFile.parse(await Ream.parse(bytes).convert('pdf'));
    const [first] = file.pages();
    return {
      images: collectPageImages(file, first!).images,
      words: extractPageText(file, first!).filter((w) => w.text !== '\u200B'),
    };
  };

  it('stands on the baseline at the start of the line, and its words where they hang', async () => {
    const pPr = `<a:pPr ${HANGING}><a:buSzPct val="50000"/>${blip()}</a:pPr>`;
    const { images, words } = await page(deck(paragraph(pPr)));
    const left = 72 + 7.2;
    expect(images).toHaveLength(1);
    expect(images[0]!.x).toBeCloseTo(left, 1);
    expect(images[0]!.heightPt).toBeCloseTo(9.8, 1);
    expect(words[0]!.text).toBe('Words');
    expect(words[0]!.x).toBeCloseTo(left + 27, 1);
    expect(images[0]!.y).toBeCloseTo(words[0]!.y, 1);
  });

  it('leaves the lines as high as a character does, even one larger than they are', async () => {
    const size = '<a:buSzPct val="400000"/>';
    const lines = async (bullet: string): Promise<ReadonlyArray<number>> => {
      const pPr = `<a:pPr ${HANGING}>${size}${bullet}</a:pPr>`;
      const { words } = await page(deck(paragraph(pPr, 'Words', 1200).repeat(3)));
      return words.filter((w) => w.text === 'Words').map((w) => +w.y.toFixed(1));
    };
    const [first, second, third] = await lines(blip());
    expect(first! - second!).toBeCloseTo(14.6, 0);
    expect(second! - third!).toBeCloseTo(first! - second!, 1);
  });

  it('stands at the right of a line that runs right to left', async () => {
    const pPr = `<a:pPr marR="342900" indent="-342900" algn="r" rtl="1"><a:buSzPct val="50000"/>${blip()}</a:pPr>`;
    const { images, words } = await page(deck(paragraph(pPr, 'שלום')));
    const right = 72 + 576 - 7.2;
    expect(images[0]!.x + images[0]!.widthPt).toBeCloseTo(right, 0);
    expect(Math.max(...words.map((w) => w.x))).toBeLessThan(right - 27);
  });
});

it('a picture bullet leads the text of a shape in a sheet', () => {
  const cell = (col: number, row: number): string =>
    `<xdr:col>${col}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${row}</xdr:row><xdr:rowOff>0</xdr:rowOff>`;
  const shape =
    `<xdr:twoCellAnchor><xdr:from>${cell(3, 0)}</xdr:from><xdr:to>${cell(8, 12)}</xdr:to>` +
    '<xdr:sp><xdr:nvSpPr><xdr:cNvPr id="4" name="Box"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr>' +
    '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr><xdr:txBody><a:bodyPr/>' +
    `${paragraph(`<a:pPr ${HANGING}>${blip('rId1')}</a:pPr>`)}</xdr:txBody></xdr:sp><xdr:clientData/></xdr:twoCellAnchor>`;
  const { flow } = Ream.parse(
    buildXlsx({
      sheets: [{ name: 'S', rows: [['a']] }],
      sheetImage: { pngBytes: RED, anchorsAfter: shape },
    }),
  );
  expect(bullets(sheetDrawings(flow.body), flow.resources)).toEqual([['red', 39.2, 19.6]]);
});

describe('a picture bullet of a .ppt', () => {
  const NONE = 0xffff;
  const style = {
    textType: 1,
    sizesPt: [28, 20],
    paragraphs: [0, 1].map(() => ({ hasBullet: true, bulletChar: 0x2022 })),
  };
  const colorScheme = Array<string>(8).fill('000000');
  const read = (
    slide: PptSlideInput,
    levels: ReadonlyArray<PptProps9> = [],
    options: BuildPptOptions = {},
  ): ReturnType<typeof readPpt> =>
    readPpt(
      buildPpt([{ masterIndex: 0, ...slide }], {
        bulletPictures: [RED, GREEN],
        masters: [{ colorScheme, textStyles: [style], textStyles9: { 1: levels } }],
        ...options,
      }),
    );
  const led = (...args: Parameters<typeof read>): Array<unknown> => {
    const { doc } = read(...args);
    return bullets(doc.body, doc.resources);
  };
  const text = 'One\rTwo\rThree';
  const inline = { text, textType: 1, paraRuns: [{ length: 8 }, { length: 5, level: 1 }] };

  it('is the one its master states at its level, and none from the level above', () => {
    expect(led(inline, [{ blipRef: 0 }, {}])).toEqual([
      ['red', 39.2, 19.6],
      ['red', 39.2, 19.6],
      '•',
    ]);
    expect(led(inline, [{}, { blipRef: 1 }])).toEqual(['•', '•', ['green', 14, 14]]);
    expect(led(inline, [{ blipRef: NONE }, { blipRef: 1 }])).toEqual(['•', '•', ['green', 14, 14]]);
  });

  it('is there where the paragraph states a character of its own, and not where it states no bullet', () => {
    const paraRuns = [
      { length: 4, hasBullet: true, bulletChar: 0x2013, bulletSize: 50 },
      { length: 9, hasBullet: false },
    ];
    expect(led({ ...inline, paraRuns }, [{ blipRef: 0 }])).toEqual([
      ['red', 19.6, 9.8],
      undefined,
      undefined,
    ]);
  });

  it('is the text’s own by the entry its first run names, in the shape’s tags', () => {
    const anchor = { x: 1, y: 1, w: 6, h: 4 };
    const charRuns = [4, 4, 5].map((length, i) => ({ length, sizePt: 20, pp9rt: i }));
    const paraRuns = [{ length: 13, hasBullet: true, bulletChar: 0x2022 }];
    const own = (props9: ReadonlyArray<PptProps9>, runs = charRuns): Array<unknown> =>
      led({ boxes: [{ anchor, text, charRuns: runs, paraRuns, props9 }] });
    expect(own([{ blipRef: 1 }, {}, { blipRef: 0 }])).toEqual([
      ['green', 14, 14],
      '•',
      ['red', 28, 14],
    ]);
    // An entry whose place is not the next stretch's number is for no text.
    const last = charRuns.map((r) => ({ ...r, pp9rt: 2 }));
    expect(own([{ blipRef: 0 }, { blipRef: 0 }, { blipRef: 1 }], last)).toEqual(
      [0, 0, 0].map(() => ['green', 14, 14]),
    );
    // Stated as none, it is not its master's.
    expect(own([{ blipRef: NONE }, {}, { blipRef: 0 }])).toEqual(['•', '•', ['red', 28, 14]]);
  });

  it('is found for a text of the slide list by the slide and the text’s place', () => {
    const slide = {
      outlineTexts: [
        { textType: 0, text: 'Title' },
        { textType: 1, text: 'One\rTwo' },
      ],
      outlineProps9: { 1: [{ blipRef: 1 }] },
    };
    expect(led(slide)).toEqual([undefined, ['green', 19.6, 19.6], ['green', 19.6, 19.6]]);
  });

  it('is a dot, and a loss, where the deck does not hold it, and so are numbers', () => {
    const details = (levels: ReadonlyArray<PptProps9>): ReadonlyArray<string> =>
      read(inline, levels)
        .losses.map((l) => l.detail)
        .filter((d) => /bullet/u.test(d));
    expect(led(inline, [{ blipRef: 7 }])).toEqual(['•', '•', '•']);
    expect(details([{ blipRef: 7 }])).toEqual([
      'the picture of a bullet cannot be read, and a dot is drawn in its place',
    ]);
    expect(details([{ blipRef: NONE, numbered: true }])).toEqual([
      'paragraphs numbered automatically show their bullet and no number',
    ]);
    expect(details([{ blipRef: 0, numbered: false }])).toEqual([]);
  });
});
