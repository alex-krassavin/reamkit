// ECMA-376 Part 1 §17.3.1.15 `w:keepNext` and §17.3.1.14 `w:keepLines`: a
// paragraph kept with the start of the next one, or kept whole, goes to the
// next page together where the rest of this one cannot hold it.

import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import { buildDoc, buildFramePicf, buildPicf } from './fixtures/build-doc';
import { buildTinyPng } from './fixtures/build-png';
import type { DocFormatRun, DocParaFormat, DocShapeInput } from './fixtures/build-doc';
import type { FlowDoc } from '@/core/ir/flow';
import type { PageItem } from '@/layout/page-doc';
import { Ream } from '@/core/converter/ream';
import { FontRegistry } from '@/core/font';
import { OpcPackage } from '@/core/opc';
import { flowRenderOptions } from '@/core/converter/project';
import { layoutStyledDocument } from '@/layout/styled-layout';
import { readDoc } from '@/word/doc/doc-reader';
import { readDocx } from '@/word/docx-reader';
import { writeDocx } from '@/word/docx-writer';

const FONTS = {
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
  bold: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Bold.ttf')),
};

/** A paragraph of `lines` soft-broken lines, with `pPr` added to its properties. */
interface Para {
  readonly lines: number;
  readonly pPr?: string;
}

/** The paragraphs on pages of exactly five 12pt lines. */
function document(paragraphs: ReadonlyArray<Para>): Uint8Array {
  const body = paragraphs.map((p, n) => {
    const lines = Array.from({ length: p.lines }, (_, i) => `<w:t>p${n} line ${i}</w:t>`);
    return (
      `<w:p><w:pPr>${p.pPr ?? ''}<w:spacing w:line="240" w:lineRule="exact"/></w:pPr>` +
      `<w:r>${lines.join('<w:br/>')}</w:r></w:p>`
    );
  });
  return buildDocxFromBody(
    body.join('') +
      '<w:sectPr><w:pgSz w:w="8400" w:h="2640"/>' +
      '<w:pgMar w:top="720" w:right="720" w:bottom="720" w:left="720"/></w:sectPr>',
  );
}

/** The lines each page holds. */
function linesPerPage(docx: Uint8Array): Array<number> {
  const flow = Ream.parse(docx).flow;
  const laid = layoutStyledDocument(flow.body, {
    registry: FontRegistry.fromBytes(FONTS),
    ...flowRenderOptions(flow),
  });
  return laid.pages.map((page) => page.commands.filter((c) => c.type === 'line').length);
}

const KEEP_NEXT = '<w:keepNext/>';
const KEEP_LINES = '<w:keepLines/>';
const NO_WIDOWS = '<w:widowControl w:val="0"/>';

describe('a paragraph kept with the next (§17.3.1.15)', () => {
  it('goes to the next page with the paragraph it is kept with', () => {
    // A heading after three lines, then three lines its widow control keeps
    // together: they go to the next page, and the heading goes with them.
    expect(linesPerPage(document([{ lines: 3 }, { lines: 1 }, { lines: 3 }]))).toEqual([4, 3]);
    expect(
      linesPerPage(document([{ lines: 3 }, { lines: 1, pPr: KEEP_NEXT }, { lines: 3 }])),
    ).toEqual([3, 4]);
  });

  it('takes a chain of them along, and as much of the next as its widow control keeps', () => {
    const heading = { lines: 1, pPr: KEEP_NEXT };
    expect(linesPerPage(document([{ lines: 3 }, heading, heading, { lines: 2 }]))).toEqual([3, 4]);
  });

  it('decides a chain at its head, and moves one no page holds, as Word does', () => {
    // Word and LibreOffice alike: six headings kept with a two-line paragraph
    // stand where they begin a page and break where it runs out; after a
    // line of text they move to the next page first.
    const heading = { lines: 1, pPr: KEEP_NEXT };
    const chain = Array.from({ length: 6 }, () => heading);
    expect(linesPerPage(document([...chain, { lines: 2 }]))).toEqual([5, 3]);
    expect(linesPerPage(document([{ lines: 1 }, ...chain, { lines: 2 }]))).toEqual([1, 5, 3]);
    // …and a paragraph kept with one its widow control keeps whole leaves a
    // page where it would fit, though the two cannot share the next.
    expect(
      linesPerPage(document([{ lines: 2 }, { lines: 3, pPr: KEEP_NEXT }, { lines: 3 }])),
    ).toEqual([2, 3, 3]);
  });
});

describe('a paragraph that keeps its lines together (§17.3.1.14)', () => {
  it('goes whole to the next page rather than break', () => {
    expect(linesPerPage(document([{ lines: 3 }, { lines: 3, pPr: NO_WIDOWS }]))).toEqual([5, 1]);
    expect(
      linesPerPage(document([{ lines: 3 }, { lines: 3, pPr: NO_WIDOWS + KEEP_LINES }])),
    ).toEqual([3, 3]);
  });

  it('moves to a page of its own before breaking where no page holds it', () => {
    // Word and LibreOffice both start it on the next page, then break it.
    expect(
      linesPerPage(document([{ lines: 1 }, { lines: 7, pPr: NO_WIDOWS + KEEP_LINES }])),
    ).toEqual([1, 5, 2]);
  });
});

// §17.3.1.15/23 — a paragraph that holds nothing but one inline drawing is
// laid out as the drawing's block, and Word for Mac still honours its break and
// keep (measured on a probe .docx and Word's own .doc of it): the picture opens
// the next page, by direct formatting or by style, and an inline shape the
// same; one kept with the next goes there with its caption, alone or as a link
// of a chain.
describe('a drawing alone in its paragraph (§17.3.1.15, §17.3.1.23)', () => {
  const PNG = buildTinyPng(2, 2, [40, 90, 200, 255]);
  const PAGE_BREAK = '<w:pageBreakBefore/>';
  const EXACT = '<w:spacing w:line="240" w:lineRule="exact"/>';
  /** A 20pt square: on a page of five 12pt lines, three lines and one fit, and no line after. */
  const SIDE_EMU = 254000;
  const inline = (graphic: string): string =>
    `<w:r><w:drawing><wp:inline><wp:extent cx="${SIDE_EMU}" cy="${SIDE_EMU}"/>` +
    `<wp:docPr id="1" name="Drawing"/><a:graphic>${graphic}</a:graphic></wp:inline></w:drawing></w:r>`;
  const PICTURE = inline(
    '<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic>' +
      '<pic:blipFill><a:blip r:embed="rId20"/></pic:blipFill>' +
      `<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${SIDE_EMU}" cy="${SIDE_EMU}"/></a:xfrm></pic:spPr>` +
      '</pic:pic></a:graphicData>',
  );
  const SHAPE = inline(
    '<a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp>' +
      `<wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${SIDE_EMU}" cy="${SIDE_EMU}"/></a:xfrm>` +
      '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="2E5AAC"/></a:solidFill>' +
      '</wps:spPr><wps:bodyPr/></wps:wsp></a:graphicData>',
  );
  const NS =
    'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" ' +
    'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ' +
    'xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" ' +
    'xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"';

  /** A line of text, or a paragraph holding one drawing; each with `pPr` added. */
  type Item =
    | { readonly line: string; readonly pPr?: string }
    | { readonly drawing: string; readonly pPr?: string };

  /** The items on pages of exactly five 12pt lines, with the styles `Keep` and `Break`. */
  function docx(items: ReadonlyArray<Item>): Uint8Array {
    const body = items.map((item) =>
      'line' in item
        ? `<w:p ${NS}><w:pPr>${item.pPr ?? ''}${EXACT}</w:pPr><w:r><w:t>${item.line}</w:t></w:r></w:p>`
        : `<w:p ${NS}><w:pPr>${item.pPr ?? ''}</w:pPr>${item.drawing}</w:p>`,
    );
    return buildDocxFromBody(
      body.join('') +
        '<w:sectPr><w:pgSz w:w="8400" w:h="2640"/>' +
        '<w:pgMar w:top="720" w:right="720" w:bottom="720" w:left="720"/></w:sectPr>',
      {
        images: { rId20: { contentType: 'image/png', bytes: PNG, extension: 'png' } },
        stylesXml:
          '<w:style w:type="paragraph" w:styleId="Keep"><w:name w:val="Keep"/><w:pPr><w:keepNext/></w:pPr></w:style>' +
          '<w:style w:type="paragraph" w:styleId="Break"><w:name w:val="Break"/><w:pPr><w:pageBreakBefore/></w:pPr></w:style>',
      },
    );
  }

  /** Each page's lines (L), pictures (P) and shapes (S), in the order drawn. */
  function pages(bytes: Uint8Array): Array<string> {
    const flow = Ream.parse(bytes).flow;
    const laid = layoutStyledDocument(flow.body, {
      registry: FontRegistry.fromBytes(FONTS),
      ...flowRenderOptions(flow),
    });
    const mark = { line: 'L', image: 'P', shape: 'S' } as Record<string, string>;
    // The line a drawing stands on is no line of text.
    const drawn = (c: PageItem): boolean =>
      c.type !== 'line' || c.line.tokens.every((t) => t.kind !== 'image');
    return laid.pages.map((page) =>
      page.commands
        .filter(drawn)
        .map((c) => mark[c.type] ?? '')
        .join(''),
    );
  }

  const lines = (n: number): Array<Item> =>
    Array.from({ length: n }, (_, i) => ({ line: `l${i}` }));

  it('opens the next page where its paragraph breaks to one', () => {
    const tail = { line: 'after' };
    expect(pages(docx([...lines(1), { drawing: PICTURE }, tail]))).toEqual(['LPL']);
    expect(pages(docx([...lines(1), { drawing: PICTURE, pPr: PAGE_BREAK }, tail]))).toEqual([
      'L',
      'PL',
    ]);
    const byStyle = '<w:pStyle w:val="Break"/>';
    expect(pages(docx([...lines(1), { drawing: PICTURE, pPr: byStyle }, tail]))).toEqual([
      'L',
      'PL',
    ]);
    expect(pages(docx([...lines(1), { drawing: SHAPE, pPr: PAGE_BREAK }, tail]))).toEqual([
      'L',
      'SL',
    ]);
    // …and a page a w:br has just opened is not left blank for it.
    const broken = { line: 'l0</w:t><w:br w:type="page"/><w:t>' };
    expect(pages(docx([broken, { drawing: PICTURE, pPr: PAGE_BREAK }, tail]))).toEqual(['L', 'PL']);
  });

  it('goes to the next page with what it keeps with, alone or in a chain', () => {
    const caption = { line: 'caption' };
    expect(pages(docx([...lines(3), { drawing: PICTURE }, caption]))).toEqual(['LLLP', 'L']);
    expect(pages(docx([...lines(3), { drawing: PICTURE, pPr: KEEP_NEXT }, caption]))).toEqual([
      'LLL',
      'PL',
    ]);
    const byStyle = '<w:pStyle w:val="Keep"/>';
    expect(pages(docx([...lines(3), { drawing: PICTURE, pPr: byStyle }, caption]))).toEqual([
      'LLL',
      'PL',
    ]);
    expect(pages(docx([...lines(3), { drawing: SHAPE, pPr: KEEP_NEXT }, caption]))).toEqual([
      'LLL',
      'SL',
    ]);
    const lead = { line: 'lead', pPr: KEEP_NEXT };
    expect(pages(docx([...lines(2), lead, { drawing: PICTURE, pPr: KEEP_NEXT }, caption]))).toEqual(
      ['LL', 'LPL'],
    );
  });

  /**
   * A .doc of 12pt lines, one-character pictures (`\x01`) and shapes set in
   * line as Word saves them (a SHAPE field round the anchor, then the picture
   * frame that stands in for it), on pages of five such lines.
   */
  function doc(
    paragraphs: ReadonlyArray<
      { readonly picture?: true; readonly shape?: true } & Omit<DocParaFormat, 'length'>
    >,
  ): Uint8Array {
    const PIC = String.fromCharCode(0x01);
    const FIELD = `\x13 SHAPE  \\* MERGEFORMAT \x14\x08`;
    const picf = buildPicf(PNG, 400, 400);
    let text = '';
    const formatRuns: Array<DocFormatRun> = [];
    const paraRuns: Array<DocParaFormat> = [];
    const shapes: Array<DocShapeInput> = [];
    for (const [i, { picture, shape, ...format }] of paragraphs.entries()) {
      if (shape) {
        shapes.push({
          cp: text.length + FIELD.length - 1,
          rectTwips: [0, 0, 400, 400],
          type: 1,
          props: [
            [0x0390, 3],
            [0x0392, 3],
          ],
          fspaFlags: (2 << 1) | (2 << 3) | (3 << 5),
        });
        formatRuns.push(
          { length: FIELD.length },
          { length: 1, picOffset: picf.length },
          { length: 2 },
        );
        paraRuns.push({ length: FIELD.length + 3, ...format });
        text += `${FIELD}${PIC}\x15\r`;
        continue;
      }
      const words = picture ? PIC : `p${i}`;
      text += `${words}\r`;
      formatRuns.push(picture ? { length: 1, picOffset: 0 } : { length: words.length }, {
        length: 1,
      });
      paraRuns.push({
        length: words.length + 1,
        ...(picture ? {} : { lineSpacing: { dyaLine: -240 } }),
        ...format,
      });
    }
    const data = new Uint8Array([...picf, ...buildFramePicf(400, 400)]);
    return buildDoc([{ text, compressed: false }], {
      formatRuns,
      paraRuns,
      data,
      shapes,
      sections: [
        {
          length: text.length,
          pageSizeTwips: { width: 8400, height: 2640 },
          marginsTwips: { left: 720, right: 720, top: 720, bottom: 720 },
        },
      ],
    });
  }

  it('does both in a .doc, from the paragraph’s sprms', () => {
    expect(pages(doc([{}, { picture: true }, {}]))).toEqual(['LPL']);
    expect(pages(doc([{}, { picture: true, pageBreakBefore: true }, {}]))).toEqual(['L', 'PL']);
    expect(pages(doc([{}, {}, {}, { picture: true }, {}]))).toEqual(['LLLP', 'L']);
    expect(pages(doc([{}, {}, {}, { picture: true, keepNext: true }, {}]))).toEqual(['LLL', 'PL']);
  });

  it('does both for a shape a .doc sets in line, which takes its height on the page', () => {
    // Its 20pt and two lines fill the page after a line: read as the float its
    // anchor states, the shape took no room, and was left on the page before
    // its paragraph's break.
    expect(pages(doc([{}, { shape: true }, {}, {}, {}]))).toEqual(['LSLL', 'L']);
    expect(pages(doc([{}, { shape: true, pageBreakBefore: true }, {}]))).toEqual(['L', 'SL']);
    expect(pages(doc([{}, {}, {}, { shape: true, keepNext: true }, {}]))).toEqual(['LLL', 'SL']);
  });
});

describe('keeping, read and written', () => {
  it('travels through a .docx from the paragraph or its style', () => {
    const source = buildDocxFromBody(
      '<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>Title</w:t></w:r></w:p>' +
        '<w:p><w:pPr><w:keepLines/></w:pPr><w:r><w:t>Kept</w:t></w:r></w:p>' +
        '<w:p><w:r><w:t>Plain</w:t></w:r></w:p>',
      {
        stylesXml:
          '<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/>' +
          '<w:pPr><w:keepNext/><w:keepLines/></w:pPr></w:style>',
      },
    );
    const keeps = (doc: FlowDoc): Array<[boolean | undefined, boolean | undefined]> =>
      doc.body.map((el) =>
        el.kind === 'paragraph'
          ? [el.paragraph.properties.keepNext, el.paragraph.properties.keepLines]
          : [undefined, undefined],
      );
    const flow = readDocx(source).doc;
    expect(keeps(flow)).toEqual([
      [true, true],
      [false, true],
      [false, false],
    ]);
    const written = writeDocx(flow).bytes;
    const body = new TextDecoder().decode(OpcPackage.open(written).getMainDocument().data);
    expect(body).toContain('<w:pPr><w:keepNext/><w:keepLines/>');
    expect(keeps(readDocx(written).doc)).toEqual(keeps(flow));
  });

  it('is read from a .doc paragraph’s sprms', () => {
    const doc = readDoc(
      buildDoc([{ text: 'Head\rBody\r', compressed: false }], {
        paraRuns: [{ length: 5, keepNext: true, keepLines: true }, { length: 5 }],
      }),
    ).doc;
    const [head, body] = doc.body.flatMap((el) => (el.kind === 'paragraph' ? [el] : []));
    expect(head?.paragraph.properties.keepNext).toBe(true);
    expect(head?.paragraph.properties.keepLines).toBe(true);
    expect(body?.paragraph.properties.keepNext).toBe(false);
  });
});
