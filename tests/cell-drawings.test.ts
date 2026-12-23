// A drawing in a table cell: a chart, a group or a picture on a line of its own (§20.4.2.8
// `wp:inline`), and one anchored there (§20.4.2.3 `wp:anchor`). A chart was not drawn at
// all, and what was anchored past the line a page break cuts the row at was on no page.

import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import { buildTinyPng } from './fixtures/build-png';
import type { BodyElement } from '@/core/document-model';
import type { FlowDoc } from '@/core/ir/flow';
import type { PageItem, TextLineItem } from '@/layout/page-doc';
import { Ream } from '@/core/converter/ream';
import { FontRegistry } from '@/core/font';
import { writeHtml } from '@/html/html-writer';
import { layoutStyledDocument } from '@/layout/styled-layout';
import { readDocx } from '@/word/docx-reader';
import { writeDocx } from '@/word/docx-writer';

const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const C = 'http://schemas.openxmlformats.org/drawingml/2006/chart';
const PIC = 'http://schemas.openxmlformats.org/drawingml/2006/picture';
const WP = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
const SHAPE = 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape';
const EMU = 12700;

/** One red column on light grey, which is how the chart's frame is found. */
const CHART =
  `<c:chartSpace xmlns:c="${C}" xmlns:a="${A}"><c:chart><c:plotArea><c:barChart><c:barDir val="col"/>` +
  '<c:ser><c:idx val="0"/><c:order val="0"/><c:spPr><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></c:spPr>' +
  '<c:cat><c:strLit><c:ptCount val="1"/><c:pt idx="0"><c:v>North</c:v></c:pt></c:strLit></c:cat>' +
  '<c:val><c:numLit><c:ptCount val="1"/><c:pt idx="0"><c:v>5</c:v></c:pt></c:numLit></c:val></c:ser>' +
  '<c:axId val="1"/><c:axId val="2"/></c:barChart>' +
  '<c:catAx><c:axId val="1"/><c:delete val="0"/><c:axPos val="b"/><c:crossAx val="2"/></c:catAx>' +
  '<c:valAx><c:axId val="2"/><c:delete val="0"/><c:axPos val="l"/><c:crossAx val="1"/></c:valAx></c:plotArea></c:chart>' +
  '<c:spPr><a:solidFill><a:srgbClr val="EEEEEE"/></a:solidFill></c:spPr></c:chartSpace>';

const chart = `<c:chart xmlns:c="${C}" r:id="rId8"/>`;
const picture = `<pic:pic xmlns:pic="${PIC}"><pic:blipFill><a:blip r:embed="rId9"/></pic:blipFill></pic:pic>`;
const box =
  `<wps:wsp xmlns:wps="${SHAPE}"><wps:cNvSpPr/><wps:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>` +
  '<a:solidFill><a:srgbClr val="EEEEEE"/></a:solidFill></wps:spPr><wps:bodyPr/></wps:wsp>';

const graphic = (uri: string, inside: string) =>
  `<a:graphic xmlns:a="${A}"><a:graphicData uri="${uri}">${inside}</a:graphicData></a:graphic>`;
/** A drawing of 100 × `height` points alone in its paragraph. */
const inline = (height: number, uri: string, inside: string, pPr = '') =>
  `<w:p>${pPr}<w:r><w:drawing><wp:inline xmlns:wp="${WP}"><wp:extent cx="${100 * EMU}" cy="${height * EMU}"/>` +
  `<wp:docPr id="2" name="Drawing" descr="Sales"/>${graphic(uri, inside)}</wp:inline></w:drawing></w:r></w:p>`;
/** The same anchored 20pt into the cell and 10pt down, before the words. */
const anchored = (text: string, uri: string, inside: string) =>
  `<w:p><w:r><w:drawing><wp:anchor xmlns:wp="${WP}" behindDoc="0" layoutInCell="1">` +
  `<wp:positionH relativeFrom="column"><wp:posOffset>${20 * EMU}</wp:posOffset></wp:positionH>` +
  `<wp:positionV relativeFrom="paragraph"><wp:posOffset>${10 * EMU}</wp:posOffset></wp:positionV>` +
  `<wp:extent cx="${100 * EMU}" cy="${60 * EMU}"/><wp:wrapNone/><wp:docPr id="3" name="Drawing"/>` +
  `${graphic(uri, inside)}</wp:anchor></w:drawing></w:r><w:r><w:t>${text}</w:t></w:r></w:p>`;

const said = (text: string) => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;
const lines = (count: number, word: string) =>
  Array.from({ length: count }, (_, i) => said(`${word}${i + 1}`)).join('');
/** A table of cells 200pt wide with no margins, so that a cell's text starts at its edge. */
const table = (cells: ReadonlyArray<string>, tcPr = '') =>
  '<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/><w:tblLayout w:type="fixed"/>' +
  '<w:tblCellMar><w:left w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar></w:tblPr>' +
  `<w:tblGrid>${cells.map(() => '<w:gridCol w:w="4000"/>').join('')}</w:tblGrid><w:tr>` +
  cells
    .map((c) => `<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/>${tcPr}</w:tcPr>${c}</w:tc>`)
    .join('') +
  '</w:tr></w:tbl>';

const docx = (body: string) =>
  buildDocxFromBody(body, {
    charts: { rId8: CHART },
    images: {
      rId9: {
        extension: 'png',
        contentType: 'image/png',
        bytes: buildTinyPng(4, 4, [0, 0, 255, 255]),
      },
    },
  });
const read = (body: string): FlowDoc => readDocx(docx(body)).doc;

const FONTS = {
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
  bold: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Bold.ttf')),
};
const pages = (body: string): ReadonlyArray<ReadonlyArray<PageItem>> => {
  const doc = read(body);
  return layoutStyledDocument(doc.body, {
    ...doc,
    registry: FontRegistry.fromBytes(FONTS),
  }).pages.map((page) => page.commands);
};

const isWords = (item: PageItem, text: string): item is TextLineItem =>
  item.type === 'line' && item.line.tokens.some((t) => t.kind === 'text' && t.text === text);
const words = (items: ReadonlyArray<PageItem>, text: string) =>
  items.find((i): i is TextLineItem => isWords(i, text))!;
/** The drawing's box, down from the page's top. */
const frame = (items: ReadonlyArray<PageItem>) => {
  for (const item of items) {
    if (item.type === 'image') {
      return { left: item.x, top: item.y, foot: item.y + item.height };
    }
    if (item.type === 'line') {
      const token = item.line.tokens.find((t) => t.kind === 'image');
      if (token?.kind !== 'image') continue;
      return { left: item.originX, top: item.baselineY - token.heightPt, foot: item.baselineY };
    }
    if (item.type === 'shape' && item.shape.fillColorHex === 'EEEEEE') {
      const [sx, , , sy, dx, dy] = item.shape.transform;
      const corners = item.shape.paths[0]!.segments.flatMap((s) =>
        s.op === 'move' || s.op === 'line' ? [{ x: s.x * sx + dx, y: s.y * sy + dy }] : [],
      );
      const ys = corners.map((c) => c.y);
      return {
        left: Math.min(...corners.map((c) => c.x)),
        top: Math.min(...ys),
        foot: Math.max(...ys),
      };
    }
  }
  return undefined;
};

const kinds: ReadonlyArray<readonly [string, string, string]> = [
  ['a chart', C, chart],
  ['a shape', SHAPE, box],
  ['a picture', PIC, picture],
];

describe('a drawing on a line of its own in a table cell', () => {
  it.each(kinds)('%s stands between the words before and after it', (_, uri, inside) => {
    const items = pages(table([said('Over') + inline(80, uri, inside) + said('Under')]))[0]!;
    const { left, top, foot } = frame(items)!;
    expect(foot - top).toBeCloseTo(80, 1);
    expect(left).toBeCloseTo(words(items, 'Over').originX, 1);
    expect(words(items, 'Over').baselineY).toBeLessThan(top);
    expect(words(items, 'Under').baselineY).toBeGreaterThan(foot);
    expect(words(items, 'Under').baselineY).toBeLessThan(foot + 16);
  });

  it.each(kinds)('%s alone in its cell gives the row its height', (_, uri, inside) => {
    const items = pages(table([inline(80, uri, inside), said('Beside')]) + said('After'))[0]!;
    const { top, foot } = frame(items)!;
    expect(foot - top).toBeCloseTo(80, 1);
    expect(words(items, 'After').baselineY).toBeGreaterThan(foot);
    expect(words(items, 'After').baselineY).toBeLessThan(foot + 16);
  });

  it.each(kinds)('%s is centred where its paragraph is', (_, uri, inside) => {
    const centre = '<w:pPr><w:jc w:val="center"/></w:pPr>';
    const items = pages(table([inline(80, uri, inside, centre), said('Beside')]))[0]!;
    // 100pt in a cell of 200pt, the next cell's words at that cell's edge.
    expect(words(items, 'Beside').originX - frame(items)!.left).toBeCloseTo(150, 1);
  });

  it.each(kinds)('%s stands upright in a turned cell', (_, uri, inside) => {
    const turned = '<w:textDirection w:val="btLr"/>';
    const row = table([inline(80, uri, inside) + said('Turned')], turned);
    expect(frame(pages(row)[0]!)).toBeDefined();
  });

  // The row is taller than the 648pt a page has, and the drawing falls on its foot.
  it.each(kinds)('%s goes whole to the page the row is carried onto', (_, uri, inside) => {
    const cell = lines(30, 'over') + inline(300, uri, inside) + lines(3, 'under');
    const [first, second] = pages(table([cell, said('Beside')]));
    expect(words(first!, 'over30')).toBeDefined();
    expect(frame(first!)).toBeUndefined();
    const { top, foot } = frame(second!)!;
    expect(foot - top).toBeCloseTo(300, 1);
    expect(words(second!, 'under1').baselineY).toBeGreaterThan(foot);
  });
});

describe('a drawing anchored in a table cell', () => {
  it.each(kinds)('%s stands where its anchor says, taking no room', (_, uri, inside) => {
    const items = pages(table([said('Over') + anchored('Here', uri, inside) + said('Under')]))[0]!;
    const { left, top } = frame(items)!;
    const here = words(items, 'Here');
    expect(left).toBeCloseTo(here.originX + 20, 1);
    expect(top).toBeGreaterThan(words(items, 'Over').baselineY + 10);
    expect(words(items, 'Under').baselineY - here.baselineY).toBeCloseTo(
      here.baselineY - words(items, 'Over').baselineY,
      1,
    );
  });

  it.each(kinds)('%s is on the page its paragraph is carried onto', (_, uri, inside) => {
    const cell = lines(60, 'over') + anchored('Here', uri, inside) + lines(2, 'under');
    const [first, second] = pages(table([cell]));
    expect(words(first!, 'Here')).toBeUndefined();
    expect(frame(first!)).toBeUndefined();
    const { left, top } = frame(second!)!;
    const here = words(second!, 'Here');
    expect(left).toBeCloseTo(here.originX + 20, 1);
    expect(Math.abs(top - here.baselineY)).toBeLessThan(12);
  });

  it.each(kinds)('%s is drawn in a turned cell', (_, uri, inside) => {
    const turned = '<w:textDirection w:val="btLr"/>';
    const items = pages(table([anchored('Turned', uri, inside)], turned))[0]!;
    expect(frame(items)).toBeDefined();
  });
});

describe('a chart in a table cell, written back', () => {
  const kindsOf = (body: ReadonlyArray<BodyElement>): Array<string> =>
    body.flatMap((el) =>
      el.kind === 'table'
        ? el.table.rows.flatMap((r) =>
            r.cells.flatMap((c) => [`cell(${kindsOf(c.content).join(' ')})`]),
          )
        : [el.kind],
    );
  const body = table([
    said('Over') + inline(80, C, chart) + said('Under'),
    inline(80, C, chart),
    anchored('Here', C, chart),
  ]);

  it('is in its cell again in a .docx', () => {
    const doc = read(body);
    const written = writeDocx(doc);
    expect(written.losses).toEqual([]);
    const again = readDocx(written.bytes).doc;
    expect(kindsOf(again.body)).toEqual(kindsOf(doc.body));
    expect(kindsOf(again.body).join(' ').match(/chart/gu)).toHaveLength(3);
    expect([...again.charts!.values()].every((c) => c.series[0]?.values[0] === 5)).toBe(true);
  });

  it('is in the cell in HTML', () => {
    const html = new TextDecoder().decode(writeHtml(read(body)).bytes);
    expect(html.match(/<td.*?<\/td>/gsu)!.filter((td) => td.includes('<svg'))).toHaveLength(3);
  });
});

describe('a chart in a table cell of a tagged PDF', () => {
  it('is a Figure in the text of its cell', async () => {
    const ream = Ream.parse(docx(table([said('Over') + inline(80, C, chart) + said('Under')])));
    const bytes = await ream.convert('pdf', {
      fonts: FONTS,
      tagged: true,
      compress: false,
    } as never);
    const pdf = new TextDecoder('latin1').decode(bytes);
    const parent =
      /\/S \/Figure[^>]*?\/P (\d+) 0 R/u.exec(pdf) ?? /\/P (\d+) 0 R[^>]*?\/S \/Figure/u.exec(pdf);
    expect(parent).not.toBeNull();
    const objectAt = (id: string): string =>
      new RegExp(`\\n${id} 0 obj\\s*<<[^]*?endobj`, 'u').exec(pdf)![0];
    // It stands in a line of the cell's text, which is one P.
    const line = objectAt(parent![1]!);
    expect(line).toContain('/S /P');
    const cell = objectAt(/\/P (\d+) 0 R/u.exec(line)![1]!);
    expect(cell).toContain('/S /TD');
    expect(cell.match(/\d+ 0 R/gu)!.length).toBe(2); // its row and that P
    // Its alternative text is the drawing's own, "Sales" in UTF-16.
    expect(pdf).toContain('/Alt <FEFF00530061006C00650073>');
  });
});
