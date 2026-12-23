// §20.5.2.17 — a chart among the shapes of a group: a graphic frame beside the shapes,
// at its own place in the group's space.

import { readFileSync } from 'node:fs';

import { unzipSync, zipSync } from 'fflate';
import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import { buildTinyPng } from './fixtures/build-png';
import { buildPptx } from './fixtures/build-pptx';
import { buildXlsx } from './fixtures/build-xlsx';
import type { BodyElement, ShapeBlock } from '@/core/document-model';
import type { FlowDoc } from '@/core/ir/flow';
import type { ShapeItem, TextLineItem } from '@/layout/page-doc';
import { Ream } from '@/core/converter/ream';
import { framedChart } from '@/core/document-model/chart-frame';
import { FontRegistry } from '@/core/font';
import { writeHtml } from '@/html/html-writer';
import { layoutStyledDocument } from '@/layout/styled-layout';
import { readDocx } from '@/word/docx-reader';
import { writeDocx } from '@/word/docx-writer';

const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const C = 'http://schemas.openxmlformats.org/drawingml/2006/chart';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const WP = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
const OFFICE = 'http://schemas.microsoft.com/office/word/2010';
const EMU = 12700;
const encode = (s: string) => new TextEncoder().encode(s);

/** One red column, the chart filled light grey so that its frame can be found. */
const CHART =
  `<c:chartSpace xmlns:c="${C}" xmlns:a="${A}"><c:chart><c:plotArea><c:barChart><c:barDir val="col"/>` +
  '<c:ser><c:idx val="0"/><c:order val="0"/><c:spPr><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></c:spPr>' +
  '<c:cat><c:strLit><c:ptCount val="1"/><c:pt idx="0"><c:v>North</c:v></c:pt></c:strLit></c:cat>' +
  '<c:val><c:numLit><c:ptCount val="1"/><c:pt idx="0"><c:v>5</c:v></c:pt></c:numLit></c:val></c:ser>' +
  '<c:axId val="1"/><c:axId val="2"/></c:barChart>' +
  '<c:catAx><c:axId val="1"/><c:delete val="0"/><c:axPos val="b"/><c:crossAx val="2"/></c:catAx>' +
  '<c:valAx><c:axId val="2"/><c:delete val="0"/><c:axPos val="l"/><c:crossAx val="1"/></c:valAx></c:plotArea></c:chart>' +
  '<c:spPr><a:solidFill><a:srgbClr val="EEEEEE"/></a:solidFill></c:spPr></c:chartSpace>';

const graphic =
  `<a:graphic xmlns:a="${A}"><a:graphicData uri="${C}">` +
  `<c:chart xmlns:c="${C}" xmlns:r="${R}" r:id="rId8"/></a:graphicData></a:graphic>`;

/** `a:off` and `a:ext`, in points. */
const at = (x: number, y: number, w: number, h: number, tag = '') =>
  `<a:${tag ? 'chOff' : 'off'} x="${x * EMU}" y="${y * EMU}"/><a:${tag ? 'chExt' : 'ext'} cx="${w * EMU}" cy="${h * EMU}"/>`;

/** A 300 × 200pt group written at twice its size, from (100, −60): a chart, then a caption. */
const wordGroup = (frame: string, inside = '') =>
  `<w:p><w:r><w:drawing><wp:inline xmlns:wp="${WP}"><wp:extent cx="${300 * EMU}" cy="${200 * EMU}"/>` +
  `<wp:docPr id="1" name="Group 1"/><a:graphic xmlns:a="${A}"><a:graphicData uri="${OFFICE}/wordprocessingGroup">` +
  `<wpg:wgp xmlns:wpg="${OFFICE}/wordprocessingGroup" xmlns:wps="${OFFICE}/wordprocessingShape"><wpg:cNvGrpSpPr/>` +
  `<wpg:grpSpPr><a:xfrm>${at(0, 0, 300, 200)}${at(100, -60, 600, 400, 'ch')}</a:xfrm></wpg:grpSpPr>${inside}` +
  `<wpg:graphicFrame><wpg:cNvPr id="5" name="Chart 5" descr="Sales"/><wpg:cNvFrPr/><wpg:xfrm>${frame}</wpg:xfrm>` +
  `${graphic}</wpg:graphicFrame>` +
  `<wps:wsp><wps:cNvPr id="6" name="Text Box 6"/><wps:cNvSpPr txBox="1"/><wps:spPr><a:xfrm>${at(100, 300, 600, 40)}</a:xfrm>` +
  '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr><wps:txbx><w:txbxContent><w:p><w:r><w:t>Caption</w:t></w:r></w:p>' +
  '</w:txbxContent></wps:txbx><wps:bodyPr lIns="0" tIns="0" rIns="0" bIns="0"/></wps:wsp>' +
  '</wpg:wgp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>';

const FONTS = {
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
  bold: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Bold.ttf')),
};
const layout = (doc: FlowDoc) =>
  layoutStyledDocument(doc.body, {
    ...doc,
    registry: FontRegistry.fromBytes(FONTS),
  });

const shapes = (body: ReadonlyArray<BodyElement>): Array<ShapeBlock> =>
  body.flatMap((el) => (el.kind === 'shape' ? [el.shape] : []));

const read = (bytes: Uint8Array): FlowDoc => readDocx(bytes).doc;

describe('a chart in a group of a .docx', () => {
  const doc = read(
    buildDocxFromBody(wordGroup(at(120, -40, 500, 300)), { charts: { rId8: CHART } }),
  );

  it('is a member at its place in the group', () => {
    const [group] = shapes(doc.body);
    const [chart, caption] = group!.children!;
    expect([chart!.xPt, chart!.yPt, chart!.shape.width, chart!.shape.height]).toEqual([
      10, 10, 250, 150,
    ]);
    expect(framedChart(chart!.shape)).toMatchObject({ width: 250, height: 150, altText: 'Sales' });
    expect(doc.charts?.get(framedChart(chart!.shape)!.chartRelId)?.series[0]?.values).toEqual([5]);
    expect(caption!.yPt).toBe(180);
    expect(framedChart(caption!.shape)).toBeUndefined();
  });

  it('is drawn there, its words with it', () => {
    const items = layout(doc).pages[0]!.commands;
    const words = items.filter((i): i is TextLineItem => i.type === 'line');
    const said = (text: string) =>
      words.find((i) => i.line.tokens.some((t) => t.kind === 'text' && t.text === text))!;
    const caption = said('Caption');
    const ground = items.find(
      (i): i is ShapeItem => i.type === 'shape' && i.shape.fillColorHex === 'EEEEEE',
    )!;
    // The caption is at the group's left edge and 180pt under its top; the chart
    // is 10pt in from both, and 150pt tall.
    const [, , , , left, foot] = ground.shape.transform;
    expect(left).toBeCloseTo(caption.originX + 10, 1);
    const line = caption.baselineY - foot;
    expect(line).toBeGreaterThan(20);
    expect(line).toBeLessThan(20 + 14);
    expect(said('North').baselineY).toBeLessThan(foot);
  });

  it('is written back as a chart in a group', () => {
    const { bytes, losses } = writeDocx(doc);
    expect(losses.filter((l) => l.severity === 'dropped')).toEqual([]);
    const xml = new TextDecoder().decode(unzipSync(bytes)['word/document.xml']);
    expect(xml).toContain('<wpg:graphicFrame>');
    const again = read(bytes);
    const [chart, caption] = shapes(again.body)[0]!.children!;
    expect([chart!.xPt, chart!.yPt, chart!.shape.width, chart!.shape.height]).toEqual([
      10, 10, 250, 150,
    ]);
    expect(framedChart(chart!.shape)?.altText).toBe('Sales');
    expect(again.charts?.size).toBe(1);
    expect(caption!.yPt).toBe(180);
  });

  it('is drawn in HTML', () => {
    expect(new TextDecoder().decode(writeHtml(doc).bytes)).toContain('North');
  });
});

describe('a chart in a group on a sheet', () => {
  /** A drawing of one 400 × 300pt group, its space twice as large and from (50, 50). */
  const drawing = (members: string) =>
    `<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="${A}">` +
    `<xdr:absoluteAnchor><xdr:pos x="${20 * EMU}" y="${30 * EMU}"/><xdr:ext cx="${400 * EMU}" cy="${300 * EMU}"/>` +
    '<xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id="2" name="Group 1"/><xdr:cNvGrpSpPr/></xdr:nvGrpSpPr>' +
    `<xdr:grpSpPr><a:xfrm>${at(0, 0, 400, 300)}${at(50, 50, 800, 600, 'ch')}</a:xfrm></xdr:grpSpPr>${members}` +
    '</xdr:grpSp><xdr:clientData/></xdr:absoluteAnchor></xdr:wsDr>';
  const named = (id: number, more = '') => `<xdr:cNvPr id="${id}" name="Object ${id}"${more}/>`;
  const frame = (box: string, more = '') =>
    `<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr>${named(3, more)}<xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>` +
    `<xdr:xfrm>${box}</xdr:xfrm>${graphic.replace('rId8', 'rId1')}</xdr:graphicFrame>`;
  const picture = (box: string) =>
    `<xdr:pic><xdr:nvPicPr>${named(4)}<xdr:cNvPicPr/></xdr:nvPicPr><xdr:blipFill><a:blip xmlns:r="${R}" r:embed="rId2"/>` +
    `<a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr><a:xfrm rot="5400000">${box}</a:xfrm>` +
    '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic>';
  const box = (box: string) =>
    `<xdr:sp><xdr:nvSpPr>${named(5)}<xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr><a:xfrm>${box}</a:xfrm>` +
    '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="00FF00"/></a:solidFill></xdr:spPr></xdr:sp>';

  const book = (members: string) => {
    const parts = unzipSync(buildXlsx({ rows: [['x']], sheetChart: { chartXml: CHART } }));
    parts['xl/drawings/drawing1.xml'] = encode(drawing(members));
    parts['xl/drawings/_rels/drawing1.xml.rels'] = encode(
      new TextDecoder()
        .decode(parts['xl/drawings/_rels/drawing1.xml.rels'])
        .replace(
          '</Relationships>',
          `<Relationship Id="rId2" Type="${R}/image" Target="../media/image1.png"/></Relationships>`,
        ),
    );
    parts['xl/media/image1.png'] = new Uint8Array(buildTinyPng(4, 4, [0, 0, 255, 255]));
    return Ream.parse(zipSync(parts)).flow;
  };
  /** What stands over the grid, in the order it is painted. */
  const drawn = (flow: FlowDoc) =>
    flow.body
      .flatMap((el) => (el.kind === 'table' ? (el.table.overlay?.drawings ?? []) : [el]))
      .flatMap((el): Array<ReturnType<typeof boxOf> & { readonly kind: string }> => {
        if (el.kind === 'chart') return [{ kind: el.kind, ...boxOf(el.chart) }];
        if (el.kind === 'image') return [{ kind: el.kind, ...boxOf(el.image) }];
        return el.kind === 'shape' ? [{ kind: el.kind, ...boxOf(el.shape) }] : [];
      });

  it('stands at its place in the group, over and under the shapes as written', () => {
    const flow = book(
      box(at(50, 50, 800, 600)) +
        frame(at(90, 70, 600, 400)) +
        picture(at(250, 450, 100, 40)) +
        box(at(450, 90, 200, 100)),
    );
    expect(drawn(flow)).toEqual([
      { kind: 'shape', x: 20, y: 30, w: 400, h: 300 },
      { kind: 'chart', x: 40, y: 40, w: 300, h: 200 },
      { kind: 'image', x: 120, y: 230, w: 50, h: 20 },
      { kind: 'shape', x: 220, y: 50, w: 100, h: 50 },
    ]);
  });

  it('stands at its place in a group in the group', () => {
    const inner =
      `<xdr:grpSp><xdr:nvGrpSpPr>${named(6)}<xdr:cNvGrpSpPr/></xdr:nvGrpSpPr><xdr:grpSpPr><a:xfrm>` +
      `${at(250, 150, 400, 400)}${at(0, 0, 100, 100, 'ch')}</a:xfrm></xdr:grpSpPr>${frame(at(10, 20, 50, 60))}</xdr:grpSp>`;
    expect(drawn(book(inner))).toEqual([{ kind: 'chart', x: 140, y: 120, w: 100, h: 120 }]);
  });

  it('is left out where it says it is hidden', () => {
    expect(drawn(book(frame(at(90, 70, 600, 400), ' hidden="1"')))).toEqual([]);
  });
});

/** An anchored block's corner and size, in whole points. */
function boxOf(el: {
  readonly float?: {
    readonly posH?: { readonly offsetPt?: number };
    readonly posV?: { readonly offsetPt?: number };
  };
  readonly width: number;
  readonly height: number;
}) {
  const near = (v: number | undefined) => Math.round((v ?? NaN) * 100) / 100;
  return {
    x: near(el.float?.posH?.offsetPt),
    y: near(el.float?.posV?.offsetPt),
    w: near(el.width),
    h: near(el.height),
  };
}

it('a chart in a group on a slide stands at its place in the group', () => {
  const flow = Ream.parse(
    buildPptx(
      [
        '<p:grpSp><p:nvGrpSpPr><p:cNvPr id="2" name="Group 1"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>' +
          `<p:grpSpPr><a:xfrm>${at(100, 100, 400, 300)}${at(0, 0, 800, 600, 'ch')}</a:xfrm></p:grpSpPr>` +
          `<p:graphicFrame><p:xfrm>${at(40, 20, 600, 400)}</p:xfrm>${graphic}</p:graphicFrame></p:grpSp>`,
      ],
      {
        media: { 'ppt/charts/chart1.xml': encode(CHART) },
        slideRels: [`<Relationship Id="rId8" Type="${R}/chart" Target="../charts/chart1.xml"/>`],
      },
    ),
  ).flow;
  const charts = flow.body.flatMap((el) => (el.kind === 'chart' ? [boxOf(el.chart)] : []));
  expect(charts).toEqual([{ x: 120, y: 110, w: 300, h: 200 }]);
});

describe('a chart in a text box', () => {
  it('stands at the top of it, and the words after it under its foot', () => {
    const doc = read(
      buildDocxFromBody(
        `<w:p><w:r><w:drawing><wp:inline xmlns:wp="${WP}"><wp:extent cx="${300 * EMU}" cy="${300 * EMU}"/>` +
          `<wp:docPr id="1" name="Box"/><a:graphic xmlns:a="${A}"><a:graphicData uri="${OFFICE}/wordprocessingShape">` +
          `<wps:wsp xmlns:wps="${OFFICE}/wordprocessingShape"><wps:cNvSpPr txBox="1"/><wps:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>` +
          '<a:solidFill><a:srgbClr val="00FF00"/></a:solidFill></wps:spPr><wps:txbx><w:txbxContent>' +
          `<w:p><w:r><w:drawing><wp:inline><wp:extent cx="${200 * EMU}" cy="${100 * EMU}"/><wp:docPr id="2" name="Chart"/>` +
          `${graphic}</wp:inline></w:drawing></w:r></w:p><w:p><w:r><w:t>After</w:t></w:r></w:p></w:txbxContent></wps:txbx>` +
          '<wps:bodyPr lIns="0" tIns="0" rIns="0" bIns="0"/></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>',
        { charts: { rId8: CHART } },
      ),
    );
    const items = layout(doc).pages[0]!.commands;
    const foot = (hex: string) =>
      items.find((i): i is ShapeItem => i.type === 'shape' && i.shape.fillColorHex === hex)!.shape
        .transform[5];
    const after = items.find(
      (i): i is TextLineItem =>
        i.type === 'line' && i.line.tokens.some((t) => t.kind === 'text' && t.text === 'After'),
    )!;
    // The box is 300pt tall, the chart 100pt.
    expect(foot('EEEEEE')).toBeCloseTo(foot('00FF00') - 200, 1);
    expect(after.baselineY - foot('EEEEEE')).toBeLessThan(14);
    expect(after.baselineY).toBeGreaterThan(foot('EEEEEE'));
  });
});

describe('a drawing on a line of its own', () => {
  // §17.3.1.33 — 278/240 lines and 8pt after, as Word's template has them.
  const spaced = '<w:pPr><w:spacing w:after="160" w:line="278" w:lineRule="auto"/></w:pPr>';
  const said = (text: string) => `<w:p>${spaced}<w:r><w:t>${text}</w:t></w:r></w:p>`;
  const inline = (height: number, uri: string, inside: string) =>
    `<w:p>${spaced}<w:r><w:drawing><wp:inline xmlns:wp="${WP}"><wp:extent cx="${200 * EMU}" cy="${height * EMU}"/>` +
    `<wp:docPr id="2" name="Drawing"/><a:graphic xmlns:a="${A}"><a:graphicData uri="${uri}">${inside}</a:graphicData></a:graphic>` +
    '</wp:inline></w:drawing></w:r></w:p>';
  const PIC = 'http://schemas.openxmlformats.org/drawingml/2006/picture';
  const picture = `<pic:pic xmlns:pic="${PIC}"><pic:blipFill><a:blip r:embed="rId9"/></pic:blipFill></pic:pic>`;
  const chart = `<c:chart xmlns:c="${C}" r:id="rId8"/>`;
  const box = (hex: string, content: string) =>
    `<wps:wsp xmlns:wps="${OFFICE}/wordprocessingShape"><wps:cNvSpPr txBox="1"/><wps:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>` +
    `<a:solidFill><a:srgbClr val="${hex}"/></a:solidFill></wps:spPr><wps:txbx><w:txbxContent>${content}</w:txbxContent></wps:txbx>` +
    '<wps:bodyPr lIns="0" tIns="0" rIns="0" bIns="0"/></wps:wsp>';
  const SHAPE = `${OFFICE}/wordprocessingShape`;
  const empty = '<w:p/>';
  const png = {
    extension: 'png' as const,
    contentType: 'image/png',
    bytes: buildTinyPng(4, 4, [0, 0, 255, 255]),
  };

  /** From the words before the drawing to the words after it. */
  const apart = (body: string): number => {
    const doc = read(buildDocxFromBody(body, { charts: { rId8: CHART }, images: { rId9: png } }));
    const at = (text: string) =>
      layout(doc).pages[0]!.commands.find(
        (i): i is TextLineItem =>
          i.type === 'line' && i.line.tokens.some((t) => t.kind === 'text' && t.text === text),
      )!.baselineY;
    return at('After') - at('Before');
  };
  const alone = apart(said('Before') + said('After'));

  // Word sets the next line the drawing's height further down, 8pt after it and
  // what the extra 38/240 of the paragraph's own line is: 95.28 for a 60pt picture
  // and 155.28 for a 120pt chart in a text box, as for a group in the body (grp1).
  it.each([
    ['a picture', PIC, picture],
    ['a chart', C, chart],
    ['a text box', SHAPE, box('00FF00', empty)],
  ])('%s takes its height and one paragraph’s spacing, in the body and in a text box', (...of) => {
    const [, uri, inside] = of;
    const body = said('Before') + inline(100, uri, inside) + said('After');
    const inBody = apart(body);
    const extra = inBody - alone - 100 - 8;
    expect(extra).toBeGreaterThan(1.5);
    expect(extra).toBeLessThan(3);
    expect(apart(inline(300, SHAPE, box('0000FF', body)))).toBeCloseTo(inBody, 3);
  });
});

it('a canvas of shapes is brought to the size of its frame at every depth, once', () => {
  // §20.3 — 400 × 200pt of space from (50, 100), in a frame of 200 × 100pt.
  const shape = (box: string) =>
    `<a:sp><a:nvSpPr><a:cNvPr id="3" name=""/><a:cNvSpPr/></a:nvSpPr><a:spPr><a:xfrm>${box}</a:xfrm>` +
    '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></a:spPr></a:sp>';
  const space = (box: string) =>
    '<a:nvGrpSpPr><a:cNvPr id="0" name=""/><a:cNvGrpSpPr/></a:nvGrpSpPr>' +
    `<a:grpSpPr><a:xfrm>${box}${at(50, 100, 400, 200, 'ch')}</a:xfrm></a:grpSpPr>`;
  const LC = 'http://schemas.openxmlformats.org/drawingml/2006/lockedCanvas';
  const doc = read(
    buildDocxFromBody(
      `<w:p><w:r><w:drawing><wp:inline xmlns:wp="${WP}"><wp:extent cx="${200 * EMU}" cy="${100 * EMU}"/>` +
        `<wp:docPr id="1" name="Canvas"/><a:graphic xmlns:a="${A}"><a:graphicData uri="${LC}">` +
        `<lc:lockedCanvas xmlns:lc="${LC}">${space(at(0, 0, 400, 200))}${shape(at(90, 120, 40, 60))}` +
        `<a:grpSp>${space(at(50, 100, 400, 200))}${shape(at(250, 200, 100, 80))}</a:grpSp></lc:lockedCanvas>` +
        '</a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>',
    ),
  );
  const [first, group] = shapes(doc.body)[0]!.children!;
  const box = (m: NonNullable<ShapeBlock['children']>[number]) =>
    [m.xPt, m.yPt, m.shape.width, m.shape.height].map((v) => Math.round(v * 100) / 100);
  expect(box(first!)).toEqual([20, 10, 20, 30]);
  expect(box(group!)).toEqual([0, 0, 200, 100]);
  expect(box(group!.shape.children![0]!)).toEqual([100, 50, 50, 40]);
});
