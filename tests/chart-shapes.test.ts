// `c:userShapes` — what an author draws over a chart, on top of all it draws and in
// its frame: read the same way in .docx, .pptx and .xlsx, from a part of its own.

import { readFileSync } from 'node:fs';

import { unzipSync, zipSync } from 'fflate';
import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import { buildTinyPng } from './fixtures/build-png';
import { buildPptx } from './fixtures/build-pptx';
import { buildXlsx } from './fixtures/build-xlsx';
import type { Chart } from '@/core/document-model';
import type { FlowDoc } from '@/core/ir/flow';
import type { PageItem } from '@/layout/page-doc';
import { FontRegistry } from '@/core/font';
import { chartShapesAt } from '@/core/document-model/chart-frame';
import { Ream } from '@/index';
import { layoutStyledDocument } from '@/layout/styled-layout';

const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const C = 'http://schemas.openxmlformats.org/drawingml/2006/chart';
const CDR = 'http://schemas.openxmlformats.org/drawingml/2006/chartDrawing';
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PACKAGE_REL = 'http://schemas.openxmlformats.org/package/2006/relationships';
const encode = (s: string) => new TextEncoder().encode(s);
const decode = (b: Uint8Array): string => new TextDecoder().decode(b);
const EMU = 12700;
const FONTS = {
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
};

const CHART =
  `<c:chartSpace xmlns:c="${C}" xmlns:a="${A}"><c:chart><c:plotArea><c:barChart><c:barDir val="col"/>` +
  '<c:ser><c:idx val="0"/><c:order val="0"/><c:cat><c:strLit><c:ptCount val="1"/><c:pt idx="0"><c:v>North</c:v></c:pt></c:strLit></c:cat>' +
  '<c:val><c:numLit><c:ptCount val="1"/><c:pt idx="0"><c:v>5</c:v></c:pt></c:numLit></c:val></c:ser>' +
  '<c:axId val="1"/><c:axId val="2"/></c:barChart>' +
  '<c:catAx><c:axId val="1"/><c:delete val="0"/><c:axPos val="b"/><c:crossAx val="2"/></c:catAx>' +
  '<c:valAx><c:axId val="2"/><c:delete val="0"/><c:axPos val="l"/><c:crossAx val="1"/></c:valAx></c:plotArea></c:chart></c:chartSpace>';

/** The chart's frame in each file, in points. */
const WIDTH = 400;
const HEIGHT = 200;
const EXTENT = `cx="${WIDTH * EMU}" cy="${HEIGHT * EMU}"`;
const GRAPHIC =
  `<a:graphic xmlns:a="${A}"><a:graphicData uri="${C}">` +
  `<c:chart xmlns:c="${C}" xmlns:r="${REL}" r:id="rId8"/></a:graphicData></a:graphic>`;
const FILES = {
  docx: () =>
    buildDocxFromBody(
      '<w:p><w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing">' +
        `<wp:extent ${EXTENT}/><wp:docPr id="1" name="Chart 1"/>${GRAPHIC}</wp:inline></w:drawing></w:r></w:p>`,
      { charts: { rId8: CHART } },
    ),
  pptx: () =>
    buildPptx(
      [
        `<p:graphicFrame><p:xfrm><a:off x="0" y="0"/><a:ext ${EXTENT}/></p:xfrm>${GRAPHIC}</p:graphicFrame>`,
      ],
      {
        media: { 'ppt/charts/chart1.xml': encode(CHART) },
        slideRels: [`<Relationship Id="rId8" Type="${REL}/chart" Target="../charts/chart1.xml"/>`],
      },
    ),
  xlsx: () => buildXlsx({ rows: [['x']], sheetChart: { chartXml: CHART } }),
};
type Format = keyof typeof FILES;

/** The file with shapes over its chart. */
const over = (format: Format, shapes: string): Uint8Array => {
  const parts = unzipSync(FILES[format]());
  const chart = Object.keys(parts).find((name) => /charts\/chart\d*\.xml$/.test(name))!;
  const folder = chart.replace(/charts\/.*/, '');
  const rels = (name: string): string =>
    name.replace(/([^/]+)$/, (_all, file: string) => `_rels/${file}.rels`);
  const part = `${folder}drawings/drawing9.xml`;
  parts[rels(chart)] = encode(
    `<Relationships xmlns="${PACKAGE_REL}"><Relationship Id="rId1" Type="${REL}/chartUserShapes" Target="../drawings/drawing9.xml"/></Relationships>`,
  );
  parts[part] = encode(
    `<c:userShapes xmlns:c="${C}" xmlns:cdr="${CDR}" xmlns:a="${A}" xmlns:r="${REL}">${shapes}</c:userShapes>`,
  );
  parts[rels(part)] = encode(
    `<Relationships xmlns="${PACKAGE_REL}"><Relationship Id="rId1" Type="${REL}/image" Target="../media/over.png"/></Relationships>`,
  );
  parts[`${folder}media/over.png`] = new Uint8Array(buildTinyPng(4, 4, [255, 0, 0, 255]));
  return zipSync(parts);
};

const corner = (tag: string, x: number, y: number): string =>
  `<cdr:${tag}><cdr:x>${x}</cdr:x><cdr:y>${y}</cdr:y></cdr:${tag}>`;
type Box = readonly [x: number, y: number, w: number, h: number];
/** An object anchored to shares of the frame, which is 400 × 200 pt. */
const at = ([x, y, w, h]: Box, object: string): string =>
  `<cdr:relSizeAnchor>${corner('from', x / WIDTH, y / HEIGHT)}${corner('to', (x + w) / WIDTH, (y + h) / HEIGHT)}${object}</cdr:relSizeAnchor>`;
const xfrm = ([x, y, w, h]: Box, turn = ''): string =>
  `<a:xfrm${turn}><a:off x="${x * EMU}" y="${y * EMU}"/><a:ext cx="${w * EMU}" cy="${h * EMU}"/></a:xfrm>`;
const solid = (hex: string): string => `<a:solidFill><a:srgbClr val="${hex}"/></a:solidFill>`;
const words = (text: string): string =>
  `<cdr:txBody><a:bodyPr/><a:p><a:r><a:rPr sz="900"/><a:t>${text}</a:t></a:r></a:p></cdr:txBody>`;
const named = (kind: string, more = ''): string =>
  `<cdr:nv${kind}Pr><cdr:cNvPr id="2" name="One"${more}/></cdr:nv${kind}Pr>`;
const rect = (box: Box, look: string, text = '', turn = '', preset = 'rect'): string =>
  `<cdr:sp>${named('Sp')}<cdr:spPr>${xfrm(box, turn)}<a:prstGeom prst="${preset}"><a:avLst/></a:prstGeom>${look}</cdr:spPr>${text}</cdr:sp>`;

const BOX: Box = [100, 50, 80, 40];
const NOTE = at(BOX, rect(BOX, solid('FFCC00'), words('Best month')));

const chartOf = (flow: FlowDoc): Chart => [...flow.charts!.values()][0]!;
/** Each shape over the chart of a file, in its frame of 400 × 200 pt. */
const placed = (shapes: string, format: Format = 'pptx') =>
  chartShapesAt(chartOf(Ream.parse(over(format, shapes)).flow), WIDTH, HEIGHT).map((child) => ({
    shape: child.shape,
    box: [child.xPt, child.yPt, child.shape.width, child.shape.height].map(
      (v) => Math.round(v * 100) / 100,
    ),
  }));
const itemsOf = async (file: Uint8Array): Promise<ReadonlyArray<PageItem>> => {
  const { flow } = Ream.parse(file);
  const doc = await layoutStyledDocument(flow.body, {
    ...flow,
    registry: FontRegistry.fromBytes(FONTS),
  });
  return doc.pages[0]!.commands;
};
const wordsOf = (item: PageItem): string =>
  item.type === 'line'
    ? item.line.tokens
        .map((t) => ('text' in t && typeof t.text === 'string' ? t.text : ''))
        .join('')
    : '';

describe('the shapes drawn over a chart', () => {
  for (const format of Object.keys(FILES) as ReadonlyArray<Format>) {
    it(`are read in a .${format}, words and all, and nothing is said to be lost`, () => {
      const { flow, losses } = Ream.parse(over(format, NOTE));
      const [only, ...rest] = chartOf(flow).shapesOver!;
      expect(rest).toEqual([]);
      expect(only).toMatchObject({ x: 0.25, y: 0.25 });
      expect(only!.width).toBeCloseTo(0.2, 6);
      expect(only!.height).toBeCloseTo(0.2, 6);
      expect(only!.shape.fill).toEqual({ kind: 'solid', colorHex: 'FFCC00' });
      expect(JSON.stringify(only!.shape.text)).toContain('Best month');
      expect(losses).toEqual([]);
      expect(chartOf(Ream.parse(FILES[format]()).flow).shapesOver).toBeUndefined();
    });
  }

  it('stand where they are anchored, at the size the chart is drawn at', () => {
    const { flow } = Ream.parse(over('pptx', NOTE));
    const [half] = chartShapesAt(chartOf(flow), 200, 100);
    expect([half!.xPt, half!.yPt]).toEqual([50, 25]);
    expect(half!.shape.width).toBeCloseTo(40, 6);
    expect(half!.shape.height).toBeCloseTo(20, 6);
  });

  it('keep a size of their own where only their corner is anchored', () => {
    const own = `<cdr:absSizeAnchor>${corner('from', 0.5, 0.1)}<cdr:ext cx="${60 * EMU}" cy="${30 * EMU}"/>${rect(BOX, solid('00FF00'))}</cdr:absSizeAnchor>`;
    const chart = chartOf(Ream.parse(over('docx', own)).flow);
    for (const [w, h] of [
      [400, 200],
      [200, 100],
    ] as const) {
      const [child] = chartShapesAt(chart, w, h);
      expect([child!.xPt / w, child!.yPt / h].map((v) => Math.round(v * 100) / 100)).toEqual([
        0.5, 0.1,
      ]);
      expect([child!.shape.width, child!.shape.height]).toEqual([60, 30]);
    }
  });

  it('are lines, pictures and the members of groups too, in the order they are written', () => {
    const line: Box = [20, 100, 200, 0];
    const cxn = `<cdr:cxnSp>${named('CxnSp')}<cdr:spPr>${xfrm(line)}<a:prstGeom prst="line"/><a:ln w="12700">${solid('FF0000')}</a:ln></cdr:spPr></cdr:cxnSp>`;
    const pic = `<cdr:pic>${named('Pic')}<cdr:blipFill><a:blip r:embed="rId1"/><a:stretch><a:fillRect/></a:stretch></cdr:blipFill><cdr:spPr>${xfrm(BOX)}<a:prstGeom prst="rect"/></cdr:spPr></cdr:pic>`;
    // A space twice as wide and as high as the group: its member is halved.
    const group: Box = [200, 40, 100, 80];
    const grp =
      `<cdr:grpSp>${named('GrpSp')}<cdr:grpSpPr><a:xfrm><a:off x="${200 * EMU}" y="${40 * EMU}"/><a:ext cx="${100 * EMU}" cy="${80 * EMU}"/>` +
      `<a:chOff x="0" y="0"/><a:chExt cx="${200 * EMU}" cy="${160 * EMU}"/></a:xfrm></cdr:grpSpPr>${rect([100, 0, 40, 20], solid('0000FF'))}</cdr:grpSp>`;
    const [first, second, third, ...rest] = placed(at(line, cxn) + at(BOX, pic) + at(group, grp));
    expect(rest).toEqual([]);
    expect(first!.box).toEqual([20, 100, 200, 0]);
    expect(first!.shape.line).toMatchObject({ colorHex: 'FF0000', width: 1 });
    expect(second!.box).toEqual([100, 50, 80, 40]);
    expect(second!.shape.fill.kind).toBe('picture');
    expect(third!.box).toEqual([250, 40, 20, 10]);
    expect(third!.shape.fill.colorHex).toBe('0000FF');
  });

  it('stand in their anchor turned as they are: one a quarter turned is held lying', () => {
    // Its own frame is 40 × 80 about the centre of the box it is anchored to.
    const turned = rect([120, 30, 40, 80], solid('00FF00'), '', ' rot="5400000"');
    const [arrow] = placed(at(BOX, turned));
    expect(arrow!.box).toEqual([120, 30, 40, 80]);
    expect(arrow!.shape.transform).toEqual({ rotation60k: 5400000 });
  });

  it('are left out where they are hidden, and said to be lost where they are no shape', () => {
    const hidden = NOTE.replace('name="One"', 'name="One" hidden="1"');
    const frame = at(BOX, `<cdr:graphicFrame>${named('GraphicFrame')}</cdr:graphicFrame>`);
    const said = (shapes: string) => {
      const { flow, losses } = Ream.parse(over('docx', shapes));
      return [chartOf(flow).shapesOver?.length, losses.map((l) => l.detail)];
    };
    expect(said(hidden)).toEqual([undefined, []]);
    expect(said(frame + NOTE)).toEqual([
      1,
      ['what is drawn over a chart besides shapes and pictures is left out'],
    ]);
    const unknown = at(BOX, rect(BOX, solid('FFCC00'), '', '', 'noSuchShape'));
    expect(said(unknown)).toEqual([
      1,
      ['a shape named "noSuchShape" is not one we know: it is drawn as its box'],
    ]);
  });
});

describe('a page with shapes over its chart', () => {
  it('draws them after the chart, their words in place', async () => {
    const items = await itemsOf(over('pptx', NOTE));
    const box = items.findIndex((i) => i.type === 'shape' && i.shape.fillColorHex === 'FFCC00');
    expect(items.slice(box + 1).filter((i) => i.type === 'shape')).toEqual([]);
    expect(items.map(wordsOf)).toEqual(expect.arrayContaining(['North', 'Best month']));
    const line = items.find((i) => wordsOf(i) === 'Best month');
    expect(line?.type === 'line' && line.originX).toBeCloseTo(100 + 7.2, 1);
  });

  it('hides the words of the chart under them, as a group does', async () => {
    const cover = at([0, 0, 400, 200], rect([0, 0, 400, 200], solid('112233')));
    const items = await itemsOf(over('pptx', cover));
    const label = items.findIndex((i) => wordsOf(i) === 'North');
    const lid = items.findIndex((i) => i.type === 'shape' && i.shape.fillColorHex === '112233');
    expect(label).toBeGreaterThanOrEqual(0);
    expect(lid).toBeGreaterThan(label);
    const pictures = [items[label]!, items[lid]!].map((i) => i.pictureId);
    expect(pictures[0]).toBeDefined();
    expect(pictures[1]).toBe(pictures[0]);
  });

  it('is the same picture in HTML, and in Markdown keeps their words', async () => {
    const file = over('docx', NOTE);
    const html = decode(await Ream.parse(file).convert('html'));
    const open = 'left:100pt;top:50pt">';
    expect(html).toContain(open);
    expect(html.indexOf('Best month')).toBeGreaterThan(html.indexOf(open));
    expect(html.indexOf(open)).toBeGreaterThan(html.indexOf('North'));
    expect(decode(await Ream.parse(file).convert('md'))).toContain('Best month');
  });

  it('says so where a file it writes leaves them behind', async () => {
    for (const [from, to] of [
      ['docx', 'docx'],
      ['xlsx', 'xlsx'],
    ] as const) {
      const { losses } = await Ream.parse(over(from, NOTE)).convertWithReport(to);
      expect(losses.map((l) => l.detail).join('\n')).toContain(
        'a chart lost the shapes drawn over it',
      );
    }
  });
});
