// §21.2.2.197 `c:spPr` — what the parts of a chart are filled with beyond one
// opaque colour: §20.1.8.33 `a:gradFill`, §20.1.8.14 `a:blipFill`, a colour one
// sees through, and §20.1.8.44 `a:noFill`; and in an .xls its GelFrame.

import { readFileSync } from 'node:fs';

import { strToU8 } from 'fflate';
import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import { buildTinyPng } from './fixtures/build-png';
import { buildPptx } from './fixtures/build-pptx';
import { rec } from './fixtures/build-xls';
import { chartFaults } from './fixtures/chart-schema';
import type { Chart, ShapeFill } from '@/core/document-model';
import type { ChartScene } from '@/core/drawingml/chart-geometry';
import type { ResourceId } from '@/core/ir';
import type { PageItem, ShapeItem } from '@/layout/page-doc';
import { buildChartScene } from '@/core/drawingml/chart-geometry';
import { parseChart } from '@/core/drawingml/chart-parser';
import { chartSpaceLosses, chartSpaceXml } from '@/core/drawingml/chart-serializer';
import { defaultColorResolver } from '@/core/drawingml/colors';
import { FontRegistry } from '@/core/font';
import { parseBiffChart } from '@/excel/xls/biff-chart';
import { Ream } from '@/index';
import { layoutStyledDocument } from '@/layout/styled-layout';

const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const C = 'http://schemas.openxmlformats.org/drawingml/2006/chart';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

const solid = (hex: string, more = ''): string =>
  `<a:solidFill><a:srgbClr val="${hex}">${more}</a:srgbClr></a:solidFill>`;
/** Red at the top to blue at the foot. */
const FADE =
  '<a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="FF0000"/></a:gs><a:gs pos="100000"><a:srgbClr val="0000FF"/></a:gs></a:gsLst><a:lin ang="5400000" scaled="0"/></a:gradFill>';
const PATTERN =
  '<a:pattFill prst="pct50"><a:fgClr><a:srgbClr val="000000"/></a:fgClr><a:bgClr><a:srgbClr val="FFFFFF"/></a:bgClr></a:pattFill>';
const picture = (inside = '<a:stretch><a:fillRect/></a:stretch>'): string =>
  `<a:blipFill><a:blip r:embed="rIdP"/>${inside}</a:blipFill>`;
const SEE_THROUGH = solid('00FF00', '<a:alpha val="40000"/>');
const NONE = '<a:noFill/>';

const points = (values: ReadonlyArray<number | string>): string =>
  `<c:ptCount val="${values.length}"/>` +
  values.map((v, i) => `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`).join('');
const spPr = (fill: string): string => (fill ? `<c:spPr>${fill}</c:spPr>` : '');
const STANDARD = '<c:grouping val="standard"/>';
const MARKED = '<c:marker val="1"/>';
const AXES =
  '<c:catAx><c:axId val="1"/><c:delete val="0"/><c:axPos val="b"/><c:crossAx val="2"/></c:catAx>' +
  '<c:valAx><c:axId val="2"/><c:delete val="0"/><c:axPos val="l"/><c:crossAx val="1"/></c:valAx>';
interface Look {
  readonly kind?: string;
  readonly head?: string;
  readonly ser?: string;
  readonly marker?: string;
  readonly dPts?: string;
  readonly group?: string;
  readonly plot?: string;
  readonly frame?: string;
  readonly before?: string;
  readonly legend?: boolean;
}
const xmlOf = (look: Look): string => {
  const { kind = 'barChart', head = '<c:barDir val="col"/>', ser = '', marker = '' } = look;
  const { dPts = '', group = '', plot = '', frame = '', before = '', legend } = look;
  const round = kind.startsWith('pie');
  const ids = round ? '' : '<c:axId val="1"/><c:axId val="2"/>';
  return (
    `<c:chartSpace xmlns:c="${C}" xmlns:a="${A}" xmlns:r="${R}"><c:chart>${before}<c:plotArea><c:${kind}>${head}${round ? '' : '<c:varyColors val="0"/>'}` +
    `<c:ser><c:idx val="0"/><c:order val="0"/><c:tx><c:v>One</c:v></c:tx>${spPr(ser)}${marker}${dPts}` +
    `<c:cat><c:strLit>${points(['A', 'B'])}</c:strLit></c:cat><c:val><c:numLit>${points([4, 6])}</c:numLit></c:val></c:ser>` +
    `${group}${ids}</c:${kind}>${round ? '' : AXES}${spPr(plot)}</c:plotArea>` +
    `${legend ? '<c:legend><c:legendPos val="r"/><c:overlay val="0"/></c:legend>' : ''}</c:chart>${spPr(frame)}</c:chartSpace>`
  );
};
const dPt = (idx: number, fill: string): string =>
  `<c:dPt><c:idx val="${idx}"/>${spPr(fill)}</c:dPt>`;

const PICTURE = 'picture-1' as ResourceId;
const read = (look: Look): Chart =>
  parseChart(strToU8(xmlOf(look)), defaultColorResolver, (id) =>
    id === 'rIdP' ? PICTURE : undefined,
  )!;
const measure = (text: string, sizePt: number): number => text.length * sizePt * 0.5;
const drawn = (chart: Chart): ChartScene => buildChartScene(chart, 400, 300, measure)!;
const sceneOf = (look: Look): ChartScene => drawn(read(look));
const stopsOf = (fill: ShapeFill | undefined): ReadonlyArray<string> =>
  fill?.gradient?.stops.map((s) => s.colorHex) ?? [];
const kindOf = (paint: { readonly fill?: ShapeFill } | undefined): string | undefined =>
  paint?.fill?.kind;

describe('what a chart part is filled with', () => {
  it('is read of its frame, its plot, its series, its points and its markers', () => {
    const chart = read({ ser: FADE, dPts: dPt(1, SEE_THROUGH), plot: picture(), frame: FADE });
    expect(stopsOf(chart.frameFill)).toEqual(['FF0000', '0000FF']);
    expect(chart.plotFill).toMatchObject({ kind: 'picture', imageResource: PICTURE });
    expect(stopsOf(chart.series[0]!.fill)).toEqual(['FF0000', '0000FF']);
    expect(chart.series[0]!.pointColors).toEqual([
      { idx: 1, colorHex: '99FF99', fill: { kind: 'solid', colorHex: '00FF00', alpha: 0.4 } },
    ]);
    const marker = `<c:marker><c:symbol val="square"/>${spPr(FADE)}</c:marker>`;
    const line = read({ kind: 'lineChart', head: STANDARD, group: MARKED, marker });
    expect(stopsOf(line.series[0]!.marker?.fill)).toEqual(['FF0000', '0000FF']);
  });

  it('is left out where one opaque colour is all of it', () => {
    const chart = read({ ser: solid('123456'), plot: solid('EEEEEE'), frame: solid('FFFFFF') });
    expect(chart.series[0]!.fill).toBeUndefined();
    expect(chart.series[0]!.colorHex).toBe('123456');
    expect([chart.plotFill, chart.frameFill, chart.undrawn]).toEqual([
      undefined,
      undefined,
      undefined,
    ]);
  });

  it('is not the colour of its outline, where that is all it states, but of a line', () => {
    const edge = `<a:ln w="50800">${solid('FFFFFF')}</a:ln>`;
    const plain = read({});
    for (const look of [
      { ser: edge },
      { ser: edge, kind: 'pieChart', head: '' },
      { ser: edge, kind: 'areaChart', head: STANDARD },
      { ser: edge, kind: 'radarChart', head: '<c:radarStyle val="filled"/>' },
    ]) {
      const chart = read(look);
      expect(chart.series[0]!.colorHex, look.kind).toBeUndefined();
      expect(chart.series[0]!.line, look.kind).toMatchObject({ colorHex: 'FFFFFF', widthPt: 4 });
    }
    // Its bars are filled as those of one that states nothing, and so is a point's own.
    const fills = (chart: Chart) => drawn(chart).rects.map((r) => r.fillHex);
    expect(fills(read({ ser: edge }))).toEqual(fills(plain));
    const point = read({ dPts: dPt(1, edge) });
    expect(point.series[0]!.pointColors).toBeUndefined();
    expect(fills(point)).toEqual(fills(plain));
    const line = read({ ser: edge, kind: 'lineChart', head: STANDARD, group: MARKED });
    expect(line.series[0]!.colorHex).toBe('FFFFFF');
  });

  it('is said to be lost where it is not drawn as it stands', () => {
    // A pattern in the tone its two colours come to, and a picture the file has not got.
    const even = read({ ser: PATTERN });
    expect(even.undrawn).toEqual(['evenTone']);
    expect(even.series[0]!.colorHex).toMatch(/^(7F7F7F|808080)$/);
    const missing = read({ ser: picture().replace('rIdP', 'rIdNone') });
    expect(missing.undrawn).toEqual(['pictureFill']);
    expect(missing.series[0]!.fill).toBeUndefined();
    // A picture stacked up a bar, or on a bar that has sides.
    const stacked = xmlOf({ ser: picture() }).replace(
      '<c:cat>',
      '<c:pictureOptions><c:pictureFormat val="stack"/></c:pictureOptions><c:cat>',
    );
    const imageOf = (): ResourceId => PICTURE;
    expect(parseChart(strToU8(stacked), defaultColorResolver, imageOf)!.undrawn).toEqual([
      'stretchedPicture',
    ]);
    const boxed = { kind: 'bar3DChart', before: '<c:view3D/>' };
    for (const look of [{ ser: picture() }, { dPts: dPt(0, picture()) }]) {
      expect(read({ ...boxed, ...look }).undrawn).toEqual(['stretchedPicture']);
      expect(read(look).undrawn).toBeUndefined();
    }
    // A gradient along a line.
    const ruled = read({ ser: `${solid('00AA00')}<a:ln>${FADE}</a:ln>` });
    expect(ruled.undrawn).toEqual(['evenTone']);
    expect(ruled.series[0]!.line?.colorHex).toMatch(/^(7F007F|800080|BC00BC)$/);
  });
});

describe('a part of a chart is painted with its own fill', () => {
  it('a column, its point and the key in the legend', () => {
    const scene = sceneOf({ ser: FADE, dPts: dPt(1, picture()), legend: true });
    const bars = scene.rects.filter((r) => r.h > 20);
    expect(bars.map(kindOf)).toEqual(['gradient', 'picture']);
    const key = scene.rects.find((r) => r.h <= 20);
    expect(kindOf(key)).toBe('gradient');
  });

  it('a slice, and the key of each', () => {
    const scene = sceneOf({
      kind: 'pieChart',
      head: '<c:varyColors val="1"/>',
      dPts: dPt(0, FADE) + dPt(1, solid('00AA00')),
      legend: true,
    });
    expect(scene.wedges.map(kindOf)).toEqual(['gradient', undefined]);
    expect(scene.rects.map(kindOf)).toEqual(['gradient', undefined]);
  });

  it('an area, a marker, the frame and the plot', () => {
    const area = sceneOf({
      kind: 'areaChart',
      head: STANDARD,
      ser: FADE,
      plot: SEE_THROUGH,
      frame: picture(),
    });
    expect(area.polygons!.map(kindOf)).toEqual(['gradient']);
    expect(kindOf(area.background)).toBe('picture');
    expect(area.plotBackground?.fill).toEqual({ kind: 'solid', colorHex: '00FF00', alpha: 0.4 });
    const marker = `<c:marker><c:symbol val="square"/><c:size val="9"/>${spPr(FADE)}</c:marker>`;
    const line = sceneOf({ kind: 'lineChart', head: STANDARD, group: MARKED, marker });
    const marks = line.marks ?? [];
    expect(marks.map(kindOf)).toEqual(['gradient', 'gradient']);
  });

  it('is nothing at all where the chart says so', () => {
    const scene = sceneOf({ ser: NONE, dPts: dPt(1, solid('AA0000')) });
    expect(scene.rects.map((r) => [r.fillHex, r.strokeHex])).toEqual([
      [undefined, undefined],
      ['AA0000', undefined],
    ]);
    // One that is ruled still shows its outline.
    const ruled = sceneOf({ ser: `${NONE}<a:ln w="12700">${solid('0000AA')}</a:ln>` });
    expect(ruled.rects.map((r) => [r.fillHex, r.strokeHex])).toEqual([
      [undefined, '0000AA'],
      [undefined, '0000AA'],
    ]);
  });

  it('has the faces of a 3-D column darkened with it, and a picture on its front alone', () => {
    const boxed = (ser: string): ChartScene =>
      sceneOf({
        kind: 'bar3DChart',
        before: '<c:view3D><c:rotX val="15"/><c:rotY val="20"/><c:rAngAx val="1"/></c:view3D>',
        ser,
      });
    const fade = boxed(FADE);
    const sides = (fade.polygons ?? []).filter((p) => p.fill);
    expect(sides.length).toBeGreaterThan(0);
    for (const side of sides) {
      const [from, to] = stopsOf(side.fill);
      expect(from).toMatch(/^[0-9A-E][0-9A-F]0000$/);
      expect(to).toMatch(/^0000[0-9A-E][0-9A-F]$/);
    }
    const papered = boxed(picture());
    expect(papered.rects.map(kindOf)).toEqual(['picture', 'picture']);
    const others = (papered.polygons ?? []).filter((p) => p.fillHex);
    expect(others.length).toBeGreaterThan(0);
    expect(others.every((p) => p.fill === undefined)).toBe(true);
  });
});

const FONTS = {
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
};
const EMU = 12700;
const graphic =
  `<a:graphic xmlns:a="${A}"><a:graphicData uri="${C}">` +
  `<c:chart xmlns:c="${C}" xmlns:r="${R}" r:id="rId8"/></a:graphicData></a:graphic>`;
const frameOf = (y: number): string =>
  `<p:graphicFrame><p:xfrm><a:off x="${36 * EMU}" y="${y * EMU}"/><a:ext cx="${400 * EMU}" cy="${220 * EMU}"/></p:xfrm>${graphic}</p:graphicFrame>`;
/** A deck of the chart, `copies` times over, with a picture of 30 by 20 points beside it. */
const deckOf = (look: Look, copies = 1): Uint8Array =>
  buildPptx([Array.from({ length: copies }, (_, i) => frameOf(20 + 240 * i)).join('')], {
    media: {
      'ppt/charts/chart1.xml': strToU8(xmlOf(look)),
      'ppt/charts/_rels/chart1.xml.rels': strToU8(
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
          `<Relationship Id="rIdP" Type="${R}/image" Target="../media/p.png"/></Relationships>`,
      ),
      'ppt/media/p.png': buildTinyPng(40, 20, [200, 170, 100, 255], 96),
    },
    slideRels: [`<Relationship Id="rId8" Type="${R}/chart" Target="../charts/chart1.xml"/>`],
  });
const itemsOf = async (look: Look): Promise<ReadonlyArray<PageItem>> => {
  const { flow } = Ream.parse(deckOf(look));
  const doc = await layoutStyledDocument(flow.body, {
    ...flow,
    registry: FontRegistry.fromBytes(FONTS),
  });
  return doc.pages[0]!.commands;
};
const shapesOf = (items: ReadonlyArray<PageItem>): ReadonlyArray<ShapeItem['shape']> =>
  items.flatMap((i) => (i.type === 'shape' ? [i.shape] : []));

describe('the fills of a chart on a page', () => {
  it('are the gradient, the opacity and the picture of each part', async () => {
    const items = await itemsOf({ ser: FADE, dPts: dPt(1, picture()), plot: SEE_THROUGH });
    const shapes = shapesOf(items);
    expect(shapes.filter((s) => s.fillGradient)).toHaveLength(1);
    expect(shapes.find((s) => s.fillColorHex === '00FF00')?.fillAlpha).toBe(0.4);
    const pictures = items.filter((i) => i.type === 'image');
    expect(pictures).toHaveLength(1);
    // The second column is half as high again as the first, and the picture is as large.
    expect(pictures[0]!.height).toBeGreaterThan(pictures[0]!.width);
  });

  it('are drawn in the order of the parts: a picture on a column under the next one', async () => {
    const items = await itemsOf({ ser: solid('AA0000'), frame: picture(), dPts: dPt(0, FADE) });
    const first = items.findIndex((i) => i.type === 'image');
    const column = items.findIndex((i) => i.type === 'shape' && i.shape.fillGradient !== undefined);
    expect(first).toBeGreaterThanOrEqual(0);
    expect(column).toBeGreaterThan(first);
  });
});

describe('the fills of a chart in HTML', () => {
  const htmlOf = async (look: Look, copies = 1): Promise<string> =>
    new TextDecoder().decode(await Ream.parse(deckOf(look, copies)).convert('html'));

  it('are defined beside the part, each under an id of its own on the page', async () => {
    const html = await htmlOf({ ser: FADE, dPts: dPt(1, picture()), plot: SEE_THROUGH }, 2);
    const ids = [...html.matchAll(/ id="(chart-fill-\d+)"/g)].map((m) => m[1]!);
    expect(ids).toHaveLength(4);
    expect(new Set(ids).size).toBe(4);
    for (const id of ids) expect(html.split(`url(#${id})`)).toHaveLength(2);
    expect(html).toMatch(/fill="#00FF00" fill-opacity="0.4"/);
    expect(html).toMatch(/<pattern [^>]*><svg [^>]*><image [^>]*href="data:image\/png;base64,/);
  });

  it('repeat a picture at its own size where the file says so', async () => {
    const tiled = picture('<a:tile tx="0" ty="0" sx="50000" sy="100000" flip="none" algn="tl"/>');
    // 40 by 20 pixels of 96 to the inch, half as wide.
    expect(await htmlOf({ frame: tiled })).toMatch(
      /<pattern [^>]*patternUnits="userSpaceOnUse" width="(15|14\.99\d*)" height="(15|14\.99\d*)"/,
    );
  });
});

describe('the fills of a chart written back', () => {
  const again = (chart: Chart): Chart =>
    parseChart(strToU8(chartSpaceXml(chart)), defaultColorResolver)!;

  it('are read as they were', () => {
    const marker = `<c:marker><c:symbol val="square"/>${spPr(FADE)}</c:marker>`;
    for (const look of [
      { ser: FADE, dPts: dPt(1, SEE_THROUGH), plot: SEE_THROUGH, frame: FADE },
      { ser: NONE, dPts: dPt(0, FADE) + dPt(1, NONE) },
      { kind: 'lineChart', head: STANDARD, group: MARKED, marker },
    ] satisfies ReadonlyArray<Look>) {
      const chart = read(look);
      expect(chartFaults(chartSpaceXml(chart))).toEqual([]);
      const back = again(chart);
      expect(back.frameFill).toEqual(chart.frameFill);
      expect(back.plotFill).toEqual(chart.plotFill);
      const fills = (c: Chart) => [
        c.series[0]!.fill,
        c.series[0]!.pointColors?.map((p) => p.fill),
        c.series[0]!.marker?.fill,
      ];
      expect(fills(back)).toEqual(fills(chart));
      expect(chartSpaceLosses(chart)).toEqual([]);
    }
  });

  it('lose their pictures, and say so', () => {
    const chart = read({ ser: picture() });
    expect(chartSpaceLosses(chart).map((l) => l.detail)).toEqual([
      'a chart lost the pictures that fill its parts',
    ]);
    expect(again(chart).undrawn).toBeUndefined();
  });

  it('go through a document', () => {
    const drawing =
      '<w:p><w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing">' +
      `<wp:extent cx="5486400" cy="3200400"/><wp:docPr id="1" name="Chart 1"/>${graphic}</wp:inline></w:drawing></w:r></w:p>`;
    const doc = Ream.parse(buildDocxFromBody(drawing, { charts: { rId8: xmlOf({ ser: FADE }) } }));
    const chart = [...doc.flow.charts!.values()][0]!;
    expect(stopsOf(chart.series[0]!.fill)).toEqual(['FF0000', '0000FF']);
  });
});

describe('the fills of an .xls chart', () => {
  const block = (type: number, data: Uint8Array, body: ReadonlyArray<Uint8Array>) => [
    rec(type, data),
    rec(0x1033, new Uint8Array(0)),
    ...body,
    rec(0x1034, new Uint8Array(0)),
  ];
  const u16 = (...values: ReadonlyArray<number>): ReadonlyArray<number> =>
    values.flatMap((v) => [v & 0xff, (v >> 8) & 0xff]);
  /** §2.4.3 AreaFormat, of the colour of `icv` over white. */
  const area = (fls: number, icv = 0x0a): Uint8Array =>
    rec(0x100a, Uint8Array.of(0xff, 0, 0, 0, 0xff, 0xff, 0xff, 0, ...u16(fls, 0, icv, 9)));
  /** §2.4.131 GelFrame: an OfficeArtFOPT of properties of four bytes. */
  const gel = (props: Readonly<Record<number, number>>): Uint8Array => {
    const entries = Object.entries(props);
    const d = new DataView(new ArrayBuffer(8 + entries.length * 6));
    d.setUint16(0, (entries.length << 4) | 3, true);
    d.setUint16(2, 0xf00b, true);
    d.setUint32(4, entries.length * 6, true);
    entries.forEach(([id, value], i) => {
      d.setUint16(8 + i * 6, Number(id), true);
      d.setUint32(10 + i * 6, value, true);
    });
    return rec(0x1066, new Uint8Array(d.buffer));
  };
  /** Red to blue, in §2.2.2 OfficeArtCOLORREFs with Excel's flags byte. */
  const shade = (type: number): Uint8Array =>
    gel({ 0x0180: type, 0x0181: 0x020000ff, 0x0183: 0x02ff0000, 0x018b: 0, 0x018c: 0 });
  const chartOf = (
    formats: ReadonlyArray<Uint8Array>,
    frame: ReadonlyArray<Uint8Array> = [],
  ): Chart => {
    const values = rec(
      0x1051,
      Uint8Array.of(1, 2, 0, 0, 0, 0, 11, 0, 0x3b, 0, 0, 0, 0, 1, 0, 0, 0, 0, 0),
    );
    const records = block(0x1002, new Uint8Array(16), [
      ...block(0x1032, new Uint8Array(4), frame),
      ...block(0x1003, new Uint8Array(12), [
        values,
        ...block(0x1006, Uint8Array.of(0xff, 0xff, 0, 0, 0, 0, 0, 0), formats),
      ]),
      ...block(
        0x1041,
        new Uint8Array(18),
        block(0x1014, new Uint8Array(20), [rec(0x1017, new Uint8Array(6))]),
      ),
    ]).map((r) => ({ type: r[0]! | (r[1]! << 8), data: r.subarray(4) }));
    const cells = [4, 6].map((v, row) => ({
      row,
      column: 0,
      type: 'n' as const,
      rawValue: String(v),
    }));
    return parseBiffChart(records, { cells }, [])!;
  };

  it('are the gradient its GelFrame says, of two colours', () => {
    const chart = chartOf([area(1), shade(7)], [area(1), shade(7)]);
    for (const fill of [chart.series[0]!.fill, chart.frameFill]) {
      expect(fill?.kind).toBe('gradient');
      expect(new Set(stopsOf(fill))).toEqual(new Set(['FF0000', '0000FF']));
    }
    expect(chart.undrawn).toBeUndefined();
    expect(chartOf([area(1), shade(0)]).series[0]!.fill).toBeUndefined();
  });

  it('are none where its AreaFormat says so', () => {
    const chart = chartOf([area(0)]);
    expect(chart.series[0]!.fill).toEqual({ kind: 'none' });
    expect(drawn(chart).rects.filter((r) => r.fillHex)).toEqual([]);
  });

  it('are said to be lost where they are a pattern or a picture', () => {
    expect(chartOf([area(1), shade(1)]).undrawn).toEqual(['evenTone']);
    expect(chartOf([area(1), shade(2)]).undrawn).toEqual(['pictureFill']);
    // A second GelFrame holds what the first, the picture in it, had no room for.
    const rest = rec(0x1066, new Uint8Array(100).fill(0xff));
    expect(chartOf([area(1), shade(3), rest]).undrawn).toEqual(['pictureFill']);
  });
});
