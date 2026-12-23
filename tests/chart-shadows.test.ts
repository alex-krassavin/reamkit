// §20.1.8.45 `a:outerShdw` in the `c:spPr` of a chart's parts: which parts cast a
// shadow, where it falls, and what of a chart's effects is said to be lost.

import { readFileSync } from 'node:fs';

import { strToU8 } from 'fflate';
import { describe, expect, it } from 'vitest';

import { buildPptx } from './fixtures/build-pptx';
import { chartFaults } from './fixtures/chart-schema';
import type { Chart, ShapeShadow } from '@/core/document-model';
import type { ChartScene } from '@/core/drawingml/chart-geometry';
import type { ShapeItem } from '@/layout/page-doc';
import { buildChartScene } from '@/core/drawingml/chart-geometry';
import { parseChart } from '@/core/drawingml/chart-parser';
import { chartSpaceLosses, chartSpaceXml } from '@/core/drawingml/chart-serializer';
import { defaultColorResolver } from '@/core/drawingml/colors';
import { FontRegistry } from '@/core/font';
import { Ream } from '@/index';
import { layoutStyledDocument } from '@/layout/styled-layout';

const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const C = 'http://schemas.openxmlformats.org/drawingml/2006/chart';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

const effects = (inside: string): string => `<a:effectLst>${inside}</a:effectLst>`;
/** Two points down and as many to the right, in black at two fifths. */
const cast = (more = '', blur = 50800): string =>
  effects(
    `<a:outerShdw blurRad="${blur}" dist="35921" dir="2700000" algn="tl" rotWithShape="0"${more}>` +
      '<a:prstClr val="black"><a:alpha val="40000"/></a:prstClr></a:outerShdw>',
  );
const BLUE = '<a:solidFill><a:srgbClr val="0000AA"/></a:solidFill>';
const LINE = `<a:ln w="25400">${BLUE}</a:ln>`;

const points = (values: ReadonlyArray<number | string>): string =>
  `<c:ptCount val="${values.length}"/>` +
  values.map((v, i) => `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`).join('');
const spPr = (inside: string): string => (inside ? `<c:spPr>${inside}</c:spPr>` : '');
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
  readonly axis?: string;
  readonly legend?: boolean;
}
const xmlOf = (look: Look): string => {
  const { kind = 'barChart', head = '<c:barDir val="col"/>', ser = '', marker = '' } = look;
  const { dPts = '', group = '', plot = '', frame = '', before = '', axis = '', legend } = look;
  const round = kind.startsWith('pie');
  const ids = round ? '' : '<c:axId val="1"/><c:axId val="2"/>';
  return (
    `<c:chartSpace xmlns:c="${C}" xmlns:a="${A}" xmlns:r="${R}"><c:chart>${before}<c:plotArea><c:${kind}>${head}${round ? '' : '<c:varyColors val="0"/>'}` +
    `<c:ser><c:idx val="0"/><c:order val="0"/><c:tx><c:v>One</c:v></c:tx>${spPr(ser)}${marker}${dPts}` +
    `<c:cat><c:strLit>${points(['A', 'B'])}</c:strLit></c:cat><c:val><c:numLit>${points([4, 6])}</c:numLit></c:val></c:ser>` +
    `${group}${ids}</c:${kind}>${round ? '' : AXES.replace('<c:axPos val="l"/>', `<c:axPos val="l"/>${axis}`)}${spPr(plot)}</c:plotArea>` +
    `${legend ? '<c:legend><c:legendPos val="r"/><c:overlay val="0"/></c:legend>' : ''}</c:chart>${spPr(frame)}</c:chartSpace>`
  );
};
const dPt = (idx: number, fill: string): string =>
  `<c:dPt><c:idx val="${idx}"/>${spPr(fill)}</c:dPt>`;

const read = (look: Look): Chart => parseChart(strToU8(xmlOf(look)), defaultColorResolver)!;
const measure = (text: string, sizePt: number): number => text.length * sizePt * 0.5;
const drawn = (chart: Chart): ChartScene => buildChartScene(chart, 400, 300, measure)!;
const sceneOf = (look: Look): ChartScene => drawn(read(look));
const castBy = (parts: ReadonlyArray<{ readonly shadow?: ShapeShadow }> = []): Array<boolean> =>
  parts.map((p) => p.shadow !== undefined);
const markerOf = (inside: string): string =>
  `<c:marker><c:symbol val="square"/>${spPr(inside)}</c:marker>`;
const lineOf = (more: Look): Look => ({
  kind: 'lineChart',
  head: STANDARD,
  group: MARKED,
  ser: LINE,
  ...more,
});

describe('the shadows of a chart', () => {
  it('are read of its frame, its plot, its series, its points and its markers', () => {
    const chart = read({
      ser: BLUE + cast(),
      dPts: dPt(1, BLUE + effects('')),
      plot: BLUE + cast(' sx="50000"'),
      frame: BLUE + cast(),
    });
    const { shadow, pointShadows } = chart.series[0]!;
    expect(shadow).toMatchObject({ blurPt: 4, colorHex: '000000', alpha: 0.4 });
    expect(shadow!.dxPt).toBeCloseTo(2, 3);
    expect(shadow!.dyPt).toBeCloseTo(2, 3);
    expect(pointShadows).toEqual([{ idx: 1 }]);
    expect(chart.frameShadow).toEqual(shadow);
    expect(chart.plotShadow?.warp?.scaleX).toBe(0.5);
    expect(read(lineOf({ marker: markerOf(cast()) })).series[0]!.marker?.shadow).toEqual(shadow);
    expect(chart.undrawn).toBeUndefined();
  });

  it('fall under each column, but not under the one that says it has none', () => {
    const look = { ser: BLUE + cast(), legend: true };
    // The key in the legend, and the two columns.
    expect(castBy(sceneOf(look).rects)).toEqual([true, true, true]);
    const one = sceneOf({ ...look, dPts: dPt(0, BLUE + effects('')) });
    expect(castBy(one.rects)).toEqual([true, false, true]);
    const own = sceneOf({ ser: BLUE, dPts: dPt(0, BLUE + cast()) });
    expect(castBy(own.rects)).toEqual([true, false]);
  });

  it('fall under slices, areas, lines and markers', () => {
    const pie = { kind: 'pieChart', head: '', ser: cast(), legend: true };
    expect(castBy(sceneOf(pie).wedges)).toEqual([true, true]);
    expect(castBy(sceneOf(pie).rects)).toEqual([true, true]);
    const area = sceneOf({ kind: 'areaChart', head: STANDARD, ser: BLUE + cast() });
    expect(castBy(area.polygons)).toEqual([true]);
    const line = sceneOf(lineOf({ ser: LINE + cast(), marker: markerOf(BLUE) }));
    expect(castBy(line.polylines.filter((p) => p.strokeHex === '0000AA'))).toEqual([true]);
    expect(castBy(line.marks)).toEqual([false, false]);
    const marked = sceneOf(lineOf({ marker: markerOf(BLUE + cast()) }));
    expect(castBy(marked.polylines.filter((p) => p.strokeHex === '0000AA'))).toEqual([false]);
    expect(castBy(marked.marks)).toEqual([true, true]);
  });

  it('fall under the frame and the plot', () => {
    const scene = sceneOf({ frame: BLUE + cast(), plot: BLUE + cast() });
    expect(castBy([scene.background!, scene.plotBackground!])).toEqual([true, true]);
  });
});

describe('the effects of a chart that are not drawn', () => {
  const lost = (look: Look): Chart['undrawn'] => read(look).undrawn;
  const DEEP = {
    kind: 'bar3DChart',
    before: '<c:view3D><c:rotX val="15"/><c:rotY val="20"/></c:view3D>',
  };

  it('are said to be lost: a glow, a bevel, the shadow of an axis or of a 3-D column', () => {
    const glow = effects('<a:glow rad="63500"><a:srgbClr val="FF0000"/></a:glow>');
    expect(lost({ ser: BLUE + glow })).toEqual(['effects']);
    expect(lost({ ser: `${BLUE}<a:sp3d><a:bevelT w="63500" h="25400"/></a:sp3d>` })).toEqual([
      'effects',
    ]);
    expect(lost({ axis: spPr(LINE + cast()) })).toEqual(['effects']);
    expect(lost({ ...DEEP, ser: BLUE + cast() })).toEqual(['effects']);
    expect(read({ ...DEEP, ser: BLUE + cast() }).series[0]!.shadow).toBeUndefined();
    const words = '<c:txPr><a:bodyPr/><a:p><a:pPr><a:defRPr>';
    const ends = '</a:defRPr></a:pPr></a:p></c:txPr>';
    expect(lost({ axis: words + cast() + ends })).toEqual(['effects']);
  });

  it('are not where there is none: an empty list, or the contour round a 3-D column', () => {
    expect(lost({ ser: BLUE + effects(''), frame: BLUE + effects('') })).toBeUndefined();
    const contour =
      '<a:sp3d contourW="9525"><a:contourClr><a:srgbClr val="FFFFFF"/></a:contourClr></a:sp3d>';
    expect(lost({ ...DEEP, ser: BLUE + effects('') + contour })).toBeUndefined();
  });
});

const FONTS = {
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
};
const EMU = 12700;
const deckOf = (look: Look): Uint8Array =>
  buildPptx(
    [
      `<p:graphicFrame><p:xfrm><a:off x="${36 * EMU}" y="${20 * EMU}"/><a:ext cx="${400 * EMU}" cy="${220 * EMU}"/></p:xfrm>` +
        `<a:graphic xmlns:a="${A}"><a:graphicData uri="${C}"><c:chart xmlns:c="${C}" xmlns:r="${R}" r:id="rId8"/></a:graphicData></a:graphic></p:graphicFrame>`,
    ],
    {
      media: { 'ppt/charts/chart1.xml': strToU8(xmlOf(look)) },
      slideRels: [`<Relationship Id="rId8" Type="${R}/chart" Target="../charts/chart1.xml"/>`],
    },
  );
const shapesOf = async (
  look: Look,
  layoutProfile?: 'libreoffice',
): Promise<ReadonlyArray<ShapeItem['shape']>> => {
  const { flow } = Ream.parse(deckOf(look));
  const doc = await layoutStyledDocument(flow.body, {
    ...flow,
    registry: FontRegistry.fromBytes(FONTS),
    ...(layoutProfile ? { layoutProfile } : {}),
  });
  return doc.pages[0]!.commands.flatMap((i) => (i.type === 'shape' ? [i.shape] : []));
};

describe('the shadows of a chart on a page', () => {
  it('fall down and to the right of the column, and lean about its own corner', async () => {
    const [column] = (await shapesOf({ ser: BLUE + cast() })).filter((s) => s.shadow);
    expect(column!.fillColorHex).toBe('0000AA');
    expect(column!.shadow!.dxPt).toBeCloseTo(2, 3);
    expect(column!.shadow!.dyPt).toBeCloseTo(2, 3);
    const leaning = (await shapesOf({ ser: BLUE + cast(' kx="-1200000"') })).filter(
      (s) => s.shadow,
    );
    // Each is drawn apart from its column, slanted by 20 degrees about the column's top left corner.
    expect(leaning).toHaveLength(2);
    const [first, second] = leaning.map((s) => s.transform);
    expect(Math.abs(first![2])).toBeCloseTo(Math.tan((20 * Math.PI) / 180), 3);
    expect(first![4]).not.toBeCloseTo(second![4], 1);
  });

  it('fall as the line alone where nothing fills it', async () => {
    const [hollow] = (await shapesOf({ ser: `<a:noFill/>${LINE}${cast()}` })).filter(
      (s) => s.shadow,
    );
    expect(hollow!.shadow!.fillAlpha).toBe(0);
    expect(hollow!.shadow!.line?.widthPt).toBe(2);
    const [line] = (await shapesOf(lineOf({ ser: LINE + cast() }))).filter((s) => s.shadow);
    expect(line!.shadow!.fillAlpha).toBe(0);
  });

  it('are not drawn as LibreOffice lays a page out, which draws none', async () => {
    const look = { ser: BLUE + cast(), frame: BLUE + cast() };
    expect((await shapesOf(look)).filter((s) => s.shadow)).toHaveLength(3);
    expect((await shapesOf(look, 'libreoffice')).filter((s) => s.shadow)).toEqual([]);
  });

  it('are drawn in HTML under the part that casts them, each filter under an id of its own', async () => {
    const html = new TextDecoder().decode(
      await Ream.parse(deckOf({ ser: BLUE + cast() })).convert('html'),
    );
    const ids = [...html.matchAll(/<filter id="([^"]+)"/g)].map((m) => m[1]!);
    expect(ids).toHaveLength(2);
    expect(new Set(ids).size).toBe(2);
    expect(html.indexOf('<filter')).toBeLessThan(html.indexOf('fill="#0000AA"'));
  });
});

describe('the shadows of a chart written back', () => {
  it('are read as they were', () => {
    const looks: ReadonlyArray<Look> = [
      { ser: BLUE + cast(), dPts: dPt(1, BLUE + effects('')), plot: cast(), frame: cast() },
      { ser: BLUE, dPts: dPt(0, BLUE + cast(' kx="-1200000"')) },
      lineOf({ ser: LINE + cast(), marker: markerOf(BLUE + cast()) }),
    ];
    for (const look of looks) {
      const chart = read(look);
      const xml = chartSpaceXml(chart);
      expect(chartFaults(xml)).toEqual([]);
      const back = parseChart(strToU8(xml), defaultColorResolver)!;
      const shadows = (c: Chart) =>
        [c.frameShadow, c.plotShadow, c.series[0]!.shadow, c.series[0]!.marker?.shadow].map(
          (s) => s && { ...s, dxPt: Math.round(s.dxPt * 100), dyPt: Math.round(s.dyPt * 100) },
        );
      expect(shadows(back)).toEqual(shadows(chart));
      const cols = (c: Chart) => castBy([...drawn(c).rects, ...drawn(c).polylines]);
      expect(cols(back)).toEqual(cols(chart));
      expect(chartSpaceLosses(chart)).toEqual([]);
    }
  });
});
