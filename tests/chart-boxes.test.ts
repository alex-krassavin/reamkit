// What a chart's titles and its legend state beside their words and their place:
// the box they stand in (§21.2.2.197), whether they lie over the plot
// (§21.2.2.132), and the entries a legend leaves out or sets in a face of their
// own (§21.2.2.94).

import { readFileSync } from 'node:fs';

import { strToU8 } from 'fflate';
import { describe, expect, it } from 'vitest';

import { buildPptx } from './fixtures/build-pptx';
import { chartFaults } from './fixtures/chart-schema';
import type { Chart } from '@/core/document-model';
import type { ChartScene } from '@/core/drawingml/chart-geometry';
import { buildChartScene } from '@/core/drawingml/chart-geometry';
import { parseChart } from '@/core/drawingml/chart-parser';
import { sceneAtScale } from '@/core/drawingml/chart-scale';
import { chartSpaceXml } from '@/core/drawingml/chart-serializer';
import { chartTextStylesOf } from '@/core/drawingml/chart-strings';
import { defaultColorResolver } from '@/core/drawingml/colors';
import { FontRegistry } from '@/core/font';
import { Ream } from '@/index';
import { layoutStyledDocument } from '@/layout/styled-layout';

const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const C = 'http://schemas.openxmlformats.org/drawingml/2006/chart';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

const solid = (hex: string): string => `<a:solidFill><a:srgbClr val="${hex}"/></a:solidFill>`;
const CAST =
  '<a:effectLst><a:outerShdw blurRad="0" dist="38100" dir="2700000" algn="tl" rotWithShape="0">' +
  '<a:srgbClr val="808080"/></a:outerShdw></a:effectLst>';
const BOX = `<c:spPr>${solid('FFF2CC')}<a:ln w="12700">${solid('FF0000')}<a:prstDash val="dash"/></a:ln></c:spPr>`;
const FACE =
  '<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="1400" b="1"><a:latin typeface="Georgia"/></a:defRPr></a:pPr>' +
  '<a:endParaRPr lang="en-US"/></a:p></c:txPr>';
const NAMES = ['North', 'South', 'West'];

interface Look {
  readonly kind?: 'bar' | 'stacked' | 'pie';
  readonly legend?: string;
  readonly title?: string;
  readonly axisTitle?: string;
}
const points = (values: ReadonlyArray<number | string>): string =>
  `<c:ptCount val="${values.length}"/>` +
  values.map((v, i) => `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`).join('');
const titled = (text: string, more: string, turn = ''): string =>
  `<c:title><c:tx><c:rich><a:bodyPr${turn}/><a:lstStyle/><a:p><a:r><a:t>${text}</a:t></a:r></a:p></c:rich></c:tx>${more}</c:title>`;
const legendOf = (more = '', side = 'r'): string =>
  `<c:legend><c:legendPos val="${side}"/>${more}${more.includes('c:overlay') ? '' : over('0')}</c:legend>`;
const over = (val = ''): string => `<c:overlay${val && ` val="${val}"`}/>`;
const without = (...ids: ReadonlyArray<number>): string =>
  ids.map((i) => `<c:legendEntry><c:idx val="${i}"/><c:delete val="1"/></c:legendEntry>`).join('');

const xmlOf = ({ kind = 'bar', legend = '', title = '', axisTitle = '' }: Look): string => {
  const cats = `<c:cat><c:strLit>${points(['A', 'B', 'C'])}</c:strLit></c:cat>`;
  const ser = (name: string, i: number): string =>
    `<c:ser><c:idx val="${i}"/><c:order val="${i}"/><c:tx><c:v>${name}</c:v></c:tx>${cats}` +
    `<c:val><c:numLit>${points([3, 5, 4])}</c:numLit></c:val></c:ser>`;
  const head =
    '<c:barDir val="col"/>' +
    (kind === 'stacked' ? '<c:grouping val="stacked"/>' : '<c:grouping val="clustered"/>');
  const ids = '<c:axId val="1"/><c:axId val="2"/>';
  const plot =
    kind === 'pie'
      ? `<c:pieChart>${ser('One', 0)}</c:pieChart>`
      : `<c:barChart>${head}${NAMES.map(ser).join('')}${ids}</c:barChart>` +
        '<c:catAx><c:axId val="1"/><c:delete val="0"/><c:axPos val="b"/><c:crossAx val="2"/></c:catAx>' +
        `<c:valAx><c:axId val="2"/><c:delete val="0"/><c:axPos val="l"/>${axisTitle}<c:crossAx val="1"/></c:valAx>`;
  return (
    `<c:chartSpace xmlns:c="${C}" xmlns:a="${A}" xmlns:r="${R}"><c:chart>${title}` +
    `<c:plotArea>${plot}</c:plotArea>${legend}</c:chart></c:chartSpace>`
  );
};
const parse = (xml: string): Chart =>
  parseChart(strToU8(xml), defaultColorResolver, undefined, {})!;
const read = (look: Look): Chart => parse(xmlOf(look));
const measure = (text: string, sizePt: number): number => text.length * sizePt * 0.5;
const drawn = (chart: Chart): ChartScene => buildChartScene(chart, 400, 300, measure)!;
const sceneOf = (look: Look): ChartScene => drawn(read(look));
/** The names its legend lists, in the order they are drawn. */
const listed = ({ labels }: ChartScene): Array<string> =>
  labels.map((l) => l.text).filter((text) => [...NAMES, 'A', 'B', 'C'].includes(text));
/** What lies under a label, and its box. */
const groundOf = (scene: ChartScene, text: string) =>
  scene.labels.find((l) => l.text === text && l.ground)?.ground;
const extent = (points: ReadonlyArray<readonly [number, number]>) => {
  const [xs, ys] = [points.map(([x]) => x), points.map(([, y]) => y)];
  return {
    left: Math.min(...xs),
    right: Math.max(...xs),
    foot: Math.min(...ys),
    top: Math.max(...ys),
  };
};
/** How wide and how high the columns of a chart run. */
const columnsOf = (scene: ChartScene) => {
  const columns = scene.rects.filter((r) => r.h > 30);
  return extent(columns.flatMap(({ x, y, w, h }) => [[x, y] as const, [x + w, y + h] as const]));
};

describe('the box of a legend', () => {
  it('is read with its rule and its shadow, and none is where nothing is painted', () => {
    const { boxes, undrawn } = read({
      legend: legendOf(BOX.replace('</c:spPr>', `${CAST}</c:spPr>`)),
    });
    expect(boxes?.legend).toMatchObject({
      fillHex: 'FFF2CC',
      line: { colorHex: 'FF0000', widthPt: 1, dash: 'dash' },
      shadow: { colorHex: '808080' },
    });
    expect(undrawn).toBeUndefined();
    expect(read({ legend: legendOf() }).boxes).toBeUndefined();
    const nothing = '<c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr>';
    expect(read({ legend: legendOf(nothing) }).boxes).toBeUndefined();
  });

  it('stands round all its keys and names, on whichever side it is', () => {
    for (const side of ['r', 'l', 't', 'b']) {
      const scene = sceneOf({ legend: legendOf(BOX, side) });
      const ground = groundOf(scene, 'North')!;
      expect(ground.polygons, side).toHaveLength(1);
      expect(ground.rects, side).toHaveLength(3);
      const box = extent(ground.polygons[0]!.points);
      for (const { x, y, w, h } of ground.rects) {
        expect(x, side).toBeGreaterThan(box.left);
        expect(y, side).toBeGreaterThan(box.foot);
        expect(x + w, side).toBeLessThan(box.right);
        expect(y + h, side).toBeLessThan(box.top);
      }
      for (const name of NAMES) {
        const label = scene.labels.find((l) => l.text === name)!;
        expect(label.x + measure(name, label.sizePt), side).toBeLessThan(box.right);
      }
      expect(box.left, side).toBeGreaterThanOrEqual(0);
      expect(box.right, side).toBeLessThanOrEqual(400);
      expect(box.foot, side).toBeGreaterThanOrEqual(0);
    }
  });

  it('is where its author placed it, whatever its entries take', () => {
    const layout =
      '<c:layout><c:manualLayout><c:xMode val="edge"/><c:yMode val="edge"/>' +
      '<c:x val="0.5"/><c:y val="0.1"/><c:w val="0.4"/><c:h val="0.3"/></c:manualLayout></c:layout>';
    const ground = groundOf(sceneOf({ legend: legendOf(layout + BOX) }), 'North')!;
    const box = extent(ground.polygons[0]!.points);
    expect(box.left).toBeCloseTo(200, 5);
    expect(box.right).toBeCloseTo(360, 5);
    expect(box.top).toBeCloseTo(270, 5);
    expect(box.foot).toBeCloseTo(180, 5);
  });

  it('leaves the plot and the names where they are without it', () => {
    const [bare, boxed] = [sceneOf({ legend: legendOf() }), sceneOf({ legend: legendOf(BOX) })];
    expect(columnsOf(boxed)).toEqual(columnsOf(bare));
    const placed = ({ labels }: ChartScene) => labels.map(({ text, x, y }) => ({ text, x, y }));
    expect(placed(boxed)).toEqual(placed(bare));
    expect(bare.labels.some((l) => l.ground)).toBe(false);
  });

  it('shrinks with the chart', () => {
    const scene = sceneOf({ legend: legendOf(BOX) });
    const full = groundOf(scene, 'North')!;
    const half = groundOf(sceneAtScale(scene, 0.5), 'North')!;
    expect(half.polygons[0]!.widthPt).toBe(0.5);
    expect(half.polygons[0]!.points[0]![0]).toBeCloseTo(full.polygons[0]!.points[0]![0] / 2, 6);
    expect(half.rects[0]!.w).toBeCloseTo(full.rects[0]!.w / 2, 6);
  });
});

describe('a legend and a title over the plot (§21.2.2.132)', () => {
  it('leave the plot all the room, and lie over its columns', () => {
    const none = columnsOf(sceneOf({}));
    for (const side of ['r', 'l', 't', 'b']) {
      const scene = sceneOf({ legend: legendOf(over('1'), side) });
      expect(columnsOf(scene), side).toEqual(none);
      // Its keys are drawn after the columns.
      expect(groundOf(scene, 'North')!.rects, side).toHaveLength(3);
      expect(
        scene.rects.filter((r) => r.h < 30),
        side,
      ).toEqual([]);
    }
    expect(columnsOf(sceneOf({ title: titled('Sales', over('1')) })).top).toBeCloseTo(none.top, 6);
  });

  it('do so where the element says nothing, and not where there is none', () => {
    expect(read({ legend: legendOf(over()) }).overlaid).toEqual({ legend: true });
    expect(read({ legend: legendOf(over('0')) }).overlaid).toBeUndefined();
    expect(read({ title: titled('Sales', over('true')) }).overlaid).toEqual({ title: true });
  });

  it('do not make way for one another at the top but where LibreOffice is followed', () => {
    const look = { legend: legendOf('', 't'), title: titled('Sales', over('1')) };
    const at = ({ labels }: ChartScene, text: string): number =>
      labels.find((l) => l.text === text)!.y;
    // Excel for Mac sets the legend of our probe ch10a where it stands without the title.
    const alone = sceneOf({ legend: legendOf('', 't') });
    expect(at(sceneOf(look), 'North')).toBeCloseTo(at(alone, 'North'), 6);
    expect(columnsOf(sceneOf(look)).top).toBeCloseTo(columnsOf(alone).top, 6);
    const plain = buildChartScene(read(look), 400, 300, measure, { byLibreOffice: true })!;
    expect(at(plain, 'Sales') - at(plain, 'North')).toBeGreaterThan(10);
    expect(columnsOf(plain).top).toBeLessThan(at(plain, 'North'));
  });
});

describe('the entries of a legend (§21.2.2.94)', () => {
  it('are left out where they are deleted, and the plot is the wider for it', () => {
    const scene = sceneOf({ legend: legendOf(without(1)) });
    expect(listed(scene).slice(-2)).toEqual(['North', 'West']);
    const all = sceneOf({ legend: legendOf() });
    expect(scene.rects).toHaveLength(all.rects.length - 1);
    const none = sceneOf({ legend: legendOf(without(0, 1, 2)) });
    expect(columnsOf(none)).toEqual(columnsOf(sceneOf({})));
  });

  it('are counted by the order of the series, though a stack lists them from the last', () => {
    const scene = sceneOf({ kind: 'stacked', legend: legendOf(without(0)) });
    expect(listed(scene).slice(-2)).toEqual(['West', 'South']);
  });

  it('are counted by the points of a pie', () => {
    const scene = sceneOf({ kind: 'pie', legend: legendOf(without(1)) });
    expect(listed(scene)).toEqual(['A', 'C']);
  });

  it('are set in a face of their own, whose size the rows are of', () => {
    const chart = read({
      legend: legendOf(`<c:legendEntry><c:idx val="1"/>${FACE}</c:legendEntry>`),
    });
    const names = drawn(chart).labels.filter((l) => NAMES.includes(l.text));
    expect(names.map((l) => l.sizePt)).toEqual([10, 14, 10]);
    expect(names.map((l) => l.bold === true)).toEqual([false, true, false]);
    // A row of Georgia at 14 pt, and its baseline lower in it than one of 10 pt.
    const line = 14 * (0.917 + 0.2192);
    expect(names[0]!.y - names[1]!.y).toBeCloseTo(line * 0.99 + 6 + 0.3 * (14 - 10), 6);
    expect(names.map((l) => l.x)).toEqual([names[0]!.x, names[0]!.x, names[0]!.x]);
    // The faces the document asks for name it too.
    expect(chartTextStylesOf(chart).map((s) => s.family)).toContain('Georgia');
  });
});

describe('the box of a title', () => {
  it('stands round its lines', () => {
    const scene = sceneOf({ title: titled('Sales', BOX) });
    const label = scene.labels.find((l) => l.text === 'Sales')!;
    const [polygon] = label.ground!.polygons;
    expect(polygon).toMatchObject({ fillHex: 'FFF2CC', strokeHex: 'FF0000', strokeDash: 'dash' });
    const box = extent(polygon!.points);
    expect((box.left + box.right) / 2).toBeCloseTo(200, 6);
    expect(box.right - box.left).toBeGreaterThan(measure('Sales', label.sizePt));
    expect(label.y).toBeGreaterThan(box.foot);
    expect(label.y + label.sizePt * 0.7).toBeLessThan(box.top);
  });

  it('is turned with it beside an axis', () => {
    const boxOf = (turn = '') => {
      const scene = sceneOf({ axisTitle: titled('Value', BOX, turn) });
      const { left, right, foot, top } = extent(groundOf(scene, 'Value')!.polygons[0]!.points);
      return { wide: right - left, high: top - foot, middle: (top + foot) / 2 };
    };
    const [turned, level] = [boxOf(), boxOf(' rot="0" vert="horz"')];
    expect(turned.high).toBeCloseTo(level.wide, 4);
    expect(turned.wide).toBeCloseTo(level.high, 4);
    expect(turned.middle).toBeCloseTo(level.middle, 0);
  });
});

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

describe('boxes on a page', () => {
  const look = { legend: legendOf(over('1') + BOX), title: titled('Sales', BOX) };

  it('are drawn over the columns, in PDF and in HTML', async () => {
    const { flow } = Ream.parse(deckOf(look));
    const registry = FontRegistry.fromBytes({
      regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
    });
    const doc = await layoutStyledDocument(flow.body, { ...flow, registry });
    const shapes = doc.pages[0]!.commands.flatMap((i) => (i.type === 'shape' ? [i.shape] : []));
    const boxes = shapes.flatMap((s, i) => (s.fillColorHex === 'FFF2CC' ? [i] : []));
    expect(boxes).toHaveLength(2);
    // Nine columns stand before them; the legend's three keys after its box.
    expect(shapes).toHaveLength(boxes[0]! + 5);
    expect(shapes[boxes[0]!]!.stroke).toMatchObject({ colorHex: 'FF0000', widthPt: 1 });
    expect(shapes[boxes[0]!]!.stroke?.dash).toBeDefined();
    const html = new TextDecoder().decode(await Ream.parse(deckOf(look)).convert('html'));
    expect(html.match(/fill="#FFF2CC"/g)).toHaveLength(2);
    expect(html.match(/stroke="#FF0000"[^>]*stroke-dasharray/g)).toHaveLength(2);
  });

  it('are written back as they were read, and so are the entries', () => {
    const chart = read({
      legend: legendOf(
        `${without(0)}<c:legendEntry><c:idx val="2"/>${FACE}</c:legendEntry>${over('1')}${BOX}`,
      ),
      title: titled('Sales', over('1') + BOX),
      axisTitle: titled('Value', over('0') + BOX),
    });
    const xml = chartSpaceXml(chart);
    expect(chartFaults(xml)).toEqual([]);
    const back = parse(xml);
    expect(back.boxes).toEqual(chart.boxes);
    expect(back.overlaid).toEqual({ title: true, legend: true });
    expect(back.legendEntries).toEqual(chart.legendEntries);
  });
});
