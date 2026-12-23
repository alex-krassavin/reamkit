// Where an automatic legend stands, how large it is and what it leaves the plot:
// Excel for Mac's own print of our probe ch6 (2026-12-23), charts of 250 x 220 pt
// unless they say otherwise, in Calibri at 10 pt. The numbers are the print's, in
// points from the chart's left and top.

import { readFileSync } from 'node:fs';

import { strToU8 } from 'fflate';
import { describe, expect, it } from 'vitest';

import { buildPptx } from './fixtures/build-pptx';
import type { ChartScene, MeasureText } from '@/core/drawingml/chart-geometry';
import { buildChartScene } from '@/core/drawingml/chart-geometry';
import { parseChart } from '@/core/drawingml/chart-parser';
import { chartSpaceXml } from '@/core/drawingml/chart-serializer';
import { defaultColorResolver } from '@/core/drawingml/colors';
import { FontRegistry } from '@/core/font';
import { Ream } from '@/index';
import { layoutStyledDocument } from '@/layout/styled-layout';

const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const C = 'http://schemas.openxmlformats.org/drawingml/2006/chart';

/** What the words of the probe take at 10 pt, theirs in Carlito, whose widths are Calibri's. */
const WIDTHS: Readonly<Record<string, number>> = {
  A: 5.79,
  B: 5.44,
  C: 5.33,
  North: 23.82,
  'South east': 43.01,
  South: 23.18,
  east: 17.57,
  West: 21.13,
  'A name so long': 62.29,
  'A name so long that': 81.29,
  'that it has to go': 63.99,
  'that it has to go on': 76.78,
  'on to a second': 58.85,
  'on to a second line': 75.93,
  line: 14.82,
  'A name so long that it has to go on to a second line': 207.5,
};
const measure: MeasureText = (text, sizePt) =>
  ((WIDTHS[text] ??
    [...text].reduce((w, c) => w + (c === '.' ? 2.52 : /\d/.test(c) ? 5.07 : 4), 0)) *
    sizePt) /
  10;

const run = (sizePt: number, family?: string): string =>
  `<c:txPr><a:bodyPr/><a:p><a:pPr><a:defRPr sz="${sizePt * 100}">${family ? `<a:latin typeface="${family}"/>` : ''}</a:defRPr></a:pPr></a:p></c:txPr>`;
const legendOf = (pos: string, { size = 10, family = '', layout = '', overlay = 0 } = {}): string =>
  `<c:legend><c:legendPos val="${pos}"/>${layout}<c:overlay val="${overlay}"/>${run(size, family)}</c:legend>`;
const boxOf = (x: number, y: number, w: number, h: number): string =>
  '<c:layout><c:manualLayout><c:xMode val="edge"/><c:yMode val="edge"/>' +
  `<c:x val="${x}"/><c:y val="${y}"/><c:w val="${w}"/><c:h val="${h}"/></c:manualLayout></c:layout>`;
const TITLE =
  '<c:title><c:tx><c:rich><a:bodyPr/><a:p><a:r><a:rPr sz="1400" b="1"><a:latin typeface="Arial"/></a:rPr><a:t>A title</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title>';

interface Asked {
  readonly names: ReadonlyArray<string>;
  readonly legend: string;
  readonly title?: string;
  readonly kind?: 'bar' | 'line' | 'pie';
}
const xmlOf = ({ names, legend, title = '', kind = 'bar' }: Asked): string => {
  const pt = (v: string | number, i: number): string => `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`;
  const list = (tag: string, of: ReadonlyArray<string | number>): string =>
    `<c:${tag}><c:ptCount val="${of.length}"/>${of.map(pt).join('')}</c:${tag}>`;
  const axes = '<c:axId val="1"/><c:axId val="2"/>';
  const labels = run(10);
  const ser = (i: number, name: string, cats: ReadonlyArray<string>, vals: ReadonlyArray<number>) =>
    `<c:ser><c:idx val="${i}"/><c:order val="${i}"/><c:tx><c:v>${name}</c:v></c:tx>` +
    `<c:cat>${list('strLit', cats)}</c:cat><c:val>${list('numLit', vals)}</c:val></c:ser>`;
  const sers = names.map((n, i) => ser(i, n, ['x', 'y'], [(i % 5) + 2, (i % 3) + 1])).join('');
  const plots = {
    bar: `<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/>${sers}${axes}</c:barChart>`,
    line: `<c:lineChart><c:grouping val="standard"/>${sers}<c:marker val="1"/>${axes}</c:lineChart>`,
    pie: `<c:pieChart><c:varyColors val="1"/>${ser(0, 'S', names, [40, 25, 15])}</c:pieChart>`,
  };
  const axis =
    kind === 'pie'
      ? ''
      : `<c:catAx><c:axId val="1"/><c:scaling/><c:delete val="0"/><c:axPos val="b"/><c:tickLblPos val="nextTo"/>${labels}<c:crossAx val="2"/></c:catAx>` +
        `<c:valAx><c:axId val="2"/><c:scaling/><c:delete val="0"/><c:axPos val="l"/><c:majorGridlines/><c:tickLblPos val="nextTo"/>${labels}<c:crossAx val="1"/></c:valAx>`;
  return (
    `<c:chartSpace xmlns:c="${C}" xmlns:a="${A}"><c:chart>${title}<c:autoTitleDeleted val="${title ? 0 : 1}"/>` +
    `<c:plotArea>${plots[kind]}${axis}</c:plotArea>${legend}</c:chart></c:chartSpace>`
  );
};
const sceneOf = (
  asked: Asked,
  w = 250,
  h = 220,
  options: { byLibreOffice?: boolean } = {},
): ChartScene =>
  buildChartScene(
    parseChart(strToU8(xmlOf(asked)), defaultColorResolver, undefined, {})!,
    w,
    h,
    measure,
    options,
  )!;

/** The keys' left and top edges, from the chart's top. */
const keysOf = (scene: ChartScene, h = 220): Array<[number, number]> =>
  scene.rects.filter((r) => Math.abs(r.w - r.h) < 1e-6).map((r) => [r.x, h - r.y - r.h]);
const close = (got: ReadonlyArray<[number, number]>, printed: ReadonlyArray<[number, number]>) => {
  expect(got).toHaveLength(printed.length);
  got.forEach(([x, y], i) => {
    expect(Math.abs(x - printed[i]![0]), `left of key ${i}: ${x}`).toBeLessThan(0.05);
    expect(Math.abs(y - printed[i]![1]), `top of key ${i}: ${y}`).toBeLessThan(0.05);
  });
};
/** The plot's left, top, right and foot, from the chart's top left. */
const plotOf = (scene: ChartScene, h = 220): Array<number> => {
  const lying = (scene.gridlines ?? []).filter((l) => l.points[0]![1] === l.points.at(-1)![1]);
  const xs = lying.flatMap((l) => l.points.map(([x]) => x));
  const ys = lying.flatMap((l) => l.points.map(([, y]) => h - y));
  return [Math.min(...xs), Math.min(...ys), Math.max(...xs), Math.max(...ys)];
};
const isPlot = (scene: ChartScene, printed: ReadonlyArray<number>, h = 220): void => {
  plotOf(scene, h).forEach((at, i) =>
    expect(Math.abs(at - printed[i]!), `${at}`).toBeLessThan(0.3),
  );
};

const ABC = ['A', 'B', 'C'];
const NAMES = ['North', 'South east', 'West'];
const LONG = ['North', 'A name so long that it has to go on to a second line', 'West'];

describe('an automatic legend beside the plot', () => {
  it.each([
    [6, 231.84, [95.1, 108.35, 121.6], 216.94],
    [8, 229.03, [92.14, 107.8, 123.47], 213.58],
    [10, 226.23, [89.17, 107.25, 125.34], 210.23],
    [14, 220.61, [83.24, 106.15, 129.07], 203.52],
    [18, 215, [77.3, 105.06, 132.81], 196.81],
  ])('is a column in the middle of its side, at %i pt', (size, x, tops, right) => {
    const scene = sceneOf({ names: ABC, legend: legendOf('r', { size }) });
    close(
      keysOf(scene),
      tops.map((y) => [x, y]),
    );
    isPlot(scene, [28.41, 11.1, right, 194.95]);
  });

  it('is as high as the lines of its face', () => {
    const printed = (x: number, tops: ReadonlyArray<number>) =>
      tops.map((y): [number, number] => [x, y]);
    const face = (size: number, family: string, widest: number) => {
      const names = ['A'];
      const scene = buildChartScene(
        parseChart(
          strToU8(xmlOf({ names: [...names, 'B', 'C'], legend: legendOf('r', { size, family }) })),
          defaultColorResolver,
          undefined,
          {},
        )!,
        250,
        220,
        () => widest,
      )!;
      return keysOf(scene);
    };
    close(face(10, 'Arial', 7.22), printed(225.49, [90.42, 107.49, 124.55]));
    close(face(12, 'Times New Roman', 8.67), printed(222.61, [87.85, 107.01, 126.17]));
  });

  it('stands at the left as at the right', () => {
    const scene = sceneOf({ names: NAMES, legend: legendOf('l') });
    close(keysOf(scene), [
      [11, 89.17],
      [11, 107.25],
      [11, 125.34],
    ]);
    isPlot(scene, [94.41, 11.1, 239, 194.95]);
  });

  it('breaks a name wider than a third of the chart, and gives every row its height', () => {
    const scene = sceneOf({ names: LONG, legend: legendOf('r') });
    close(keysOf(scene), [
      [168.02, 34.8],
      [168.02, 89.13],
      [168.02, 143.46],
    ]);
    const lines = scene.labels.filter((l) => Math.abs(l.x - 175.88) < 0.1);
    expect(lines.map((l) => l.text)).toEqual([
      'North',
      'A name so long',
      'that it has to go',
      'on to a second',
      'line',
      'West',
    ]);
    isPlot(scene, [28.41, 11.1, 152.03, 194.95]);
    const narrow = sceneOf({ names: NAMES, legend: legendOf('r') }, 120, 220);
    close(keysOf(narrow), [
      [78.19, 71.05],
      [78.19, 101.21],
      [78.19, 131.38],
    ]);
  });

  it('lists as many entries as it is high for', () => {
    const many = Array.from({ length: 12 }, () => 'A');
    const keys = (h: number) => keysOf(sceneOf({ names: many, legend: legendOf('r') }, 250, h), h);
    expect(keys(220)).toHaveLength(11);
    expect(keys(220)[0]![1]).toBeCloseTo(16.84, 1);
    expect(keys(110)).toHaveLength(5);
    expect(keys(110)[0]![1]).toBeCloseTo(16.09, 1);
  });

  it('stands under the title, and in the corner from the top, the plot under it', () => {
    const titled = sceneOf({ names: NAMES, legend: legendOf('r'), title: TITLE });
    close(keysOf(titled), [
      [189, 101.72],
      [189, 119.8],
      [189, 137.89],
    ]);
    isPlot(titled, [28.41, 36.2, 173, 194.95]);
    expect(220 - titled.labels.find((l) => l.text === 'A title')!.y).toBeCloseTo(20.44, 1);
    const corner = sceneOf({ names: NAMES, legend: legendOf('tr') });
    close(keysOf(corner), [
      [189, 12.3],
      [189, 30.38],
      [189, 48.46],
    ]);
    isPlot(corner, [28.41, 65.35, 173, 188.95]);
  });

  it('gives a line a longer key', () => {
    const scene = sceneOf({ names: NAMES, legend: legendOf('r'), kind: 'line' });
    const keys = scene.polylines.filter((l) => l.points[0]![0] > 170);
    expect(keys.map((l) => l.points.map(([x]) => x.toFixed(1)))).toEqual(
      new Array(3).fill(['175.6', '194.8']),
    );
    isPlot(scene, [28.41, 11.1, 159.98, 194.95]);
  });
});

describe('an automatic legend over or under the plot', () => {
  it('spreads a row that has room, and closes one that has little', () => {
    const foot = sceneOf({ names: NAMES, legend: legendOf('b') });
    close(keysOf(foot), [
      [61.99, 202.21],
      [102.84, 202.21],
      [162.89, 202.21],
    ]);
    isPlot(foot, [28.41, 11.1, 239, 170.87]);
    const top = sceneOf({ names: NAMES, legend: legendOf('t') });
    close(keysOf(top), [
      [61.99, 12.3],
      [102.84, 12.3],
      [162.89, 12.3],
    ]);
    isPlot(top, [28.41, 35.19, 239, 194.95]);
    // Ten of them take nine tenths of the chart, not a fifth more than they need.
    const full = keysOf(sceneOf({ names: new Array<string>(12).fill('A'), legend: legendOf('b') }));
    const free = (225 - 12 * (5.79 + 10.99)) / 13;
    expect(full[0]![0]).toBeCloseTo(12.5 + free + 10.99 / 4 + 0.75, 1);
  });

  it('goes on in rows of even columns where one row does not hold it', () => {
    const scene = sceneOf({ names: LONG, legend: legendOf('b') });
    // The long name alone is wider than half of the chart: a column of three.
    const keys = keysOf(scene);
    expect(new Set(keys.map(([x]) => x.toFixed(3))).size).toBe(1);
    expect(keys.map(([, y]) => y.toFixed(1))).toEqual(['167.5', '185.6', '203.7']);
    isPlot(scene, [28.41, 11.1, 239, 136.2]);
    const twenty = keysOf(
      sceneOf({ names: new Array<string>(20).fill('North'), legend: legendOf('b') }),
    );
    // Six fit across and four rows hold them, of five each.
    expect(twenty.filter(([, y]) => y === twenty[0]![1])).toHaveLength(5);
  });

  it('is under the title', () => {
    const scene = sceneOf({ names: NAMES, legend: legendOf('t'), title: TITLE });
    close(keysOf(scene).slice(0, 1), [[61.99, 37.4]]);
    isPlot(scene, [28.41, 60.29, 239, 194.95]);
  });
});

describe('a legend in a box its author stretched', () => {
  it('spreads its rows and its columns over it', () => {
    const tall = sceneOf({
      names: NAMES,
      legend: legendOf('r', { layout: boxOf(0.7, 0.1, 0.25, 0.8) }),
    });
    close(keysOf(tall), [
      [182, 48.59],
      [182, 107.25],
      [182, 165.92],
    ]);
    // The plot is where the automatic legend would leave it.
    isPlot(tall, [28.41, 11.1, 173, 194.95]);
    const wide = sceneOf({
      names: NAMES,
      legend: legendOf('b', { layout: boxOf(0.1, 0.8, 0.8, 0.15) }),
    });
    close(keysOf(wide), [
      [49.02, 189.75],
      [103.59, 189.75],
      [177.36, 189.75],
    ]);
  });
});

describe('a pie', () => {
  it('fills the room its legend and its title leave, 11 pt from their edges', () => {
    const PARTS = ['North', 'South east', 'West'];
    const discs = (legend: string, title = '') => {
      const [w] = sceneOf({ names: PARTS, legend, title, kind: 'pie' }).wedges;
      return [w!.cx, 220 - w!.cy, w!.r];
    };
    const [cx, cy, r] = discs(legendOf('b'));
    expect([cx, cy, r]).toEqual([125, expect.closeTo(97.96, 1), expect.closeTo(86.96, 1)]);
    expect(discs('')).toEqual([125, 110, 99]);
    const [, under] = discs('', TITLE);
    expect(under).toBeCloseTo(122.55, 1);
  });
});

it('a legend in the corner is written back there', () => {
  const chart = parseChart(
    strToU8(xmlOf({ names: NAMES, legend: legendOf('tr') })),
    defaultColorResolver,
  )!;
  expect(chart.legendPos).toBe('tr');
  expect(chartSpaceXml(chart)).toContain('<c:legendPos val="tr"/>');
});

// Kept as it was before Excel's print was measured: a legend of LibreOffice's lists
// every entry, each name in one line, its rows closer than Excel's.
describe("under layoutProfile 'libreoffice'", () => {
  const plain = (asked: Asked, w?: number, h?: number): ChartScene =>
    sceneOf(asked, w, h, { byLibreOffice: true });
  const MANY = Array.from({ length: 20 }, (_, i) => `N${i + 1}`);
  const listed = (scene: ChartScene, names: ReadonlyArray<string>): number =>
    scene.labels.filter((l) => names.includes(l.text)).length;

  it('a legend lists every entry, however many there are', () => {
    const asked = { names: MANY, legend: legendOf('r') };
    expect(listed(sceneOf(asked), MANY)).toBe(11);
    expect(listed(plain(asked), MANY)).toBe(20);
  });

  it('a long name stays in one line, and its rows are 14 pt apart at 10', () => {
    const scene = plain({ names: LONG, legend: legendOf('r') });
    expect(listed(scene, LONG)).toBe(3);
    const [first, second, third] = keysOf(scene).map(([, y]) => y);
    expect(second! - first!).toBeCloseTo(14, 6);
    expect(third! - second!).toBeCloseTo(14, 6);
  });

  it('the corner is the right side, as LibreOffice reads it', () => {
    const at = (pos: string) => keysOf(plain({ names: ABC, legend: legendOf(pos) }));
    expect(at('tr')).toEqual(at('r'));
  });

  it.each([
    ['r', '', [28.46, 11.1, 224.32, 194.99], 232.32, 92.23],
    ['b', TITLE, [28.46, 26.4, 239, 181.49], 96.89, 211.23],
    ['t', TITLE, [28.46, 42.4, 239, 194.99], 96.89, 33.63],
  ])(
    'the legend at %s, the title and the plot stand where they stood',
    (pos, title, plot, x, y) => {
      const scene = plain({ names: ABC, legend: legendOf(pos), title });
      plotOf(scene).forEach((at, i) => expect(at).toBeCloseTo(plot[i]!, 1));
      const [left, top] = keysOf(scene)[0]!;
      expect(left).toBeCloseTo(x, 1);
      expect(top).toBeCloseTo(y, 1);
      const at = scene.labels.find((l) => l.text === 'A title')?.y;
      expect(at).toBe(title ? 220 - 18 : undefined);
    },
  );

  it('says so to the chart on a slide', async () => {
    const xml = xmlOf({ names: MANY, legend: legendOf('r') });
    const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
    const chart = `<c:chart xmlns:c="${C}" xmlns:r="${R}" r:id="rId8"/>`;
    const deck = buildPptx(
      [
        `<p:graphicFrame><p:xfrm><a:off x="0" y="0"/><a:ext cx="3175000" cy="2794000"/></p:xfrm><a:graphic xmlns:a="${A}"><a:graphicData uri="${C}">${chart}</a:graphicData></a:graphic></p:graphicFrame>`,
      ],
      {
        media: { 'ppt/charts/chart1.xml': strToU8(xml) },
        slideRels: [`<Relationship Id="rId8" Type="${R}/chart" Target="../charts/chart1.xml"/>`],
      },
    );
    const regular = new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf'));
    const shapesIn = async (layoutProfile: 'ream' | 'libreoffice'): Promise<number> => {
      const { flow } = Ream.parse(deck);
      const registry = FontRegistry.fromBytes({ regular });
      const doc = await layoutStyledDocument(flow.body, { ...flow, registry, layoutProfile });
      return doc.pages[0]!.commands.filter((i) => i.type === 'shape').length;
    };
    // The keys that Excel leaves out.
    expect((await shapesIn('libreoffice')) - (await shapesIn('ream'))).toBe(9);
  });

  it('a pie is a twentieth smaller than its room, 4 pt from the edge', () => {
    const [slice] = plain({ names: ABC, legend: '', kind: 'pie' }).wedges;
    expect(slice!.r).toBeCloseTo(0.95 * 106, 6);
  });
});
