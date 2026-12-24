// §21.2.2.15 `c:bar3DChart`, `c:line3DChart` and `c:area3DChart` — bars, ribbons and slabs
// standing in a box that is seen in perspective, or one series behind another. Where Excel
// for Mac 16.118 prints the axes, the names and the values of our probe ch19, and in what light.

import { describe, expect, it } from 'vitest';

import { chartFaults } from './fixtures/chart-schema';
import { rec } from './fixtures/build-xls';
import type { Chart } from '@/core/document-model';
import type { ChartPolygon, ChartScene } from '@/core/drawingml/chart-geometry';
import { buildChartScene } from '@/core/drawingml/chart-geometry';
import { chartLosses } from '@/core/drawingml/chart-losses';
import { parseChart } from '@/core/drawingml/chart-parser';
import { chartSpaceXml } from '@/core/drawingml/chart-serializer';
import { defaultColorResolver } from '@/core/drawingml/colors';
import { parseBiffChart } from '@/excel/xls/biff-chart';

const NS =
  'xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" ' +
  'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"';
const SIZE = [250, 220] as const;
const SQUARE = '<c:rotX val="15"/><c:rotY val="20"/><c:depthPercent val="100"/><c:rAngAx val="1"/>';
const turned = (rotY: number): string => SQUARE.replace('rotY val="20"', `rotY val="${rotY}"`);
const PERSPECTIVE =
  '<c:rotX val="15"/><c:rotY val="20"/><c:depthPercent val="100"/><c:rAngAx val="0"/><c:perspective val="30"/>';
const VALUES = [
  [3, 5, 4, 8, 9],
  [2, 1, 4, 3, 5],
  [4, 2, 6, 1, 3],
];
const COLORS = ['640000', '006400', '000064'];

interface Parts {
  readonly tag?: 'bar' | 'line' | 'area';
  readonly view?: string;
  readonly grouping?: string;
  readonly barDir?: string;
  readonly rows?: ReadonlyArray<ReadonlyArray<number>>;
  readonly labels?: boolean;
  readonly inGroup?: string;
  readonly between?: string;
  readonly unit?: number;
  readonly backwards?: 'cat' | 'val' | 'ser';
  readonly titles?: boolean;
  readonly plot?: string;
  readonly walls?: string;
}
const listed = (values: ReadonlyArray<number | string>): string =>
  `<c:ptCount val="${values.length}"/>` +
  values.map((v, i) => `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`).join('');
const xmlOf = ({
  tag = 'bar',
  view = SQUARE,
  grouping = 'standard',
  barDir = 'col',
  rows = VALUES,
  labels = false,
  inGroup = '',
  between = 'between',
  unit = 2,
  backwards,
  titles = false,
  plot = '',
  walls = '',
}: Parts): string => {
  const series = rows.map(
    (values, s) =>
      `<c:ser><c:idx val="${s}"/><c:order val="${s}"/><c:tx><c:v>S${s + 1}</c:v></c:tx>` +
      `<c:spPr><a:solidFill><a:srgbClr val="${COLORS[s % COLORS.length]}"/></a:solidFill></c:spPr>` +
      `<c:cat><c:strLit>${listed(['a', 'b', 'c', 'd', 'e'])}</c:strLit></c:cat>` +
      `<c:val><c:numLit>${listed(values)}</c:numLit></c:val></c:ser>`,
  );
  const axis = (id: number, kind: 'cat' | 'val' | 'ser', title: string, side: string): string =>
    `<c:axId val="${id}"/><c:scaling><c:orientation val="${backwards === kind ? 'maxMin' : 'minMax'}"/></c:scaling>` +
    `<c:delete val="0"/><c:axPos val="${side}"/>${kind === 'val' ? '<c:majorGridlines/>' : ''}` +
    (titles
      ? `<c:title><c:tx><c:rich><a:bodyPr/><a:p><a:r><a:t>${title}</a:t></a:r></a:p></c:rich></c:tx></c:title>`
      : '') +
    `<c:majorTickMark val="out"/><c:tickLblPos val="nextTo"/><c:crossAx val="${id === 1 ? 2 : 1}"/><c:crosses val="autoZero"/>`;
  const thirdAxis = grouping === 'standard' ? 3 : 0;
  return (
    `<c:chartSpace ${NS}><c:chart><c:autoTitleDeleted val="1"/><c:view3D>${view}</c:view3D>${walls}<c:plotArea>${plot}` +
    `<c:${tag}3DChart>${tag === 'bar' ? `<c:barDir val="${barDir}"/>` : ''}<c:grouping val="${grouping}"/><c:varyColors val="0"/>` +
    series.join('') +
    (labels
      ? '<c:dLbls><c:showLegendKey val="0"/><c:showVal val="1"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="0"/><c:showBubbleSize val="0"/></c:dLbls>'
      : '') +
    `${inGroup}${tag === 'bar' ? '<c:gapWidth val="150"/><c:shape val="box"/>' : ''}` +
    `<c:axId val="1"/><c:axId val="2"/><c:axId val="${thirdAxis}"/></c:${tag}3DChart>` +
    `<c:catAx>${axis(1, 'cat', 'Along', 'b')}</c:catAx>` +
    `<c:valAx>${axis(2, 'val', 'Upright', 'l')}<c:crossBetween val="${between}"/><c:majorUnit val="${unit}"/></c:valAx>` +
    (thirdAxis ? `<c:serAx>${axis(3, 'ser', 'Deep', 'r')}</c:serAx>` : '') +
    '</c:plotArea><c:plotVisOnly val="1"/></c:chart>' +
    '<c:txPr><a:bodyPr/><a:p><a:pPr><a:defRPr sz="1000"/></a:pPr></a:p></c:txPr></c:chartSpace>'
  );
};
const read = (xml: string): Chart =>
  parseChart(new TextEncoder().encode(xml), defaultColorResolver, undefined, {})!;
const chartOf = (parts: Parts): Chart => read(xmlOf(parts));
/** As wide as Calibri's figures are. */
const measure = (text: string, size: number): number => text.length * size * 0.5035;
const sceneOf = (chart: Chart, byLibreOffice = false): ChartScene =>
  buildChartScene(chart, ...SIZE, measure, { byLibreOffice })!;

type Point = readonly [number, number];
/** How far the nearest line of a scene is, end for end, from one on the page, whose y runs down. */
const farOff = (scene: ChartScene, ends: readonly [Point, Point]): number => {
  const [from, to] = ends.map(([x, y]): Point => [x, SIZE[1] - y]) as [Point, Point];
  const away = (a: Point, b: Point): number => Math.hypot(a[0] - b[0], a[1] - b[1]);
  return Math.min(
    ...scene.polylines
      .filter(({ points }) => points.length === 2)
      .map(({ points: [a, b] }) =>
        Math.min(Math.max(away(a!, from), away(b!, to)), Math.max(away(a!, to), away(b!, from))),
      ),
  );
};
/** The ends of the axes as printed: the values', the categories', the series'. */
const PRINTED: Record<string, readonly [Parts, ReadonlyArray<readonly [Point, Point]>]> = {
  'columns one behind another': [
    {},
    [
      [
        [27.6, 175.9],
        [27.6, 56.5],
      ],
      [
        [27.6, 175.9],
        [191.3, 175.9],
      ],
      [
        [191.3, 175.9],
        [225, 150.4],
      ],
    ],
  ],
  '…turned to the left': [
    { view: turned(340) },
    [
      [
        [28.8, 149.8],
        [28.8, 30.3],
      ],
      [
        [64.3, 176.7],
        [237.4, 176.7],
      ],
      [
        [64.3, 176.7],
        [29, 149.8],
      ],
    ],
  ],
  'bars that lie, one behind another': [
    { barDir: 'bar' },
    [
      [
        [22.8, 175.9],
        [22.8, 50.5],
      ],
      [
        [22.8, 175.9],
        [199, 175.9],
      ],
      [
        [199, 175.9],
        [225, 156.5],
      ],
    ],
  ],
  'columns whose categories run backwards, their series named across from there': [
    { backwards: 'cat' },
    [
      [
        [221.2, 150.4],
        [221.2, 31.1],
      ],
      [
        [23.9, 175.9],
        [187.6, 175.9],
      ],
      [
        [24, 56.5],
        [57.5, 31.1],
      ],
    ],
  ],
  'columns that hang, their categories over the back of the box': [
    { backwards: 'val' },
    [
      [
        [27.6, 70.5],
        [27.6, 189.8],
      ],
      [
        [61.2, 45.1],
        [224.9, 45.1],
      ],
      [
        [191.3, 189.8],
        [225, 164.4],
      ],
    ],
  ],
  'lines in perspective': [
    { tag: 'line', view: PERSPECTIVE },
    [
      [
        [33.3, 159.4],
        [29, 38.2],
      ],
      [
        [33.3, 159.4],
        [196.7, 180],
      ],
      [
        [196.7, 180.4],
        [221, 147.5],
      ],
    ],
  ],
  'lines from one end of their axis to the other': [
    { tag: 'line', between: 'midCat' },
    [
      [
        [27.6, 161],
        [27.6, 71.4],
      ],
      [
        [27.6, 161],
        [191.3, 161],
      ],
      [
        [191.3, 161],
        [225, 135.5],
      ],
    ],
  ],
  'areas on each other': [
    { tag: 'area', grouping: 'stacked' },
    [
      [
        [27.8, 192.6],
        [27.8, 24.6],
      ],
      [
        [27.8, 192.6],
        [222.5, 192.6],
      ],
    ],
  ],
  '…from one end to the other, the last name past it': [
    { tag: 'area', grouping: 'stacked', between: 'midCat' },
    [
      [
        [27.8, 175.7],
        [27.8, 41.3],
      ],
      [
        [27.8, 175.7],
        [220.1, 175.7],
      ],
    ],
  ],
  '…in perspective': [
    { tag: 'area', grouping: 'stacked', view: PERSPECTIVE },
    [
      [
        [42, 169.4],
        [37, 18.2],
      ],
      [
        [42, 169.4],
        [213.7, 192],
      ],
    ],
  ],
};

const luma = (hex: string): number =>
  Math.max(...hex.match(/../g)!.map((channel) => parseInt(channel, 16))) / 0x64;
const seriesOf = (hex: string | undefined): number =>
  COLORS.findIndex((own) =>
    own
      .match(/../g)!
      .every((channel, i) => (channel === '00') === (hex!.slice(2 * i, 2 * i + 2) === '00')),
  );
const facesOf = (scene: ChartScene): ReadonlyArray<ChartPolygon> =>
  (scene.polygons ?? []).filter(({ fillHex }) => fillHex !== undefined);
const lightsOf = (scene: ChartScene): ReadonlyArray<number> =>
  [...new Set(facesOf(scene).map(({ fillHex }) => Math.round(luma(fillHex!) * 100) / 100))].sort();
const labelAt = (scene: ChartScene, text: string): Point => {
  const label = scene.labels.filter((l) => l.text === text).at(-1)!;
  const width = measure(text, label.sizePt);
  const left = { left: 0, center: width / 2, right: width }[label.align as 'left'];
  return [label.x - left, SIZE[1] - label.y];
};

describe('the box of a 3-D chart, where Excel prints it', () => {
  for (const [name, [parts, lines]] of Object.entries(PRINTED)) {
    it(`has ${name}`, () => {
      const scene = sceneOf(chartOf(parts));
      for (const ends of lines) expect(farOff(scene, ends)).toBeLessThan(0.9);
    });
  }

  it('names the first of its series alone where the axis has no room for more', () => {
    const named = (chart: Chart): Array<string> =>
      sceneOf(chart).labels.flatMap(({ text }) => (/^S\d$/.test(text) ? [text] : []));
    expect(named(chartOf({}))).toEqual(['S1']);
    expect(named(chartOf({ view: PERSPECTIVE }))).toEqual(['S1', 'S3']);
    // One of three charts of ours has a name fewer to the left of its box.
    expect(named(chartOf({ view: turned(340) }))).toEqual(['S1']);
  });

  /** The values of our probe ch21, in so many rows of five. */
  const rowsOf = (count: number): ReadonlyArray<ReadonlyArray<number>> =>
    Array.from({ length: count }, (_, i) => [0, 1, 2, 3, 4].map((k) => ((i * 3 + k * 5) % 9) + 1));
  const SEEN = '<c:rotX val="15"/><c:rotY val="20"/><c:rAngAx val="0"/><c:perspective val="30"/>';
  const seenAt = (rotY: number): string => SEEN.replace('"20"', `"${rotY}"`);
  const tilted = (rotX: number): string => SEEN.replace('"15"', `"${rotX}"`);
  const freely = (parts: Parts, byLibreOffice = false): ChartScene => {
    const xml = xmlOf({ tag: 'area', ...parts }).replace(/<c:majorUnit[^>]*>/, '');
    return sceneOf(read(xml), byLibreOffice);
  };
  const namesIn = (scene: ChartScene, which: RegExp): ReadonlyArray<string> =>
    scene.labels.flatMap(({ text }) => (which.test(text) ? [text] : []));

  it('names every second of six to twelve series, and has room for those alone', () => {
    const named = (rows: number, tag: Parts['tag'] = 'area'): ReadonlyArray<string> =>
      namesIn(freely({ rows: rowsOf(rows), tag }), /^S\d+$/);
    expect(named(6)).toEqual(['S1', 'S3', 'S5']);
    expect(named(8)).toEqual(['S1', 'S3', 'S5', 'S7']);
    expect(named(10)).toEqual(['S1', 'S3', 'S5', 'S7', 'S9']);
    expect(named(12, 'bar')).toEqual(['S1', 'S3', 'S5', 'S7', 'S9', 'S11']);
    // S9 ends 28 pt from the edge of the chart, as S7 would: no room is kept for S10.
    const [x, y] = labelAt(freely({ rows: rowsOf(10) }), 'S9');
    expect(Math.abs(x - 211.75)).toBeLessThan(1);
    expect(Math.abs(y - 152.68)).toBeLessThan(1);
  });

  it('names the last of an odd number of series as well, of thirteen too', () => {
    // rows5, rows7, rows7bars, rows9 and rows13 of our probe ch23.
    const named = (rows: number, tag: Parts['tag'] = 'area', byLibreOffice = false) =>
      namesIn(freely({ rows: rowsOf(rows), tag }, byLibreOffice), /^S\d+$/);
    expect(named(5)).toEqual(['S1', 'S3', 'S5']);
    expect(named(7)).toEqual(['S1', 'S3', 'S5', 'S7']);
    expect(named(7, 'bar')).toEqual(['S1', 'S3', 'S5', 'S7']);
    expect(named(9)).toEqual(['S1', 'S3', 'S5', 'S7', 'S9']);
    expect(named(13)).toEqual(['S1', 'S3', 'S5', 'S7', 'S9', 'S11', 'S13']);
    // LibreOffice has every third of thirteen.
    expect(named(9, 'area', true)).toEqual(['S1', 'S3', 'S5', 'S7', 'S9']);
    expect(named(13, 'area', true)).toEqual(['S1', 'S4', 'S7', 'S10', 'S13']);
    const [x, y] = labelAt(freely({ rows: rowsOf(7) }), 'S7');
    expect(Math.abs(x - 221.03)).toBeLessThan(1);
    expect(Math.abs(y - 155.08)).toBeLessThan(1);
  });

  it.each([
    [90, { S1: [70.62, 208.36], '10': [181.63, 17.32], a: [178.71, 136.84], e: [190.96, 188.2] }],
    [180, { S3: [224.51, 175.48], '10': [218.12, 29.56], a: [196.82, 194.92], e: [37.06, 194.92] }],
    [270, { S1: [161.91, 208.6], '9': [42.76, 47.56], a: [193.46, 188.44], e: [182.03, 138.52] }],
  ] as const)('is turned by a hair more than %i degrees', (rotY, printed) => {
    const scene = freely({ rows: rowsOf(3), view: seenAt(rotY) });
    for (const [text, [x, y]] of Object.entries(printed)) {
      const at = labelAt(scene, text);
      expect(Math.abs(at[0] - x), text).toBeLessThan(1);
      expect(Math.abs(at[1] - y), text).toBeLessThan(1);
    }
    // What runs into the depth has every second name there.
    const along = rotY === 180 ? ['S1', 'S3'] : ['a', 'c', 'e'];
    expect(namesIn(scene, rotY === 180 ? /^S/ : /^[a-e]$/)).toEqual(along);
  });

  it('is turned by just that in LibreOffice, but for the half of a turn', () => {
    const sideOf = (rotY: number, text: string): number =>
      labelAt(freely({ rows: rowsOf(3), view: seenAt(rotY) }, true), text)[0];
    expect(sideOf(90, 'c')).toBeLessThan(125);
    expect(sideOf(180, 'S1')).toBeGreaterThan(125);
    expect(sideOf(270, 'c')).toBeLessThan(125);
  });

  it('has its values as far off their axis however it slants, two of them on a short one', () => {
    const above = freely({ rows: rowsOf(3), view: tilted(75) });
    expect(namesIn(above, /^\d+$/)).toEqual(['0', '10']);
    expect(namesIn(freely({ rows: rowsOf(3), view: tilted(75) }, true), /^\d+$/)).toHaveLength(3);
    const below = freely({ rows: rowsOf(3), view: tilted(-60) });
    const ends = [labelAt(above, '10')[0], labelAt(above, '0')[0], labelAt(below, '0')[0]];
    for (const [i, x] of [9.51, 29.06, 16.7].entries())
      expect(Math.abs(ends[i]! - x)).toBeLessThan(0.6);
  });

  it('has the first series at the back where their axis runs backwards, still named', () => {
    const [ahead, back] = [chartOf({}), chartOf({ backwards: 'ser' })].map((c) => sceneOf(c));
    const paintedLast = (scene: ChartScene): number => seriesOf(facesOf(scene).at(-1)!.fillHex);
    expect([paintedLast(ahead!), paintedLast(back!)]).toEqual([0, 2]);
    const [x, y] = labelAt(back!, 'S1');
    expect(x).toBeCloseTo(228.56, -0.3);
    expect(y).toBeCloseTo(158.68, -0.3);
  });

  it('rules its axes at zero and along its foot where values lie under it', () => {
    const under = chartOf({ rows: [[3, -5, 4, 8, -3], ...VALUES.slice(1)] });
    const flat = sceneOf(under);
    // The categories' axis and the series', each where zero is and at the least of the values.
    const levelIn = ({ polylines }: ChartScene): ReadonlyArray<number> =>
      polylines.flatMap(({ points: [a, b] }) =>
        Math.abs(a![1] - b![1]) < 1e-6 && Math.abs(a![0] - b![0]) > 100 ? [Math.round(a![1])] : [],
      );
    expect(new Set(levelIn(flat)).size).toBe(2);
    expect(levelIn(sceneOf(under, true))).toHaveLength(1);
  });

  it('has the title of its series level beside them, as wide as it is', () => {
    const chart = chartOf({ titles: true });
    const titles = sceneOf(chart).labels.filter(({ text }) => /^(Along|Upright|Deep)$/.test(text));
    expect(titles.map(({ text, rotationDeg }) => [text, rotationDeg ?? 0])).toEqual([
      ['Upright', 90],
      ['Along', 0],
      ['Deep', 0],
    ]);
  });
});

describe('what stands in the box', () => {
  it('is lit by the way its sides are turned', () => {
    expect(lightsOf(sceneOf(chartOf({})))).toEqual([0.64, 0.76, 1]);
    // At right angles the left side of a bar is darker than the right one.
    expect(lightsOf(sceneOf(chartOf({ view: turned(340) })))).toEqual([0.4, 0.76, 1]);
    expect(lightsOf(sceneOf(chartOf({ view: PERSPECTIVE })))).toEqual([0.64, 0.76, 1]);
  });

  it('is painted from the back of the box to the front', () => {
    for (const tag of ['bar', 'line', 'area'] as const) {
      const order = facesOf(sceneOf(chartOf({ tag }))).map(({ fillHex }) => seriesOf(fillHex));
      expect(order).toEqual([...order].sort((a, b) => b - a));
      expect(new Set(order).size).toBe(3);
    }
    // From behind, the first series is the furthest.
    const behind = facesOf(sceneOf(chartOf({ view: PERSPECTIVE.replace('"20"', '"200"') })));
    expect(seriesOf(behind[0]!.fillHex)).toBe(0);
    expect(seriesOf(behind.at(-1)!.fillHex)).toBe(2);
  });

  it('has the slopes of an area lit on the side the view shows', () => {
    // Up on the left of a peak and down on its right: turned the other way the light changes sides.
    const peak = (view: string): ReadonlyArray<number> => {
      const chart = chartOf({ tag: 'area', view, rows: [[0, 9, 0]] });
      return facesOf(sceneOf(chart)).map(({ fillHex }) => luma(fillHex!));
    };
    const [right, left] = [peak(PERSPECTIVE), peak(PERSPECTIVE.replace('"20"', '"340"'))];
    expect(right.length).toBeGreaterThan(2);
    const sorted = (lights: ReadonlyArray<number>) => [...lights].sort((a, b) => a - b);
    for (const [i, light] of sorted(right).entries())
      expect(light).toBeCloseTo(sorted(left)[i]!, 1);
    expect(right).not.toEqual(left);
  });

  it('is lit from the front and the end of the categories until it is turned past a square', () => {
    // Each face of a slab by its series and how bright it is, of a chart one of whose sides shows.
    const lit = (view: string): ReadonlyArray<string> => {
      const scene = sceneOf(
        chartOf({
          tag: 'area',
          view,
          rows: [
            [1, 9, 1],
            [1, 9, 1],
            [1, 9, 1],
          ],
        }),
      );
      const faces = facesOf(scene).map(
        ({ fillHex }) => [seriesOf(fillHex), luma(fillHex!)] as const,
      );
      return [...new Set(faces.map(([of, light]) => `${of} ${light.toFixed(1)}`))].sort();
    };
    const at = (rotY: number): string => PERSPECTIVE.replace('"20"', `"${rotY}"`);
    // Of 90 and 270 the first series shows its back and the last its front.
    for (const rotY of [90, 270]) {
      expect(lit(at(rotY))).toContain('0 0.4');
      expect(lit(at(rotY))).not.toContain('0 1.0');
      expect(lit(at(rotY))).toContain('2 1.0');
    }
    for (const rotY of [20, 135, 180, 200]) expect(lit(at(rotY))).toContain('0 1.0');
    // At right angles what rises is as dark as a bar's left side where the box is turned to the left.
    expect(lit(turned(200))).toEqual(expect.arrayContaining(['0 0.4', '0 1.0']));
  });

  it('is labelled over the front of a column and past the end of a bar that lies', () => {
    const printed = (parts: Parts, text: string, at: Point): void => {
      const [x, y] = labelAt(sceneOf(chartOf({ ...parts, labels: true })), text);
      expect(Math.abs(x - at[0])).toBeLessThan(0.5);
      expect(Math.abs(y - at[1])).toBeLessThan(0.5);
    };
    const rows = [[3, 5, 4, 8, 9], VALUES[1]!];
    printed({}, '9', [175.27, 59.32]);
    printed({ rows, grouping: 'clustered', view: PERSPECTIVE, unit: 1 }, '9', [191.18, 17.32]);
    printed({ rows, grouping: 'clustered', view: PERSPECTIVE, unit: 1 }, '8', [153.21, 33.88]);
    printed(
      { rows, grouping: 'clustered', view: PERSPECTIVE, barDir: 'bar', unit: 5 },
      '9',
      [203.24, 45.16],
    );
  });

  it('drops a line from each point of an area or a ribbon to the axis', () => {
    const drop =
      '<c:dropLines><c:spPr><a:ln w="9525"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:ln></c:spPr></c:dropLines>';
    for (const tag of ['area', 'line'] as const) {
      const chart = chartOf({ tag, inGroup: drop });
      const dropped = (sceneOf(chart).polygons ?? []).filter(
        ({ strokeHex }) => strokeHex === 'FF0000',
      );
      expect(dropped).toHaveLength(15);
      for (const {
        points: [a, b],
      } of dropped)
        expect(a![0]).toBeCloseTo(b![0], 6);
      expect(chartLosses(chart)).toEqual([]);
    }
  });

  it('has walls in the light they stand in', () => {
    const fill = (hex: string): string =>
      `<c:spPr><a:solidFill><a:srgbClr val="${hex}"/></a:solidFill></c:spPr>`;
    const walls = `<c:floor>${fill('646464')}</c:floor><c:sideWall>${fill('640000')}</c:sideWall><c:backWall>${fill('006400')}</c:backWall>`;
    const fills = (byLibreOffice: boolean) =>
      (sceneOf(chartOf({ view: PERSPECTIVE, walls }), byLibreOffice).walls ?? []).map(
        (w) => w.fillHex,
      );
    expect(fills(false)).toEqual(['006400', '400000', '4C4C4C']);
    expect(fills(true)).toEqual(['006400', '640000', '646464']);
  });
});

describe('a 3-D chart that is written again', () => {
  it('is one by the schema, and the same chart', () => {
    const cases: ReadonlyArray<Parts> = [
      {},
      { backwards: 'ser', titles: true },
      { backwards: 'val', view: PERSPECTIVE },
      { barDir: 'bar' },
      { tag: 'line', inGroup: '<c:dropLines/>' },
      { tag: 'area', grouping: 'stacked', view: PERSPECTIVE },
    ];
    for (const parts of cases) {
      const chart = chartOf(parts);
      const xml = chartSpaceXml(chart);
      expect(chartFaults(xml)).toEqual([]);
      const again = read(xml);
      const { bar3D, layers3D, grouping, barDir, valAxisReversed, seriesAxis } = chart;
      expect(again).toMatchObject(
        JSON.parse(
          JSON.stringify({ bar3D, layers3D, grouping, barDir, valAxisReversed, seriesAxis }),
        ),
      );
      expect(again.lineGroups?.length).toBe(chart.lineGroups?.length);
      expect(facesOf(sceneOf(again))).toEqual(facesOf(sceneOf(chart)));
    }
  });
});

describe('the depth of an .xls chart', () => {
  const none = new Uint8Array(0);
  const block = (type: number, data: Uint8Array, body: ReadonlyArray<Uint8Array>) => [
    rec(type, data),
    rec(0x1033, none),
    ...body,
    rec(0x1034, none),
  ];
  const bytes = (...values: ReadonlyArray<number>): Uint8Array =>
    Uint8Array.from(values.flatMap((v) => [v & 0xff, (v >> 8) & 0xff]));
  /** …a group of a kind, seen turned by 20 and tilted by 15 degrees, by so many flags. */
  const depthOf = (kind: number, data: Uint8Array, flags: number): Chart => {
    const seriesAt = (row: number) =>
      block(0x1003, new Uint8Array(12), [
        rec(0x1051, Uint8Array.of(1, 2, 0, 0, 0, 0, 11, 0, 0x3b, 0, 0, row, 0, row, 0, 0, 0, 4, 0)),
      ]);
    const records = block(0x1002, new Uint8Array(16), [
      ...VALUES.flatMap((_, row) => seriesAt(row)),
      ...block(0x1041, new Uint8Array(18), [
        ...block(0x1014, new Uint8Array(20), [
          rec(kind, data),
          rec(0x103a, bytes(20, 15, 30, 100, 100, 150, flags)),
        ]),
      ]),
    ]).map((r) => ({ type: r[0]! | (r[1]! << 8), data: r.subarray(4) }));
    const cells = VALUES.flatMap((values, row) =>
      values.map((v, column) => ({ row, column, type: 'n' as const, rawValue: String(v) })),
    );
    return parseBiffChart(records, { cells }, [])!;
  };

  it('has bars in perspective, side by side or one behind another', () => {
    const bars = bytes(0, 150, 0);
    expect(depthOf(0x1017, bars, 1).bar3D).toMatchObject({ rotX: 15, rotY: 20, perspective: 30 });
    expect(depthOf(0x1017, bars, 1).grouping).toBe('standard');
    expect(depthOf(0x1017, bars, 3).grouping).not.toBe('standard');
    // …and those that lie as well.
    expect(depthOf(0x1017, bytes(0, 150, 1), 1)).toMatchObject({
      barDir: 'bar',
      grouping: 'standard',
    });
  });

  it('has lines as ribbons, filled as areas are', () => {
    const chart = depthOf(0x1018, bytes(0), 1);
    expect(chart.layers3D).toMatchObject({ rotX: 15, rotY: 20, perspective: 30, gapDepth: 150 });
    // The first three fills of the palette, and no marker on any.
    expect(chart.series.map(({ marker, colorHex }) => [marker, colorHex])).toEqual([
      [undefined, '9999FF'],
      [undefined, '993366'],
      [undefined, 'FFFFCC'],
    ]);
    expect(facesOf(sceneOf(chart)).length).toBeGreaterThan(8);
    expect(chartLosses(chart)).toEqual([]);
  });
});
