// §21.2.2.153 c:radarChart — a radar chart: a spoke for each category, the first upright
// and the rest clockwise. The places are Excel for Mac's, from its print of our probe
// x9l: four categories in a chart of 325 × 182pt, its labels in 10pt.

import { describe, expect, it } from 'vitest';

import type { Chart } from '@/core/document-model';
import type { ChartScene } from '@/core/drawingml/chart-geometry';
import { buildChartScene } from '@/core/drawingml/chart-geometry';
import { parseChart } from '@/core/drawingml/chart-parser';
import { chartSpaceXml } from '@/core/drawingml/chart-serializer';
import { defaultColorResolver } from '@/core/drawingml/colors';

const NS =
  'xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" ' +
  'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"';
const read = (xml: string): Chart =>
  parseChart(new TextEncoder().encode(xml), defaultColorResolver, undefined, {})!;

type Values = ReadonlyArray<number | string | undefined>;
const points = (tag: 'cat' | 'val', values: Values): string => {
  const kind = tag === 'cat' ? 'str' : 'num';
  const pts = values.map((v, i) =>
    v === undefined ? '' : `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`,
  );
  const cache = `<c:ptCount val="${values.length}"/>${pts.join('')}`;
  return `<c:${tag}><c:${kind}Ref><c:f>S!A1</c:f><c:${kind}Cache>${cache}</c:${kind}Cache></c:${kind}Ref></c:${tag}>`;
};
const INKS = ['C00000', '0070C0'];
interface Asked {
  readonly series?: ReadonlyArray<Values>;
  readonly categories?: ReadonlyArray<string>;
  readonly style?: 'standard' | 'marker' | 'filled';
  readonly blanksAs?: 'gap' | 'zero' | 'span';
  /** In each series, after its fill. */
  readonly more?: string;
  readonly catAxis?: string;
  readonly valAxis?: string;
  readonly legend?: boolean;
  readonly layout?: string;
}
const radar = (asked: Asked = {}): Chart => {
  const { series = [[30, 45, 60, 90]], style = 'standard', blanksAs = 'gap', more = '' } = asked;
  const { categories = ['a', 'b', 'c', 'd'], catAxis = '', valAxis = '', layout = '' } = asked;
  const ink = (k: number): string => `<a:solidFill><a:srgbClr val="${INKS[k]}"/></a:solidFill>`;
  const sers = series.map(
    (values, k) =>
      `<c:ser><c:idx val="${k}"/><c:order val="${k}"/><c:tx><c:v>S${k}</c:v></c:tx><c:spPr>` +
      `${style === 'filled' ? ink(k) : `<a:ln w="28575">${ink(k)}</a:ln>`}</c:spPr>${more}` +
      `${points('cat', categories)}${points('val', values)}</c:ser>`,
  );
  return read(
    `<c:chartSpace ${NS}><c:chart><c:plotArea>${layout}<c:radarChart><c:radarStyle val="${style}"/>` +
      `${sers.join('')}<c:axId val="1"/><c:axId val="2"/></c:radarChart>` +
      `<c:catAx><c:axId val="1"/>${catAxis}<c:axPos val="b"/><c:majorGridlines/><c:crossAx val="2"/></c:catAx>` +
      `<c:valAx><c:axId val="2"/>${valAxis}<c:axPos val="l"/><c:majorGridlines/>` +
      '<c:majorTickMark val="cross"/><c:crossAx val="1"/></c:valAx></c:plotArea>' +
      `${asked.legend ? '<c:legend><c:legendPos val="r"/></c:legend>' : ''}` +
      `<c:dispBlanksAs val="${blanksAs}"/></c:chart></c:chartSpace>`,
  );
};

const SIZE = [325, 182] as const;
const width = (t: string, sizePt = 10): number => t.length * sizePt * 0.5;
const sceneOf = (chart: Chart): ChartScene => buildChartScene(chart, ...SIZE, width)!;
/** The middle of a chart without a legend, and how far Excel has its spokes reach. */
const [CX, CY, R] = [162.5, 91, 69.9];
/** Points as they stand from that middle, along the spokes, in the axis' 0 to 100. */
const from = (places: ReadonlyArray<readonly [number, number]>, r = R) =>
  places.map(([x, y]) => [
    Math.round(((x - CX) / r) * 100) + 0,
    Math.round(((y - CY) / r) * 100) + 0,
  ]);
const linesOf = (scene: ChartScene, hex = INKS[0]) =>
  scene.polylines.filter((l) => l.strokeHex === hex).map((l) => from(l.points));

describe('a radar chart', () => {
  it('stands its spokes, rings and labels where Excel prints them', () => {
    const scene = sceneOf(radar());
    const spokes = scene.polylines.filter((l) => l.strokeHex !== INKS[0]);
    expect(spokes.map((l) => from(l.points))).toEqual([
      [
        [0, 0],
        [0, 100],
      ],
      [
        [0, 0],
        [100, 0],
      ],
      [
        [0, 0],
        [0, -100],
      ],
      [
        [0, 0],
        [-100, 0],
      ],
    ]);
    // Rings at 20, 40, 60, 80 and 100, each from spoke to spoke and back.
    expect(scene.gridlines!.map((l) => from(l.points))).toEqual(
      [20, 40, 60, 80, 100].map((v) => [
        [0, v],
        [v, 0],
        [0, -v],
        [-v, 0],
        [0, v],
      ]),
    );
    const label = (text: string) => {
      const { x, y, align } = scene.labels.find((l) => l.text === text)!;
      return [align, x - CX, y - CY] as const;
    };
    const near = (text: string, align: string, x: number, y: number) => {
      const [side, dx, dy] = label(text);
      expect(side).toBe(align);
      expect(Math.abs(dx - x)).toBeLessThan(0.3);
      expect(Math.abs(dy - y)).toBeLessThan(0.3);
    };
    // The print is drawn at 0.79 of its size: 131.93 … 123.6 there is 10.5pt.
    near('0', 'right', -10.5, -3.8);
    near('100', 'right', -10.5, R - 3.87);
    near('a', 'center', 0, R + 6.7);
    near('c', 'center', 0, -R - 12.7);
    near('b', 'left', R + 2.7, -3.1);
    near('d', 'right', -R - 2.7, -3.1);
  });

  it('joins each series all the way round, through its values', () => {
    const scene = sceneOf(
      radar({
        series: [
          [30, 45, 60, 90],
          [80, 70, 50, 40],
        ],
      }),
    );
    expect(linesOf(scene)).toEqual([
      [
        [0, 30],
        [45, 0],
        [0, -60],
        [-90, 0],
        [0, 30],
      ],
    ]);
    expect(linesOf(scene, INKS[1])).toEqual([
      [
        [0, 80],
        [70, 0],
        [0, -50],
        [-40, 0],
        [0, 80],
      ],
    ]);
    expect(scene.marks).toEqual([]);
  });

  it('marks its points where its style is of markers, and its legend with them', () => {
    const scene = sceneOf(radar({ style: 'marker', legend: true }));
    // Four points and one key, the first automatic symbol a diamond of four corners.
    expect(scene.marks!.map((m) => m.points.length)).toEqual([4, 4, 4, 4, 4]);
    const plain = '<c:marker><c:symbol val="none"/></c:marker>';
    expect(sceneOf(radar({ style: 'marker', legend: true, more: plain })).marks).toEqual([]);
  });

  it('breaks its line at a point without a value, and runs past one of #N/A', () => {
    const broken = sceneOf(radar({ series: [[30, undefined, 60, 90]] }));
    // From the third round to the first.
    expect(linesOf(broken)).toEqual([
      [
        [0, -60],
        [-90, 0],
        [0, 30],
      ],
    ]);
    for (const past of [
      radar({ series: [[30, '#N/A', 60, 90]] }),
      radar({ series: [[30, undefined, 60, 90]], blanksAs: 'span' }),
    ]) {
      expect(linesOf(sceneOf(past))).toEqual([
        [
          [0, 30],
          [0, -60],
          [-90, 0],
          [0, 30],
        ],
      ]);
    }
    const zero = radar({ series: [[30, undefined, 60, 90]], blanksAs: 'zero' });
    expect(linesOf(sceneOf(zero))).toEqual([
      [
        [0, 30],
        [0, 0],
        [0, -60],
        [-90, 0],
        [0, 30],
      ],
    ]);
  });

  it('fills the area inside each series, under the spokes', () => {
    const scene = sceneOf(radar({ style: 'filled', series: [[30, 45, 60, 90]], legend: true }));
    const [area, ...others] = scene.polygons!;
    expect(others).toEqual([]);
    expect(area).toMatchObject({ fillHex: INKS[0] });
    const middle = scene.gridlines![0]!.points[0]![0];
    const inPlot = area!.points.map(([x, y]) => [x + CX - middle, y] as const);
    expect(from(inPlot)).toEqual([
      [0, 30],
      [45, 0],
      [0, -60],
      [-90, 0],
    ]);
    expect(scene.polylines).toHaveLength(4);
    // Its key is a square of its colour, not a line.
    expect(scene.rects).toMatchObject([{ fillHex: INKS[0] }]);
    // Cut to the middle where there is no value.
    const cut = sceneOf(radar({ style: 'filled', series: [[30, undefined, 60, 90]] }));
    expect(from(cut.polygons![0]!.points)).toEqual([
      [0, 30],
      [0, 0],
      [0, -60],
      [-90, 0],
    ]);
  });

  it('rules its spokes as the value axis is, and none where that has no line', () => {
    const none = '<c:spPr><a:ln><a:noFill/></a:ln></c:spPr>';
    const scene = sceneOf(radar({ valAxis: none }));
    expect(scene.polylines.map((l) => l.strokeHex)).toEqual([INKS[0]]);
    expect(scene.gridlines).toHaveLength(5);
    const deleted = sceneOf(radar({ valAxis: '<c:delete val="1"/>' }));
    expect(deleted.labels.map((l) => l.text)).toEqual(['a', 'b', 'c', 'd']);
    const unnamed = sceneOf(radar({ catAxis: '<c:tickLblPos val="none"/>' }));
    expect(unnamed.labels.map((l) => l.text)).toEqual(['0', '20', '40', '60', '80', '100']);
  });

  it('gives way to long names beside it, and fills the box its author gave it', () => {
    const edge = ({ labels }: ChartScene) =>
      Math.max(...labels.filter((l) => l.align === 'left').map((l) => l.x + width(l.text)));
    const long = sceneOf(radar({ categories: ['a', 'Twenty letters of it', 'c', 'd'] }));
    expect(edge(long)).toBeLessThan(SIZE[0] - 5);
    expect(long.gridlines!.at(-1)!.points[0]![1] - CY).toBeLessThan(R - 10);
    // One with no room even so stands on lines, and the first category's alone does not.
    const name = 'A name of a good deal more than thirty letters';
    const wrapped = sceneOf(radar({ categories: [name, name, 'c', 'd'] }));
    expect(edge(wrapped)).toBeLessThan(SIZE[0] - 5);
    const words = wrapped.labels.filter((l) => l.align === 'left');
    expect(words.map((l) => l.text).join(' ')).toBe(name);
    expect(words.length).toBeGreaterThan(1);
    expect(wrapped.labels.some((l) => l.text === name)).toBe(true);
    const boxed = sceneOf(
      radar({
        layout:
          '<c:layout><c:manualLayout><c:layoutTarget val="inner"/><c:xMode val="edge"/>' +
          '<c:yMode val="edge"/><c:x val="0.2"/><c:y val="0.25"/><c:w val="0.6"/><c:h val="0.5"/>' +
          '</c:manualLayout></c:layout>',
      }),
    );
    expect(from(boxed.gridlines!.at(-1)!.points, 45.5)[0]).toEqual([0, 100]);
  });

  it('labels its points away from the middle', () => {
    const shown = '<c:dLbls><c:showVal val="1"/></c:dLbls>';
    const { labels } = sceneOf(radar({ series: [[31, 46, 61, 91]], more: shown }));
    const at = (text: string) => labels.find((l) => l.text === text)!;
    expect(at('31').y).toBeGreaterThan(CY + R * 0.31);
    expect(at('46')).toMatchObject({ align: 'left' });
    expect(at('61').y).toBeLessThan(CY - R * 0.61);
    expect(at('91')).toMatchObject({ align: 'right' });
  });

  it('runs the other way round where its categories are reversed', () => {
    const maxMin = '<c:scaling><c:orientation val="maxMin"/></c:scaling>';
    const scene = sceneOf(radar({ catAxis: maxMin }));
    expect(linesOf(scene)).toEqual([
      [
        [0, 30],
        [-45, 0],
        [0, -60],
        [90, 0],
        [0, 30],
      ],
    ]);
    expect(scene.labels.find((l) => l.text === 'b')).toMatchObject({ align: 'right' });
  });

  it('draws no more spokes, rings or names than can be told apart', () => {
    const many = Array.from({ length: 50_000 }, (_, i) => i % 7);
    const scene = sceneOf(radar({ series: [many], categories: many.map(String) }));
    const spokes = scene.polylines.filter((l) => l.strokeHex !== INKS[0]);
    expect(spokes.length).toBeLessThan(500);
    expect(scene.gridlines![0]!.points.length).toBeLessThan(500);
    expect(scene.labels.length).toBeLessThan(60);
    // Of a few there are all.
    const few = Array.from({ length: 24 }, (_, i) => String(i));
    const clock = sceneOf(radar({ categories: few, series: [few.map(Number)] }));
    expect(clock.polylines).toHaveLength(25);
  });

  it('is written back as it was read', () => {
    for (const style of ['standard', 'marker', 'filled'] as const) {
      const chart = radar({
        style,
        series: [
          [30, undefined, 60, 90],
          [80, 70, 50, 40],
        ],
      });
      const xml = chartSpaceXml(chart);
      expect(xml).toContain(`<c:radarChart><c:radarStyle val="${style}"/>`);
      // CT_RadarSer has no c:smooth.
      expect(xml).not.toContain('c:smooth');
      const again = read(xml);
      expect(again).toMatchObject({ type: 'radar', radarStyle: style });
      const shapes = ({ polylines, polygons, marks }: ChartScene) => ({
        polylines,
        polygons,
        marks,
      });
      expect(shapes(sceneOf(again))).toEqual(shapes(sceneOf(chart)));
    }
  });
});
