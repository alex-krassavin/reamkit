// §21.2.2.153 c:radarChart — a radar chart: a spoke for each category, the first upright
// and the rest clockwise. The places are Excel for Mac's, from its prints of our probes
// x9l — four categories in a chart of 325 × 182pt, its labels in 10pt — and rad1 and
// rad2, of 260 × 180pt and as said.

import { describe, expect, it } from 'vitest';

import type { Chart } from '@/core/document-model';
import type { ChartLabel, ChartScene } from '@/core/drawingml/chart-geometry';
import { buildChartScene } from '@/core/drawingml/chart-geometry';
import { parseChart } from '@/core/drawingml/chart-parser';
import { chartSpaceXml } from '@/core/drawingml/chart-serializer';
import { forEachChartText } from '@/core/drawingml/chart-strings';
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
  /** The category axis' own gridlines, which have Excel rule the spokes. */
  readonly catGrid?: string;
  readonly valAxis?: string;
  /** The value axis' own `c:spPr`. */
  readonly valLine?: string;
  readonly marks?: 'cross' | 'out' | 'in' | 'none';
  readonly legend?: boolean;
  readonly layout?: string;
  /** The size of all its text, 10pt unless given. */
  readonly textPt?: number;
}
const radar = (asked: Asked = {}): Chart => {
  const { series = [[30, 45, 60, 90]], style = 'standard', blanksAs = 'gap', more = '' } = asked;
  const { categories = ['a', 'b', 'c', 'd'], catAxis = '', valAxis = '', layout = '' } = asked;
  const { catGrid = '<c:majorGridlines/>', valLine = '', marks = 'cross' } = asked;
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
      `<c:catAx><c:axId val="1"/>${catAxis}<c:delete val="0"/><c:axPos val="b"/>${catGrid}<c:crossAx val="2"/></c:catAx>` +
      `<c:valAx><c:axId val="2"/>${valAxis}<c:delete val="0"/><c:axPos val="l"/><c:majorGridlines/>` +
      `<c:majorTickMark val="${marks}"/><c:minorTickMark val="none"/>${valLine}<c:crossAx val="1"/></c:valAx></c:plotArea>` +
      `${asked.legend ? '<c:legend><c:legendPos val="r"/><c:overlay val="0"/></c:legend>' : ''}` +
      `<c:dispBlanksAs val="${blanksAs}"/></c:chart>` +
      (asked.textPt
        ? `<c:txPr><a:bodyPr/><a:p><a:pPr><a:defRPr sz="${asked.textPt * 100}"/></a:pPr></a:p></c:txPr>`
        : '') +
      '</c:chartSpace>',
  );
};

const SIZE = [325, 182] as const;
/** A value axis line with a colour of its own, which Excel rules the spokes in. */
const RULED_IN = '00B050';
const RULED = '<c:spPr><a:ln><a:solidFill><a:srgbClr val="00B050"/></a:solidFill></a:ln></c:spPr>';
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

/** The lines that begin in the middle: its spokes, apart from the marks across them. */
const spokesOf = (scene: ChartScene) =>
  scene.polylines.filter(
    (l) => l.strokeHex !== INKS[0] && Math.hypot(l.points[0]![0] - CX, l.points[0]![1] - CY) < 0.01,
  );
const marksOf = (scene: ChartScene) =>
  scene.polylines.filter((l) => l.strokeHex !== INKS[0] && !spokesOf(scene).includes(l));

describe('a radar chart', () => {
  it('stands its spokes, rings and labels where Excel prints them', () => {
    const scene = sceneOf(radar());
    const spokes = spokesOf(scene);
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
    near('0', 'right', -10.14, -3.8);
    near('100', 'right', -10.14, R - 3.87);
    near('a', 'center', 0, R + 6.7);
    near('c', 'center', 0, -R - 12.7);
    near('b', 'center', R * 1.04 + 2.5, -3.1);
    near('d', 'center', -R * 1.04 - 2.5, -3.1);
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
    expect(scene.polylines.filter((l) => l.points[0]![0] === middle)).toHaveLength(4);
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

  // Widths in 10pt Calibri, as Excel set these words.
  const WORDS: Record<string, number> = {
    ...{ North: 24.2, America: 33.8, South: 23.2, and: 15.2, Central: 29.3, Eastern: 30.2 },
    ...{ Europe: 29, Average: 33, early: 20.5, reading: 30.7, score: 22, Asia: 16.8, '…': 6.9 },
  };
  const calibri = (text: string, sizePt = 10): number =>
    (sizePt / 10) *
    (text.match(/…|[^ …]+| /g) ?? []).reduce((w, word) => w + (WORDS[word] ?? 2.26), 0);
  const REGIONS = [
    ...['North America', 'South and Central America', 'Eastern Europe'],
    ...['Average early reading score', 'Asia'],
  ];
  const SOUTH = ['South and', 'Central', 'America'];
  const [CUT, CUT_SHORT] = [['South and', 'Central…'], ['South and…']];

  it.each([
    // names, width, height, text size: the circle's radius, and the second name's lines.
    [4, 260, 180, 10, 56.6, SOUTH],
    [5, 260, 180, 10, 56.6, SOUTH],
    [6, 260, 180, 10, 56.6, SOUTH],
    [7, 260, 180, 10, 44.4, CUT],
    [8, 260, 180, 10, 63.4, CUT],
    [10, 260, 180, 10, 63.4, CUT],
    [12, 260, 180, 10, 68.9, CUT_SHORT],
    [16, 260, 180, 10, 68.9, CUT_SHORT],
    [5, 180, 180, 10, 45.4, ['South', 'and', 'Central', 'America']],
    [5, 360, 180, 10, 56.6, ['South and Central', 'America']],
    [5, 480, 180, 10, 68.9, ['South and Central America']],
    [5, 260, 120, 10, 26.6, CUT_SHORT],
    [5, 260, 300, 10, 63.4, SOUTH],
    [8, 400, 300, 10, 100.3, ['South and Central', 'America']],
    [12, 400, 300, 10, 100.3, ['South and Central', 'America']],
    [5, 260, 180, 14, 60, CUT],
    [6, 260, 180, 14, 60, CUT],
    [5, 260, 180, 7, 68.7, ['South and Central', 'America']],
  ])(
    'gives %i long names in %i × %ipt, in %ipt, the room Excel gives them (rad1, rad2)',
    (count, w, h, textPt, radius, second) => {
      const names = Array.from({ length: count }, (_, i) => REGIONS[i % 5]!);
      const values = names.map((_, i) => 1 + ((3 * i) % 5));
      const chart = radar({ categories: names, series: [values], textPt });
      const scene = buildChartScene(chart, w, h, calibri)!;
      const r = scene.gridlines!.at(-1)!.points[0]![1] - h / 2;
      expect(Math.abs(r - radius)).toBeLessThan(1);
      // The second name stands to the right of the first, and over the third.
      const words = scene.labels.filter((l) => l.align === 'center');
      const first = words.findIndex((l) => l.text.startsWith('South'));
      expect(words.slice(first, first + second.length).map((l) => l.text)).toEqual(second);
      expect(words[first + second.length]?.text).toMatch(/^Eastern/);
      // Its lines are centred on the widest of them, with its near edge 1.04 r out.
      const cutBy = (text: string) => (text.endsWith('…') ? calibri('…', textPt) / 2 : 0);
      const [{ x, text }] = words.slice(first) as [ChartLabel];
      const out = x - cutBy(text) - w / 2;
      const half = Math.max(...second.map((l) => calibri(l.replace('…', ''), textPt))) / 2;
      expect(out - half).toBeCloseTo(1.04 * r * Math.sin((2 * Math.PI) / count), 1);
    },
  );

  it('breaks a word wider than its room, and fills the box its author gave it', () => {
    const [name] = [new Array(20).fill('n').join('')];
    const broken = sceneOf(radar({ categories: ['a', name, 'c', 'd'] })).labels;
    const pieces = broken.filter((l) => /^n+$/.test(l.text)).map((l) => l.text);
    expect(pieces.length).toBeGreaterThan(1);
    expect(pieces.join('')).toBe(name);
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

  it.each([
    [1, 5, 1],
    [3, 6, 3],
    [6, 6, 6],
    [7, 4, 8],
    [10, 5, 10],
    [19, 4, 20],
    [50, 5, 50],
    [73, 4, 80],
    [100, 5, 100],
    [101, 6, 120],
    [0.7, 4, 0.8],
    [1234, 3, 1500],
  ])('ends its axis at the step past %f: %i steps, to %f (rad2)', (top, steps, end) => {
    const values = [1, 0.4, 0.7, 0.2, 0.55].map((f) => top * f);
    const chart = radar({ series: [values], categories: ['aa', 'bb', 'cc', 'dd', 'ee'] });
    const scene = buildChartScene(chart, 180, 180, width)!;
    expect(scene.gridlines).toHaveLength(steps);
    const written = scene.labels.filter((l) => l.align === 'right').map((l) => Number(l.text));
    expect(written).toHaveLength(steps + 1);
    expect(written.at(-1)).toBe(end);
  });

  it('rules its spokes for gridlines of the names or a coloured value axis alone (rad1, rad2)', () => {
    const wide = '<c:spPr><a:ln w="19050"/></c:spPr>';
    const hidden = '<c:spPr><a:ln><a:noFill/></a:ln></c:spPr>';
    const green =
      '<c:spPr><a:ln><a:solidFill><a:srgbClr val="00AA00"/></a:solidFill></a:ln></c:spPr>';
    const grid = (rule: string): string => `<c:majorGridlines>${rule}</c:majorGridlines>`;
    const inks = (asked: Asked) =>
      spokesOf(sceneOf(radar({ marks: 'none', ...asked }))).map((l) => l.strokeHex);
    const four = (hex: string | undefined) => new Array(4).fill(hex);
    const own = sceneOf(radar()).polylines.find((l) => l.strokeHex !== INKS[0])!.strokeHex;
    expect(inks({ catGrid: '' })).toEqual([]);
    expect(inks({ catGrid: '', valLine: wide })).toEqual([]);
    expect(inks({ catGrid: '', valLine: RULED })).toEqual(four(RULED_IN));
    // In the value axis' line, not in the gridlines' own.
    expect(inks({ catGrid: grid(green) })).toEqual(four(own));
    expect(inks({ catGrid: grid(green), valLine: RULED })).toEqual(four(RULED_IN));
    expect(inks({ catGrid: grid(hidden) })).toEqual(four(own));
    expect(inks({ valLine: hidden })).toEqual([]);
    expect(inks({ valAxis: '<c:delete val="1"/>' })).toEqual([]);
  });

  it('marks its axis across every spoke, 3.2pt to a side, and not in the middle (rad1)', () => {
    const across = (marks: 'cross' | 'out' | 'in') => {
      const scene = sceneOf(radar({ marks, catGrid: '' }));
      expect(spokesOf(scene)).toEqual([]);
      // Five steps, four spokes.
      expect(marksOf(scene)).toHaveLength(20);
      const upright = marksOf(scene).find((l) => l.points.every(([, y]) => y > CY + R - 1))!;
      return upright.points.map(([x]) => (x - CX).toFixed(1)).sort();
    };
    expect(across('cross')).toEqual(['-3.2', '3.2']);
    // Out is the side its values are written on.
    expect(across('out')).toEqual(['-3.2', '0.0']);
    expect(across('in')).toEqual(['0.0', '3.2']);
  });

  it('runs its line past a stated end, cut at the square round the circle (rad3)', () => {
    const ends = '<c:scaling><c:max val="60"/><c:min val="0"/></c:scaling>';
    const cut = sceneOf(radar({ series: [[30, 45, 60, 90]], valAxis: ends }));
    const [line, ...rest] = linesOf(cut);
    // From 60 down to the 90 that is not reached, and back in from it.
    expect(rest).toHaveLength(1);
    expect(line!.at(-1)).toEqual([-100, -33]);
    expect(rest[0]![0]).toEqual([-100, 17]);
    // Under its least value a point stands in the middle.
    const from40 = '<c:scaling><c:max val="100"/><c:min val="40"/></c:scaling>';
    expect(linesOf(sceneOf(radar({ valAxis: from40 })))[0]![0]).toEqual([0, 0]);
  });

  it('has its largest value in the middle where its values are reversed (rad1)', () => {
    const maxMin = '<c:scaling><c:orientation val="maxMin"/></c:scaling>';
    const scene = sceneOf(radar({ valAxis: maxMin }));
    expect(linesOf(scene)).toEqual([
      [
        [0, 70],
        [55, 0],
        [0, -40],
        [-10, 0],
        [0, 70],
      ],
    ]);
    const at = (text: string) => scene.labels.find((l) => l.text === text)!.y - CY;
    expect(at('0')).toBeCloseTo(R - 3.87, 0);
    expect(at('100')).toBeCloseTo(-3.87, 0);
  });

  it('labels its points away from the middle', () => {
    const shown =
      '<c:dLbls><c:showLegendKey val="0"/><c:showVal val="1"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="0"/><c:showBubbleSize val="0"/></c:dLbls>';
    const { labels } = sceneOf(radar({ series: [[31, 46, 61, 91]], more: shown }));
    const at = (text: string) => labels.find((l) => l.text === text)!;
    // Its middle a fifth of the radius further out (rad1).
    for (const [text, cos, sin, value] of [
      ['31', 0, 1, 31],
      ['46', 1, 0, 46],
      ['61', 0, -1, 61],
      ['91', -1, 0, 91],
    ] as const) {
      const off = (value / 100 + 0.2) * R;
      expect(at(text)).toMatchObject({ align: 'center' });
      expect(at(text).x).toBeCloseTo(CX + cos * off, 0);
      expect(at(text).y + 3.87).toBeCloseTo(CY + sin * off, 0);
    }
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
    expect(scene.labels.find((l) => l.text === 'b')!.x).toBeLessThan(CX - R);
  });

  it('draws no more spokes, rings or names than can be told apart', () => {
    const many = Array.from({ length: 50_000 }, (_, i) => i % 7);
    const scene = sceneOf(radar({ series: [many], categories: many.map(String) }));
    expect(spokesOf(scene).length).toBeLessThan(500);
    // …nor marks that would run into each other.
    expect(marksOf(scene).length).toBeLessThan(140 * scene.gridlines!.length);
    expect(scene.gridlines![0]!.points.length).toBeLessThan(500);
    expect(scene.labels.length).toBeLessThan(60);
    // Of a few there are all.
    const few = Array.from({ length: 24 }, (_, i) => String(i));
    const clock = sceneOf(radar({ categories: few, series: [few.map(Number)] }));
    expect(spokesOf(clock)).toHaveLength(24);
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
    // With its spokes ruled or not, and its values running either way.
    const maxMin = '<c:scaling><c:orientation val="maxMin"/></c:scaling>';
    for (const asked of [
      { catGrid: '' },
      { catGrid: '', valLine: '<c:spPr><a:ln w="19050"/></c:spPr>' },
      { catGrid: '', valLine: RULED },
      { valAxis: maxMin },
      { valLine: '<c:spPr><a:ln><a:noFill/></a:ln></c:spPr>' },
    ]) {
      const scene = sceneOf(radar(asked));
      const again = sceneOf(read(chartSpaceXml(radar(asked))));
      expect(spokesOf(again)).toEqual(spokesOf(scene));
      expect(again.labels).toEqual(scene.labels);
    }
  });

  it('reserves the "…" that a cut name ends in, for the font it is set in', () => {
    const said: Array<string> = [];
    forEachChartText(radar(), (text) => said.push(text));
    expect(said.join('')).toContain('…');
  });
});
