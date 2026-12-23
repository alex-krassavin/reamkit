// §21.2.2.48 `c:dLblPos`, §21.2.2.183 `c:showLeaderLines` — where the labels of a pie
// stand. The numbers are Excel for Mac's, off its print of our probe ch6-legend: pies of
// 40, 25, 15, 10, 6 and 4 in charts of 250 by 220 pt, their middles at (125, 110).

import { describe, expect, it } from 'vitest';

import type { Chart } from '@/core/document-model';
import type { ChartLabel, ChartScene } from '@/core/drawingml/chart-geometry';
import { buildChartScene } from '@/core/drawingml/chart-geometry';
import { parseChart } from '@/core/drawingml/chart-parser';
import {
  insideEnd,
  insideSlice,
  labelledSide,
  outsideOffset,
  placeRound,
} from '@/core/drawingml/chart-pie-labels';
import { chartSpaceXml } from '@/core/drawingml/chart-serializer';
import { defaultColorResolver } from '@/core/drawingml/colors';

const NS =
  'xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" ' +
  'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"';
const VALUES = [40, 25, 15, 10, 6, 4];
const NAMES = ['Alpha', 'Beta', 'Gamma', 'Delta', 'Epsilon', 'Zeta'];
const points = (values: ReadonlyArray<number | string>): string =>
  `<c:ptCount val="${values.length}"/>` +
  values.map((v, i) => `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`).join('');

interface Pie {
  readonly position?: string;
  readonly names?: ReadonlyArray<string>;
  readonly values?: ReadonlyArray<number>;
  readonly percent?: boolean;
  readonly more?: string;
  readonly plot?: string;
}
const xmlOf = ({
  position,
  names = NAMES,
  values = VALUES,
  percent = true,
  more = '',
  plot = '',
}: Pie = {}): string =>
  `<c:chartSpace ${NS}><c:chart><c:plotArea>${plot}<c:pieChart><c:varyColors val="1"/><c:ser><c:idx val="0"/><c:order val="0"/>` +
  `<c:cat><c:strLit>${points(names)}</c:strLit></c:cat><c:val><c:numLit>${points(values)}</c:numLit></c:val></c:ser><c:dLbls>` +
  `${position ? `<c:dLblPos val="${position}"/>` : ''}<c:showLegendKey val="0"/><c:showVal val="0"/><c:showCatName val="1"/>` +
  `<c:showSerName val="0"/><c:showPercent val="${percent ? 1 : 0}"/><c:showBubbleSize val="0"/>${more}</c:dLbls></c:pieChart></c:plotArea></c:chart></c:chartSpace>`;
const read = (xml: string, office2007 = false): Chart =>
  parseChart(
    new TextEncoder().encode(xml),
    defaultColorResolver,
    undefined,
    {},
    { office2007, themeLineWidths: [0.5] },
  )!;
/** Every character half its size wide. */
const measure = (text: string, sizePt: number): number => text.length * sizePt * 0.5;
const drawn = (chart: Chart, byLibreOffice = false): ChartScene =>
  buildChartScene(chart, 250, 220, measure, { byLibreOffice })!;
const sceneOf = (pie: Pie): ChartScene => drawn(read(xmlOf(pie)));
/** The middle of a slice, `share` of the way round from the top. */
const midAt = (degrees: number): number => ((90 - degrees) * Math.PI) / 180;
const wordAt = (scene: ChartScene, text: string): ChartLabel =>
  scene.labels.find((l) => l.text === text)!;
const fromMiddle = (scene: ChartScene, l: ChartLabel): number =>
  Math.hypot(l.x - scene.wedges[0]!.cx, l.y + l.sizePt / 3 - scene.wedges[0]!.cy);

describe('the size of a pie whose labels may stand outside it', () => {
  it('is less by an eighth of the chart, whatever their size and number', () => {
    const radius = (pie: Pie): number => sceneOf(pie).wedges[0]!.r;
    expect(radius({ position: 'ctr' })).toBeCloseTo(99, 6);
    expect(radius({ position: 'inEnd' })).toBeCloseTo(99, 6);
    for (const position of ['outEnd', 'bestFit', undefined]) {
      expect(radius(position ? { position } : {})).toBeCloseTo(85.25, 6);
      expect(radius({ ...(position ? { position } : {}), names: Array(6).fill('X') })).toBe(85.25);
    }
    // Beside a legend, where the width is what holds it back: 74.38.
    expect(labelledSide(2 * 86.57, 11) / 2).toBeCloseTo(74.38, 1);
  });

  it('is the box the author gave it', () => {
    const plot =
      '<c:layout><c:manualLayout><c:layoutTarget val="inner"/><c:xMode val="edge"/><c:yMode val="edge"/><c:x val="0.1"/><c:y val="0.1"/><c:w val="0.4"/><c:h val="0.8"/></c:manualLayout></c:layout>';
    expect(sceneOf({ plot }).wedges[0]!.r).toBeCloseTo(50, 6);
  });
});

describe('a label of a pie', () => {
  it.each([
    // Its slice's middle, its text's width and height, and where Excel has its middle.
    ['Alpha', 72, 22.79, 24.21, 79.21],
    ['Gamma', 261, 31.79, 24.21, 76.34],
    ['Delta', 306, 20.79, 24.21, 78.6],
    ['Zeta', 352.8, 17.79, 24.21, 81.15],
    ['Beta', 189, 17.79, 24.21, 81.8],
  ])(
    'inside the end stands with its farthest corner at the edge: %s',
    (_, at, width, height, along) => {
      expect(Math.abs(insideEnd({ width, height }, midAt(at), 99, 1).along - along)).toBeLessThan(
        1.2,
      );
    },
  );

  it.each([
    ['Alpha', 72, 22.79, 24.21, 18.5, -5.19],
    ['Gamma', 261, 31.8, 24.21, -21.97, 3.13],
    ['Delta', 306, 20.79, 24.21, -18.17, -11.67],
    ['Epsilon', 334.8, 28.25, 24.21, -19.66, -16.32],
    ['Six', 352.8, 11.33, 12.21, -4.21, -10.56],
    ['25%', 189, 17.15, 12.21, -6.66, 10.92],
    ['Zeta in 18 pt', 352.8, 31.63, 44.06, -7.97, undefined],
  ])('past the end stands to its side, or over it: %s', (_, at, width, height, x, down) => {
    const [dx, dy] = outsideOffset({ width, height }, midAt(at), false);
    expect(Math.abs(dx - x)).toBeLessThan(1.6);
    if (down !== undefined) expect(Math.abs(-dy - down)).toBeLessThan(1.6);
  });

  it('is in its slice where that holds the whole of it, a little to one side if need be', () => {
    const at = (degrees: number, share: number, width: number, height: number) =>
      insideSlice(
        { width, height },
        { mid: midAt(degrees), sweep: (share * 2 * Math.PI) / 100 },
        85.25,
        1,
      );
    // Excel has it at 65.7.
    expect(at(261, 15, 31.79, 24.21)?.along).toBeCloseTo(62.6, 1);
    expect(at(306, 10, 20.79, 24.21)).toBeDefined();
    expect(at(255.6, 6, 12.15, 24.21)).toBeDefined();
    expect(at(275.4, 5, 12.15, 24.21)).toBeUndefined();
    expect(at(334.8, 6, 28.25, 24.21)).toBeUndefined();
    expect(at(352.8, 4, 17.79, 24.21)).toBeUndefined();
    expect(at(261, 15, 34.38, 66)).toBeUndefined();
    // "The fourth", 5° off its slice's middle.
    const turned = at(306, 10, 41.25, 12.21)!;
    expect(Math.abs(turned.turn)).toBeGreaterThan(0.02);
    expect(turned.along).toBeCloseTo(59.5, 0);
  });

  it('takes lines of a fifth of the chart, a longer word broken, and more of them where its slice asks', () => {
    const names = ['Extraordinary', 'the fifth', 'c', 'd', 'e', 'f'];
    const lines = (position: string, values: ReadonlyArray<number>): Array<string> =>
      sceneOf({ position, names, values, percent: false }).labels.map((l) => l.text);
    expect(lines('outEnd', VALUES).slice(0, 2)).toEqual(['Extraord', 'inary']);
    expect(lines('ctr', VALUES)).toContain('the');
    // As Excel sets "The fifth" in ch6: a slice near the top holds it in two lines.
    const words = (share: number): Array<string> =>
      sceneOf({
        names: ['a', 'b', 'c', 'd', 'e', 'the five'],
        values: [92 - share, 2, 2, 2, 2, share],
        percent: false,
      }).labels.map((l) => l.text);
    expect(words(12)).toContain('the five');
    expect(words(8)).toEqual(expect.arrayContaining(['the', 'five']));
  });
});

describe('the labels no slice holds', () => {
  const disc = { cx: 125, cy: 110, r: 85.25, tilt: 1, drop: 0, outAt: () => 0 };
  const room = { left: 0, right: 250, bottom: 0, top: 220 };
  const crowd = (list: ReadonlyArray<readonly [number, number, number]>) =>
    placeRound(
      list.map(([at, width, height]) => ({ mid: midAt(at), width, height })),
      disc,
      room,
      [],
    )!;

  it('touch the pie beside their slices', () => {
    const [f, g] = crowd([
      [275.4, 12.15, 24.21],
      [291.6, 12.15, 24.21],
    ]);
    expect(f!.bx).toBeCloseTo(31.2, 0);
    expect(g!.bx).toBeCloseTo(36.7, 0);
    expect(220 - g!.by).toBeCloseTo(73.2, 0);
  });

  it('go round it in their order, over neither the pie nor each other', () => {
    const at = [275.4, 291.6, 304.2, 315, 324, 331.2, 338.4, 345.6, 351, 354.6, 358.2];
    const boxes = crowd(at.map((a) => [a, 12.15, 24.21] as const));
    boxes.forEach((a, i) => {
      const [x, y] = [Math.abs(a.bx - 125) - a.width / 2, Math.abs(a.by - 110) - a.height / 2];
      expect(Math.hypot(Math.max(0, x), Math.max(0, y))).toBeGreaterThan(82);
      expect(a.by + a.height / 2).toBeLessThanOrEqual(220);
      for (const b of boxes.slice(0, i)) {
        expect(Math.abs(a.bx - b.bx) >= 12.15 - 1e-6 || Math.abs(a.by - b.by) >= 24.21 - 1e-6).toBe(
          true,
        );
      }
    });
    const round = boxes.map((b) => Math.atan2(b.bx - 125, b.by - 110));
    expect([...round].sort((a, b) => a - b)).toEqual(round);
  });

  it('cross the top where that leaves them nearer to their slices, as Excel has "Zeta" in 18 pt', () => {
    const [gamma, delta, epsilon, zeta] = crowd([
      [261, 34.4, 66],
      [306, 38.8, 44],
      [334.8, 43, 66],
      [352.8, 32, 44],
    ]);
    expect(zeta!.bx).toBeGreaterThan(125);
    for (const left of [gamma, delta, epsilon]) expect(left!.bx).toBeLessThan(50);
    expect(gamma!.by).toBeLessThan(delta!.by);
    expect(delta!.by).toBeLessThan(epsilon!.by);
  });

  it('stay where they are when the chart has no room for them', () => {
    const none = placeRound(
      Array.from({ length: 40 }, (_, i) => ({ mid: midAt(i * 9), width: 60, height: 40 })),
      disc,
      room,
      [],
    );
    expect(none).toBeUndefined();
  });
});

describe('the lines from a pie to its labels', () => {
  const thin = { values: [200, 1, 1, 1, 1, 1, 1, 1, 1], names: [...'ABCDEFGHI'] };

  it('are drawn to the labels moved away, where the labels ask or do not say', () => {
    const count = (more: string, position = 'bestFit'): number =>
      sceneOf({ ...thin, more, position }).polylines.length;
    expect(count('')).toBeGreaterThan(2);
    expect(count('<c:showLeaderLines val="1"/>')).toBe(count(''));
    expect(count('<c:showLeaderLines val="0"/>')).toBe(0);
    // A label the file wants past its slice's end has none.
    expect(count('', 'outEnd')).toBe(0);
    const [line] = sceneOf(thin).polylines;
    expect(line).toMatchObject({ strokeHex: '000000', widthPt: 0.5 });
  });

  it('are not where a file of Office 2007 does not say, nor under LibreOffice’s profile', () => {
    expect(drawn(read(xmlOf(thin), true)).polylines).toHaveLength(0);
    expect(drawn(read(xmlOf(thin)), true).polylines).toHaveLength(0);
  });

  it('stay unsaid in a copy', () => {
    const chart = read(xmlOf(thin));
    expect(chart.automatic?.leaderLines).toBe(true);
    const xml = chartSpaceXml(chart);
    expect(xml).not.toContain('showLeaderLines');
    expect(drawn(read(xml)).polylines).toEqual(drawn(chart).polylines);
  });
});

describe('labels past the ends of their slices', () => {
  it('stay there though one lies over the next, as "Epsilon" and "Delta" do in 18 pt', () => {
    const scene = sceneOf({
      position: 'outEnd',
      names: ['Alphabet', 'Betas', 'Gammas', 'Deltas', 'Epsil', 'Zetas'],
      values: [90, 2, 2, 2, 2, 2],
      percent: false,
    });
    const five = scene.labels.slice(1);
    expect(five.every((l) => fromMiddle(scene, l) > scene.wedges[0]!.r)).toBe(true);
    const near = five.some((a, i) =>
      five.slice(0, i).some((b) => Math.abs(a.x - b.x) < 25 && Math.abs(a.y - b.y) < 12),
    );
    expect(near).toBe(true);
    expect(wordAt(scene, 'Zetas')).toBeDefined();
  });
});
