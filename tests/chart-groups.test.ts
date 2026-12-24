// Several groups of series in one plot (§21.2.2.145): each drawn as its own kind, over its
// own pair of axes, stacked and spaced as it says. Beside each other as LibreOffice draws
// our probes ch21 and ch22; what Excel paints over what, and how it lists them, is published.

import { readFileSync } from 'node:fs';

import { strToU8 } from 'fflate';
import { describe, expect, it } from 'vitest';

import { buildPptx } from './fixtures/build-pptx';
import { chartFaults } from './fixtures/chart-schema';
import type { Chart, ChartSeries } from '@/core/document-model';
import type { ChartScene } from '@/core/drawingml/chart-geometry';
import { sideDrop } from '@/core/drawingml/chart-axis-labels';
import { buildChartScene } from '@/core/drawingml/chart-geometry';
import { parseChart } from '@/core/drawingml/chart-parser';
import { sceneAtScale } from '@/core/drawingml/chart-scale';
import { chartSpaceXml } from '@/core/drawingml/chart-serializer';
import { defaultColorResolver } from '@/core/drawingml/colors';
import { FontRegistry } from '@/core/font';
import { Ream } from '@/index';
import { layoutStyledDocument } from '@/layout/styled-layout';

const [BLUE, RED, GREEN, GOLD] = ['0000FF', 'FF0000', '00FF00', 'FFC000'] as const;
const CATEGORIES = ['a', 'b', 'c'];
const width = (text: string, sizePt: number): number => text.length * sizePt * 0.5;
const sceneOf = (chart: Chart, byLibreOffice = false): ChartScene =>
  buildChartScene(chart, 400, 300, width, { byLibreOffice })!;

const plot = (chart: Partial<Chart>, ...series: ReadonlyArray<ChartSeries>): Chart => ({
  type: 'bar',
  categories: CATEGORIES,
  hasLegend: false,
  series,
  ...chart,
});
const of = (
  colorHex: string,
  values: ReadonlyArray<number>,
  own: Partial<ChartSeries> = {},
): ChartSeries => ({ colorHex, values, name: colorHex, ...own });
const SECOND = { secondaryAxis: true } as const;

type Point = readonly [number, number];
const area = (scene: ChartScene, hex: string): ReadonlyArray<Point> =>
  scene.polygons?.find((p) => p.fillHex === hex)?.points ?? [];
const bars = ({ rects }: Pick<ChartScene, 'rects'>, hex: string) =>
  rects.filter((r) => r.fillHex === hex);
const line = ({ polylines }: Pick<ChartScene, 'polylines'>, hex: string): ReadonlyArray<Point> =>
  polylines.find((p) => p.strokeHex === hex)?.points ?? [];
/** How high a value is over the plot's foot, read off the labels of the left axis or the right one. */
const levelOf = (
  scene: ChartScene,
  side: 'left' | 'right' = 'left',
  plain = false,
): ((y: number) => number) => {
  const axis = scene.labels.filter(
    (l) => /^-?[\d.]+%?$/.test(l.text) && l.align === (side === 'left' ? 'right' : 'left'),
  );
  const valueOf = (text: string): number =>
    text.endsWith('%') ? parseFloat(text) / 100 : Number(text);
  const [low, high] = [axis[0]!, axis.at(-1)!];
  const perPt = (valueOf(high.text) - valueOf(low.text)) / (high.y - low.y);
  return (y) => valueOf(low.text) + (y - low.y - sideDrop(low.sizePt, { plain })) * perPt;
};
const near = (values: ReadonlyArray<number>, expected: ReadonlyArray<number>): void => {
  expect(values).toHaveLength(expected.length);
  values.forEach((v, i) => expect(v).toBeCloseTo(expected[i]!, 6));
};

describe('a plot of several kinds', () => {
  const three = plot(
    { type: 'area' },
    of(BLUE, [3, 5, 4]),
    of(RED, [2, 1, 4], { type: 'bar' }),
    of(GREEN, [6, 2, 3], { type: 'line' }),
  );

  it('draws an area, bars and a line on one axis, each as what it is', () => {
    const scene = sceneOf(three);
    const level = levelOf(scene);
    near(
      area(scene, BLUE)
        .slice(0, 3)
        .map(([, y]) => level(y)),
      [3, 5, 4],
    );
    near(
      bars(scene, RED).map((r) => level(r.y + r.h)),
      [2, 1, 4],
    );
    near(
      line(scene, GREEN).map(([, y]) => level(y)),
      [6, 2, 3],
    );
    expect(scene.polygons).toHaveLength(1);
    expect(scene.over).toBeUndefined();
  });

  it('draws them so whichever its first group is', () => {
    const [a, b, c] = three.series as [ChartSeries, ChartSeries, ChartSeries];
    const { type: _bar, ...asBar } = b;
    const { type: _line, ...asLine } = c;
    for (const chart of [
      { ...three, type: 'bar' as const, series: [{ ...a, type: 'area' as const }, asBar, c] },
      { ...three, type: 'line' as const, series: [{ ...a, type: 'area' as const }, b, asLine] },
    ]) {
      const scene = sceneOf(chart);
      expect(area(scene, BLUE)).toEqual(area(sceneOf(three), BLUE));
      expect(bars(scene, RED)).toEqual(bars(sceneOf(three), RED));
      expect(line(scene, GREEN)).toEqual(line(sceneOf(three), GREEN));
    }
  });

  it('lets a stack take no part in what stands beside it', () => {
    const chart = plot(
      { grouping: 'stacked' },
      of(BLUE, [3, 5, 4]),
      of(RED, [2, 1, 4]),
      of(GREEN, [6, 2, 3], { type: 'line' }),
    );
    const scene = sceneOf(chart);
    const level = levelOf(scene);
    near(
      bars(scene, RED).map((r) => level(r.y + r.h)),
      [5, 6, 8],
    );
    near(
      line(scene, GREEN).map(([, y]) => level(y)),
      [6, 2, 3],
    );
    // The axis reaches the highest stack, 8, and not all three series' sum, 11.
    expect(scene.labels.some((l) => l.text === '10')).toBe(false);
  });

  it('stacks the lines beside bars where their own group says so', () => {
    const chart = plot(
      { groups: [{ type: 'line', grouping: 'stacked' }] },
      of(BLUE, [3, 5, 4]),
      of(RED, [2, 1, 4], { type: 'line' }),
      of(GREEN, [6, 2, 3], { type: 'line' }),
    );
    const scene = sceneOf(chart);
    near(
      line(scene, GREEN).map(([, y]) => levelOf(scene)(y)),
      [8, 3, 7],
    );
  });
});

describe('stacked lines', () => {
  const chart = plot(
    { type: 'line', grouping: 'stacked' },
    of(BLUE, [3, 5, 4]),
    of(RED, [2, -1, 4]),
  );

  it('stand each on the one before it', () => {
    const scene = sceneOf(chart);
    near(
      line(scene, RED).map(([, y]) => levelOf(scene)(y)),
      [5, 4, 8],
    );
  });

  it('are shares of their sum on an axis of percentages', () => {
    const scene = sceneOf(
      plot({ type: 'line', grouping: 'percentStacked' }, of(BLUE, [3, 5, 4]), of(RED, [1, 5, 12])),
    );
    near(
      line(scene, BLUE).map(([, y]) => levelOf(scene)(y)),
      [0.75, 0.5, 0.25],
    );
    expect(scene.labels.map((l) => l.text)).toContain('100%');
  });
});

describe('shares with values below zero', () => {
  const chart = plot({ grouping: 'percentStacked' }, of(BLUE, [3, 5, 4]), of(RED, [1, -5, 4]));

  it('hang below the axis', () => {
    const scene = sceneOf(chart);
    const level = levelOf(scene);
    expect(Math.min(...scene.rects.map((r) => level(r.y)))).toBeCloseTo(-0.5, 6);
    near(
      bars(scene, BLUE).map((r) => level(r.y + r.h)),
      [0.75, 0.5, 0.5],
    );
  });

  it('are taken without their sign by LibreOffice', () => {
    const scene = sceneOf(chart, true);
    near(
      bars(scene, RED).map((r) => levelOf(scene, 'left', true)(r.y + r.h)),
      [1, 1, 1],
    );
  });
});

describe('a group over the secondary axes', () => {
  const chart = plot(
    { gapPercent: 150, groups: [{ type: 'bar', secondaryAxis: true, gapPercent: 300 }] },
    of(BLUE, [3, 5, 4]),
    of(RED, [2, 1, 4]),
    of(GREEN, [30, 10, 50], SECOND),
  );

  it('is measured along that axis, its bars in slots of their own', () => {
    const scene = sceneOf(chart);
    near(
      bars(scene, GREEN).map((r) => levelOf(scene, 'right')(r.y + r.h)),
      [30, 10, 50],
    );
    near(
      bars(scene, RED).map((r) => levelOf(scene)(r.y + r.h)),
      [2, 1, 4],
    );
    const [[first], [second], [own]] = [BLUE, RED, GREEN].map((hex) => bars(scene, hex)) as [
      ReturnType<typeof bars>,
      ReturnType<typeof bars>,
      ReturnType<typeof bars>,
    ];
    // Two bars and their gap of 1.5 to a slot, or one and a gap of 3.
    expect(own!.w / first!.w).toBeCloseTo(3.5 / 4, 6);
    expect(own!.x + own!.w / 2).toBeCloseTo(second!.x, 6);
  });

  it('has all bars as far apart as the first group’s in LibreOffice', () => {
    const scene = sceneOf(chart, true);
    expect(bars(scene, GREEN)[0]!.w / bars(scene, BLUE)[0]!.w).toBeCloseTo(3.5 / 2.5, 6);
  });

  it('is painted by its kind, under a line over the primary ones', () => {
    for (const type of ['area', 'bar'] as const) {
      const chart = plot(
        { type: 'line' },
        of(BLUE, [3, 5, 4]),
        of(RED, [30, 10, 50], { type, ...SECOND }),
      );
      for (const byLibreOffice of [false, true]) {
        const scene = sceneOf(chart, byLibreOffice);
        expect(scene.over).toBeUndefined();
        expect(line(scene, BLUE)).toHaveLength(3);
        expect([...(scene.polygons ?? []), ...scene.rects].map((s) => s.fillHex)).toContain(RED);
      }
    }
  });

  it('is painted over one of its own kind over the primary ones, but an area in LibreOffice', () => {
    const paint = (type: 'area' | 'bar', byLibreOffice: boolean): ReadonlyArray<unknown> => {
      const scene = sceneOf(
        plot({ type }, of(BLUE, [3, 5, 4]), of(RED, [30, 10, 50], SECOND)),
        byLibreOffice,
      );
      const hexes = [...(scene.polygons ?? []), ...scene.rects].map((s) => s.fillHex);
      return [...new Set(hexes.filter((hex) => hex === BLUE || hex === RED))];
    };
    expect(paint('area', false)).toEqual([BLUE, RED]);
    expect(paint('bar', false)).toEqual([BLUE, RED]);
    expect(paint('area', true)).toEqual([RED, BLUE]);
    expect(paint('bar', true)).toEqual([BLUE, RED]);
  });

  it('is painted over the bars between the lines of the primary ones', () => {
    const scene = sceneOf(
      plot(
        {
          type: 'line',
          lineGroups: [{ upDownBars: { up: { fillHex: GOLD }, down: { fillHex: GOLD } } }],
        },
        of(BLUE, [3, 5, 4]),
        of(GREEN, [6, 2, 3]),
        of(RED, [30, 10, 50], SECOND),
      ),
    );
    expect(line(scene, BLUE)).toHaveLength(3);
    expect(scene.over).toHaveLength(1);
    expect(scene.over![0]!.rects.map((r) => r.fillHex)).toEqual([GOLD, GOLD, GOLD]);
    expect(scene.over![0]!.polylines.map((p) => p.strokeHex)).toEqual([RED]);
    const half = sceneAtScale(scene, 0.5);
    expect(half.over![0]!.rects.map((r) => r.w)).toEqual(scene.over![0]!.rects.map((r) => r.w / 2));
  });

  it('has a stack of its own on that axis', () => {
    const scene = sceneOf(
      plot(
        { groups: [{ type: 'bar', secondaryAxis: true, grouping: 'stacked' }] },
        of(BLUE, [3, 5, 4]),
        of(GREEN, [30, 10, 50], SECOND),
        of(GOLD, [10, 10, 10], SECOND),
      ),
    );
    near(
      bars(scene, GOLD).map((r) => levelOf(scene, 'right')(r.y + r.h)),
      [40, 20, 60],
    );
  });

  it('has its axis over lying bars, and under them where the categories run backwards', () => {
    const lying = plot({ barDir: 'bar' }, of(BLUE, [3, 5, 4]), of(GREEN, [30, 10, 50], SECOND));
    const heights = (chart: Chart): readonly [number, number] => {
      const { labels } = sceneOf(chart);
      return [labels.find((l) => l.text === '4')!.y, labels.find((l) => l.text === '40')!.y];
    };
    const [own, second] = heights(lying);
    expect(second).toBeGreaterThan(own + 200);
    const [ownBack, secondBack] = heights({ ...lying, catAxisReversed: true });
    expect(ownBack).toBeGreaterThan(secondBack + 200);
    const { rects, labels } = sceneOf(lying);
    const [zero, forty] = ['0', '40'].map(
      (text) => labels.filter((l) => l.text === text).at(-1)!.x,
    );
    near(
      bars({ rects }, GREEN).map((r) => (r.w / (forty! - zero!)) * 40),
      [30, 10, 50],
    );
  });
});

describe('the legend of a plot of several kinds', () => {
  const named = (chart: Chart, byLibreOffice = false): ReadonlyArray<string> =>
    [
      ...sceneOf({ ...chart, hasLegend: true, legendPos: chart.legendPos ?? 'r' }, byLibreOffice)
        .labels,
    ]
      .filter((l) => /^[0-9A-F]{6}$/.test(l.text))
      .sort((a, b) => b.y - a.y || a.x - b.x)
      .map((l) => l.text);
  const bar = { type: 'bar' } as const;
  const lineOf = { type: 'line' } as const;

  it('lists its groups as the file has them; LibreOffice areas, bars and lines in turn', () => {
    const chart = plot(
      { type: 'line' },
      of(BLUE, [1, 2, 3]),
      of(RED, [1, 2, 3], { ...bar, ...SECOND }),
      of(GREEN, [1, 2, 3], bar),
      of(GOLD, [1, 2, 3], { type: 'area' }),
    );
    expect(named(chart)).toEqual([BLUE, RED, GREEN, GOLD]);
    expect(named({ ...chart, legendPos: 'b' })).toEqual([BLUE, RED, GREEN, GOLD]);
    expect(named(chart, true)).toEqual([GOLD, GREEN, RED, BLUE]);
  });

  it('counts the entries a file leaves out by the series', () => {
    const chart = plot(
      { type: 'line', legendEntries: [{ idx: 0, deleted: true }] },
      of(BLUE, [1, 2, 3]),
      of(RED, [1, 2, 3], bar),
      of(GREEN, [1, 2, 3]),
    );
    // The two lines are one group, listed where the first of them stands.
    expect(named(chart)).toEqual([GREEN, RED]);
  });

  it('turns every group round beside a stack that it lists first, and LibreOffice the stack alone', () => {
    const chart = plot(
      { grouping: 'stacked' },
      of(BLUE, [1, 2, 3]),
      of(RED, [1, 2, 3]),
      of(GREEN, [1, 2, 3], lineOf),
      of(GOLD, [1, 2, 3], lineOf),
    );
    expect(named(chart)).toEqual([RED, BLUE, GOLD, GREEN]);
    expect(named(chart, true)).toEqual([RED, BLUE, GREEN, GOLD]);
    expect(named({ ...chart, legendPos: 'b' })).toEqual([BLUE, RED, GREEN, GOLD]);
  });

  it('lists lying bars in order, but from the last in LibreOffice where they are no stack', () => {
    const lying = plot({ barDir: 'bar' }, of(BLUE, [1, 2, 3]), of(RED, [1, 2, 3]));
    expect(named(lying)).toEqual([BLUE, RED]);
    expect(named(lying, true)).toEqual([RED, BLUE]);
    expect(named({ ...lying, grouping: 'stacked' }, true)).toEqual([BLUE, RED]);
  });
});

describe('the groups of a chart part', () => {
  const NS =
    'xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" ' +
    'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"';
  const ser = (k: number): string =>
    `<c:ser><c:idx val="${k}"/><c:order val="${k}"/><c:val><c:numLit><c:ptCount val="1"/>` +
    `<c:pt idx="0"><c:v>${k + 1}</c:v></c:pt></c:numLit></c:val></c:ser>`;
  const ids = (cat: number, val: number): string => `<c:axId val="${cat}"/><c:axId val="${val}"/>`;
  const axes = (cat: number, val: number): string =>
    `<c:catAx><c:axId val="${cat}"/><c:crossAx val="${val}"/></c:catAx>` +
    `<c:valAx><c:axId val="${val}"/><c:crossAx val="${cat}"/></c:valAx>`;
  const xml =
    `<c:chartSpace ${NS}><c:chart><c:plotArea>` +
    `<c:lineChart><c:grouping val="stacked"/>${ser(0)}${ids(1, 2)}</c:lineChart>` +
    `<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/>${ser(1)}` +
    `<c:gapWidth val="80"/><c:overlap val="-20"/>${ids(1, 2)}</c:barChart>` +
    `<c:barChart><c:barDir val="col"/><c:grouping val="percentStacked"/>${ser(2)}` +
    `<c:gapWidth val="300"/><c:overlap val="100"/>${ids(3, 4)}</c:barChart>` +
    `${axes(1, 2)}${axes(3, 4)}</c:plotArea></c:chart></c:chartSpace>`;
  const read = (text: string): Chart =>
    parseChart(new TextEncoder().encode(text), defaultColorResolver)!;
  const standing = ({ type, grouping, gapPercent, overlapPercent, groups }: Chart) => ({
    type,
    grouping,
    gapPercent,
    overlapPercent,
    groups,
  });
  const EXPECTED = {
    type: 'line',
    grouping: 'stacked',
    gapPercent: undefined,
    overlapPercent: undefined,
    groups: [
      { type: 'bar', grouping: 'clustered', gapPercent: 80, overlapPercent: -20 },
      {
        type: 'bar',
        secondaryAxis: true,
        grouping: 'percentStacked',
        gapPercent: 300,
        overlapPercent: 100,
      },
    ],
  };

  it('are read each with its own stacking and gap', () => {
    expect(standing(read(xml))).toEqual(EXPECTED);
  });

  it('are written as they were read', () => {
    const copy = chartSpaceXml(read(xml));
    expect(chartFaults(copy)).toEqual([]);
    expect(standing(read(copy))).toEqual(EXPECTED);
  });

  it('are painted one over the other on a page, in PDF and in HTML', async () => {
    const paint = (hex: string): string =>
      `<c:spPr><a:solidFill><a:srgbClr val="${hex}"/></a:solidFill><a:ln w="25400"><a:solidFill>` +
      `<a:srgbClr val="${hex}"/></a:solidFill></a:ln></c:spPr>`;
    const painted = (k: number, hex: string): string =>
      ser(k).replace('<c:val>', `${paint(hex)}<c:marker><c:symbol val="none"/></c:marker><c:val>`);
    // Two lines, and the bars from one to the other, which go over them.
    const text =
      `<c:chartSpace ${NS}><c:chart><c:plotArea><c:lineChart><c:grouping val="standard"/>` +
      `${painted(0, BLUE)}${painted(1, GOLD)}<c:upDownBars><c:upBars>${paint(RED)}</c:upBars>` +
      `<c:downBars>${paint(RED)}</c:downBars></c:upDownBars>${ids(1, 2)}</c:lineChart>${axes(1, 2)}` +
      `</c:plotArea></c:chart></c:chartSpace>`;
    const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
    const C = 'http://schemas.openxmlformats.org/drawingml/2006/chart';
    const deck = buildPptx(
      [
        '<p:graphicFrame><p:xfrm><a:off x="457200" y="254000"/><a:ext cx="5080000" cy="2794000"/></p:xfrm>' +
          `<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="${C}">` +
          `<c:chart xmlns:c="${C}" xmlns:r="${R}" r:id="rId8"/></a:graphicData></a:graphic></p:graphicFrame>`,
      ],
      {
        media: { 'ppt/charts/chart1.xml': strToU8(text) },
        slideRels: [`<Relationship Id="rId8" Type="${R}/chart" Target="../charts/chart1.xml"/>`],
      },
    );
    const { flow } = Ream.parse(deck);
    const registry = FontRegistry.fromBytes({
      regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
    });
    const { pages } = await layoutStyledDocument(flow.body, { ...flow, registry });
    const colours = pages[0]!.commands.flatMap((c) =>
      c.type === 'shape' ? [c.shape.fillColorHex ?? c.shape.stroke?.colorHex] : [],
    );
    expect(colours.filter((hex) => hex === RED)).toHaveLength(1);
    const html = new TextDecoder().decode(await Ream.parse(deck).convert('html'));
    const inHtml = [...html.matchAll(/(?:fill|stroke)="#([0-9A-F]{6})"/g)].map((m) => m[1]);
    for (const order of [colours, inHtml]) {
      expect(order.indexOf(RED)).toBeGreaterThan(order.indexOf(GOLD));
      expect(order.indexOf(GOLD)).toBeGreaterThan(-1);
    }
  });
});
