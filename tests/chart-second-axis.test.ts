// §21.2.2.33 `c:crosses`, §21.2.2.130 `c:orientation` and §21.2.2.207 `c:tickLblPos` of the
// secondary axes: where the second value axis stands and which way its series run. The
// places are those of our probe ch23, printed by Excel for Mac 16.118 on 250 by 220 pt;
// what LibreOffice 26.8 prints of it is beside them.

import { describe, expect, it } from 'vitest';

import type { Chart, ChartSeries } from '@/core/document-model';
import type { ChartScene } from '@/core/drawingml/chart-geometry';
import { buildChartScene } from '@/core/drawingml/chart-geometry';
import { parseChart } from '@/core/drawingml/chart-parser';
import { chartSpaceXml } from '@/core/drawingml/chart-serializer';
import { defaultColorResolver } from '@/core/drawingml/colors';

const [FIRST, SECOND, COLUMNS, LINE] = ['AA0000', '00AA00', '0000AA', 'AAAA00'] as const;
const [W, H] = [250, 220];
/** Calibri's digits are 0.507 of its size wide. */
const width = (text: string, sizePt: number): number => text.length * sizePt * 0.507;
const face = { sizePt: 10, family: 'Calibri' };

const second: ChartSeries = {
  name: 'S2',
  type: 'line',
  colorHex: LINE,
  secondaryAxis: true,
  values: [30, 10, 50, 20, 40],
};
const chart = (own: Partial<Chart> = {}): Chart => ({
  type: 'bar',
  categories: ['a', 'b', 'c', 'd', 'e'],
  hasLegend: false,
  series: [{ name: 'S1', colorHex: COLUMNS, values: [3, 5, 4, 8, 9] }, second],
  text: { catAxis: face, valAxis: face, secondaryValAxis: face, secondaryValAxisTitle: face },
  valAxisLine: { colorHex: FIRST },
  secondaryValAxisLine: { colorHex: SECOND },
  ...own,
});
const sceneOf = (own?: Partial<Chart>, byLibreOffice = false): ChartScene =>
  buildChartScene(chart(own), W, H, width, { byLibreOffice })!;

/** Where the rule of an axis stands: across the chart, or down from its top. */
const axisAt = ({ polylines }: ChartScene, hex: string, lying = false): number => {
  const long = polylines
    .filter((p) => p.strokeHex === hex)
    .map(({ points: [a, b] }) => ({ a: a!, length: Math.hypot(b![0] - a![0], b![1] - a![1]) }))
    .sort((p, q) => q.length - p.length)[0]!;
  return lying ? H - long.a[1] : long.a[0];
};
/** Where the labels of the second axis (0, 10 … 60) begin or end: its 50 is on no other axis. */
const labelOf = ({ labels }: ChartScene, text: string) => labels.find((l) => l.text === text);
/** The categories the points of the line stand at, the highest first. */
const heights = ({ polylines }: ChartScene): ReadonlyArray<number> => {
  const points = polylines.find((p) => p.strokeHex === LINE)!.points;
  const order = points.map(([, y], i) => ({ y, i }));
  return order.sort((p, q) => q.y - p.y).map(({ i }) => i);
};
const FORWARDS = [2, 4, 0, 3, 1];
const BACKWARDS = [2, 0, 4, 1, 3];
const near = (value: number | undefined, printed: number): void =>
  expect(Math.abs(value! - printed), `${value} beside ${printed}`).toBeLessThan(0.15);

describe('the second value axis', () => {
  it('stands outside the first one where both are on one side', () => {
    const right = sceneOf({ catAxisReversed: true, secondaryCatAxisReversed: false });
    near(axisAt(right, FIRST), 203.17);
    near(axisAt(right, SECOND), 224.08);
    near(labelOf(right, '50')!.x, 233.36);
    const left = sceneOf({ secondaryValAxisCrosses: 'autoZero' });
    near(axisAt(left, FIRST), 46.83);
    near(axisAt(left, SECOND), 25.92);
    near(labelOf(left, '50')!.x, 16.57);
  });

  it('is over the first one of lying bars, its title over both', () => {
    const lying = sceneOf({
      barDir: 'bar',
      series: [chart().series[0]!, { ...second, type: 'bar' }],
      catAxisReversed: true,
      secondaryCatAxisReversed: false,
      secondaryValAxisTitle: 'Second',
    });
    const [own, other] = [FIRST, SECOND].map((hex) => axisAt(lying, hex, true));
    near(own! - other!, 20.05);
    near(other! - (H - labelOf(lying, '40')!.y), 10.22);
    near(H - labelOf(lying, 'Second')!.y, 22.6);
  });

  it('is on the left with its title where its own categories run backwards', () => {
    const both = {
      catAxisReversed: true,
      secondaryCatAxisReversed: true,
      secondaryValAxisTitle: 'Second',
    };
    const scene = sceneOf(both);
    expect(axisAt(scene, SECOND)).toBeLessThan(axisAt(scene, FIRST));
    near(axisAt(scene, SECOND), 47.12);
    near(labelOf(scene, 'Second')!.x, 22.5);
    // LibreOffice moves the axis and leaves the title.
    const plain = sceneOf(both, true);
    expect(axisAt(plain, SECOND)).toBeLessThan(axisAt(plain, FIRST));
    expect(labelOf(plain, 'Second')!.x).toBeGreaterThan(axisAt(plain, FIRST));
  });

  it('has its labels where tickLblPos puts them, and its rule where it crosses', () => {
    const low = sceneOf({ secondaryValTickLabelPos: 'low' });
    near(axisAt(low, FIRST), 46.83);
    near(axisAt(low, SECOND), 239);
    near(labelOf(low, '50')!.x, 16.57);
    const none = sceneOf({ secondaryValTickLabelPos: 'none' });
    near(axisAt(none, SECOND), 239);
    expect(labelOf(none, '50')).toBeUndefined();
    const [high, usual] = [sceneOf({ secondaryValTickLabelPos: 'high' }), sceneOf()];
    expect(high).toEqual(usual);
    expect(labelOf(usual, '50')!.x).toBeGreaterThan(axisAt(usual, SECOND));
  });

  it('is printed on top of the first one by LibreOffice', () => {
    const zero = sceneOf({ secondaryValAxisCrosses: 'autoZero' }, true);
    expect(axisAt(zero, SECOND)).toBeCloseTo(axisAt(zero, FIRST), 6);
    expect(labelOf(zero, '50')!.x).toBeCloseTo(labelOf(zero, '5')!.x, 6);
    const low = sceneOf({ secondaryValTickLabelPos: 'low' }, true);
    expect(labelOf(low, '50')!.x).toBeCloseTo(labelOf(low, '5')!.x, 6);
    expect(axisAt(low, SECOND)).toBeGreaterThan(axisAt(low, FIRST) + 100);
  });
});

describe('the series over the second axes', () => {
  it('run the way of their own category axis', () => {
    expect(heights(sceneOf())).toEqual(FORWARDS);
    // Only the axis that is shown runs backwards: the line does not go with it.
    const own = { catAxisReversed: true, secondaryCatAxisReversed: false };
    expect(heights(sceneOf(own))).toEqual(FORWARDS);
    expect(heights(sceneOf({ catAxisReversed: true }))).toEqual(BACKWARDS);
    expect(heights(sceneOf({ secondaryCatAxisReversed: true }))).toEqual(BACKWARDS);
    // LibreOffice runs both one way.
    expect(heights(sceneOf(own, true))).toEqual(BACKWARDS);
    expect(heights(sceneOf({ secondaryCatAxisReversed: true }, true))).toEqual(FORWARDS);
  });

  it('keep their points under their own names', () => {
    const labels = { showVal: true, showCatName: true, separator: '=' } as const;
    const named = sceneOf({
      catAxisReversed: true,
      secondaryCatAxisReversed: false,
      series: [chart().series[0]!, { ...second, dataLabels: labels }],
    });
    const said = named.labels.map((l) => l.text).filter((t) => t.includes('='));
    expect([...said].sort()).toEqual(['a=30', 'b=10', 'c=50', 'd=20', 'e=40']);
  });

  it('have the values of each category in its column of a data table', () => {
    const scene = sceneOf({
      catAxisReversed: true,
      secondaryCatAxisReversed: false,
      dataTable: { rowRules: true, columnRules: true, outline: true, keys: false },
    });
    const at = (text: string): number => labelOf(scene, text)!.x;
    // Under e, the first column of an axis that runs backwards.
    for (const [name, value] of [
      ['e', '40'],
      ['a', '30'],
    ] as const) {
      const cells = scene.labels
        .filter((l) => l.text === value)
        .map((l) => Math.abs(l.x - at(name)));
      expect(Math.min(...cells)).toBeLessThan(1);
    }
  });
});

describe('the second axes in a file', () => {
  const NS =
    'xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" ' +
    'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"';
  const axis = (tag: string, id: number, cross: number, said = '', back = false): string =>
    `<c:${tag}><c:axId val="${id}"/><c:scaling><c:orientation val="${back ? 'maxMin' : 'minMax'}"/></c:scaling>` +
    `<c:delete val="0"/><c:axPos val="l"/>${said.includes('tickLblPos') ? '' : '<c:tickLblPos val="nextTo"/>'}${said.replace(/<c:cross.*/, '')}` +
    `<c:crossAx val="${cross}"/>${/<c:cross.*/.exec(said)?.[0] ?? ''}</c:${tag}>`;
  const ser = (i: number): string =>
    `<c:ser><c:idx val="${i}"/><c:order val="${i}"/><c:val><c:numLit><c:ptCount val="1"/><c:pt idx="0"><c:v>3</c:v></c:pt></c:numLit></c:val></c:ser>`;
  const parsed = (said: string, firstBack = false, secondBack = false): Chart =>
    parseChart(
      new TextEncoder().encode(
        `<c:chartSpace ${NS}><c:chart><c:plotArea>` +
          `<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/>${ser(0)}<c:axId val="1"/><c:axId val="2"/></c:barChart>` +
          `<c:lineChart><c:grouping val="standard"/>${ser(1)}<c:axId val="3"/><c:axId val="4"/></c:lineChart>` +
          axis('catAx', 1, 2, '', firstBack) +
          axis('valAx', 2, 1) +
          axis('valAx', 4, 3, said) +
          axis('catAx', 3, 4, '', secondBack) +
          '</c:plotArea></c:chart></c:chartSpace>',
      ),
      defaultColorResolver,
    )!;
  const saidOf = (c: Chart) => [
    c.secondaryValAxisCrosses,
    c.secondaryValTickLabelPos,
    c.catAxisReversed,
    c.secondaryCatAxisReversed,
  ];
  const cases: ReadonlyArray<readonly [Chart, ReturnType<typeof saidOf>]> = [
    [parsed('<c:crosses val="max"/>'), [undefined, undefined, undefined, undefined]],
    [parsed(''), ['autoZero', undefined, undefined, undefined]],
    [parsed('<c:crosses val="min"/>'), ['min', undefined, undefined, undefined]],
    [
      parsed('<c:tickLblPos val="low"/><c:crosses val="max"/>', true),
      [undefined, 'low', true, false],
    ],
    [parsed('<c:crosses val="max"/>', true, true), [undefined, undefined, true, undefined]],
    [parsed('<c:crosses val="max"/>', false, true), [undefined, undefined, undefined, true]],
  ];

  it('are read, and written as they were', () => {
    for (const [chart, said] of cases) {
      expect(saidOf(chart)).toEqual(said);
      const copy = new TextEncoder().encode(chartSpaceXml(chart));
      expect(saidOf(parseChart(copy, defaultColorResolver)!)).toEqual(said);
    }
  });
});
