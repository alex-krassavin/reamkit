// §21.2.2.130 `c:orientation` `maxMin` — a value axis that runs backwards. `back` is a chart
// of our probe ch15a, printed by Excel for Mac 16.118 on 250 by 220 pt; the others are drawn
// as LibreOffice 26.8 prints our probe ch21.

import { describe, expect, it } from 'vitest';

import type { Chart } from '@/core/document-model';
import type { ChartLabel, ChartRect, ChartScene } from '@/core/drawingml/chart-geometry';
import { buildChartScene } from '@/core/drawingml/chart-geometry';
import { parseChart } from '@/core/drawingml/chart-parser';
import { chartSpaceXml } from '@/core/drawingml/chart-serializer';
import { defaultColorResolver } from '@/core/drawingml/colors';

const NS =
  'xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" ' +
  'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"';

interface Axis {
  readonly tag?: string;
  readonly pos: string;
  readonly back?: boolean;
  readonly inner?: string;
  readonly crosses?: string;
  readonly lbl?: string;
  readonly gone?: boolean;
}
const axis = (id: number, cross: number, a: Axis): string =>
  `<c:${a.tag ?? 'valAx'}><c:axId val="${id}"/><c:scaling>${a.inner ?? ''}<c:orientation val="${a.back ? 'maxMin' : 'minMax'}"/></c:scaling>` +
  `<c:delete val="${a.gone ? 1 : 0}"/><c:axPos val="${a.pos}"/>${a.tag ? '' : '<c:majorGridlines/>'}<c:numFmt formatCode="General" sourceLinked="0"/>` +
  `<c:majorTickMark val="out"/><c:tickLblPos val="${a.lbl ?? 'nextTo'}"/><c:crossAx val="${cross}"/><c:crosses val="${a.crosses ?? 'autoZero'}"/></c:${a.tag ?? 'valAx'}>`;
const points = (values: ReadonlyArray<number>): string =>
  `<c:numLit><c:ptCount val="${values.length}"/>${values.map((v, i) => `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`).join('')}</c:numLit>`;
const names = (count: number): string =>
  `<c:cat><c:strLit><c:ptCount val="${count}"/>${[...'abcde']
    .slice(0, count)
    .map((v, i) => `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`)
    .join('')}</c:strLit></c:cat>`;
const COLORS = ['112233', '445566'];
const series = (values: ReadonlyArray<number>, i: number, x?: ReadonlyArray<number>): string =>
  `<c:ser><c:idx val="${i}"/><c:order val="${i}"/><c:spPr><a:solidFill><a:srgbClr val="${COLORS[i]}"/></a:solidFill></c:spPr><c:invertIfNegative val="0"/>` +
  (x
    ? `<c:xVal>${points(x)}</c:xVal><c:yVal>${points(values)}</c:yVal>`
    : `${names(values.length)}<c:val>${points(values)}</c:val>`) +
  '</c:ser>';
const page = (plot: string): string =>
  `<c:chartSpace ${NS}><c:chart><c:autoTitleDeleted val="1"/><c:plotArea>${plot}</c:plotArea><c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/></c:chart></c:chartSpace>`;

interface Bars {
  readonly data?: ReadonlyArray<ReadonlyArray<number>>;
  readonly lying?: boolean;
  readonly cat?: Partial<Axis>;
  readonly val?: Partial<Axis>;
}
const bars = ({ data = [[3, 5, 4, 8, 9]], lying, cat, val }: Bars = {}): string =>
  page(
    `<c:barChart><c:barDir val="${lying ? 'bar' : 'col'}"/><c:grouping val="clustered"/>${data.map((v, i) => series(v, i)).join('')}<c:axId val="1"/><c:axId val="2"/></c:barChart>` +
      axis(1, 2, { tag: 'catAx', pos: lying ? 'l' : 'b', ...cat }) +
      axis(2, 1, { pos: lying ? 'b' : 'l', back: true, ...val }),
  );
const scatter = (x: boolean, y: boolean): string =>
  page(
    `<c:scatterChart><c:scatterStyle val="lineMarker"/>${series([3, 5, 4, 8, 9], 0, [1.5, 2.5, 3, 4, 4.5])}<c:axId val="1"/><c:axId val="2"/></c:scatterChart>` +
      axis(1, 2, { pos: 'b', back: x }) +
      axis(2, 1, { pos: 'l', back: y }),
  );

const read = (xml: string): Chart =>
  parseChart(new TextEncoder().encode(xml), defaultColorResolver, undefined, {}, {})!;
const measure = (text: string, sizePt: number): number => text.length * sizePt * 0.5;
const drawn = (chart: Chart, byLibreOffice = false): ChartScene =>
  buildChartScene(chart, 250, 220, measure, { byLibreOffice })!;
const barsOf = (scene: ChartScene, hex = COLORS[0]): Array<ChartRect> =>
  scene.rects.filter((r) => r.fillHex === hex);
const labelOf = (scene: ChartScene, text: string): ChartLabel =>
  scene.labels.find((l) => l.text === text)!;
/** The numbers beside an upright axis, from its foot. */
const upwards = (scene: ChartScene): Array<string> =>
  scene.labels
    .filter((l) => /^-?\d+$/.test(l.text))
    .sort((a, b) => a.y - b.y)
    .map((l) => l.text);
/** …and those under or over a lying one, from its left. */
const rightwards = (scene: ChartScene): Array<string> =>
  scene.labels
    .filter((l) => /^-?\d+$/.test(l.text) && l.align === 'center')
    .sort((a, b) => a.x - b.x)
    .map((l) => l.text);
const plotOf = (scene: ChartScene): { foot: number; top: number } => {
  const ys = scene.gridlines!.flatMap((l) => l.points.map((p) => p[1]));
  return { foot: Math.min(...ys), top: Math.max(...ys) };
};

describe('columns on a value axis that runs backwards', () => {
  it('hang from the top of the plot, the least value there and the names over it', () => {
    const scene = drawn(read(bars()));
    const { top } = plotOf(scene);
    expect(upwards(scene)).toEqual(['10', '9', '8', '7', '6', '5', '4', '3', '2', '1', '0']);
    for (const r of barsOf(scene)) expect(r.y + r.h).toBeCloseTo(top, 5);
    expect(barsOf(scene).map((r) => Math.round((r.h / barsOf(scene)[0]!.h) * 3))).toEqual([
      3, 5, 4, 8, 9,
    ]);
    expect(labelOf(scene, 'a').y).toBeGreaterThan(top);
  });

  it('leave the names the room Excel leaves them on a logarithmic axis', () => {
    const scene = drawn(
      read(bars({ data: [[3, 50, 700]], val: { inner: '<c:logBase val="10"/>' } })),
    );
    const { foot, top } = plotOf(scene);
    // Excel's plot begins 25.1 pt under the chart's top and ends 11.1 pt over its foot.
    expect(220 - top).toBeCloseTo(25.1, 0);
    expect(foot).toBeCloseTo(11.1, 0);
    expect(upwards(scene)).toEqual(['1000', '100', '10', '1']);
  });

  it('go up from zero where they are below it, and the names stand over the axis there', () => {
    const scene = drawn(read(bars({ data: [[3, -5, 4]] })));
    const [up, down] = [barsOf(scene)[1]!, barsOf(scene)[0]!];
    expect(up.y).toBeCloseTo(down.y + down.h, 5);
    const a = labelOf(scene, 'a');
    expect(a.y).toBeGreaterThan(up.y);
    expect(a.y).toBeLessThan(plotOf(scene).top);
  });

  it('are named at the foot where the axis says "high", and at the top where it says "low"', () => {
    const named = (lbl: string): number => labelOf(drawn(read(bars({ cat: { lbl } }))), 'a').y;
    const { foot, top } = plotOf(drawn(read(bars({ cat: { lbl: 'high' } }))));
    expect(named('high')).toBeLessThan(foot);
    expect(named('low')).toBeGreaterThan(top - 20);
  });

  it('grow from the foot where the axes cross at the greatest value', () => {
    const scene = drawn(read(bars({ cat: { crosses: 'max' } })));
    const { foot } = plotOf(scene);
    for (const r of barsOf(scene)) expect(r.y).toBeCloseTo(foot, 5);
    expect(labelOf(scene, 'a').y).toBeLessThan(foot);
  });

  it('are drawn so in the profile of LibreOffice as well', () => {
    const scene = drawn(read(bars()), true);
    expect(upwards(scene).at(-1)).toBe('0');
    expect(labelOf(scene, 'a').y).toBeGreaterThan(plotOf(scene).top);
  });
});

describe('lying bars on a value axis that runs backwards', () => {
  it('grow from the right, where their names stand', () => {
    const scene = drawn(read(bars({ lying: true })));
    const right = Math.max(...barsOf(scene).map((r) => r.x + r.w));
    for (const r of barsOf(scene)) expect(r.x + r.w).toBeCloseTo(right, 5);
    expect(rightwards(scene).at(-1)).toBe('0');
    expect(labelOf(scene, 'a').align).toBe('left');
    expect(labelOf(scene, 'a').x).toBeGreaterThan(right);
  });
});

describe('a cluster on a category axis that runs backwards', () => {
  const two = [
    [3, 5, 4],
    [2, 1, 4],
  ];

  it('has its columns the other way round as well', () => {
    const forth = drawn(read(bars({ data: two, val: { back: false } })));
    const back = drawn(read(bars({ data: two, val: { back: false }, cat: { back: true } })));
    expect(barsOf(forth)[0]!.x).toBeLessThan(barsOf(forth, COLORS[1])[0]!.x);
    const [first, second] = [barsOf(back), barsOf(back, COLORS[1])];
    for (const [i, r] of first.entries()) expect(r.x).toBeCloseTo(second[i]!.x + r.w, 5);
  });

  it('has the first of its lying bars at the top', () => {
    const scene = drawn(
      read(bars({ data: two, lying: true, val: { back: false }, cat: { back: true } })),
    );
    const [first, second] = [barsOf(scene), barsOf(scene, COLORS[1])];
    for (const [i, r] of first.entries()) expect(r.y).toBeGreaterThan(second[i]!.y);
  });
});

describe('a scatter whose axes run backwards', () => {
  const at = (scene: ChartScene): Array<readonly [number, number]> => [
    ...scene.polylines.find((l) => l.points.length > 4)!.points,
  ];

  it('is turned round from left to right, its values beside it at the right', () => {
    const scene = drawn(read(scatter(true, false)));
    expect(rightwards(scene)).toEqual(['5', '4', '3', '2', '1', '0']);
    expect(at(scene)[0]![0]).toBeGreaterThan(at(scene).at(-1)![0]);
    expect(labelOf(scene, '9').align).toBe('left');
  });

  it('is turned upside down, its lying axis over it', () => {
    const scene = drawn(read(scatter(false, true)));
    expect(at(scene)[0]![1]).toBeGreaterThan(at(scene).at(-1)![1]);
    const lying = scene.labels.filter((l) => l.align === 'center');
    expect(Math.min(...lying.map((l) => l.y))).toBeGreaterThan(plotOf(scene).top);
  });
});

describe('a secondary value axis that runs backwards', () => {
  const xml = page(
    `<c:lineChart><c:grouping val="standard"/>${series([3, 5, 4], 0)}<c:axId val="1"/><c:axId val="2"/></c:lineChart>` +
      `<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/>${series([20, 10, 30], 1)}<c:axId val="3"/><c:axId val="4"/></c:barChart>` +
      axis(1, 2, { tag: 'catAx', pos: 'b' }) +
      axis(2, 1, { pos: 'l' }) +
      axis(3, 4, { tag: 'catAx', pos: 'b', gone: true }) +
      axis(4, 3, { pos: 'r', back: true, crosses: 'max' }),
  );

  it('has its columns hang from the top beside a line that does not', () => {
    const chart = read(xml);
    expect(chart).toMatchObject({ secondaryValAxisReversed: true });
    expect(chart).not.toHaveProperty('valAxisReversed');
    const scene = drawn(chart);
    const { top } = plotOf(scene);
    for (const r of barsOf(scene, COLORS[1])) expect(r.y + r.h).toBeCloseTo(top, 5);
    const beside = scene.labels.filter((l) => l.align === 'left').sort((a, b) => a.y - b.y);
    expect(beside.at(-1)!.text).toBe('0');
  });

  it('is written so', () => {
    const copy = read(chartSpaceXml(read(xml)));
    expect(copy).toMatchObject({ secondaryValAxisReversed: true });
    expect(copy).not.toHaveProperty('valAxisReversed');
  });
});

it('keeps the directions of a scatter in a copy', () => {
  const copy = read(chartSpaceXml(read(scatter(true, true))));
  expect(copy).toMatchObject({ catAxisReversed: true, valAxisReversed: true });
});
