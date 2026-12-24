// Titles and legends where their author put them, §21.2.2.104 c:manualLayout. The
// room a title's box keeps round its text is Excel's, from 45544.xlsx; how a legend
// fills a box its author stretched is LibreOffice's, not measured in Excel.

import { describe, expect, it } from 'vitest';

import type { Chart } from '@/core/document-model';
import type { ChartLabel } from '@/core/drawingml/chart-geometry';
import { buildChartScene } from '@/core/drawingml/chart-geometry';
import { chartSpaceXml } from '@/core/drawingml/chart-serializer';
import { defaultColorResolver } from '@/core/drawingml/colors';
import { parseChart } from '@/core/drawingml/chart-parser';

const width = (t: string, sizePt = 10): number => t.length * sizePt * 0.5;
const NS =
  'xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" ' +
  'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"';
const read = (xml: string): Chart =>
  parseChart(new TextEncoder().encode(xml), defaultColorResolver)!;

const EDGE = '<c:xMode val="edge"/><c:yMode val="edge"/>';
const layout = (values: Record<string, number | string>, modes = EDGE): string =>
  `<c:layout><c:manualLayout>${modes}${Object.entries(values)
    .map(([tag, v]) => `<c:${tag} val="${v}"/>`)
    .join('')}</c:manualLayout></c:layout>`;
const title = (text: string, place = '', body = '<a:bodyPr/>'): string =>
  `<c:title><c:tx><c:rich>${body}<a:p><a:r><a:rPr sz="1000"/><a:t>${text}</a:t></a:r></a:p>` +
  `</c:rich></c:tx>${place}<c:overlay val="0"/></c:title>`;
interface Parts {
  readonly names?: ReadonlyArray<string>;
  readonly title?: string;
  readonly legend?: string;
  readonly upright?: string;
  readonly lying?: string;
}
const chartOf = ({ names = ['One'], legend = '', upright = '', lying = '', ...p }: Parts): Chart =>
  read(
    `<c:chartSpace ${NS}><c:chart>${p.title ?? ''}<c:plotArea><c:barChart><c:barDir val="col"/>` +
      names
        .map(
          (name, k) =>
            `<c:ser><c:idx val="${k}"/><c:order val="${k}"/><c:tx><c:v>${name}</c:v></c:tx><c:val>` +
            '<c:numLit><c:ptCount val="1"/><c:pt idx="0"><c:v>5</c:v></c:pt></c:numLit></c:val></c:ser>',
        )
        .join('') +
      '<c:axId val="1"/><c:axId val="2"/></c:barChart>' +
      `<c:catAx><c:axId val="1"/><c:delete val="0"/><c:axPos val="b"/>${lying}<c:crossAx val="2"/></c:catAx>` +
      `<c:valAx><c:axId val="2"/><c:delete val="0"/><c:axPos val="l"/>${upright}<c:crossAx val="1"/></c:valAx>` +
      `</c:plotArea>${legend}</c:chart></c:chartSpace>`,
  );
const legendAt = (pos: string, place: string): string =>
  `<c:legend><c:legendPos val="${pos}"/>${place}<c:overlay val="0"/></c:legend>`;

const [W, H] = [400, 200];
const labelsOf = (chart: Chart): ReadonlyArray<ChartLabel> =>
  buildChartScene(chart, W, H, width)!.labels;
const labelOf = (chart: Chart, text: string): ChartLabel =>
  labelsOf(chart).find((l) => l.text === text)!;

describe('a title its author moved', () => {
  it('has the corner of its box where the file says, 1.35 pt beside its text and 1.5 over it', () => {
    const at = labelOf(chartOf({ title: title('Costs', layout({ x: 0.1, y: 0.25 })) }), 'Costs');
    expect(at.align).toBe('center');
    // 40 pt in and 50 pt down, plus the box's own margin; the baseline is a whole number under it.
    expect(at.x - width('Costs', at.sizePt) / 2).toBeCloseTo(41.35, 5);
    expect(H - at.y - Math.round(0.952 * at.sizePt)).toBeCloseTo(51.5, 5);
  });

  it('is counted from where the chart would set it, where no mode is stated', () => {
    const still = labelOf(chartOf({ title: title('Costs') }), 'Costs');
    const moved = labelOf(
      chartOf({ title: title('Costs', layout({ x: -0.1, y: 0.2 }, '')) }),
      'Costs',
    );
    expect(moved.x - still.x).toBeCloseTo(-40, 5);
    expect(moved.y - still.y).toBeCloseTo(-40, 5);
  });

  it('is kept inside the chart', () => {
    const at = labelOf(chartOf({ title: title('Costs', layout({ x: 0.99, y: 1 })) }), 'Costs');
    expect(at.x + width('Costs', at.sizePt) / 2).toBeCloseTo(W - 1.35, 5);
    expect(at.y).toBeGreaterThan(0);
  });

  it('of an upright axis is placed by the box it stands in turned', () => {
    const at = labelOf(chartOf({ upright: title('Volts', layout({ x: 0.05, y: 0.5 })) }), 'Volts');
    expect(at.rotationDeg).toBe(90);
    expect(at.x - Math.round(0.952 * at.sizePt)).toBeCloseTo(20 + 1.5, 5);
    expect(H - at.y - width('Volts', at.sizePt) / 2).toBeCloseTo(100 + 1.35, 5);
  });

  it('of an upright axis reads level where it is not turned, and has its width of room', () => {
    const level = chartOf({ upright: title('Volts', '', '<a:bodyPr rot="0" vert="horz"/>') });
    const turned = chartOf({ upright: title('Volts') });
    expect(level.placements).toEqual({ valAxisTitle: { rotationDeg: 0 } });
    expect(turned.placements).toBeUndefined();
    expect(labelOf(level, 'Volts').rotationDeg).toBeUndefined();
    const left = (chart: Chart): number =>
      Math.min(...buildChartScene(chart, W, H, width)!.rects.map((r) => r.x));
    expect(left(level)).toBeGreaterThan(left(turned));
    expect(labelOf(level, 'Volts').x + width('Volts') / 2).toBeLessThan(left(level));
  });
});

describe('a legend its author placed', () => {
  const names = ['One', 'Two', 'Six', 'Ten'];
  const keysOf = (chart: Chart) =>
    names.map((name) => {
      const { x, y } = labelOf(chart, name);
      return { x: Math.round(x), down: Math.round(H - y) };
    });

  it('stands in its box, its entries spread over the height of a narrow one', () => {
    const chart = chartOf({
      names,
      legend: legendAt('r', layout({ x: 0.5, y: 0.1, w: 0.1, h: 0.4 })),
    });
    expect(chart.placements).toEqual({ legend: { x: 0.5, y: 0.1, w: 0.1, h: 0.4, edge: true } });
    const keys = keysOf(chart);
    expect(new Set(keys.map((k) => k.x)).size).toBe(1);
    expect(keys[0]!.x).toBeGreaterThan(200);
    expect(keys[0]!.x + width('One')).toBeLessThan(240);
    // Four rows of 20 pt from 20 pt down, each name in the middle of its own.
    expect(keys.map((k) => k.down)).toEqual([33, 53, 73, 93]);
  });

  it('has as many columns as fit across its box', () => {
    const wide = chartOf({ names, legend: legendAt('r', layout({ x: 0, y: 0, w: 1, h: 0.1 })) });
    expect(new Set(keysOf(wide).map((k) => k.down)).size).toBe(1);
    const steps = keysOf(wide).map((k, i, all) => k.x - (all[i - 1]?.x ?? 0));
    expect(steps.slice(1)).toEqual([100, 100, 100]);
    const half = chartOf({ names, legend: legendAt('b', layout({ x: 0, y: 0, w: 0.2, h: 0.2 })) });
    const [one, two, six, ten] = keysOf(half);
    expect([two!.down, six!.x, ten!.x]).toEqual([one!.down, one!.x, two!.x]);
    expect(six!.down - one!.down).toBe(20);
  });

  it('keeps its own size where only its corner is stated, and every entry', () => {
    const chart = chartOf({ names, legend: legendAt('r', layout({ x: 0.8, y: 0.9 })) });
    const downs = keysOf(chart).map((k) => k.down);
    expect(downs.slice(1).every((d, i) => d - downs[i]! > 10)).toBe(true);
    // It would run out of the chart's foot, and is held inside it.
    expect(Math.max(...downs)).toBeLessThan(H);
  });

  it('stays in one row over or under the plot where only its corner is stated', () => {
    const chart = chartOf({
      names: ['One', 'A long name', 'Two'],
      legend: legendAt('b', layout({ x: 0, y: 0.1 })),
    });
    const at = ['One', 'A long name', 'Two'].map((name) => labelOf(chart, name));
    expect(new Set(at.map((l) => l.y)).size).toBe(1);
    expect(at[2]!.x).toBeGreaterThan(at[1]!.x + width('A long name', at[1]!.sizePt));
  });

  it('leaves the plot where it would have been', () => {
    const plotOf = (place: string) =>
      buildChartScene(chartOf({ names, legend: legendAt('r', place) }), W, H, width)!.gridlines;
    expect(plotOf(layout({ x: 0, y: 0 }))).toEqual(plotOf(''));
  });

  it('may state where it ends and not how large it is', () => {
    const modes = `${EDGE}<c:wMode val="edge"/><c:hMode val="edge"/>`;
    const chart = chartOf({
      legend: legendAt('r', layout({ x: 0.5, y: 0.25, w: 0.75, h: 0.75 }, modes)),
    });
    expect(chart.placements?.legend).toEqual({ x: 0.5, y: 0.25, w: 0.25, h: 0.5, edge: true });
  });
});

describe('a chart written back', () => {
  it('states the places it was read with, in the schema’s order', () => {
    const chart = chartOf({
      title: title('Costs', layout({ x: 0.1, y: 0.25 })),
      legend: legendAt('r', layout({ x: 0.5, y: 0.1, w: 0.1, h: 0.4 })),
      upright: title('Volts', layout({ x: 0.05, y: 0.5 }), '<a:bodyPr rot="0" vert="horz"/>'),
      lying: title('Hertz', layout({ x: 0.1, y: -0.05 }, '')),
    });
    expect(chart.placements).toEqual({
      title: { x: 0.1, y: 0.25, edge: true },
      legend: { x: 0.5, y: 0.1, w: 0.1, h: 0.4, edge: true },
      valAxisTitle: { x: 0.05, y: 0.5, edge: true, rotationDeg: 0 },
      catAxisTitle: { x: 0.1, y: -0.05 },
    });
    const xml = chartSpaceXml(chart);
    expect(read(xml).placements).toEqual(chart.placements);
    expect(xml).toMatch(/<\/c:tx><c:layout>.*?<\/c:layout><c:overlay val="0"\/><\/c:title>/u);
    expect(xml).toMatch(/<c:legendPos val="r"\/><c:layout>.*?<\/c:layout><c:overlay/u);
  });
});
