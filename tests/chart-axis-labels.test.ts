// §21.2.2.25, §21.2.2.216 — where a chart's axis labels stand and how the names
// along its foot are fitted, as Excel and Word for Mac print our probes x9s to
// x9x and wc2b (22.12.2026). The widths here are a stand-in's, half the size a
// letter; the distances and the choices are the measured ones.

import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildXlsx } from './fixtures/build-xlsx';
import type { AxisNames } from '@/core/drawingml/chart-axis-labels';
import type { Chart } from '@/core/document-model';
import type { ChartLabel } from '@/core/drawingml/chart-geometry';
import { flowRenderOptions } from '@/core/converter/project';
import { Ream } from '@/core/converter/ream';
import { FontRegistry } from '@/core/font';
import { layoutStyledDocument } from '@/layout/styled-layout';
import { buildChartScene } from '@/core/drawingml/chart-geometry';
import { chartSpaceXml } from '@/core/drawingml/chart-serializer';
import { defaultColorResolver } from '@/core/drawingml/colors';
import {
  TITLE_PAD_PT,
  baselineOffset,
  fitAxisNames,
  sideDrop,
  titleLine,
} from '@/core/drawingml/chart-axis-labels';
import { parseChart } from '@/core/drawingml/chart-parser';

const width = (t: string, sizePt = 10): number => t.length * sizePt * 0.5;
const fit = (texts: ReadonlyArray<string>, slot: number, more: Partial<AxisNames> = {}) =>
  fitAxisNames({
    text: (i) => texts[i]!,
    count: texts.length,
    sizePt: 10,
    width,
    slot,
    fromEnd: false,
    roomPt: 200,
    ...more,
  });
const numbers = (n: number): Array<string> => Array.from({ length: n }, (_, i) => String(i + 1));

describe('the names along an axis', () => {
  it('lie on one line while the widest fits its category', () => {
    const f = fit(['North', 'South', 'East'], 25 / 0.79);
    expect(f.angleDeg).toBe(0);
    expect(f.shown.map((s) => s.lines)).toEqual([['North'], ['South'], ['East']]);
    expect(f.depthPt).toBeCloseTo(18.5, 1);
  });

  it('turn rather than be left out: a hundred numbers upright, every fifth of them', () => {
    // Excel over 283pt of columns, 10pt labels.
    const hundred = fit(numbers(100), 2.83);
    expect(hundred.angleDeg).toBe(90);
    expect(hundred.shown.slice(0, 3).map((s) => s.lines[0])).toEqual(['1', '6', '11']);
    const seven = fit(numbers(700), 283 / 700);
    expect(seven.shown[1]!.index).toBe(31);
  });

  it('turn to 45° where that shows as many: thirty names, every second', () => {
    const f = fit(
      numbers(30).map((n) => `Category ${n}`),
      9.43,
    );
    expect(f.angleDeg).toBe(45);
    expect(f.shown).toHaveLength(15);
  });

  it('break at their spaces where every word fits', () => {
    const f = fit(['High School or Less', 'Some College or Associates Degree'], 63);
    expect(f.angleDeg).toBe(0);
    expect(f.shown[1]!.lines).toEqual(['Some College', 'or', 'Associates', 'Degree']);
    expect(f.depthPt).toBeCloseTo(6.3 + 4 * 12.2, 0);
  });

  it('do not break where that would take the plot’s room, nor inside a word', () => {
    expect(fit(['one two three four five six'], 26, { roomPt: 60 }).angleDeg).toBe(45);
    expect(fit(['2024-01-01', '2024-01-02'], 40).angleDeg).toBe(45);
  });

  it('stand as their author turned them, as often as he said', () => {
    expect(fit(['a', 'b'], 100, { angleDeg: 45 }).angleDeg).toBe(45);
    expect(fit(numbers(30), 4, { angleDeg: 0 }).angleDeg).toBe(0);
    expect(fit(numbers(30), 4, { angleDeg: 0 }).shown.length).toBeLessThan(30);
    const every = fit(numbers(9), 100, { step: 3 });
    expect(every.shown.map((s) => s.index)).toEqual([0, 3, 6]);
    // Told to show them all, it does, upright where at 45° they would meet.
    const all = fit(numbers(40), 13, { step: 1, width: (t) => 20 + width(t) });
    expect([all.angleDeg, all.shown.length]).toEqual([90, 40]);
  });

  it('count from the far end of an axis that runs backwards', () => {
    expect(fit(numbers(9), 100, { step: 4, fromEnd: true }).shown.map((s) => s.index)).toEqual([
      8, 4, 0,
    ]);
  });

  it('are cut, not left to push the plot out of the chart', () => {
    const f = fit([`${'x'.repeat(100)}`, 'b'], 20, { roomPt: 80 });
    expect(f.shown[0]!.lines[0]).toMatch(/^x+…$/u);
    expect(f.depthPt).toBeLessThanOrEqual(80);
  });
});

const columns = (categories: ReadonlyArray<string>, more: Partial<Chart> = {}): Chart => ({
  type: 'bar',
  barDir: 'col',
  grouping: 'clustered',
  categories,
  series: [{ name: 'S', values: categories.map((_, i) => (i === 0 ? 95 : 50)) }],
  hasLegend: false,
  text: { catAxis: { sizePt: 10 }, valAxis: { sizePt: 10 } },
  ...more,
});
const sceneOf = (chart: Chart) => buildChartScene(chart, 325, 195, width)!;
/** The plot, by its gridlines. */
const plotOf = (chart: Chart) => {
  const pts = (sceneOf(chart).gridlines ?? []).flatMap((g) => g.points);
  const [xs, ys] = [pts.map((p) => p[0]), pts.map((p) => p[1])];
  return {
    left: Math.min(...xs),
    right: 325 - Math.max(...xs),
    foot: Math.min(...ys),
    top: 195 - Math.max(...ys),
  };
};
const label = (chart: Chart, text: string): ChartLabel =>
  sceneOf(chart).labels.find((l) => l.text === text)!;

describe('where a plot and its labels stand', () => {
  it('keeps Excel’s margins round a chart of neither title nor legend', () => {
    // Excel: left 30.99 beside a "100" of 15.07pt, right 11.00, top 11.10, foot 25.05.
    const p = plotOf(columns(['a', 'b', 'c']));
    expect(Math.abs(p.left - width('100') - (30.99 - 15.07))).toBeLessThan(0.2);
    expect(p.right).toBeCloseTo(11, 1);
    expect(p.top).toBeCloseTo(11.1, 1);
    expect(p.foot).toBeCloseTo(25.05, 1);
  });

  it('keeps room for the half of the last value under bars that lie', () => {
    const p = plotOf(columns(['a', 'b'], { barDir: 'bar' }));
    expect(p.right).toBeCloseTo(11 + width('100') / 2, 1);
    expect(p.foot).toBeCloseTo(25.05, 1);
  });

  it('labels values that lie no closer than 3.555 of their size', () => {
    // Of our probes Excel labels 0 to 12 by 2 in `lies3560` of ch23, 35.60 pt apart, and not in
    // `errBar` of ch7a, 35.51 pt.
    const bars: Chart = {
      type: 'bar',
      barDir: 'bar',
      categories: ['a', 'b', 'c', 'd', 'e'],
      series: [{ values: [3, 5, 4, 8, 10.2] }],
      hasLegend: false,
    };
    const numbersAt = (w: number, byLibreOffice = false): ReadonlyArray<ChartLabel> =>
      buildChartScene(bars, w, 220, width, { byLibreOffice })!.labels.filter((l) =>
        /^\d+$/.test(l.text),
      );
    const valuesAt = (w: number, byLibreOffice = false): ReadonlyArray<string> =>
      numbersAt(w, byLibreOffice).map((l) => l.text);
    expect(valuesAt(224)).toEqual(['0', '5', '10', '15']);
    expect(valuesAt(233)).toEqual(['0', '2', '4', '6', '8', '10', '12']);
    let least = 224;
    while (valuesAt(least).length < 7) least += 0.02;
    const [zero, two] = numbersAt(least);
    const apart = (two!.x - zero!.x) / two!.sizePt;
    expect(apart).toBeGreaterThan(3.551);
    expect(apart).toBeLessThan(3.56);
    expect(valuesAt(224, true)).toEqual(['0', '2', '4', '6', '8', '10', '12']);
  });

  it('sets a name its own size and more under the axis, not on it', () => {
    const chart = columns(['North', 'South']);
    expect(plotOf(chart).foot - label(chart, 'North').y).toBeCloseTo(16.3, 1);
    expect(label(chart, 'North').align).toBe('center');
  });

  it('ends a name at 45° under its category, and moves the plot in for the first', () => {
    const names = numbers(10).map((n) => `Category ${n}`);
    const chart = columns(names);
    const p = plotOf(chart);
    const first = label(chart, 'Category 1');
    expect(first).toMatchObject({ rotationDeg: 45, align: 'right' });
    expect(p.foot - first.y).toBeCloseTo(13.2, 1);
    // Its far corner is 6.5pt inside the chart.
    const far = first.x - width('Category 1') * Math.SQRT1_2 - 9.707 * Math.SQRT1_2;
    expect(far).toBeCloseTo(6.5, 0);
    expect(p.left).toBeGreaterThan(plotOf(columns(['a'])).left);
  });

  it('stands them over the axis at the high end, turned the other way about', () => {
    const chart = columns(['North', 'South'], { catTickLabelPos: 'high', catLabelAngleDeg: 90 });
    const p = plotOf(chart);
    expect(label(chart, 'North')).toMatchObject({ rotationDeg: 90, align: 'left' });
    expect(label(chart, 'North').y - (195 - p.top)).toBeCloseTo(6.3, 1);
  });
});

describe('the baselines Excel for Mac prints, a whole number of points under the top of a line', () => {
  it.each([
    // Our probes ch11, ch13 and ch17: under the top of a title's line, whose box begins 6 pt under the chart's.
    ['Calibri', 9.6, 16.6],
    ['Calibri', 10, 17.56],
    ['Calibri', 14, 20.44],
    ['Calibri', 18, 24.52],
    ['Calibri', 21.6, 28.6],
    ['Arial', 14, 20.44],
    ['Arial', 18, 24.52],
  ])('of a title in %s at %s pt', (family, sizePt, printed) => {
    const { over } = titleLine({ family, sizePt });
    expect(Math.abs(6 + TITLE_PAD_PT + over - printed)).toBeLessThan(0.11);
    expect(Number.isInteger(over)).toBe(true);
  });

  it.each([
    [8, 13.06, 2.26],
    [10, 16.29, 3.09],
    [18, 28.5, 5.22],
  ])('of labels of %s pt under an axis and beside one', (sizePt, under, beside) => {
    expect(Math.abs(-baselineOffset(sizePt, false) - under)).toBeLessThan(0.17);
    expect(Math.abs(sideDrop(sizePt) - beside)).toBeLessThan(0.05);
  });

  it('of names over an axis: 10.13 to 10.23 pt at 10 pt, nearer to a 3-D box’s', () => {
    // Excel’s prints of our probes ch15a (`back`), ch21 (`colBack`, `crossMax`, `colBackNeg`) and ch19.
    expect(Math.abs(baselineOffset(10, true) - 10.18)).toBeLessThan(0.1);
    expect(baselineOffset(10, true, { inBox: true })).toBeCloseTo(8.507, 5);
  });

  it('are left as they were where LibreOffice is followed', () => {
    expect(baselineOffset(10, true, { plain: true })).toBeCloseTo(8.8, 5);
    expect(-baselineOffset(10, false, { plain: true })).toBeCloseTo(16.007, 5);
    expect(sideDrop(18, { plain: true })).toBe(6);
  });
});

describe('a turned name on the page', () => {
  it('ends under its category however long it is, at any angle', () => {
    const regular = readFileSync(new URL('./fixtures/fonts/Roboto-Regular.ttf', import.meta.url));
    const registry = FontRegistry.fromBytes({ regular: new Uint8Array(regular) });
    const names = ['A', 'A much longer name', 'Another'];
    const pt = (v: string | number, i: number) => `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`;
    const ends = (rot: number): Array<[number, number]> => {
      const xlsx = buildXlsx({
        rows: [['x']],
        sheetChart: {
          chartXml:
            '<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><c:chart><c:plotArea><c:barChart><c:barDir val="col"/><c:ser><c:idx val="0"/><c:order val="0"/>' +
            `<c:cat><c:strLit><c:ptCount val="3"/>${names.map(pt).join('')}</c:strLit></c:cat>` +
            `<c:val><c:numLit><c:ptCount val="3"/>${[1, 2, 3].map(pt).join('')}</c:numLit></c:val></c:ser>` +
            '<c:axId val="1"/><c:axId val="2"/></c:barChart><c:catAx><c:axId val="1"/><c:delete val="0"/><c:axPos val="b"/>' +
            `<c:txPr><a:bodyPr rot="${rot}"/><a:p/></c:txPr><c:crossAx val="2"/></c:catAx>` +
            '<c:valAx><c:axId val="2"/><c:delete val="0"/><c:axPos val="l"/><c:crossAx val="1"/></c:valAx></c:plotArea></c:chart></c:chartSpace>',
        },
      });
      const flow = Ream.parse(xlsx).flow;
      const { pages } = layoutStyledDocument(flow.body, { registry, ...flowRenderOptions(flow) });
      return pages
        .flatMap((p) => p.commands)
        .flatMap((c) => {
          if (c.type !== 'line' || !c.rotationDeg) return [];
          const rad = (c.rotationDeg * Math.PI) / 180;
          const w = c.line.contentWidthPt;
          // The page runs down from its top.
          return [[c.originX + w * Math.cos(rad), c.baselineY - w * Math.sin(rad)]];
        });
    };
    for (const rot of [-2700000, -5400000, -1800000]) {
      const [a, b, c] = ends(rot);
      expect(b![0] - a![0]).toBeCloseTo(c![0] - b![0], 3);
      expect(b![0] - a![0]).toBeGreaterThan(20);
      expect([b![1], c![1]]).toEqual([expect.closeTo(a![1], 3), expect.closeTo(a![1], 3)]);
    }
  });
});

describe('the angle and the step an author gave the names', () => {
  const C = 'http://schemas.openxmlformats.org/drawingml/2006/chart';
  const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
  const read = (body: string, skip = ''): Chart =>
    parseChart(
      new TextEncoder().encode(
        `<c:chartSpace xmlns:c="${C}" xmlns:a="${A}"><c:chart><c:plotArea><c:barChart><c:barDir val="col"/>` +
          '<c:ser><c:idx val="0"/><c:order val="0"/><c:val><c:numLit><c:ptCount val="1"/><c:pt idx="0"><c:v>1</c:v></c:pt></c:numLit></c:val></c:ser>' +
          '<c:axId val="1"/><c:axId val="2"/></c:barChart><c:catAx><c:axId val="1"/><c:delete val="0"/><c:axPos val="b"/>' +
          `<c:txPr>${body}<a:p/></c:txPr><c:crossAx val="2"/>${skip}</c:catAx>` +
          '<c:valAx><c:axId val="2"/><c:delete val="0"/><c:axPos val="l"/><c:crossAx val="1"/></c:valAx></c:plotArea></c:chart></c:chartSpace>',
      ),
      defaultColorResolver,
    )!;

  it('are read, and none where Office is to choose', () => {
    expect(read('<a:bodyPr rot="-2700000" vert="horz"/>').catLabelAngleDeg).toBe(45);
    expect(read('<a:bodyPr rot="5400000"/>').catLabelAngleDeg).toBe(-90);
    expect(read('<a:bodyPr rot="0"/>').catLabelAngleDeg).toBe(0);
    expect(read('<a:bodyPr vert="vert270"/>').catLabelAngleDeg).toBe(90);
    expect(read('<a:bodyPr rot="-60000000"/>').catLabelAngleDeg).toBeUndefined();
    expect(read('<a:bodyPr/>').catLabelAngleDeg).toBeUndefined();
    expect(read('<a:bodyPr/>', '<c:tickLblSkip val="3"/>').catLabelStep).toBe(3);
  });

  it('are written as they were read', () => {
    const chart = read('<a:bodyPr rot="-2700000" vert="horz"/>', '<c:tickLblSkip val="3"/>');
    const again = parseChart(new TextEncoder().encode(chartSpaceXml(chart)), defaultColorResolver)!;
    expect([again.catLabelAngleDeg, again.catLabelStep]).toEqual([45, 3]);
  });
});
