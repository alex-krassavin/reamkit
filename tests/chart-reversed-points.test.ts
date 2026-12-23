// §21.2.2.130 `maxMin` — a chart whose categories run backwards: each point goes
// with its category, and keeps what it says of itself.

import { strToU8 } from 'fflate';
import { describe, expect, it } from 'vitest';

import type { Chart } from '@/core/document-model';
import { buildChartScene } from '@/core/drawingml/chart-geometry';
import { parseChart } from '@/core/drawingml/chart-parser';
import { defaultColorResolver } from '@/core/drawingml/colors';

const NS =
  'xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" ' +
  'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"';
const points = (values: ReadonlyArray<number | string>): string =>
  `<c:ptCount val="${values.length}"/>` +
  values.map((v, i) => `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`).join('');
const chartOf = (own: string, vary: 0 | 1, orientation: string): Chart =>
  parseChart(
    strToU8(
      `<c:chartSpace ${NS}><c:chart><c:plotArea><c:barChart><c:barDir val="col"/><c:varyColors val="${vary}"/>` +
        `<c:ser><c:idx val="0"/><c:order val="0"/>${own}` +
        `<c:cat><c:strLit>${points(['Oak', 'Elm', 'Ash'])}</c:strLit></c:cat><c:val><c:numLit>${points([4, -3, -2])}</c:numLit></c:val></c:ser>` +
        '<c:axId val="1"/><c:axId val="2"/></c:barChart>' +
        `<c:catAx><c:axId val="1"/><c:scaling><c:orientation val="${orientation}"/></c:scaling><c:delete val="0"/><c:axPos val="b"/><c:crossAx val="2"/></c:catAx>` +
        '<c:valAx><c:axId val="2"/><c:delete val="0"/><c:axPos val="l"/><c:crossAx val="1"/></c:valAx></c:plotArea>' +
        '<c:legend><c:legendPos val="r"/><c:overlay val="0"/></c:legend></c:chart></c:chartSpace>',
    ),
    defaultColorResolver,
  )!;
const sceneOf = (chart: Chart) =>
  buildChartScene(chart, 400, 300, (text, sizePt) => text.length * sizePt * 0.5)!;
const barsOf = (chart: Chart) =>
  sceneOf(chart)
    .rects.filter((r) => r.h > 15)
    .sort((a, b) => a.x - b.x);
const keysOf = (chart: Chart) => {
  const { rects, labels } = sceneOf(chart);
  const keys = rects.filter((r) => r.h <= 15).sort((a, b) => b.y - a.y);
  const right = Math.min(...keys.map((r) => r.x));
  const names = labels.filter((l) => l.x > right).sort((a, b) => b.y - a.y);
  return names.map(({ text }, i) => [text, keys[i]!.fillHex]);
};

const point = (idx: number, inside: string): string =>
  `<c:dPt><c:idx val="${idx}"/>${inside}</c:dPt>`;
const SHADOW =
  '<c:spPr><a:solidFill><a:srgbClr val="70AD47"/></a:solidFill><a:effectLst><a:outerShdw blurRad="0" dist="38100" dir="2700000">' +
  '<a:srgbClr val="000000"/></a:outerShdw></a:effectLst></c:spPr>';

describe('the points of a chart whose categories run backwards', () => {
  const invert = (val: 0 | 1): string => `<c:invertIfNegative val="${val}"/>`;

  it('keep the colour of their turn, on the page and in the legend', () => {
    const [ahead, back] = ['minMax', 'maxMin'].map((way) => chartOf(invert(0), 1, way));
    const hexes = (chart: Chart) => barsOf(chart).map((r) => r.fillHex);
    expect(hexes(ahead!)).toEqual(['4472C4', 'ED7D31', 'A5A5A5']);
    expect(hexes(back!)).toEqual(['A5A5A5', 'ED7D31', '4472C4']);
    expect(keysOf(back!)).toEqual(keysOf(ahead!));
    expect(keysOf(back!)[0]).toEqual(['Oak', '4472C4']);
  });

  it('keep their shadow, and whether they turn white below zero', () => {
    const own = invert(0) + point(1, invert(1)) + point(2, invert(0) + SHADOW);
    const bars = barsOf(chartOf(own, 0, 'maxMin'));
    expect(bars.map((r) => r.fillHex)).toEqual(['70AD47', 'FFFFFF', '4472C4']);
    expect(bars.map((r) => r.shadow !== undefined)).toEqual([true, false, false]);
  });
});
