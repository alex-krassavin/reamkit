// §21.2.2.86 `c:invertIfNegative` — the fill of a bar turned round where the bar
// lies below zero, and `c14:invertSolidFillFmt`, the colour it turns to.

import { strToU8 } from 'fflate';
import { describe, expect, it } from 'vitest';

import { chartFaults } from './fixtures/chart-schema';
import type { Chart } from '@/core/document-model';
import type { ChartScene } from '@/core/drawingml/chart-geometry';
import { buildChartScene } from '@/core/drawingml/chart-geometry';
import { parseChart } from '@/core/drawingml/chart-parser';
import { chartSpaceXml } from '@/core/drawingml/chart-serializer';
import { defaultColorResolver } from '@/core/drawingml/colors';

const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const C = 'http://schemas.openxmlformats.org/drawingml/2006/chart';
const C14 = 'http://schemas.microsoft.com/office/drawing/2007/8/2/chart';

const solid = (hex: string): string => `<a:solidFill><a:srgbClr val="${hex}"/></a:solidFill>`;
const spPr = (inside: string): string => `<c:spPr>${inside}</c:spPr>`;
const GREEN = spPr(solid('70AD47'));
const stop = (at: number, hex: string): string =>
  `<a:gs pos="${at}"><a:srgbClr val="${hex}"/></a:gs>`;
const SHADED = spPr(
  `<a:gradFill><a:gsLst>${stop(0, 'FF0000')}${stop(30000, '00FF00')}${stop(100000, '0000FF')}</a:gsLst><a:lin ang="5400000" scaled="0"/></a:gradFill>`,
);
const invert = (val?: 0 | 1): string =>
  `<c:invertIfNegative${val === undefined ? '' : ` val="${val}"`}/>`;
const dPt = (idx: number, inside: string): string =>
  `<c:dPt><c:idx val="${idx}"/>${inside}</c:dPt>`;
const ext = (hex: string): string =>
  `<c:extLst><c:ext uri="{6F2FDCE9-48DA-4B69-8628-5D25D57E5C99}" xmlns:c14="${C14}"><c14:invertSolidFillFmt>` +
  `<c14:spPr>${solid(hex)}</c14:spPr></c14:invertSolidFillFmt></c:ext></c:extLst>`;

const VALUES = [3, -5, 4, -2];
const xmlOf = (own: string, { after = '', deep = false, stacked = false } = {}): string => {
  const points = VALUES.map((v, i) => `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`).join('');
  const kind = deep ? 'bar3DChart' : 'barChart';
  return (
    `<c:chartSpace xmlns:c="${C}" xmlns:a="${A}"><c:chart>${deep ? '<c:view3D><c:rotX val="15"/><c:rotY val="20"/></c:view3D>' : ''}<c:plotArea><c:${kind}><c:barDir val="col"/>` +
    `<c:grouping val="${stacked ? 'stacked' : 'clustered'}"/><c:varyColors val="0"/><c:ser><c:idx val="0"/><c:order val="0"/>${own}` +
    `<c:val><c:numLit><c:ptCount val="4"/>${points}</c:numLit></c:val>${after}</c:ser>` +
    `<c:axId val="1"/><c:axId val="2"/></c:${kind}>` +
    '<c:catAx><c:axId val="1"/><c:delete val="0"/><c:axPos val="b"/><c:crossAx val="2"/></c:catAx>' +
    '<c:valAx><c:axId val="2"/><c:delete val="0"/><c:axPos val="l"/><c:crossAx val="1"/></c:valAx>' +
    '</c:plotArea><c:legend><c:legendPos val="r"/><c:overlay val="0"/></c:legend></c:chart></c:chartSpace>'
  );
};
const parse = (xml: string, office2007 = false): Chart =>
  parseChart(strToU8(xml), defaultColorResolver, undefined, undefined, { office2007 })!;
const drawn = (chart: Chart, byLibreOffice = false): ChartScene =>
  buildChartScene(chart, 400, 300, (text, sizePt) => text.length * sizePt * 0.5, {
    byLibreOffice,
  })!;
/** The colours of the four bars; the key of the legend comes before or after them. */
const barsOf = (chart: Chart) => drawn(chart).rects.filter((r) => r.h > 15);
const colorsOf = (own: string, more = {}) => barsOf(parse(xmlOf(own, more))).map((r) => r.fillHex);

describe('the bars below zero of a series that inverts them', () => {
  const WHITE = ['70AD47', 'FFFFFF', '70AD47', 'FFFFFF'];

  it('are white, side by side and stacked, and the key in the legend is not', () => {
    expect(colorsOf(GREEN + invert(1))).toEqual(WHITE);
    expect(colorsOf(GREEN + invert())).toEqual(WHITE);
    expect(colorsOf(GREEN + invert(1), { stacked: true })).toEqual(WHITE);
    const key = drawn(parse(xmlOf(GREEN + invert(1)))).rects.filter((r) => r.h <= 15);
    expect(key.map((r) => r.fillHex)).toEqual(['70AD47']);
  });

  it('are as the others where it does not', () => {
    expect(colorsOf(GREEN + invert(0))).toEqual(new Array(4).fill('70AD47'));
  });

  it('are white where it does not say, but in a chart of Office 2007', () => {
    expect(colorsOf(GREEN)).toEqual(WHITE);
    const { series } = parse(xmlOf(GREEN), true);
    expect(series[0]!.invertsNegative).toBeUndefined();
  });

  it('are as the others whatever it says where LibreOffice draws them', () => {
    for (const own of [GREEN, GREEN + invert(1), GREEN + invert(0) + dPt(1, invert(1))]) {
      const { rects } = drawn(parse(xmlOf(own)), true);
      expect(new Set(rects.map((r) => r.fillHex))).toEqual(new Set(['70AD47']));
    }
  });

  it('are those below where the axis is said to be crossed, in a stack too', () => {
    // Excel’s prints of our probes ch21, crossed at 5, at its least value and at its greatest,
    // and ch23: a stack crossed at 5, whose pieces under 5 are white wherever they stand.
    const chart = parse(xmlOf(GREEN + invert(1)));
    const at = (catAxisCrosses: Chart['catAxisCrosses'], more: Partial<Chart> = {}) =>
      drawn({ ...chart, ...(catAxisCrosses !== undefined ? { catAxisCrosses } : {}), ...more })
        .rects.filter((r) => r.w > 20)
        .map((r) => r.fillHex);
    expect(at('min')).toEqual(new Array(4).fill('70AD47'));
    expect(at('max')).toEqual(new Array(4).fill('FFFFFF'));
    expect(at(3.5)).toEqual(['FFFFFF', 'FFFFFF', '70AD47', 'FFFFFF']);
    expect(at(-3)).toEqual(['70AD47', 'FFFFFF', '70AD47', '70AD47']);
    expect(at(3.5, { grouping: 'stacked' })).toEqual(['FFFFFF', 'FFFFFF', '70AD47', 'FFFFFF']);
    // As a share of a whole: not measured, zero as before.
    expect(at(3.5, { grouping: 'percentStacked' })).toEqual(WHITE);
    // An axis that begins over zero turns none, and has none for a value under it.
    const over = { series: [{ ...chart.series[0]!, values: [3, 5, 1, 2] }], valAxisMin: 2 };
    expect(at(undefined, over)).toEqual(new Array(3).fill('70AD47'));
  });

  it('have a black rule of 0.75 pt where the series says nothing of one', () => {
    const rules = (own: string, more = {}) =>
      barsOf(parse(xmlOf(own, more))).map((r) => [r.strokeHex, r.strokeWidthPt]);
    const BLACK = ['000000', 0.75];
    const NONE = [undefined, undefined];
    expect(rules(GREEN + invert(1))).toEqual([NONE, BLACK, NONE, BLACK]);
    const bare = spPr(`${solid('70AD47')}<a:ln><a:noFill/></a:ln>`) + invert(1);
    expect(rules(bare)).toEqual(new Array(4).fill(NONE));
    // Not those of a colour stated for them, nor a gradient turned round.
    expect(rules(GREEN + invert(1), { after: ext('C00000') })).toEqual(new Array(4).fill(NONE));
    expect(rules(SHADED + invert(1))).toEqual(new Array(4).fill(NONE));
  });

  it('keep their outline', () => {
    const own = spPr(`${solid('70AD47')}<a:ln w="12700">${solid('FF0000')}</a:ln>`) + invert(1);
    expect(barsOf(parse(xmlOf(own))).map((r) => r.strokeHex)).toEqual(new Array(4).fill('FF0000'));
  });

  it('are in the colour Office 2010 and after state for them', () => {
    const own = GREEN + invert(1);
    expect(colorsOf(own, { after: ext('C00000') })).toEqual([
      '70AD47',
      'C00000',
      '70AD47',
      'C00000',
    ]);
    // Which is kept where the series is not to be inverted, and says nothing then.
    expect(colorsOf(GREEN + invert(0), { after: ext('C00000') })).toEqual(
      new Array(4).fill('70AD47'),
    );
  });

  it('may be single points, and all but single points', () => {
    expect(colorsOf(GREEN + invert(0) + dPt(3, invert(1)))).toEqual([
      '70AD47',
      '70AD47',
      '70AD47',
      'FFFFFF',
    ]);
    const kept = dPt(1, invert(0) + spPr(solid('112233')));
    expect(colorsOf(GREEN + invert(1) + kept)).toEqual(['70AD47', '112233', '70AD47', 'FFFFFF']);
  });

  it('have a gradient run the other way', () => {
    const [up, down] = barsOf(parse(xmlOf(SHADED + invert(1)))).map((r) => r.fill?.gradient?.stops);
    expect(up!.map((s) => [s.offset, s.colorHex])).toEqual([
      [0, 'FF0000'],
      [0.3, '00FF00'],
      [1, '0000FF'],
    ]);
    expect(down!.map((s) => [s.offset, s.colorHex])).toEqual([
      [0, '0000FF'],
      [0.7, '00FF00'],
      [1, 'FF0000'],
    ]);
  });

  it('are white boxes in three dimensions, their sides in the shade', () => {
    const greys = (own: string) =>
      (drawn(parse(xmlOf(own, { deep: true }))).polygons ?? []).filter((p) =>
        /^(..)\1\1$/.test(p.fillHex ?? ''),
      );
    expect(colorsOf(GREEN + invert(1), { deep: true })).toEqual(WHITE);
    // The top and the side of each of the two.
    expect(greys(GREEN + invert(1))).toHaveLength(4);
    expect(greys(GREEN + invert(0))).toHaveLength(0);
  });

  it('are written back as they were read', () => {
    const own = GREEN + invert(1) + dPt(1, invert(0));
    const chart = parse(xmlOf(own, { after: ext('C00000') }));
    const xml = chartSpaceXml(chart);
    expect(chartFaults(xml)).toEqual([]);
    const [ser] = parse(xml).series;
    expect(ser).toMatchObject({
      invertsNegative: true,
      negativeHex: 'C00000',
      pointInverts: [{ idx: 1, inverts: false }],
    });
    expect(barsOf(parse(xml)).map((r) => r.fillHex)).toEqual(barsOf(chart).map((r) => r.fillHex));
  });
});
