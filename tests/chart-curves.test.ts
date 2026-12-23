// §21.2.2.194 `c:smooth` — a line in a curve through its points, as Excel for Mac
// prints our probe ch7a and as LibreOffice prints our smooth-look.xlsx.

import { strToU8 } from 'fflate';
import { describe, expect, it } from 'vitest';

import { chartFaults } from './fixtures/chart-schema';
import type { Chart } from '@/core/document-model';
import { excelCurve, naturalSpline } from '@/core/drawingml/chart-curves';
import { buildChartScene } from '@/core/drawingml/chart-geometry';
import { polylineOutline } from '@/core/drawingml/chart-outlines';
import { parseChart } from '@/core/drawingml/chart-parser';
import { sceneAtScale } from '@/core/drawingml/chart-scale';
import { chartSpaceXml } from '@/core/drawingml/chart-serializer';
import { defaultColorResolver } from '@/core/drawingml/colors';

type Point = readonly [number, number];

describe('the curve through the points of a line', () => {
  it("is Excel's, to a hundredth of a point", () => {
    // The third page's first line, in EMU: its last arm but one is too long for its stretch.
    const at: ReadonlyArray<Point> = [
      [0, 1400884],
      [340605, 933961],
      [681174, 1167423],
      [1021792, 233477],
      [1362410, 15],
    ];
    const printed = [
      [113543, 1245260, 227050, 972855],
      [454112, 895018, 567668, 1284154],
      [794730, 1050692, 908286, 428045],
      [1125872, 55131, 1258329, 71353],
    ];
    const pt = ([x, y]: Point): Point => [x / 12700, y / 12700];
    const arms = excelCurve(at.map(pt)).map((pair) => pair.flat());
    arms.forEach((arm, i) =>
      arm.forEach((v, k) => expect(v).toBeCloseTo(printed[i]![k]! / 12700, 2)),
    );
  });

  it('is straight between two points, and does not run away where two are one', () => {
    expect(excelCurve([[0, 0], [30, 60]])).toEqual([[[10, 20], [20, 40]]]); // prettier-ignore
    expect(excelCurve([[5, 5], [5, 5], [5, 5]]).flat(2)).toEqual(new Array(8).fill(5)); // prettier-ignore
  });

  it("is LibreOffice's natural spline, a step from each point to the next", () => {
    const at: ReadonlyArray<Point> = [[0, 0], [1, 6], [5, 0], [6, 6]]; // prettier-ignore
    const arms = naturalSpline(at);
    expect(arms).toHaveLength(3);
    // It bends nowhere at either end, and as much on both sides of each point between.
    const bend = (a: Point, b: Point, c: Point) => [0, 1].map((k) => a[k]! - 2 * b[k]! + c[k]!);
    const close = (a: ReadonlyArray<number>, b: ReadonlyArray<number>) =>
      a.forEach((v, i) => expect(v).toBeCloseTo(b[i]!, 9));
    close(bend(at[0]!, ...arms[0]!), [0, 0]);
    close(bend(...arms[2]!, at[3]!), [0, 0]);
    for (const i of [1, 2]) {
      close(bend(...arms[i - 1]!, at[i]!), bend(at[i]!, ...arms[i]!));
      const [before, after] = [arms[i - 1]![1], arms[i]![0]];
      close([before[0] + after[0], before[1] + after[1]], [2 * at[i]![0], 2 * at[i]![1]]);
    }
  });
});

const NS =
  'xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" ' +
  'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"';
const numbers = (tag: string, values: ReadonlyArray<number>): string =>
  `<c:${tag}><c:numLit><c:ptCount val="${values.length}"/>${values
    .map((v, i) => `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`)
    .join('')}</c:numLit></c:${tag}>`;
const smooth = (val: 0 | 1): string => `<c:smooth val="${val}"/>`;
const xmlOf = (ends: ReadonlyArray<string>, kind = 'line', own = ''): string => {
  const xy = kind === 'scatter';
  const sers = ends.map(
    (end, i) =>
      `<c:ser><c:idx val="${i}"/><c:order val="${i}"/>${own}` +
      (xy ? numbers('xVal', [1, 2, 6, 7]) : '') +
      `${numbers(xy ? 'yVal' : 'val', [3, 5 + i, 4, 8])}${end}</c:ser>`,
  );
  const [first, second] = [
    xy ? 'val' : 'cat',
    `<c:valAx><c:axId val="2"/><c:delete val="0"/><c:axPos val="l"/><c:crossAx val="1"/></c:valAx>`,
  ];
  return (
    `<c:chartSpace ${NS}><c:chart><c:plotArea><c:${kind}Chart>` +
    (xy ? '<c:scatterStyle val="lineMarker"/>' : '<c:grouping val="standard"/>') +
    `<c:varyColors val="0"/>${sers.join('')}<c:axId val="1"/><c:axId val="2"/></c:${kind}Chart>` +
    `<c:${first}Ax><c:axId val="1"/><c:axPos val="b"/><c:crossAx val="2"/></c:${first}Ax>${second}` +
    '</c:plotArea></c:chart></c:chartSpace>'
  );
};
const read = (xml: string, office2007 = false): Chart =>
  parseChart(strToU8(xml), defaultColorResolver, undefined, undefined, { office2007 })!;
const sceneOf = (chart: Chart, byLibreOffice = false) =>
  buildChartScene(chart, 400, 300, (text, sizePt) => text.length * sizePt * 0.5, {
    byLibreOffice,
  })!;
const COLOURS = new Set(['4472C4', 'ED7D31', '00B050']);
/** The lines of a chart's series, and not its axes. */
const linesOf = (chart: Chart, byLibreOffice = false) =>
  sceneOf(chart, byLibreOffice).polylines.filter((l) => COLOURS.has(l.strokeHex));

describe('a line of a chart', () => {
  it.each(['line', 'scatter'])('of a %s chart is smoothed where it says so', (kind) => {
    const [bent, straight] = linesOf(read(xmlOf([smooth(1), smooth(0)], kind)));
    expect(bent!.curves).toEqual(excelCurve(bent!.points));
    expect(straight!.curves).toBeUndefined();
  });

  it('is smoothed where it does not say, but in a chart of Office 2007', () => {
    expect(linesOf(read(xmlOf([''])))[0]!.curves).toHaveLength(3);
    expect(linesOf(read(xmlOf(['']), true))[0]!.curves).toBeUndefined();
    expect(linesOf(read(xmlOf([smooth(1)]), true))[0]!.curves).toHaveLength(3);
  });

  it('is smoothed for LibreOffice with any other of its kind, by its own spline', () => {
    for (const ends of [
      [smooth(1), smooth(0)],
      [smooth(0), smooth(1)],
    ]) {
      // prettier-ignore
      for (const line of linesOf(read(xmlOf(ends, 'scatter')), true)) {
        expect(line.curves).toEqual(naturalSpline(line.points));
      }
    }
    expect(linesOf(read(xmlOf([smooth(0)])), true)[0]!.curves).toBeUndefined();
  });

  it('bends the same where a point has a rule of its own', () => {
    const own =
      '<c:dPt><c:idx val="2"/><c:spPr><a:ln><a:solidFill><a:srgbClr val="00B050"/></a:solidFill></a:ln></c:spPr></c:dPt>';
    const [whole] = linesOf(read(xmlOf([smooth(1)])));
    const parts = linesOf(read(xmlOf([smooth(1)], 'line', own)));
    expect(parts.map((l) => l.points.length)).toEqual([2, 2, 2]);
    expect(parts.flatMap((l) => l.curves)).toEqual(whole!.curves);
  });

  it('is drawn along its curve at any scale', () => {
    const scene = sceneOf(read(xmlOf([smooth(1)])));
    const segmentsOf = (k: number) => {
      const bent = sceneAtScale(scene, k).polylines.find((l) => l.curves)!;
      return polylineOutline(bent).segments;
    };
    expect(segmentsOf(1).map((s) => s.op)).toEqual(['move', 'cubic', 'cubic', 'cubic']);
    const all = (k: number) =>
      segmentsOf(k).flatMap((s) => Object.values(s).filter((v) => typeof v === 'number'));
    all(0.5).forEach((v, i) => expect(v).toBeCloseTo(all(1)[i]! / 2, 9));
  });

  it('is written back as it was read', () => {
    const chart = read(xmlOf([smooth(1), smooth(0)], 'scatter'));
    const xml = chartSpaceXml(chart);
    expect(chartFaults(xml)).toEqual([]);
    expect(read(xml).series.map((s) => s.smooth)).toEqual([true, undefined]);
  });
});
