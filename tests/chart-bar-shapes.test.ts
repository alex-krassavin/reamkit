// §21.2.2.177 `c:shape` — the bars of a 3-D chart that are cylinders, cones and pyramids.
// The measures are of Excel for Mac 16.118's print of our probe ch7b, charts of 250 by 220 pt.

import { describe, expect, it } from 'vitest';

import type { Chart, ChartBarShape } from '@/core/document-model';
import type { ChartPolygon } from '@/core/drawingml/chart-geometry';
import { facesOf, widthAt } from '@/core/drawingml/chart-bar-shapes';
import { buildChartScene } from '@/core/drawingml/chart-geometry';
import { parseChart } from '@/core/drawingml/chart-parser';
import { chartSpaceXml } from '@/core/drawingml/chart-serializer';
import { defaultColorResolver } from '@/core/drawingml/colors';

const NS =
  'xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" ' +
  'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"';

interface Own {
  readonly dir?: 'col' | 'bar';
  readonly grouping?: string;
  readonly series?: string;
  readonly spPr?: string;
  readonly view?: string;
}
const BLUE = '<c:spPr><a:solidFill><a:srgbClr val="5C9BD5"/></a:solidFill></c:spPr>';
const spaceOf = (
  shape: string,
  values: ReadonlyArray<ReadonlyArray<number>>,
  own: Own = {},
): string => {
  const sers = values
    .map(
      (list, i) =>
        `<c:ser><c:idx val="${i}"/><c:order val="${i}"/>${own.spPr ?? BLUE}<c:invertIfNegative val="0"/><c:val><c:numLit><c:ptCount val="${list.length}"/>` +
        `${list.map((v, k) => `<c:pt idx="${k}"><c:v>${v}</c:v></c:pt>`).join('')}</c:numLit></c:val>${i === 0 ? (own.series ?? '') : ''}</c:ser>`,
    )
    .join('');
  return (
    `<c:chartSpace ${NS}><c:chart><c:autoTitleDeleted val="1"/>${own.view ?? '<c:view3D><c:rotX val="15"/><c:rotY val="20"/><c:rAngAx val="1"/></c:view3D>'}<c:plotArea>` +
    `<c:bar3DChart><c:barDir val="${own.dir ?? 'col'}"/><c:grouping val="${own.grouping ?? 'clustered'}"/>${sers}<c:gapWidth val="150"/>${shape}` +
    '<c:axId val="1"/><c:axId val="2"/><c:axId val="0"/></c:bar3DChart></c:plotArea></c:chart></c:chartSpace>'
  );
};
const read = (xml: string): Chart =>
  parseChart(new TextEncoder().encode(xml), defaultColorResolver, undefined, {}, {})!;
const shaped = (
  shape: ChartBarShape,
  values: ReadonlyArray<ReadonlyArray<number>>,
  own?: Own,
): Chart => read(spaceOf(`<c:shape val="${shape}"/>`, values, own));
const measure = (text: string, sizePt: number): number => text.length * sizePt * 0.5;
const sceneOf = (chart: Chart, byLibreOffice = false) =>
  buildChartScene(chart, 250, 220, measure, { byLibreOffice })!;
const pieces = (chart: Chart, byLibreOffice?: boolean): ReadonlyArray<ChartPolygon> =>
  sceneOf(chart, byLibreOffice).polygons!;
const extent = (points: ChartPolygon['points']) => {
  const [xs, ys] = [points.map(([x]) => x), points.map(([, y]) => y)];
  return {
    left: Math.min(...xs),
    right: Math.max(...xs),
    foot: Math.min(...ys),
    top: Math.max(...ys),
  };
};
/** How wide a piece is at a height. */
const widthOf = ({ points }: ChartPolygon, y: number): number => {
  const xs = points.flatMap((a, i) => {
    const b = points[(i + 1) % points.length]!;
    if (a[1] > y === b[1] > y) return [];
    return [a[0] + ((b[0] - a[0]) * (y - a[1])) / (b[1] - a[1])];
  });
  return Math.max(...xs) - Math.min(...xs);
};

describe('the shape of a 3-D bar', () => {
  it('is read of the group and of a series, and written back', () => {
    const chart = shaped('cone', [[1], [2]], { series: '<c:shape val="box"/>' });
    expect(chart.bar3D!.shape).toBe('cone');
    expect(chart.series.map((s) => s.barShape)).toEqual(['box', undefined]);
    expect(chart.undrawn).toBeUndefined();
    const xml = chartSpaceXml(chart);
    expect(xml).toMatch(/<\/c:val><c:shape val="box"\/><\/c:ser>/);
    expect(xml).toMatch(/<c:gapDepth val="150"\/><c:shape val="cone"\/><c:axId/);
    expect(read(xml)).toMatchObject({ bar3D: { shape: 'cone' } });
    for (const plain of ['', '<c:shape val="box"/>', '<c:shape val="egg"/>']) {
      expect(read(spaceOf(plain, [[1]])).bar3D).not.toHaveProperty('shape');
    }
  });

  it('is a box still where it says so, or nothing', () => {
    const scene = sceneOf(read(spaceOf('', [[3, 5]])));
    expect(scene.rects).toHaveLength(2);
    expect(scene.polygons).toHaveLength(4);
  });

  it('is as wide as its base is seen, and darker to its sides', () => {
    const boxes = sceneOf(read(spaceOf('', [[9, 9, 9, 9, 9], [1]])));
    const box = boxes.rects[0]!;
    const side = boxes.polygons!.map(({ points }) => extent(points)).find((e) => e.foot < 60)!;
    const depth = side.right - side.left;
    const [body, ...strips] = pieces(shaped('cylinder', [[9, 9, 9, 9, 9], [1]]));
    const seen = extent(body!.points);
    // Excel's is 12.5 pt wide where its box is 11.6 and 4.2 deep.
    expect(seen.right - seen.left).toBeCloseTo(Math.hypot(box.w, depth), 1);
    expect((seen.left + seen.right) / 2).toBeCloseTo(box.x + (box.w + depth) / 2, 1);
    const reds = [body!, ...strips].slice(0, 9).map((p) => parseInt(p.fillHex!.slice(0, 2), 16));
    // Darkest at its edges, brighter than its own colour in the middle (Excel's 62A6E1), its top darker.
    expect(reds[0]! / 0x5c).toBeCloseTo(0.69, 1);
    expect(reds[7]! / 0x5c).toBeCloseTo(1.05, 1);
    expect(reds.slice(0, 8)).toEqual([...reds.slice(0, 8)].sort((a, b) => a - b));
    expect(reds[8]! / 0x5c).toBeCloseTo(0.76, 1);
  });

  it('runs to a point at its value, its stack’s, or the greatest of the chart', () => {
    const [cone] = pieces(shaped('cone', [[3, 9]]));
    const { foot, top } = extent(cone!.points);
    expect(widthOf(cone!, foot + (top - foot) * 0.5)).toBeLessThan(widthOf(cone!, foot + 4) * 0.6);
    expect(widthOf(cone!, top - 0.5)).toBeLessThan(1);
    // Two in a stack are one cone: the second goes on where the first ends.
    const stack = pieces(shaped('pyramid', [[5], [5]], { grouping: 'stacked' }));
    const fronts = stack.filter(
      ({ points }) => points[0]![1] === points[1]![1] && extent(points).top - points[0]![1] > 20,
    );
    const [low, high] = [extent(fronts[0]!.points), extent(fronts[1]!.points)];
    expect(high.foot).toBeCloseTo(low.top, 6);
    const base = low.right - low.left;
    expect(high.right - high.left).toBeCloseTo(base / 2, 6);
    expect(widthOf(fronts[1]!, high.top - 1e-6)).toBeCloseTo(0, 3);
    // …ToMax: cut off a third of the way to the greatest.
    const [cut] = pieces(shaped('coneToMax', [[3, 9]]));
    const cutTop = extent(cut!.points);
    expect(widthOf(cut!, cutTop.top - 2.5) / (cutTop.right - cutTop.left)).toBeCloseTo(2 / 3, 1);
    expect(widthAt('pyramidToMax', 3, 3, 9)).toBeCloseTo(2 / 3, 6);
    expect(widthAt('pyramid', 3, 3, 9)).toBe(0);
    expect(widthAt('cylinder', 3, 3, 9)).toBe(1);
  });

  it('hangs from the axis below zero, its base up', () => {
    const [cone] = pieces(shaped('cone', [[-4, 4]]));
    const { foot, top } = extent(cone!.points);
    expect(widthOf(cone!, foot + 0.5)).toBeLessThan(1);
    expect(widthOf(cone!, top - 3)).toBeGreaterThan(20);
  });

  it('lies where the bars do, lit from above', () => {
    const lying = pieces(shaped('cylinder', [[9]], { dir: 'bar' }));
    const [body] = lying;
    const e = extent(body!.points);
    expect(e.right - e.left).toBeGreaterThan(150);
    const brightest = extent(lying[7]!.points);
    expect((brightest.foot + brightest.top) / 2).toBeGreaterThan((e.foot + e.top) / 2);
    // Its end, as dark as a box's right side.
    expect(parseInt(lying[8]!.fillHex!.slice(0, 2), 16) / 0x5c).toBeCloseTo(0.635, 1);
  });

  it('shows the sides of a pyramid that are turned to the viewer', () => {
    const front = { x: 0, y: 0, w: 10, h: 40 };
    const seen = (dx: number, dy: number, ends: readonly [number, number] = [1, 0], h = 40) =>
      facesOf({
        front: { ...front, h },
        lying: false,
        back: { dx, dy },
        deepPt: 10,
        round: false,
        ends,
      }).map((f) => f.share!);
    // Its right and its front, which leans back and catches more light (5FA2DE of 5C9BD5).
    expect(seen(3, 2)).toEqual([0.635, expect.closeTo(1.056, 3)]);
    expect(seen(-3, 2)).toEqual([0.4, expect.closeTo(1.056, 3)]);
    // One cut off shows its top, and one so low that it is seen over, all four sides.
    expect(seen(3, 2, [1, 0.5])).toEqual([0.635, expect.closeTo(1.028, 3), 0.76]);
    expect(seen(3, 9, [1, 0], 2)).toHaveLength(4);
  });

  it('is ruled round, where its series is', () => {
    const ruled =
      '<c:spPr><a:solidFill><a:srgbClr val="5C9BD5"/></a:solidFill><a:ln w="12700"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:ln></c:spPr>';
    const drawn = pieces(shaped('cylinder', [[9]], { spPr: ruled }));
    const rules = drawn.filter((p) => p.strokeHex);
    expect(rules).toHaveLength(2);
    expect(rules.at(-1)).not.toHaveProperty('fillHex');
    expect(pieces(shaped('cylinder', [[9]])).every((p) => p.fillHex)).toBe(true);
  });

  it('is a series’ own among others', () => {
    const chart = shaped('cylinder', [[9], [9]], { series: '<c:shape val="box"/>' });
    const scene = sceneOf(chart);
    expect(scene.rects).toHaveLength(0);
    // Three sides of a box, eight shades and a top of a cylinder.
    expect(scene.polygons).toHaveLength(3 + 9);
  });

  it('is never cut off under LibreOffice’s profile', () => {
    const cut = shaped('coneToMax', [[3, 9]]);
    expect(pieces(cut, true)).toEqual(pieces(shaped('cone', [[3, 9]]), true));
    expect(pieces(cut)).not.toEqual(pieces(cut, true));
  });
});
