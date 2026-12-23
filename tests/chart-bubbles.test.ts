// §21.2.2.20 `c:bubbleChart` and [MS-XLS] §2.4.243 Scatter's fBubbles — a scatter
// whose points are discs, as large as the numbers of a third column.

import { describe, expect, it } from 'vitest';

import { rec } from './fixtures/build-xls';
import { chartFaults } from './fixtures/chart-schema';
import type { Chart } from '@/core/document-model';
import { buildChartScene } from '@/core/drawingml/chart-geometry';
import { parseChart } from '@/core/drawingml/chart-parser';
import { chartSpaceXml } from '@/core/drawingml/chart-serializer';
import { defaultColorResolver } from '@/core/drawingml/colors';
import { parseBiffChart } from '@/excel/xls/biff-chart';

const NS =
  'xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" ' +
  'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"';
const numbers = (values: ReadonlyArray<number>): string =>
  `<c:numLit><c:ptCount val="${values.length}"/>` +
  values.map((v, i) => `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`).join('') +
  '</c:numLit>';
interface Series {
  readonly x?: ReadonlyArray<number>;
  readonly y?: ReadonlyArray<number>;
  readonly sizes?: ReadonlyArray<number>;
  readonly own?: string;
}
const seriesXml = ({ x = [1, 2, 3], y = [10, 20, 30], sizes, own = '' }: Series, i: number) =>
  `<c:ser><c:idx val="${i}"/><c:order val="${i}"/><c:tx><c:v>S${i + 1}</c:v></c:tx>${own}` +
  `<c:xVal>${numbers(x)}</c:xVal><c:yVal>${numbers(y)}</c:yVal>` +
  (sizes ? `<c:bubbleSize>${numbers(sizes)}</c:bubbleSize>` : '') +
  '</c:ser>';
const axis = (id: number, cross: number, pos: string, fixed = ''): string =>
  `<c:valAx><c:axId val="${id}"/><c:scaling>${fixed}</c:scaling><c:delete val="0"/><c:axPos val="${pos}"/><c:crossAx val="${cross}"/></c:valAx>`;
const read = (series: ReadonlyArray<Series>, { group = '', legend = '', fixed = '' } = {}): Chart =>
  parseChart(
    new TextEncoder().encode(
      `<c:chartSpace ${NS}><c:chart><c:plotArea><c:bubbleChart><c:varyColors val="0"/>${series.map(seriesXml).join('')}${group}` +
        `<c:axId val="1"/><c:axId val="2"/></c:bubbleChart>${axis(1, 2, 'b')}${axis(2, 1, 'l', fixed)}` +
        `</c:plotArea>${legend}</c:chart></c:chartSpace>`,
    ),
    defaultColorResolver,
  )!;
const drawn = (chart: Chart) =>
  buildChartScene(chart, 400, 300, (text, sizePt) => text.length * sizePt * 0.5)!;
const radii = (chart: Chart): Array<number> => drawn(chart).wedges.map((w) => w.r);
/** Each radius against the first one's. */
const shares = (chart: Chart): Array<number> => {
  const all = radii(chart);
  return all.map((r) => Math.round((r / all[0]!) * 1000) / 1000);
};
const sizes = [16, 4, 1];

describe('the size of a bubble', () => {
  it('is its number as an area, or as a width where the chart says so', () => {
    expect(shares(read([{ sizes }]))).toEqual([1, 0.5, 0.25]);
    const byWidth = read([{ sizes }], { group: '<c:sizeRepresents val="w"/>' });
    expect(shares(byWidth)).toEqual([1, 0.25, 0.063]);
    expect(radii(byWidth)[0]).toBeCloseTo(radii(read([{ sizes }]))[0]!, 9);
  });

  it('is counted against the largest of all the series', () => {
    const chart = read([{ sizes }, { sizes: [64, 16, 0] }]);
    expect(shares(chart)).toEqual([1, 0.5, 0.25, 2, 1]);
  });

  it('follows the scale, a percentage of what it would be', () => {
    const at = (scale: string) =>
      radii(read([{ sizes }], { group: `<c:bubbleScale val="${scale}"/>` }))[0]!;
    expect(at('200') / at('100')).toBeCloseTo(2, 9);
    expect(at('50%') / at('100')).toBeCloseTo(0.5, 9);
    expect(radii(read([{ sizes }], { group: '<c:bubbleScale val="0"/>' }))).toEqual([]);
  });

  it('is the same for every point of a series that names none', () => {
    expect(shares(read([{}]))).toEqual([1, 1, 1]);
  });

  it('is none where the number is 0 or missing: no bubble is drawn', () => {
    expect(shares(read([{ sizes: [16, 0] }]))).toEqual([1]);
  });
});

describe('a bubble of a negative size', () => {
  const NEGATIVE = [16, -4, 1];

  it('is drawn only where the chart asks for it', () => {
    expect(shares(read([{ sizes: NEGATIVE }]))).toEqual([1, 0.25]);
    const shown = read([{ sizes: NEGATIVE }], { group: '<c:showNegBubbles val="1"/>' });
    expect(shares(shown)).toEqual([1, 0.5, 0.25]);
  });

  it('is white, whether its series says that such points are inverted or not', () => {
    const own = '<c:spPr><a:solidFill><a:srgbClr val="112233"/></a:solidFill></c:spPr>';
    for (const said of ['', '<c:invertIfNegative val="0"/>', '<c:invertIfNegative val="1"/>']) {
      const chart = read([{ sizes: NEGATIVE, own: own + said }], { group: '<c:showNegBubbles/>' });
      expect(drawn(chart).wedges.map((w) => w.fillHex)).toEqual(['112233', 'FFFFFF', '112233']);
    }
  });
});

describe('the bubbles of a chart', () => {
  it('stand at their points, in the colours of their series and of the points that have one', () => {
    const own =
      '<c:spPr><a:solidFill><a:srgbClr val="112233"/></a:solidFill><a:ln w="25400"><a:solidFill><a:srgbClr val="445566"/></a:solidFill></a:ln></c:spPr>' +
      '<c:dPt><c:idx val="2"/><c:spPr><a:solidFill><a:srgbClr val="778899"/></a:solidFill></c:spPr></c:dPt>';
    const [first, second, third] = drawn(read([{ sizes, own }])).wedges;
    expect([first!.fillHex, second!.fillHex, third!.fillHex]).toEqual([
      '112233',
      '112233',
      '778899',
    ]);
    expect(first).toMatchObject({ strokeHex: '445566', strokeWidthPt: 2 });
    expect(second!.cx - first!.cx).toBeCloseTo(third!.cx - second!.cx, 6);
    expect(second!.cy - first!.cy).toBeCloseTo(third!.cy - second!.cy, 6);
    expect(third!.cy).toBeGreaterThan(first!.cy);
  });

  it('are left out where their points lie off an axis its author fixed', () => {
    const fixed = '<c:max val="25"/><c:min val="0"/>';
    expect(shares(read([{ sizes }], { fixed }))).toEqual([1, 0.5]);
  });

  it('are keyed in the legend by a disc', () => {
    const chart = read([{ sizes }], {
      legend: '<c:legend><c:legendPos val="b"/><c:overlay val="0"/></c:legend>',
    });
    const scene = drawn(chart);
    expect(scene.wedges).toHaveLength(4);
    expect(scene.wedges[3]!.r).toBeLessThan(5);
    expect(scene.labels.some((l) => l.text === 'S1')).toBe(true);
  });

  it('are not joined by a line, nor marked', () => {
    const bare = drawn(read([{ sizes }]));
    const none = drawn(read([{ sizes: [0, 0, 0] }]));
    expect(bare.polylines).toEqual(none.polylines);
    expect(bare.marks).toEqual([]);
  });

  it('are said to be flat where the file has them as balls', () => {
    const undrawn = (own: string, group = '') => read([{ sizes, own }], { group }).undrawn;
    expect(undrawn('')).toBeUndefined();
    expect(undrawn('<c:bubble3D val="0"/>', '<c:bubble3D val="0"/>')).toBeUndefined();
    expect(undrawn('<c:bubble3D val="1"/>')).toEqual(['flatBubbles']);
    expect(undrawn('', '<c:bubble3D val="1"/>')).toEqual(['flatBubbles']);
  });
});

describe('the label of a bubble', () => {
  const labelled = (more: string): Chart =>
    read([{ sizes }], { group: `<c:dLbls>${more}</c:dLbls>` });
  const texts = (chart: Chart): Array<string> =>
    drawn(chart)
      .labels.slice(-3)
      .map((l) => l.text);

  it('shows the size, after what else it shows', () => {
    expect(
      texts(
        labelled(
          '<c:showLegendKey val="0"/><c:showVal val="0"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="0"/><c:showBubbleSize val="1"/>',
        ),
      ),
    ).toEqual(['16', '4', '1']);
    const all =
      '<c:showLegendKey val="0"/><c:showVal val="1"/><c:showCatName val="1"/><c:showSerName val="1"/><c:showPercent val="0"/><c:showBubbleSize val="1"/>';
    expect(texts(labelled(all))[1]).toBe('S1, 2, 20, 4');
  });

  it('stands clear of the bubble, whatever its size', () => {
    const scene = drawn(
      labelled(
        '<c:showLegendKey val="0"/><c:showVal val="1"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="0"/><c:showBubbleSize val="0"/>',
      ),
    );
    const gaps = scene.labels
      .slice(-3)
      .map((l, i) => l.x - scene.wedges[i]!.cx - scene.wedges[i]!.r);
    expect(gaps[0]).toBeGreaterThan(0);
    for (const gap of gaps) expect(gap).toBeCloseTo(gaps[0]!, 6);
  });
});

describe('a bubble chart written again', () => {
  it('is read as it was', () => {
    const own = '<c:invertIfNegative val="1"/>';
    const group =
      '<c:dLbls><c:showLegendKey val="0"/><c:showVal val="0"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="0"/><c:showBubbleSize val="1"/></c:dLbls><c:bubbleScale val="150"/><c:showNegBubbles val="1"/><c:sizeRepresents val="w"/>';
    const chart = read([{ sizes: [16, -4, 1], own }], { group });
    expect(chart.bubbles).toEqual({ scalePercent: 150, showNegative: true, byWidth: true });
    const xml = chartSpaceXml(chart);
    expect(chartFaults(xml)).toEqual([]);
    const again = parseChart(new TextEncoder().encode(xml), defaultColorResolver)!;
    expect(again.bubbles).toEqual(chart.bubbles);
    expect(again.series[0]).toMatchObject({ bubbleSizes: [16, -4, 1], invertsNegative: true });
    expect(radii(again)).toEqual(radii(chart));
    expect(again.dataLabels?.showBubbleSize).toBe(true);
  });
});

describe('a bubble chart written for Excel', () => {
  const sizesIn = (chart: Chart): Array<string> =>
    [...chartSpaceXml(chart).matchAll(/<c:bubbleSize>.*?<\/c:bubbleSize>/g)].map((m) => m[0]);

  it('gives a series that names no sizes one each, all alike', () => {
    const chart = read([{ sizes: [4, 9, 16] }, {}]);
    const [, without] = sizesIn(chart);
    expect(without).toBe(
      '<c:bubbleSize><c:numLit><c:formatCode>General</c:formatCode><c:ptCount val="3"/>' +
        '<c:pt idx="0"><c:v>1</c:v></c:pt><c:pt idx="1"><c:v>1</c:v></c:pt><c:pt idx="2"><c:v>1</c:v></c:pt>' +
        '</c:numLit></c:bubbleSize>',
    );
    expect(chartFaults(chartSpaceXml(chart))).toEqual([]);
  });

  it('keeps a size of nothing, and leaves a blank one out of those it counts', () => {
    const chart = read([{ sizes: [4, 0, 16] }]);
    const [series] = chart.series;
    expect(sizesIn(chart)[0]).toContain('<c:pt idx="1"><c:v>0</c:v></c:pt>');
    const blank = { ...chart, series: [{ ...series!, bubbleSizes: [4, NaN, 16] }] };
    expect(sizesIn(blank)[0]).toContain(
      '<c:ptCount val="3"/><c:pt idx="0"><c:v>4</c:v></c:pt><c:pt idx="2">',
    );
  });

  it('says balls of no chart, the bounds of a scale, and widths only where they are meant', () => {
    const [none, most] = [0, 900].map((n) =>
      chartSpaceXml(read([{ sizes: [4, 9, 16] }], { group: `<c:bubbleScale val="${n}"/>` })),
    );
    expect(none).toContain('<c:bubbleScale val="0"/><c:showNegBubbles val="0"/><c:axId');
    expect(most).toContain('<c:bubbleScale val="300"/>');
    expect(none).not.toMatch(/<\/c:ser>.*<c:bubble3D/);
  });
});

describe('the bubbles of an .xls chart', () => {
  const none = new Uint8Array(0);
  const block = (type: number, data: Uint8Array, body: ReadonlyArray<Uint8Array>) => [
    rec(type, data),
    rec(0x1033, none),
    ...body,
    rec(0x1034, none),
  ];
  const words = (...values: ReadonlyArray<number>): Uint8Array =>
    Uint8Array.from(values.flatMap((v) => [v & 0xff, v >> 8]));
  /** §2.4.29 BRAI of column `c`, rows 1 to 3, for what `id` names. */
  const link = (id: number, c: number): Uint8Array =>
    rec(0x1051, Uint8Array.of(id, 2, 0, 0, 0, 0, 9, 0, 0x25, 0, 0, 2, 0, c, 0, c, 0));
  const chartOf = (
    scatter: ReadonlyArray<number>,
    format: ReadonlyArray<Uint8Array> = [],
  ): Chart => {
    const records = block(0x1002, new Uint8Array(16), [
      ...block(0x1003, new Uint8Array(12), [
        link(1, 1),
        link(2, 0),
        link(3, 2),
        ...block(0x1006, words(0xffff, 0, 0, 0), format),
      ]),
      ...block(0x1041, new Uint8Array(18), [
        ...block(0x1014, new Uint8Array(20), [rec(0x101b, words(...scatter))]),
      ]),
    ]).map((r) => ({ type: r[0]! | (r[1]! << 8), data: r.subarray(4) }));
    const cells = [
      [1, 10, 16],
      [2, 20, -4],
      [3, 30, 1],
    ].flatMap((row, r) =>
      row.map((v, column) => ({ row: r, column, type: 'n' as const, rawValue: String(v) })),
    );
    return parseBiffChart(records, { cells }, [])!;
  };

  it('are sized by the cells its third link names, as its Scatter record says', () => {
    const chart = chartOf([100, 1, 1]);
    expect(chart).toMatchObject({ type: 'scatter', bubbles: {} });
    expect(chart.undrawn).toBeUndefined();
    expect(chart.series[0]).toMatchObject({
      xValues: [1, 2, 3],
      values: [10, 20, 30],
      bubbleSizes: [16, -4, 1],
    });
    expect(shares(chart)).toEqual([1, 0.25]);
    const other = chartOf([50, 2, 3]);
    expect(other.bubbles).toEqual({ scalePercent: 50, byWidth: true, showNegative: true });
    expect(shares(other)).toEqual([1, 0.25, 0.063]);
  });

  it('are filled as areas are, white below zero where the format inverts them', () => {
    const area = rec(
      0x100a,
      Uint8Array.of(0x11, 0x22, 0x33, 0, 255, 255, 255, 0, 1, 0, 2, 0, 10, 0, 9, 0),
    );
    const fills = drawn(chartOf([100, 1, 3], [area])).wedges.map((w) => w.fillHex);
    expect(fills).toEqual(['FF0000', 'FFFFFF', 'FF0000']);
  });

  it('are said to be flat where it has them as balls', () => {
    const solid = rec(0x105d, words(2));
    expect(chartOf([100, 1, 1], [solid]).undrawn).toEqual(['flatBubbles']);
  });

  it('are none where the record says the points are a scatter', () => {
    const chart = chartOf([100, 1, 0]);
    expect(chart.bubbles).toBeUndefined();
    expect(chart.series[0]!.bubbleSizes).toBeUndefined();
  });
});
