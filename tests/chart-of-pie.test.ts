// §21.2.2.126 `c:ofPieChart` and [MS-XLS] §2.4.25 BopPop — a pie some of whose
// points stand in a second pie, or in a bar, beside it. The numbers are Excel for
// Mac's, off its print of our probe ch2.

import { describe, expect, it } from 'vitest';

import { rec } from './fixtures/build-xls';
import { chartFaults } from './fixtures/chart-schema';
import type { Chart } from '@/core/document-model';
import type { ChartScene } from '@/core/drawingml/chart-geometry';
import { buildChartScene } from '@/core/drawingml/chart-geometry';
import { parseChart } from '@/core/drawingml/chart-parser';
import { chartSpaceXml } from '@/core/drawingml/chart-serializer';
import { forEachChartText } from '@/core/drawingml/chart-strings';
import { defaultColorResolver } from '@/core/drawingml/colors';
import { parseBiffChart } from '@/excel/xls/biff-chart';

const NS =
  'xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" ' +
  'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"';
const VALUES = [40, 25, 15, 10, 6, 4];
const COLORS = ['AA0000', 'BB0000', 'CC0000', 'DD0000', 'EE0000', 'FF0000', '00FF00'];
const points = (values: ReadonlyArray<number | string>): string =>
  `<c:ptCount val="${values.length}"/>` +
  values.map((v, i) => `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`).join('');
/** Each point's colour tells which it is, the one after the last too. */
const dPts = (n: number): string =>
  Array.from(
    { length: n + 1 },
    (_, i) =>
      `<c:dPt><c:idx val="${i}"/><c:spPr><a:solidFill><a:srgbClr val="${i === n ? COLORS[6] : COLORS[i]}"/></a:solidFill></c:spPr></c:dPt>`,
  ).join('');
const xmlOf = (group: string, { kind = 'pie', values = VALUES, labels = '', legend = '' } = {}) =>
  `<c:chartSpace ${NS}><c:chart><c:plotArea><c:ofPieChart><c:ofPieType val="${kind}"/><c:ser>` +
  `<c:idx val="0"/><c:order val="0"/>${dPts(values.length)}<c:cat><c:strLit>${points(values.map((_, i) => 'ABCDEFGHI'[i]!))}</c:strLit></c:cat>` +
  `<c:val><c:numLit>${points(values)}</c:numLit></c:val></c:ser>${labels}${group}</c:ofPieChart></c:plotArea>${legend}</c:chart></c:chartSpace>`;
const read = (xml: string): Chart =>
  parseChart(new TextEncoder().encode(xml), defaultColorResolver)!;
const measure = (text: string, sizePt: number): number => text.length * sizePt * 0.5;
const drawn = (chart: Chart, w = 400, h = 300, byLibreOffice = false): ChartScene =>
  buildChartScene(chart, w, h, measure, { byLibreOffice })!;
const sceneOf = (...args: Parameters<typeof xmlOf>): ChartScene => drawn(read(xmlOf(...args)));
const OTHER = COLORS[6]!;

/** The points of each plot, in the order they are drawn, by their colours' numbers. */
const split = (scene: ChartScene): [Array<number>, Array<number>] => {
  const left = Math.min(...scene.wedges.map((w) => w.cx));
  const numbers = (isFirst: boolean): Array<number> =>
    scene.wedges.filter((w) => (w.cx === left) === isFirst).map((w) => COLORS.indexOf(w.fillHex!));
  return [numbers(true), numbers(false)];
};
const splitBy = (type: string, pos?: number, more = ''): Array<number> =>
  split(
    sceneOf(
      `<c:splitType val="${type}"/>${pos === undefined ? '' : `<c:splitPos val="${pos}"/>`}${more}`,
    ),
  )[1];

describe('which points stand in the second plot', () => {
  it('are the last ones, as many as the chart says', () => {
    expect(splitBy('pos', 1)).toEqual([5]);
    expect(splitBy('pos', 3)).toEqual([3, 4, 5]);
  });

  it('are those under a value, or under a share of the whole', () => {
    expect(splitBy('val', 12)).toEqual([3, 4, 5]);
    const doubled = VALUES.map((v) => v * 2);
    const group = '<c:splitType val="percent"/><c:splitPos val="12"/>';
    expect(split(sceneOf(group, { values: doubled }))[1]).toEqual([3, 4, 5]);
  });

  it('are those the chart names', () => {
    const named = '<c:custSplit><c:secondPiePt val="0"/><c:secondPiePt val="2"/></c:custSplit>';
    expect(splitBy('cust', undefined, named)).toEqual([0, 2]);
  });

  it('are the last third where it says nothing', () => {
    expect(split(sceneOf(''))[1]).toEqual([4, 5]);
    expect(splitBy('auto')).toEqual([4, 5]);
    const count = (n: number) =>
      split(sceneOf('', { values: Array.from({ length: n }, () => 1) }))[1].length;
    expect([2, 3, 4].map(count)).toEqual([1, 1, 2]);
  });

  it('are none where they come to nothing: it is a pie then', () => {
    const scene = sceneOf('<c:splitType val="val"/><c:splitPos val="1"/>');
    expect(scene.wedges.map((w) => COLORS.indexOf(w.fillHex!))).toEqual([0, 1, 2, 3, 4, 5]);
    expect(new Set(scene.wedges.map((w) => w.cx)).size).toBe(1);
  });
});

describe('the first pie', () => {
  it('has one slice for all of them, which faces the second plot', () => {
    const scene = sceneOf('');
    expect(split(scene)[0]).toEqual([0, 1, 2, 3, 6]);
    const slice = scene.wedges.find((w) => w.fillHex === OTHER)!;
    expect(slice.sweepRad).toBeCloseTo(-0.1 * 2 * Math.PI, 9);
    expect(Math.sin(slice.startRad + slice.sweepRad / 2)).toBeCloseTo(0, 9);
    expect(Math.cos(slice.startRad + slice.sweepRad / 2)).toBeCloseTo(1, 9);
  });
});

describe('the plots of a chart of 250 by 220 points', () => {
  const setOut = (gap: number, size: number, kind = 'pie', wPt = 250, hPt = 220) => {
    const group = `<c:gapWidth val="${gap}"/><c:secondPieSize val="${size}"/>`;
    const { wedges, rects } = drawn(read(xmlOf(group, { kind })), wPt, hPt);
    const [a, b] = [wedges[0]!, wedges.at(-1)!];
    const next = kind === 'bar' ? [rects[0]!.x, rects[0]!.w] : [b.cx, b.r];
    return [a.cx, a.r, ...next].map((v) => Math.round(v * 10) / 10);
  };

  it.each([
    [100, 75, [61.7, 50.7, 201, 38]],
    [0, 75, [76.1, 65.1, 190.1, 48.9]],
    [500, 75, [37.8, 26.8, 218.9, 20.1]],
    [100, 5, [84.5, 73.5, 235.3, 3.7]],
    [100, 200, [43.6, 32.6, 173.9, 65.1]],
  ])('stand as Excel has them: a gap of %i, a second pie of %i%%', (gap, size, expected) => {
    expect(setOut(gap, size)).toEqual(expected);
  });

  it.each([
    [100, 75, [81.2, 70.2, 186.4, 52.6]],
    [100, 200, [63.1, 49.5, 137.4, 99]],
    [0, 75, [93.9, 82.9, 176.8, 62.2]],
    [500, 75, [54.4, 43.4, 206.4, 32.6]],
  ])('and a bar: a gap of %i, a size of %i%%', (gap, size, expected) => {
    expect(setOut(gap, size, 'bar')).toEqual(expected);
  });

  it('fill a flat chart and a narrow one as far', () => {
    expect(setOut(100, 75, 'pie', 250, 110)).toEqual([70, 44, 191, 33]);
    expect(setOut(100, 75, 'pie', 110, 220)).toEqual([30.6, 19.6, 84.3, 14.7]);
  });

  it('leave the labels that may stand outside them a sixteenth of its width', () => {
    const radius = (position: string, kind = 'pie'): number => {
      const labels = `<c:dLbls>${position}<c:showLegendKey val="0"/><c:showVal val="0"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="1"/><c:showBubbleSize val="0"/></c:dLbls>`;
      return drawn(read(xmlOf('', { kind, labels })), 250, 220).wedges[0]!.r;
    };
    expect(radius('')).toBeCloseTo(43.72, 2);
    expect(radius('', 'bar')).toBeCloseTo(60.54, 2);
    expect(radius('<c:dLblPos val="ctr"/>')).toBeCloseTo(50.67, 2);
  });
});

describe('the second plot', () => {
  const pair = (group: string) => {
    const { wedges } = sceneOf(group);
    const [a, b] = [wedges[0]!, wedges.at(-1)!];
    return { r1: a.r, r2: b.r, gap: b.cx - b.r - (a.cx + a.r) };
  };

  it('is as large as the chart says, three quarters of the first unsaid', () => {
    for (const [group, share] of [
      ['', 0.75],
      ['<c:secondPieSize val="40"/>', 0.4],
      ['<c:secondPieSize val="150%"/>', 1.5],
    ] as const) {
      const { r1, r2 } = pair(group);
      expect(r2 / r1).toBeCloseTo(share, 9);
    }
  });

  it('stands a radius of the first away for a gap of 100, which is its gap unsaid', () => {
    for (const [group, radii] of [
      ['', 1],
      ['<c:gapWidth val="0"/>', 0],
      ['<c:gapWidth val="500"/>', 5],
    ] as const) {
      const { r1, gap } = pair(group);
      expect(gap / r1).toBeCloseTo(radii, 9);
    }
  });

  it('is turned as far as the first is', () => {
    const { wedges } = sceneOf('<c:splitType val="pos"/><c:splitPos val="5"/>');
    expect(wedges.find((w) => w.fillHex === COLORS[1])!.startRad).toBeCloseTo(-0.6 * Math.PI, 9);
  });

  it('is a stacked bar of the same points where the chart says so, the first at its top', () => {
    const { rects, wedges } = sceneOf('', { kind: 'bar' });
    expect(rects.map((r) => COLORS.indexOf(r.fillHex!))).toEqual([4, 5]);
    const [e, f] = [rects[0]!, rects[1]!];
    expect(e.h / f.h).toBeCloseTo(1.5, 9);
    expect(e.y).toBeCloseTo(f.y + f.h, 9);
    expect(e.h + f.h).toBeCloseTo(2 * 0.75 * wedges[0]!.r, 9);
  });

  it('is within the chart with the first, however flat or narrow that is', () => {
    const chart = read(xmlOf('<c:gapWidth val="500"/><c:secondPieSize val="200"/>'));
    for (const [w, h] of [
      [400, 60],
      [60, 400],
    ] as const) {
      for (const wedge of drawn(chart, w, h).wedges) {
        expect(wedge.cx - wedge.r).toBeGreaterThanOrEqual(0);
        expect(wedge.cx + wedge.r).toBeLessThanOrEqual(w);
        expect(wedge.cy + wedge.r).toBeLessThanOrEqual(h);
      }
    }
  });
});

describe('the series lines', () => {
  const lines = (group: string, values = VALUES) => sceneOf(group, { values });

  it('are drawn only where the chart has them, as it rules them', () => {
    expect(lines('').polylines).toEqual([]);
    const ruled =
      '<c:serLines><c:spPr><a:ln w="25400"><a:solidFill><a:srgbClr val="123456"/></a:solidFill></a:ln></c:spPr></c:serLines>';
    const { polylines } = lines(ruled);
    expect(polylines).toHaveLength(2);
    expect(polylines[0]).toMatchObject({ strokeHex: '123456', widthPt: 2 });
    expect(lines(ruled.replace(/<a:solidFill>.*<\/a:solidFill>/, '<a:noFill/>')).polylines).toEqual(
      [],
    );
  });

  const endsIn = (group: string, kind = 'pie') =>
    drawn(read(xmlOf(`${group}<c:gapWidth val="100"/><c:serLines/>`, { kind })), 250, 220)
      // From the top, as the numbers were read.
      .polylines.map((l) => l.points.flatMap(([x, y]) => [x, 220 - y]).map((v) => v.toFixed(2)));

  it("run from the slice's corners to where they touch the second pie", () => {
    expect(endsIn('')).toEqual([
      ['109.85', '94.34', '191.48', '73.21'],
      ['109.85', '125.66', '191.48', '146.79'],
    ]);
  });

  it('or to the corners of the bar', () => {
    expect(endsIn('', 'bar')).toEqual([
      ['147.87', '88.32', '186.38', '57.38'],
      ['147.87', '131.68', '186.38', '162.62'],
    ]);
  });

  it('touch both pies where the slice is wider than that', () => {
    expect(endsIn('<c:splitType val="pos"/><c:splitPos val="5"/>')).toEqual([
      ['66.27', '59.54', '204.45', '72.16'],
      ['66.27', '160.46', '204.45', '147.84'],
    ]);
  });

  it('do not cross the first pie, however wide its slice is', () => {
    const { polylines, wedges } = lines(
      '<c:splitType val="pos"/><c:splitPos val="5"/><c:serLines/>',
    );
    const { cx, cy, r } = wedges[0]!;
    for (const { points: ends } of polylines) {
      const [[x0, y0], [x1, y1]] = [ends[0]!, ends[1]!];
      for (let t = 0; t <= 1; t += 0.05) {
        const [x, y] = [x0 + (x1 - x0) * t, y0 + (y1 - y0) * t];
        expect(Math.hypot(x - cx, y - cy)).toBeGreaterThanOrEqual(r - 1e-6);
      }
    }
  });
});

describe('the labels of a pie of pie', () => {
  const shown =
    '<c:showLegendKey val="0"/><c:showVal val="0"/><c:showCatName val="1"/><c:showSerName val="0"/><c:showPercent val="1"/><c:showBubbleSize val="0"/><c:separator> </c:separator>';
  const labels = (position: string) =>
    `<c:dLbls>${position && `<c:dLblPos val="${position}"/>`}${shown}</c:dLbls>`;

  it("have each point's share of the whole, and the slice of the others their sum", () => {
    for (const kind of ['pie', 'bar']) {
      const texts = sceneOf('', { kind, labels: labels('ctr') }).labels.map((l) => l.text);
      expect(texts).toEqual(['A 40%', 'B 25%', 'C 15%', 'D 10%', 'Other 10%', 'E 6%', 'F 4%']);
    }
  });

  it('stand clear of the plots, and in the chart, where they are set outside', () => {
    for (const kind of ['pie', 'bar']) {
      const scene = sceneOf('', { kind, labels: labels('outEnd') });
      expect(scene.labels).toHaveLength(7);
      for (const { text, x, y, sizePt } of scene.labels) {
        const half = measure(text, sizePt) / 2;
        expect(x - half).toBeGreaterThan(0);
        expect(x + half).toBeLessThan(400);
        for (const { cx, cy, r } of scene.wedges) {
          expect(Math.hypot(x - cx, y + sizePt / 3 - cy)).toBeGreaterThan(r);
        }
      }
    }
  });

  it('are a name over its share where the chart parts them with nothing', () => {
    const said = labels('ctr').replace(/<c:separator>.*<\/c:separator>/, '');
    const texts = sceneOf('', { labels: said }).labels.map((l) => l.text);
    expect(texts.slice(0, 4)).toEqual(['A', '40%', 'B', '25%']);
    const valued = said.replace('<c:showVal val="0"/>', '<c:showVal val="1"/>');
    expect(sceneOf('', { labels: valued }).labels[0]!.text).toBe('A, 40, 40%');
  });

  it('stand beside a bar where they are left to the chart', () => {
    const { labels: names, rects } = sceneOf('', { kind: 'bar', labels: labels('') });
    const right = rects[0]!.x + rects[0]!.w;
    for (const name of names.slice(-2)) {
      expect(name.x - measure(name.text, name.sizePt) / 2).toBeGreaterThan(right);
    }
  });

  it('leave the second plot clear of the name of the slice that faces it', () => {
    for (const gap of [20, 300]) {
      const scene = sceneOf(`<c:gapWidth val="${gap}"/>`, { labels: labels('outEnd') });
      const name = scene.labels.find((l) => l.text === 'Other 10%')!;
      const [first, second] = [scene.wedges[0]!, scene.wedges.at(-1)!];
      const half = measure(name.text, name.sizePt) / 2;
      expect(name.x + half).toBeLessThan(second.cx - second.r);
      expect(name.x > first.cx + first.r).toBe(gap === 300);
    }
  });

  it('are among the strings a font is kept for, the slice of the others too', () => {
    const said: Array<string> = [];
    forEachChartText(read(xmlOf('', { labels: labels('ctr') })), (text) => said.push(text));
    expect(said).toContain('Other');
  });

  it('leave the legend its points alone', () => {
    const legend = '<c:legend><c:legendPos val="b"/><c:overlay val="0"/></c:legend>';
    const texts = sceneOf('', { legend }).labels.map((l) => l.text);
    expect(texts).toEqual(['A', 'B', 'C', 'D', 'E', 'F']);
  });
});

describe("the labels of a plain pie under LibreOffice's profile", () => {
  it('are tied to their slices by where they end up, not by where they would have stood', () => {
    // Thin slices at twelve o'clock: their names are spread down, some of them over the pie.
    const values = [1, 1, 1, 1, 1, 1, 1, 1, 200];
    const xml = xmlOf('', {
      values,
      labels:
        '<c:dLbls><c:dLblPos val="outEnd"/><c:showLegendKey val="0"/><c:showVal val="0"/><c:showCatName val="1"/><c:showSerName val="0"/><c:showPercent val="1"/><c:showBubbleSize val="0"/><c:separator>, share of the whole: </c:separator><c:showLeaderLines val="1"/></c:dLbls>',
    }).replace(/<c:ofPieType[^>]*>/, '');
    const { labels, polylines, wedges } = drawn(
      read(xml.replaceAll('ofPieChart', 'pieChart')),
      400,
      300,
      true,
    );
    const { cx, cy, r } = wedges[0]!;
    const off = labels.map((l) => Math.hypot(l.x - cx, l.y + l.sizePt / 3 - cy) >= r);
    expect(off.filter((is) => !is).length).toBeGreaterThan(0);
    // The large slice's name stands at its slice's end, where no line is needed.
    expect(polylines).toHaveLength(off.slice(0, -1).filter(Boolean).length);
  });
});

describe('a pie of pie written again', () => {
  it('is read as it was', () => {
    const cases = [
      '',
      '<c:gapWidth val="80"/><c:splitType val="percent"/><c:splitPos val="12.5"/><c:secondPieSize val="60"/><c:serLines/>',
      '<c:splitType val="cust"/><c:custSplit><c:secondPiePt val="1"/></c:custSplit>',
    ];
    for (const [i, group] of cases.entries()) {
      const chart = read(xmlOf(group, { kind: i === 1 ? 'bar' : 'pie' }));
      const xml = chartSpaceXml(chart);
      expect(chartFaults(xml)).toEqual([]);
      const again = read(xml);
      expect(again.ofPie).toEqual(chart.ofPie);
      expect(drawn(again).wedges).toEqual(drawn(chart).wedges);
      expect(chart.undrawn).toBeUndefined();
    }
  });
});

describe('the pie of pie of an .xls chart', () => {
  const none = new Uint8Array(0);
  const block = (type: number, data: Uint8Array, body: ReadonlyArray<Uint8Array>) => [
    rec(type, data),
    rec(0x1033, none),
    ...body,
    rec(0x1034, none),
  ];
  const words = (...values: ReadonlyArray<number>): Array<number> =>
    values.flatMap((v) => [v & 0xff, v >> 8]);
  interface BopPop {
    readonly kind?: number;
    readonly auto?: number;
    readonly split?: number;
    readonly last?: number;
    readonly percent?: number;
    readonly size?: number;
    readonly gap?: number;
    readonly value?: number;
  }
  const chartOf = (own: BopPop, more: ReadonlyArray<Uint8Array> = []): Chart => {
    const { kind = 1, auto = 0, split: by = 0, last = 0, percent = 0, size = 75, gap = 100 } = own;
    const value = new Uint8Array(new Float64Array([own.value ?? 0]).buffer);
    const bopPop = Uint8Array.from([
      kind,
      auto,
      ...words(by, last, percent, size, gap),
      ...value,
      0,
      0,
    ]);
    const values = rec(0x1051, Uint8Array.of(1, 2, 0, 0, 0, 0, 9, 0, 0x25, 0, 0, 5, 0, 0, 0, 0, 0));
    const records = block(0x1002, new Uint8Array(16), [
      ...block(0x1003, new Uint8Array(12), [values]),
      ...block(0x1041, new Uint8Array(18), [
        ...block(0x1014, new Uint8Array(20), [rec(0x1061, bopPop), ...more]),
      ]),
    ]).map((r) => ({ type: r[0]! | (r[1]! << 8), data: r.subarray(4) }));
    const cells = VALUES.map((v, row) => ({
      row,
      column: 0,
      type: 'n' as const,
      rawValue: String(v),
    }));
    return parseBiffChart(records, { cells }, [])!;
  };

  it('is what its BopPop says', () => {
    const chart = chartOf({ kind: 2, split: 0, last: 3, size: 50, gap: 200 });
    expect(chart).toMatchObject({ type: 'pie', gapPercent: 200 });
    expect(chart.series[0]!.values).toEqual(VALUES);
    expect(drawn(chart).rects).toHaveLength(3);
    expect(chart.ofPie).toEqual({ asBar: true, split: 'position', splitAt: 3, sizePercent: 50 });
    expect(chart.undrawn).toBeUndefined();
    expect(chartOf({ split: 1, value: 12.5 }).ofPie).toEqual({ split: 'value', splitAt: 12.5 });
    expect(chartOf({ split: 2, percent: 12 }).ofPie).toEqual({ split: 'percent', splitAt: 12 });
    expect(chartOf({ auto: 1, split: 2, percent: 12 }).ofPie).toEqual({});
  });

  it('takes the points its BopPopCustom names', () => {
    // Seven bits, one for each of six points and one for them all: the first and the third.
    const custom = rec(0x1067, Uint8Array.of(7, 0, 0b0101_0000));
    expect(chartOf({ split: 3 }, [custom]).ofPie).toEqual({
      split: 'custom',
      secondPoints: [0, 2],
    });
    // Eight bits and the byte after them: the seventh of seven points.
    const wide = rec(0x1067, Uint8Array.of(8, 0, 0, 0b0000_0010));
    expect(chartOf({ split: 3 }, [wide]).ofPie?.secondPoints).toEqual([6]);
  });

  it('has the series lines its CrtLine asks for', () => {
    const line = rec(0x1007, Uint8Array.of(0x11, 0x22, 0x33, 0, 0, 0, 0, 0, 0, 0, 10, 0));
    const chart = chartOf({ last: 2 }, [rec(0x101c, Uint8Array.of(2, 0)), line]);
    expect(chart.ofPie?.seriesLine).toBeDefined();
    expect(chart.undrawn).toBeUndefined();
    expect(drawn(chart).polylines).toHaveLength(2);
  });
});
