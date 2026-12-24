// §21.2.2.98 `c:logBase` — a logarithmic value axis. The three charts of 250 by 220 pt
// are of our probes ch7b and ch15a, printed by Excel for Mac 16.118; LibreOffice's are off
// its own PDFs of them.

import { describe, expect, it } from 'vitest';

import type { Chart } from '@/core/document-model';
import type { ChartScene } from '@/core/drawingml/chart-geometry';
import { buildChartScene } from '@/core/drawingml/chart-geometry';
import { parseChart } from '@/core/drawingml/chart-parser';
import { chartSpaceXml } from '@/core/drawingml/chart-serializer';
import { defaultColorResolver } from '@/core/drawingml/colors';

const NS =
  'xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" ' +
  'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"';

interface Axis {
  readonly base?: number;
  readonly scale?: string;
  readonly tail?: string;
  readonly minor?: boolean;
}
interface Case extends Axis {
  readonly kind?: 'bar' | 'line' | 'area';
  readonly grouping?: string;
  readonly crosses?: string;
}
const valAx = (id: number, cross: number, pos: string, axis: Axis = {}): string =>
  `<c:valAx><c:axId val="${id}"/><c:scaling><c:logBase val="${axis.base ?? 10}"/><c:orientation val="minMax"/>${axis.scale ?? ''}</c:scaling>` +
  `<c:delete val="0"/><c:axPos val="${pos}"/><c:majorGridlines/>${axis.minor ? '<c:minorGridlines/>' : ''}<c:numFmt formatCode="General" sourceLinked="0"/>` +
  `<c:tickLblPos val="nextTo"/><c:crossAx val="${cross}"/><c:crosses val="autoZero"/>${axis.tail ?? ''}</c:valAx>`;
const numbers = (values: ReadonlyArray<number>): string =>
  `<c:numLit><c:ptCount val="${values.length}"/>${values.map((v, i) => `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`).join('')}</c:numLit>`;
const xmlOf = (series: ReadonlyArray<ReadonlyArray<number>>, own: Case = {}): string => {
  const { kind = 'bar', grouping, crosses = '<c:crosses val="autoZero"/>' } = own;
  const sers = series
    .map(
      (values, i) =>
        `<c:ser><c:idx val="${i}"/><c:order val="${i}"/><c:val>${numbers(values)}</c:val></c:ser>`,
    )
    .join('');
  const group =
    kind === 'bar'
      ? `<c:barDir val="col"/><c:grouping val="${grouping ?? 'clustered'}"/>${sers}`
      : `<c:grouping val="${grouping ?? 'standard'}"/>${sers}`;
  return (
    `<c:chartSpace ${NS}><c:chart><c:autoTitleDeleted val="1"/><c:plotArea><c:${kind}Chart>${group}<c:axId val="1"/><c:axId val="2"/></c:${kind}Chart>` +
    `<c:catAx><c:axId val="1"/><c:scaling/><c:delete val="0"/><c:axPos val="b"/><c:tickLblPos val="nextTo"/><c:crossAx val="2"/>${crosses}</c:catAx>` +
    `${valAx(2, 1, 'l', own)}</c:plotArea><c:dispBlanksAs val="gap"/></c:chart></c:chartSpace>`
  );
};
const NAMED =
  '<c:cat><c:strLit><c:ptCount val="1"/><c:pt idx="0"><c:v>a</c:v></c:pt></c:strLit></c:cat>';
const read = (xml: string): Chart =>
  parseChart(new TextEncoder().encode(xml), defaultColorResolver, undefined, {}, {})!;
const measure = (text: string, sizePt: number): number => text.length * sizePt * 0.5;
const drawn = (chart: Chart, byLibreOffice = false): ChartScene =>
  buildChartScene(chart, 250, 220, measure, { byLibreOffice })!;
/** The values an axis is labelled at, from its foot. */
const labelsOf = (
  series: ReadonlyArray<ReadonlyArray<number>>,
  own?: Case,
  byLibreOffice = false,
): Array<string> =>
  drawn(read(xmlOf(series, own)), byLibreOffice)
    .labels.filter((l) => /^[\d.E+%-]+$/.test(l.text) && l.align === 'right')
    .sort((a, b) => a.y - b.y)
    .map((l) => l.text);
/** How far up the plot a height stands, 0 at its foot. */
const shareOf = (scene: ChartScene, y: number): number => {
  const ys = scene.gridlines!.map((l) => l.points[0]![1]);
  return (y - Math.min(...ys)) / (Math.max(...ys) - Math.min(...ys));
};

describe('a logarithmic axis', () => {
  it('runs between whole powers of its base, a label at each', () => {
    const five = ['1', '10', '100', '1000', '10000', '100000'];
    expect(labelsOf([[1, 20, 300, 4000, 50000]], { kind: 'line' })).toEqual(five);
    const eight = ['1', '2', '4', '8', '16', '32', '64', '128'];
    expect(labelsOf([[1, 3, 9, 30, 90]], { base: 2 })).toEqual(eight);
    expect(labelsOf([[0.01, 0.5, 2, 30, 90]])).toEqual(['0.01', '0.1', '1', '10', '100']);
    // e, as Excel takes it.
    expect(labelsOf([[1, 20]], { base: 2.7 })).toHaveLength(5);
  });

  it('stands its values by their powers', () => {
    const scene = drawn(read(xmlOf([[1, 20, 300, 4000, 50000]], { kind: 'line' })));
    const line = scene.polylines.find((l) => l.points.length === 5)!;
    const [a, b, , , e] = line.points.map(([, y]) => shareOf(scene, y));
    expect(a).toBeCloseTo(0, 6);
    expect(b).toBeCloseTo(Math.log10(20) / 5, 6);
    expect(e).toBeCloseTo(Math.log10(50000) / 5, 6);
  });

  it('is crossed at 1, below which bars hang down, white', () => {
    const scene = drawn(read(xmlOf([[0.01, 0.5, 2, 30, 90]])));
    const bars = scene.rects.map((r) => [
      Math.abs(Number(shareOf(scene, r.y).toFixed(3))),
      Number(shareOf(scene, r.y + r.h).toFixed(3)),
      r.fillHex,
      r.strokeHex,
    ]);
    const at = (v: number): number => Number(((Math.log10(v) + 2) / 4).toFixed(3));
    expect(bars.slice(0, 3)).toEqual([
      [0, 0.5, 'FFFFFF', '000000'],
      [at(0.5), 0.5, 'FFFFFF', '000000'],
      [0.5, at(2), scene.rects[2]!.fillHex, undefined],
    ]);
    // …or where the file says.
    const foot = drawn(
      read(xmlOf([[0.01, 0.5, 2, 30, 90]], { crosses: '<c:crosses val="min"/>' })),
    );
    for (const bar of foot.rects) expect(shareOf(foot, bar.y)).toBeCloseTo(0, 6);
  });

  it('begins at 1 for data above it, and ends there for data below it', () => {
    expect(labelsOf([[20, 60, 900]])).toEqual(['1', '10', '100', '1000']);
    expect(labelsOf([[8, 9, 12]])).toEqual(['1', '10', '100']);
    expect(labelsOf([[5]])).toEqual(['1', '10']);
    expect(labelsOf([[100, 1000]])).toEqual(['1', '10', '100', '1000']);
    expect(labelsOf([[0.001, 0.05]])).toEqual(['0.001', '0.01', '0.1', '1']);
  });

  it('holds 1 however close together its bars or areas end, but not where they are lines', () => {
    const near = [[1000000, 1300000]];
    const all = ['1', '10', '100', '1000', '10000', '100000', '1000000', '10000000'];
    expect(labelsOf(near)).toEqual(all);
    expect(labelsOf(near, { kind: 'area' })).toEqual(all);
    expect(labelsOf([[0.001, 0.0012]])).toEqual(['0.001', '0.01', '0.1', '1']);
    // Lines begin half a power below the one they begin over: `logLineNear` of our probe ch23 at
    // 10^4.5, and end at 10^6, which has no label.
    expect(labelsOf(near, { kind: 'line' })).toEqual(['316227.77', '3162277.7']);
    const nearer = [[500_000, 520_000, 550_000, 580_000, 600_000]];
    expect(labelsOf(nearer, { kind: 'line' })).toEqual(['31622.777', '316227.77']);
    expect(labelsOf(near, {}, true)).toEqual(['100000', '1000000', '10000000']);
  });

  it('keeps the ends its author fixed, and is labelled at as many powers as its major unit is of', () => {
    const ends = '<c:max val="700"/><c:min val="8"/>';
    expect(labelsOf([[10, 50, 700]], { scale: ends })).toEqual(['8', '80']);
    // An end at zero or under it is none.
    expect(labelsOf([[10, 50, 700]], { scale: '<c:min val="0"/>' })[0]).toBe('1');
    const hundreds = { tail: '<c:majorUnit val="100"/>' };
    expect(labelsOf([[1, 900000]], hundreds)).toEqual(['1', '100', '10000', '1000000']);
    // Every power as long as they are a line apart, and more than the ten of a plain axis…
    expect(labelsOf([[1, 1e12]])).toHaveLength(13);
    // …or as many of them as are: every third of thirty.
    const thirds = ['1', '1000', '1000000', '1E+09', '1E+12', '1E+15', '1E+18', '1E+21'];
    expect(labelsOf([[1, 1e30]])).toEqual([...thirds, '1E+24', '1E+27', '1E+30']);
    // LibreOffice labels every second.
    expect(labelsOf([[1, 1e12]], {}, true)).toEqual([
      '1',
      '100',
      '10000',
      '1000000',
      '100000000',
      '1E+10',
      '1E+12',
    ]);
    // The whole range of a double is no more than the axis holds.
    expect(labelsOf([[5e-324, 1.7e308]]).length).toBeLessThan(16);
  });

  it('has its minor gridlines at 2 to 9 times each power, whatever its minor unit', () => {
    const scene = drawn(
      read(xmlOf([[1, 90]], { minor: true, tail: '<c:minorUnit val="10"/>', kind: 'line' })),
    );
    const shares = scene.gridlines!.map((l) => shareOf(scene, l.points[0]![1]));
    const wanted = [1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 20, 30, 40, 50, 60, 70, 80, 90, 100].map(
      (v) => Math.log10(v) / 2,
    );
    expect(shares.sort((a, b) => a - b).map((s) => s.toFixed(4))).toEqual(
      wanted.map((s) => s.toFixed(4)),
    );
  });

  it('has them between powers a major unit of 100 apart at 10, 20 … 90 times the lower', () => {
    const tail = '<c:majorUnit val="100"/>';
    const scene = drawn(read(xmlOf([[1, 9000]], { minor: true, tail, kind: 'line' })));
    const shares = scene.gridlines!.map((l) => shareOf(scene, l.points[0]![1]) * 4);
    const wanted = [0, 1, 2].flatMap((hundreds) => [
      100 ** hundreds,
      ...[1, 2, 3, 4, 5, 6, 7, 8, 9].map((times) => 100 ** hundreds * 10 * times),
    ]);
    expect(shares.sort((a, b) => a - b).map((s) => s.toFixed(3))).toEqual(
      wanted.filter((v) => v <= 10000).map((v) => Math.log10(v).toFixed(3)),
    );
  });

  it('turns the bars round that hang below its crossing, wherever that is', () => {
    const fillsOf = (crosses: string): ReadonlyArray<boolean> =>
      drawn(read(xmlOf([[2, 5, 30, 900]], { crosses }))).rects.map((r) => r.fillHex === 'FFFFFF');
    expect(fillsOf('<c:crossesAt val="10"/>')).toEqual([true, true, false, false]);
    expect(fillsOf('<c:crosses val="min"/>')).toEqual([false, false, false, false]);
    const foot = read(xmlOf([[0.02, 0.5, 7]], { crosses: '<c:crosses val="min"/>' }));
    expect(drawn(foot).rects.some((r) => r.fillHex === 'FFFFFF')).toBe(false);
  });

  it('has the categories named under its crossing, over the plot, where that is its top', () => {
    const cases = [xmlOf([[0.001, 0.05]]), xmlOf([[2], [6]], { grouping: 'percentStacked' })];
    for (const xml of cases) {
      const scene = drawn(read(xml.replace('<c:ser>', `<c:ser>${NAMED}`)));
      const top = Math.max(...scene.gridlines!.map((l) => l.points[0]![1]));
      expect(top).toBeCloseTo(220 - 11.1, 0);
      const name = scene.labels.find((l) => l.text === 'a')!;
      expect(name.y).toBeLessThan(top - 5);
      expect(name.y).toBeGreaterThan(top - 20);
    }
  });

  it('keeps room for the labels of its end and of a major unit over its foot', () => {
    const leftOf = (values: ReadonlyArray<number>, scale = ''): number =>
      Math.min(...drawn(read(xmlOf([values], { scale }))).gridlines!.map((l) => l.points[0]![0]));
    // 10.01 is a digit wider than 0.01, and 700, where nothing is labelled, than 80.
    expect(leftOf([0.02, 40]) - leftOf([2, 900])).toBeCloseTo(5, 6);
    expect(leftOf([10, 700], '<c:max val="700"/><c:min val="8"/>')).toBeCloseTo(leftOf([2, 90]), 6);
  });

  it('has no place for what is not over zero', () => {
    const line = drawn(read(xmlOf([[1, 0, 30, 4, -90]], { kind: 'line' })));
    // The line breaks at the zero: only the third and fourth are joined.
    expect(line.polylines.filter((p) => p.widthPt > 1)).toEqual([
      expect.objectContaining({ points: [expect.anything(), expect.anything()] }),
    ]);
    expect(drawn(read(xmlOf([[2, 0, 30, -4, 90]]))).rects).toHaveLength(3);
    expect(labelsOf([[0, -5]])).toEqual(['1', '10']);
  });

  it('stands stacks on where it is crossed, and the shares of a whole from its foot', () => {
    const scene = drawn(read(xmlOf([[2], [6]], { grouping: 'stacked' })));
    const [low, high] = scene.rects.map((r) => [shareOf(scene, r.y), shareOf(scene, r.y + r.h)]);
    expect(low![0]).toBeCloseTo(0, 6);
    expect(low![1]).toBeCloseTo(Math.log10(2), 6);
    expect(high![0]).toBeCloseTo(Math.log10(2), 6);
    expect(high![1]).toBeCloseTo(Math.log10(8), 6);
    const shares = labelsOf([[2], [6]], { grouping: 'percentStacked' });
    expect(shares).toEqual(['10%', '100%']);
  });

  it('is either axis of a scatter, and crossed at 1', () => {
    const xml =
      `<c:chartSpace ${NS}><c:chart><c:plotArea><c:scatterChart><c:scatterStyle val="lineMarker"/><c:ser><c:idx val="0"/><c:order val="0"/>` +
      `<c:xVal>${numbers([0.02, 0.5, 300, 0])}</c:xVal><c:yVal>${numbers([3, 40, 2000, 5])}</c:yVal></c:ser><c:axId val="1"/><c:axId val="2"/></c:scatterChart>` +
      `${valAx(1, 2, 'b')}${valAx(2, 1, 'l')}</c:plotArea></c:chart></c:chartSpace>`;
    const chart = read(xml);
    expect(chart).toMatchObject({ xAxisLogBase: 10, valAxisLogBase: 10 });
    const scene = drawn(chart);
    const line = scene.polylines.find((l) => l.points.length === 3)!;
    const across = scene.gridlines!.filter((l) => l.points[0]![0] === l.points[1]![0]);
    const xs = across.map((l) => l.points[0]![0]).sort((a, b) => a - b);
    expect(xs).toHaveLength(6);
    const at = (x: number): number => (x - xs[0]!) / (xs.at(-1)! - xs[0]!);
    expect(at(line.points[0]![0])).toBeCloseTo((Math.log10(0.02) + 2) / 5, 6);
    // The upright axis stands at 1, two fifths along.
    const upright = scene.polylines.find(
      (l) => l.points.length === 2 && l.points[0]![0] === l.points[1]![0],
    )!;
    expect(at(upright.points[0]![0])).toBeCloseTo(0.4, 6);
  });

  it('is written back, and no loss', () => {
    const chart = read(xmlOf([[1, 90]], { base: 2 }));
    expect(chart.valAxisLogBase).toBe(2);
    expect(chart.undrawn).toBeUndefined();
    const xml = chartSpaceXml(chart);
    expect(xml).toContain('<c:scaling><c:logBase val="2"/><c:orientation val="minMax"/>');
    expect(drawn(read(xml)).rects).toEqual(drawn(chart).rects);
    // The standard has bases of 2 to 1000.
    expect(read(xmlOf([[1, 90]], { base: 1 })).valAxisLogBase).toBeUndefined();
  });
});

describe('a logarithmic axis under LibreOffice’s profile', () => {
  it('is of 10, from the power below the data, one lower where they begin on it', () => {
    expect(labelsOf([[20, 60, 900]], {}, true)).toEqual(['10', '100', '1000']);
    expect(labelsOf([[1000, 5000]], {}, true)).toEqual(['100', '1000', '10000']);
    expect(labelsOf([[1, 90]], { base: 2 }, true)).toEqual(['1', '10', '100']);
    expect(labelsOf([[0.001, 0.05]], {}, true)).toEqual(['0.001', '0.01', '0.1']);
    expect(labelsOf([[5]], {}, true)).toEqual(['0.1', '1', '10']);
  });

  it('is crossed at its foot, and turns no bar white', () => {
    const scene = drawn(read(xmlOf([[0.02, 0.5, 7]])), true);
    for (const bar of scene.rects) {
      expect(shareOf(scene, bar.y)).toBeCloseTo(0, 6);
      expect(bar.fillHex).not.toBe('FFFFFF');
    }
  });

  it('is passed by a line where a value has no place', () => {
    const scene = drawn(read(xmlOf([[1, 0, 30, 90]], { kind: 'line' })), true);
    expect(scene.polylines.some((l) => l.points.length === 3)).toBe(true);
  });
});
