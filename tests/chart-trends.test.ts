// §21.2.2.211 `c:trendline` and §21.2.2.55 `c:errBars`, and [MS-XLS] §2.4.250
// SerAuxTrend and §2.4.249 SerAuxErrBar — the curves drawn through a series, and how
// far off its points may be. The numbers are Excel for Mac's, off its print of our
// probe ch7a, and LibreOffice's 26.8 of the same file.

import { describe, expect, it } from 'vitest';

import { buildXlsx } from './fixtures/build-xlsx';
import { rec } from './fixtures/build-xls';
import { chartFaults } from './fixtures/chart-schema';
import type { Chart, ChartErrorBars, ChartTrendline } from '@/core/document-model';
import type { ChartPolyline, ChartScene } from '@/core/drawingml/chart-geometry';
import { Ream } from '@/core/converter/ream';
import { buildChartScene } from '@/core/drawingml/chart-geometry';
import { parseChart } from '@/core/drawingml/chart-parser';
import { chartSpaceXml } from '@/core/drawingml/chart-serializer';
import { forEachChartText } from '@/core/drawingml/chart-strings';
import {
  equationNumber,
  equationOf,
  errorSpans,
  plainEquationOf,
  trendThrough,
} from '@/core/drawingml/chart-trends';
import { defaultColorResolver } from '@/core/drawingml/colors';
import { parseBiffChart } from '@/excel/xls/biff-chart';

const NS =
  'xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" ' +
  'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"';
const VALUES = [3, 5, 4, 8, 9];
const POINTS = VALUES.map((y, i) => [i + 1, y] as const);
const RED = 'FF0000';
const RULED = `<c:spPr><a:ln w="12700"><a:solidFill><a:srgbClr val="${RED}"/></a:solidFill></a:ln></c:spPr>`;

const list = (values: ReadonlyArray<number>): string =>
  `<c:numLit><c:ptCount val="${values.length}"/>${values
    .map((v, i) => `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`)
    .join('')}</c:numLit>`;
const NAMES =
  '<c:strLit><c:ptCount val="5"/>' +
  [...'abcde'].map((t, i) => `<c:pt idx="${i}"><c:v>${t}</c:v></c:pt>`).join('') +
  '</c:strLit>';
const AXES =
  '<c:catAx><c:axId val="1"/><c:scaling/><c:delete val="0"/><c:axPos val="b"/><c:crossAx val="2"/></c:catAx>' +
  '<c:valAx><c:axId val="2"/><c:scaling/><c:delete val="0"/><c:axPos val="l"/><c:crossAx val="1"/></c:valAx>';
const XY_AXES =
  '<c:valAx><c:axId val="1"/><c:scaling/><c:delete val="0"/><c:axPos val="b"/><c:crossAx val="2"/></c:valAx>' +
  '<c:valAx><c:axId val="2"/><c:scaling/><c:delete val="0"/><c:axPos val="l"/><c:crossAx val="1"/></c:valAx>';
const IDS = '<c:axId val="1"/><c:axId val="2"/>';

const chartXml = (
  inSeries: string,
  { group = 'line', legend = '', axes = AXES, second = '', grouping = '' } = {},
): string => {
  const cat =
    group === 'scatter'
      ? `<c:xVal>${list([1, 2, 4, 7, 9])}</c:xVal><c:yVal>${list([3, 5, 4, 8, 9])}</c:yVal>`
      : `<c:cat>${NAMES}</c:cat><c:val>${list(VALUES)}</c:val>`;
  const head =
    group === 'bar'
      ? '<c:barDir val="col"/><c:grouping val="clustered"/>'
      : group === 'scatter'
        ? '<c:scatterStyle val="lineMarker"/>'
        : `<c:grouping val="${grouping || 'standard'}"/>`;
  return (
    `<c:chartSpace ${NS}><c:chart><c:autoTitleDeleted val="1"/><c:plotArea><c:${group}Chart>${head}` +
    `<c:ser><c:idx val="0"/><c:order val="0"/><c:tx><c:v>S1</c:v></c:tx>${inSeries}${cat}</c:ser>` +
    `${second}${IDS}</c:${group}Chart>${group === 'scatter' ? XY_AXES : axes}</c:plotArea>${legend}` +
    `</c:chart></c:chartSpace>`
  );
};
const read = (xml: string, office2007 = false): Chart =>
  parseChart(new TextEncoder().encode(xml), defaultColorResolver, undefined, {}, { office2007 })!;
const measure = (text: string, sizePt: number): number => text.length * sizePt * 0.5;
const drawn = (chart: Chart, byLibreOffice = false): ChartScene =>
  buildChartScene(chart, 250, 220, measure, { byLibreOffice })!;
const redLines = (scene: ChartScene): ReadonlyArray<ChartPolyline> =>
  scene.polylines.filter((p) => p.strokeHex === RED);
const texts = (scene: ChartScene): ReadonlyArray<string> => scene.labels.map((l) => l.text);
const trend = (type: string, more = '', name = ''): string =>
  `<c:trendline>${name}${RULED}<c:trendlineType val="${type}"/>${more}</c:trendline>`;
const SAID = '<c:dispRSqr val="0"/><c:dispEq val="0"/>';

describe('a curve through points', () => {
  const said = (line: ChartTrendline): string =>
    equationOf(trendThrough(line, POINTS)!.terms!, equationNumber)
      .map(({ text, raised }) => (raised ? `^${text}` : text))
      .join('');

  it('is Excel’s of each kind', () => {
    expect(said({ kind: 'linear' })).toBe('y = 1.5x + 1.3');
    expect(said({ kind: 'linear', intercept: 0 })).toBe('y = 1.8545x');
    expect(said({ kind: 'poly', order: 2 })).toBe('y = 0.2143x^2 + 0.2143x + 2.8');
    expect(said({ kind: 'exp' })).toBe('y = 2.3966e^0.2667x');
    expect(said({ kind: 'log' })).toBe('y = 3.5086ln(x) + 2.4406');
    expect(said({ kind: 'power' })).toBe('y = 2.876x^0.6452');
  });

  it('is LibreOffice’s in its own words', () => {
    const digits = (v: number): string => String(Number(v.toPrecision(6)));
    const plain = (line: ChartTrendline): string =>
      plainEquationOf(trendThrough(line, POINTS)!.terms!, digits);
    expect(plain({ kind: 'linear' })).toBe('f(x) = 1.5 x + 1.3');
    expect(plain({ kind: 'exp' })).toBe('f(x) = 2.39656 exp( 0.266723 x )');
    expect(plain({ kind: 'power' })).toBe('f(x) = 2.87598 x^0.645231');
  });

  it('accounts for as much of their spread as Excel says', () => {
    const of = (kind: 'linear' | 'exp' | 'power' | 'log', points = POINTS, plain = false) =>
      trendThrough({ kind }, points, plain)!.rSquared;
    expect(of('linear')).toBeCloseTo(0.8396, 4);
    // How the values go with the curve's own (our probe ch23), not with a line through logarithms.
    expect(of('exp')).toBeCloseTo(0.8628, 4);
    expect(of('power')).toBeCloseTo(0.8135, 4);
    expect(of('log')).toBeCloseTo(0.742, 4);
    const spread = [1, 2, 4, 7, 9].map((x, i) => [x, POINTS[i]![1]] as const);
    expect(of('exp', spread)).toBeCloseTo(0.8862, 4);
    // LibreOffice 26.8 prints that of the logarithms.
    expect(of('exp', POINTS, true)).toBeCloseTo(0.830931469207681, 12);
    expect(of('power', POINTS, true)).toBeCloseTo(0.785559171767304, 12);
    expect(of('exp', spread, true)).toBeCloseTo(0.835780993394849, 12);
  });

  it('accounts for none of it where the curve is level, and for nothing where they do not spread', () => {
    const level = [1.1, 2.3, 1.1].map((y, i) => [i + 1, y] as const);
    expect(trendThrough({ kind: 'exp' }, level)!.rSquared).toBe(0);
    const alike = [0.1, 0.1, 0.1].map((y, i) => [i + 1, y] as const);
    expect(trendThrough({ kind: 'exp' }, alike)!.rSquared).toBeUndefined();
    expect(trendThrough({ kind: 'power' }, alike)!.rSquared).toBeUndefined();
  });

  it('moves with the last points where it is an average of them', () => {
    const { points, terms } = trendThrough({ kind: 'movingAvg', period: 2 }, POINTS)!;
    expect(points).toEqual([
      [2, 4],
      [3, 4.5],
      [4, 6],
      [5, 8.5],
    ]);
    expect(terms).toBeUndefined();
    // Of more than there are points it is not shown: [MS-OI29500] of `c:period`.
    expect(trendThrough({ kind: 'movingAvg', period: 6 }, POINTS)).toBeUndefined();
  });

  it('is none where no such curve goes through them', () => {
    const below = POINTS.map(([x, y]) => [x, y - 4] as const);
    expect(trendThrough({ kind: 'exp' }, below)).toBeUndefined();
    expect(trendThrough({ kind: 'power' }, below)).toBeUndefined();
    expect(trendThrough({ kind: 'linear' }, POINTS.slice(0, 1))).toBeUndefined();
    // Their squares are past what a number holds.
    const vast = POINTS.map(([x, y]) => [x, y * 1e307] as const);
    expect(trendThrough({ kind: 'poly', order: 3 }, [...vast, [6, Infinity]])).toBeUndefined();
  });
});

describe('a series’ curve in its chart', () => {
  it('runs from its first category to its last', () => {
    const scene = drawn(read(chartXml(trend('linear', SAID))));
    const [curve] = redLines(scene);
    const names = scene.labels.filter((l) => /^[a-e]$/.test(l.text));
    expect(curve!.points[0]![0]).toBeCloseTo(names[0]!.x, 3);
    expect(curve!.points.at(-1)![0]).toBeCloseTo(names[4]!.x, 3);
    expect(curve!.widthPt).toBe(1);
  });

  it('is black and as wide as the theme’s first line where it does not say', () => {
    const chart = read(chartXml(trend('linear', SAID).replace(RULED, '')));
    const widths = (c: Chart): ReadonlyArray<number | undefined> =>
      drawn(c)
        .polylines.filter((p) => p.strokeHex === '000000')
        .map((p) => p.widthPt);
    expect(widths({ ...chart, autoLinePt: 0.4 })).toContain(0.4);
  });

  it('gets the axis a place more where it runs on, and starts before the first', () => {
    const more = `<c:forward val="1"/><c:backward val="0.5"/>${SAID}`;
    const chart = read(chartXml(trend('linear', more)));
    const [scene, plain] = [drawn(chart), drawn(chart, true)];
    const namesOf = (s: ChartScene) => s.labels.filter((l) => /^[a-e]$/.test(l.text));
    const pitch = namesOf(scene)[1]!.x - namesOf(scene)[0]!.x;
    const [curve] = redLines(scene);
    expect(curve!.points.at(-1)![0] - namesOf(scene)[4]!.x).toBeCloseTo(pitch, 3);
    expect(namesOf(scene)[0]!.x - curve!.points[0]![0]).toBeCloseTo(pitch / 2, 3);
    // LibreOffice has no place past the last, and cuts it at the plot's side.
    const itsPitch = namesOf(plain)[1]!.x - namesOf(plain)[0]!.x;
    expect(itsPitch).toBeGreaterThan(pitch * 1.1);
    expect(redLines(plain)[0]!.points.at(-1)![0] - namesOf(plain)[4]!.x).toBeCloseTo(
      itsPitch / 2,
      3,
    );
  });

  it('widens the value axis in Excel, and not in LibreOffice', () => {
    const more = `<c:forward val="1"/>${SAID}`;
    const chart = read(chartXml(trend('linear', more)));
    expect(texts(drawn(chart))).toContain('12');
    expect(texts(drawn(chart, true))).not.toContain('12');
  });

  it('is written out no higher than Excel has it, however high it ends', () => {
    // The first baseline of trendPower, trendXYexp and trendLying of our probe ch23, of two
    // lines, and of icept of ch7a, of one: 28.6 pt under the head of the chart, 17.5 of the plot.
    const firstLine = (kind: string, said: string): number => {
      const { labels } = drawn(read(chartXml(trend(kind, said))));
      return 220 - labels.find((l) => l.text.startsWith('y ='))!.y;
    };
    const words = (rSquared: 0 | 1): string =>
      `<c:dispRSqr val="${rSquared}"/><c:dispEq val="1"/><c:trendlineLbl/>`;
    for (const base of [
      firstLine('power', `<c:forward val="1"/>${words(1)}`),
      firstLine('linear', `<c:intercept val="0"/>${words(0)}`),
    ])
      expect(Math.abs(base - 28.6), `${base}`).toBeLessThan(0.15);
    // A curve that ends lower has them as high as its end.
    expect(firstLine('linear', words(1))).toBeGreaterThan(30);
  });

  it('is written out before its end, and in LibreOffice at its upper left', () => {
    const chart = read(
      chartXml(trend('linear', '<c:dispRSqr val="1"/><c:dispEq val="1"/><c:trendlineLbl/>')),
    );
    const scene = drawn(chart);
    const at = scene.labels.findIndex((l) => l.text.startsWith('y ='));
    expect(scene.labels.slice(at).map((l) => l.text)).toEqual(['y = 1.5x + 1.3', 'R² = 0.8396']);
    const end = redLines(scene)[0]!.points.at(-1)!;
    const width = measure('y = 1.5x + 1.3', 10);
    const first = scene.labels[at]!;
    expect(first.x + width - end[0]).toBeCloseTo(-9.5, 1);
    const plain = drawn(chart, true);
    expect(texts(plain)).toContain('f(x) = 1.5 x + 1.3');
    const its = plain.labels.find((l) => l.text.startsWith('f(x)'))!;
    expect(its.x - redLines(plain)[0]!.points[0]![0]).toBeCloseTo(7, 1);
  });

  it('has its exponent in the line it belongs to, on a page whose letters are the reader’s', async () => {
    const said = '<c:order val="2"/><c:dispRSqr val="0"/><c:dispEq val="1"/>';
    const book = buildXlsx({
      rows: [['x']],
      sheetChart: { chartXml: chartXml(trend('poly', said)) },
    });
    const html = new TextDecoder().decode(await Ream.parse(book).convert('html'));
    expect(html).toMatch(
      />y = 0\.2143x<tspan dy="-3" font-size="7">2<\/tspan><tspan dy="3" font-size="10"> \+ 0\.2143x \+ 2\.8<\/tspan><\/text>/,
    );
  });

  it('says what its author wrote instead, and moves with it', () => {
    const label = (place: string): string =>
      `<c:dispRSqr val="0"/><c:dispEq val="1"/><c:trendlineLbl>${place}<c:tx><c:rich><a:bodyPr/>` +
      `<a:p><a:r><a:t>Own words</a:t></a:r></a:p></c:rich></c:tx></c:trendlineLbl>`;
    const moved =
      '<c:layout><c:manualLayout><c:x val="-0.1"/><c:y val="0.05"/></c:manualLayout></c:layout>';
    const labelOf = (place: string) =>
      drawn(read(chartXml(trend('linear', label(place))))).labels.find(
        (l) => l.text === 'Own words',
      )!;
    expect(labelOf(moved).x - labelOf('').x).toBeCloseTo(-25, 3);
    expect(labelOf(moved).y - labelOf('').y).toBeCloseTo(-11, 3);
  });

  it('says its equation where the file does not, but in one of Office 2007', () => {
    const xml = chartXml(trend('linear'));
    expect(read(xml).series[0]!.trendlines![0]).toMatchObject({
      showsEquation: true,
      showsRSquared: true,
    });
    expect(read(xml, true).series[0]!.trendlines![0]!.showsEquation).toBeUndefined();
    const average = read(chartXml(trend('movingAvg', '<c:period val="2"/>')));
    expect(average.series[0]!.trendlines![0]!.showsEquation).toBeUndefined();
  });

  it('goes through no stack', () => {
    const chart = read(chartXml(trend('linear', SAID), { grouping: 'stacked' }));
    expect(redLines(drawn(chart))).toHaveLength(0);
  });

  it('stands at the points’ own x in a scatter, however they are ordered', () => {
    const scene = drawn(read(chartXml(trend('linear', SAID), { group: 'scatter' })));
    const [curve] = redLines(scene);
    const zero = scene.labels.find((l) => l.text === '0' && l.align === 'center');
    expect(zero).toBeDefined();
    const [a, b] = [curve!.points[0]!, curve!.points.at(-1)!];
    expect((a[0] - zero!.x) / (b[0] - zero!.x)).toBeCloseTo(1 / 9, 3);
  });
});

describe('a curve’s entry in the legend', () => {
  const LEGEND = '<c:legend><c:legendPos val="r"/></c:legend>';
  const second =
    '<c:ser><c:idx val="1"/><c:order val="1"/><c:tx><c:v>S2</c:v></c:tx>' +
    `<c:val>${list([1, 2, 1, 2, 1])}</c:val></c:ser>`;
  const listed = (inSeries: string, legend = LEGEND, byLibreOffice = false) =>
    [...drawn(read(chartXml(inSeries, { legend, second })), byLibreOffice).labels]
      .filter((l) => /S1|S2|Mine/.test(l.text))
      .sort((a, b) => b.y - a.y)
      .map((l) => l.text);

  it('stands after all the series, and in LibreOffice after its own', () => {
    expect(listed(trend('linear', SAID))).toEqual(['S1', 'S2', 'Linear (S1)']);
    expect(listed(trend('linear', SAID), LEGEND, true)).toEqual(['S1', 'Linear (S1)', 'S2']);
  });

  it('is named by its author, or by its kind', () => {
    expect(listed(trend('linear', SAID, '<c:name>Mine</c:name>'))).toContain('Mine');
    expect(listed(trend('exp', SAID))).toContain('Expon. (S1)');
    expect(listed(trend('poly', `<c:order val="2"/>${SAID}`))).toContain('Poly. (S1)');
  });

  it('is left out by its place after the series', () => {
    const without = LEGEND.replace(
      '</c:legend>',
      '<c:legendEntry><c:idx val="2"/><c:delete val="1"/></c:legendEntry></c:legend>',
    );
    expect(listed(trend('linear', SAID), without)).toEqual(['S1', 'S2']);
  });

  it('has its letters asked for with the chart’s others', () => {
    const chart = read(
      chartXml(trend('linear', '<c:dispRSqr val="1"/><c:dispEq val="1"/>'), { legend: LEGEND }),
    );
    let all = '';
    forEachChartText(chart, (text) => (all += text));
    for (const letter of 'Linear (S1)yfR²=0123456789.+x') expect(all).toContain(letter);
  });
});

describe('how far an error bar reaches', () => {
  const at = (bars: Partial<ChartErrorBars>, idx = 0, plain = false): ReadonlyArray<number> => {
    const { from, to } = errorSpans(
      { ends: 'both', by: 'value', ...bars },
      VALUES,
      plain,
    )(idx, VALUES[idx]!);
    return [Number(from.toFixed(4)), Number(to.toFixed(4))];
  };

  it('is as Excel draws each kind', () => {
    expect(at({ value: 1 })).toEqual([2, 4]);
    expect(at({ by: 'percent', value: 20 }, 4)).toEqual([7.2, 10.8]);
    // Round the mean of all, 5.8, and the same for each.
    expect(at({ by: 'deviation', value: 1 })).toEqual([3.2116, 8.3884]);
    expect(at({ by: 'deviation', value: 1 }, 3)).toEqual(at({ by: 'deviation', value: 1 }));
    expect(at({ by: 'error' })).toEqual([1.8424, 4.1576]);
    expect(at({ by: 'custom', plus: [1, 2, 3, 4, 5], minus: [0.5] }, 1)).toEqual([4.5, 7]);
  });

  it('is one way only where it says so', () => {
    expect(at({ value: 1, ends: 'plus' })).toEqual([3, 4]);
    expect(at({ value: 1, ends: 'minus' })).toEqual([2, 3]);
  });

  it('is of the whole population in LibreOffice', () => {
    expect(at({ by: 'deviation', value: 1 }, 0, true)).toEqual([3.4848, 8.1152]);
  });
});

describe('error bars in a chart', () => {
  const bars = (kind: string, more = '', side = 'both', dir = ''): string =>
    `<c:errBars>${dir}<c:errBarType val="${side}"/><c:errValType val="${kind}"/>${more}${RULED}</c:errBars>`;
  const fixed = bars('fixedVal', '<c:noEndCap val="0"/><c:val val="1"/>');

  it('go through each point, with a stroke across each end', () => {
    const lines = redLines(drawn(read(chartXml(fixed))));
    expect(lines).toHaveLength(15);
    const upright = lines.filter((p) => p.points[0]![0] === p.points[1]![0]);
    const across = lines.filter((p) => p.points[0]![1] === p.points[1]![1]);
    expect([upright.length, across.length]).toEqual([5, 10]);
    expect(across[0]!.points[1]![0] - across[0]!.points[0]![0]).toBeCloseTo(4.5, 3);
  });

  it('have none across where the file says so, or on the side they do not go', () => {
    const uncapped = bars('fixedVal', '<c:noEndCap val="1"/><c:val val="1"/>');
    expect(redLines(drawn(read(chartXml(uncapped))))).toHaveLength(5);
    // LibreOffice does not read it.
    expect(redLines(drawn(read(chartXml(uncapped)), true))).toHaveLength(15);
    const up = bars('fixedVal', '<c:val val="1"/>', 'plus');
    expect(redLines(drawn(read(chartXml(up))))).toHaveLength(10);
  });

  it('widen the value axis in Excel, and are cut at the plot in LibreOffice', () => {
    const far = bars('fixedVal', '<c:val val="3"/>');
    expect(texts(drawn(read(chartXml(far))))).toContain('14');
    const plain = drawn(read(chartXml(far)), true);
    expect(texts(plain)).not.toContain('12');
    const top = plain.labels.find((l) => l.text === '10')!;
    const highest = Math.max(...redLines(plain).flatMap((p) => p.points.map(([, y]) => y)));
    expect(highest).toBeLessThan(top.y + 6);
  });

  it('stand in the middle of their bar, and lie along a lying one', () => {
    const scene = drawn(read(chartXml(fixed, { group: 'bar' })));
    const upright = redLines(scene).filter((p) => p.points[0]![0] === p.points[1]![0]);
    const bar = scene.rects.filter((r) => r.fillHex)[0]!;
    expect(upright[0]!.points[0]![0]).toBeCloseTo(bar.x + bar.w / 2, 3);
    const lying = drawn(
      read(
        chartXml(fixed, {
          group: 'bar',
          axes: AXES.replace('val="b"', 'val="x"')
            .replace('val="l"', 'val="b"')
            .replace('val="x"', 'val="l"'),
        }).replace('<c:barDir val="col"/>', '<c:barDir val="bar"/>'),
      ),
    );
    expect(redLines(lying).filter((p) => p.points[0]![1] === p.points[1]![1])).toHaveLength(5);
  });

  it('go along both axes of a scatter, and along the values only elsewhere', () => {
    const x = bars('fixedVal', '<c:val val="0.5"/>', 'both', '<c:errDir val="x"/>');
    const y = bars('fixedVal', '<c:val val="1"/>', 'both', '<c:errDir val="y"/>');
    const chart = read(chartXml(x + y, { group: 'scatter' }));
    expect(chart.series[0]!.errorBars!.map((b) => b.along)).toEqual(['x', undefined]);
    expect(redLines(drawn(chart))).toHaveLength(30);
    expect(read(chartXml(x)).series[0]!.errorBars![0]!.along).toBeUndefined();
  });
});

describe('a copy of the chart', () => {
  const inSeries =
    `<c:trendline><c:name>Mine</c:name>${RULED}<c:trendlineType val="poly"/><c:order val="3"/>` +
    '<c:forward val="1"/><c:backward val="0.5"/><c:intercept val="2"/><c:dispRSqr val="1"/><c:dispEq val="0"/>' +
    '<c:trendlineLbl><c:layout><c:manualLayout><c:x val="-0.1"/><c:y val="0.05"/></c:manualLayout></c:layout>' +
    '<c:numFmt formatCode="0.00" sourceLinked="0"/></c:trendlineLbl></c:trendline>' +
    '<c:trendline><c:trendlineType val="movingAvg"/><c:period val="3"/></c:trendline>' +
    `<c:errBars><c:errBarType val="both"/><c:errValType val="cust"/><c:noEndCap val="1"/><c:plus>${list([1, 2, 3, 4, 5])}</c:plus>` +
    `<c:minus>${list([1])}</c:minus>${RULED}</c:errBars>`;

  it('keeps them, in the schema’s order', () => {
    for (const group of ['line', 'bar', 'scatter']) {
      const chart = read(chartXml(inSeries, { group }));
      const xml = chartSpaceXml(chart);
      expect(chartFaults(xml)).toEqual([]);
      const [was, is] = [chart.series[0]!, read(xml).series[0]!];
      expect(is.trendlines).toEqual(was.trendlines);
      expect(is.errorBars).toEqual(was.errorBars);
      expect(was.trendlines).toHaveLength(2);
      expect(was.errorBars![0]).toMatchObject({ plus: [1, 2, 3, 4, 5], minus: [1], noCap: true });
    }
  });

  it('says its direction only where Office writes one', () => {
    const dirOf = (group: string): boolean =>
      chartSpaceXml(read(chartXml(inSeries, { group }))).includes('c:errDir');
    expect([dirOf('line'), dirOf('scatter'), dirOf('bar')]).toEqual([true, true, false]);
  });
});

describe('the curves and the error bars of an .xls', () => {
  const u16 = (...ns: ReadonlyArray<number>): Array<number> =>
    ns.flatMap((n) => [n & 0xff, (n >> 8) & 0xff]);
  const f64 = (n: number): Array<number> => [...new Uint8Array(new Float64Array([n]).buffer)];
  const NIL = Array.from({ length: 8 }, () => 0xff);
  const block = (head: Uint8Array, body: ReadonlyArray<Uint8Array>): Array<Uint8Array> => [
    head,
    rec(0x1033, new Uint8Array(0)),
    ...body,
    rec(0x1034, new Uint8Array(0)),
  ];
  /** Cells of a column: ptgArea. */
  const link = (id: number, col: number, isRange = true): Uint8Array => {
    const formula = [0x3b, ...u16(0, 0, 4, col, col)];
    return rec(
      0x1051,
      Uint8Array.from(
        isRange
          ? [id, 2, ...u16(0, 0), ...u16(formula.length), ...formula]
          : [id, 1, ...u16(0, 0, 0)],
      ),
    );
  };
  const line = (yi: number): ReadonlyArray<Uint8Array> =>
    block(rec(0x1006, Uint8Array.from(u16(0xffff, yi, 0, 0))), [
      rec(0x1007, Uint8Array.from([0xff, 0, 0, 0, ...u16(0, 0, 0, 0x4d)])),
    ]);
  const standing = (yi: number, own: Uint8Array, more: ReadonlyArray<Uint8Array> = []) =>
    block(rec(0x1003, new Uint8Array(12)), [
      ...more,
      ...line(yi),
      rec(0x104a, Uint8Array.from(u16(1))),
      own,
    ]);
  const auxTrend = (
    [regt, order, eq, rSq]: ReadonlyArray<number>,
    { intercept = NIL, ahead = 0, back = 0 } = {},
  ) =>
    rec(
      0x104b,
      Uint8Array.from([regt!, order!, ...intercept, eq!, rSq!, ...f64(ahead), ...f64(back)]),
    );
  const auxError = (sertm: number, ebsrc: number, value: number, cap = 1) =>
    rec(0x105b, Uint8Array.from([sertm, ebsrc, cap, 1, ...f64(value), ...u16(5)]));
  const read97 = (
    aux: ReadonlyArray<Uint8Array>,
    texts: ReadonlyArray<Uint8Array> = [],
    kind = 0x1018,
  ): Chart => {
    const records = block(rec(0x1002, new Uint8Array(16)), [
      ...block(rec(0x1003, new Uint8Array(12)), [link(1, 0), rec(0x1045, Uint8Array.from(u16(0)))]),
      ...aux,
      ...block(rec(0x1041, new Uint8Array(18)), [
        ...block(rec(0x1014, new Uint8Array(20)), [rec(kind, new Uint8Array(6))]),
      ]),
      ...texts,
    ]).map((r) => ({ type: r[0]! | (r[1]! << 8), data: r.subarray(4) }));
    const cells = [0, 1].flatMap((column) =>
      VALUES.map((v, row) => ({
        row,
        column,
        type: 'n' as const,
        rawValue: String(column === 0 ? v : row + 1),
      })),
    );
    return parseBiffChart(records, { cells }, [])!;
  };
  const RED_LINE = { colorHex: RED, widthPt: 1 };

  it('are what its SerAuxTrend says', () => {
    const chart = read97([
      ...standing(1, auxTrend([0, 1, 1, 1], { ahead: 1, back: 0.5 })),
      ...standing(2, auxTrend([0, 3, 0, 0], { intercept: f64(2) })),
      ...standing(3, auxTrend([4, 2, 1, 1])),
    ]);
    expect(chart.series).toHaveLength(1);
    expect(chart.undrawn).toBeUndefined();
    expect(chart.series[0]!.trendlines).toMatchObject([
      {
        kind: 'linear',
        forward: 1,
        backward: 0.5,
        showsEquation: true,
        showsRSquared: true,
        line: RED_LINE,
      },
      { kind: 'poly', order: 3, intercept: 2, line: RED_LINE },
      { kind: 'movingAvg', period: 2, line: RED_LINE },
    ]);
    expect(chart.series[0]!.trendlines![0]!.intercept).toBeUndefined();
    expect(chart.series[0]!.trendlines![2]!.showsEquation).toBeUndefined();
    expect(redLines(drawn(chart)).length).toBeGreaterThan(2);
  });

  it('have the name and the words their author gave them', () => {
    const words = (text: string): Uint8Array =>
      rec(
        0x100d,
        Uint8Array.from([0, 0, text.length, 0, ...[...text].map((c) => c.charCodeAt(0))]),
      );
    const chart = read97(
      standing(1, auxTrend([0, 1, 1, 0]), [link(0, 0, false), words('Mine')]),
      block(rec(0x1025, new Uint8Array(32)), [
        words('Own words'),
        rec(0x1027, Uint8Array.from(u16(4, 1, 0xffff))),
      ]),
    );
    expect(chart.series[0]!.trendlines![0]).toMatchObject({
      name: 'Mine',
      label: { text: 'Own words' },
    });
    expect(texts(drawn(chart))).toContain('Own words');
  });

  it('are what its SerAuxErrBars say, both sides one', () => {
    const chart = read97([
      ...standing(1, auxError(3, 2, 1)),
      ...standing(2, auxError(4, 2, 1)),
      ...standing(3, auxError(3, 1, 20, 0)),
    ]);
    expect(chart.series).toHaveLength(1);
    expect(chart.series[0]!.errorBars).toEqual([
      { ends: 'both', by: 'value', value: 1, line: RED_LINE },
      { ends: 'plus', by: 'percent', value: 20, noCap: true, line: RED_LINE },
    ]);
  });

  it('take their own amounts from their cells', () => {
    const [plus, minus] = [3, 4].map((sertm, i) =>
      standing(i + 1, auxError(sertm, 4, 0), [link(1, 1)]),
    );
    const { errorBars } = read97([...plus!, ...minus!]).series[0]!;
    expect(errorBars).toHaveLength(1);
    expect(errorBars![0]).toMatchObject({
      ends: 'both',
      by: 'custom',
      plus: [1, 2, 3, 4, 5],
      minus: [1, 2, 3, 4, 5],
    });
  });
});
