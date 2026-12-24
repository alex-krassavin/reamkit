// §21.2.2.49 c:dLbls — what a data label says and where it stands, on every kind of
// chart. The places are Excel for Mac's, from its prints of our probes ch21, ch23 and
// ch25: Calibri in 10 and 14 pt.

import { describe, expect, it } from 'vitest';

import type { Chart } from '@/core/document-model';
import type { ChartLabel, ChartScene } from '@/core/drawingml/chart-geometry';
import { buildChartScene } from '@/core/drawingml/chart-geometry';
import { chartSpaceXml } from '@/core/drawingml/chart-serializer';
import { chartTextStylesOf, forEachChartText } from '@/core/drawingml/chart-strings';
import { defaultColorResolver } from '@/core/drawingml/colors';
import { parseChart } from '@/core/drawingml/chart-parser';

const NS =
  'xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" ' +
  'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"';
const C15 = 'xmlns:c15="http://schemas.microsoft.com/office/drawing/2012/chart"';
const read = (xml: string): Chart =>
  parseChart(new TextEncoder().encode(xml), defaultColorResolver, undefined, {})!;

const width = (t: string, sizePt = 10): number => t.length * sizePt * 0.5;
const SIZE = [400, 200] as const;
const sceneOf = (chart: Chart): ChartScene => buildChartScene(chart, ...SIZE, width)!;

type Shows = Partial<Record<'Val' | 'CatName' | 'SerName' | 'Percent', 0 | 1>>;
const shows = (flags: Shows): string =>
  '<c:showLegendKey val="0"/>' +
  (['Val', 'CatName', 'SerName', 'Percent'] as const)
    .map((k) => `<c:show${k} val="${flags[k] ?? 0}"/>`)
    .join('');
const at = (x: number, y: number): string =>
  `<c:layout><c:manualLayout><c:x val="${x}"/><c:y val="${y}"/></c:manualLayout></c:layout>`;
const rich = (paragraphs: string): string =>
  `<c:tx><c:rich><a:bodyPr/>${paragraphs}</c:rich></c:tx>`;
const run = (text: string, rPr = ''): string => `<a:r>${rPr}<a:t>${text}</a:t></a:r>`;
const field = (type: string): string =>
  `<a:fld id="{0}" type="${type}"><a:t>[${type}]</a:t></a:fld>`;
const own = (idx: number, rest: string): string => `<c:dLbl><c:idx val="${idx}"/>${rest}</c:dLbl>`;
const colored = (hex: string): string =>
  `<c:txPr><a:bodyPr/><a:p><a:pPr><a:defRPr><a:solidFill><a:srgbClr val="${hex}"/></a:solidFill>` +
  '</a:defRPr></a:pPr></a:p></c:txPr>';

interface Series {
  readonly name?: string;
  readonly values: ReadonlyArray<number>;
  /** What stands in its `c:dLbls`, if it has one. */
  readonly labels?: string;
  readonly more?: string;
}
const points = (tag: string, values: ReadonlyArray<number | string>): string =>
  `<c:${tag}><c:${tag === 'cat' ? 'str' : 'num'}Lit><c:ptCount val="${values.length}"/>` +
  `${values.map((v, i) => `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`).join('')}` +
  `</c:${tag === 'cat' ? 'str' : 'num'}Lit></c:${tag}>`;
const seriesXml = ({ name = 'One', values, labels, more = '' }: Series, k: number, xy = false) =>
  `<c:ser><c:idx val="${k}"/><c:order val="${k}"/><c:tx><c:v>${name}</c:v></c:tx>` +
  (xy ? '' : '<c:invertIfNegative val="0"/>') +
  (labels === undefined ? '' : `<c:dLbls>${labels}</c:dLbls>`) +
  (xy
    ? points(
        'xVal',
        values.map((_, i) => i + 0.5),
      ) + points('yVal', values)
    : points(
        'cat',
        values.map((_, i) => `C${i}`),
      ) + points('val', values)) +
  `${more}</c:ser>`;
const AXES =
  '<c:catAx><c:axId val="1"/><c:delete val="0"/><c:axPos val="b"/><c:crossAx val="2"/></c:catAx>' +
  '<c:valAx><c:axId val="2"/><c:delete val="0"/><c:axPos val="l"/><c:crossAx val="1"/></c:valAx>';
const group = (kind: string, head: string, series: ReadonlyArray<Series>, first = 0): string =>
  `<c:${kind}>${head}<c:varyColors val="0"/>${series.map((s, k) => seriesXml(s, first + k, kind === 'scatterChart')).join('')}` +
  `<c:axId val="1"/><c:axId val="2"/></c:${kind}>`;
const chartOf = (...groups: ReadonlyArray<string>): Chart =>
  read(
    `<c:chartSpace ${NS}><c:chart><c:plotArea>${groups.join('')}${AXES}</c:plotArea></c:chart></c:chartSpace>`,
  );
const COLUMN = '<c:barDir val="col"/><c:grouping val="clustered"/>';
const STACK = '<c:barDir val="col"/><c:grouping val="stacked"/><c:overlap val="100"/>';
const columns = (...series: ReadonlyArray<Series>): Chart =>
  chartOf(group('barChart', COLUMN, series));

const find = (scene: ChartScene, text: string): ChartLabel =>
  scene.labels.find((l) => l.text === text)!;
const VALUE = shows({ Val: 1 });
/** The filled rects of the first series, in the order of its points. */
const barsOf = (scene: ChartScene) => scene.rects.filter((r) => r.fillHex === '4472C4');

describe('a data label stands where Excel sets it', () => {
  const sized = (pt: number): string =>
    `<c:txPr><a:bodyPr/><a:p><a:pPr><a:defRPr sz="${pt * 100}"/></a:pPr></a:p></c:txPr>`;
  /** What stands on a side of its point, of a line's or a scatter's. */
  const beside = (pos: string, marker = '', kind = 'lineChart'): readonly [number, number] => {
    const joined = kind === 'lineChart' ? '' : '<c:scatterStyle val="lineMarker"/>';
    const labels = `<c:dLblPos val="${pos}"/>${VALUE}`;
    const scene = sceneOf(chartOf(group(kind, joined + marker, [{ values: [3, 41, 17], labels }])));
    const [x, y] = scene.polylines.find((p) => p.strokeHex === '4472C4')!.points[1]!;
    const label = find(scene, '41');
    return [startOf(label) - x, label.y - y];
  };
  const startOf = (l: ChartLabel): number => {
    const w = width(l.text, l.sizePt);
    return l.x - (l.align === 'center' ? w / 2 : l.align === 'right' ? w : 0);
  };

  it('has its baseline 6.7 pt over its column, 8.5 in 14 pt, and 14.5 under one below zero', () => {
    const scene = sceneOf(columns({ values: [41, -23], labels: VALUE }));
    const [up, down] = barsOf(scene);
    const over = find(scene, '41');
    expect(over.align).toBe('center');
    expect(over.x).toBeCloseTo(up!.x + up!.w / 2, 5);
    expect(over.y - (up!.y + up!.h)).toBeCloseTo(6.66, 2);
    expect(down!.y - find(scene, '-23').y).toBeCloseTo(14.45, 2);
    // Excel's of our probe ch25 (red14) is 8.57 over.
    const large = sceneOf(columns({ values: [41, -23], labels: sized(14) + VALUE }));
    const [high] = barsOf(large);
    expect(find(large, '41').y - (high!.y + high!.h)).toBeCloseTo(8.54, 2);
  });

  it('begins 5.5 pt past the end of a lying bar, and ends as far inside it', () => {
    const LYING = '<c:barDir val="bar"/><c:grouping val="clustered"/>';
    const end = (labels: string): number => {
      const scene = sceneOf(chartOf(group('barChart', LYING, [{ values: [41, 23], labels }])));
      const bar = scene.rects.find((r) => r.fillHex === '4472C4')!;
      return startOf(find(scene, '41')) - (bar.x + bar.w);
    };
    expect(end(VALUE)).toBeCloseTo(5.5, 5);
    expect(end(`<c:dLblPos val="inEnd"/>${VALUE}`)).toBeCloseTo(-5.5 - width('41'), 5);
  });

  it('is so far off its point as its marker reaches, and as one of 5 pt where it has none', () => {
    const [right, drop] = beside('r');
    expect(right).toBeCloseTo(8, 5);
    expect(drop).toBeCloseTo(-3.9, 2);
    expect(beside('l')[0]).toBeCloseTo(-8 - width('41'), 5);
    expect(beside('t')[1]).toBeCloseTo(9.16, 2);
    expect(beside('b')[1]).toBeCloseTo(-16.95, 2);
    // An automatic one on a line of 1.5 pt is 6 pt wide: 8.5 off in our probe ch25.
    expect(beside('r', '<c:marker val="1"/>')[0]).toBeCloseTo(8.5, 5);
    expect(beside('r', '', 'scatterChart')[0]).toBeCloseTo(8.5, 5);
  });

  it('is as wide as its letters are in whole points, and begins at its left', () => {
    // Letters of 5.07 pt, as Calibri's digits are in 10: a box of 6, the digit 3 off its middle.
    const narrow = (t: string, pt = 10): number => t.length * pt * 0.507;
    const chart = columns({ values: [4, 38], labels: VALUE });
    const scene = buildChartScene(chart, ...SIZE, narrow)!;
    const [one, two] = barsOf(scene);
    const from = (text: string, bar: { x: number; w: number }): number => {
      const l = scene.labels.filter((label) => label.text === text).at(-1)!;
      return l.x - narrow(text) / 2 - (bar.x + bar.w / 2);
    };
    expect(from('4', one!)).toBeCloseTo(-3, 5);
    expect(from('38', two!)).toBeCloseTo(-5, 5);
  });

  it('stands in the middle of a stacked column and of an area', () => {
    const stack = sceneOf(
      chartOf(
        group('barChart', STACK, [{ values: [40] }, { name: 'Two', values: [31], labels: VALUE }]),
      ),
    );
    const bar = stack.rects.find((r) => r.fillHex === 'ED7D31')!;
    expect(find(stack, '31').y).toBeCloseTo(bar.y + bar.h / 2 - 3.9, 2);
    // The first has none of its own.
    expect(stack.labels.filter((l) => l.text === '40' && l.align === 'center')).toEqual([]);

    const area = sceneOf(chartOf(group('areaChart', '', [{ values: [41, 41], labels: VALUE }])));
    const ys = area.polygons![0]!.points.map((p) => p[1]);
    const middle = (Math.min(...ys) + Math.max(...ys)) / 2;
    expect(area.labels.filter((l) => l.text === '41').map((l) => l.y + 3.9)).toEqual([
      expect.closeTo(middle, 2),
      expect.closeTo(middle, 2),
    ]);
  });

  it('stands on the side of its point its position names', () => {
    const y = (pos: string, values: ReadonlyArray<number>, kind = 'barChart'): number => {
      const labels = `<c:dLblPos val="${pos}"/>${VALUE}`;
      const scene = sceneOf(
        chartOf(group(kind, kind === 'barChart' ? COLUMN : '', [{ values, labels }])),
      );
      return find(scene, String(values[0])).y;
    };
    const values = [41, 13];
    const bar = barsOf(sceneOf(columns({ values })))[0]!;
    expect(y('inEnd', values)).toBeLessThan(bar.y + bar.h);
    expect(y('inEnd', values)).toBeGreaterThan(y('ctr', values));
    expect(y('ctr', values)).toBeCloseTo(bar.y + bar.h / 2 - 3.9, 2);
    expect(y('inBase', values)).toBeGreaterThan(bar.y);
    expect(y('inBase', values)).toBeLessThan(y('ctr', values));
    expect(y('t', values, 'lineChart')).toBeGreaterThan(y('r', values, 'lineChart'));
    expect(y('b', values, 'lineChart')).toBeLessThan(y('r', values, 'lineChart'));
  });
});

describe('a data label says what its author has it say', () => {
  const words = (chart: Chart): Array<string> =>
    sceneOf(chart)
      .labels.filter((l) => l.colorHex === 'C00000')
      .map((l) => l.text);
  const RED = colored('C00000');

  it('names its series and its category beside its value, over as many lines as it breaks into', () => {
    const labels = `${RED}${shows({ Val: 1, CatName: 1, SerName: 1 })}<c:separator>\n</c:separator>`;
    const scene = sceneOf(chartOf(group('lineChart', '', [{ values: [3, 41], labels }])));
    const [one, two, three] = scene.labels.filter((l) => l.colorHex === 'C00000').slice(3);
    expect([one!.text, two!.text, three!.text]).toEqual(['One', 'C1', '41']);
    // Each a whole number of points under the one before, in the middle of the widest.
    expect(one!.y - two!.y).toBeCloseTo(12, 5);
    expect(two!.y - three!.y).toBeCloseTo(12, 5);
    expect(new Set([one!, two!, three!].map((l) => l.align))).toEqual(new Set(['center']));
  });

  it('fills in its fields, and takes the cells its series names for its labels', () => {
    const range =
      `<c:extLst><c:ext uri="{02D57815-91ED-43cb-92C2-25804820EDAC}" ${C15}><c15:datalabelsRange>` +
      '<c15:dlblRangeCache><c:ptCount val="3"/><c:pt idx="1"><c:v>19.8%</c:v></c:pt>' +
      '</c15:dlblRangeCache></c15:datalabelsRange></c:ext></c:extLst>';
    const labels =
      own(0, rich(`<a:p>${field('VALUE')}${run('B')}</a:p>`)) +
      own(1, rich(`<a:p>${field('CELLRANGE')}</a:p>`)) +
      own(2, rich(`<a:p>${field('CELLRANGE')}</a:p>`)) +
      RED +
      shows({});
    // The third names an empty cell, and says nothing.
    expect(words(columns({ values: [70, 5, 6], labels, more: range }))).toEqual(['70B', '19.8%']);
  });

  it('is not there where its author deleted it', () => {
    const labels = own(1, '<c:delete val="1"/>') + RED + VALUE;
    expect(words(columns({ values: [70, 5, 6], labels }))).toEqual(['70', '6']);
  });

  it('is there for one point alone, where only that one shows anything', () => {
    const labels = own(2, RED + shows({ SerName: 1, Val: 1 })) + shows({});
    expect(words(chartOf(group('lineChart', '', [{ values: [7, 5, 6], labels }])))).toEqual([
      'One, 6',
    ]);
  });

  it('is there for the series that has labels, on whatever it is drawn as', () => {
    const chart = chartOf(
      group('barChart', COLUMN, [{ values: [70, 5] }]),
      group('lineChart', '', [{ name: 'Two', values: [31, 32], labels: RED + VALUE }], 1),
    );
    expect(words(chart)).toEqual(['31', '32']);
  });

  it('is in its own colour, over its series’', () => {
    const blue = '<a:rPr sz="1800"><a:solidFill><a:srgbClr val="0000C0"/></a:solidFill></a:rPr>';
    const labels = own(0, rich(`<a:p>${run('most', blue)}</a:p>`)) + RED + VALUE;
    const scene = sceneOf(columns({ values: [70, 5] }, { name: 'Two', values: [31, 32], labels }));
    expect(find(scene, 'most')).toMatchObject({ colorHex: '0000C0', sizePt: 18 });
    expect(find(scene, '32')).toMatchObject({ colorHex: 'C00000' });
  });
});

describe('a data label its author moved', () => {
  const LINES =
    `<c:extLst><c:ext uri="{CE6537A1-D6FC-4f65-9D91-7224C49458BB}" ${C15}>` +
    '<c15:showLeaderLines val="1"/><c15:leaderLines><c:spPr><a:ln w="19050"><a:solidFill>' +
    '<a:srgbClr val="FF0000"/></a:solidFill></a:ln></c:spPr></c15:leaderLines></c:ext></c:extLst>';
  const moved = (lines = ''): Chart =>
    chartOf(
      group('lineChart', '', [
        { values: [3, 41, 17], labels: own(1, at(0.1, 0.25) + VALUE) + VALUE + lines },
      ]),
    );
  const still = find(
    sceneOf(chartOf(group('lineChart', '', [{ values: [3, 41, 17], labels: VALUE }]))),
    '41',
  );

  it('stands as far from its place as the file says, and is tied to its point by the line it states', () => {
    const scene = sceneOf(moved(LINES));
    const label = find(scene, '41');
    expect(label.x - still.x).toBeCloseTo(40, 5);
    expect(still.y - label.y).toBeCloseTo(50, 5);
    const line = scene.polylines.find((p) => p.strokeHex === 'FF0000')!;
    expect(line.widthPt).toBeCloseTo(1.5, 5);
    // From the point, which its label stood 8 pt off, to the label's near corner.
    expect(line.points[0]![0]).toBeCloseTo(still.x - 8, 5);
    expect(line.points[1]![0]).toBeCloseTo(label.x - 1.35, 0);
    // The others stand at their points and need none.
    expect(scene.polylines.filter((p) => p.strokeHex === 'FF0000')).toHaveLength(1);
  });

  it('is tied to nothing where its series asks for no such lines', () => {
    expect(sceneOf(moved()).polylines).toHaveLength(sceneOf(moved(LINES)).polylines.length - 1);
  });
});

describe('the labels of a chart are written as they were read', () => {
  const again = (chart: Chart): Chart => read(chartSpaceXml(chart));

  it('with their words, their places, their lines and what each shows', () => {
    const labels =
      own(0, '<c:delete val="1"/>') +
      own(1, at(0.1, 0.25) + rich(`<a:p>${run('north')}</a:p><a:p>${run('south')}</a:p>`) + VALUE) +
      own(2, colored('00C000') + shows({ CatName: 1 })) +
      colored('C00000') +
      '<c:dLblPos val="t"/>' +
      VALUE;
    const chart = chartOf(
      group('barChart', COLUMN, [{ values: [70, 5, 9, 2] }]),
      group('lineChart', '', [{ name: 'Two', values: [31, 32, 33, 34], labels }], 1),
    );
    const { labels: before } = sceneOf(chart);
    expect(before.map((l) => l.text)).toEqual(
      expect.arrayContaining(['north', 'south', 'C2', '34']),
    );
    expect(sceneOf(again(chart)).labels).toEqual(before);
  });

  it('and one with words of its own shows something, or it might not be drawn', () => {
    const labels = own(0, rich(`<a:p>${run('most')}</a:p>`) + shows({})) + shows({});
    const xml = chartSpaceXml(columns({ values: [70, 5], labels }));
    const label = /<c:dLbl>.*?<\/c:dLbl>/su.exec(xml)![0];
    expect(label).toContain('<a:t>most</a:t>');
    expect(label).toContain('<c:showVal val="1"/>');
  });
});

describe('a data label is held inside its chart', () => {
  const long = '<c:showLegendKey val="0"/>' + shows({ Val: 1, CatName: 1, SerName: 1 });
  const line = (byLibreOffice: boolean): ChartScene =>
    buildChartScene(
      chartOf(group('lineChart', '', [{ name: 'A long name', values: [3, 41], labels: long }])),
      ...SIZE,
      width,
      { byLibreOffice },
    )!;
  const text = 'A long name, C1, 41';
  const end = (scene: ChartScene): number => find(scene, text).x + width(text);

  it('its box and half a point from the edge, as Excel has the last label of our probe ch21', () => {
    expect(SIZE[0] - end(line(false))).toBeCloseTo(3.5, 5);
    // The first stands where it would.
    const first = 'A long name, C0, 3';
    const [x] = line(false).polylines.find((p) => p.strokeHex === '4472C4')!.points[0]!;
    expect(find(line(false), first).x - x).toBeCloseTo(8, 5);
  });

  it('but in LibreOffice, which lets it out', () => {
    expect(end(line(true))).toBeGreaterThan(SIZE[0]);
  });

  it('upwards too, where its axis ends at its value', () => {
    const tall = `<c:txPr><a:bodyPr/><a:p><a:pPr><a:defRPr sz="3000"/></a:pPr></a:p></c:txPr>${VALUE}`;
    const { y } = find(sceneOf(columns({ values: [40], labels: tall })), '40');
    // The ascent of 30 pt: 0.9707 of it.
    expect(y + 29.12).toBeLessThanOrEqual(SIZE[1] - 2 + 0.01);
  });
});

describe('a data label is turned as its author has it', () => {
  const turned = (deg: number): string =>
    `<c:txPr><a:bodyPr rot="${deg * 60_000}" vert="horz"/><a:p><a:pPr><a:defRPr/></a:pPr></a:p></c:txPr>`;
  const UP = turned(-90) + VALUE;
  // A line of 10 pt: 10 over its baseline and 2.207 under it.
  const HALF_LINE = 12.207 / 2;

  it('standing as far over its column as a level one beside its bar, and in the middle of it', () => {
    const scene = sceneOf(columns({ values: [41, -23], labels: UP }));
    const [up, down] = barsOf(scene);
    const over = find(scene, '41');
    expect(over.rotationDeg).toBe(90);
    // Read upward, it is centred on its baseline's own middle…
    expect(over.y - width('41') / 2 - (up!.y + up!.h)).toBeCloseTo(5.5, 2);
    // …and its line on the column's.
    expect(over.x - 10 + HALF_LINE).toBeCloseTo(up!.x + up!.w / 2, 5);
    const under = find(scene, '-23');
    // Three letters of 5 pt have a box of 16, and begin at the lower end of it.
    expect(down!.y - (under.y + width('-23') / 2)).toBeCloseTo(6.5, 2);
  });

  it('beside a point no further from it than a level one', () => {
    const [level, up] = [VALUE, UP].map((labels) =>
      find(sceneOf(chartOf(group('lineChart', '', [{ values: [3, 41], labels }]))), '41'),
    );
    expect(up!.rotationDeg).toBe(90);
    // The upper side of its line is towards the point now, and a point less is kept clear of it.
    expect(up!.x - 10 - level!.x).toBeCloseTo(1.95 - 3, 5);
  });

  it('clockwise, and by any angle in between', () => {
    const angle = (deg: number) =>
      find(sceneOf(columns({ values: [41], labels: turned(deg) + VALUE })), '41').rotationDeg;
    expect([90, 30, -45, 0].map(angle)).toEqual([-90, -30, 45, undefined]);
  });

  it('in and round a pie, clear of its slices', () => {
    interface Of {
      readonly values: ReadonlyArray<number>;
      readonly labels: string;
      readonly byLibreOffice?: boolean;
    }
    const pie = ({ values, labels, byLibreOffice = false }: Of): ChartScene => {
      const series = seriesXml({ values, labels }, 0);
      const chart = read(
        `<c:chartSpace ${NS}><c:chart><c:plotArea><c:pieChart><c:varyColors val="1"/>` +
          `${series}</c:pieChart></c:plotArea></c:chart></c:chartSpace>`,
      );
      return buildChartScene(chart, ...SIZE, width, { byLibreOffice })!;
    };
    const values = [200, 600, 200];
    const inside = pie({ values, labels: `${turned(-90)}<c:dLblPos val="ctr"/>${VALUE}` });
    expect(inside.labels.filter((l) => l.rotationDeg === 90)).toHaveLength(3);
    const out = `<c:dLblPos val="outEnd"/>${VALUE}`;
    const scene = pie({ values, labels: turned(-90) + out });
    const { cy, r } = scene.wedges[0]!;
    // The one under the pie is as high now as it was wide.
    expect(find(scene, '600').y + width('600') / 2).toBeLessThan(cy - r);
    const long = values.map((v) => v * 100);
    const radius = (labels: string): number =>
      pie({ values: long, labels, byLibreOffice: true }).wedges[0]!.r;
    expect(radius(turned(-90) + out)).toBeLessThan(radius(out));
  });

  it('for one point alone, typed or not, and level again among turned ones', () => {
    const typed = `<c:tx><c:rich><a:bodyPr rot="-2700000"/><a:p>${run('most')}</a:p></c:rich></c:tx>`;
    const labels = own(0, typed + VALUE) + own(2, turned(0) + VALUE) + UP;
    const chart = columns({ values: [70, 5, 6], labels });
    const angles = (c: Chart) =>
      ['most', '5', '6'].map((t) => {
        const found = sceneOf(c).labels.filter((l) => l.text === t && l.align === 'center');
        return found.map((l) => l.rotationDeg);
      });
    expect(angles(chart)).toEqual([[45], [90], [undefined]]);
    const copied = chartSpaceXml(chart);
    expect(angles(read(copied))).toEqual([[45], [90], [undefined]]);
    expect(copied).toContain('<a:bodyPr rot="-5400000" vert="horz"/>');
  });

  it('for a series of its own among turned ones, in its copy too', () => {
    const level = { name: 'Two', values: [31], labels: turned(0) + VALUE };
    const chart = columns({ values: [41], labels: UP }, level);
    for (const c of [chart, read(chartSpaceXml(chart))]) {
      const scene = sceneOf(c);
      expect(find(scene, '41').rotationDeg).toBe(90);
      expect(find(scene, '31').rotationDeg).toBeUndefined();
    }
  });
});

it('every word a label may print is handed on for its font, in every style labels have', () => {
  const labels = own(1, `${colored('00C000')}${shows({ SerName: 1 })}`) + shows({});
  const chart = columns({ name: 'Ряд', values: [70, 5], labels });
  const seen: Array<string> = [];
  forEachChartText({ ...chart, hasLegend: false }, (text) => seen.push(text));
  expect(seen).toContain('Ряд');
  expect(chartTextStylesOf(chart).map((s) => s.colorHex)).toContain('00C000');
});
