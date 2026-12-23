// §21.2.2.54 `c:dTable` — the table of its values under a chart's plot.
// The measures are of Excel for Mac 16.118's print of our probe ch7b, in charts of
// 250 by 220 pt with text of 10 pt.

import { describe, expect, it } from 'vitest';

import type { Chart } from '@/core/document-model';
import type { ChartScene } from '@/core/drawingml/chart-geometry';
import { buildChartScene } from '@/core/drawingml/chart-geometry';
import { parseChart } from '@/core/drawingml/chart-parser';
import { chartSpaceXml } from '@/core/drawingml/chart-serializer';
import { forEachChartText } from '@/core/drawingml/chart-strings';
import { defaultColorResolver } from '@/core/drawingml/colors';

const NS =
  'xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"';
const LINE = 12.207;
const measure = (t: string, sizePt = 10): number => t.length * sizePt * 0.5;
const read = (xml: string): Chart =>
  parseChart(new TextEncoder().encode(xml), defaultColorResolver, undefined, {})!;

const NAMES = ['a', 'b', 'c', 'd', 'e'];
const FIRST = [3, 5, 4, 8, 9];
const SECOND = [2, 1, 4, 3, 5];
const points = (values: ReadonlyArray<number | string>): string =>
  `<c:ptCount val="${values.length}"/>` +
  values.map((v, k) => (v === '' ? '' : `<c:pt idx="${k}"><c:v>${v}</c:v></c:pt>`)).join('');
const series = (values: ReadonlyArray<number | string>, i: number, format = 'General'): string =>
  `<c:ser><c:idx val="${i}"/><c:order val="${i}"/><c:tx><c:v>S${i + 1}</c:v></c:tx>` +
  `<c:cat><c:strLit>${points(NAMES)}</c:strLit></c:cat>` +
  `<c:val><c:numLit><c:formatCode>${format}</c:formatCode>${points(values)}</c:numLit></c:val></c:ser>`;
const switches = (rows: number, columns: number, outline: number, keys: number): string =>
  `<c:showHorzBorder val="${rows}"/><c:showVertBorder val="${columns}"/>` +
  `<c:showOutline val="${outline}"/><c:showKeys val="${keys}"/>`;
const AXES =
  '<c:catAx><c:axId val="1"/><c:delete val="0"/><c:axPos val="b"/><c:majorTickMark val="out"/><c:crossAx val="2"/></c:catAx>' +
  '<c:valAx><c:axId val="2"/><c:delete val="0"/><c:axPos val="l"/><c:crossAx val="1"/></c:valAx>';
interface Ask {
  readonly table?: string;
  readonly tag?: string;
  readonly head?: string;
  readonly sers?: string;
  readonly axes?: string;
}
const BOTH = series(FIRST, 0) + series(SECOND, 1);
const spaceOf = ({ table, tag = 'barChart', head = '', sers = BOTH, axes = AXES }: Ask): string =>
  `<c:chartSpace ${NS}><c:chart><c:plotArea><c:${tag}>${head}${sers}<c:axId val="1"/><c:axId val="2"/></c:${tag}>` +
  `${axes}<c:dTable>${table ?? switches(1, 1, 1, 1)}</c:dTable></c:plotArea></c:chart></c:chartSpace>`;
const sceneOf = (ask: Ask = {}, byLibreOffice = false): ChartScene =>
  buildChartScene(read(spaceOf(ask)), 250, 220, measure, { byLibreOffice })!;

const wordsAt = ({ labels }: ChartScene, y: number): ReadonlyArray<string> =>
  labels
    .filter((l) => Math.abs(l.y - y) < 0.5)
    .sort((a, b) => a.x - b.x)
    .map((l) => l.text);
/** The rows of the table from its top: what stands on one line under the plot. */
const rowsOf = (scene: ChartScene, among: ReadonlyArray<string>): ReadonlyArray<string> => {
  const lines = [...new Set(scene.labels.map((l) => Math.round(l.y * 2) / 2))].sort(
    (a, b) => b - a,
  );
  return lines
    .map((y) => wordsAt(scene, y).join(' '))
    .filter((row) => among.some((s) => row.startsWith(s)));
};
const isRule = (line: ChartScene['polylines'][number]): boolean => line.strokeHex === '898989';

describe('the table under a chart', () => {
  it('names the categories in its head and has a row a series, its values under their columns', () => {
    const scene = sceneOf();
    expect(rowsOf(scene, ['a b', 'S1', 'S2'])).toEqual([
      'a b c d e',
      'S1 3 5 4 8 9',
      'S2 2 1 4 3 5',
    ]);
    const headX = scene.labels.filter((l) => NAMES.includes(l.text)).map((l) => l.x);
    const sevenX = scene.labels.find((l) => l.text === '8' && l.align === 'center')!.x;
    expect(headX).toHaveLength(5);
    expect(sevenX).toBeCloseTo(headX[3]!, 6);
  });

  it('hangs from the plot, five points over the foot of the chart, and leaves the axis no marks', () => {
    const { polylines } = sceneOf();
    const rules = polylines.filter(isRule);
    const ys = [
      ...new Set(rules.flatMap((r) => r.points.map(([, y]) => Number(y.toFixed(2))))),
    ].sort((a, b) => a - b);
    const row = LINE + 3.38;
    const wanted = [5, 5 + row, 5 + 2 * row, 5 + 2 * row + LINE + 3.18];
    expect(ys).toHaveLength(4);
    ys.forEach((y, i) => expect(y).toBeCloseTo(wanted[i]!, 1));
    // The names' column begins 17 pt from the edge, the values' end where the plot does.
    const xs = rules.flatMap((r) => r.points.map(([x]) => x));
    expect(Math.min(...xs)).toBeCloseTo(17, 1);
    expect(Math.max(...xs)).toBeCloseTo(239, 1);
    // The axis' line is there, and no short one under it.
    const marks = polylines.filter(
      (l) =>
        !isRule(l) &&
        l.points.every(([, y]) => y <= wanted[3]! + 0.01) &&
        l.points[0]![0] === l.points[1]![0],
    );
    expect(marks).toEqual([]);
  });

  it('has its rows ruled off, its columns and its outline each by a switch of its own', () => {
    const rulesOf = (table: string): number => sceneOf({ table }).polylines.filter(isRule).length;
    expect(rulesOf(switches(0, 0, 0, 1))).toBe(0);
    // Under the head and between two rows; before each of five columns.
    expect(rulesOf(switches(1, 0, 0, 1))).toBe(2);
    expect(rulesOf(switches(0, 1, 0, 1))).toBe(5);
    // Six sides: there is no cell over the names.
    expect(rulesOf(switches(0, 0, 1, 1))).toBe(6);
  });

  it('has the keys of its series beside their names where it is to', () => {
    const keysOf = (keys: number) =>
      sceneOf({ table: switches(1, 1, 1, keys) }).rects.filter((r) => r.w < 6 && r.w === r.h);
    expect(keysOf(0)).toHaveLength(0);
    const [first, second] = keysOf(1);
    expect(first!.x).toBeCloseTo(20.5, 1);
    expect(first!.w).toBeCloseTo(5.49, 1);
    expect(first!.fillHex).not.toBe(second!.fillHex);
  });

  it('lists standing stacks from the top, as Excel does and LibreOffice does not', () => {
    const head = '<c:barDir val="col"/><c:grouping val="stacked"/>';
    expect(rowsOf(sceneOf({ head }), ['S1', 'S2'])).toEqual(['S2 2 1 4 3 5', 'S1 3 5 4 8 9']);
    expect(rowsOf(sceneOf({ head }, true), ['S1', 'S2'])).toEqual(['S1 3 5 4 8 9', 'S2 2 1 4 3 5']);
  });

  it('stands apart under lying bars, whose axis keeps its names', () => {
    const scene = sceneOf({ head: '<c:barDir val="bar"/><c:grouping val="clustered"/>' });
    expect(rowsOf(scene, ['a b', 'S1', 'S2'])).toEqual([
      'a b c d e',
      'S2 2 1 4 3 5',
      'S1 3 5 4 8 9',
    ]);
    expect(scene.labels.filter((l) => l.text === 'a')).toHaveLength(2);
    const ys = scene.polylines.filter(isRule).flatMap((r) => r.points.map(([, y]) => y));
    expect(Math.min(...ys)).toBeCloseTo(11, 1);
    expect(Math.max(...ys)).toBeCloseTo(11 + 2 * (LINE + 3.38) + LINE, 1);
  });

  it('writes a value in the format of its cell, and leaves a blank one empty', () => {
    const sers = series([0.5, '', 0.25, 1, 0], 0, '0.0%');
    expect(rowsOf(sceneOf({ sers }), ['S1'])).toEqual(['S1 50.0% 25.0% 100.0% 0.0%']);
  });

  // Our probe ch16: 1 234 567 in a column of 26 pt stands as "1 234", 12.35% in one of 19 as "12.".
  it('cuts a value of another format after the characters its column holds, its row one line high', () => {
    // A character is 5 pt wide, and the format leaves room for a bracket.
    const wide = series([123456789012, 5, 4, 8, 9], 0, '#,##0_)');
    const sers = wide + series(SECOND, 1);
    const scene = sceneOf({ sers });
    const { x } = scene.labels.find((l) => l.text === 'a')!;
    const lines = scene.labels.filter((l) => l.x === x && l.text.length > 1);
    const columnPt = scene.labels.find((l) => l.text === 'b')!.x - x;
    expect(Math.floor(columnPt / 5)).toBe(5);
    expect(lines.map((l) => l.text)).toEqual(['123,4']);
    const top = ({ polylines }: ChartScene): number =>
      Math.max(...polylines.filter(isRule).flatMap((r) => r.points.map(([, y]) => y)));
    expect(top(scene)).toBeCloseTo(top(sceneOf()), 1);
    // LibreOffice's goes on in another line.
    const all = sceneOf({ sers }, true).labels.map((l) => l.text);
    expect(all).toEqual(expect.arrayContaining(['9,012']));
  });

  it('leaves the cell of a value that is not available empty', () => {
    const absent = BOTH.replace('<c:v>5</c:v>', '<c:v>#N/A</c:v>');
    for (const byLibreOffice of [false, true]) {
      const { labels } = sceneOf({ sers: absent }, byLibreOffice);
      expect(labels.some((l) => l.text.includes('#') || l.text.includes('N/A'))).toBe(false);
    }
  });

  // Excel for Mac's print of our probe ch15b: twelve columns of 16 pt.
  it('writes a General number in its shortest form where none fits, and shows its first line', () => {
    const sers = series([123456, 98765, 7, 1234567, 0.5, 140000, 1, 2, 3, 4, 5, 6], 0);
    const twelve = (byLibreOffice: boolean): ReadonlyArray<string> =>
      rowsOf(sceneOf({ sers }, byLibreOffice), ['S1']);
    expect(twelve(false)).toEqual(['S1 1E+ 987 7 1E+ 0.5 1E+ 1 2 3 4 5 6']);
    // LibreOffice's goes on in other lines.
    expect(twelve(true)).not.toEqual(twelve(false));
    // Its row stays one line high.
    const rules = (scene: ChartScene): ReadonlyArray<number> =>
      [...new Set(scene.polylines.filter(isRule).flatMap((l) => l.points.map(([, y]) => y)))].sort(
        (a, b) => a - b,
      );
    const [foot, over] = rules(sceneOf({ sers }));
    expect(over! - foot!).toBeCloseTo(LINE + 3.38, 1);
  });

  // The 32 headings of our probes ch15b and ch16 stand or break so.
  it('takes each letter of a heading for whole points, and leaves 1.4 of its column free', () => {
    const named = (name: string): string => BOTH.replaceAll('<c:v>a</c:v>', `<c:v>${name}</c:v>`);
    const heads = (name: string, widthPt: number): ReadonlyArray<string> => {
      const chart = read(spaceOf({ sers: named(name) }));
      const letters = (text: string, sizePt = 10): number =>
        [...text].reduce((sum, c) => sum + (c === 'x' ? widthPt : measure(c, sizePt)), 0);
      return buildChartScene(chart, 250, 220, letters)!
        .labels.filter((l) => /^x+$/.test(l.text))
        .map((l) => l.text);
    };
    // A column of 39.2 pt: seven of 5 and of 4.1 alike, and no eighth.
    expect(heads('xxxxxxx', 5)).toEqual(['xxxxxxx']);
    expect(heads('xxxxxxxx', 5)).toEqual(['xxxxxxx', 'x']);
    expect(heads('xxxxxxxx', 4.1)).toEqual(['xxxxxxx', 'x']);
    expect(heads('xxxxxxxx', 4)).toEqual(['xxxxxxxx']);
  });

  // Our probe ch16: names of 70 and 140 pt beside a chart of 250.
  it('gives the names of the series a third of the chart, and breaks a longer one', () => {
    const chart = read(spaceOf({}));
    const long = {
      ...chart,
      series: chart.series.map((s, i) => (i ? s : { ...s, name: 'A name that is rather long' })),
    };
    const { labels, polylines } = buildChartScene(long, 250, 220, measure)!;
    const names = labels.filter((l) => /^[A-Za-z ]{3,}$/.test(l.text));
    expect(names.map((l) => l.text)).toEqual(['A name that is', 'rather long']);
    // A shorter line stands in the middle of the longest.
    expect(names[1]!.x - names[0]!.x).toBeCloseTo((14 - 11) * 2.5, 1);
    const left = Math.min(...polylines.filter(isRule).flatMap((r) => r.points.map(([x]) => x)));
    const plot = Math.min(...labels.filter((l) => l.text === 'a').map((l) => l.x));
    const next = labels.find((l) => l.text === 'b')!.x;
    expect(plot - (next - plot) / 2 - left).toBeCloseTo(250 / 3, 1);
    // LibreOffice leaves it on one line.
    const lo = buildChartScene(long, 250, 220, measure, { byLibreOffice: true })!;
    expect(lo.labels.map((l) => l.text)).toContain('A name that is rather long');
  });

  // Measured at 10 and at 18 pt in our probe ch16: 23.65 and 40.17 for "S1".
  it('stands a key in the middle of a cell twice its width, whatever the size of the text', () => {
    const chart = read(spaceOf({}));
    const side = (sizePt: number): number => {
      const text = { ...chart.text, dataTable: { ...chart.text?.dataTable, sizePt } };
      const { polylines, labels } = buildChartScene({ ...chart, text }, 250, 220, measure)!;
      const left = Math.min(...polylines.filter(isRule).flatMap((r) => r.points.map(([x]) => x)));
      const [a, b] = ['a', 'b'].map((name) => labels.find((l) => l.text === name)!.x);
      return a! - (b! - a!) / 2 - left;
    };
    const key = (sizePt: number): number => 0.45 * 1.2207 * sizePt;
    for (const size of [10, 18])
      expect(side(size)).toBeCloseTo(measure('S1', size) + 2 * key(size) + 3, 1);
  });

  // Ten steps on 118 pt in 10 pt text, where a chart without a table takes five of two.
  it('leaves the axis the steps it would have without the table', () => {
    const long = BOTH.replaceAll('<c:v>a</c:v>', '<c:v>aaa bbb ccc ddd</c:v>');
    const { labels } = sceneOf({ sers: long });
    expect(labels.filter((l) => /^[0-9]+$/.test(l.text) && l.align === 'right')).toHaveLength(11);
  });

  it('stands each category over its column, whatever the axis says of where it is crossed', () => {
    const axes = AXES.replace('</c:valAx>', '<c:crossBetween val="midCat"/></c:valAx>');
    const scene = sceneOf({ tag: 'lineChart', axes });
    const first = scene.labels.find((l) => l.text === 'a')!.x;
    const drawn = scene.polylines.filter((l) => l.points.length > 2 || l.strokeHex !== '898989');
    expect(drawn.some((l) => Math.abs(l.points[0]![0] - first) < 0.01)).toBe(true);
  });

  it('is under no pie, radar or scatter', () => {
    for (const tag of ['pieChart', 'doughnutChart', 'radarChart', 'scatterChart'])
      expect(read(spaceOf({ tag })).dataTable, tag).toBeUndefined();
  });

  it('is written back as it was read, and read from an .xls is left out as LibreOffice does', () => {
    const table =
      switches(1, 0, 1, 0) +
      '<c:spPr><a:ln w="19050"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:ln></c:spPr>' +
      '<c:txPr><a:bodyPr/><a:p><a:pPr><a:defRPr sz="800"/></a:pPr></a:p></c:txPr>';
    const chart = read(spaceOf({ table }));
    expect(chart.dataTable).toMatchObject({
      rowRules: true,
      columnRules: false,
      outline: true,
      keys: false,
      line: { colorHex: 'FF0000', widthPt: 1.5 },
    });
    const xml = chartSpaceXml(chart);
    expect(xml).toMatch(/<\/c:valAx><c:dTable><c:showHorzBorder val="1"\/>/);
    const again = read(xml);
    expect(again.dataTable).toEqual(chart.dataTable);
    expect(again.text?.dataTable?.sizePt).toBe(8);

    const fromXls: Chart = {
      ...chart,
      dataTable: { ...chart.dataTable!, unreadByLibreOffice: true },
    };
    const own = buildChartScene(fromXls, 250, 220, measure, { byLibreOffice: true })!;
    expect(rowsOf(own, ['S1', 'S2'])).toEqual([]);
    expect(wordsAt(own, own.labels.find((l) => l.text === 'a')!.y)).toEqual(NAMES);
  });

  it('shows what it does not say, but in a file of Office 2007', () => {
    const bare = spaceOf({ table: '' });
    expect(read(bare).dataTable).toMatchObject({ rowRules: true, outline: true, keys: true });
    const xml = new TextEncoder().encode(bare);
    const old = parseChart(xml, defaultColorResolver, undefined, undefined, { office2007: true });
    expect(old?.dataTable).toMatchObject({ rowRules: false, outline: false, keys: false });
  });

  // A character left out of a font's subset is a gap on the page.
  it('hands the font every character it writes, in its own face', () => {
    const named = series([5, 5, 4, 8, 9], 0, '0"kg"').replace('<c:v>S1</c:v>', '<c:v>Wörk</c:v>');
    const chart = read(spaceOf({ sers: named }));
    const said: Array<string> = [];
    forEachChartText({ ...chart, text: { dataTable: { family: 'T' } } }, (text, style) => {
      if (style?.family === 'T') said.push(text);
    });
    const { labels } = buildChartScene(chart, 250, 220, measure)!;
    expect(labels.map((l) => l.text)).toEqual(expect.arrayContaining(['Wörk', '5kg']));
    const written = [...labels.map((l) => l.text).join('')];
    expect(written.filter((char) => !said.join('').includes(char))).toEqual([]);
  });
});
