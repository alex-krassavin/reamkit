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

  it('goes on in another line where a value is wider than its column, its row as high', () => {
    // Columns of 31 pt; a character is 5 wide, and the format leaves room for a bracket.
    const wide = series([1234567890, 5, 4, 8, 9], 0, '#,##0_)');
    const scene = sceneOf({ sers: wide + series(SECOND, 1) });
    const { x } = scene.labels.find((l) => l.text === 'a')!;
    const lines = scene.labels.filter((l) => l.x === x && l.text.length > 1);
    expect(lines.map((l) => l.text)).toEqual(['1,234', ',567,', '890']);
    expect(lines[0]!.y - lines[1]!.y).toBeCloseTo(LINE, 1);
    const top = ({ polylines }: ChartScene): number =>
      Math.max(...polylines.filter(isRule).flatMap((r) => r.points.map(([, y]) => y)));
    expect(top(scene) - top(sceneOf())).toBeCloseTo(2 * LINE, 1);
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
