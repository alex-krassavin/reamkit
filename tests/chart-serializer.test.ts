// Charts as Ream writes them, into a workbook and into a document. Excel for Mac
// put up its repair dialog over one of our own .xlsx (22 December 2026): a
// scatter without the `c:scatterStyle` its schema requires, and every chart
// naming cells of a "Sheet1" the workbook had none of.

import { unzipSync } from 'fflate';
import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import { chartFaults, chartReferences } from './fixtures/chart-schema';
import {
  buildXls,
  chartRecords,
  externSheetRec,
  labelSstRec,
  numberRec,
  selfSupBookRec,
} from './fixtures/build-xls';
import { buildXlsx } from './fixtures/build-xlsx';
import type { Chart, ChartSeries } from '@/core/document-model';
import { chartSpaceLosses, chartSpaceXml } from '@/core/drawingml/chart-serializer';
import { parseChart } from '@/core/drawingml/chart-parser';
import { defaultColorResolver } from '@/core/drawingml/colors';
import { readXlsxToSheetDoc } from '@/excel/xlsx-reader';
import { readXlsToSheetDoc } from '@/excel/xls/biff-reader';
import { writeXlsx } from '@/excel/xlsx-writer';
import { Ream } from '@/core/converter/ream';

const chartOf = (over: Partial<Chart> = {}, series: Partial<ChartSeries> = {}): Chart => ({
  type: 'bar',
  categories: ['a', 'b', 'c'],
  series: [{ name: 'S', values: [1, 2, 3], ...series }],
  hasLegend: true,
  ...over,
});
const readBack = (xml: string): Chart =>
  parseChart(new TextEncoder().encode(xml), defaultColorResolver)!;
const text = (bytes: Uint8Array | undefined): string => new TextDecoder().decode(bytes);

const C = 'xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"';
const A = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"';
const numRef = (f: string, values: ReadonlyArray<string> = []): string =>
  `<c:numRef><c:f>${f}</c:f><c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="${values.length}"/>` +
  values.map((v, i) => `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`).join('') +
  '</c:numCache></c:numRef>';
const columnChart = (series: string, tail = ''): string =>
  `<c:chartSpace ${C} ${A}><c:chart><c:plotArea><c:barChart><c:barDir val="col"/><c:grouping val="clustered"/>` +
  `${series}<c:axId val="1"/><c:axId val="2"/></c:barChart>` +
  '<c:catAx><c:axId val="1"/><c:delete val="0"/><c:axPos val="b"/><c:crossAx val="2"/></c:catAx>' +
  `<c:valAx><c:axId val="2"/><c:delete val="0"/><c:axPos val="l"/><c:crossAx val="1"/></c:valAx></c:plotArea>${tail}</c:chart></c:chartSpace>`;
const ser = (name: string, cat: string, val: string): string =>
  `<c:ser><c:idx val="0"/><c:order val="0"/><c:tx><c:strRef><c:f>${name}</c:f></c:strRef></c:tx>` +
  `<c:cat><c:strRef><c:f>${cat}</c:f></c:strRef></c:cat><c:val>${val}</c:val></c:ser>`;

describe('a chart part Office can open', () => {
  const line = { colorHex: '112233', widthPt: 1.25, dash: 'dash' as const };
  const everything: Partial<Chart> = {
    title: 'T',
    catAxisTitle: 'X',
    valAxisTitle: 'Y',
    text: { title: { family: 'Calibri', sizePt: 14, bold: true, colorHex: '333333' }, catAxis: {} },
    dataLabels: { showVal: true, showPercent: false, separator: '; ', numberFormat: '0.0' },
    showValues: true,
    plotBox: { x: 0.1, y: 0.1, w: 0.8, h: 0.7, inner: true },
    gridLine: line,
    catGridLine: line,
    catAxisLine: line,
    valAxisMin: 0,
    valAxisMax: 10,
    valAxisMajorUnit: 2,
    catAxisCrosses: 1.5,
    plotLine: line,
    plotFillHex: 'EEEEEE',
    frameFillHex: 'FFFFFF',
    frameLineHex: '898989',
    dispBlanksAs: 'gap',
  };
  const points: Partial<ChartSeries> = {
    blanks: [1],
    notAvailable: [2],
    line,
    marker: { symbol: 'circle', sizePt: 5, fillHex: 'FF0000', line },
    pointColors: [{ idx: 0, colorHex: 'ABCDEF' }],
    pointLines: [{ idx: 0, line }],
    pointMarkers: [{ idx: 0, marker: { symbol: 'x' } }],
    explosion: 10,
    pointExplosions: [{ idx: 1, percent: 20 }],
    pointLabels: [{ idx: 0, text: 'own' }],
    pointLabelPlacements: [{ idx: 1, x: 0.1, y: 0.2, edge: true }],
  };
  const kinds: Array<[string, Partial<Chart>, Partial<ChartSeries>]> = [
    ['columns', {}, {}],
    ['stacked bars', { barDir: 'bar', grouping: 'percentStacked' }, {}],
    [
      '3-D bars',
      { bar3D: { rotX: 15, rotY: 20, depthPercent: 100, gapDepth: 150 }, floor: {} },
      {},
    ],
    ['a line', { type: 'line' }, {}],
    ['an area', { type: 'area' }, {}],
    ['a pie', { type: 'pie' }, {}],
    ['a 3-D pie', { type: 'pie', pie3D: { rotX: 30, rotY: 0 } }, {}],
    ['a doughnut', { type: 'pie', doughnut: true }, {}],
    ['a scatter', { type: 'scatter' }, { xValues: [1, 2, 3] }],
    ['a chart of a kind not read', { type: 'unknown', series: [] }, {}],
  ];

  it.each(kinds)('writes %s in the order of the schema, with all it requires', (_, over, s) => {
    expect(chartFaults(chartSpaceXml(chartOf(over, s)))).toEqual([]);
    expect(
      chartFaults(chartSpaceXml(chartOf({ ...everything, ...over }, { ...points, ...s }))),
    ).toEqual([]);
  });

  it('writes a combination on two pairs of axes as a group for each', () => {
    const chart = chartOf({
      type: 'bar',
      lineMarkers: true,
      secondaryValAxisMax: 50,
      secondaryNumberFormat: '0%',
      series: [
        { name: 'bars', values: [1, 2, 3] },
        { name: 'line', values: [4, 5, 6], type: 'line' },
        { name: 'other axis', values: [10, 20, 30], type: 'line', secondaryAxis: true },
      ],
    });
    const xml = chartSpaceXml(chart);
    expect(chartFaults(xml)).toEqual([]);
    const back = readBack(xml);
    expect(back.series.map((s) => [s.name, s.type, s.secondaryAxis, s.values])).toEqual([
      ['bars', undefined, undefined, [1, 2, 3]],
      ['line', 'line', undefined, [4, 5, 6]],
      ['other axis', 'line', true, [10, 20, 30]],
    ]);
    expect(back).toMatchObject({ secondaryValAxisMax: 50, secondaryNumberFormat: '0%' });
  });

  it('keeps what the chart says of its axes, its gaps and its points', () => {
    const chart = chartOf(
      {
        ...everything,
        grouping: 'clustered',
        gapPercent: 80,
        overlapPercent: -20,
        catAxisReversed: true,
        valAxisCrosses: 'max',
        catTickLabelPos: 'low',
        catAxisDeleted: true,
        crossBetween: 'midCat',
        catNumberFormat: 'yyyy',
        numberFormat: '0.00%',
        plotsHiddenCells: true,
      },
      { blanks: [1], notAvailable: [2] },
    );
    const { text: _style, categories, ...rest } = chart;
    void _style;
    const back = readBack(chartSpaceXml(chart));
    expect(back).toMatchObject({
      ...rest,
      catAxisLine: { none: true }, // a deleted axis has none
      series: [{ name: 'S', values: [1, 0, 0], blanks: [1], notAvailable: [2] }],
    });
    expect(back.categories).toEqual(categories);
  });

  it('says what Office would otherwise add of its own', () => {
    const xml = chartSpaceXml(chartOf({ type: 'line' }));
    expect(xml).toContain('<c:roundedCorners val="0"/>');
    expect(xml).toContain('<c:autoTitleDeleted val="1"/>');
    expect(xml).toContain('<c:smooth val="0"/>');
    expect(xml).not.toContain('val="cross"');
    expect(xml.match(/<c:majorTickMark val="none"\/>/g)).toHaveLength(2);
  });

  // Office opens no labels standing where their type has no such place.
  it('leaves out a place for labels their type of chart does not have', () => {
    const at = (over: Partial<Chart>): boolean =>
      chartSpaceXml(
        chartOf({ dataLabels: { showVal: true, position: 'outEnd' }, ...over }),
      ).includes('c:dLblPos');
    expect(at({ grouping: 'clustered' })).toBe(true);
    expect(at({ grouping: 'stacked' })).toBe(false);
    expect(at({ type: 'area' })).toBe(false);
    expect(at({ type: 'pie' })).toBe(true);
    expect(at({ type: 'pie', doughnut: true })).toBe(false);
  });

  it('paints a line in its line, and a series of no colour in its turn', () => {
    const xml = chartSpaceXml(
      chartOf({ type: 'line', seriesColorCycle: ['AA0000', '00BB00'], autoSeriesLinePt: 2.25 }),
    );
    expect(xml).toContain(
      '<c:spPr><a:ln w="28575"><a:solidFill><a:srgbClr val="AA0000"/></a:solidFill></a:ln></c:spPr>',
    );
  });

  // Office takes an automatic colour from the theme of the file it opens, and
  // rules an axis that states no line in black: Word printed our probe wc2a's
  // blue series with teal diamonds, on black gridlines.
  it('states the marks, the axis lines and the gridlines it draws unasked', () => {
    const own = { type: 'line', lineMarkers: true, seriesColorCycle: ['AA0000'] } as const;
    const { series, gridLine, catAxisLine, valAxisLine } = readBack(chartSpaceXml(chartOf(own)));
    expect(series[0]?.marker).toEqual({
      symbol: 'diamond',
      sizePt: 6,
      fillHex: 'AA0000',
      line: { colorHex: 'AA0000', widthPt: 0.75 },
    });
    expect([gridLine, catAxisLine, valAxisLine]).toEqual([
      { colorHex: 'D9D9D9', widthPt: 0.75 },
      { colorHex: '595959', widthPt: 1 },
      { colorHex: '595959', widthPt: 1 },
    ]);
    const unmarked = chartSpaceXml(chartOf({ type: 'scatter', scatterStyle: 'line' }));
    expect(unmarked).toContain('<c:marker><c:symbol val="none"/></c:marker>');
    expect(readBack(unmarked).series[0]?.line).not.toHaveProperty('none');
    const unjoined = readBack(chartSpaceXml(chartOf({ type: 'scatter', scatterStyle: 'marker' })));
    expect(unjoined.series[0]).toMatchObject({ line: { none: true } });
    expect(unjoined.series[0]?.marker?.symbol).toBe('diamond');
  });

  it('reports what it has no place for', () => {
    const levels = { categoryGroups: [[{ start: 0, label: '2005' }]] };
    const details = (over: Partial<Chart>): Array<string> =>
      chartSpaceLosses(chartOf(over)).map((loss) => loss.detail);
    expect(details({})).toEqual([]);
    expect(details({ type: 'unknown' })[0]).toMatch(/kind not read/);
    expect(details(levels)[0]).toMatch(/outer levels/);
    const cellsOf = (): ReadonlyArray<[]> => [[]];
    const held = chartOf({ ...levels, categoriesRef: 'A' });
    expect(chartSpaceLosses(held, { date1904: false, cellsOf })).toEqual([]);
  });

  it('writes no character XML has no place for', () => {
    const xml = chartSpaceXml(chartOf({ title: 'a\u0001b & <c>', categories: ['\u000b1'] }));
    expect(chartFaults(xml)).toEqual([]);
    expect(readBack(xml)).toMatchObject({ title: 'ab & <c>', categories: ['1'] });
  });
});

describe('where a written chart says its data is', () => {
  it('states its values where there is no workbook, and names no cells', async () => {
    const drawing =
      '<w:p><w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing">' +
      `<wp:extent cx="5486400" cy="3200400"/><wp:docPr id="1" name="Chart 1"/><a:graphic ${A}>` +
      `<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart ${C} ` +
      'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId50"/>' +
      '</a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>';
    const chartXml = columnChart(
      ser('Book!$B$1', 'Book!$A$2:$A$4', numRef('Book!$B$2:$B$4', ['10', '20', '15'])),
    );
    const docx = buildDocxFromBody(drawing, { charts: { rId50: chartXml } });
    const written = unzipSync(await Ream.parse(docx).convert('docx'));
    const xml = text(written['word/charts/chart1.xml']);
    expect(chartFaults(xml)).toEqual([]);
    expect(chartReferences(xml)).toEqual([]);
    expect(xml).toContain('<c:numLit>');
    expect(readBack(xml).series[0]?.values).toEqual([10, 20, 15]);
  });

  const DATA = {
    name: "It's data",
    rows: [
      ['', 'North', 'South'],
      ['Q1', 1250, 3],
      ['Q2', 980, null],
      ['Q3', 1500, 5],
    ],
  } as const;
  const workbook = (series: string, tail?: string): Uint8Array =>
    buildXlsx({
      sheets: [{ name: 'Front', rows: [['x']] }, DATA],
      sheetChart: { chartXml: columnChart(series, tail) },
    });
  const rewritten = (xlsx: Uint8Array): { xml: string; bytes: Uint8Array } => {
    const { bytes } = writeXlsx(readXlsxToSheetDoc(xlsx));
    return { xml: text(unzipSync(bytes)['xl/charts/chart1.xml']), bytes };
  };
  const chartIn = (bytes: Uint8Array): Chart =>
    [...readXlsxToSheetDoc(bytes).chartData!.values()][0]!;
  const on = (cells: string): string => `'It''s data'!${cells}`;

  it('names the cells of the workbook it was read from, and caches what they hold', () => {
    const { xml, bytes } = rewritten(
      workbook(
        ser(on('$C$1'), on('$A$2:$A$4'), numRef(on('$C$2:$C$4'))),
        '<c:dispBlanksAs val="gap"/>',
      ),
    );
    expect(chartFaults(xml)).toEqual([]);
    expect(chartReferences(xml)).toEqual([on('$C$1'), on('$A$2:$A$4'), on('$C$2:$C$4')]);
    expect(xml).not.toContain('Sheet1');
    expect(chartIn(bytes)).toMatchObject({
      categories: ['Q1', 'Q2', 'Q3'],
      series: [{ name: 'South', values: [3, 0, 5], blanks: [1] }],
    });
  });

  it('states the values of a reference that leads nowhere in it', () => {
    const { xml } = rewritten(
      workbook(ser('#REF!', "'[1]Other'!$A$2:$A$4", numRef('Gone!$B$2:$B$4', ['7', '8', '9']))),
    );
    expect(chartFaults(xml)).toEqual([]);
    expect(chartReferences(xml)).toEqual([]);
    expect(readBack(xml).series[0]?.values).toEqual([7, 8, 9]);
  });

  it('names an .xls chart\u2019s cells in the .xlsx written from it', () => {
    const { bytes } = writeXlsx(
      readXlsToSheetDoc(
        buildXls({
          sst: ['Q1', 'Q2'],
          globalRecords: [selfSupBookRec(2), externSheetRec([1])],
          sheets: [
            {
              name: 'Chart',
              records: chartRecords({
                values: { r0: 0, r1: 1, c0: 0, c1: 0, ixti: 0 },
                categories: { r0: 0, r1: 1, c0: 1, c1: 1, ixti: 0 },
                name: 'Sales',
              }),
            },
            {
              name: 'Data 1',
              records: [
                numberRec(0, 0, 10),
                numberRec(1, 0, 20),
                labelSstRec(0, 1, 0),
                labelSstRec(1, 1, 1),
              ],
            },
          ],
        }),
      ),
    );
    const xml = text(unzipSync(bytes)['xl/charts/chart1.xml']);
    expect(chartFaults(xml)).toEqual([]);
    expect(chartReferences(xml)).toEqual(["'Data 1'!$B$1:$B$2", "'Data 1'!$A$1:$A$2"]);
    expect(chartIn(bytes)).toMatchObject({
      categories: ['Q1', 'Q2'],
      series: [{ name: 'Sales', values: [10, 20] }],
    });
  });

  it('stands its frame where it stood', () => {
    const before = readXlsxToSheetDoc(
      buildXlsx({
        rows: [['x']],
        sheetChart: {
          chartXml: columnChart(ser('Sheet1!$A$1', 'Sheet1!$A$1', numRef('Sheet1!$A$1'))),
          anchor: { from: [2, 5], to: [6, 15] },
        },
      }),
    );
    const { bytes } = writeXlsx(before);
    const place = (doc: typeof before): Array<number> => {
      const { xPt, yPt, widthPt, heightPt } = doc.sheets[0]!.charts![0]!;
      return [xPt, yPt, widthPt, heightPt].map((v) => Math.round(v!));
    };
    expect(place(before)[1]).toBeGreaterThan(0);
    expect(place(readXlsxToSheetDoc(bytes))).toEqual(place(before));
  });
});
