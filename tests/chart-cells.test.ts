// The values a chart plots, read from the cells it names. A series over cells
// that print "$1,000" or "50%" took its numbers from their printed text and
// plotted 0 for each. What each kind of cell plots as is measured in Excel for
// Mac's prints of our probes x9v to x9aa (22 December 2026).

import { unzipSync, zipSync } from 'fflate';
import { describe, expect, it } from 'vitest';

import {
  boolRec,
  buildXls,
  chartRecords,
  colInfoRec,
  errRec,
  externSheetRec,
  formatRec,
  labelSstRec,
  numberRec,
  rowRec,
  selfSupBookRec,
  xfRec,
} from './fixtures/build-xls';
import { buildXlsx } from './fixtures/build-xlsx';
import type { Chart, ChartSeries } from '@/core/document-model';
import { buildChartScene } from '@/core/drawingml/chart-geometry';
import { readXlsToSheetDoc } from '@/excel/xls/biff-reader';
import { readXlsxToSheetDoc } from '@/excel/xlsx-reader';

type BookOptions = Partial<Parameters<typeof buildXlsx>[0]>;

const C = 'xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"';
const A = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"';
const refXml = (kind: 'num' | 'str', f: string, cached?: ReadonlyArray<string>): string => {
  const points = cached?.map((v, i) => `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`).join('');
  const cache = cached
    ? `<c:${kind}Cache><c:ptCount val="${cached.length}"/>${points}</c:${kind}Cache>`
    : '';
  return `<c:${kind}Ref><c:f>${f}</c:f>${cache}</c:${kind}Ref>`;
};

interface ChartSpec {
  readonly val: string;
  readonly cat?: string;
  readonly tx?: string;
  readonly x?: string;
  readonly pie?: boolean;
  readonly valCache?: ReadonlyArray<string>;
  readonly catCache?: ReadonlyArray<string>;
  /** What stands after `c:plotArea`, and before `c:chart`. */
  readonly tail?: string;
  readonly head?: string;
  readonly labels?: string;
  readonly valAxis?: string;
}
function chartXml(spec: ChartSpec): string {
  const { val, cat, tx, x, pie = false, tail = '', labels = '', valAxis = '' } = spec;
  const { head = '' } = spec;
  const values = refXml('num', val, spec.valCache);
  const ser =
    '<c:ser><c:idx val="0"/><c:order val="0"/>' +
    (tx ? `<c:tx>${refXml('str', tx)}</c:tx>` : '') +
    labels +
    (cat ? `<c:cat>${refXml('str', cat, spec.catCache)}</c:cat>` : '') +
    (x
      ? `<c:xVal>${refXml('num', x)}</c:xVal><c:yVal>${values}</c:yVal>`
      : `<c:val>${values}</c:val>`) +
    '</c:ser>';
  const ids = '<c:axId val="1"/><c:axId val="2"/>';
  const axis = (tag: string, id: number, at: string, over = ''): string =>
    `<c:${tag}><c:axId val="${id}"/><c:delete val="0"/><c:axPos val="${at}"/>${over}<c:crossAx val="${3 - id}"/></c:${tag}>`;
  const group = pie
    ? `<c:pieChart>${ser}</c:pieChart>`
    : (x
        ? `<c:scatterChart><c:scatterStyle val="lineMarker"/>${ser}${ids}</c:scatterChart>`
        : `<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/>${ser}${ids}</c:barChart>`) +
      axis(x ? 'valAx' : 'catAx', 1, 'b') +
      axis('valAx', 2, 'l', valAxis);
  return `<c:chartSpace ${C} ${A}>${head}<c:chart><c:plotArea>${group}</c:plotArea>${tail}</c:chart></c:chartSpace>`;
}

const STYLES =
  '<numFmts count="3"><numFmt numFmtId="164" formatCode="&quot;$&quot;#,##0"/>' +
  '<numFmt numFmtId="165" formatCode="#,##0.00_);\\(#,##0.00\\)"/>' +
  '<numFmt numFmtId="166" formatCode="yyyy"/></numFmts>' +
  '<cellXfs count="6"><xf numFmtId="0"/><xf numFmtId="164"/><xf numFmtId="9"/>' +
  '<xf numFmtId="165"/><xf numFmtId="14"/><xf numFmtId="166"/></cellXfs>';
// The places of STYLES' formats among its cellXfs.
const DOLLARS = 1;
const PERCENT = 2;
const BRACKETS = 3;
const DATE = 4;
const YEAR = 5;

interface Hidden {
  /** A row number of a hidden row. */
  readonly row?: number;
  /** A column number of a hidden column. */
  readonly column?: number;
}

/** A book whose sheet Data holds the given rows of `c` elements, and its one chart. */
function bookOf(
  rows: ReadonlyArray<string>,
  chart: ChartSpec,
  over: BookOptions = {},
  hidden: Hidden = {},
): Uint8Array {
  const parts = unzipSync(
    buildXlsx({
      sheets: [{ name: 'Data', rows: [['x']] }],
      stylesXml: STYLES,
      sheetChart: { chartXml: chartXml(chart) },
      ...over,
    }),
  );
  const part = 'xl/worksheets/sheet1.xml';
  const data = rows
    .map((r, i) => `<row r="${i + 1}"${hidden.row === i + 1 ? ' hidden="1"' : ''}>${r}</row>`)
    .join('');
  const c = hidden.column;
  const cols = c ? `<cols><col min="${c}" max="${c}" width="9" hidden="1"/></cols>` : '';
  const xml = new TextDecoder()
    .decode(parts[part])
    .replace(/<sheetData>.*<\/sheetData>/s, () => `${cols}<sheetData>${data}</sheetData>`);
  return zipSync({ ...parts, [part]: new TextEncoder().encode(xml) });
}
const chartIn = (bytes: Uint8Array): Chart =>
  [...readXlsxToSheetDoc(bytes).chartData!.values()][0]!;
const n = (at: string, value: number, style = 0): string =>
  `<c r="${at}" s="${style}"><v>${value}</v></c>`;
const s = (at: string, value: string): string =>
  `<c r="${at}" t="inlineStr"><is><t>${value}</t></is></c>`;
const e = (at: string, code: string): string => `<c r="${at}" t="e"><v>${code}</v></c>`;
const GAPS = '<c:dispBlanksAs val="gap"/>';
/** The series over column A of `cells`, one a row. */
const column = (cells: ReadonlyArray<string>, over: BookOptions = {}): ChartSeries =>
  chartIn(bookOf(cells, { val: `Data!$A$1:$A$${cells.length}`, tail: GAPS }, over)).series[0]!;
const measure = (text: string): number => text.length * 5;

describe('what a cell of an .xlsx plots as', () => {
  it('plots its number, whatever its format prints', () => {
    const { values } = column([
      n('A1', 1000, DOLLARS),
      n('A2', 0.5, PERCENT),
      n('A3', 1234567.25, BRACKETS),
      n('A4', -1234.5, BRACKETS),
      n('A5', 45292, DATE),
    ]);
    expect(values).toEqual([1000, 0.5, 1234567.25, -1234.5, 45292]);
  });

  it('plots text as 0, though it reads as a number', () => {
    const series = column([
      n('A1', 5),
      s('A2', 'n/a'),
      s('A3', '12'),
      s('A4', '$1,000'),
      '<c r="A5" t="str"><f>"15"</f><v>15</v></c>',
    ]);
    expect(series.values).toEqual([5, 0, 0, 0, 0]);
    expect(series).not.toHaveProperty('blanks');
  });

  it('plots TRUE as 1, an error as 0, and no point for #N/A or an empty cell', () => {
    const series = column([
      '<c r="A1" t="b"><v>1</v></c>',
      e('A2', '#DIV/0!'),
      e('A3', '#N/A'),
      '<c r="A4" s="1"/>',
      n('A5', 4),
    ]);
    expect(series).toMatchObject({ values: [1, 0, 0, 0, 4], notAvailable: [2], blanks: [3] });
  });

  it('counts a date the cell states in ISO 8601', () => {
    const day = '<c r="A1" t="d"><v>2024-01-01</v></c>';
    expect(column([day]).values).toEqual([45292]);
    expect(column([day], { date1904: true }).values).toEqual([45292 - 1462]);
  });

  // x9aa: 10, 20, 30, 40 in the cells and 1, 2, 3, 4 in the cache.
  it('plots the cells over a cache that says otherwise', () => {
    const cells = [10, 20, 30].map((v, i) => n(`A${i + 1}`, v) + s(`B${i + 1}`, `c${v}`));
    const stale = { valCache: ['1', '2', '3'], catCache: ['x', 'y', 'z'] };
    const spec = { val: 'Data!$A$1:$A$3', cat: 'Data!$B$1:$B$3', ...stale };
    expect(chartIn(bookOf(cells, spec))).toMatchObject({
      categories: ['c10', 'c20', 'c30'],
      series: [{ values: [10, 20, 30] }],
    });
  });

  it.each(['#REF!', "'[1]Other'!$A$1:$A$3", 'Gone!$A$1:$A$3'])(
    'keeps the cache of %s, which names no cells of the book',
    (val) => {
      const chart = chartIn(bookOf([n('A1', 5)], { val, valCache: ['1', '2', '3'] }));
      expect(chart.series[0]?.values).toEqual([1, 2, 3]);
    },
  );

  // forum-mso-de-104083.xlsx: a pivot chart's references take in the grand
  // total its pivot table ends with, and Excel leaves that out.
  it('keeps the cache of a pivot chart, and names none of its cells', () => {
    const cells = [n('A1', 5), n('A2', 7), n('A3', 12)];
    const source = '<c:pivotSource><c:name>[a.xlsx]Data!P</c:name></c:pivotSource>';
    const read = (valCache?: ReadonlyArray<string>): ChartSeries | undefined =>
      chartIn(
        bookOf(cells, { val: 'Data!$A$1:$A$3', head: source, ...(valCache ? { valCache } : {}) }),
      ).series[0];
    expect(read(['5', '7'])?.values).toEqual([5, 7]);
    expect(read(['5', '7'])).not.toHaveProperty('valuesRef');
    expect(read()?.values).toEqual([5, 7, 12]);
  });

  // A formula that neither its file nor this reader has worked out has no value to plot.
  it('keeps the cache of a formula the file gives no value of', () => {
    const cells = [n('A1', 5), '<c r="A2"><f>NOSUCH(A1)</f></c>'];
    const cached = bookOf(cells, { val: 'Data!$A$1:$A$2', valCache: ['5', '10'] });
    expect(chartIn(cached).series[0]?.values).toEqual([5, 10]);
    expect(column(cells)).toMatchObject({ values: [5, 0], blanks: [1] });
  });
});

describe('which cells an .xlsx chart names', () => {
  const grid = [1, 2, 3, 4].map((r) => n(`A${r}`, r) + n(`B${r}`, r * 10) + s(`C${r}`, `k${r}`));
  const plotted = (spec: ChartSpec, over?: BookOptions, hidden?: Hidden): Chart =>
    chartIn(bookOf(grid, spec, over, hidden));

  it('reads a block down each column, and a union in its order', () => {
    expect(plotted({ val: 'Data!$A$1:$B$2' }).series[0]?.values).toEqual([1, 2, 10, 20]);
    expect(plotted({ val: '(Data!$B$3:$B$4,Data!$A$1)' }).series[0]?.values).toEqual([30, 40, 1]);
  });

  it('follows a defined name, the sheet’s own before the book’s', () => {
    const definedNames = [
      { name: 'Sales', value: 'Data!$A$1:$A$2' },
      { name: 'Sales', localSheetId: 0, value: 'Data!$B$1:$B$2' },
    ];
    expect(plotted({ val: 'Data!Sales' }, { definedNames }).series[0]?.values).toEqual([10, 20]);
    expect(plotted({ val: '[0]!Sales' }, { definedNames }).series[0]?.values).toEqual([1, 2]);
  });

  it('leaves out hidden rows and columns unless plotVisOnly is 0', () => {
    const hidden = { row: 2, column: 2 };
    const spec = { val: 'Data!$A$1:$B$3', cat: 'Data!$C$1:$C$3', tx: 'Data!$C$2' };
    expect(plotted(spec, {}, hidden)).toMatchObject({
      categories: ['k1', 'k3'],
      series: [{ name: 'k2', values: [1, 3] }],
    });
    const all = plotted({ ...spec, tail: '<c:plotVisOnly val="0"/>' }, {}, hidden);
    expect(all.series[0]?.values).toEqual([1, 2, 3, 10, 20, 30]);
    expect(all.plotsHiddenCells).toBe(true);
  });

  // x9x and x9aa: a frame, and no axis, title or legend in it.
  it('draws nothing in the frame of a chart whose every value is hidden', () => {
    const chart = plotted(
      { val: 'Data!$A$1:$A$3', tail: '<c:legend><c:overlay val="0"/></c:legend>' },
      {},
      { column: 1 },
    );
    const scene = buildChartScene(chart, 300, 200, measure);
    expect(scene).not.toBeNull();
    expect(scene).toMatchObject({ labels: [], polylines: [], rects: [] });
  });

  // Deliberately unlike Excel for Mac, which draws the first alone (x9aa's chart 2,
  // clone_sheet.xlsx's chart4): the file holds the others. See the skill spec.
  it('draws every value over one empty category', () => {
    const cells = [10, 20, 30, 40].map((v, i) => n(`A${i + 1}`, v));
    const one = { val: 'Data!$A$1:$A$4', cat: 'Data!$B$1', catCache: [''] };
    const scene = buildChartScene(chartIn(bookOf(cells, one)), 300, 200, measure);
    expect(new Set(scene?.rects.map((r) => r.x)).size).toBe(4);
  });

  it('reads two columns of categories as two levels, and joins the cells of a name', () => {
    const rows = [
      s('A1', 'North') + s('B1', 'a') + n('C1', 1),
      s('B2', 'b') + n('C2', 2),
      s('A3', 'South') + s('B3', 'c') + n('C3', 3),
    ];
    const spec = { val: 'Data!$C$1:$C$3', cat: 'Data!$A$1:$B$3', tx: 'Data!$A$1:$B$1' };
    const chart = chartIn(bookOf(rows, spec));
    expect(chart.categories).toEqual(['a', 'b', 'c']);
    expect(chart.series[0]?.name).toBe('North a');
    expect(JSON.stringify(chart)).toContain('South');
  });

  it('counts a scatter’s points where one x is text', () => {
    const scatter = (second: string): ChartSeries =>
      chartIn(
        bookOf([n('A1', 5) + n('B1', 1), second + n('B2', 2), n('A3', 9) + n('B3', 3)], {
          x: 'Data!$A$1:$A$3',
          val: 'Data!$B$1:$B$3',
        }),
      ).series[0]!;
    expect(scatter(s('A2', 'x')).xValues ?? [1, 2, 3]).toEqual([1, 2, 3]);
    expect(scatter(n('A2', 7)).xValues).toEqual([5, 7, 9]);
  });
});

describe('the formats of the cells an .xlsx chart plots', () => {
  const rows = [
    n('A1', 1250, DOLLARS) + n('B1', 45292, YEAR),
    n('A2', 0.5, PERCENT) + n('B2', 45658, YEAR),
  ];
  const spec = { val: 'Data!$A$1:$A$2', cat: 'Data!$B$1:$B$2' };
  const stated = '<c:numFmt formatCode="0.00" sourceLinked="0"/>';
  const printed = (chart: Chart): Array<string> =>
    buildChartScene(chart, 400, 250, measure)!.labels.map((l) => l.text);

  it('labels an axis that states none in the first cell’s, and the categories in their own', () => {
    const chart = chartIn(bookOf(rows, spec));
    expect(chart.numberFormat).toBe('"$"#,##0');
    expect(printed(chart)).toEqual(expect.arrayContaining(['$0', '2024', '2025']));
    expect(chartIn(bookOf(rows, { ...spec, valAxis: stated })).numberFormat).toBe('0.00');
  });

  it('prints each point’s label in its own cell’s format, not in the axis’', () => {
    const labels =
      '<c:dLbls><c:showLegendKey val="0"/><c:showVal val="1"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="0"/><c:showBubbleSize val="0"/></c:dLbls>';
    const texts = printed(chartIn(bookOf(rows, { ...spec, labels, valAxis: stated })));
    expect(texts).toEqual(expect.arrayContaining(['$1,250', '50%', '0.00']));
  });
});

describe('what a cell of an .xls plots as', () => {
  const chartOf = (
    records: ReadonlyArray<Uint8Array>,
    opts: Parameters<typeof chartRecords>[0],
  ): Chart => {
    const doc = readXlsToSheetDoc(
      buildXls({
        sst: ['12', 'North', 'South', 'East'],
        styleRecords: [
          formatRec(164, '"$"#,##0'),
          ...Array.from({ length: 15 }, () => xfRec({})),
          xfRec({ numFmtId: 164 }),
          xfRec({ numFmtId: 9 }),
        ],
        globalRecords: [selfSupBookRec(2), externSheetRec([1])],
        // The chart stands before the sheet it reads.
        sheets: [
          { name: 'Chart', records: chartRecords(opts) },
          { name: 'Data', records },
        ],
      }),
    );
    return [...doc.chartData!.values()][0]!;
  };
  const values = { r0: 0, r1: 3, c0: 0, c1: 0 };

  it('plots its number whatever its format prints, on the sheet its reference names', () => {
    const cells = [
      numberRec(0, 0, 1000, 15),
      numberRec(1, 0, 0.5, 16),
      labelSstRec(2, 0, 0),
      boolRec(3, 0, true),
    ];
    expect(chartOf(cells, { values }).series[0]?.values).toEqual([1000, 0.5, 0, 1]);
  });

  it('plots an error as 0, and no point for #N/A', () => {
    const cells = [numberRec(0, 0, 3), errRec(1, 0, 0x07), errRec(2, 0, 0x2a), numberRec(3, 0, 6)];
    expect(chartOf(cells, { values }).series[0]).toMatchObject({
      values: [3, 0, 0, 6],
      notAvailable: [2],
    });
  });

  it('leaves out hidden rows, and names the cells it reads', () => {
    const cells = [
      rowRec({ row: 1, heightPt: 15, hidden: true }),
      numberRec(0, 0, 1),
      numberRec(1, 0, 2),
      numberRec(2, 0, 3),
      labelSstRec(0, 1, 1),
      labelSstRec(1, 1, 2),
      labelSstRec(2, 1, 3),
    ];
    const over = { r0: 0, r1: 2, c0: 0, c1: 0 };
    expect(chartOf(cells, { values: over, categories: { ...over, c0: 1, c1: 1 } })).toMatchObject({
      categories: ['North', 'East'],
      categoriesRef: "'Data'!$B$1:$B$3",
      series: [{ values: [1, 3], valuesRef: "'Data'!$A$1:$A$3" }],
    });
  });

  it('leaves out hidden columns', () => {
    const cells = [
      colInfoRec({ first: 1, last: 1, widthChars: 9, hidden: true }),
      ...[5, 6, 7].map((v, c) => numberRec(0, c, v)),
    ];
    const along = { r0: 0, r1: 0, c0: 0, c1: 2 };
    expect(chartOf(cells, { values: along }).series[0]?.values).toEqual([5, 7]);
    // ShtProps' fPlotVisOnly, set and clear.
    const flagged = (shtProps: number): Chart => chartOf(cells, { values: along, shtProps });
    expect(flagged(0x02).series[0]?.values).toEqual([5, 7]);
    expect(flagged(0x00).series[0]?.values).toEqual([5, 6, 7]);
  });
});

describe('the slices of a pie', () => {
  // x9z: −20 is a slice of 20, labelled "-20".
  it('draws a negative value as a slice of its size', () => {
    const cells = [n('A1', 60), n('A2', -20), n('A3', 20)];
    const pie = chartIn(bookOf(cells, { pie: true, val: 'Data!$A$1:$A$3' }));
    const { wedges } = buildChartScene(pie, 300, 200, measure)!;
    const share = wedges.map((w) => Math.abs(w.sweepRad) / (2 * Math.PI));
    expect(share.map((v) => Math.round(v * 100))).toEqual([60, 20, 20]);
  });
});

describe('an area between two gaps', () => {
  // wc2a: Word prints nothing for 3, a gap, 4, where a hairline stood at each.
  it('has nothing to fill at one value alone', () => {
    const area = (values: ReadonlyArray<number>, blanks: ReadonlyArray<number>) =>
      buildChartScene(
        {
          type: 'area',
          categories: ['a', 'b', 'c'],
          series: [{ name: 'S', values, blanks }],
          hasLegend: false,
          dispBlanksAs: 'gap',
        },
        300,
        200,
        measure,
      )!.polygons ?? [];
    expect(area([3, 0, 4], [1])).toEqual([]);
    expect(area([3, 5, 0], [2])).toHaveLength(1);
  });
});
