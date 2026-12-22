// BIFF chart reader (XLS-6) — a `.xls` embedded chart is a nested BOF…EOF
// substream of chart records. A BIFF chart references worksheet ranges through
// its AI records, and we read those values straight from the cells — the same
// cached-grid approach the formula engine uses. A series whose AI says its data
// is literal (an xlsx c:numLit saved as BIFF8) has no range: its values stand
// in the chart's own data cache, the SIIndex blocks of Number records after the
// series. We pull the chart type, each series' values, the shared categories,
// the series names and the formats of what is drawn (biff-chart-format), and
// map them onto the Chart model the renderer draws.

import type {
  Chart,
  ChartDataPoint,
  ChartLineStyle,
  ChartMarker,
  ChartSeries,
  ChartType,
} from '@/core/document-model';
import type { AutoLine, FormatHost, FormatRecords } from '@/excel/xls/biff-chart-format';
import type { WorksheetCell } from '@/core/spreadsheet-model';
import {
  AUTO_BAR_OUTLINE,
  autoFillColor,
  autoRule,
  autoSeriesLine,
  explosionOf,
  fillOf,
  formatRecords,
  isDeletedAxisLine,
  lineOf,
  markerOf,
} from '@/excel/xls/biff-chart-format';
import { buildBiffPalette } from '@/excel/xls/biff-styles';
import { parseBiffTheme } from '@/excel/xls/biff-theme';

interface Rec {
  readonly type: number;
  readonly data: Uint8Array;
}

/** A record and what stands between the Begin and the End after it. */
interface ChartNode extends Rec {
  readonly kids: ReadonlyArray<ChartNode>;
}

interface Range {
  readonly r0: number;
  readonly r1: number;
  readonly c0: number;
  readonly c1: number;
  /** A 3-D reference's index into the workbook's ExternSheet: the sheet it reads. */
  readonly ixti?: number;
}

interface SeriesRefs {
  readonly values?: Range;
  /** The values AI's rt says they are literal: they stand in the data cache. */
  readonly literal: boolean;
  readonly categories?: Range;
  readonly nameRef?: Range;
  readonly nameText?: string;
}

/** A series' formats: its own, its place in the plot order, and its points'. */
interface SeriesFormats {
  readonly whole: FormatRecords;
  readonly iss: number;
  readonly points: ReadonlyMap<number, FormatRecords>;
}

/** What a chart substream is read against. */
export interface BiffChartHost extends Partial<FormatHost> {
  /**
   * A 3-D reference's sheet: its ExternSheet index to that sheet's cells, or
   * `undefined` where it names none read, when the host's cells stand.
   */
  readonly sheetCells?: (ixti: number) => ReadonlyArray<WorksheetCell> | undefined;
}

// Chart-type group records (MS-XLS §2.4.*).
const TYPE_OF_RECORD: Readonly<Record<number, ChartType>> = {
  0x1017: 'bar',
  0x1018: 'line',
  0x1019: 'pie',
  0x101a: 'area',
  0x101b: 'scatter',
};
const REC_BAR = 0x1017;
const REC_CHART = 0x1002;
const REC_SERIES = 0x1003;
const REC_AI = 0x1051;
const REC_SERIESTEXT = 0x100d;
const REC_SIINDEX = 0x1065;
const REC_CHARTFORMAT = 0x1014;
const REC_LEGEND = 0x1015;
const REC_DAT = 0x1063;
const DAT_SHOWS_KEYS = 0x08;
const REC_AXISPARENT = 0x1041;
const REC_AXIS = 0x101d;
const REC_AXISLINE = 0x1021;
// MS-XLS Axis's wType: the value axis (a scatter's upright one), and the
// category axis (a scatter's lying one).
const AXIS_VALUE = 1;
const AXIS_CATEGORY = 0;
// MS-XLS AxisLine's id: the axis itself, and its major gridlines.
const LINE_AXIS = 0;
const LINE_MAJOR_GRIDLINES = 1;
const REC_NUMBER = 0x0203;
const REC_BEGIN = 0x1033;
const REC_END = 0x1034;
const REC_FRAME = 0x1032;
const REC_PLOTAREA = 0x1035;
const REC_DATAFORMAT = 0x1006;
const REC_CRTLAYOUT12 = 0x089d;
const REC_CATSERRANGE = 0x1020;
const REC_SHTPROPS = 0x1044;
// MS-XLS DataFormat's xi: the whole series, not one of its points.
const WHOLE_SERIES = 0xffff;
// MS-XLS §2.4.48 ChartFormat's fVaried: each point its own automatic colour.
const VARIED = 0x0001;
// MS-XLS §2.4.261 ShtProps's mdBlank: empty cells not plotted, plotted as
// zero, or interpolated (§21.2.2.42's gap, zero and span).
const BLANKS_AS: ReadonlyArray<'gap' | 'span' | undefined> = ['gap', undefined, 'span'];
// MS-XLS §2.4.66 CrtLayout12's autolayouttype: the side a legend docks to.
// "Top right corner" has no side of its own in the model; the right is nearest.
const LEGEND_SIDES: ReadonlyArray<'b' | 'r' | 't' | 'l'> = ['b', 'r', 't', 'r', 'l'];
// MS-XLS AI's rt: the data stands in the chart's cache, not in a range.
const AI_RT_LITERAL = 1;
// MS-XLS SIIndex's numIndex: the cache block that holds the series' values.
const SI_VALUES = 1;

const COLS = 16384;

/**
 * Parse a BIFF chart substream (XLS-6) into a {@link Chart}. The series values
 * are read straight from the host sheet's cells through each series' AI ranges,
 * or, for a series whose values AI says they are literal, from the chart's own
 * data cache.
 *
 * @param records       The chart substream's records (between its BOF…EOF).
 * @param cells         The host sheet's cells (the value source for AI ranges).
 * @param sharedStrings The workbook shared strings (for category / name text).
 * @param host          The workbook's palette, theme and other sheets.
 * @returns The chart, or `undefined` when there are no series to plot.
 */
export function parseBiffChart(
  records: ReadonlyArray<Rec>,
  cells: ReadonlyArray<WorksheetCell>,
  sharedStrings: ReadonlyArray<string>,
  host: BiffChartHost = {},
): Chart | undefined {
  const { sheetCells = () => undefined } = host;
  const formats: FormatHost = {
    color: host.color ?? buildBiffPalette([]),
    theme: host.theme ?? parseBiffTheme([]),
  };
  const top = nested(records);
  const chart = top.find((n) => n.type === REC_CHART && n.kids.length > 0)?.kids ?? top;
  const seriesNodes = chart.flatMap((n, i) =>
    n.type === REC_SERIES ? [n.kids.length > 0 ? n.kids : seriesPartsAfter(chart, i)] : [],
  );
  if (seriesNodes.length === 0) return undefined;

  const axisGroup = chart.find((n) => n.type === REC_AXISPARENT)?.kids ?? chart;
  const groupNode = axisGroup.find((n) => n.type === REC_CHARTFORMAT);
  const group = groupNode?.kids ?? axisGroup;
  const typeNode = group.find((n) => n.type in TYPE_OF_RECORD);
  const type = typeNode ? TYPE_OF_RECORD[typeNode.type]! : 'unknown';
  const mdBlank = chart.find((n) => n.type === REC_SHTPROPS)?.data[2];
  const dispBlanksAs = mdBlank === undefined ? undefined : BLANKS_AS[mdBlank];

  // The data cache's values block: per series (a Number's col), its points (rw).
  const cached = dataCache(top === chart ? top : [...chart, ...top]);
  const source = new CellSource(cells, sharedStrings, sheetCells);
  const formatOf = seriesFormats(seriesNodes, group);
  const varied =
    groupNode !== undefined &&
    (u16(groupNode.data, 16) & VARIED) !== 0 &&
    (type === 'pie' || (type === 'bar' && seriesNodes.length === 1));

  let categories: ReadonlyArray<string> = [];
  const series: Array<ChartSeries> = [];
  for (const [i, node] of seriesNodes.entries()) {
    const refs = seriesRefs(node);
    const { values: valueRange, categories: categoryRange, nameRef } = refs;
    const fromCells = valueRange && !refs.literal ? rangeCells(valueRange) : undefined;
    const values = fromCells
      ? fromCells.map(([r, c]) => source.number(valueRange!, r, c))
      : Array.from(cached.get(i) ?? [], (n: number | undefined) => n ?? 0);
    const blanks =
      dispBlanksAs && fromCells
        ? fromCells.flatMap(([r, c], k) => (source.isEmpty(valueRange!, r, c) ? [k] : []))
        : [];
    if (categoryRange && categories.length === 0) {
      categories = rangeCells(categoryRange).map(([r, c]) => source.text(categoryRange, r, c));
    }
    const name =
      refs.nameText ?? (nameRef ? source.text(nameRef, nameRef.r0, nameRef.c0) : undefined);
    series.push({
      values,
      ...(blanks.length > 0 ? { blanks } : {}),
      ...(name ? { name } : {}),
      ...paintOf(formatOf(i), type, varied ? values.length : 0, formats),
    });
  }
  if (series.every((s) => s.values.length === 0)) return undefined;

  const legendNode = [
    ...group,
    ...chart
      .filter((n) => n.type === REC_AXISPARENT)
      .flatMap((parent) => parent.kids.flatMap((n) => n.kids)),
  ].find((n) => n.type === REC_LEGEND);
  // A data table (Dat, [MS-XLS] §2.4.73) names the series under the plot, beside
  // their keys. We draw no such table, so a legend there names them instead:
  // 12843-1.xls's charts have the table and no legend.
  const tableKeys = chart.some(
    (n) => n.type === REC_DAT && (u16(n.data, 0) & DAT_SHOWS_KEYS) !== 0,
  );
  const legendPos = legendNode ? legendSide(legendNode) : undefined;
  return {
    type,
    categories,
    series,
    // A chart has a legend only where it writes a Legend record: so Excel for
    // Mac writes the BIFF8 it saves from our probes x8f (none) and x8n.
    hasLegend: legendNode !== undefined || tableKeys,
    ...(type === 'line' ? { lineMarkers: true } : {}),
    ...(type === 'scatter' ? { scatterStyle: 'lineMarker' } : {}),
    ...(dispBlanksAs ? { dispBlanksAs } : {}),
    ...(legendPos ? { legendPos } : {}),
    ...frameOf(chart, formats),
    ...plotAreaOf(axisGroup, formats),
    ...axesOf(axisGroup, type, formats),
    ...(typeNode?.type === REC_BAR
      ? { barDir: (u16(typeNode.data, 4) & 0x01) !== 0 ? 'bar' : 'col' }
      : {}),
  };
}

/** The records as a tree: each Begin opens the block of the record before it. */
function nested(records: ReadonlyArray<Rec>): ReadonlyArray<ChartNode> {
  interface OpenNode extends Rec {
    readonly kids: Array<OpenNode>;
  }
  const root: Array<OpenNode> = [];
  const open: Array<Array<OpenNode>> = [root];
  for (const { type, data } of records) {
    const level = open.at(-1)!;
    if (type === REC_BEGIN) open.push(level.at(-1)?.kids ?? []);
    else if (type !== REC_END) level.push({ type, data, kids: [] });
    else if (open.length > 1) open.pop();
  }
  return root;
}

// A Series with no block of its own: the AI and SeriesText records after it.
function seriesPartsAfter(nodes: ReadonlyArray<ChartNode>, at: number): ReadonlyArray<ChartNode> {
  const isPart = (n: ChartNode): boolean => n.type === REC_AI || n.type === REC_SERIESTEXT;
  const end = nodes.findIndex((n, i) => i > at && !isPart(n));
  return nodes.slice(at + 1, end < 0 ? undefined : end);
}

function seriesRefs(parts: ReadonlyArray<ChartNode>): SeriesRefs {
  const link = (id: number): Uint8Array | undefined =>
    parts.find((n) => n.type === REC_AI && (n.data[0] ?? 0) === id)?.data;
  const rangeOf = (ai: Uint8Array | undefined): Range | undefined =>
    ai ? parseAreaPtg(ai.subarray(8, 8 + u16(ai, 6))) : undefined;
  const text = parts.find((n) => n.type === REC_SERIESTEXT);
  const nameRef = rangeOf(link(0));
  const values = rangeOf(link(1));
  const categories = rangeOf(link(2));
  return {
    literal: link(1)?.[1] === AI_RT_LITERAL,
    ...(values ? { values } : {}),
    ...(categories ? { categories } : {}),
    ...(nameRef ? { nameRef } : {}),
    ...(text ? { nameText: parseSeriesText(text.data) } : {}),
  };
}

function dataCache(nodes: ReadonlyArray<ChartNode>): ReadonlyMap<number, Array<number>> {
  const cached = new Map<number, Array<number>>();
  let block: number | undefined;
  for (const { type, data } of nodes) {
    if (type === REC_SIINDEX) block = u16(data, 0);
    if (type !== REC_NUMBER || block !== SI_VALUES || data.length < 14) continue;
    const n = new DataView(data.buffer, data.byteOffset + 6, 8).getFloat64(0, true);
    const points = cached.get(u16(data, 2)) ?? [];
    points[u16(data, 0)] = Number.isFinite(n) ? n : 0;
    cached.set(u16(data, 2), points);
  }
  return cached;
}

/**
 * The cells a range reads: of the sheet its 3-D reference names, as a chart
 * sheet's every range does (12843-1.xls's seventeen read the sheets beside
 * them), and of the host sheet otherwise.
 */
class CellSource {
  readonly #keyed = new Map<ReadonlyArray<WorksheetCell>, Map<number, WorksheetCell>>();
  readonly #cells: ReadonlyArray<WorksheetCell>;
  readonly #strings: ReadonlyArray<string>;
  readonly #sheetCells: (ixti: number) => ReadonlyArray<WorksheetCell> | undefined;

  constructor(
    cells: ReadonlyArray<WorksheetCell>,
    strings: ReadonlyArray<string>,
    sheetCells: (ixti: number) => ReadonlyArray<WorksheetCell> | undefined,
  ) {
    this.#cells = cells;
    this.#strings = strings;
    this.#sheetCells = sheetCells;
  }

  number(range: Range, r: number, c: number): number {
    const cell = this.#at(range, r, c);
    if (cell?.type !== 'n') return 0;
    const n = Number(cell.rawValue);
    return Number.isFinite(n) ? n : 0;
  }

  /** An empty cell: no value at all, where text or an error still plots as 0. */
  isEmpty(range: Range, r: number, c: number): boolean {
    return this.#at(range, r, c) === undefined;
  }

  text(range: Range, r: number, c: number): string {
    const cell = this.#at(range, r, c);
    if (!cell) return '';
    if (cell.type === 's') return this.#strings[Number(cell.rawValue)] ?? '';
    if (cell.type === 'inlineStr') return cell.inlineText ?? '';
    return cell.rawValue;
  }

  #at(range: Range, r: number, c: number): WorksheetCell | undefined {
    const own = range.ixti === undefined ? undefined : this.#sheetCells(range.ixti);
    const source = own ?? this.#cells;
    let byKey = this.#keyed.get(source);
    if (!byKey) {
      byKey = new Map(source.map((cell) => [cell.row * COLS + cell.column, cell]));
      this.#keyed.set(source, byKey);
    }
    return byKey.get(r * COLS + c);
  }
}

/**
 * Each series' formats by its index: a DataFormat names the series (yi) and the
 * point (xi) it formats wherever it stands, and one in the chart group formats
 * the series that have none of their own.
 */
function seriesFormats(
  seriesNodes: ReadonlyArray<ReadonlyArray<ChartNode>>,
  group: ReadonlyArray<ChartNode>,
): (index: number) => SeriesFormats {
  const byDefault = formatRecords(group.find((n) => n.type === REC_DATAFORMAT)?.kids ?? []);
  const wholes = new Map<number, ChartNode>();
  const points = new Map<number, Map<number, ReadonlyArray<ChartNode>>>();
  for (const node of seriesNodes.flat()) {
    if (node.type !== REC_DATAFORMAT) continue;
    const xi = u16(node.data, 0);
    const yi = u16(node.data, 2);
    if (xi === WHOLE_SERIES) {
      wholes.set(yi, node);
      continue;
    }
    const own = points.get(yi) ?? new Map<number, ReadonlyArray<ChartNode>>();
    own.set(xi, node.kids);
    points.set(yi, own);
  }
  return (index) => {
    const node = wholes.get(index);
    const whole = { ...byDefault, ...formatRecords(node?.kids ?? []) };
    return {
      whole,
      iss: node ? u16(node.data, 4) : index,
      points: new Map(
        [...(points.get(index) ?? [])].map(([xi, kids]) => [
          xi,
          { ...whole, ...formatRecords(kids) },
        ]),
      ),
    };
  };
}

/** How a series of `type` is painted; `variedPoints`, how many of its points vary in colour. */
function paintOf(
  { whole, iss, points }: SeriesFormats,
  type: ChartType,
  variedPoints: number,
  host: FormatHost,
): Partial<ChartSeries> {
  if (type === 'line' || type === 'scatter') {
    const auto = autoSeriesLine(iss, host);
    const line = lineOf(whole, auto, host);
    const marker = markerOf(whole, iss, host);
    const colorHex = line.colorHex ?? marker.fillHex ?? marker.line?.colorHex;
    return {
      ...(colorHex ? { colorHex } : {}),
      line,
      marker,
      ...pointLinesOf(points, line, auto, host),
      ...pointMarkersOf(points, marker, iss, host),
    };
  }
  const own = (fill: string): string | undefined => (fill === 'none' ? undefined : fill);
  const colorHex = own(fillOf(whole, autoFillColor(iss, host), host));
  const pointColors: Array<ChartDataPoint> = [];
  for (let idx = 0; idx < variedPoints; idx++) {
    const f = points.get(idx) ?? whole;
    const color = own(fillOf(f, autoFillColor(idx, host), host));
    if (color) pointColors.push({ idx, colorHex: color });
  }
  for (const [idx, f] of variedPoints > 0 ? [] : points) {
    const color = own(fillOf(f, colorHex ?? 'none', host));
    if (color && color !== colorHex) pointColors.push({ idx, colorHex: color });
  }
  const line = lineOf(whole, AUTO_BAR_OUTLINE, host);
  const explosion = explosionOf(whole);
  const pointExplosions = [...points].flatMap(([idx, f]) =>
    explosionOf(f) !== explosion ? [{ idx, percent: explosionOf(f) }] : [],
  );
  return {
    ...(colorHex ? { colorHex } : {}),
    ...(pointColors.length > 0 ? { pointColors } : {}),
    line,
    ...pointLinesOf(points, line, AUTO_BAR_OUTLINE, host),
    ...(type === 'pie' && explosion > 0 ? { explosion } : {}),
    ...(type === 'pie' && pointExplosions.length > 0 ? { pointExplosions } : {}),
  };
}

// The points whose own rule or marker is not their series': a pie's every slice
// has a DataFormat, most of them restating the series'.
function pointLinesOf(
  points: ReadonlyMap<number, FormatRecords>,
  whole: ChartLineStyle,
  auto: AutoLine,
  host: FormatHost,
): Pick<ChartSeries, 'pointLines'> {
  const pointLines = [...points].flatMap(([idx, f]) => {
    const line = lineOf(f, auto, host);
    return isSame(line, whole) ? [] : [{ idx, line }];
  });
  return pointLines.length > 0 ? { pointLines } : {};
}

function pointMarkersOf(
  points: ReadonlyMap<number, FormatRecords>,
  whole: ChartMarker,
  iss: number,
  host: FormatHost,
): Pick<ChartSeries, 'pointMarkers'> {
  const pointMarkers = [...points].flatMap(([idx, f]) => {
    const marker = markerOf(f, iss, host);
    return isSame(marker, whole) ? [] : [{ idx, marker }];
  });
  return pointMarkers.length > 0 ? { pointMarkers } : {};
}

const isSame = (a: object, b: object): boolean => JSON.stringify(a) === JSON.stringify(b);

const FRAME_WHITE = 'FFFFFF';

/** The chart area: its fill and its rule, neither where it writes no Frame. */
function frameOf(chart: ReadonlyArray<ChartNode>, host: FormatHost): Partial<Chart> {
  const frame = chart.find((n) => n.type === REC_FRAME);
  if (!frame) return {};
  const f = formatRecords(frame.kids);
  const fill = fillOf(f, FRAME_WHITE, host);
  const line = lineOf(f, autoRule(host.theme), host);
  return {
    ...(fill !== 'none' ? { frameFillHex: fill } : {}),
    ...(line.colorHex ? { frameLineHex: line.colorHex } : {}),
    ...(line.widthPt !== undefined ? { frameLineWidthPt: line.widthPt } : {}),
    ...(line.dash ? { frameLineDash: line.dash } : {}),
  };
}

/** The plot area: the Frame that stands after its PlotArea record. */
function plotAreaOf(axisGroup: ReadonlyArray<ChartNode>, host: FormatHost): Partial<Chart> {
  const at = axisGroup.findIndex((n) => n.type === REC_PLOTAREA);
  const frame = at < 0 ? undefined : axisGroup[at + 1];
  if (frame?.type !== REC_FRAME) return {};
  const f = formatRecords(frame.kids);
  const fill = fillOf(f, FRAME_WHITE, host);
  const line = lineOf(f, autoRule(host.theme), host);
  return {
    ...(fill !== 'none' ? { plotFillHex: fill } : {}),
    ...(line.none ? {} : { plotLine: line }),
  };
}

/** One axis of a chart's axis group, as its Axis record's block states it. */
interface BiffAxis {
  readonly line: ChartLineStyle;
  readonly deleted: boolean;
  /** Its major gridlines, `none` where it writes no AxisLine for them. */
  readonly grid: ChartLineStyle;
  /** §2.4.39 CatSerRange's fBetween: the value axis crosses between its tick marks, or on them. */
  readonly crossBetween?: 'between' | 'midCat';
}

function axisOf(
  axisGroup: ReadonlyArray<ChartNode>,
  wType: number,
  host: FormatHost,
): BiffAxis | undefined {
  const node = axisGroup.find((n) => n.type === REC_AXIS && u16(n.data, 0) === wType);
  if (!node) return undefined;
  // Each AxisLine names the part of the axis the LineFormat after it rules; the
  // streams of all of them stand together at the block's end.
  const { streams } = formatRecords(node.kids);
  const rule = (id: number): FormatRecords | undefined => {
    const at = node.kids.findIndex((n) => n.type === REC_AXISLINE && u16(n.data, 0) === id);
    return at < 0 ? undefined : { ...formatRecords(node.kids.slice(at + 1, at + 2)), streams };
  };
  const auto = autoRule(host.theme);
  const own = rule(LINE_AXIS);
  const grid = rule(LINE_MAJOR_GRIDLINES);
  const range = node.kids.find((n) => n.type === REC_CATSERRANGE)?.data;
  return {
    line: lineOf(own ?? { streams }, auto, host, LINE_AXIS),
    deleted: isDeletedAxisLine(own?.line),
    grid: grid ? lineOf(grid, auto, host, LINE_MAJOR_GRIDLINES) : { none: true },
    ...(range && range.length >= 8
      ? { crossBetween: (u16(range, 6) & 0x0001) !== 0 ? 'between' : 'midCat' }
      : {}),
  };
}

function axesOf(
  axisGroup: ReadonlyArray<ChartNode>,
  type: ChartType,
  host: FormatHost,
): Partial<Chart> {
  if (type === 'pie') return {};
  const cat = axisOf(axisGroup, AXIS_CATEGORY, host);
  const val = axisOf(axisGroup, AXIS_VALUE, host);
  return {
    ...(cat ? { catAxisLine: cat.line } : {}),
    ...(cat?.deleted ? { catAxisDeleted: true } : {}),
    ...(cat && type === 'scatter' ? { xGridLine: cat.grid } : {}),
    ...(cat && type !== 'scatter' && !cat.grid.none
      ? { catGridLine: cat.grid, ...(cat.crossBetween ? { crossBetween: cat.crossBetween } : {}) }
      : {}),
    ...(val ? { valAxisLine: val.line, gridLine: val.grid } : {}),
    ...(val?.deleted ? { valAxisDeleted: true } : {}),
  };
}

function legendSide(legend: ChartNode): 'b' | 'r' | 't' | 'l' | undefined {
  // §2.4.66 — inside the legend's own block (LD), the side it docks to.
  const layout = legend.kids.find((n) => n.type === REC_CRTLAYOUT12 && n.data.length >= 18);
  return layout ? LEGEND_SIDES[(u16(layout.data, 16) >> 1) & 0x0f] : undefined;
}

// The (row, col) cells of a range, in vector order (row-major) — a single-column
// or single-row range yields its values in order.
function rangeCells(range: Range): Array<[number, number]> {
  const out: Array<[number, number]> = [];
  for (let r = range.r0; r <= range.r1; r++) {
    for (let c = range.c0; c <= range.c1; c++) out.push([r, c]);
  }
  return out;
}

// Parse an AI formula's ptg into a single range: a PtgArea (0x05) or PtgRef
// (0x04), or their 3-D forms PtgArea3d (0x1B) and PtgRef3d (0x1A), which lead
// with the ixti of the sheet they read. A series name is a PtgRef3d to one cell
// (12843-1.xls's are). Anything else (a name, a multi-token formula) is
// unsupported → undefined.
function parseAreaPtg(rgce: Uint8Array): Range | undefined {
  if (rgce.length < 1) return undefined;
  const base = rgce[0]! & 0x1f;
  const threeD = base === 0x1b || base === 0x1a;
  const area = base === 0x1b || base === 0x05;
  if (!threeD && !area && base !== 0x04) return undefined;
  const off = threeD ? 3 : 1;
  if (off + (area ? 8 : 4) > rgce.length) return undefined;
  const sheet = threeD ? { ixti: u16(rgce, 1) } : {};
  if (!area) {
    const r = u16(rgce, off);
    const c = u16(rgce, off + 2) & 0x3fff;
    return { r0: r, r1: r, c0: c, c1: c, ...sheet };
  }
  return {
    r0: u16(rgce, off),
    r1: u16(rgce, off + 2),
    c0: u16(rgce, off + 4) & 0x3fff,
    c1: u16(rgce, off + 6) & 0x3fff,
    ...sheet,
  };
}

// §2.4.290 SeriesText — an unused u16, then a ShortXLUnicodeString (cch, flags,
// characters).
function parseSeriesText(d: Uint8Array): string {
  if (d.length < 4) return '';
  const cch = d[2]!;
  const high = (d[3]! & 0x01) !== 0;
  let s = '';
  if (high) {
    for (let i = 0; i < cch && 4 + i * 2 + 1 < d.length; i++) {
      s += String.fromCharCode(d[4 + i * 2]! | (d[4 + i * 2 + 1]! << 8));
    }
  } else {
    for (let i = 0; i < cch && 4 + i < d.length; i++) s += String.fromCharCode(d[4 + i]!);
  }
  return s;
}

function u16(d: Uint8Array, off: number): number {
  return (d[off] ?? 0) | ((d[off + 1] ?? 0) << 8);
}
