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
  ChartTextStyle,
  ChartTextStyles,
  ChartType,
} from '@/core/document-model';
import type { AutoLine, FormatHost, FormatRecords } from '@/excel/xls/biff-chart-format';
import type { WorksheetCell, XlsxFont } from '@/core/spreadsheet-model';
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
import { hanFaceOfName, langOfCharset } from '@/core/fonts/scripts';
import { numberFormatCode } from '@/core/number-format';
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
  /** The number format its categories AI states over their cells' own. */
  readonly categoryFormat?: number;
  readonly nameRef?: Range;
  readonly nameText?: string;
}

/** A series' formats: its own, its place in the plot order, and its points'. */
interface SeriesFormats {
  readonly whole: FormatRecords;
  readonly iss: number;
  readonly points: ReadonlyMap<number, FormatRecords>;
}

/** One of a chart's groups: the series of one type over one pair of axes. */
interface ChartGroup {
  readonly kids: ReadonlyArray<ChartNode>;
  readonly type: ChartType;
  /** The record that names its type: Bar, Line, Pie, … */
  readonly typeRecord?: ChartNode;
  /** Whether {@link VARIED} is set of it. */
  readonly varied: boolean;
  /** Whether it plots against the second axis group. */
  readonly secondary: boolean;
  /** What a series' SerToCrt names it by. */
  readonly id: number;
}

/** What a chart substream is read against. */
export interface BiffChartHost extends Partial<FormatHost> {
  /** The workbook's number format codes by id, its own ones. */
  readonly numFmts?: ReadonlyMap<number, string>;
  /** The workbook's fonts, as its Font records are numbered. */
  readonly fonts?: ReadonlyArray<XlsxFont>;
  /**
   * A cell that holds no text as a sheet prints it: in the format `code`, else
   * in its own. Absent, the stored value stands.
   */
  readonly cellText?: (cell: WorksheetCell, code?: string) => string;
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
const REC_LINE = 0x1018;
const REC_PIE = 0x1019;
const REC_AREA = 0x101a;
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
const REC_VALUERANGE = 0x101f;
const REC_IFMTRECORD = 0x104e;
const REC_TICK = 0x101e;
const REC_TEXT = 0x1025;
const REC_DEFAULTTEXT = 0x1024;
const REC_FONTX = 0x1026;
const REC_OBJECTLINK = 0x1027;
const REC_SERTOCRT = 0x1045;
const REC_SERAUXTREND = 0x104b;
const REC_SERAUXERRBAR = 0x105b;
const REC_SHTPROPS = 0x1044;
// MS-XLS §2.4.182 ObjectLink's wLinkObj: what a Text is the title of.
const TITLE_OF_CHART = 1;
const TITLE_OF_VALUES = 2;
const TITLE_OF_CATEGORIES = 3;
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
// MS-XLS §2.4.29 BRAI's fUnlinkedIfmt: its ifmt stands over the cells' formats.
const AI_UNLINKED_FORMAT = 1;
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

  const parents = chart.filter((n) => n.type === REC_AXISPARENT);
  const primary = parents.find((n) => u16(n.data, 0) === 0)?.kids ?? parents[0]?.kids ?? chart;
  const secondary = parents.find((n) => u16(n.data, 0) === 1)?.kids;
  const groups = [...chartGroups(primary, false), ...chartGroups(secondary ?? [], true)];
  const onPrimary = groups.filter((g) => !g.secondary);
  // Bars carry a combo's lines, whichever group is written first.
  const main = onPrimary.find((g) => g.type === 'bar') ?? onPrimary[0] ?? groups[0];
  const type = main?.type ?? 'unknown';
  const mdBlank = chart.find((n) => n.type === REC_SHTPROPS)?.data[2];
  const dispBlanksAs = mdBlank === undefined ? undefined : BLANKS_AS[mdBlank];

  // The data cache's values block: per series (a Number's col), its points (rw).
  const cached = dataCache(top === chart ? top : [...chart, ...top]);
  const source = new CellSource(cells, sharedStrings, sheetCells, host.cellText);
  const formatOf = seriesFormats(seriesNodes);
  const plotted = plottedSeries(seriesNodes, groups, formatOf);

  const formatCode = (id: number | undefined): string | undefined =>
    id === undefined ? undefined : numberFormatCode(id, host.numFmts ?? new Map());
  // Dates that label the categories stand in their cells as serials: the axis
  // writes them in its own format where it states one, else in the cells'
  // (12843-1.xls's in "1月14日").
  const axisFormat = primary
    .find((n) => n.type === REC_AXIS && u16(n.data, 0) === AXIS_CATEGORY)
    ?.kids.find((n) => n.type === REC_IFMTRECORD);
  let categories: ReadonlyArray<string> = [];
  const series: Array<ChartSeries> = [];
  for (const { index, group } of plotted) {
    const refs = seriesRefs(seriesNodes[index]!);
    const { values: valueRange, categories: categoryRange, nameRef } = refs;
    const fromCells = valueRange && !refs.literal ? rangeCells(valueRange) : undefined;
    const values = fromCells
      ? fromCells.map(([r, c]) => source.number(valueRange!, r, c))
      : Array.from(cached.get(index) ?? [], (n: number | undefined) => n ?? 0);
    const blanks =
      dispBlanksAs && fromCells
        ? fromCells.flatMap(([r, c], k) => (source.isEmpty(valueRange!, r, c) ? [k] : []))
        : [];
    if (categoryRange && categories.length === 0) {
      const stated = axisFormat ? u16(axisFormat.data, 0) : refs.categoryFormat;
      const code = stated === undefined ? undefined : (formatCode(stated) ?? 'General');
      categories = rangeCells(categoryRange).map(([r, c]) =>
        source.text(categoryRange, r, c, code),
      );
    }
    const xValues =
      group?.type === 'scatter' && categoryRange
        ? rangeCells(categoryRange).map(([r, c]) => source.number(categoryRange, r, c))
        : undefined;
    const name =
      refs.nameText ?? (nameRef ? source.text(nameRef, nameRef.r0, nameRef.c0) : undefined);
    const groupType = group?.type ?? type;
    const alone = plotted.filter((s) => s.group === group).length === 1;
    const varied =
      group?.varied === true && (groupType === 'pie' || (groupType === 'bar' && alone));
    series.push({
      values,
      ...(xValues ? { xValues } : {}),
      ...(groupType === type ? {} : { type: groupType }),
      ...(group?.secondary ? { secondaryAxis: true } : {}),
      ...(blanks.length > 0 ? { blanks } : {}),
      ...(name ? { name } : {}),
      ...paintOf(formatOf(index, group), groupType, varied ? values.length : 0, formats),
    });
  }
  if (series.every((s) => s.values.length === 0)) return undefined;

  const legendNode = groups.flatMap((g) => g.kids).find((n) => n.type === REC_LEGEND);
  // A data table (Dat, [MS-XLS] §2.4.73) names the series under the plot, beside
  // their keys. We draw no such table, so a legend there names them instead:
  // 12843-1.xls's charts have the table and no legend.
  const tableKeys = chart.some(
    (n) => n.type === REC_DAT && (u16(n.data, 0) & DAT_SHOWS_KEYS) !== 0,
  );
  const title = titleOf(chart, TITLE_OF_CHART);
  // Where an axis states no format its labels take the first values' own.
  const sourceFormat = (secondaryAxis: boolean): string | undefined => {
    const first = plotted.find((s) => (s.group?.secondary ?? false) === secondaryAxis);
    const ai = first && seriesNodes[first.index]!.find((n) => n.type === REC_AI && n.data[0] === 1);
    return formatCode(ai ? u16(ai.data, 4) : undefined);
  };
  const linked = { primary: sourceFormat(false), secondary: sourceFormat(true), formatCode };
  return {
    type,
    ...(title ? { title } : {}),
    ...textOf(chart, primary, secondary, legendNode, host.fonts ?? []),
    categories,
    series,
    // A chart has a legend only where it writes a Legend record: so Excel for
    // Mac writes the BIFF8 it saves from our probes x8f (none) and x8n.
    hasLegend: legendNode !== undefined || tableKeys,
    ...(groups.some((g) => g.type === 'line') ? { lineMarkers: true } : {}),
    ...(type === 'scatter' ? { scatterStyle: 'lineMarker' } : {}),
    ...(dispBlanksAs ? { dispBlanksAs } : {}),
    ...(legendNode ? { legendPos: legendSide(legendNode) } : {}),
    ...frameOf(chart, formats),
    ...plotAreaOf(primary, formats),
    ...axesOf(primary, type, formats, linked),
    ...(secondary && series.some((s) => s.secondaryAxis)
      ? secondaryAxisOf(secondary, formats, linked)
      : {}),
    ...arrangementOf(main?.typeRecord),
  };
}

/** The chart groups of one axis group; a stream with no ChartFormat is one group itself. */
function chartGroups(
  axisGroup: ReadonlyArray<ChartNode>,
  secondary: boolean,
): ReadonlyArray<ChartGroup> {
  const nodes = axisGroup.filter((n) => n.type === REC_CHARTFORMAT);
  const groupOf = (kids: ReadonlyArray<ChartNode>, format?: ChartNode): ChartGroup => {
    const typeRecord = kids.find((n) => n.type in TYPE_OF_RECORD);
    return {
      kids,
      type: typeRecord ? TYPE_OF_RECORD[typeRecord.type]! : 'unknown',
      ...(typeRecord ? { typeRecord } : {}),
      varied: format !== undefined && (u16(format.data, 16) & VARIED) !== 0,
      secondary,
      id: format ? u16(format.data, 18) : 0,
    };
  };
  if (nodes.length > 0) return nodes.map((n) => groupOf(n.kids, n));
  return axisGroup.length > 0 ? [groupOf(axisGroup)] : [];
}

/**
 * The series that plot, in the order they do: each group's together, by their
 * place in the plot order (DataFormat's iss). A trendline and error bars are
 * series too, told by the record that ties them to the one they stand on; we
 * draw neither.
 */
function plottedSeries(
  seriesNodes: ReadonlyArray<ReadonlyArray<ChartNode>>,
  groups: ReadonlyArray<ChartGroup>,
  formatOf: (index: number) => SeriesFormats,
): ReadonlyArray<{ readonly index: number; readonly group: ChartGroup | undefined }> {
  return seriesNodes
    .flatMap((node, index) => {
      if (node.some((n) => n.type === REC_SERAUXTREND || n.type === REC_SERAUXERRBAR)) return [];
      const link = node.find((n) => n.type === REC_SERTOCRT);
      const at = link ? groups.findIndex((g) => g.id === u16(link.data, 0)) : 0;
      const place = Math.max(at, 0);
      return [{ index, group: groups[place], place, iss: formatOf(index).iss }];
    })
    .sort((a, b) => a.place - b.place || a.iss - b.iss || a.index - b.index);
}

/** How a group's bars, lines or areas stand together, and a pie's turn and hole. */
function arrangementOf(typeRecord: ChartNode | undefined): Partial<Chart> {
  if (!typeRecord) return {};
  const { type, data } = typeRecord;
  const stackedBy = (flags: number): Pick<Chart, 'grouping'> =>
    (flags & 1) === 0 ? {} : { grouping: (flags & 2) !== 0 ? 'percentStacked' : 'stacked' };
  if (type === REC_BAR) {
    const grbit = u16(data, 4);
    const overlap = (u16(data, 0) << 16) >> 16;
    return {
      barDir: (grbit & 1) !== 0 ? 'bar' : 'col',
      ...stackedBy(grbit >> 1),
      gapPercent: u16(data, 2),
      ...(overlap !== 0 ? { overlapPercent: -overlap } : {}),
    };
  }
  if (type === REC_LINE || type === REC_AREA) return stackedBy(u16(data, 0));
  if (type !== REC_PIE) return {};
  const angle = u16(data, 0);
  return {
    ...(angle > 0 ? { firstSliceAngle: angle } : {}),
    ...(u16(data, 2) > 0 ? { doughnut: true } : {}),
  };
}

/** The Text record tied to `what`: a title of the chart or of an axis. */
function titleNode(nodes: ReadonlyArray<ChartNode>, what: number): ChartNode | undefined {
  return nodes.find(
    (n) =>
      n.type === REC_TEXT &&
      n.kids.some((k) => k.type === REC_OBJECTLINK && u16(k.data, 0) === what),
  );
}

/** What that record says. */
function titleOf(nodes: ReadonlyArray<ChartNode>, what: number): string | undefined {
  const text = titleNode(nodes, what)?.kids.find((k) => k.type === REC_SERIESTEXT);
  return (text && parseSeriesText(text.data)) || undefined;
}

/**
 * The East Asian face and language of each part of a chart's text: of the font
 * its FontX names (MS-XLS §2.4.123), else of the chart's default text's, else of
 * the workbook's first. A Font record states the character set it is for:
 * 12843-1.xls sets its charts in fonts of 136, Big5.
 */
function textOf(
  chart: ReadonlyArray<ChartNode>,
  primary: ReadonlyArray<ChartNode>,
  secondary: ReadonlyArray<ChartNode> | undefined,
  legend: ChartNode | undefined,
  fonts: ReadonlyArray<XlsxFont>,
): Pick<Chart, 'text'> {
  const fontOf = (node: ChartNode | undefined): XlsxFont | undefined => {
    const fontX = node?.kids.find((k) => k.type === REC_FONTX);
    return fontX && fonts[u16(fontX.data, 0)];
  };
  const text = (nodes: ReadonlyArray<ChartNode>): ChartNode | undefined =>
    nodes.find((n) => n.type === REC_TEXT);
  const defaults = chart[chart.findIndex((n) => n.type === REC_DEFAULTTEXT) + 1];
  const base = (defaults?.type === REC_TEXT ? fontOf(defaults) : undefined) ?? fonts[0];
  const axis = (group: ReadonlyArray<ChartNode>, wType: number): ChartNode | undefined =>
    group.find((n) => n.type === REC_AXIS && u16(n.data, 0) === wType);
  const nodes: Record<keyof ChartTextStyles, ChartNode | undefined> = {
    title: titleNode(chart, TITLE_OF_CHART),
    legend: text(legend?.kids ?? []),
    catAxis: axis(primary, AXIS_CATEGORY),
    valAxis: axis(primary, AXIS_VALUE),
    secondaryValAxis: axis(secondary ?? [], AXIS_VALUE),
    catAxisTitle: titleNode(primary, TITLE_OF_CATEGORIES),
    valAxisTitle: titleNode(primary, TITLE_OF_VALUES),
    secondaryValAxisTitle: titleNode(secondary ?? [], TITLE_OF_VALUES),
    dataLabels: undefined,
  };
  const styles = Object.entries(nodes).flatMap(([role, node]) => {
    const font = fontOf(node) ?? base;
    const eastAsia = hanFaceOfName(font?.name) ? font?.name : undefined;
    const eastAsianLang = langOfCharset(font?.charset);
    if (eastAsia === undefined && eastAsianLang === undefined) return [];
    const style: ChartTextStyle = {
      ...(eastAsia !== undefined ? { eastAsia } : {}),
      ...(eastAsianLang !== undefined ? { eastAsianLang } : {}),
    };
    return [[role, style] as const];
  });
  return styles.length > 0 ? { text: Object.fromEntries(styles) } : {};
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
  const labels = link(2);
  const categories = rangeOf(labels);
  const unlinked = labels !== undefined && (u16(labels, 2) & AI_UNLINKED_FORMAT) !== 0;
  return {
    literal: link(1)?.[1] === AI_RT_LITERAL,
    ...(values ? { values } : {}),
    ...(categories ? { categories } : {}),
    ...(unlinked ? { categoryFormat: u16(labels, 4) } : {}),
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
  readonly #printed: (cell: WorksheetCell, code?: string) => string;

  constructor(
    cells: ReadonlyArray<WorksheetCell>,
    strings: ReadonlyArray<string>,
    sheetCells: (ixti: number) => ReadonlyArray<WorksheetCell> | undefined,
    printed: (cell: WorksheetCell, code?: string) => string = (cell) => cell.rawValue,
  ) {
    this.#cells = cells;
    this.#strings = strings;
    this.#sheetCells = sheetCells;
    this.#printed = printed;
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

  /** A cell's text; a number's in the format `code`, else in the cell's own. */
  text(range: Range, r: number, c: number, code?: string): string {
    const cell = this.#at(range, r, c);
    if (!cell) return '';
    if (cell.type === 's') return this.#strings[Number(cell.rawValue)] ?? '';
    if (cell.type === 'inlineStr') return cell.inlineText ?? '';
    return this.#printed(cell, cell.type === 'n' ? code : undefined);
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
 * its series that have none of their own.
 */
function seriesFormats(
  seriesNodes: ReadonlyArray<ReadonlyArray<ChartNode>>,
): (index: number, group?: ChartGroup) => SeriesFormats {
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
  return (index, group) => {
    const byDefault = formatRecords(group?.kids.find((n) => n.type === REC_DATAFORMAT)?.kids ?? []);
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
  /** §2.4.39 CatSerRange: how the value axis crosses it, and whether it runs backwards. */
  readonly categories?: {
    readonly crossBetween: 'between' | 'midCat';
    readonly crossedAtMax: boolean;
    readonly reversed: boolean;
  };
  /** §2.4.341 ValueRange: what its author fixed, and where the other axis crosses it. */
  readonly values?: {
    readonly min?: number;
    readonly max?: number;
    readonly majorUnit?: number;
    readonly crossedAt?: 'max' | number;
  };
  /** §2.4.143 — the format of its labels; absent, their source's own. */
  readonly ifmt?: number;
  /** §2.4.327 Tick's tlt: where its labels stand. */
  readonly labels?: 'none' | 'low' | 'high';
}

/** The number formats an axis' labels take. */
interface AxisFormats {
  readonly primary: string | undefined;
  readonly secondary: string | undefined;
  readonly formatCode: (id: number | undefined) => string | undefined;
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
  const dataOf = (type: number): Uint8Array | undefined =>
    node.kids.find((n) => n.type === type)?.data;
  const range = dataOf(REC_CATSERRANGE);
  const values = valueAxisRange(dataOf(REC_VALUERANGE));
  const format = dataOf(REC_IFMTRECORD);
  const labels = LABELS_AT[dataOf(REC_TICK)?.[2] ?? -1];
  return {
    line: lineOf(own ?? { streams }, auto, host, LINE_AXIS),
    deleted: isDeletedAxisLine(own?.line),
    grid: grid ? lineOf(grid, auto, host, LINE_MAJOR_GRIDLINES) : { none: true },
    ...(range && range.length >= 8
      ? {
          categories: {
            crossBetween: (u16(range, 6) & 0x0001) !== 0 ? 'between' : 'midCat',
            crossedAtMax: (u16(range, 6) & 0x0002) !== 0,
            reversed: (u16(range, 6) & 0x0004) !== 0,
          },
        }
      : {}),
    ...(values ? { values } : {}),
    ...(format ? { ifmt: u16(format, 0) } : {}),
    ...(labels ? { labels } : {}),
  };
}

const LABELS_AT: Readonly<Record<number, 'none' | 'low' | 'high'>> = {
  0: 'none',
  1: 'low',
  2: 'high',
};

// §2.4.341 — five doubles (the ends, the steps, the crossing), then the flags of
// those left automatic. A logarithmic axis (bit 5) states them as powers; we
// draw it linear, over its data.
function valueAxisRange(data: Uint8Array | undefined): BiffAxis['values'] {
  if (!data || data.length < 42) return undefined;
  const flags = u16(data, 40);
  if ((flags & 0x20) !== 0) return undefined;
  const view = new DataView(data.buffer, data.byteOffset, data.length);
  const stated = (bit: number, at: number): number | undefined => {
    const n = view.getFloat64(at, true);
    return (flags & bit) === 0 && Number.isFinite(n) ? n : undefined;
  };
  const min = stated(0x01, 0);
  const max = stated(0x02, 8);
  const majorUnit = stated(0x04, 16);
  const crossedAt = (flags & 0x80) !== 0 ? 'max' : stated(0x10, 32);
  return {
    ...(min !== undefined ? { min } : {}),
    ...(max !== undefined ? { max } : {}),
    ...(majorUnit !== undefined && majorUnit > 0 ? { majorUnit } : {}),
    ...(crossedAt !== undefined ? { crossedAt } : {}),
  };
}

function axesOf(
  axisGroup: ReadonlyArray<ChartNode>,
  type: ChartType,
  host: FormatHost,
  formats: AxisFormats,
): Partial<Chart> {
  if (type === 'pie') return {};
  const cat = axisOf(axisGroup, AXIS_CATEGORY, host);
  const val = axisOf(axisGroup, AXIS_VALUE, host);
  const catAxisTitle = titleOf(axisGroup, TITLE_OF_CATEGORIES);
  const valAxisTitle = titleOf(axisGroup, TITLE_OF_VALUES);
  const format = val?.ifmt === undefined ? formats.primary : formats.formatCode(val.ifmt);
  const xFormat = formats.formatCode(cat?.ifmt);
  const ends = val?.values;
  const xEnds = type === 'scatter' ? cat?.values : undefined;
  return {
    ...(catAxisTitle ? { catAxisTitle } : {}),
    ...(valAxisTitle ? { valAxisTitle } : {}),
    ...(ends?.min !== undefined ? { valAxisMin: ends.min } : {}),
    ...(ends?.max !== undefined ? { valAxisMax: ends.max } : {}),
    ...(ends?.majorUnit !== undefined ? { valAxisMajorUnit: ends.majorUnit } : {}),
    ...(ends?.crossedAt !== undefined ? { catAxisCrosses: ends.crossedAt } : {}),
    ...(xEnds?.min !== undefined ? { xAxisMin: xEnds.min } : {}),
    ...(xEnds?.max !== undefined ? { xAxisMax: xEnds.max } : {}),
    ...(xEnds?.majorUnit !== undefined ? { xAxisMajorUnit: xEnds.majorUnit } : {}),
    ...(format ? { numberFormat: format } : {}),
    ...(type === 'scatter' && xFormat ? { xNumberFormat: xFormat } : {}),
    ...(cat?.labels ? { catTickLabelPos: cat.labels } : {}),
    ...(cat?.categories?.reversed ? { catAxisReversed: true } : {}),
    ...(cat?.categories?.crossedAtMax ? { valAxisCrosses: 'max' } : {}),
    ...(cat ? { catAxisLine: cat.line } : {}),
    ...(cat?.deleted ? { catAxisDeleted: true } : {}),
    ...(cat && type === 'scatter' ? { xGridLine: cat.grid } : {}),
    ...(cat && type !== 'scatter' && !cat.grid.none
      ? {
          catGridLine: cat.grid,
          ...(cat.categories ? { crossBetween: cat.categories.crossBetween } : {}),
        }
      : {}),
    ...(val ? { valAxisLine: val.line, gridLine: val.grid } : {}),
    ...(val?.deleted ? { valAxisDeleted: true } : {}),
  };
}

/** The value axis of the second axis group, drawn opposite the first's. */
function secondaryAxisOf(
  axisGroup: ReadonlyArray<ChartNode>,
  host: FormatHost,
  formats: AxisFormats,
): Partial<Chart> {
  const val = axisOf(axisGroup, AXIS_VALUE, host);
  if (!val) return {};
  const title = titleOf(axisGroup, TITLE_OF_VALUES);
  const format = val.ifmt === undefined ? formats.secondary : formats.formatCode(val.ifmt);
  const { min, max, majorUnit } = val.values ?? {};
  return {
    secondaryValAxisLine: val.line,
    ...(val.deleted ? { secondaryValAxisDeleted: true } : {}),
    ...(title ? { secondaryValAxisTitle: title } : {}),
    ...(min !== undefined ? { secondaryValAxisMin: min } : {}),
    ...(max !== undefined ? { secondaryValAxisMax: max } : {}),
    ...(majorUnit !== undefined ? { secondaryValAxisMajorUnit: majorUnit } : {}),
    ...(format ? { secondaryNumberFormat: format } : {}),
  };
}

/**
 * The side a legend stands on: the one its CrtLayout12 docks it to (§2.4.66),
 * or, in a file from before Excel 2007, the edge of the chart its rectangle
 * stands nearest (§2.4.152: in 4000ths of the chart).
 */
function legendSide(legend: ChartNode): 'b' | 'r' | 't' | 'l' {
  const layout = legend.kids.find((n) => n.type === REC_CRTLAYOUT12 && n.data.length >= 18);
  const docked = layout && LEGEND_SIDES[(u16(layout.data, 16) >> 1) & 0x0f];
  if (docked) return docked;
  const [x, y, w, h] = [0, 4, 8, 12].map((at) => u16(legend.data, at)) as [
    number,
    number,
    number,
    number,
  ];
  const room = { r: 4000 - x - w, b: 4000 - y - h, l: x, t: y };
  const sides = ['r', 'b', 'l', 't'] as const;
  return sides.reduce((near, side) => (room[side] < room[near] ? side : near));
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
