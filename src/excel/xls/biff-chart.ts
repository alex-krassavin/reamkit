// BIFF chart reader (XLS-6) — a `.xls` embedded chart is a nested BOF…EOF
// substream of chart records. A BIFF chart references worksheet ranges through
// its AI records, and we read those values straight from the cells, as an .xlsx
// chart's that caches none (chart-cells). A series whose AI says its data
// is literal (an xlsx c:numLit saved as BIFF8) has no range: its values stand
// in the chart's own data cache, the SIIndex blocks of Number records after the
// series. We pull the chart type, each series' values, the shared categories,
// the series names and the formats of what is drawn (biff-chart-format), and
// map them onto the Chart model the renderer draws.

import type {
  Chart,
  ChartAxisMarks,
  ChartBarShape,
  ChartBox,
  ChartBubbles,
  ChartDataLabels,
  ChartDataPoint,
  ChartDateAxis,
  ChartDepthView,
  ChartErrorBars,
  ChartLegendEntry,
  ChartLineGroup,
  ChartLineStyle,
  ChartMarker,
  ChartOfPie,
  ChartPlacements,
  ChartSeries,
  ChartSeriesAxis,
  ChartSurface,
  ChartTextStyle,
  ChartTextStyles,
  ChartTickMark,
  ChartTimeUnit,
  ChartTrendLabel,
  ChartTrendline,
  ChartType,
  ChartUndrawn,
  ChartView3D,
} from '@/core/document-model';
import type { ChartArea, ChartSheet } from '@/excel/chart-cells';
import type { AutoLine, FormatHost, FormatRecords } from '@/excel/xls/biff-chart-format';
import type { WorksheetCell, XlsxFont } from '@/core/spreadsheet-model';
import type { ChartCell, ChartCellColumn } from '@/core/drawingml/chart-caches';
import {
  AUTO_BAR_OUTLINE,
  AUTO_RULE,
  areaFillOf,
  autoFillColor,
  autoMinorGrid,
  autoRule,
  autoSeriesLine,
  explosionOf,
  fillOf,
  formatRecords,
  invertedFillOf,
  isDeletedAxisLine,
  lineOf,
  markerOf,
  rgbAt,
  undrawnFill,
} from '@/excel/xls/biff-chart-format';
import { categoryLevels, nameOfCells } from '@/core/drawingml/chart-caches';
import { hanFaceOfName, langOfCharset } from '@/core/fonts/scripts';
import { numberFormatCode } from '@/core/number-format';
import { ChartCells, referenceTo } from '@/excel/chart-cells';
import { isSerial, printsDate } from '@/core/drawingml/chart-date-axis';
import { formatterOf } from '@/core/drawingml/chart-geometry';
import { withFill } from '@/core/drawingml/chart-fill';
import { AUTO_DOWN_BAR, AUTO_UP_BAR, pointsPerSeries } from '@/core/drawingml/chart-parser';
import { NO_LABELS, hasLoneKeys, seriesLabels } from '@/excel/xls/biff-chart-labels';
import { axesFrame, legendPlace, plotPlace, titlePlace } from '@/excel/xls/biff-chart-places';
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

/** The ranges a formula names, one after another: a union's are several. */
type Ranges = ReadonlyArray<Range>;

interface SeriesRefs {
  readonly values?: Ranges;
  /** The values AI's rt says they are literal: they stand in the data cache. */
  readonly literal: boolean;
  readonly categories?: Ranges;
  /** The number format its categories AI states over their cells' own. */
  readonly categoryFormat?: number;
  /** The cells its bubbles' sizes stand in. */
  readonly sizes?: Ranges;
  readonly nameRef?: Ranges;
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
  /** A cell that holds no text as its sheet prints it. Absent, the stored value stands. */
  readonly cellText?: (cell: WorksheetCell) => string;
  /** The code of the number format a cell prints in, or `undefined` for General. */
  readonly cellFormat?: (cell: WorksheetCell) => string | undefined;
  /**
   * A 3-D reference's sheet by its ExternSheet index: `null` where it is none of
   * this workbook's, when what the chart caches stands for its cells, and
   * `undefined` where the index names nothing, when the host's cells do.
   */
  readonly sheetOf?: (ixti: number) => ChartSheet | null | undefined;
  /** The name of one of the workbook's sheets. */
  readonly sheetName?: (sheet: ChartSheet) => string | undefined;
  /** Whether the workbook's dates count from 1904. */
  readonly date1904?: boolean;
}

// Chart-type group records (MS-XLS §2.4.*).
const TYPE_OF_RECORD: Readonly<Record<number, ChartType>> = {
  0x1017: 'bar',
  0x1018: 'line',
  0x1019: 'pie',
  0x101a: 'area',
  0x101b: 'scatter',
  0x103e: 'radar',
  0x1040: 'radar',
  0x1061: 'pie',
  0x103f: 'surface',
};
const REC_SCATTER = 0x101b;
// MS-XLS §2.4.243 Scatter's fBubbles, the points are bubbles, and
// fShowNegBubbles; and its wBubbleSize where a size is a bubble's width.
const SCATTERS_BUBBLES = 1;
const SCATTER_SHOWS_NEGATIVE = 2;
const SIZE_IS_WIDTH = 2;
// MS-XLS §2.4.251 SerFmt's f3DBubbles.
const REC_SERFMT = 0x105d;
const BUBBLES_IN_3D = 2;
const REC_CHART3D = 0x103a;
const REC_CHART3DBARSHAPE = 0x105f;
// MS-XLS §2.4.46 Chart3d's fPerspective, the axes are seen in one and not square
// to each other; fCluster, its bars stand side by side and not one series behind
// another; and f3DScaling, the height is left to the application.
const SEEN_IN_PERSPECTIVE = 1;
const IS_CLUSTERED = 2;
const HEIGHT_IS_AUTOMATIC = 4;
const REC_SURF = 0x103f;
// MS-XLS Surf's fFillSurface: its bands are filled, and not its lines alone.
const SURFACE_IS_FILLED = 1;
const REC_CRTLINE = 0x101c;
const REC_DROPBAR = 0x103d;
const REC_BAR = 0x1017;
const REC_LINE = 0x1018;
const REC_PIE = 0x1019;
const REC_AREA = 0x101a;
// MS-XLS §2.4.25 BopPop, a pie or a bar of pie, and §2.4.26 BopPopCustom, whose
// bits say which of its points stand in the second plot.
const REC_BOPPOP = 0x1061;
const REC_BOPPOPCUSTOM = 0x1067;
const REC_RADAR = 0x103e;
const REC_RADARAREA = 0x1040;
// MS-XLS Radar's and RadarArea's fRdrAxLab: the categories are named round it.
const RADAR_NAMES_CATEGORIES = 0x01;
const REC_CHART = 0x1002;
const REC_SERIES = 0x1003;
const REC_AI = 0x1051;
const REC_SERIESTEXT = 0x100d;
const REC_SIINDEX = 0x1065;
const REC_CHARTFORMAT = 0x1014;
const REC_LEGEND = 0x1015;
const REC_DAT = 0x1063;
const [DAT_ROW_RULES, DAT_COLUMN_RULES, DAT_OUTLINE, DAT_SHOWS_KEYS] = [1, 2, 4, 8] as const;
const REC_AXISPARENT = 0x1041;
const REC_AXIS = 0x101d;
const REC_AXISLINE = 0x1021;
// MS-XLS Axis's wType: the value axis (a scatter's upright one), the category
// axis (a scatter's lying one), and the axis a surface's series stand along.
const AXIS_VALUE = 1;
const AXIS_CATEGORY = 0;
const AXIS_SERIES = 2;
// MS-XLS AxisLine's id: the axis itself, its major gridlines and its minor ones.
const LINE_AXIS = 0;
const LINE_MAJOR_GRIDLINES = 1;
const LINE_MINOR_GRIDLINES = 2;
const LINE_WALLS = 3;
const REC_NUMBER = 0x0203;
const REC_BEGIN = 0x1033;
const REC_END = 0x1034;
const REC_FRAME = 0x1032;
const REC_LEGENDEXCEPTION = 0x1043;
const REC_PLOTAREA = 0x1035;
const REC_DATAFORMAT = 0x1006;
const REC_CRTLAYOUT12 = 0x089d;
const REC_CATSERRANGE = 0x1020;
const REC_CATLAB = 0x0856;
const REC_AXCEXT = 0x1062;
const REC_VALUERANGE = 0x101f;
const REC_IFMTRECORD = 0x104e;
const REC_TICK = 0x101e;
const REC_TEXT = 0x1025;
const REC_DEFAULTTEXT = 0x1024;
const REC_FONTX = 0x1026;
const REC_OBJECTLINK = 0x1027;
const REC_SERTOCRT = 0x1045;
const REC_SERPARENT = 0x104a;
const REC_SERAUXTREND = 0x104b;
const REC_SERAUXERRBAR = 0x105b;
const REC_SHTPROPS = 0x1044;
// MS-XLS §2.4.182 ObjectLink's wLinkObj: what a Text is the title of.
const TITLE_OF_CHART = 1;
const TITLE_OF_VALUES = 2;
const TITLE_OF_CATEGORIES = 3;
const TITLE_OF_SERIES_AXIS = 7;
const LABEL_OF_SERIES = 4;
// MS-XLS DataFormat's xi: the whole series, not one of its points.
const WHOLE_SERIES = 0xffff;
// MS-XLS §2.4.48 ChartFormat's fVaried: each point its own automatic colour.
const VARIED = 0x0001;
// MS-XLS §2.4.261 ShtProps's mdBlank: empty cells not plotted, plotted as
// zero, or interpolated (§21.2.2.42's gap, zero and span).
const BLANKS_AS: ReadonlyArray<'gap' | 'span' | undefined> = ['gap', undefined, 'span'];
// MS-XLS §2.4.66 CrtLayout12's autolayouttype: the side, or the corner, a legend docks to.
const LEGEND_SIDES: ReadonlyArray<NonNullable<Chart['legendPos']>> = ['b', 'tr', 't', 'r', 'l'];
// MS-XLS AI's rt: the data stands in the chart's cache, not in a range.
const AI_RT_LITERAL = 1;
// MS-XLS §2.4.29 BRAI's fUnlinkedIfmt: its ifmt stands over the cells' formats.
const AI_UNLINKED_FORMAT = 1;
// ShtProps' fPlotVisOnly: the cells of hidden rows and columns are not plotted.
const PLOTS_VISIBLE_ONLY = 2;
// MS-XLS SIIndex's numIndex: the cache block that holds the series' values.
const SI_VALUES = 1;
const SI_BUBBLE_SIZES = 3;

/**
 * Parse a BIFF chart substream (XLS-6) into a {@link Chart}. The series values
 * are read straight from the host sheet's cells through each series' AI ranges,
 * or, for a series whose values AI says they are literal, from the chart's own
 * data cache.
 *
 * @param records       The chart substream's records (between its BOF…EOF).
 * @param sheet         The host sheet's cells (the value source for AI ranges).
 * @param sharedStrings The workbook shared strings (for category / name text).
 * @param host          The workbook's palette, theme and other sheets.
 * @returns The chart, or `undefined` when there are no series to plot.
 */
export function parseBiffChart(
  records: ReadonlyArray<Rec>,
  sheet: ChartSheet,
  sharedStrings: ReadonlyArray<string>,
  host: BiffChartHost = {},
): Chart | undefined {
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
  const shtProps = chart.find((n) => n.type === REC_SHTPROPS)?.data;
  const plotBox = plotPlace(chart, primary);
  const mdBlank = shtProps?.[2];
  const dispBlanksAs = mdBlank === undefined ? undefined : BLANKS_AS[mdBlank];

  // The data cache's values block: per series (a Number's col), its points (rw).
  const cache = top === chart ? top : [...chart, ...top];
  const cached = dataCache(cache, SI_VALUES);
  const source = new ChartCells(
    {
      text: (cell) => {
        if (cell.type === 's') return sharedStrings[Number(cell.rawValue)] ?? '';
        if (cell.type === 'inlineStr') return cell.inlineText ?? '';
        return host.cellText?.(cell) ?? cell.rawValue;
      },
      formatCode: (cell) => host.cellFormat?.(cell) ?? 'General',
    },
    host.date1904 ?? false,
  );
  const visibleOnly = shtProps === undefined || (u16(shtProps, 0) & PLOTS_VISIBLE_ONLY) !== 0;
  const most = pointsPerSeries(seriesNodes.length);
  // The cells of a formula's ranges by column: of the sheet its 3-D reference
  // names, as a chart sheet's every range does (12843-1.xls's seventeen read the
  // sheets beside them), and of the host sheet otherwise.
  const areasOf = (ranges: Ranges | undefined): ReadonlyArray<ChartArea> | undefined => {
    if (!ranges) return undefined;
    const areas: Array<ChartArea> = [];
    for (const { r0, r1, c0, c1, ixti } of ranges) {
      const named = ixti === undefined ? undefined : host.sheetOf?.(ixti);
      if (named === null) return undefined;
      areas.push({
        sheet: named ?? sheet,
        startRow: r0,
        endRow: r1,
        startColumn: c0,
        endColumn: c1,
      });
    }
    return areas;
  };
  const cellsOf = (
    ranges: Ranges | undefined,
    visible = visibleOnly,
  ): ReadonlyArray<ChartCellColumn> | undefined => {
    const areas = areasOf(ranges);
    return areas && source.columnsOf(areas, visible, most);
  };
  // The cells again, by name, for a writer to put in the part it makes.
  const referenceOf = (ranges: Ranges | undefined): string | undefined => {
    const areas = areasOf(ranges);
    return areas && host.sheetName && referenceTo(areas, host.sheetName);
  };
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
  let categoryGroups: Chart['categoryGroups'];
  let categoriesRef: string | undefined;
  let catNumberFormat: string | undefined;
  let dateCells: ChartCellColumn = [];
  const datedPoints: Array<ChartCellColumn> = [];
  const series: Array<ChartSeries> = [];
  // The legend's entries of the trendlines go on from those of the series.
  const curves = plotted.flatMap((s) =>
    standingOn(s.index, seriesNodes).filter(
      (at) => auxiliaryOf(seriesNodes[at]!)?.type === REC_SERAUXTREND,
    ),
  );
  const styleOf = textStyler(chart, host.fonts ?? [], formats);
  const labelsOf = seriesLabels(chart, seriesNodes, {
    styleOf,
    formatCode,
    seriesText: parseSeriesText,
  });
  const labelled: Array<ChartDataLabels | undefined> = [];
  const errorsOf = (index: number): CustomErrors => {
    const refs = seriesRefs(seriesNodes[index]!);
    const cells = refs.literal ? undefined : cellsOf(refs.values)?.flat();
    const values = cells
      ? cells.map((cell) => cell?.value ?? 0)
      : Array.from(cached.get(index) ?? [], (n: number | undefined) => n ?? 0);
    const ref = refs.literal ? undefined : referenceOf(refs.values);
    return { values, ...(ref ? { ref } : {}) };
  };
  for (const { index, group } of plotted) {
    const refs = seriesRefs(seriesNodes[index]!);
    const on = standingOn(index, seriesNodes);
    const labelOf = (at: number): ChartTrendLabel => trendLabelOf(chart, at, styleOf);
    const trendlines = trendlinesOf(on, seriesNodes, formatOf, labelOf, formats);
    const errorBars = errorBarsOf(on, seriesNodes, formatOf, errorsOf, formats);
    const valueCells = refs.literal ? undefined : cellsOf(refs.values);
    const points = valueCells?.flat();
    const values = points
      ? points.map((cell) => cell?.value ?? 0)
      : Array.from(cached.get(index) ?? [], (n: number | undefined) => n ?? 0);
    const labelCells = cellsOf(refs.categories);
    if (labelCells && categories.length === 0) {
      const stated = axisFormat ? u16(axisFormat.data, 0) : refs.categoryFormat;
      const written =
        stated === undefined
          ? undefined
          : formatterOf(formatCode(stated) ?? 'General', host.date1904);
      const labelOf = (cell: ChartCell | undefined): string =>
        cell?.kind === 'number' && written ? written(cell.value) : (cell?.text ?? '');
      categoriesRef = referenceOf(refs.categories);
      if (stated !== undefined) catNumberFormat = formatCode(stated) ?? 'General';
      const { inner, outer } = categoryLevels(labelCells, valueCells);
      // Categories whose every cell is hidden are blank, not numbered.
      categories = inner.length > 0 ? inner.map(labelOf) : [''];
      categoryGroups = outer.map((level) =>
        level.flatMap((cell, start) => (cell ? [{ start, label: labelOf(cell) }] : [])),
      );
      if (outer.length === 0) dateCells = inner;
    }
    if (points) datedPoints.push(points);
    // One text among a scatter's x values, and Excel counts its points instead.
    const xs = group?.type === 'scatter' ? labelCells?.flat() : undefined;
    const counted = xs?.some((cell) => cell?.kind === 'text') ?? false;
    const xValues = xs && values.map((_, i) => (counted ? i + 1 : (xs[i]?.value ?? 0)));
    const pointsWhere = (is: (cell: ChartCell | undefined) => boolean): ReadonlyArray<number> =>
      points
        ? values.flatMap((_, i) => (is(points[i]) || (xs && !counted && is(xs[i])) ? [i] : []))
        : [];
    const notAvailable = pointsWhere((cell) => cell?.kind === 'notAvailable');
    const passed = new Set(notAvailable);
    const blanks =
      dispBlanksAs || chart.some((n) => n.type === REC_DAT)
        ? pointsWhere((cell) => cell === undefined).filter((i) => !passed.has(i))
        : [];
    const name = refs.nameText ?? (nameOfCells(cellsOf(refs.nameRef, false) ?? []) || undefined);
    const groupType = group?.type ?? type;
    const valuesRef = refs.literal ? undefined : referenceOf(refs.values);
    const nameRef = refs.nameText === undefined ? referenceOf(refs.nameRef) : undefined;
    const xValuesRef = groupType === 'scatter' ? referenceOf(refs.categories) : undefined;
    const alone = plotted.filter((s) => s.group === group).length === 1;
    const sized = bubblesOf(group?.typeRecord) !== undefined;
    const varied =
      group?.varied === true && (groupType === 'pie' || ((groupType === 'bar' || sized) && alone));
    const barShape = main && groupType === 'bar' ? barShapeOf(seriesNodes[index]!) : undefined;
    const sizeCells = sized ? cellsOf(refs.sizes)?.flat() : undefined;
    const cachedSizes = sized ? dataCache(cache, SI_BUBBLE_SIZES).get(index) : undefined;
    const bubbleSizes = sizeCells
      ? sizeCells.map((cell) => cell?.value ?? 0)
      : cachedSizes && Array.from(cachedSizes, (n: number | undefined) => n ?? 0);
    const bubbleSizesRef = sizeCells ? referenceOf(refs.sizes) : undefined;
    const ofArea = groupType === 'area' || group?.typeRecord?.type === REC_RADARAREA;
    const { dataLabels: shown, ...labels } = labelsOf(index, group?.kids, ofArea, {
      ...axesFrame(parents.find((n) => u16(n.data, 0) === (group?.secondary ? 1 : 0))),
      lying: arrangementOf(group?.typeRecord).barDir === 'bar',
      ...(groupType === 'pie'
        ? { middleOf: (idx: number) => sliceMiddle(values, idx, firstAngle(group)) }
        : {}),
    });
    labelled.push(shown && { ...shown, ...leadersOf(group, formats) });
    series.push({
      values,
      ...(valuesRef ? { valuesRef } : {}),
      ...(nameRef ? { nameRef } : {}),
      ...(xValuesRef ? { xValuesRef } : {}),
      ...(xValues ? { xValues } : {}),
      ...(bubbleSizes ? { bubbleSizes } : {}),
      ...(bubbleSizesRef ? { bubbleSizesRef } : {}),
      ...(groupType === type ? {} : { type: groupType }),
      ...(group?.secondary ? { secondaryAxis: true } : {}),
      ...(blanks.length > 0 ? { blanks } : {}),
      ...(notAvailable.length > 0 ? { notAvailable } : {}),
      ...(name ? { name } : {}),
      ...(varied === (groupType === 'pie') ? {} : { varyColors: varied }),
      ...(barShape ? { barShape } : {}),
      ...(trendlines.length > 0 ? { trendlines } : {}),
      ...(errorBars.length > 0 ? { errorBars } : {}),
      ...labels,
      // The ribbons of a 3-D line chart are painted as areas are.
      ...paintOf(
        formatOf(index, group),
        groupType === 'line' && isInSpace(group) ? 'area' : groupType,
        !sized && group?.typeRecord?.type !== REC_RADARAREA,
        varied ? values.length : 0,
        formats,
      ),
    });
  }
  if (series.length === 0) return undefined;
  // Where its series do not all show the same, each says what it shows.
  const [dataLabels] = labelled;
  if (new Set(labelled.map((labels) => JSON.stringify(labels))).size > 1) {
    for (const [i, own] of labelled.entries()) {
      series[i] = { ...series[i]!, dataLabels: own ?? NO_LABELS };
    }
  }

  const legendNode = groups.flatMap((g) => g.kids).find((n) => n.type === REC_LEGEND);
  const title = titleOf(chart, TITLE_OF_CHART);
  // Where an axis states no format its labels take the first value cell's: the
  // format its BRAI repeats is a number of Excel's own, 370 for the 0% of our
  // probe x9y, and stands only where it is unlinked or there is no cell.
  const sourceFormat = (secondaryAxis: boolean): string | undefined => {
    const first = plotted.find((s) => (s.group?.secondary ?? false) === secondaryAxis);
    if (!first) return undefined;
    const nodes = seriesNodes[first.index]!;
    const ai = nodes.find((n) => n.type === REC_AI && n.data[0] === 1);
    const unlinked = ai !== undefined && (u16(ai.data, 2) & AI_UNLINKED_FORMAT) !== 0;
    const cell =
      unlinked || !host.cellFormat
        ? undefined
        : cellsOf(seriesRefs(nodes).values)
            ?.flat()
            .find((c) => c !== undefined);
    if (cell) return cell.formatCode === 'General' ? undefined : cell.formatCode;
    return formatCode(ai ? u16(ai.data, 4) : undefined);
  };
  const others = groups.flatMap((g) => {
    if (g.type === type && !g.secondary) return [];
    const { grouping, gapPercent, overlapPercent } = arrangementOf(g.typeRecord);
    if (!grouping && gapPercent === undefined) return [];
    return [
      {
        type: g.type,
        ...(g.secondary ? { secondaryAxis: true as const } : {}),
        ...(grouping ? { grouping } : {}),
        ...(gapPercent !== undefined ? { gapPercent } : {}),
        ...(overlapPercent !== undefined ? { overlapPercent } : {}),
      },
    ];
  });
  const lineGroups = groups.flatMap((g) =>
    g.type === 'line' || g.type === 'area' || g.type === 'bar' ? lineGroupOf(g, formats) : [],
  );
  const linked = { primary: sourceFormat(false), secondary: sourceFormat(true), formatCode };
  const undrawn = undrawnIn(chart, [...primary, ...(secondary ?? [])], groups, seriesNodes);
  const bubbles = type === 'scatter' ? bubblesOf(main?.typeRecord) : undefined;
  const ofPie = main?.typeRecord?.type === REC_BOPPOP ? ofPieOf(main, formats) : undefined;
  return {
    type,
    ...(undrawn.length > 0 ? { undrawn } : {}),
    ...(title ? { title } : {}),
    ...textOf(chart, primary, secondary, legendNode, styleOf),
    categories,
    ...(categoriesRef && type !== 'scatter' ? { categoriesRef } : {}),
    ...(catNumberFormat && type !== 'scatter' ? { catNumberFormat } : {}),
    ...(categoryGroups && categoryGroups.length > 0 ? { categoryGroups } : {}),
    series,
    ...(dataLabels ? { dataLabels } : {}),
    // A chart has a legend only where it writes a Legend record: so Excel for
    // Mac writes the BIFF8 it saves from our probes x8f (none) and x8n.
    hasLegend: legendNode !== undefined,
    ...(groups.some((g) => g.type === 'line' || g.typeRecord?.type === REC_RADAR)
      ? { lineMarkers: true }
      : {}),
    ...(lineGroups.length > 0 ? { lineGroups } : {}),
    ...(type === 'scatter' && !bubbles ? { scatterStyle: 'lineMarker' } : {}),
    ...(bubbles ? { bubbles } : {}),
    ...(ofPie ? { ofPie } : {}),
    ...(type === 'surface' ? surfaceSheet(main?.kids ?? [], primary, formats) : {}),
    ...(dispBlanksAs ? { dispBlanksAs } : {}),
    ...(visibleOnly ? {} : { plotsHiddenCells: true }),
    ...(legendNode ? { legendPos: legendSide(legendNode) } : {}),
    ...(plotBox ? { plotBox } : {}),
    ...placementsOf(
      chart,
      primary,
      secondary,
      legendNode,
      arrangementOf(main?.typeRecord).barDir === 'bar',
    ),
    ...boxesOf(
      {
        title: titleNode(chart, TITLE_OF_CHART),
        legend: legendNode,
        catAxisTitle: titleNode(primary, TITLE_OF_CATEGORIES),
        valAxisTitle: titleNode(primary, TITLE_OF_VALUES),
        secondaryValAxisTitle: titleNode(secondary ?? [], TITLE_OF_VALUES),
        seriesAxisTitle: titleNode(primary, TITLE_OF_SERIES_AXIS),
      },
      formats,
    ),
    ...deletedEntries([...plotted.map((s) => s.index), ...curves].map((at) => seriesNodes[at]!)),
    ...frameOf(chart, formats),
    ...plotAreaOf(primary, formats),
    ...axesOf(primary, type, formats, linked),
    ...(type === 'bar' || type === 'line' || type === 'area'
      ? dateAxisOf(
          primary.find((n) => n.type === REC_AXIS && u16(n.data, 0) === AXIS_CATEGORY),
          dateCells,
          datedPoints,
          catNumberFormat,
          host.date1904 ?? false,
        )
      : {}),
    ...(secondary && series.some((s) => s.secondaryAxis)
      ? secondaryAxisOf(
          secondary,
          formats,
          linked,
          axisOf(primary, AXIS_CATEGORY, formats)?.categories?.reversed === true,
        )
      : {}),
    ...arrangementOf(main?.typeRecord),
    ...(others.length > 0 ? { groups: others } : {}),
    ...solidOf(main, primary, formats),
    ...dataTableOf(chart, type, formats),
  };
}

const TIME_UNITS: Readonly<Record<number, ChartTimeUnit>> = { 0: 'days', 1: 'months', 2: 'years' };

/**
 * §2.4.9 AxcExt — the dates a category axis is scaled by: where it is an axis of
 * dates (`fDateAxis`), or is to become one with cells of dates (`fAutoDate`), as
 * an .xlsx's (see its reader). No file of ours has such an axis, so none is
 * compared with Excel's.
 */
function dateAxisOf(
  axis: ChartNode | undefined,
  cells: ChartCellColumn,
  points: ReadonlyArray<ChartCellColumn>,
  own: string | undefined,
  date1904: boolean,
): Pick<Chart, 'dateAxis' | 'catAxisIsText'> {
  const data = axis?.kids.find((n) => n.type === REC_AXCEXT)?.data;
  if (!data || data.length < 18) return {};
  const held = cells.filter((cell) => cell !== undefined);
  if (held.length === 0 || held.some((cell) => cell.kind !== 'number')) return {};
  const flags = u16(data, 16);
  const automatic = (flags & 0x80) !== 0;
  const printed = printsDate(held[0]!.formatCode);
  if ((flags & 0x10) === 0 && !automatic) return printed ? { catAxisIsText: true } : {};
  if (automatic && !printed) return {};
  const serials = cells.map((cell) => cell?.value);
  if (points.some((column) => column.some((p, i) => p !== undefined && !isSerial(serials[i])))) {
    return {};
  }
  const stated = (bit: number, at: number): number | undefined =>
    (flags & bit) === 0 ? u16(data, at) : undefined;
  const baseUnit = TIME_UNITS[stated(0x20, 12) ?? -1];
  const major = stated(0x04, 4);
  const majorIn = TIME_UNITS[u16(data, 6)];
  // The ends are counted in the base unit; from when, months and years are, it
  // does not say.
  const [min, max] = baseUnit === 'days' ? [stated(0x01, 0), stated(0x02, 2)] : [];
  const dateAxis: ChartDateAxis = {
    serials,
    ...(date1904 ? { date1904 } : {}),
    numberFormat: own ?? held[0]!.formatCode,
    ...(baseUnit ? { baseUnit } : {}),
    ...(major && majorIn ? { majorUnit: { count: major, unit: majorIn } } : {}),
    ...(min !== undefined ? { min } : {}),
    ...(max !== undefined ? { max } : {}),
  };
  return { dateAxis };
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
 * What of a chart nothing draws, by the records that say it: the colours of a line's
 * points where they vary, spheres for bubbles.
 */
function undrawnIn(
  chart: ReadonlyArray<ChartNode>,
  axes: ReadonlyArray<ChartNode>,
  groups: ReadonlyArray<ChartGroup>,
  seriesNodes: ReadonlyArray<ReadonlyArray<ChartNode>>,
): ReadonlyArray<ChartUndrawn> {
  const found = new Set<ChartUndrawn>();
  for (const group of groups) {
    const { kids, type, typeRecord, varied } = group;
    const isSolid = (n: ChartNode): boolean =>
      n.type === REC_SERFMT && (u16(n.data, 0) & BUBBLES_IN_3D) !== 0;
    if (bubblesOf(typeRecord) && [...kids, ...seriesNodes.flat()].some((n) => n.kids.some(isSolid)))
      found.add('flatBubbles');
    const isLine = type === 'line' || type === 'scatter' || typeRecord?.type === REC_RADAR;
    const isOne = groups.length === 1 && seriesNodes.length === 1;
    if (isLine && isOne && varied && !bubblesOf(typeRecord)) found.add('oneColorLine');
  }
  const look = (nodes: ReadonlyArray<ChartNode>): void => {
    const lost = undrawnFill(formatRecords(nodes));
    if (lost) found.add(lost);
    if (nodes.some(castsShadow)) found.add('effects');
    for (const { kids } of nodes) look(kids);
  };
  look(chart);
  // A sheet over its floor has none of ours under it.
  if (groups.some((g) => g.type === 'surface') && chart.some((n) => n.type === REC_DAT))
    found.add('dataTable');
  if (hasLoneKeys(chart)) found.add('labelKeys');
  return [...found];
}

/**
 * Whether a record says that what it formats casts a shadow — Excel's own, without
 * a measure: a Frame of that kind, a SerFmt's markers, or the points of a group
 * (§2.4.15 Bar, §2.4.155 Line, §2.4.194 Pie, §2.4.2 Area, §2.4.213 RadarArea and a
 * Radar like it, §2.4.243 Scatter, §2.4.25 BopPop).
 */
function castsShadow({ type, data }: ChartNode): boolean {
  if (type === REC_FRAME) return u16(data, 0) === FRAME_WITH_SHADOW;
  const flag = SHADOW_FLAGS.get(type);
  return flag !== undefined && data.length >= flag.at + 2 && (u16(data, flag.at) & flag.bit) !== 0;
}

const FRAME_WITH_SHADOW = 0x0004;
const SHADOW_FLAGS: ReadonlyMap<number, { readonly at: number; readonly bit: number }> = new Map([
  [REC_SERFMT, { at: 0, bit: 0x0004 }],
  [REC_BAR, { at: 4, bit: 0x0008 }],
  [REC_LINE, { at: 0, bit: 0x0004 }],
  [REC_PIE, { at: 4, bit: 0x0001 }],
  [REC_AREA, { at: 0, bit: 0x0004 }],
  [REC_RADAR, { at: 0, bit: 0x0002 }],
  [REC_RADARAREA, { at: 0, bit: 0x0002 }],
  [REC_SCATTER, { at: 4, bit: 0x0004 }],
  [REC_BOPPOP, { at: 20, bit: 0x0001 }],
]);

/** §2.4.243 Scatter — how a group's bubbles are sized; undefined where its points are none. */
function bubblesOf(record: ChartNode | undefined): ChartBubbles | undefined {
  if (record?.type !== REC_SCATTER) return undefined;
  const flags = u16(record.data, 4);
  if ((flags & SCATTERS_BUBBLES) === 0) return undefined;
  const scale = u16(record.data, 0);
  return {
    ...(scale === 100 ? {} : { scalePercent: Math.min(300, scale) }),
    ...(u16(record.data, 2) === SIZE_IS_WIDTH ? { byWidth: true } : {}),
    ...((flags & SCATTER_SHOWS_NEGATIVE) !== 0 ? { showNegative: true } : {}),
  };
}

/** §2.4.46 Chart3d — how high the box of a 3-D chart is, of its width, where that is not left to Excel. */
const heightOf = (data: Uint8Array): Pick<ChartView3D, 'heightPercent'> =>
  (u16(data, 12) & HEIGHT_IS_AUTOMATIC) === 0
    ? { heightPercent: Math.min(500, Math.max(5, u16(data, 6))) }
    : {};

/** §2.4.46 Chart3d — how a surface is seen; undefined where that is square from above, as a map. */
function surfaceOf(kids: ReadonlyArray<ChartNode>): ChartView3D | undefined {
  const data = kids.find((n) => n.type === REC_CHART3D)?.data;
  if (!data || data.length < 14) return undefined;
  const flags = u16(data, 12);
  const rotX = Math.min(90, Math.max(-90, (u16(data, 2) << 16) >> 16));
  const rotY = u16(data, 0) % 360;
  if (rotX === 90 && rotY === 0) return undefined;
  const square = (flags & SEEN_IN_PERSPECTIVE) === 0;
  return {
    rotX,
    rotY,
    ...heightOf(data),
    depthPercent: Math.min(2000, Math.max(20, u16(data, 8))),
    ...(square ? { rightAngles: true as const } : {}),
    perspective: square ? 0 : Math.min(200, u16(data, 4)),
  };
}

/** What a group of a surface says of it, and of the axis its series stand along. */
function surfaceSheet(
  kids: ReadonlyArray<ChartNode>,
  axes: ReadonlyArray<ChartNode>,
  host: FormatHost,
): Pick<Chart, 'surface' | 'seriesColorCycle' | 'seriesAxis'> {
  const view = surfaceOf(kids);
  const flags = kids.find((n) => n.type === REC_SURF)?.data;
  const filled = flags !== undefined && (u16(flags, 0) & SURFACE_IS_FILLED) !== 0;
  return {
    // The bands take the colours an automatic fill does, in turn, and Excel
    // rules a filled surface's lines in black where it is left to it.
    seriesColorCycle: Array.from({ length: 56 }, (_, band) => autoFillColor(band, host)),
    surface: {
      ...(view ? { view } : {}),
      ...(filled ? { meshLine: AUTO_BAR_OUTLINE.old } : { wireframe: true }),
    },
    ...seriesAxisOf(axes, host),
  };
}

/** The axis the series of a 3-D chart stand along, one behind another. */
function seriesAxisOf(axes: ReadonlyArray<ChartNode>, host: FormatHost): Pick<Chart, 'seriesAxis'> {
  const axis = axisOf(axes, AXIS_SERIES, host);
  const title = titleOf(axes, TITLE_OF_SERIES_AXIS);
  const seriesAxis: ChartSeriesAxis = {
    ...(axis?.deleted ? { deleted: true } : {}),
    ...(axis?.categories?.reversed ? { reversed: true } : {}),
    ...(title ? { title } : {}),
    ...(axis?.labels ? { tickLabelPos: axis.labels } : {}),
    ...(axis?.labelStep !== undefined ? { labelStep: axis.labelStep } : {}),
    ...(axis ? { line: axis.line } : {}),
    ...(axis?.marks?.major ? { majorMark: axis.marks.major } : {}),
    ...(axis && !axis.grid.none ? { gridLine: axis.grid } : {}),
  };
  return Object.keys(seriesAxis).length > 0 ? { seriesAxis } : {};
}

/** The Legend record that a data table's text and rules hang from (Dat, [MS-XLS] §2.4.73). */
const tableLegend = (chart: ReadonlyArray<ChartNode>): ChartNode | undefined =>
  chart.find((n) => n.type === REC_DAT)?.kids.find((n) => n.type === REC_LEGEND);

/** §2.4.73 Dat — the table under the plot, which §2.2.3.14 has under no pie, radar or scatter. */
function dataTableOf(
  chart: ReadonlyArray<ChartNode>,
  type: ChartType,
  host: FormatHost,
): Pick<Chart, 'dataTable'> {
  const data = chart.find((n) => n.type === REC_DAT)?.data;
  if (!data || !TABLED.has(type)) return {};
  const says = (flag: number): boolean => (u16(data, 0) & flag) !== 0;
  const frame = tableLegend(chart)?.kids.find((n) => n.type === REC_FRAME);
  return {
    dataTable: {
      rowRules: says(DAT_ROW_RULES),
      columnRules: says(DAT_COLUMN_RULES),
      outline: says(DAT_OUTLINE),
      keys: says(DAT_SHOWS_KEYS),
      line: lineOf(formatRecords(frame?.kids ?? []), autoRule(host.theme), host),
      unreadByLibreOffice: true,
    },
  };
}

const TABLED: ReadonlySet<ChartType> = new Set(['bar', 'line', 'area', 'surface']);

/** §2.4.46 Chart3d — how the bars, the lines, the areas or the pie of a group stand in space, and the walls round them. */
function solidOf(
  group: ChartGroup | undefined,
  axes: ReadonlyArray<ChartNode>,
  host: FormatHost,
): Partial<Chart> {
  const data = group?.kids.find((n) => n.type === REC_CHART3D)?.data;
  if (!group || !data || data.length < 14) return {};
  const rotX = Math.min(90, Math.max(-90, (u16(data, 2) << 16) >> 16));
  const rotY = u16(data, 0) % 360;
  if (group.type === 'pie') return { pie3D: { rotX, rotY } };
  if (group.type !== 'bar' && group.type !== 'line' && group.type !== 'area') return {};
  const shape = barShapeOf(group.kids);
  const flags = u16(data, 12);
  const { grouping } = arrangementOf(group.typeRecord);
  const isBehind = group.type === 'bar' && !grouping && (flags & IS_CLUSTERED) === 0;
  const view: ChartDepthView = {
    rotX,
    rotY,
    ...heightOf(data),
    depthPercent: Math.min(2000, Math.max(20, u16(data, 8))),
    gapDepth: Math.min(500, u16(data, 10)),
    ...((flags & SEEN_IN_PERSPECTIVE) !== 0 ? { perspective: Math.min(200, u16(data, 4)) } : {}),
  };
  const walls = wallOf(axes, AXIS_CATEGORY, host);
  const floor = wallOf(axes, AXIS_VALUE, host);
  return {
    ...(group.type === 'bar'
      ? { bar3D: { ...view, ...(shape && shape !== 'box' ? { shape } : {}) } }
      : { layers3D: view }),
    ...(isBehind ? { grouping: 'standard' } : {}),
    ...(isBehind || group.type !== 'bar' ? seriesAxisOf(axes, host) : {}),
    ...(walls ? { backWall: walls, sideWall: walls } : {}),
    ...(floor ? { floor } : {}),
  };
}

/** §2.4.12 AxisLine's id 3: after a category axis the walls of a 3-D chart, after a value axis its floor. */
function wallOf(
  axes: ReadonlyArray<ChartNode>,
  wType: number,
  host: FormatHost,
): ChartSurface | undefined {
  const kids = axes.find((n) => n.type === REC_AXIS && u16(n.data, 0) === wType)?.kids ?? [];
  const at = kids.findIndex((n) => n.type === REC_AXISLINE && u16(n.data, 0) === LINE_WALLS);
  if (at < 0) return undefined;
  const next = kids.findIndex((n, i) => i > at && n.type === REC_AXISLINE);
  const formats = formatRecords(kids.slice(at + 1, next < 0 ? undefined : next));
  const fillHex = fillOf(formats, 'none', host);
  return {
    ...(fillHex === 'none' ? {} : { fillHex }),
    ...withFill(areaFillOf(formats, host)),
    ...(formats.line && (u16(formats.line, 8) & 1) === 0
      ? { line: lineOf(formats, autoRule(host.theme), host) }
      : {}),
  };
}

const BAR_SHAPES: ReadonlyArray<ReadonlyArray<ChartBarShape>> = [
  ['box', 'pyramid', 'pyramidToMax'],
  ['cylinder', 'cone', 'coneToMax'],
];

/** §2.4.47 Chart3DBarShape — whether bars stand on a round base, and how they taper; of a group or a series. */
function barShapeOf(nodes: ReadonlyArray<ChartNode>): ChartBarShape | undefined {
  const shape = nodes
    .filter((n) => n.type === REC_DATAFORMAT && u16(n.data, 0) === WHOLE_SERIES)
    .flatMap((n) => n.kids)
    .find((n) => n.type === REC_CHART3DBARSHAPE);
  return shape && BAR_SHAPES[shape.data[0] ?? 0]?.[shape.data[1] ?? 0];
}

/**
 * The series that plot, in the order they do: each group's together, by their
 * place in the plot order (DataFormat's iss). A trendline and error bars are
 * series too, told by the record that ties them to the one they stand on.
 */
function plottedSeries(
  seriesNodes: ReadonlyArray<ReadonlyArray<ChartNode>>,
  groups: ReadonlyArray<ChartGroup>,
  formatOf: (index: number) => SeriesFormats,
): ReadonlyArray<{ readonly index: number; readonly group: ChartGroup | undefined }> {
  return seriesNodes
    .flatMap((node, index) => {
      if (auxiliaryOf(node)) return [];
      const link = node.find((n) => n.type === REC_SERTOCRT);
      const at = link ? groups.findIndex((g) => g.id === u16(link.data, 0)) : 0;
      const place = Math.max(at, 0);
      return [{ index, group: groups[place], place, iss: formatOf(index).iss }];
    })
    .sort((a, b) => a.place - b.place || a.iss - b.iss || a.index - b.index);
}

/** The record that makes a series a trendline or error bars of another. */
const auxiliaryOf = (node: ReadonlyArray<ChartNode>): ChartNode | undefined =>
  node.find((n) => n.type === REC_SERAUXTREND || n.type === REC_SERAUXERRBAR);

/** The series that stand on that one, by their SerParent: §2.4.255, which counts from 1. */
const standingOn = (
  index: number,
  seriesNodes: ReadonlyArray<ReadonlyArray<ChartNode>>,
): ReadonlyArray<number> =>
  seriesNodes.flatMap((node, at) => {
    const parent = auxiliaryOf(node) && node.find((n) => n.type === REC_SERPARENT);
    return parent && u16(parent.data, 0) === index + 1 ? [at] : [];
  });

/** §2.4.250 SerAuxTrend's regt; its first is a polynomial, and of the first order a line. */
const TREND_OF_REGT: ReadonlyArray<ChartTrendline['kind']> = [
  'poly',
  'exp',
  'log',
  'power',
  'movingAvg',
];

/** The trendlines of a series, one a series of its own: named by its text, ruled as its lines are. */
function trendlinesOf(
  on: ReadonlyArray<number>,
  seriesNodes: ReadonlyArray<ReadonlyArray<ChartNode>>,
  formatOf: (index: number) => SeriesFormats,
  labelOf: (index: number) => ChartTrendLabel,
  host: FormatHost,
): ReadonlyArray<ChartTrendline> {
  return on.flatMap((index): ReadonlyArray<ChartTrendline> => {
    const data = seriesNodes[index]?.find((n) => n.type === REC_SERAUXTREND)?.data;
    if (!data || data.length < 28) return [];
    const view = new DataView(data.buffer, data.byteOffset, data.byteLength);
    const [regt = 0, ordUser = 0] = data;
    const kind = regt === 0 && ordUser < 2 ? 'linear' : (TREND_OF_REGT[regt] ?? 'linear');
    // No number at all where its two highest bytes are FFFF: ChartNumNillable.
    const intercept = u16(data, 8) === 0xffff ? NaN : view.getFloat64(2, true);
    const [forward, backward] = [view.getFloat64(12, true), view.getFloat64(20, true)];
    const name = seriesRefs(seriesNodes[index]!).nameText;
    const line = lineOf(formatOf(index).whole, automaticRule(host), host);
    const shows = (at: number): boolean => kind !== 'movingAvg' && data[at] === 1;
    return [
      {
        kind,
        ...(name ? { name } : {}),
        ...(kind === 'poly' ? { order: ordUser } : {}),
        ...(kind === 'movingAvg' ? { period: ordUser } : {}),
        ...(forward > 0 ? { forward } : {}),
        ...(backward > 0 ? { backward } : {}),
        ...(Number.isFinite(intercept) ? { intercept } : {}),
        ...(shows(10) ? { showsEquation: true as const } : {}),
        ...(shows(11) ? { showsRSquared: true as const } : {}),
        line,
        label: labelOf(index),
      },
    ];
  });
}

/** The words beside a trendline: a Text its ObjectLink ties to it, and what its author wrote there. */
function trendLabelOf(
  chart: ReadonlyArray<ChartNode>,
  series: number,
  styleOf: TextStyler,
): ChartTrendLabel {
  const label = chart.find(
    ({ type, kids }) =>
      type === REC_TEXT &&
      kids.some(
        ({ type: kid, data }) =>
          kid === REC_OBJECTLINK && u16(data, 0) === LABEL_OF_SERIES && u16(data, 2) === series,
      ),
  );
  const typed = label?.kids.find((n) => n.type === REC_SERIESTEXT);
  const text = typed && parseSeriesText(typed.data);
  return { style: styleOf(label), ...(text ? { text } : {}) };
}

/** §2.4.249 SerAuxErrBar's ebsrc. */
const ERRORS_BY: Readonly<Record<number, ChartErrorBars['by']>> = {
  1: 'percent',
  2: 'value',
  3: 'deviation',
  4: 'custom',
  5: 'error',
};

/**
 * The error bars of a series: the stream has a series for each side of them (sertm 1 and 2
 * along the x axis, plus and minus, 3 and 4 along the values'), and the two of one direction
 * that are as long and ruled alike are one.
 */
function errorBarsOf(
  on: ReadonlyArray<number>,
  seriesNodes: ReadonlyArray<ReadonlyArray<ChartNode>>,
  formatOf: (index: number) => SeriesFormats,
  valuesOf: (index: number) => CustomErrors,
  host: FormatHost,
): ReadonlyArray<ChartErrorBars> {
  const sides = on.flatMap((index) => {
    const data = seriesNodes[index]?.find((n) => n.type === REC_SERAUXERRBAR)?.data;
    if (!data || data.length < 14) return [];
    const [sertm = 0, ebsrc = 0, hasCap = 1] = data;
    const by = ERRORS_BY[ebsrc];
    if (!by || sertm < 1 || sertm > 4) return [];
    const view = new DataView(data.buffer, data.byteOffset, data.byteLength);
    const all = {
      ...(sertm < 3 ? { along: 'x' as const } : {}),
      by,
      ...(by === 'custom' || by === 'error' ? {} : { value: view.getFloat64(4, true) }),
      ...(hasCap === 0 ? { noCap: true as const } : {}),
      line: lineOf(formatOf(index).whole, automaticRule(host), host),
    };
    const { values, ref } = by === 'custom' ? valuesOf(index) : {};
    const isPlus = sertm % 2 === 1;
    const own: Partial<ChartErrorBars> = isPlus
      ? { ...(values ? { plus: values } : {}), ...(ref ? { plusRef: ref } : {}) }
      : { ...(values ? { minus: values } : {}), ...(ref ? { minusRef: ref } : {}) };
    return [{ all, own, isPlus, key: JSON.stringify(all) }];
  });
  return sides.flatMap(({ all, own, isPlus, key }, i): ReadonlyArray<ChartErrorBars> => {
    const isPair = (other: (typeof sides)[number]): boolean =>
      other.key === key && other.isPlus !== isPlus;
    if (sides.slice(0, i).some(isPair)) return [];
    const other = sides.slice(i + 1).find(isPair);
    return [{ ...all, ends: other ? 'both' : isPlus ? 'plus' : 'minus', ...own, ...other?.own }];
  });
}

/** The amounts of custom error bars, and the cells they come from. */
interface CustomErrors {
  readonly values?: ReadonlyArray<number>;
  readonly ref?: string;
}

/** Whether a group is drawn in space: §2.4.46 Chart3d. */
const isInSpace = (group: ChartGroup | undefined): boolean =>
  group?.kids.some((n) => n.type === REC_CHART3D) === true;

/**
 * The lines and bars a group's series draw together: §2.4.68 CrtLine, its id 0 for
 * drop lines, 1 for high-low lines and 2 for a stack's series lines, each before the
 * LineFormat it is ruled by, and §2.4.92 DropBar, the first of a group its up bars and the second
 * its down bars. A stock chart is a line group with these; the stream has no
 * other name for it. No file of ours has either record.
 */
function lineGroupOf(group: ChartGroup, host: FormatHost): ReadonlyArray<ChartLineGroup> {
  const auto = automaticRule(host);
  const line = (id: number): ChartLineStyle | undefined => groupLine(group, id, host);
  const isLine = group.type === 'line';
  const dropLine = group.type === 'bar' ? undefined : line(LINE_DROP);
  const highLowLine = isLine ? line(LINE_HIGH_LOW) : undefined;
  const seriesLine = group.type === 'bar' ? line(LINE_SERIES) : undefined;
  const bars = isLine ? group.kids.filter((n) => n.type === REC_DROPBAR) : [];
  const barOf = (node: ChartNode, old: string, themed: string): ChartSurface => {
    const f = formatRecords(node.kids);
    const fill = fillOf(f, f.streams.size > 0 ? themed : old, host);
    const line = lineOf(f, auto, host);
    return fill === 'none' ? { line } : { fillHex: fill, ...withFill(areaFillOf(f, host)), line };
  };
  const [up, down] = bars;
  if (!dropLine && !highLowLine && !(up && down) && !seriesLine) return [];
  return [
    {
      ...(group.type === 'area' || group.type === 'bar' ? { of: group.type } : {}),
      ...(group.secondary ? { secondaryAxis: true as const } : {}),
      ...(dropLine ? { dropLine } : {}),
      ...(highLowLine ? { highLowLine } : {}),
      ...(seriesLine ? { seriesLine } : {}),
      ...(up && down
        ? {
            upDownBars: {
              gapPercent: Math.min(500, u16(up.data, 0)),
              up: barOf(up, 'FFFFFF', AUTO_UP_BAR),
              down: barOf(down, '000000', AUTO_DOWN_BAR),
            },
          }
        : {}),
    },
  ];
}

/** Where a pie's first slice begins, in degrees clockwise from the top. */
const firstAngle = (group: ChartGroup | undefined): number =>
  arrangementOf(group?.typeRecord).firstSliceAngle ?? 0;

/** How far clockwise from the top the middle of a slice is, in radians. */
function sliceMiddle(values: ReadonlyArray<number>, idx: number, firstDeg: number): number {
  const sizes = values.map(Math.abs);
  const sum = (part: ReadonlyArray<number>): number => part.reduce((all, v) => all + v, 0);
  const before = sum(sizes.slice(0, idx)) + (sizes[idx] ?? 0) / 2;
  return (firstDeg * Math.PI) / 180 + (2 * Math.PI * before) / (sum(sizes) || 1);
}

/** §2.4.194 Pie, §2.4.25 BopPop — whether a pie ties its labels to their slices, and by what line. */
function leadersOf(
  group: ChartGroup | undefined,
  host: FormatHost,
): Pick<ChartDataLabels, 'leaderLine' | 'showLeaderLines'> {
  if (group?.typeRecord?.type !== REC_PIE) return {};
  const leaderLine = groupLine(group, LINE_LEADER, host);
  const showLeaderLines = (u16(group.typeRecord.data, 4) & PIE_SHOWS_LEADERS) !== 0;
  return { showLeaderLines, ...(leaderLine ? { leaderLine } : {}) };
}

const automaticRule = (host: FormatHost): AutoLine => ({
  old: AUTO_RULE,
  themed: { colorHex: '000000', widthPt: host.theme.lineWidths[0] ?? 0.75 },
});

/** The line a group draws by its CrtLine of that id, as the LineFormat after it rules it. */
function groupLine(group: ChartGroup, id: number, host: FormatHost): ChartLineStyle | undefined {
  const at = group.kids.findIndex((n) => n.type === REC_CRTLINE && u16(n.data, 0) === id);
  if (at < 0) return undefined;
  const { streams } = formatRecords(group.kids);
  const own = formatRecords(group.kids.slice(at + 1, at + 2));
  return lineOf({ ...own, streams }, automaticRule(host), host, id);
}

const SPLITS = ['position', 'value', 'percent', 'custom'] as const;

/** §2.4.25 BopPop — the second plot of a pie of pie or a bar of pie. */
function ofPieOf(group: ChartGroup, host: FormatHost): ChartOfPie {
  const data = group.typeRecord!.data;
  const split = (data[1] ?? 0) === 1 ? undefined : SPLITS[u16(data, 2)];
  const value = new DataView(data.buffer, data.byteOffset, data.byteLength);
  const splitAt =
    split === 'position'
      ? u16(data, 4)
      : split === 'percent'
        ? u16(data, 6)
        : split === 'value' && data.length >= 20
          ? value.getFloat64(12, true)
          : undefined;
  const custom = group.kids.find((n) => n.type === REC_BOPPOPCUSTOM);
  const size = u16(data, 8);
  const seriesLine = groupLine(group, LINE_SERIES, host);
  return {
    ...(data[0] === 2 ? { asBar: true } : {}),
    ...(split ? { split } : {}),
    ...(splitAt !== undefined ? { splitAt } : {}),
    ...(split === 'custom' && custom ? { secondPoints: customSplit(custom.data) } : {}),
    ...(size !== 75 && size > 0 ? { sizePercent: Math.min(200, Math.max(5, size)) } : {}),
    ...(seriesLine ? { seriesLine } : {}),
  };
}

/**
 * §2.4.26 BopPopCustom — the points of the second plot: a count, one more than
 * the points, and as many bits, set at the low end of their bytes, the first
 * point's first.
 */
function customSplit(data: Uint8Array): Array<number> {
  const bits = u16(data, 0);
  const size = 1 + Math.floor(bits / 8);
  const second: Array<number> = [];
  for (let point = 0; point < bits - 1; point++) {
    const at = size * 8 - bits + point;
    if (((data[2 + (at >> 3)] ?? 0) & (0x80 >> (at & 7))) !== 0) second.push(point);
  }
  return second;
}

const LINE_DROP = 0;
const LINE_HIGH_LOW = 1;
const LINE_SERIES = 2;
/** …and 3 for those from a pie's slices to their labels; §2.4.194 Pie's fShowLdrLines. */
const LINE_LEADER = 3;
const PIE_SHOWS_LEADERS = 0x0002;
// MS-XLS §2.4.341 ValueRange's fLog.
const SCALE_IS_LOG = 0x20;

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
  if (type === REC_RADAR || type === REC_RADARAREA) {
    return {
      radarStyle: type === REC_RADAR ? 'marker' : 'filled',
      ...((u16(data, 0) & RADAR_NAMES_CATEGORIES) === 0 ? { catTickLabelPos: 'none' } : {}),
    };
  }
  if (type === REC_BOPPOP) return { gapPercent: Math.min(500, u16(data, 10)) };
  if (type !== REC_PIE) return {};
  const angle = u16(data, 0);
  const hole = u16(data, 2);
  return {
    ...(angle > 0 ? { firstSliceAngle: angle } : {}),
    ...(hole > 0 ? { doughnut: true, holePercent: Math.min(90, hole) } : {}),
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

/** The places its author gave its titles and its legend. */
function placementsOf(
  chart: ReadonlyArray<ChartNode>,
  primary: ReadonlyArray<ChartNode>,
  secondary: ReadonlyArray<ChartNode> | undefined,
  legend: ChartNode | undefined,
  lying: boolean,
): Pick<Chart, 'placements'> {
  const cats = { values: false, upright: lying };
  const values = { values: true, upright: !lying };
  const places = {
    title: titlePlace(titleNode(chart, TITLE_OF_CHART)),
    legend: legendPlace(legend),
    catAxisTitle: titlePlace(titleNode(primary, TITLE_OF_CATEGORIES), cats),
    valAxisTitle: titlePlace(titleNode(primary, TITLE_OF_VALUES), values),
    secondaryValAxisTitle: titlePlace(titleNode(secondary ?? [], TITLE_OF_VALUES), values),
  };
  const stated = Object.entries(places).filter(([, place]) => place !== undefined);
  return stated.length > 0 ? { placements: Object.fromEntries(stated) } : {};
}

/**
 * What each part of a chart's text is set in: the font its FontX names (MS-XLS
 * §2.4.123), else the chart's default text's, else the workbook's first, in the
 * colour of its Text (§2.4.324) or, on an axis, its Tick (§2.4.327). A Font record
 * states the character set it is for: 12843-1.xls sets its charts in fonts of 136, Big5.
 */
function textOf(
  chart: ReadonlyArray<ChartNode>,
  primary: ReadonlyArray<ChartNode>,
  secondary: ReadonlyArray<ChartNode> | undefined,
  legend: ChartNode | undefined,
  styleOf: TextStyler,
): Pick<Chart, 'text'> {
  const text = (nodes: ReadonlyArray<ChartNode>): ChartNode | undefined =>
    nodes.find((n) => n.type === REC_TEXT);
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
    seriesAxis: axis(primary, AXIS_SERIES),
    seriesAxisTitle: titleNode(primary, TITLE_OF_SERIES_AXIS),
    dataLabels: undefined,
    dataTable: tableLegend(chart)?.kids.find((n) => n.type === REC_TEXT),
  };
  const styles = Object.entries(nodes).map(([role, node]) => [role, styleOf(node)] as const);
  return { text: Object.fromEntries(styles) };
}

/** What a Text, or an axis, of a chart is set in. */
type TextStyler = (node: ChartNode | undefined) => ChartTextStyle;

/** {@link TextStyler} of a chart, by the workbook's fonts. */
function textStyler(
  chart: ReadonlyArray<ChartNode>,
  fonts: ReadonlyArray<XlsxFont>,
  host: FormatHost,
): TextStyler {
  const fontOf = (node: ChartNode | undefined): XlsxFont | undefined => {
    const fontX = node?.kids.find((k) => k.type === REC_FONTX);
    return fontX && fonts[u16(fontX.data, 0)];
  };
  const defaults = chart[chart.findIndex((n) => n.type === REC_DEFAULTTEXT) + 1];
  const base = (defaults?.type === REC_TEXT ? fontOf(defaults) : undefined) ?? fonts[0];
  return (node) => {
    const font = fontOf(node) ?? base;
    const colorHex = textColorOf(node ?? defaults, host);
    const eastAsia = hanFaceOfName(font?.name) ? font?.name : undefined;
    const eastAsianLang = langOfCharset(font?.charset);
    return {
      ...(font?.name ? { family: font.name } : {}),
      ...(font?.sizePt ? { sizePt: font.sizePt } : {}),
      ...(font?.bold ? { bold: true } : {}),
      ...(font?.italic ? { italic: true } : {}),
      colorHex,
      ...(eastAsia !== undefined ? { eastAsia } : {}),
      ...(eastAsianLang !== undefined ? { eastAsianLang } : {}),
    };
  };
}

/** The colour of a Text or, on an axis, of its Tick: black where it is left to the application. */
function textColorOf(node: ChartNode | undefined, host: FormatHost): string {
  // An axis of 12843-1.xls has no Tick.
  const said = node?.type === REC_AXIS ? node.kids.find((n) => n.type === REC_TICK) : node;
  if (!said || said.data.length < 28 || (u16(said.data, 24) & 1) !== 0) return '000000';
  return host.color(u16(said.data, 26)) ?? rgbAt(said.data, 4);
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
  const rangeOf = (ai: Uint8Array | undefined): Ranges | undefined =>
    ai ? parseRanges(ai.subarray(8, 8 + u16(ai, 6))) : undefined;
  const text = parts.find((n) => n.type === REC_SERIESTEXT);
  const nameRef = rangeOf(link(0));
  const values = rangeOf(link(1));
  const labels = link(2);
  const categories = rangeOf(labels);
  const sizes = rangeOf(link(3));
  const unlinked = labels !== undefined && (u16(labels, 2) & AI_UNLINKED_FORMAT) !== 0;
  return {
    literal: link(1)?.[1] === AI_RT_LITERAL,
    ...(values ? { values } : {}),
    ...(categories ? { categories } : {}),
    ...(unlinked ? { categoryFormat: u16(labels, 4) } : {}),
    ...(sizes ? { sizes } : {}),
    ...(nameRef ? { nameRef } : {}),
    ...(text ? { nameText: parseSeriesText(text.data) } : {}),
  };
}

/** What the stream itself holds of its series' numbers, `kept` saying which: §2.4.262 SIIndex. */
function dataCache(
  nodes: ReadonlyArray<ChartNode>,
  kept: number,
): ReadonlyMap<number, Array<number>> {
  const cached = new Map<number, Array<number>>();
  let block: number | undefined;
  for (const { type, data } of nodes) {
    if (type === REC_SIINDEX) block = u16(data, 0);
    if (type !== REC_NUMBER || block !== kept || data.length < 14) continue;
    const n = new DataView(data.buffer, data.byteOffset + 6, 8).getFloat64(0, true);
    const points = cached.get(u16(data, 2)) ?? [];
    points[u16(data, 0)] = Number.isFinite(n) ? n : 0;
    cached.set(u16(data, 2), points);
  }
  return cached;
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

/**
 * How a series of `type` is painted; `isOpen`, whether a scatter's or a radar's is
 * a line, not bubbles or an area; `variedPoints`, how many of its points vary in colour.
 */
function paintOf(
  { whole, iss, points }: SeriesFormats,
  type: ChartType,
  isOpen: boolean,
  variedPoints: number,
  host: FormatHost,
): Partial<ChartSeries> {
  if (type === 'line' || ((type === 'scatter' || type === 'radar') && isOpen)) {
    const auto = autoSeriesLine(iss, host);
    const line = lineOf(whole, auto, host);
    const marker = markerOf(whole, iss, host);
    const colorHex = line.colorHex ?? marker.fillHex ?? marker.line?.colorHex;
    return {
      ...(colorHex ? { colorHex } : {}),
      line,
      marker,
      ...(whole.smooth && type !== 'radar' ? { smooth: true } : {}),
      ...pointLinesOf(points, line, auto, host),
      ...pointMarkersOf(points, marker, iss, host),
    };
  }
  const own = (fill: string): string | undefined => (fill === 'none' ? undefined : fill);
  const colorHex = own(fillOf(whole, autoFillColor(iss, host), host));
  const fill = areaFillOf(whole, host);
  const pointColors: Array<ChartDataPoint> = [];
  for (let idx = 0; idx < variedPoints; idx++) {
    const f = points.get(idx) ?? whole;
    const turn = autoFillColor(idx, host);
    pointColors.push({
      idx,
      colorHex: own(fillOf(f, turn, host)) ?? turn,
      ...withFill(areaFillOf(f, host)),
    });
  }
  for (const [idx, f] of variedPoints > 0 ? [] : points) {
    const color = own(fillOf(f, colorHex ?? 'none', host)) ?? colorHex;
    const more = f.area ? areaFillOf(f, host) : fill;
    if (color !== colorHex || !isSame({ more }, { more: fill })) {
      pointColors.push({ idx, colorHex: color ?? autoFillColor(iss, host), ...withFill(more) });
    }
  }
  const line = lineOf(whole, AUTO_BAR_OUTLINE, host);
  const explosion = explosionOf(whole);
  const pointExplosions = [...points].flatMap(([idx, f]) =>
    explosionOf(f) !== explosion ? [{ idx, percent: explosionOf(f) }] : [],
  );
  return {
    ...(colorHex ? { colorHex } : {}),
    ...withFill(fill),
    ...(pointColors.length > 0 ? { pointColors } : {}),
    line,
    ...pointLinesOf(points, line, AUTO_BAR_OUTLINE, host),
    ...(type === 'bar' ? invertsOf(whole, points, host) : {}),
    ...(type === 'pie' && explosion > 0 ? { explosion } : {}),
    ...(type === 'pie' && pointExplosions.length > 0 ? { pointExplosions } : {}),
  };
}

/** Whether the bars of a series, and which of its points otherwise, are turned round below zero. */
function invertsOf(
  whole: FormatRecords,
  points: ReadonlyMap<number, FormatRecords>,
  host: FormatHost,
): Pick<ChartSeries, 'invertsNegative' | 'pointInverts' | 'negativeHex'> {
  const own = [...points].map(([idx, f]) => ({ idx, hex: f.area && invertedFillOf(f, host) }));
  const all = invertedFillOf(whole, host);
  const pointInverts = own.flatMap(({ idx, hex }) =>
    (hex === undefined) === (all === undefined) || !points.get(idx)?.area
      ? []
      : [{ idx, inverts: hex !== undefined }],
  );
  const negativeHex = all ?? own.find((p) => p.hex !== undefined)?.hex;
  return {
    ...(all !== undefined ? { invertsNegative: true } : {}),
    ...(pointInverts.length > 0 ? { pointInverts } : {}),
    ...(negativeHex !== undefined && negativeHex !== 'FFFFFF' ? { negativeHex } : {}),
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

/**
 * What a Frame record paints: the box of a part of a chart (MS-XLS §2.4.130).
 * An automatic one is white under a hairline.
 */
function boxOf(frame: ChartNode | undefined, host: FormatHost): ChartBox | undefined {
  if (frame?.type !== REC_FRAME) return undefined;
  const f = formatRecords(frame.kids);
  const fillHex = fillOf(f, FRAME_WHITE, host);
  const fill = areaFillOf(f, host);
  const line = lineOf(f, autoRule(host.theme), host);
  return {
    ...(fillHex !== 'none' ? { fillHex } : {}),
    ...(fill && fillHex !== 'none' ? { fill } : {}),
    line,
  };
}

/** The Frame among a part's records. */
const frameIn = (nodes: ReadonlyArray<ChartNode> | undefined): ChartNode | undefined =>
  nodes?.find((n) => n.type === REC_FRAME);

/** The chart area: its fill and its rule, neither where it writes no Frame. */
function frameOf(chart: ReadonlyArray<ChartNode>, host: FormatHost): Partial<Chart> {
  const { fillHex, fill, line } = boxOf(frameIn(chart), host) ?? {};
  return {
    ...(fillHex ? { frameFillHex: fillHex } : {}),
    ...(fill ? { frameFill: fill } : {}),
    ...(line?.colorHex ? { frameLineHex: line.colorHex } : {}),
    ...(line?.widthPt !== undefined ? { frameLineWidthPt: line.widthPt } : {}),
    ...(line?.dash ? { frameLineDash: line.dash } : {}),
  };
}

/** The boxes its titles and its legend stand in, of those whose Frame paints something. */
function boxesOf(
  parts: { readonly [TPart in keyof ChartPlacements]?: ChartNode | undefined },
  host: FormatHost,
): Pick<Chart, 'boxes'> {
  const boxes = Object.entries(parts).flatMap(([part, node]) => {
    const box = boxOf(frameIn(node?.kids), host);
    return box?.fillHex || box?.line?.colorHex ? [[part, box] as const] : [];
  });
  return boxes.length > 0 ? { boxes: Object.fromEntries(boxes) } : {};
}

/**
 * MS-XLS §2.4.153 LegendException — the entries its author took out of the
 * legend. Each stands with a series, and is that series' entry, or where the
 * points have the entries one of theirs.
 */
function deletedEntries(
  seriesNodes: ReadonlyArray<ReadonlyArray<ChartNode>>,
): Pick<Chart, 'legendEntries'> {
  const legendEntries = seriesNodes.flatMap((nodes, order) =>
    nodes.flatMap((n): ReadonlyArray<ChartLegendEntry> => {
      if (n.type !== REC_LEGENDEXCEPTION || (u16(n.data, 2) & 1) === 0) return [];
      const point = u16(n.data, 0);
      return [{ idx: point === WHOLE_SERIES ? order : point, deleted: true }];
    }),
  );
  return legendEntries.length > 0 ? { legendEntries } : {};
}

/** The plot area: the Frame that stands after its PlotArea record. */
function plotAreaOf(axisGroup: ReadonlyArray<ChartNode>, host: FormatHost): Partial<Chart> {
  const at = axisGroup.findIndex((n) => n.type === REC_PLOTAREA);
  const { fillHex, fill, line } = (at < 0 ? undefined : boxOf(axisGroup[at + 1], host)) ?? {};
  return {
    ...(fillHex ? { plotFillHex: fillHex } : {}),
    ...(fill ? { plotFill: fill } : {}),
    ...(!line || line.none ? {} : { plotLine: line }),
  };
}

/** One axis of a chart's axis group, as its Axis record's block states it. */
interface BiffAxis {
  readonly line: ChartLineStyle;
  /** Whether that line states a colour of its own. */
  readonly coloured: boolean;
  readonly deleted: boolean;
  /** Its major gridlines, `none` where it writes no AxisLine for them. */
  readonly grid: ChartLineStyle;
  readonly gridded: boolean;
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
    readonly minorUnit?: number;
    readonly crossedAt?: 'max' | number;
    readonly reversed?: boolean;
    /** The base of a logarithmic one, 10; one of another a file of 2007 states in a CrtMlFrt, which is not read. */
    readonly logBase?: number;
  };
  /** Its tick marks and minor gridlines. */
  readonly marks?: ChartAxisMarks;
  /** §2.4.143 — the format of its labels; absent, their source's own. */
  readonly ifmt?: number;
  /** §2.4.327 Tick's tlt: where its labels stand. */
  readonly labels?: 'none' | 'low' | 'high';
  /** …and its rot and trot: how far they are turned, counter-clockwise. */
  readonly labelAngleDeg?: number;
  /** §2.4.39 CatSerRange's catLabel: every how manieth category is labelled. */
  readonly labelStep?: number;
}

/** The number formats an axis' labels take. */
interface AxisFormats {
  readonly primary: string | undefined;
  readonly secondary: string | undefined;
  readonly formatCode: (id: number | undefined) => string | undefined;
}

/** An automatic line that says nothing, to tell what a line states itself. */
const UNSTATED: AutoLine = { old: {}, themed: {} };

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
  const tick = dataOf(REC_TICK);
  const labels = LABELS_AT[tick?.[2] ?? -1];
  const minorGrid = rule(LINE_MINOR_GRIDLINES);
  // §2.4.39 CatSerRange's catMark, every how manieth category is marked.
  const markSkip = range && range.length >= 8 ? u16(range, 4) : 1;
  // A deleted axis is its gridlines alone.
  const deleted = isDeletedAxisLine(own?.line);
  const major = deleted ? undefined : MARKS_AT[tick?.[0] ?? 0];
  const minor = deleted ? undefined : MARKS_AT[tick?.[1] ?? 0];
  const marks: ChartAxisMarks = {
    ...(major ? { major } : {}),
    ...(minor ? { minor } : {}),
    ...(values?.minorUnit !== undefined ? { minorUnit: values.minorUnit } : {}),
    ...(minorGrid
      ? { minorGridLine: lineOf(minorGrid, autoMinorGrid(host.theme), host, LINE_MINOR_GRIDLINES) }
      : {}),
    ...(markSkip > 1 ? { markSkip } : {}),
  };
  const labelAngleDeg = labelAngleOf(tick);
  const labelStep = labelStepOf(range, dataOf(REC_CATLAB));
  return {
    line: lineOf(own ?? { streams }, auto, host, LINE_AXIS),
    coloured: lineOf(own ?? { streams }, UNSTATED, host, LINE_AXIS).colorHex !== undefined,
    deleted,
    gridded: grid !== undefined,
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
    ...(Object.keys(marks).length > 0 ? { marks } : {}),
    ...(labelAngleDeg !== undefined ? { labelAngleDeg } : {}),
    ...(labelStep !== undefined ? { labelStep } : {}),
  };
}

/**
 * §2.4.327 — how far an axis' labels are turned: by `rot`, or where that is
 * none by `trot`, which counts 91…180 clockwise from the lying; not where
 * `fAutoRot` leaves it to the application.
 */
function labelAngleOf(tick: Uint8Array | undefined): number | undefined {
  if (!tick || tick.length < 30) return undefined;
  const flags = u16(tick, 24);
  if ((flags & 0x20) !== 0) return undefined;
  const rot = (flags >> 2) & 0x7;
  if (rot === 2) return 90;
  if (rot === 3) return -90;
  const trot = u16(tick, 28);
  if (rot !== 0 || trot > 180) return undefined;
  return trot <= 90 ? trot : 90 - trot;
}

/**
 * §2.4.39 — the step between an axis' labels, where §2.4.38 CatLab says it is
 * its author's. A file without a CatLab says it of none, and 1 of every axis.
 */
function labelStepOf(
  range: Uint8Array | undefined,
  catLab: Uint8Array | undefined,
): number | undefined {
  if (!range || range.length < 8) return undefined;
  const step = u16(range, 2);
  const own = catLab && catLab.length >= 10 ? (u16(catLab, 8) & 0x0001) === 0 : step > 1;
  return own && step >= 1 ? step : undefined;
}

const LABELS_AT: Readonly<Record<number, 'none' | 'low' | 'high'>> = {
  0: 'none',
  1: 'low',
  2: 'high',
};

/** §2.4.327 Tick's tktMajor and tktMinor: which side of the axis the marks stand on. */
const MARKS_AT: Readonly<Record<number, ChartTickMark>> = { 1: 'in', 2: 'out', 3: 'cross' };

// §2.4.341 — five doubles (the ends, the steps, the crossing), then the flags of
// those left automatic. A logarithmic axis (bit 5) states them as powers of 10: so
// LibreOffice writes and reads them, and the standard says nothing of it.
function valueAxisRange(data: Uint8Array | undefined): BiffAxis['values'] {
  if (!data || data.length < 42) return undefined;
  const flags = u16(data, 40);
  const logged = (flags & SCALE_IS_LOG) !== 0;
  const view = new DataView(data.buffer, data.byteOffset, data.length);
  const stated = (bit: number, at: number): number | undefined => {
    const n = view.getFloat64(at, true);
    const v = logged ? 10 ** n : n;
    return (flags & bit) === 0 && Number.isFinite(v) ? v : undefined;
  };
  const min = stated(0x01, 0);
  const max = stated(0x02, 8);
  const majorUnit = stated(0x04, 16);
  const minorUnit = stated(0x08, 24);
  const crossedAt = (flags & 0x80) !== 0 ? 'max' : stated(0x10, 32);
  return {
    ...(min !== undefined ? { min } : {}),
    ...(max !== undefined ? { max } : {}),
    ...(majorUnit !== undefined && majorUnit > 0 ? { majorUnit } : {}),
    ...(minorUnit !== undefined && minorUnit > 0 ? { minorUnit } : {}),
    ...(crossedAt !== undefined ? { crossedAt } : {}),
    ...((flags & 0x40) !== 0 ? { reversed: true } : {}),
    ...(logged ? { logBase: 10 } : {}),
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
    ...(ends?.logBase !== undefined ? { valAxisLogBase: ends.logBase } : {}),
    ...(ends?.crossedAt !== undefined ? { catAxisCrosses: ends.crossedAt } : {}),
    ...(xEnds?.min !== undefined ? { xAxisMin: xEnds.min } : {}),
    ...(xEnds?.max !== undefined ? { xAxisMax: xEnds.max } : {}),
    ...(xEnds?.majorUnit !== undefined ? { xAxisMajorUnit: xEnds.majorUnit } : {}),
    ...(xEnds?.logBase !== undefined ? { xAxisLogBase: xEnds.logBase } : {}),
    ...(format ? { numberFormat: format } : {}),
    ...(type === 'scatter' && xFormat ? { xNumberFormat: xFormat } : {}),
    ...(xEnds?.crossedAt !== undefined ? { valAxisCrosses: xEnds.crossedAt } : {}),
    ...(cat?.labels ? { catTickLabelPos: cat.labels } : {}),
    ...(val?.labels ? { valTickLabelPos: val.labels } : {}),
    ...(cat?.marks ? { catAxisMarks: cat.marks } : {}),
    ...(val?.marks ? { valAxisMarks: val.marks } : {}),
    ...(cat && type !== 'scatter' && cat.labelAngleDeg !== undefined
      ? { catLabelAngleDeg: cat.labelAngleDeg }
      : {}),
    ...(cat && type !== 'scatter' && cat.labelStep !== undefined
      ? { catLabelStep: cat.labelStep }
      : {}),
    ...(cat?.categories?.reversed || xEnds?.reversed ? { catAxisReversed: true } : {}),
    ...(cat?.categories?.crossedAtMax ? { valAxisCrosses: 'max' } : {}),
    ...(cat ? { catAxisLine: cat.line } : {}),
    ...(cat?.deleted ? { catAxisDeleted: true } : {}),
    ...(cat && type === 'scatter' ? { xGridLine: cat.grid } : {}),
    ...(cat && type !== 'scatter' && !cat.grid.none ? { catGridLine: cat.grid } : {}),
    ...(cat?.categories && type !== 'scatter' ? { crossBetween: cat.categories.crossBetween } : {}),
    ...(val ? { valAxisLine: val.line, gridLine: val.grid } : {}),
    ...(val?.deleted ? { valAxisDeleted: true } : {}),
    ...(type === 'radar' && (val?.coloured || cat?.gridded) ? { radarSpokes: true } : {}),
    ...(ends?.reversed ? { valAxisReversed: true } : {}),
  };
}

/** The value axis of the second axis group, drawn opposite the first's. */
function secondaryAxisOf(
  axisGroup: ReadonlyArray<ChartNode>,
  host: FormatHost,
  formats: AxisFormats,
  isFirstReversed: boolean,
): Partial<Chart> {
  const val = axisOf(axisGroup, AXIS_VALUE, host);
  if (!val) return {};
  const title = titleOf(axisGroup, TITLE_OF_VALUES);
  const format = val.ifmt === undefined ? formats.secondary : formats.formatCode(val.ifmt);
  const { min, max, majorUnit, logBase, reversed } = val.values ?? {};
  // Where it crosses its own category axis, and which way that one runs.
  const own = axisOf(axisGroup, AXIS_CATEGORY, host)?.categories;
  const isReversed = own?.reversed === true;
  return {
    ...(own && !own.crossedAtMax ? { secondaryValAxisCrosses: 'autoZero' } : {}),
    ...(own && isReversed !== isFirstReversed ? { secondaryCatAxisReversed: isReversed } : {}),
    ...(val.labels ? { secondaryValTickLabelPos: val.labels } : {}),
    secondaryValAxisLine: val.line,
    ...(val.marks ? { secondaryValAxisMarks: val.marks } : {}),
    ...(val.deleted ? { secondaryValAxisDeleted: true } : {}),
    ...(title ? { secondaryValAxisTitle: title } : {}),
    ...(min !== undefined ? { secondaryValAxisMin: min } : {}),
    ...(max !== undefined ? { secondaryValAxisMax: max } : {}),
    ...(majorUnit !== undefined ? { secondaryValAxisMajorUnit: majorUnit } : {}),
    ...(logBase !== undefined ? { secondaryValAxisLogBase: logBase } : {}),
    ...(reversed ? { secondaryValAxisReversed: true } : {}),
    ...(format ? { secondaryNumberFormat: format } : {}),
  };
}

/**
 * The side a legend stands on: the one its CrtLayout12 docks it to (§2.4.66),
 * or, in a file from before Excel 2007, the edge of the chart its rectangle
 * stands nearest (§2.4.152: in 4000ths of the chart). LibreOffice writes one of no
 * size and the side into the byte after it, numbered alike, where it reads it too.
 */
function legendSide(legend: ChartNode): NonNullable<Chart['legendPos']> {
  const layout = legend.kids.find((n) => n.type === REC_CRTLAYOUT12 && n.data.length >= 18);
  const docked = layout && LEGEND_SIDES[(u16(layout.data, 16) >> 1) & 0x0f];
  if (docked) return docked;
  const [x, y, w, h] = [0, 4, 8, 12].map((at) => u16(legend.data, at)) as [
    number,
    number,
    number,
    number,
  ];
  if (w === 0 && h === 0) return LEGEND_SIDES[legend.data[16] ?? 0] ?? 'r';
  const room = { r: 4000 - x - w, b: 4000 - y - h, l: x, t: y };
  const sides = ['r', 'b', 'l', 't'] as const;
  return sides.reduce((near, side) => (room[side] < room[near] ? side : near));
}

// The (row, col) cells of a range, in vector order (row-major) — a single-column
// or single-row range yields its values in order.
const PTG_UNION = 0x10;
const PTG_PAREN = 0x15;
// Above 0x1F a ptg's low five bits say what it is, the two over them its class.
const PTG_REF = 0x04;
const PTG_AREA = 0x05;
const PTG_MEM_AREA = 0x06;
const PTG_MEM_FUNC = 0x09;
const PTG_REF_3D = 0x1a;
const PTG_AREA_3D = 0x1b;

// Parse an AI formula into the ranges it names: a PtgArea or PtgRef, or their
// 3-D forms, which lead with the ixti of the sheet they read — a series name is
// a PtgRef3d to one cell (12843-1.xls's are) — or a union of several, which
// Excel writes behind a PtgMemFunc and closes with a PtgUnion for each comma.
// Anything else (a defined name, a formula to work out) is unsupported →
// undefined.
function parseRanges(rgce: Uint8Array): Ranges | undefined {
  const out: Array<Range> = [];
  for (let at = 0; at < rgce.length; ) {
    const ptg = rgce[at]!;
    const what = ptg & 0x1f;
    if (ptg === PTG_UNION || ptg === PTG_PAREN) at += 1;
    else if (what === PTG_MEM_FUNC) at += 3;
    else if (what === PTG_MEM_AREA) at += 7;
    else {
      const threeD = what === PTG_AREA_3D || what === PTG_REF_3D;
      const area = what === PTG_AREA_3D || what === PTG_AREA;
      if (!threeD && !area && what !== PTG_REF) return undefined;
      const off = at + (threeD ? 3 : 1);
      const end = off + (area ? 8 : 4);
      if (end > rgce.length) return undefined;
      const column = (o: number): number => u16(rgce, o) & 0x3fff;
      out.push({
        r0: u16(rgce, off),
        r1: u16(rgce, area ? off + 2 : off),
        c0: column(area ? off + 4 : off + 2),
        c1: column(area ? off + 6 : off + 2),
        ...(threeD ? { ixti: u16(rgce, at + 1) } : {}),
      });
      at = end;
    }
  }
  return out.length > 0 ? out : undefined;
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
