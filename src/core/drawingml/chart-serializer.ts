// ECMA-376 Part 1 §21.2 — a Chart written back as a DrawingML chart part
// (chart1.xml): the inverse of chart-parser.ts, shared by the xlsx writer (the
// charts of its sheets) and the docx writer (its drawings' charts).
//
// The elements stand in the order the schema gives them, the ones it requires
// are always there, and nothing is named that the file does not hold: a chart
// says where its cells are only in the workbook that has them, and states its
// numbers itself (`c:numLit`, `c:strLit`) anywhere else. What Office draws where
// an element is missing, other than what we drew, is said outright: rounded
// corners, ticks across the axes, a line smoothed, a title of its own making.
//
// What the chart left to its application stays left to it: a title made up of its
// series' name, the text of a part that is set as the whole chart is, and, in a file
// that keeps the theme they come from, its automatic colours, rules and faces
// (`Chart.automatic`). A file without that theme is told them once, for the chart.

import type {
  Chart,
  ChartAutomatic,
  ChartAxisMarks,
  ChartBox,
  ChartDataLabels,
  ChartDateAxis,
  ChartErrorBars,
  ChartLabelPosition,
  ChartLegendEntry,
  ChartLineGroup,
  ChartLineStyle,
  ChartMarker,
  ChartOfPie,
  ChartPlacements,
  ChartSeries,
  ChartSurface,
  ChartTextStyle,
  ChartTitlePlacement,
  ChartTrendLabel,
  ChartTrendline,
  ChartType,
  ShapeFill,
  ShapeShadow,
} from '@/core/document-model';
import type { ChartCell, ChartCellColumn, ChartCellSource } from '@/core/drawingml/chart-caches';
import type { Loss } from '@/core/ir';
import { standsBehind } from '@/core/drawingml/chart-box';
import { categoryLevels } from '@/core/drawingml/chart-caches';
import {
  AXIS_RULE,
  GRID_RULE,
  MINOR_GRID_RULE,
  SERIES_COLORS,
  drawnMarker,
  drawsLines,
  joinsPoints,
  labelTextOf,
  labelsOf,
  markedAt,
  pointLabelText,
  scatterMarks,
  seriesColor,
  seriesStroke,
  shadowAt,
  sliceColor,
  turnColor,
} from '@/core/drawingml/chart-geometry';
import { chartPictures } from '@/core/drawingml/chart-fill';
import { groupingOf } from '@/core/drawingml/chart-groups';
import { gradFillXml, shadowXml, srgbXml } from '@/core/drawingml/fill-xml';
import { printsDate } from '@/core/drawingml/chart-date-axis';
import { pointsPerSeries } from '@/core/drawingml/chart-parser';
import { placementXml, titleTurn } from '@/core/drawingml/chart-placement';

const C_NS = 'http://schemas.openxmlformats.org/drawingml/2006/chart';
const A_NS = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const R_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

const EMU_PER_PT = 12_700;
/** §20.1.10.35 ST_LineWidth — the widest a line may be. */
const MOST_LINE_EMU = 20_116_800;

/** A chart as it is written into a file that draws what is unsaid as the chart's own file does. */
type Copied = Chart & {
  /** What that is; absent, the file is told all. */
  readonly unsaid?: ChartAutomatic;
};

/** The ids of a pair of axes: the one the categories run along, and the values'. */
interface AxisIds {
  readonly cat: number;
  readonly val: number;
}
const PRIMARY: AxisIds = { cat: 111111111, val: 222222222 };
const SECONDARY: AxisIds = { cat: 333333333, val: 444444444 };
/** The axis a surface's series stand along. */
const SERIES_AXIS = 555555555;
/**
 * As many bands of a surface as are written with their colours. An axis seldom has
 * more, and one left without takes its colour from the theme of the file it is in.
 */
const LEAST_BANDS = 15;

/** The series of one type over one pair of axes: one element of the plot area. */
interface Group {
  readonly type: ChartType;
  readonly secondary: boolean;
  readonly series: ReadonlyArray<{ readonly series: ChartSeries; readonly index: number }>;
}

/**
 * What of a chart {@link chartSpaceXml} has no place for.
 *
 * @param chart The chart.
 * @param cells The workbook the part is written into, if any.
 * @returns Each loss, how badly it affects the chart and what it is.
 */
export function chartSpaceLosses(
  chart: Chart,
  cells?: ChartCellSource,
): ReadonlyArray<Pick<Loss, 'severity' | 'detail'>> {
  const out: Array<Pick<Loss, 'severity' | 'detail'>> = [];
  if (chart.type === 'unknown') {
    const detail = 'a chart of a kind not read was written as an empty frame';
    out.push({ severity: 'dropped', detail });
  }
  // §21.2.2.200 — literal labels are of one level; only cells hold several.
  const ref = chart.categoriesRef;
  if (chart.categoryGroups?.length && !(ref && cells?.cellsOf(ref, false, 1))) {
    const detail = 'a chart lost the outer levels of its categories, which only cells hold';
    out.push({ severity: 'dropped', detail });
  }
  if (chartPictures(chart).size > 0) {
    const detail = 'a chart lost the pictures that fill its parts';
    out.push({ severity: 'dropped', detail });
  }
  if (chart.shapesOver) {
    const detail = 'a chart lost the shapes drawn over it';
    out.push({ severity: 'dropped', detail });
  }
  return out;
}

/**
 * Write a {@link Chart} as a DrawingML chart part — the inverse of `parseChart`.
 *
 * @param source The chart.
 * @param cells The workbook the part is written into, whose cells it then
 *              names. Absent, or where it has no cells a reference names, the
 *              chart carries its values as literals.
 * @param keepsTheme Whether the file has the theme the chart was read with: what
 *              the chart leaves to it is left so again.
 * @returns The chart1.xml document as a string, with its XML declaration.
 */
export function chartSpaceXml(source: Chart, cells?: ChartCellSource, keepsTheme = false): string {
  const { automatic } = source;
  const chart: Copied =
    keepsTheme && automatic && !automatic.ownTheme ? { ...source, unsaid: automatic } : source;
  const groups = groupsOf(chart);
  const hasAxes = chart.type !== 'pie';
  const secondary = hasAxes && groups.some((g) => g.secondary);
  const plot =
    layoutXml(chart) +
    groups.map((g, i) => groupXml(chart, g, i === 0, cells)).join('') +
    (hasAxes ? axesXml(chart, secondary) + dataTableXml(chart) : '') +
    plotShapeXml(chart);
  return (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    `<c:chartSpace xmlns:c="${C_NS}" xmlns:a="${A_NS}" xmlns:r="${R_NS}">` +
    (cells?.date1904 || chart.dateAxis?.date1904 ? '<c:date1904 val="1"/>' : '') +
    `<c:roundedCorners val="${chart.roundedCorners ? 1 : 0}"/>` +
    chartStyleXml(automatic) +
    '<c:chart>' +
    titleXml(chart.title, partOf(chart, 'title'), 0, chart.title === automatic?.title) +
    `<c:autoTitleDeleted val="${chart.title ? 0 : 1}"/>` +
    viewXml(chart) +
    `<c:plotArea>${plot}</c:plotArea>` +
    (chart.hasLegend
      ? `<c:legend><c:legendPos val="${chart.legendPos ?? (chart.type === 'pie' ? 'r' : 'b')}"/>` +
        (chart.legendEntries ?? []).map((entry) => legendEntryXml(chart, entry)).join('') +
        `${placementXml(chart.placements?.legend)}${overlayXml(chart.overlaid?.legend)}` +
        `${boxXml(chart.boxes?.legend)}${textXml(textOf(chart, chart.text?.legend))}</c:legend>`
      : '') +
    `<c:plotVisOnly val="${chart.plotsHiddenCells ? 0 : 1}"/>` +
    `<c:dispBlanksAs val="${chart.dispBlanksAs ?? 'zero'}"/>` +
    '</c:chart>' +
    frameXml(chart) +
    textXml(over(automatic?.text, chart.unsaid?.plainText)) +
    '</c:chartSpace>'
  );
}

/** §21.2.2.54 `c:dTable`. */
function dataTableXml(chart: Copied): string {
  const { dataTable: table } = chart;
  if (!table) return '';
  const says = (tag: string, on: boolean): string => `<c:${tag} val="${on ? 1 : 0}"/>`;
  return (
    '<c:dTable>' +
    says('showHorzBorder', table.rowRules) +
    says('showVertBorder', table.columnRules) +
    says('showOutline', table.outline) +
    says('showKeys', table.keys) +
    shapeXml(undefined, lineOver(table.line, chart.unsaid?.frame?.line)) +
    `${textXml(textOf(chart, chart.text?.dataTable))}</c:dTable>`
  );
}

/**
 * The style a chart's automatic parts go by, as Office 2010 and later write it where it is theirs.
 *
 * @param automatic What the application draws by itself.
 * @returns `c:style`, in an `mc:AlternateContent` where its rules are grey; nothing for the usual one.
 */
export function chartStyleXml({ style = 2, greyRules }: ChartAutomatic = {}): string {
  const old = `<c:style val="${whole(style, 1, 48)}"/>`;
  if (!greyRules) return style === 2 ? '' : old;
  return (
    '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">' +
    '<mc:Choice Requires="c14" xmlns:c14="http://schemas.microsoft.com/office/drawing/2007/8/2/chart">' +
    `<c14:style val="${100 + whole(style, 1, 48)}"/></mc:Choice>` +
    `<mc:Fallback>${old}</mc:Fallback></mc:AlternateContent>`
  );
}

// ── what goes without saying ───────────────────────────────────────────────

/** What a style says that what stands under it does not; `undefined`, nothing. */
function over(
  style: ChartTextStyle | undefined,
  under: ChartTextStyle | undefined,
): ChartTextStyle | undefined {
  if (!style || !under) return style;
  const own = TEXT_KEYS.filter((key) => style[key] !== undefined && style[key] !== under[key]);
  return own.length > 0 ? Object.fromEntries(own.map((key) => [key, style[key]])) : undefined;
}

const TEXT_KEYS = [
  'family',
  'eastAsia',
  'eastAsianLang',
  'sizePt',
  'bold',
  'italic',
  'colorHex',
] as const satisfies ReadonlyArray<keyof ChartTextStyle>;

/** What a part of the chart says of its text over the chart's own. */
const textOf = (chart: Copied, style: ChartTextStyle | undefined): ChartTextStyle | undefined =>
  over(style, chart.automatic?.text);

/**
 * …and a title over it, which is bold where the chart does not say, and the chart's
 * own of a size of its own. In another file that size is told.
 */
function titleTextOf(chart: Copied, part: keyof ChartPlacements): ChartTextStyle | undefined {
  const style = chart.text?.[part];
  const { sizePt: textPt, ...text } = chart.automatic?.text ?? {};
  if (!chart.automatic?.text) return style;
  const sizePt = part === 'title' ? chart.unsaid?.titlePt : chart.unsaid && textPt;
  return over(style, { bold: true, ...text, ...(sizePt !== undefined ? { sizePt } : {}) });
}

/** A line, unless it is the one the application draws by itself. */
const lineOver = (
  line: ChartLineStyle | undefined,
  own: ChartLineStyle | undefined,
): ChartLineStyle | undefined => (line && own && isSameLine(line, own) ? undefined : line);

const isSameLine = (a: ChartLineStyle, b: ChartLineStyle): boolean =>
  (['none', 'colorHex', 'widthPt', 'dash'] as const).every((key) => a[key] === b[key]);

// ── the plot ───────────────────────────────────────────────────────────────

/** A chart's series by type and axes: the chart's own type on its first axes leads, as it is read. */
function groupsOf(chart: Chart): ReadonlyArray<Group> {
  const groups = new Map<
    string,
    { type: ChartType; secondary: boolean; series: Array<Group['series'][number]> }
  >();
  const groupFor = (type: ChartType, secondary: boolean): Array<Group['series'][number]> => {
    const key = `${type} ${secondary}`;
    const group = groups.get(key) ?? { type, secondary, series: [] };
    groups.set(key, group);
    return group.series;
  };
  if (chart.series.some((s) => !s.type && !s.secondaryAxis) || chart.series.length === 0) {
    groupFor(chart.type, false);
  }
  chart.series.forEach((series, index) => {
    groupFor(series.type ?? chart.type, series.secondaryAxis === true).push({ series, index });
  });
  return [...groups.values()];
}

function groupXml(
  chart: Copied,
  group: Group,
  first: boolean,
  cells: ChartCellSource | undefined,
): string {
  const { type } = group;
  const ids = group.secondary ? SECONDARY : PRIMARY;
  const series = group.series.map((s) => seriesXml(chart, group, first, s, cells)).join('');
  const labels = labelsXml(chart, type);
  const axIds = `<c:axId val="${ids.cat}"/><c:axId val="${ids.val}"/>`;
  const varies = group.series[0]?.series.varyColors ?? type === 'pie';
  const varied = `<c:varyColors val="${varies ? 1 : 0}"/>`;
  if (type === 'pie') {
    if (first && chart.pie3D) return `<c:pie3DChart>${varied}${series}${labels}</c:pie3DChart>`;
    if (first && chart.ofPie) {
      const pies = ofPieXml(chart.ofPie, chart.gapPercent ?? 100);
      return `<c:ofPieChart><c:ofPieType val="${chart.ofPie.asBar ? 'bar' : 'pie'}"/>${varied}${series}${labels}${pies}</c:ofPieChart>`;
    }
    const angle = `<c:firstSliceAng val="${whole(chart.firstSliceAngle ?? 0, 0, 360)}"/>`;
    // A ring without a hole is one that says nothing of it: the least it can say is 1 %.
    const hole =
      chart.holePercent === 0 ? '' : `<c:holeSize val="${whole(chart.holePercent ?? 50, 1, 90)}"/>`;
    return first && chart.doughnut
      ? `<c:doughnutChart>${varied}${series}${labels}${angle}${hole}</c:doughnutChart>`
      : `<c:pieChart>${varied}${series}${labels}${angle}</c:pieChart>`;
  }
  if (type === 'scatter' && chart.bubbles) {
    const { scalePercent = 100, showNegative, byWidth } = chart.bubbles;
    return (
      `<c:bubbleChart>${varied}${series}${labels}` +
      `<c:bubbleScale val="${whole(scalePercent, 0, 300)}"/>` +
      `<c:showNegBubbles val="${showNegative ? 1 : 0}"/>` +
      `${byWidth ? '<c:sizeRepresents val="w"/>' : ''}${axIds}</c:bubbleChart>`
    );
  }
  if (type === 'scatter') {
    const style = `<c:scatterStyle val="${chart.scatterStyle ?? 'marker'}"/>`;
    return `<c:scatterChart>${style}${varied}${series}${labels}${axIds}</c:scatterChart>`;
  }
  if (type === 'radar') {
    const style = `<c:radarStyle val="${chart.radarStyle ?? 'standard'}"/>`;
    return `<c:radarChart>${style}${varied}${series}${labels}${axIds}</c:radarChart>`;
  }
  if (type === 'surface') {
    const { view, wireframe } = chart.surface ?? {};
    const tag = view ? 'c:surface3DChart' : 'c:surfaceChart';
    return (
      `<${tag}><c:wireframe val="${wireframe ? 1 : 0}"/>${series}${bandsXml(chart)}` +
      `${axIds}<c:axId val="${SERIES_AXIS}"/></${tag}>`
    );
  }
  // Series side by side or on each other have no axis of their own, which Excel's files call 0.
  const thirdAxId = `<c:axId val="${standsBehind(chart) ? SERIES_AXIS : 0}"/>`;
  const { grouping: stated, gapPercent, overlapPercent } = groupingOf(chart, type, group.secondary);
  const drawnTogether = chart.lineGroups?.find(
    (g) => (g.of ?? 'line') === type && (g.secondaryAxis === true) === group.secondary,
  );
  if (type === 'line' || type === 'area') {
    const grouping = `<c:grouping val="${stated && stated !== 'clustered' ? stated : 'standard'}"/>`;
    if (first && chart.layers3D) {
      const depth = `<c:gapDepth val="${whole(chart.layers3D.gapDepth, 0, 500)}"/>`;
      const tag = type === 'area' ? 'c:area3DChart' : 'c:line3DChart';
      const lines = drawnTogether?.dropLine ? groupLinesXml(drawnTogether) : '';
      return `<${tag}>${grouping}${varied}${series}${labels}${lines}${depth}${axIds}${thirdAxId}</${tag}>`;
    }
    if (type === 'area') {
      const lines = drawnTogether ? groupLinesXml(drawnTogether) : '';
      return `<c:areaChart>${grouping}${varied}${series}${labels}${lines}${axIds}</c:areaChart>`;
    }
    const own = drawnTogether;
    const lines = own ? groupLinesXml(own) : '';
    // A stock chart holds three series or four, and nothing else is one.
    return own?.stock && (group.series.length === 3 || group.series.length === 4)
      ? `<c:stockChart>${series}${labels}${lines}${axIds}</c:stockChart>`
      : `<c:lineChart>${grouping}${varied}${series}${labels}${lines}` +
          `<c:marker val="${chart.lineMarkers ? 1 : 0}"/>${axIds}</c:lineChart>`;
  }
  // A chart of a kind we read none of keeps its place: bars, and none of them.
  const stacked = stated === 'stacked' || stated === 'percentStacked';
  const head =
    `<c:barDir val="${chart.barDir ?? 'col'}"/>` +
    `<c:grouping val="${stated ?? 'clustered'}"/>${varied}${series}${labels}` +
    `<c:gapWidth val="${whole(gapPercent ?? 150, 0, 500)}"/>`;
  if (first && chart.bar3D) {
    const depth = `<c:gapDepth val="${whole(chart.bar3D.gapDepth, 0, 500)}"/>`;
    return `<c:bar3DChart>${head}${depth}<c:shape val="${chart.bar3D.shape ?? 'box'}"/>${axIds}${thirdAxId}</c:bar3DChart>`;
  }
  // Stacked bars lie in one column only where they overlap whole.
  const overlap = whole(overlapPercent ?? (stacked ? 100 : 0), -100, 100);
  const lines = drawnTogether ? groupLinesXml(drawnTogether) : '';
  return `<c:barChart>${head}<c:overlap val="${overlap}"/>${lines}${axIds}</c:barChart>`;
}

/** How each band of a surface is painted: as stated, or as the turn of its colours has it. */
function bandsXml({ surface = {}, seriesColorCycle, unsaid }: Copied): string {
  const stated = new Map((surface.bands ?? []).map((band) => [band.idx, band]));
  if (unsaid) {
    const own = [...stated.values()].map(
      ({ idx, fillHex, line }) =>
        `<c:bandFmt><c:idx val="${idx}"/>${shapeXml(fillHex, line, false)}</c:bandFmt>`,
    );
    return own.length > 0 ? `<c:bandFmts>${own.join('')}</c:bandFmts>` : '';
  }
  // A band may be numbered in the billions: those between are not written for it.
  const turn = Math.max(LEAST_BANDS, seriesColorCycle?.length ?? SERIES_COLORS.length);
  const numbers = new Set([...Array(turn).keys(), ...stated.keys()]);
  const bands = [...numbers]
    .sort((a, b) => a - b)
    .map((idx) => {
      const { fillHex, line } = stated.get(idx) ?? {};
      const color = fillHex ?? turnColor(idx, 0, seriesColorCycle);
      const shape = surface.wireframe
        ? shapeXml(undefined, { colorHex: color, ...line }, false)
        : shapeXml(color, line ?? surface.meshLine);
      return `<c:bandFmt><c:idx val="${idx}"/>${shape}</c:bandFmt>`;
    });
  return `<c:bandFmts>${bands.join('')}</c:bandFmts>`;
}

const SPLIT_NAMES = {
  position: 'pos',
  value: 'val',
  percent: 'percent',
  custom: 'cust',
} as const;

/** What a pie of pie says after its series: its gap, its split, its second plot's size and lines. */
function ofPieXml(ofPie: ChartOfPie, gapPercent: number): string {
  const { split, splitAt, secondPoints, sizePercent = 75, seriesLine } = ofPie;
  const second = (secondPoints ?? []).map((idx) => `<c:secondPiePt val="${idx}"/>`).join('');
  return (
    `<c:gapWidth val="${whole(gapPercent, 0, 500)}"/>` +
    `<c:splitType val="${split ? SPLIT_NAMES[split] : 'auto'}"/>` +
    (splitAt !== undefined ? `<c:splitPos val="${splitAt}"/>` : '') +
    (split === 'custom' ? `<c:custSplit>${second}</c:custSplit>` : '') +
    `<c:secondPieSize val="${whole(sizePercent, 5, 200)}"/>` +
    (seriesLine ? `<c:serLines>${shapeXml(undefined, seriesLine, false)}</c:serLines>` : '')
  );
}

/** The lines and bars a group's series draw together. */
function groupLinesXml(group: ChartLineGroup): string {
  const { dropLine, highLowLine, upDownBars, seriesLine } = group;
  const lines = (tag: string, line: ChartLineStyle | undefined): string =>
    line ? `<c:${tag}>${shapeXml(undefined, line, false)}</c:${tag}>` : '';
  const bars = (tag: string, { fillHex, line, fill }: ChartSurface): string =>
    `<c:${tag}>${shapeXml(fillHex, line, true, fill)}</c:${tag}>`;
  return (
    lines('dropLines', dropLine) +
    lines('hiLowLines', highLowLine) +
    lines('serLines', seriesLine) +
    (upDownBars
      ? `<c:upDownBars><c:gapWidth val="${whole(upDownBars.gapPercent ?? 150, 0, 500)}"/>` +
        `${bars('upBars', upDownBars.up)}${bars('downBars', upDownBars.down)}</c:upDownBars>`
      : '')
  );
}

function seriesXml(
  chart: Copied,
  group: Group,
  first: boolean,
  { series: s, index }: Group['series'][number],
  cells: ChartCellSource | undefined,
): string {
  const { type } = group;
  const { unsaid } = chart;
  const scatter = type === 'scatter';
  const bubbles = scatter && chart.bubbles !== undefined;
  const lined = drawsLines(chart, type) && !bubbles;
  // The turn of colours is the file's, by its theme, and one that has another is
  // told which colour is whose.
  const varies = s.varyColors ?? type === 'pie';
  const color = s.colorHex ?? (varies || unsaid ? undefined : seriesColor(chart, s, index));
  const lineOf = (line: ChartLineStyle | undefined, own?: string): ChartLineStyle | undefined =>
    line?.none || own === undefined ? line : { colorHex: own, ...line };
  // …and so are the width of a line that states none, and the marks along it.
  const ruled = unsaid
    ? s.line
    : joinsPoints(chart, s)
      ? { colorHex: color ?? '', ...s.line, widthPt: seriesStroke(chart, s).widthPt }
      : { none: true };
  const marked = lined && (scatter ? scatterMarks(chart) : chart.lineMarkers === true);
  const markOf = (as: ChartSeries): ChartMarker | undefined => {
    if (unsaid) return as.marker;
    return marked ? drawnMarker(chart, as, index, color ?? '') : { symbol: 'none' };
  };
  // Each slice takes its turn of the colours, and each bar or bubble that varies.
  const takesTurns = !unsaid && (type === 'pie' || varies);
  const points = [
    ...new Set([
      ...(s.pointColors ?? []).map((p) => p.idx),
      ...(s.pointLines ?? []).map((p) => p.idx),
      ...(lined ? [] : (s.pointShadows ?? []).map((p) => p.idx)),
      ...(lined ? (s.pointMarkers ?? []).map((p) => p.idx) : []),
      ...(type === 'pie' ? (s.pointExplosions ?? []).map((p) => p.idx) : []),
      ...(type === 'bar' ? (s.pointInverts ?? []).map((p) => p.idx) : []),
      ...(takesTurns ? s.values.map((_, i) => i) : []),
      // …and so does the one of all the second plot's points.
      ...(takesTurns && type === 'pie' && chart.ofPie ? [s.values.length] : []),
    ]),
  ].sort((a, b) => a - b);
  const plain = type === 'surface';
  const dPts = (plain ? [] : points)
    .map((idx) => {
      const fill = takesTurns
        ? sliceColor(chart, s, idx)
        : s.pointColors?.find((p) => p.idx === idx)?.colorHex;
      const more = s.pointColors?.find((p) => p.idx === idx)?.fill;
      const line = s.pointLines?.find((p) => p.idx === idx)?.line;
      const ownMark = s.pointMarkers?.some((p) => p.idx === idx);
      const explosion = s.pointExplosions?.find((p) => p.idx === idx)?.percent;
      return (
        `<c:dPt><c:idx val="${idx}"/>` +
        (type === 'bar' || bubbles
          ? invertXml(s.pointInverts?.find((p) => p.idx === idx)?.inverts ?? s.invertsNegative)
          : '') +
        (lined && ownMark ? markerXml(markOf(markedAt(s, idx))) : '') +
        '<c:bubble3D val="0"/>' +
        (type === 'pie' && explosion !== undefined
          ? `<c:explosion val="${whole(explosion, 0, 400)}"/>`
          : '') +
        (lined
          ? shapeXml(undefined, lineOf(line, fill), false)
          : shapeXml(fill, line, false, more, shadowAt(s, idx) ?? (s.shadow && 'none'))) +
        '</c:dPt>'
      );
    })
    .join('');
  const most = pointsPerSeries(chart.series.length);
  const visibleOnly = !chart.plotsHiddenCells;
  const at = (
    ref: string | undefined,
    visible = visibleOnly,
  ): ReadonlyArray<ChartCellColumn> | undefined =>
    ref ? cells?.cellsOf(ref, visible, most) : undefined;
  const values = numbersXml(s, s.values, at(s.valuesRef) && s.valuesRef);
  // An axis linked to its cells shows the format they are written with.
  const { xNumberFormat } = chart;
  const xFormat =
    xNumberFormat !== undefined && xNumberFormat === chart.automatic?.formats?.xAxis
      ? { numberFormat: xNumberFormat }
      : {};
  return (
    `<c:ser><c:idx val="${unsaid ? turnOf(chart, index) : index}"/><c:order val="${index}"/>` +
    nameXml(s, at(s.nameRef, false) !== undefined) +
    (lined
      ? shapeXml(undefined, ruled, false, undefined, s.shadow)
      : shapeXml(color, lineOver(s.line, unsaid?.outline), false, s.fill, s.shadow)) +
    (type === 'bar' || bubbles ? invertXml(s.invertsNegative) : '') +
    (lined ? markerXml(markOf(s)) : '') +
    (type === 'pie' && s.explosion !== undefined
      ? `<c:explosion val="${whole(s.explosion, 0, 400)}"/>`
      : '') +
    dPts +
    (plain ? '' : ownLabelsXml(chart, type, s, index)) +
    (type === 'pie' || type === 'radar' || plain
      ? ''
      : (s.trendlines ?? []).map((line) => trendlineXml(chart, line)).join('') +
        (s.errorBars ?? [])
          .map((bars) => errorBarsXml(type, bars, (ref) => at(ref) && ref))
          .join('')) +
    (scatter
      ? s.xValues
        ? `<c:xVal>${numbersXml({ blanks: s.blanks, ...xFormat }, s.xValues, at(s.xValuesRef) && s.xValuesRef)}</c:xVal>`
        : ''
      : categoriesXml(chart, at(chart.categoriesRef), at(s.valuesRef))) +
    (scatter ? `<c:yVal>${values}</c:yVal>` : `<c:val>${values}</c:val>`) +
    // Excel has no bubbles without sizes: it gives a series that names none a list of ones.
    (bubbles
      ? `<c:bubbleSize>${numbersXml({}, s.bubbleSizes ?? s.values.map(() => 1), at(s.bubbleSizesRef) && s.bubbleSizesRef)}</c:bubbleSize>`
      : '') +
    (bubbles ? '<c:bubble3D val="0"/>' : '') +
    (type === 'bar' && s.barShape ? `<c:shape val="${s.barShape}"/>` : '') +
    // Office smooths a line that does not say; a radar's never is.
    (lined && type !== 'radar' ? `<c:smooth val="${s.smooth ? 1 : 0}"/>` : '') +
    (type === 'bar' && s.negativeHex ? negativeColorXml(s.negativeHex) : '') +
    '</c:ser>'
  );
}

/** §21.2.2.211 — a curve through a series; its equation and its R² are said whether shown or not. */
function trendlineXml(chart: Copied, line: ChartTrendline): string {
  const { kind, name, order = 2, period = 2, forward, backward, intercept, label } = line;
  const num = (tag: string, v: number | undefined): string =>
    v === undefined ? '' : `<c:${tag} val="${v}"/>`;
  const shows = (tag: string, on = false): string => `<c:${tag} val="${on ? 1 : 0}"/>`;
  const { showsEquation, showsRSquared } = line;
  return (
    '<c:trendline>' +
    (name ? `<c:name>${esc(name)}</c:name>` : '') +
    `${shapeXml(undefined, line.line, false)}<c:trendlineType val="${kind}"/>` +
    (kind === 'poly' ? num('order', whole(order, 2, 6)) : '') +
    (kind === 'movingAvg' ? num('period', whole(period, 2, 255)) : '') +
    num('forward', forward) +
    num('backward', backward) +
    num('intercept', intercept) +
    shows('dispRSqr', showsRSquared) +
    shows('dispEq', showsEquation) +
    (showsEquation || showsRSquared ? trendLabelXml(chart, label) : '') +
    '</c:trendline>'
  );
}

/** §21.2.2.212 — the words beside it. */
function trendLabelXml(chart: Copied, label: ChartTrendLabel = {}): string {
  const { text, numberFormat = 'General', place, box } = label;
  const style = textOf(chart, label.style);
  return (
    `<c:trendlineLbl>${placementXml(place)}` +
    (text === undefined ? '' : richXml(text, style)) +
    `<c:numFmt formatCode="${esc(numberFormat)}" sourceLinked="0"/>${boxXml(box)}` +
    `${text === undefined ? textXml(style) : ''}</c:trendlineLbl>`
  );
}

const ERROR_KINDS = {
  value: 'fixedVal',
  percent: 'percentage',
  deviation: 'stdDev',
  error: 'stdErr',
  custom: 'cust',
} as const satisfies Record<ChartErrorBars['by'], string>;

/**
 * §21.2.2.55 — how far off a series' points may be. Office says which axis they go along for
 * lines and scatters alone ([MS-OI29500], errDir).
 */
function errorBarsXml(
  type: ChartType,
  { along, ends, by, value, noCap, line, ...lists }: ChartErrorBars,
  held: (ref: string | undefined) => string | undefined | false,
): string {
  const list = (tag: 'plus' | 'minus'): string => {
    const values = by === 'custom' ? lists[tag] : undefined;
    const ref = held(lists[`${tag}Ref`]) || undefined;
    return values ? `<c:${tag}>${numbersXml({}, values, ref)}</c:${tag}>` : '';
  };
  return (
    '<c:errBars>' +
    (type === 'line' || type === 'scatter' ? `<c:errDir val="${along ?? 'y'}"/>` : '') +
    `<c:errBarType val="${ends}"/><c:errValType val="${ERROR_KINDS[by]}"/>` +
    `<c:noEndCap val="${noCap ? 1 : 0}"/>${list('plus')}${list('minus')}` +
    (value === undefined ? '' : `<c:val val="${value}"/>`) +
    `${shapeXml(undefined, line, false)}</c:errBars>`
  );
}

/** Whose turn of the automatic formats a series takes: its own number, as long as no other has it too. */
function turnOf({ series }: Chart, index: number): number {
  const turns = series.map((s, i) => s.turn ?? i);
  return new Set(turns).size === turns.length ? turns[index]! : index;
}

const invertXml = (inverts = false): string => `<c:invertIfNegative val="${inverts ? 1 : 0}"/>`;

/** The colour of the bars below zero, where Office 2010 and after keep it. */
const negativeColorXml = (hex: string): string =>
  '<c:extLst><c:ext uri="{6F2FDCE9-48DA-4B69-8628-5D25D57E5C99}" ' +
  'xmlns:c14="http://schemas.microsoft.com/office/drawing/2007/8/2/chart"><c14:invertSolidFillFmt>' +
  `<c14:spPr>${solidXml(hex)}</c14:spPr></c14:invertSolidFillFmt></c:ext></c:extLst>`;

// ── where the data stands ──────────────────────────────────────────────────

function nameXml(s: ChartSeries, inCells: boolean): string {
  if (!s.name && !inCells) return '';
  const name = esc(s.name ?? '');
  return inCells
    ? `<c:tx><c:strRef><c:f>${esc(s.nameRef!)}</c:f><c:strCache><c:ptCount val="1"/>` +
        `<c:pt idx="0"><c:v>${name}</c:v></c:pt></c:strCache></c:strRef></c:tx>`
    : `<c:tx><c:v>${name}</c:v></c:tx>`;
}

/** A series' numbers: the cells they are in with a copy of them, or themselves. */
function numbersXml(
  s: Pick<ChartSeries, 'notAvailable' | 'numberFormat' | 'pointNumberFormats'> & {
    readonly blanks?: ReadonlyArray<number> | undefined;
  },
  values: ReadonlyArray<number>,
  ref: string | undefined,
): string {
  const blank = new Set(s.blanks);
  const missing = new Set(s.notAvailable);
  const formats = new Map(s.pointNumberFormats?.map((p) => [p.idx, p.formatCode]));
  const pts = values
    .map((v, i) => {
      if (missing.has(i)) return `<c:pt idx="${i}"><c:v>#N/A</c:v></c:pt>`;
      if (blank.has(i) || !Number.isFinite(v)) return '';
      const format = formats.get(i);
      return `<c:pt idx="${i}"${format ? ` formatCode="${esc(format)}"` : ''}><c:v>${v}</c:v></c:pt>`;
    })
    .join('');
  const data =
    `<c:formatCode>${esc(s.numberFormat ?? 'General')}</c:formatCode>` +
    `<c:ptCount val="${values.length}"/>${pts}`;
  return ref === undefined
    ? `<c:numLit>${data}</c:numLit>`
    : `<c:numRef><c:f>${esc(ref)}</c:f><c:numCache>${data}</c:numCache></c:numRef>`;
}

/** The categories: their cells, as many levels as they have, or the labels themselves. */
function categoriesXml(
  chart: Chart,
  columns: ReadonlyArray<ChartCellColumn> | undefined,
  along: ReadonlyArray<ChartCellColumn> | undefined,
): string {
  const points = (labels: ReadonlyArray<string | undefined>): string =>
    labels
      .map((label, i) =>
        label === undefined ? '' : `<c:pt idx="${i}"><c:v>${esc(label)}</c:v></c:pt>`,
      )
      .join('');
  if (!columns && chart.dateAxis) {
    const { serials } = chart.dateAxis;
    const dates = serials
      .map((n, i) => (n === undefined ? '' : `<c:pt idx="${i}"><c:v>${n}</c:v></c:pt>`))
      .join('');
    return (
      `<c:cat><c:numLit><c:formatCode>${esc(dateFormatOf(chart.dateAxis))}</c:formatCode>` +
      `<c:ptCount val="${serials.length}"/>${dates}</c:numLit></c:cat>`
    );
  }
  if (!columns) {
    return chart.categories.length > 0
      ? `<c:cat><c:strLit><c:ptCount val="${chart.categories.length}"/>` +
          `${points(chart.categories)}</c:strLit></c:cat>`
      : '';
  }
  const f = `<c:f>${esc(chart.categoriesRef!)}</c:f>`;
  const { inner, outer } = categoryLevels(columns, along);
  const count = `<c:ptCount val="${inner.length}"/>`;
  const texts = (level: ChartCellColumn): string => points(level.map((cell) => cell?.text));
  if (outer.length > 0) {
    const levels = [inner, ...outer].map((level) => `<c:lvl>${texts(level)}</c:lvl>`).join('');
    return `<c:cat><c:multiLvlStrRef>${f}<c:multiLvlStrCache>${count}${levels}</c:multiLvlStrCache></c:multiLvlStrRef></c:cat>`;
  }
  const held = inner.filter((cell): cell is ChartCell => cell !== undefined);
  if (held.length > 0 && held.every((cell) => cell.kind === 'number')) {
    const code = held[0]!.formatCode;
    const numbers = inner
      .map((cell, i) => {
        if (!cell) return '';
        const own = cell.formatCode === code ? '' : ` formatCode="${esc(cell.formatCode)}"`;
        return `<c:pt idx="${i}"${own}><c:v>${cell.value}</c:v></c:pt>`;
      })
      .join('');
    return (
      `<c:cat><c:numRef>${f}<c:numCache><c:formatCode>${esc(code)}</c:formatCode>` +
      `${count}${numbers}</c:numCache></c:numRef></c:cat>`
    );
  }
  return `<c:cat><c:strRef>${f}<c:strCache>${count}${texts(inner)}</c:strCache></c:strRef></c:cat>`;
}

// ── the labels on the data ─────────────────────────────────────────────────

/**
 * Where Office lets the labels of each type stand. One set anywhere else is no
 * part of the chart's schema but of what Office opens, so it is left unsaid and
 * the labels stand where the application sets them.
 */
function labelPositions(chart: Chart, type: ChartType): ReadonlyArray<ChartLabelPosition> {
  if (chart.bar3D ?? chart.layers3D) return [];
  if (type === 'line' || type === 'scatter') return ['t', 'b', 'l', 'r', 'ctr'];
  if (type === 'pie') return chart.doughnut ? [] : ['bestFit', 'ctr', 'inEnd', 'outEnd'];
  if (type !== 'bar') return [];
  const stacked = chart.grouping === 'stacked' || chart.grouping === 'percentStacked';
  return stacked ? ['ctr', 'inBase', 'inEnd'] : ['ctr', 'inBase', 'inEnd', 'outEnd'];
}

/** What the chart's labels show, whole: an element left out is one Office may show. */
function labelSwitches(
  chart: Copied,
  type: ChartType,
  shown: ChartDataLabels | undefined,
  style: ChartTextStyle | undefined,
  own?: ChartLabelPosition,
): string {
  const l: ChartDataLabels = shown ?? {};
  const position = own ?? l.position;
  const flag = (tag: string, on: boolean | undefined): string => `<c:${tag} val="${on ? 1 : 0}"/>`;
  return (
    (l.numberFormat ? `<c:numFmt formatCode="${esc(l.numberFormat)}" sourceLinked="0"/>` : '') +
    textXml(style, l.angleDeg) +
    (position && labelPositions(chart, type).includes(position)
      ? `<c:dLblPos val="${position}"/>`
      : '') +
    flag('showLegendKey', l.showLegendKey) +
    flag('showVal', l.showVal ?? chart.showValues) +
    flag('showCatName', l.showCatName) +
    flag('showSerName', l.showSerName) +
    flag('showPercent', l.showPercent) +
    flag('showBubbleSize', l.showBubbleSize) +
    (l.separator !== undefined ? `<c:separator>${esc(l.separator)}</c:separator>` : '')
  );
}

const showsLabels = (chart: Chart): boolean => chart.showValues === true || !!chart.dataLabels;

/**
 * Whether labels are tied to their points, and by what line: as the standard has
 * it for a pie, and for every other chart as Office 2013 keeps it.
 */
function leaderLines(type: ChartType, shown: ChartDataLabels | undefined): string {
  if (shown?.showLeaderLines === undefined) return '';
  const ruled = shapeXml(undefined, shown.leaderLine, false);
  const lines = (prefix: string): string =>
    `<${prefix}:showLeaderLines val="${shown.showLeaderLines ? 1 : 0}"/>` +
    (ruled ? `<${prefix}:leaderLines>${ruled}</${prefix}:leaderLines>` : '');
  if (type === 'pie') return lines('c');
  return (
    '<c:extLst><c:ext uri="{CE6537A1-D6FC-4f65-9D91-7224C49458BB}" ' +
    `xmlns:c15="http://schemas.microsoft.com/office/drawing/2012/chart">${lines('c15')}</c:ext></c:extLst>`
  );
}

const labelsXml = (chart: Copied, type: ChartType): string =>
  showsLabels(chart)
    ? `<c:dLbls>${labelSwitches(chart, type, chart.dataLabels, textOf(chart, chart.text?.dataLabels))}` +
      `${leaderLines(type, chart.dataLabels)}</c:dLbls>`
    : '';

/** Labels that say they are level where those they are read over are turned. */
const turnedOver = <T extends ChartDataLabels>(
  l: T,
  ...around: ReadonlyArray<ChartDataLabels | undefined>
): T => (l.angleDeg === undefined && around.some((a) => a?.angleDeg) ? { ...l, angleDeg: 0 } : l);

/** The labels a series words or places itself, each over what it, or the chart, shows. */
function ownLabelsXml(chart: Copied, type: ChartType, s: ChartSeries, order: number): string {
  const typed = new Set(s.pointLabels?.map((p) => p.idx));
  const places = new Map(s.pointLabelPlacements?.map((p) => [p.idx, p]));
  const styled = [...(s.pointLabelText ?? []), ...(s.pointDataLabels ?? [])].map((p) => p.idx);
  const own = [...new Set([...typed, ...places.keys(), ...styled])].sort((a, b) => a - b);
  if (own.length === 0 && !s.dataLabels && !s.labelText) return '';
  const shown = s.dataLabels ? turnedOver(s.dataLabels, chart.dataLabels) : chart.dataLabels;
  const labels = own.map((idx) => {
    // A field is written as the words it prints.
    const text = typed.has(idx) ? pointLabelText(chart, { series: s, order, idx }) : undefined;
    if (text === '') return `<c:dLbl><c:idx val="${idx}"/><c:delete val="1"/></c:dLbl>`;
    const place = places.get(idx);
    // One that says nothing of its text has its series'.
    const isStyled = !chart.automatic || s.pointLabelText?.some((p) => p.idx === idx) === true;
    const style = isStyled ? textOf(chart, labelTextOf(chart, s, idx)) : undefined;
    // Words of its own stand where its value would: one that shows nothing may
    // not be drawn at all.
    const l = turnedOver(labelsOf(chart, s, idx) ?? {}, shown, chart.dataLabels);
    const says = [l.showVal ?? chart.showValues, l.showCatName, l.showSerName, l.showPercent];
    const switches = text !== undefined && !says.some(Boolean) ? { ...l, showVal: true } : l;
    return (
      `<c:dLbl><c:idx val="${idx}"/>${placementXml(place)}` +
      (text === undefined
        ? ''
        : richXml(text, style, l.angleDeg === undefined ? undefined : bodyXml(l.angleDeg))) +
      `${labelSwitches(chart, type, switches, style, place?.position)}</c:dLbl>`
    );
  });
  const text = textOf(chart, s.labelText ?? chart.text?.dataLabels);
  return `<c:dLbls>${labels.join('')}${labelSwitches(chart, type, shown, text)}${leaderLines(type, shown)}</c:dLbls>`;
}

// ── the axes ───────────────────────────────────────────────────────────────

/** The format dates are written in: one that says they are dates, which an axis that finds out for itself goes by. */
const dateFormatOf = (axis: ChartDateAxis): string =>
  axis.numberFormat !== undefined && printsDate(axis.numberFormat)
    ? axis.numberFormat
    : 'yyyy\\-mm\\-dd';

/** What one axis says of itself; the rest is the same of them all. */
interface AxisXml {
  readonly tag: 'c:catAx' | 'c:dateAx' | 'c:valAx' | 'c:serAx';
  readonly id: number;
  readonly crosses: number;
  readonly at: 'b' | 'l' | 'r' | 't';
  readonly reversed?: boolean | undefined;
  readonly min?: number | undefined;
  readonly max?: number | undefined;
  readonly step?: number | undefined;
  /** The base of a logarithmic axis. */
  readonly logBase?: number | undefined;
  readonly deleted?: boolean | undefined;
  /** Its gridlines; `undefined`, none. */
  readonly grid?: ChartLineStyle | undefined;
  readonly title?: string | undefined;
  readonly titlePart?: ChartPart;
  readonly numberFormat?: string | undefined;
  /** Whether its number format is its cells'. */
  readonly linked?: boolean;
  readonly labels?: 'low' | 'high' | 'none' | undefined;
  readonly line?: ChartLineStyle | undefined;
  /** Whether its line's colour is left to the application. */
  readonly uncoloured?: boolean;
  /** What the application draws of it by itself. */
  readonly unsaid?: ChartAutomatic | undefined;
  /** Its tick marks and minor gridlines; `undefined`, none. */
  readonly marks?: ChartAxisMarks | undefined;
  readonly text?: ChartTextStyle | undefined;
  /** How far its labels are turned, counter-clockwise; `undefined`, as they fit. */
  readonly angleDeg?: number | undefined;
  /** Every how manieth category is labelled; `undefined`, as they fit. */
  readonly every?: number | undefined;
  /** Whether categories that are dates are to be drawn as texts. */
  readonly isText?: boolean | undefined;
  /** What an axis of dates counts in. */
  readonly dates?: ChartDateAxis | undefined;
  readonly crossing?: 'autoZero' | 'min' | 'max' | number | undefined;
  readonly between?: 'between' | 'midCat';
}

function axisLineOf({ line, uncoloured, unsaid }: AxisXml): ChartLineStyle | undefined {
  if (unsaid) return lineOver(line, unsaid.axisLine);
  if (!uncoloured || line?.none) return { ...AXIS_RULE, ...line };
  return line?.widthPt === undefined ? {} : { widthPt: line.widthPt };
}

function axisXml(ax: AxisXml): string {
  const upright = ax.at === 'l' || ax.at === 'r';
  const ends = { min: ax.min, max: ax.max };
  // A number axis its ends of which are the wrong way round is none.
  const kept = ends.min !== undefined && ends.max !== undefined && ends.min >= ends.max ? {} : ends;
  const { min, max } = kept as typeof ends;
  const { marks, unsaid } = ax;
  const minorGrid = marks?.minorGridLine;
  const rule = (line: ChartLineStyle, own: ChartLineStyle | undefined, plain: ChartLineStyle) =>
    shapeXml(undefined, unsaid ? lineOver(line, own) : { ...plain, ...line }, false);
  return (
    `<${ax.tag}><c:axId val="${ax.id}"/>` +
    `<c:scaling>${ax.logBase !== undefined ? `<c:logBase val="${ax.logBase}"/>` : ''}<c:orientation val="${ax.reversed ? 'maxMin' : 'minMax'}"/>` +
    (max !== undefined ? `<c:max val="${max}"/>` : '') +
    (min !== undefined ? `<c:min val="${min}"/>` : '') +
    '</c:scaling>' +
    `<c:delete val="${ax.deleted ? 1 : 0}"/><c:axPos val="${ax.at}"/>` +
    (ax.grid && !ax.grid.none
      ? `<c:majorGridlines>${rule(ax.grid, unsaid?.axisLine, GRID_RULE)}</c:majorGridlines>`
      : '') +
    (minorGrid && !minorGrid.none
      ? `<c:minorGridlines>${rule(minorGrid, unsaid?.minorGridLine, MINOR_GRID_RULE)}</c:minorGridlines>`
      : '') +
    titleXml(ax.title, ax.titlePart, titleTurn(upright)) +
    `<c:numFmt formatCode="${esc(ax.numberFormat ?? ax.dates?.numberFormat ?? 'General')}" sourceLinked="${ax.linked ? 1 : 0}"/>` +
    // An axis that says nothing of its ticks has them cross it.
    `<c:majorTickMark val="${marks?.major ?? 'none'}"/>` +
    `<c:minorTickMark val="${marks?.minor ?? 'none'}"/>` +
    `<c:tickLblPos val="${ax.labels ?? 'nextTo'}"/>` +
    // Office rules in black an axis, or a gridline, that says nothing of its line.
    shapeXml(undefined, ax.deleted ? undefined : axisLineOf(ax), false) +
    textXml(ax.text, ax.angleDeg) +
    `<c:crossAx val="${ax.crosses}"/>` +
    (typeof ax.crossing === 'number'
      ? `<c:crossesAt val="${ax.crossing}"/>`
      : `<c:crosses val="${ax.crossing ?? 'autoZero'}"/>`) +
    (ax.tag === 'c:dateAx'
      ? '<c:auto val="1"/><c:lblOffset val="100"/>' +
        (ax.dates?.baseUnit ? `<c:baseTimeUnit val="${ax.dates.baseUnit}"/>` : '') +
        (ax.dates?.majorUnit && ax.dates.majorUnit.count > 0
          ? `<c:majorUnit val="${ax.dates.majorUnit.count}"/>` +
            `<c:majorTimeUnit val="${ax.dates.majorUnit.unit}"/>`
          : '')
      : ax.tag === 'c:catAx'
        ? `<c:auto val="${ax.isText ? 0 : 1}"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/>` +
          (ax.every !== undefined ? `<c:tickLblSkip val="${whole(ax.every, 1, 65_535)}"/>` : '') +
          (marks?.markSkip !== undefined
            ? `<c:tickMarkSkip val="${whole(marks.markSkip, 1, 65_535)}"/>`
            : '') +
          '<c:noMultiLvlLbl val="0"/>'
        : ax.tag === 'c:serAx'
          ? ax.every !== undefined
            ? `<c:tickLblSkip val="${whole(ax.every, 1, 65_535)}"/>`
            : ''
          : `<c:crossBetween val="${ax.between ?? 'between'}"/>` +
            (ax.step !== undefined && ax.step > 0 ? `<c:majorUnit val="${ax.step}"/>` : '') +
            (marks?.minorUnit !== undefined && marks.minorUnit > 0
              ? `<c:minorUnit val="${marks.minorUnit}"/>`
              : '')) +
    `</${ax.tag}>`
  );
}

function axesXml(chart: Copied, secondary: boolean): string {
  const { text, unsaid } = chart;
  const formats = chart.automatic?.formats;
  const isLinked = (code = 'General', cells: string | undefined): boolean => code === cells;
  const scatter = chart.type === 'scatter';
  // A chart of bars that lie has its categories up its side.
  const lying = chart.type === 'bar' && chart.barDir === 'bar';
  const catAt = lying ? 'l' : 'b';
  const valAt = lying ? 'b' : 'l';
  const onEdges = scatter || chart.type === 'surface';
  const between = onEdges ? 'midCat' : (chart.crossBetween ?? 'between');
  const cat = axisXml({
    tag: scatter ? 'c:valAx' : chart.dateAxis ? 'c:dateAx' : 'c:catAx',
    id: PRIMARY.cat,
    crosses: PRIMARY.val,
    at: catAt,
    reversed: chart.catAxisReversed,
    deleted: chart.catAxisDeleted,
    grid: scatter ? (chart.xGridLine ?? {}) : chart.catGridLine,
    title: chart.catAxisTitle,
    titlePart: partOf(chart, 'catAxisTitle'),
    labels: chart.catTickLabelPos,
    line: chart.catAxisLine,
    unsaid,
    marks: chart.catAxisMarks,
    crossing: chart.catAxisCrosses,
    text: textOf(chart, text?.catAxis),
    ...(scatter
      ? {
          linked: isLinked(chart.xNumberFormat, formats?.xAxis),
          min: chart.xAxisMin,
          max: chart.xAxisMax,
          step: chart.xAxisMajorUnit,
          logBase: chart.xAxisLogBase,
          numberFormat: chart.xNumberFormat,
          between,
        }
      : {
          numberFormat: chart.catNumberFormat,
          linked: !chart.catNumberFormat,
          angleDeg: chart.catLabelAngleDeg,
          every: chart.catLabelStep,
          isText: chart.catAxisIsText,
          dates: chart.dateAxis,
          min: chart.dateAxis?.min,
          max: chart.dateAxis?.max,
        }),
  });
  const val = axisXml({
    tag: 'c:valAx',
    id: PRIMARY.val,
    crosses: PRIMARY.cat,
    at: valAt,
    min: chart.valAxisMin,
    max: chart.valAxisMax,
    step: chart.valAxisMajorUnit,
    logBase: chart.valAxisLogBase,
    deleted: chart.valAxisDeleted,
    grid: chart.gridLine ?? {},
    title: chart.valAxisTitle,
    titlePart: partOf(chart, 'valAxisTitle'),
    numberFormat: chart.numberFormat,
    linked: isLinked(chart.numberFormat, formats?.valAxis),
    labels: chart.valTickLabelPos,
    reversed: chart.valAxisReversed,
    line: chart.valAxisLine,
    // An axis of a radar that states a colour rules its spokes.
    uncoloured: chart.type === 'radar' && !chart.radarSpokes,
    unsaid,
    marks: chart.valAxisMarks,
    text: textOf(chart, text?.valAxis),
    crossing: chart.valAxisCrosses,
    between,
  });
  if (chart.type === 'surface' || standsBehind(chart)) {
    const { seriesAxis = {} } = chart;
    return (
      cat +
      val +
      axisXml({
        tag: 'c:serAx',
        id: SERIES_AXIS,
        crosses: PRIMARY.cat,
        at: 'b',
        reversed: seriesAxis.reversed,
        deleted: seriesAxis.deleted,
        grid: seriesAxis.gridLine,
        title: seriesAxis.title,
        titlePart: partOf(chart, 'seriesAxisTitle'),
        labels: seriesAxis.tickLabelPos,
        line: seriesAxis.line,
        unsaid,
        marks: seriesAxis.majorMark ? { major: seriesAxis.majorMark } : undefined,
        text: textOf(chart, text?.seriesAxis),
        every: seriesAxis.labelStep,
      })
    );
  }
  if (!secondary) return cat + val;
  return (
    cat +
    val +
    axisXml({
      tag: 'c:valAx',
      id: SECONDARY.val,
      crosses: SECONDARY.cat,
      at: lying ? 't' : 'r',
      min: chart.secondaryValAxisMin,
      max: chart.secondaryValAxisMax,
      step: chart.secondaryValAxisMajorUnit,
      logBase: chart.secondaryValAxisLogBase,
      reversed: chart.secondaryValAxisReversed,
      deleted: chart.secondaryValAxisDeleted,
      title: chart.secondaryValAxisTitle,
      titlePart: partOf(chart, 'secondaryValAxisTitle'),
      numberFormat: chart.secondaryNumberFormat,
      linked: isLinked(chart.secondaryNumberFormat, formats?.secondaryValAxis),
      line: chart.secondaryValAxisLine,
      unsaid,
      marks: chart.secondaryValAxisMarks,
      text: textOf(chart, text?.secondaryValAxis),
      labels: chart.secondaryValTickLabelPos,
      crossing: chart.secondaryValAxisCrosses ?? 'max',
      between,
    }) +
    axisXml({
      tag: scatter ? 'c:valAx' : chart.dateAxis ? 'c:dateAx' : 'c:catAx',
      id: SECONDARY.cat,
      crosses: SECONDARY.val,
      at: catAt,
      reversed: chart.secondaryCatAxisReversed ?? chart.catAxisReversed,
      deleted: true,
      isText: chart.catAxisIsText,
      dates: chart.dateAxis,
      min: chart.dateAxis?.min,
      max: chart.dateAxis?.max,
      ...(scatter ? { between } : {}),
    })
  );
}

// ── what it all looks like ─────────────────────────────────────────────────

function layoutXml({ plotBox }: Chart): string {
  if (!plotBox) return '<c:layout/>';
  const { x, y, w, h, inner } = plotBox;
  return (
    `<c:layout><c:manualLayout><c:layoutTarget val="${inner ? 'inner' : 'outer'}"/>` +
    '<c:xMode val="edge"/><c:yMode val="edge"/>' +
    `<c:x val="${x}"/><c:y val="${y}"/><c:w val="${w}"/><c:h val="${h}"/>` +
    '</c:manualLayout></c:layout>'
  );
}

/** A 3-D chart's view, floor and walls. */
function viewXml({
  pie3D,
  bar3D,
  layers3D,
  surface: sheet,
  floor,
  sideWall,
  backWall,
}: Chart): string {
  // A map of a surface is its box seen square from above, and Office writes that view.
  const solids = bar3D ?? layers3D;
  const angles = pie3D ?? solids ?? sheet?.view ?? (sheet && { rotX: 90, rotY: 0 });
  if (!angles) return '';
  const view = sheet?.view;
  const deep = solids ?? view;
  const height =
    deep?.heightPercent === undefined
      ? ''
      : `<c:hPercent val="${whole(deep.heightPercent, 5, 500)}"/>`;
  const depth = deep ? `<c:depthPercent val="${whole(deep.depthPercent, 20, 2000)}"/>` : '';
  const angle = solids ? solids.perspective : sheet && (view?.perspective ?? 0);
  const square = solids ? angle === undefined : view?.rightAngles === true;
  const perspective = angle === undefined ? '' : `<c:perspective val="${whole(angle, 0, 240)}"/>`;
  const surface = (tag: string, s: ChartSurface | undefined): string =>
    (solids ?? sheet) && s
      ? `<c:${tag}><c:thickness val="0"/>${shapeXml(s.fillHex, s.line, true, s.fill)}</c:${tag}>`
      : '';
  return (
    `<c:view3D><c:rotX val="${whole(angles.rotX, -90, 90)}"/>${height}` +
    `<c:rotY val="${whole(angles.rotY, 0, 360)}"/>${depth}<c:rAngAx val="${square ? 1 : 0}"/>` +
    `${perspective}</c:view3D>` +
    surface('floor', floor) +
    surface('sideWall', sideWall) +
    surface('backWall', backWall)
  );
}

/** The plot rectangle's fill and rule: none is said, but of a chart that said nothing of them. */
function plotShapeXml(chart: Chart): string {
  const { plotFillHex, plotLine, plotFill, plotShadow } = chart;
  const isUnsaid =
    chart.automatic?.barePlot && !plotFillHex && !plotLine && !plotFill && !plotShadow;
  return isUnsaid ? '' : shapeXml(plotFillHex, plotLine, true, plotFill, plotShadow);
}

/** The chart's own frame: what it does not have is said, or Office draws its own. */
function frameXml(chart: Copied): string {
  const line: ChartLineStyle = chart.frameLineHex
    ? {
        colorHex: chart.frameLineHex,
        ...(chart.frameLineWidthPt !== undefined ? { widthPt: chart.frameLineWidthPt } : {}),
        ...(chart.frameLineDash ? { dash: chart.frameLineDash } : {}),
      }
    : { none: true };
  const own = chart.unsaid?.frame;
  const isUnsaid =
    own?.line !== undefined &&
    chart.frameFillHex === own.fillHex &&
    isSameLine(line, own.line) &&
    !chart.frameFill &&
    !chart.frameShadow;
  return isUnsaid
    ? ''
    : shapeXml(chart.frameFillHex, line, true, chart.frameFill, chart.frameShadow);
}

/**
 * A `c:spPr`, or nothing where it would say nothing.
 *
 * @param fillHex The fill's colour.
 * @param line    The line.
 * @param filled  Whether the absence of a fill is one of none: a surface's is,
 *                a series' or an axis' leaves it to the application.
 * @param more    What the fill is where that is more than the colour.
 * @param shadow  The shadow the part casts; `none` for a point that casts none where its series does.
 */
function shapeXml(
  fillHex: string | undefined,
  line: ChartLineStyle | undefined,
  filled = true,
  more?: ShapeFill,
  shadow?: ShapeShadow | 'none',
): string {
  const fill = fillXml(more) || solidXml(fillHex) || (filled ? '<a:noFill/>' : '');
  const effects = shadow === 'none' ? '<a:effectLst/>' : shadowXml(shadow);
  const inner = fill + lineXml(line) + effects;
  return inner === '' ? '' : `<c:spPr>${inner}</c:spPr>`;
}

/** A fill that one opaque colour does not say; a picture has only the colour that stands in for it. */
function fillXml(fill: ShapeFill | undefined): string {
  if (fill?.kind === 'none') return '<a:noFill/>';
  if (fill?.gradient) return gradFillXml(fill.gradient, fill.alpha);
  return fill?.kind === 'solid' && fill.colorHex
    ? `<a:solidFill>${srgbXml(fill.colorHex, fill.alpha)}</a:solidFill>`
    : '';
}

const solidXml = (hex: string | undefined): string =>
  hex && /^[0-9a-f]{6}$/i.test(hex) ? `<a:solidFill><a:srgbClr val="${hex}"/></a:solidFill>` : '';

function lineXml(line: ChartLineStyle | undefined): string {
  if (!line) return '';
  if (line.none) return '<a:ln><a:noFill/></a:ln>';
  const width =
    line.widthPt === undefined ? '' : ` w="${whole(line.widthPt * EMU_PER_PT, 0, MOST_LINE_EMU)}"`;
  const inner = solidXml(line.colorHex) + (line.dash ? `<a:prstDash val="${line.dash}"/>` : '');
  return width === '' && inner === '' ? '' : `<a:ln${width}>${inner}</a:ln>`;
}

function markerXml(marker: ChartMarker | undefined): string {
  if (!marker) return '';
  return (
    `<c:marker><c:symbol val="${marker.symbol}"/>` +
    (marker.sizePt !== undefined ? `<c:size val="${whole(marker.sizePt, 2, 72)}"/>` : '') +
    shapeXml(
      marker.noFill ? undefined : marker.fillHex,
      marker.line,
      marker.noFill === true,
      marker.fill,
      marker.shadow,
    ) +
    '</c:marker>'
  );
}

/** A run's or a default run's properties, under the name each goes by. */
function runXml(tag: 'a:defRPr' | 'a:rPr', style?: ChartTextStyle): string {
  const s = style ?? {};
  const face = (el: string, family: string | undefined): string =>
    family ? `<a:${el} typeface="${esc(family)}"/>` : '';
  const lang = s.eastAsianLang ? ` altLang="${esc(s.eastAsianLang)}"` : '';
  return (
    `<${tag}${tag === 'a:rPr' ? ' lang="en-US"' : ''}${lang}` +
    (s.sizePt !== undefined ? ` sz="${whole(s.sizePt * 100, 100, 400_000)}"` : '') +
    (s.bold !== undefined ? ` b="${s.bold ? 1 : 0}"` : '') +
    (s.italic !== undefined ? ` i="${s.italic ? 1 : 0}"` : '') +
    `>${solidXml(s.colorHex)}${face('latin', s.family)}${face('ea', s.eastAsia)}</${tag}>`
  );
}

/** Text turned `angleDeg` counter-clockwise. */
const bodyXml = (angleDeg: number): string =>
  `<a:bodyPr rot="${whole(-angleDeg * 60_000, -5_400_000, 5_400_000)}" vert="horz"/>`;

/** §21.2.2.216 `c:txPr` — how an element's text is set, where the chart says. */
const textXml = (style: ChartTextStyle | undefined, angleDeg?: number): string =>
  style || angleDeg !== undefined
    ? '<c:txPr>' +
      (angleDeg === undefined ? '<a:bodyPr/>' : bodyXml(angleDeg)) +
      `<a:lstStyle/><a:p><a:pPr>${style ? runXml('a:defRPr', style) : '<a:defRPr/>'}</a:pPr>` +
      '<a:endParaRPr lang="en-US"/></a:p></c:txPr>'
    : '';

const richXml = (text: string, style: ChartTextStyle | undefined, body = '<a:bodyPr/>'): string =>
  `<c:tx><c:rich>${body}<a:lstStyle/>` +
  text
    .split('\n')
    .map(
      (line) =>
        `<a:p><a:pPr>${runXml('a:defRPr', style)}</a:pPr>` +
        `<a:r>${runXml('a:rPr')}<a:t>${esc(line)}</a:t></a:r></a:p>`,
    )
    .join('') +
  '</c:rich></c:tx>';

/** What a title is set in, where it stands and what it stands on. */
interface ChartPart {
  readonly text?: ChartTextStyle | undefined;
  readonly place?: ChartTitlePlacement | undefined;
  readonly box?: ChartBox | undefined;
  /** Whether it lies over the plot. */
  readonly isOver?: boolean | undefined;
}

function partOf(chart: Copied, part: keyof ChartPlacements): ChartPart {
  const { text, placements, boxes, overlaid } = chart;
  return {
    text: part === 'legend' ? text?.legend : titleTextOf(chart, part),
    place: placements?.[part],
    box: boxes?.[part],
    isOver: overlaid?.[part],
  };
}

function titleXml(
  title: string | undefined,
  { text, place, box, isOver }: ChartPart = {},
  turnDeg = 0,
  isMadeUp = false,
): string {
  if (!title) return '';
  const angle = place?.rotationDeg ?? turnDeg;
  // A title that lies level against its axis says so: silent, it is turned.
  const stated = angle !== 0 || place?.rotationDeg !== undefined;
  const body = stated ? bodyXml(angle) : '<a:bodyPr/>';
  // One that is made up has no words of its own, and says of its text what it may.
  return (
    `<c:title>${isMadeUp ? '' : richXml(title, text, body)}${placementXml(place)}` +
    `${overlayXml(isOver)}${boxXml(box)}` +
    `${isMadeUp ? textXml(text, stated ? angle : undefined) : ''}</c:title>`
  );
}

const overlayXml = (isOver = false): string => `<c:overlay val="${isOver ? 1 : 0}"/>`;

/** The box a title or a legend stands in. */
const boxXml = (box: ChartBox | undefined): string =>
  box ? shapeXml(box.fillHex, box.line, true, box.fill, box.shadow) : '';

/** §21.2.2.94 — an entry of a legend that is not as the others. */
const legendEntryXml = (chart: Copied, { idx, deleted, text }: ChartLegendEntry): string =>
  `<c:legendEntry><c:idx val="${idx}"/>` +
  `${deleted ? '<c:delete val="1"/>' : textXml(textOf(chart, text) ?? {})}</c:legendEntry>`;

/** A number as the schema's integer types take it: whole, and between their ends. */
const whole = (n: number, least: number, most: number): number =>
  Math.min(most, Math.max(least, Math.round(Number.isFinite(n) ? n : 0)));

/** Text as XML holds it: its markup escaped, and what XML 1.0 has no place for left out. */
function esc(s: string): string {
  return (
    s
      // eslint-disable-next-line no-control-regex
      .replace(/[\0-\x08\x0b\x0c\x0e-\x1f\ufffe\uffff]/g, '')
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
  );
}
