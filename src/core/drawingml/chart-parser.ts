// ECMA-376 Part 1 §21.2 — DrawingML charts (chart1.xml).
//
// Reads the chart's CACHED data (c:numCache / c:strCache), not the embedded
// spreadsheet — the cache holds the last-computed categories and values, which
// is exactly what Word renders. Every kind of the schema is read; a plot area
// that names none parses as 'unknown', and its frame is as empty as in Office.

import { XMLParser } from 'fast-xml-parser';

import type {
  Chart,
  ChartAutomatic,
  ChartAxisLook,
  ChartAxisMarks,
  ChartBand,
  ChartBarShape,
  ChartBox,
  ChartBubbles,
  ChartDataLabels,
  ChartDataPoint,
  ChartDataTable,
  ChartErrorBars,
  ChartGroup,
  ChartLabelField,
  ChartLabelPosition,
  ChartLegendEntry,
  ChartLineGroup,
  ChartLineStyle,
  ChartMarker,
  ChartMarkerSymbol,
  ChartOfPie,
  ChartPlacements,
  ChartPointLabel,
  ChartSeries,
  ChartSeriesAxis,
  ChartSurface,
  ChartSurfaceSheet,
  ChartTextStyle,
  ChartTickMark,
  ChartTimeUnit,
  ChartTitlePlacement,
  ChartTrendLabel,
  ChartTrendline,
  ChartType,
  ChartUndrawn,
  ChartView3D,
  ShapeDash,
  ShapeFill,
} from '@/core/document-model';
import type { OpcPackage } from '@/core/opc';
import type { ColorMod, ColorResolver } from '@/core/drawingml/colors';
import type { ChartCellSource } from '@/core/drawingml/chart-caches';
import type { ChartImageResolver } from '@/core/drawingml/chart-fill';
import type { ChartTextDefaults, ChartTextNodes } from '@/core/drawingml/chart-text';
import type { PoNode } from '@/core/po-helpers';
import {
  AUTO_SYMBOLS,
  SERIES_LINE_PT,
  autoMarkerPt,
  formatterOf,
} from '@/core/drawingml/chart-geometry';
import { withCellCaches } from '@/core/drawingml/chart-caches';
import { isSerial, printsDate } from '@/core/drawingml/chart-date-axis';
import {
  chartShadowOf,
  losesEffects,
  seriesShadows,
  withShadow,
} from '@/core/drawingml/chart-effects';
import { chartFillOf, withFill } from '@/core/drawingml/chart-fill';
import { placementOf, titlePlacementOf } from '@/core/drawingml/chart-placement';
import {
  OFFICE_CHART_TITLE_PT,
  chartBaseText,
  chartTextStyles,
  legendEntryStyle,
  seriesLabelStyles,
  titlesByLibreOffice,
  trendLabelStyle,
} from '@/core/drawingml/chart-text';
import { applyColorMods, resolveColorNode } from '@/core/drawingml/colors';
import { blendHex, meanOfStops, patternCoverage } from '@/core/drawingml/flat-fill';
import {
  poAttr,
  poChildren,
  poFindByPath,
  poFindDescendant,
  poIntAttr,
  poIs,
  poPercentAttr,
  poTag,
  poText,
  poToggle,
  poVal,
} from '@/core/po-helpers';

const decoder = new TextDecoder('utf-8');

const parser = new XMLParser({
  // §4.1 of XML 1.0: a numeric character reference is not an entity — `&#10;`
  // IS a line feed and every parser must decode it. fast-xml-parser gates that
  // on `htmlEntities`, which defaults to false, so `&#10;` reached the page as
  // five literal characters (formats.xlsx writes "Hello,&#10;Calc!"). Named
  // HTML entities come along with the switch; in XML they are undefined anyway,
  // and reading `&nbsp;` as a space beats drawing it. Nested DOCTYPE entities
  // stay unexpanded either way — the parser never registers them (54764-2.xlsx).
  htmlEntities: true,
  ignoreAttributes: false,
  attributeNamePrefix: '@_',
  preserveOrder: true,
  parseAttributeValue: false,
  parseTagValue: false,
  trimValues: false,
});

// Plot-area chart-group elements → our coarse ChartType.
const TYPE_OF_TAG: Readonly<Record<string, ChartType>> = {
  'c:barChart': 'bar',
  'c:bar3DChart': 'bar',
  'c:lineChart': 'line',
  'c:line3DChart': 'line',
  'c:stockChart': 'line',
  'c:pieChart': 'pie',
  'c:pie3DChart': 'pie',
  'c:doughnutChart': 'pie',
  'c:ofPieChart': 'pie',
  'c:areaChart': 'area',
  'c:area3DChart': 'area',
  'c:scatterChart': 'scatter',
  'c:bubbleChart': 'scatter',
  'c:radarChart': 'radar',
  'c:surfaceChart': 'surface',
  'c:surface3DChart': 'surface',
};

/**
 * The most points a chart keeps, all its series together: as many as a sheet
 * has rows, the longest range a series can name. A chart part states its own
 * point counts — a cache's `c:ptCount`, each point's `idx`, the range of a
 * `c:f` — and taken at their word, a count of two billion in a part a few
 * hundred bytes long asked for a dense array that ran the process out of
 * memory, and one past 2³² − 1 threw.
 */
export const MOST_CHART_POINTS = 1_048_576;

/**
 * How many points each of a chart's `seriesCount` series keeps: an even share
 * of {@link MOST_CHART_POINTS}, so that the bound holds for the chart and not
 * series by series — two thousand series, each declaring a sheet's worth of
 * points, are two billion. A series' points past its share are not read.
 *
 * @param seriesCount How many series the chart has.
 * @returns The points each keeps, at least one.
 */
export function pointsPerSeries(seriesCount: number): number {
  return Math.max(1, Math.floor(MOST_CHART_POINTS / Math.max(1, seriesCount)));
}

/**
 * `c:clrMapOvr` — what a chart's text and background colours stand for, where it
 * says so itself: on a slide whose own map has light text on dark, one that maps
 * `tx1` to `dk1` stays as it was made. Its accents are the theme's whatever it says.
 */
function inItsOwnMap(tree: ReadonlyArray<PoNode>, colors: ColorResolver): ColorResolver {
  const map = poFindByPath(tree, ['c:chartSpace', 'c:clrMapOvr']);
  if (!map) return colors;
  const slots = new Map([...PLAIN_COLOR_MAP.keys()].map((name) => [name, poAttr(map, name)]));
  return (raw) => {
    const slot = 'scheme' in raw ? slots.get(raw.scheme) : undefined;
    return colors(slot === undefined ? raw : { ...raw, scheme: slot });
  };
}

/** What a chart's text and background stand for as a rule: dark on light. */
const PLAIN_COLOR_MAP: ReadonlyMap<string, string> = new Map([
  ['bg1', 'lt1'],
  ['tx1', 'dk1'],
  ['bg2', 'lt2'],
  ['tx2', 'dk2'],
]);

/** Whether a chart maps its text and background to other colours than that rule does. */
function hasItsOwnMap(tree: ReadonlyArray<PoNode>): boolean {
  const map = poFindByPath(tree, ['c:chartSpace', 'c:clrMapOvr']);
  return (
    map !== undefined && [...PLAIN_COLOR_MAP].some(([name, slot]) => poAttr(map, name) !== slot)
  );
}

/**
 * Parse a DrawingML chart part (chart1.xml) into a {@link Chart}, reading the
 * CACHED data (`c:numCache` / `c:strCache`) rather than the embedded spreadsheet
 * — the cache holds the last-computed categories and values, exactly what Word
 * renders. Every kind of chart of the schema is read; a plot area without one
 * parses with `type: 'unknown'`, whose frame stays empty as in Office. What is
 * read and not drawn {@link Chart.undrawn} names. Categories are shared and taken
 * from the first series carrying them.
 *
 * @param chartXml     The raw chart1.xml part bytes.
 * @param hostColors   Maps a DrawingML colour reference to a 6-hex string, as the
 *                     file around the chart does.
 * @param imageOf      Maps a blip's relationship id to its image resource.
 * @param textDefaults The host's defaults for chart text; given, the chart's
 *                     text is resolved role by role ({@link Chart.text}).
 * @param host         What the file around the chart says of the rules the
 *                     chart leaves automatic.
 * @returns The parsed chart, or `null` when there is no `c:chart` / `c:plotArea`.
 */
export function parseChart(
  chartXml: Uint8Array,
  hostColors: ColorResolver,
  imageOf?: ChartImageResolver,
  textDefaults?: ChartTextDefaults,
  host: ChartHost = {},
): Chart | null {
  const part = parser.parse(decoder.decode(chartXml)) as Array<PoNode>;
  const tree = host.cells ? withCellCaches(part, host.cells, pointsPerSeries) : part;
  const chart = poFindByPath(tree, ['c:chartSpace', 'c:chart']);
  if (!chart) return null;
  const plotArea = poChildren(chart).find((c) => poIs(c, 'c:plotArea'));
  if (!plotArea) return null;
  const resolveColor = inItsOwnMap(tree, hostColors);
  // A blip is named through the CHART part's own relationships, so the resolver
  // is the caller's; a picture it does not find is one the chart goes without.
  const lost = new Set<ChartUndrawn>();
  const resolveImage: ChartImageResolver = (relId) => {
    const resource = imageOf?.(relId);
    if (resource === undefined) lost.add('pictureFill');
    return resource;
  };

  // §21.2.2.145 — a plot area holds a SEQUENCE of chart groups, not one. A combo
  // writes `c:barChart` and `c:lineChart` beside each other, and taking the first
  // dropped every series of the rest: 57362.xlsx printed its bars and lost its
  // line. The first group still gives the chart its type (and its bar direction,
  // grouping and gap); the others' series carry their own.
  const kinds = poChildren(plotArea).filter((c) => (poTag(c) ?? '') in TYPE_OF_TAG);
  // A surface shares its plot with no other kind of chart: beside one, it is left out.
  const others = kinds.filter((g) => TYPE_OF_TAG[poTag(g)!] !== 'surface');
  const groups = others.length > 0 ? others : kinds;
  const group = groups[0];
  const type: ChartType = group ? (TYPE_OF_TAG[poTag(group)!] ?? 'unknown') : 'unknown';

  // §21.2.2.9 — each group names the two axes it plots against. The first
  // group's value axis is the primary one; a group naming another is on the
  // secondary axis, drawn opposite (57362.xlsx's line, at `axPos="r"`).
  const groupAxIds = (g: PoNode): Array<string> =>
    poChildren(g)
      .filter((c) => poIs(c, 'c:axId'))
      .map((c) => poAttr(c, 'val') ?? '');
  const primaryAxIds = new Set(group ? groupAxIds(group) : []);
  // Each series' share of the chart's points, known before any is read.
  const most = pointsPerSeries(
    groups.reduce((n, g) => n + poChildren(g).filter((c) => poIs(c, 'c:ser')).length, 0),
  );
  const autoLinePt = host.themeLineWidths?.[0];
  const by2007 = host.office2007 === true;
  // Office 2010's style came with grey rules, which are Office 2007's as well.
  const greyRules = by2007 || styleNodes(tree).some((c) => poIs(c, 'c14:style'));
  const autoRules =
    autoLinePt !== undefined ? automaticRules(host, autoLinePt, greyRules) : undefined;
  const style = chartStyle(tree);
  const autoSeriesLinePt =
    autoLinePt !== undefined ? autoLinePt * seriesLineFactor(style) : undefined;
  const seriesColorCycle = styleCycle(style, resolveColor);
  const autoOutline = styleOutline(style, autoLinePt, resolveColor);
  const serNodes: Array<PoNode> = [];
  const serGroups: Array<PoNode> = [];
  const series: Array<ChartSeries> = [];
  const lineGroups: Array<ChartLineGroup> = [];
  const variedUnsaid: Array<number> = [];
  let secondaryCatAxId: string | undefined;
  let secondaryValAxId: string | undefined;
  // §21.2.2.106 — on a LINE group `c:marker` is a switch, not a symbol: it says
  // whether the group's series stamp their points at all. Each line group of a
  // combo has its own, whichever group comes first. A stock chart has no such
  // switch: each of its series says what it is marked with.
  const marksPoints = (g: PoNode): boolean =>
    poIs(g, 'c:stockChart') ||
    (poIs(g, 'c:radarChart') && radarStyleOf(g) === 'marker') ||
    (poIs(g, 'c:lineChart') && poVal(poChildren(g).find((c) => poIs(c, 'c:marker'))) === '1');
  const lineMarkers = groups.some(marksPoints);
  for (const g of groups) {
    const groupType: ChartType = TYPE_OF_TAG[poTag(g)!] ?? 'unknown';
    const unmarked = lineMarkers && groupType === 'line' && !marksPoints(g);
    const own = groupAxIds(g).filter((id) => !primaryAxIds.has(id));
    const secondary = own.length > 0;
    const lines = lineGroupOf(g, secondary, resolveColor, autoLinePt, resolveImage);
    if (lines) lineGroups.push(lines);
    const sers = poChildren(g).filter((c) => poIs(c, 'c:ser'));
    const varies = varyColorsOf(g, sers.length, by2007);
    const isVariedUnsaid = !by2007 && variesPoints(g) && !saysVaried(g);
    // §21.2.2.86 — unsaid, a bar below zero is turned round, but in a chart of Office 2007.
    const invertsUnsaid = !by2007 && (groupType === 'bar' || poIs(g, 'c:bubbleChart'));
    // The ribbons of a 3-D line chart are painted as areas are.
    const isFilled =
      !['line', 'scatter', 'radar'].includes(groupType) ||
      poIs(g, 'c:bubbleChart') ||
      poIs(g, 'c:line3DChart');
    const isBent = ['c:lineChart', 'c:scatterChart', 'c:stockChart'].includes(poTag(g) ?? '');
    for (const s of sers) {
      serNodes.push(s);
      serGroups.push(g);
      if (isVariedUnsaid) variedUnsaid.push(series.length);
      const turn = turnIn(s) ?? series.length;
      series.push({
        ...(isFilled && autoOutline ? { line: autoOutline } : {}),
        ...parseSeries(s, resolveColor, most, turn, {
          autoSeriesLinePt,
          invertsUnsaid,
          isDrawnInLines: !isFilled && !(groupType === 'radar' && radarStyleOf(g) === 'filled'),
          resolveImage,
          by2007,
        }),
        ...errorBarsOf(s, most, groupType === 'scatter', resolveColor),
        ...(isDeep(g) ? {} : seriesShadows(s, resolveColor)),
        ...(turn !== series.length ? { turn } : {}),
        ...(isBent && isSmoothed(s, by2007) ? { smooth: true } : {}),
        ...(groupType === type ? {} : { type: groupType }),
        ...(secondary ? { secondaryAxis: true as const } : {}),
        ...(unmarked ? { marker: { symbol: 'none' as const } } : {}),
        ...(varies !== undefined && !variesALine(g) ? { varyColors: varies } : {}),
      });
    }
    if (secondary && series.length > 0) {
      // Of the pair, the one a `c:valAx` claims is the value axis.
      secondaryValAxId ??= own.find((id) =>
        poChildren(plotArea).some(
          (c) =>
            poIs(c, 'c:valAx') &&
            poChildren(c).some((k) => poIs(k, 'c:axId') && poAttr(k, 'val') === id),
        ),
      );
      secondaryCatAxId ??= own.find((id) => id !== secondaryValAxId);
    }
  }
  // §21.2.2.42 — where the chart breaks or spans its lines at the points the
  // caches leave out, each series keeps which those are, and which are #N/A.
  const dispBlanksAs = blanksAsOf(chart, by2007);
  const plotsHiddenCells = ['0', 'false'].includes(
    poVal(poChildren(chart).find((c) => poIs(c, 'c:plotVisOnly'))) ?? '1',
  );
  // A table of the values has nothing in a blank one's place, however it plots.
  const keepsBlanks =
    dispBlanksAs !== undefined || poChildren(plotArea).some((c) => poIs(c, 'c:dTable'));
  const naAsBlank = poToggle(poFindDescendant(chart, 'c16r3:dispNaAsBlank')) === true;
  for (const [i, s] of series.entries()) {
    const { blanks, notAvailable } = missingPoints(serNodes[i]!, s.values.length);
    const blank = naAsBlank ? [...blanks, ...notAvailable].sort((a, b) => a - b) : blanks;
    series[i] = {
      ...s,
      ...(keepsBlanks && blank.length > 0 ? { blanks: blank } : {}),
      ...(!naAsBlank && notAvailable.length > 0 ? { notAvailable } : {}),
    };
  }
  const isAxis = (c: PoNode, id: string): boolean =>
    poChildren(c).some((k) => poIs(k, 'c:axId') && poAttr(k, 'val') === id);
  const secondaryValAx = secondaryValAxId
    ? poChildren(plotArea).find((c) => poIs(c, 'c:valAx') && isAxis(c, secondaryValAxId))
    : undefined;
  const secondaryCatAx = secondaryCatAxId
    ? poChildren(plotArea).find(
        (c) => CATEGORY_AXES.has(poTag(c) ?? '') && isAxis(c, secondaryCatAxId),
      )
    : undefined;
  // §21.2.2.40 `c:delete` — an axis the author hid is not drawn, and neither is one
  // that does not say, but in a file of Office 2007.
  const isGone = (ax: PoNode | undefined): boolean => isAxisDeleted(ax, by2007);
  const secondaryDeleted = isGone(secondaryValAx);
  const secondaryTitleNode =
    secondaryValAx && !secondaryDeleted
      ? poChildren(secondaryValAx).find((c) => poIs(c, 'c:title'))
      : undefined;
  const secondaryValAxisTitle = secondaryTitleNode
    ? collectAT(secondaryTitleNode) || 'Axis Title'
    : undefined;

  // Categories are shared; take them from the first series that carries them.
  let categories: Array<string> = [];
  let categoriesRef: string | undefined;
  let categoryGroups: Chart['categoryGroups'];
  for (const s of serNodes) {
    const cat = poChildren(s).find((c) => poIs(c, 'c:cat'));
    if (cat) {
      const levels = multiLevelCategories(cat, most);
      categories = levels ? levels.categories : categoryLabels(cat, most, plotArea, tree);
      categoryGroups = levels?.groups;
      categoriesRef ??= refFormula(cat);
      break;
    }
  }

  // §21.2.2.161 — a scatter joins its points, marks them, or both.
  const scatterStyleRaw = group
    ? poVal(poChildren(group).find((c) => poIs(c, 'c:scatterStyle')))
    : undefined;
  const scatterStyle = SCATTER_STYLES.has(scatterStyleRaw ?? '')
    ? (scatterStyleRaw as Chart['scatterStyle'])
    : undefined;
  const bubbles = group && poIs(group, 'c:bubbleChart') ? bubblesOf(group) : undefined;
  const ofPie = group && poIs(group, 'c:ofPieChart') ? ofPieOf(group, resolveColor) : undefined;
  const barDir = group ? poVal(poChildren(group).find((c) => poIs(c, 'c:barDir'))) : undefined;
  const doughnut = group ? poIs(group, 'c:doughnutChart') : false;
  const radarStyle = type === 'radar' ? radarStyleOf(group!) : undefined;
  // §21.2.2.140/§21.2.2.228 — a 3-D pie is a tilted disc, by its view's
  // elevation and turn; Excel writes `rotX="30"` for the one it inserts.
  const view3D = poChildren(chart).find((c) => poIs(c, 'c:view3D'));
  const viewAngle = (tag: string, fallback: number): number => {
    const v = Number(poVal(view3D ? poChildren(view3D).find((c) => poIs(c, tag)) : undefined));
    return Number.isFinite(v) ? v : fallback;
  };
  // §21.2.3.9 ST_DepthPercent — whole percents, `"150%"` as well as `150`.
  const viewPercent = (tag: string, fallback: number): number =>
    poPercentAttr(view3D ? poChildren(view3D).find((c) => poIs(c, tag)) : undefined, 'val', 1) ??
    fallback;
  // An absent `c:rotX` is the schema's 0 — the disc seen edge on, as Excel's
  // own PDF draws a 3-D pie whose view says only its perspective. Office 2007
  // leaves out the angles it sets by itself: 15 up and, but for a pie, 20 round,
  // which every Excel takes where the chart has no view at all (our probe ch13).
  const [plainRotX, plainRotY] = by2007 || !view3D ? [15, 20] : [0, 0];
  const saysAngle = (tag: string): boolean => Number.isFinite(viewAngle(tag, NaN));
  const isDeepPlot =
    group !== undefined &&
    ['c:pie3DChart', 'c:surface3DChart', ...DEEP_GROUPS].some((tag) => poIs(group, tag));
  const unsaidView: NonNullable<ChartAutomatic['viewByLibreOffice']> =
    isDeepPlot && view3D && !by2007
      ? {
          ...(saysAngle('c:rotX') ? {} : { rotX: 15 }),
          ...(saysAngle('c:rotY') || type === 'pie' ? {} : { rotY: 20 }),
        }
      : {};
  const pie3D =
    group && poIs(group, 'c:pie3DChart')
      ? { rotX: viewAngle('c:rotX', plainRotX), rotY: viewAngle('c:rotY', 0) }
      : undefined;
  // §21.2.2.15 — 3-D bars are boxes, seen by the same view; the bars' depth is
  // the view's (§21.2.2.41, a percentage of a bar's width, 100 unsaid) and the
  // room before and behind them the group's (§21.2.2.74, 150 unsaid).
  const gapDepthRaw =
    poPercentAttr(group && poChildren(group).find((c) => poIs(c, 'c:gapDepth')), 'val', 1) ?? NaN;
  const groupShape = group ? barShapeOf(group) : undefined;
  const view = {
    rotX: Math.min(90, Math.max(-90, viewAngle('c:rotX', plainRotX))),
    rotY: ((viewAngle('c:rotY', plainRotY) % 360) + 360) % 360,
    ...heightOf(viewPercent('c:hPercent', NaN)),
    depthPercent: Math.min(2000, Math.max(20, viewPercent('c:depthPercent', 100))),
  };
  const perspective = Math.min(240, Math.max(0, viewPercent('c:perspective', 30)));
  // §21.2.2.228 `c:rAngAx`, unsaid, is a yes in a view of a chart of today.
  const isSquare =
    poToggle(view3D && poChildren(view3D).find((c) => poIs(c, 'c:rAngAx'))) ??
    (!by2007 && view3D !== undefined);
  const deepView =
    group && DEEP_GROUPS.has(poTag(group) ?? '')
      ? {
          ...view,
          gapDepth: Number.isFinite(gapDepthRaw) ? Math.min(500, Math.max(0, gapDepthRaw)) : 150,
          ...(isSquare ? {} : { perspective }),
        }
      : undefined;
  const bar3D =
    deepView && type === 'bar'
      ? { ...deepView, ...(groupShape && groupShape !== 'box' ? { shape: groupShape } : {}) }
      : undefined;
  const layers3D = type === 'bar' ? undefined : deepView;
  const surface =
    group && type === 'surface'
      ? surfaceSheetOf(
          group,
          { ...view, ...(isSquare ? { rightAngles: true as const } : {}), perspective },
          resolveColor,
        )
      : undefined;
  const serAxNode =
    (deepView ?? surface) ? poChildren(plotArea).find((c) => poIs(c, 'c:serAx')) : undefined;
  const seriesAxis = seriesAxisOf(
    serAxNode,
    resolveColor,
    autoRules?.axis,
    by2007,
    !isGone(serAxNode),
  );
  // §21.2.2.69/§21.2.2.11/§21.2.2.191 — its floor and walls, as they are filled
  // and ruled; tdf128207.docx and LIBRE_OFFICE-100610-0.pptx clear them all.
  const walled = deepView ?? surface;
  const floor = walled
    ? surfaceOf(
        poChildren(chart).find((c) => poIs(c, 'c:floor')),
        resolveColor,
        resolveImage,
      )
    : undefined;
  const backWall = walled
    ? surfaceOf(
        poChildren(chart).find((c) => poIs(c, 'c:backWall')),
        resolveColor,
        resolveImage,
      )
    : undefined;
  const sideWall = walled
    ? surfaceOf(
        poChildren(chart).find((c) => poIs(c, 'c:sideWall')),
        resolveColor,
        resolveImage,
      )
    : undefined;
  const plotBox = plotBoxOf(plotArea);
  const firstSliceRaw =
    group && (poIs(group, 'c:pieChart') || poIs(group, 'c:doughnutChart'))
      ? Number(poVal(poChildren(group).find((c) => poIs(c, 'c:firstSliceAng'))))
      : Number.NaN;
  const firstSliceAngle = Number.isFinite(firstSliceRaw) ? firstSliceRaw : undefined;
  const showValues = group ? chartShowsValues(group, by2007) : false;
  const firstSerNode = group ? poChildren(group).find((c) => poIs(c, 'c:ser')) : undefined;
  const dataLabels = dataLabelsOf(group, firstSerNode, resolveColor, by2007);
  // Where its series do not all show the same, each says what it shows.
  const seriesLabels = serNodes.map((ser, i) =>
    dataLabelsOf(serGroups[i], ser, resolveColor, by2007),
  );
  for (const [i, ser] of serNodes.entries()) {
    const points = pointDataLabels(ser, seriesLabels[i], resolveColor, by2007);
    if (points.length > 0) series[i] = { ...series[i]!, pointDataLabels: points };
  }
  const shown = seriesLabels.map((labels) => JSON.stringify({ ...NO_LABELS, ...labels }));
  if (shown.some((labels) => labels !== shown[0])) {
    for (const [i, labels] of seriesLabels.entries()) {
      series[i] = { ...series[i]!, dataLabels: { ...NO_LABELS, ...labels } };
    }
  }
  const catAxNode = poChildren(plotArea).find((c) => poIs(c, 'c:catAx'));
  const valAxNode = poChildren(plotArea).find((c) => poIs(c, 'c:valAx'));
  // §21.2.2.10 `c:axPos` — an axis line and its gridlines are geometry, so bind
  // them by WHERE the axis sits and not by which element declared it. A scatter
  // has two `c:valAx` and no `c:catAx` at all: chartTitle_noTitle.xlsx asks for
  // a 0.75pt #BFBFBF rule along the bottom and got the 1pt #595959 we fall back
  // to, and its left axis took the BOTTOM axis's styling.
  const axisAt = (...where: ReadonlyArray<string>): PoNode | undefined =>
    poChildren(plotArea).find(
      (c) =>
        (poIs(c, 'c:catAx') || poIs(c, 'c:valAx') || poIs(c, 'c:dateAx')) &&
        c !== secondaryValAx &&
        where.includes(poVal(poChildren(c).find((k) => poIs(k, 'c:axPos'))) ?? ''),
    );
  const bottomAxNode = axisAt('b', 't') ?? catAxNode;
  const leftAxNode = axisAt('l', 'r') ?? valAxNode;
  // §21.2.2.226 — a scatter has two value axes and no category axis, and which
  // is which is where each SITS: its upright one is the values', its lying one
  // the x's. Taken as "the first c:valAx", Excel's own order put the x axis's
  // ends, step and format on the y axis (DataTableCities.xlsx runs its longitude
  // −180…180 by 60 in `0"°"`), and its title on the wrong side.
  const isScatter = type === 'scatter';
  // The axis each role is: a scatter's by where it sits, any other chart's by
  // what it is — a horizontal bar chart's value axis lies along its foot.
  const valRoleAx = isScatter
    ? leftAxNode
    : poChildren(plotArea).find((c) => poIs(c, 'c:valAx') && c !== secondaryValAx);
  const catRoleAx = isScatter
    ? bottomAxNode
    : (catAxNode ?? poChildren(plotArea).find((c) => poIs(c, 'c:dateAx')));
  // §21.2.2.40 `c:delete` — an axis its author deleted draws neither its rule
  // nor its labels, and keeps no room for them: LIBRE_OFFICE-100610-0.pptx
  // deletes both axes of its five bar charts, and we labelled them all.
  const catAxisDeleted = isGone(catRoleAx);
  const valAxisDeleted = isGone(valRoleAx);
  // A rule that states no colour or no width takes the automatic one's.
  const ruled = (line: ChartLineStyle | undefined): ChartLineStyle | undefined =>
    line?.none || !autoRules ? line : { ...autoRules.axis, ...line };
  const ruleOf = (ax: PoNode | undefined): ChartLineStyle | undefined => {
    if (!ax) return undefined;
    return isGone(ax) ? { none: true } : ruled(lineStyleOf(ax, resolveColor));
  };
  const catAxisLine = ruleOf(catRoleAx);
  const valAxisLine = ruleOf(valRoleAx);
  const secondaryValAxisLine = ruleOf(secondaryValAx);
  const marksOf = (ax: PoNode | undefined, isShown = !isGone(ax)): ChartAxisMarks | undefined =>
    axisMarksOf(ax, resolveColor, autoRules?.minorGrid, by2007, isShown);
  // …which LibreOffice draws where it does not say.
  const unsaidOf = (ax: PoNode | undefined): ChartAxisLook | undefined =>
    ax && isGone(ax) && !isDeleted(ax)
      ? { line: ruled(lineStyleOf(ax, resolveColor)) ?? {}, marks: marksOf(ax, true) ?? {} }
      : undefined;
  const unsaidAxes = Object.fromEntries(
    Object.entries({
      catAxis: unsaidOf(catRoleAx),
      valAxis: unsaidOf(valRoleAx),
      secondaryValAxis: unsaidOf(secondaryValAx),
      seriesAxis:
        serAxNode && isGone(serAxNode) && !isDeleted(serAxNode)
          ? seriesAxisOf(serAxNode, resolveColor, autoRules?.axis, by2007, true)
          : undefined,
    } satisfies Record<keyof NonNullable<ChartAutomatic['axes']>, unknown>).filter(
      ([, look]) => look !== undefined,
    ),
  ) as NonNullable<ChartAutomatic['axes']>;
  const catAxisMarks = marksOf(catRoleAx);
  const valAxisMarks = marksOf(valRoleAx);
  const secondaryValAxisMarks = marksOf(secondaryValAx);
  // §21.2.2.100 — an axis rules the plot only where it has major gridlines:
  // tdf147586.pptx's has none and we ruled it anyway. They are the VALUE
  // axis's, which a horizontal bar chart lays along its foot — read off the
  // upright category axis, tdf128207.docx's mid-grey rules came out light.
  const gridLine = ruled(gridlinesOf(valRoleAx, resolveColor));
  const xGridLine = isScatter ? ruled(gridlinesOf(bottomAxNode, resolveColor)) : undefined;
  // §21.2.2.100 — a category axis rules its categories only where it has major
  // gridlines of its own; Excel prints x8n's at each boundary between them.
  const catGrid =
    !isScatter && catRoleAx
      ? poChildren(catRoleAx).find((c) => poIs(c, 'c:majorGridlines'))
      : undefined;
  const catGridLine = catGrid ? (ruled(lineStyleOf(catGrid, resolveColor)) ?? {}) : undefined;
  // [MS-XLS] §2.2.3.14 — no table stands under these.
  const tableNode =
    type === 'pie' || type === 'radar' || isScatter
      ? undefined
      : poChildren(plotArea).find((c) => poIs(c, 'c:dTable'));
  const dataTable =
    tableNode &&
    dataTableOf(tableNode, by2007, autoRules?.frame, lineStyleOf(tableNode, resolveColor));
  const radarSpokes =
    type === 'radar' &&
    (catGrid !== undefined || lineStyleOf(valRoleAx, resolveColor)?.colorHex !== undefined);
  const crossBetween =
    !isScatter && valRoleAx
      ? poVal(poChildren(valRoleAx).find((c) => poIs(c, 'c:crossBetween')))
      : undefined;
  const catAxisTitle = axisTitleOf(catRoleAx);
  const valAxisTitle = isScatter ? axisTitleOf(leftAxNode) : axisTitle(plotArea, 'c:valAx');
  const valAxisMin = axisScalingOf(valRoleAx, 'c:min');
  const valAxisMax = axisScalingOf(valRoleAx, 'c:max');
  const valAxisMajorUnit = majorUnitOfAxis(valRoleAx);
  const valAxisLogBase = logBaseOf(valRoleAx);
  const secondaryValAxisMin = axisScalingOf(secondaryValAx, 'c:min');
  const secondaryValAxisMax = axisScalingOf(secondaryValAx, 'c:max');
  const secondaryValAxisMajorUnit = majorUnitOfAxis(secondaryValAx);
  const secondaryValAxisLogBase = logBaseOf(secondaryValAx);
  const secondaryFormat = series.find((s) => s.secondaryAxis)?.numberFormat;
  const secondaryNumberFormat = formatCodeOf(secondaryValAx, secondaryFormat);
  const xAxisMin = isScatter ? axisScalingOf(bottomAxNode, 'c:min') : undefined;
  const xAxisMax = isScatter ? axisScalingOf(bottomAxNode, 'c:max') : undefined;
  const xAxisMajorUnit = isScatter ? majorUnitOfAxis(bottomAxNode) : undefined;
  const xAxisLogBase = isScatter ? logBaseOf(bottomAxNode) : undefined;
  const xNumberFormat = isScatter
    ? formatCodeOf(bottomAxNode, cachedFormats(xValuesOf(serNodes[0]), 0).numberFormat)
    : undefined;
  // §21.2.2.134 — the category axis may run the other way, which is how a
  // ranked bar chart puts its first row at the top.
  const catAxisReversed = axisOrientation(catRoleAx) === 'maxMin';
  // §21.2.2.33/§21.2.2.34/§21.2.2.207 — where the category axis crosses the
  // value axis, and where its labels stand.
  const catAxisCrosses = axisCrossing(catRoleAx);
  const valAxisCrosses = axisCrossing(valRoleAx);
  const catTickLabelPos = tickLabelPosOf(catRoleAx);
  const valTickLabelPos = tickLabelPosOf(valRoleAx);
  const catLabelAngleDeg = isScatter ? undefined : labelAngleOf(catRoleAx);
  const catLabelStep = isScatter ? undefined : labelStepOf(catRoleAx);
  // §21.2.2.198 — the chart-space frame sits beside <c:chart>, not inside it.
  const chartSpace = tree.find((c) => poIs(c, 'c:chartSpace'));
  const spaceSpPr = poChildren(chartSpace).find((c) => poIs(c, 'c:spPr'));
  const frameLine = spaceSpPr ? poChildren(spaceSpPr).find((c) => poIs(c, 'a:ln')) : undefined;
  // A chart that states no frame at all is not a chart without one: both
  // references draw plain charts on white inside a light grey rule (chart-prop
  // .docx, chart-size.docx). A chart that DOES state one is taken at its word,
  // `<a:noFill/>` included — chart-dupe.docx asks for neither and gets neither.
  const frameStyle = lineStyleOf(chartSpace, resolveColor);
  // Unsaid, they are, but in a chart of Office 2007 (our probe ch12).
  const isRounded =
    poToggle(poChildren(chartSpace).find((c) => poIs(c, 'c:roundedCorners'))) ?? !by2007;
  const frameFillHex = spaceSpPr ? frameFillOf(spaceSpPr, resolveColor) : AUTO_FRAME_FILL;
  const frameFill = chartFillOf(spaceSpPr, resolveColor, resolveImage);
  // §21.2.2.145 — the plot rectangle carries its own fill and rule.
  const plotSpPr = poChildren(plotArea).find((c) => poIs(c, 'c:spPr'));
  const plotFillHex = plotSpPr ? frameFillOf(plotSpPr, resolveColor) : undefined;
  const plotFill = chartFillOf(plotSpPr, resolveColor, resolveImage);
  const plotLine = lineStyleOf(plotArea, resolveColor);
  const frameLineHex = spaceSpPr
    ? frameLine
      ? frameFillOf(frameLine, resolveColor)
      : undefined
    : (autoRules?.frame.colorHex ?? 'D9D9D9');
  const frameLineWidthPt =
    frameStyle?.widthPt ?? (spaceSpPr ? undefined : autoRules?.frame.widthPt);
  const numberFormat = formatCodeOf(
    valRoleAx,
    (series.find((s) => !s.secondaryAxis) ?? series[0])?.numberFormat,
  );
  const formats = {
    ...(isLinked(valRoleAx) ? { valAxis: numberFormat ?? 'General' } : {}),
    ...(isLinked(secondaryValAx) ? { secondaryValAxis: secondaryNumberFormat ?? 'General' } : {}),
    ...(isScatter && isLinked(bottomAxNode) ? { xAxis: xNumberFormat ?? 'General' } : {}),
  };

  const catNumberFormat = isScatter ? undefined : ownFormatOf(catRoleAx);
  const dated =
    (type === 'bar' || type === 'line' || type === 'area') && !categoryGroups?.length
      ? dateAxisOf(serNodes, catRoleAx, categories.length, tree)
      : undefined;

  const legend = poChildren(chart).find((c) => poIs(c, 'c:legend'));
  const legendPos = legend
    ? poVal(poChildren(legend).find((c) => poIs(c, 'c:legendPos')))
    : undefined;

  // §21.2.2.216 — the text each part of the chart is set in, when the host
  // asked for it. The labels belong to the axis that DRAWS them: a scatter's
  // horizontal value axis labels as the category axis does elsewhere.
  const firstSer = serNodes[0];
  const hostText: ChartTextDefaults = {
    ...textDefaults,
    ...(greyRules ? { titlePt: OFFICE_CHART_TITLE_PT } : {}),
    ...(host.eastAsianLang !== undefined ? { eastAsianLang: host.eastAsianLang } : {}),
  };
  const textNodes: ChartTextNodes = {
    ...(chartSpace ? { chartSpace } : {}),
    ...withNode(
      'title',
      poChildren(chart).find((c) => poIs(c, 'c:title')),
    ),
    ...withNode('legend', legend),
    ...withNode('catAxis', catRoleAx),
    ...withNode('valAxis', valRoleAx),
    ...withNode('seriesAxis', serAxNode),
    ...withNode('secondaryValAxis', secondaryValAx),
    ...withNode('dataTable', tableNode),
    ...withNode(
      'dataLabels',
      labelsNode(firstSer) ?? labelsNode(group) ?? serNodes.map(labelsNode).find(Boolean),
    ),
  };
  const readFill = (fill: PoNode): string | undefined => colorFromSolidFill(fill, resolveColor);
  const textStyles = chartTextStyles(textNodes, resolveColor, readFill, hostText);
  const loTitles = titlesByLibreOffice(textStyles, textNodes, resolveColor, readFill, hostText);
  const text = textDefaults ? textStyles : undefined;
  if (textDefaults) {
    const common = JSON.stringify(textStyles.dataLabels);
    for (const [i, ser] of serNodes.entries()) {
      const owners = [labelsNode(serGroups[i]), labelsNode(ser)];
      if (!owners.some(Boolean)) continue;
      const { all, points } = seriesLabelStyles(
        chartSpace,
        owners,
        ownLabels(ser),
        resolveColor,
        readFill,
        hostText,
      );
      series[i] = {
        ...series[i]!,
        ...(JSON.stringify(all) !== common ? { labelText: all } : {}),
        ...(points.length > 0 ? { pointLabelText: points } : {}),
      };
    }
  }

  if (textDefaults) {
    for (const [i, ser] of serNodes.entries()) {
      const { trendlines, ...own } = series[i]!;
      if (!trendlines) continue;
      const nodes = poChildren(ser).filter((c) => poIs(c, 'c:trendline'));
      series[i] = {
        ...own,
        trendlines: trendlines.map((line, k) => {
          if (!line.showsEquation && !line.showsRSquared) return line;
          const label = poChildren(nodes[k]).find((c) => poIs(c, 'c:trendlineLbl'));
          const style = trendLabelStyle(chartSpace, label, resolveColor, readFill, hostText);
          return { ...line, label: { ...line.label, style } };
        }),
      };
    }
  }

  const { title, isMadeUp } = chartTitle(chart, series, by2007, type === 'pie' && !doughnut);
  const titleNode = poChildren(chart).find((c) => poIs(c, 'c:title'));
  const legendEntries = legendEntriesOf(legend, (entry) =>
    textDefaults ? legendEntryStyle(entry, textStyles.legend, readFill, hostText) : undefined,
  );
  const parts = Object.entries({
    title: titleNode,
    legend,
    catAxisTitle: titleOf(catRoleAx),
    valAxisTitle: titleOf(valRoleAx),
    secondaryValAxisTitle: secondaryTitleNode,
    seriesAxisTitle: titleOf(serAxNode),
  } satisfies Record<keyof ChartPlacements, PoNode | undefined>);
  const boxes = Object.fromEntries(
    parts.flatMap(([part, node]) => {
      const box = boxOf(node, resolveColor, resolveImage);
      return box ? [[part, box] as const] : [];
    }),
  );
  // Unsaid, a title and a legend lie over the plot, but in a chart of Office 2007, as
  // Excel and Word have it.
  const overlaid: NonNullable<Chart['overlaid']> = Object.fromEntries(
    parts.flatMap(([part, node]) =>
      node && (overlayOf(node) ?? !by2007) ? [[part, true] as const] : [],
    ),
  );
  const upright = barDir === 'bar' ? 'cat' : 'val';
  const placed: ChartPlacements = {
    ...withPlace('title', placementOf(titleNode)),
    ...withPlace('legend', placementOf(legend)),
    ...withPlace('catAxisTitle', titlePlacementOf(titleOf(catRoleAx), upright === 'cat')),
    ...withPlace('valAxisTitle', titlePlacementOf(titleOf(valRoleAx), upright === 'val')),
    ...withPlace('secondaryValAxisTitle', titlePlacementOf(secondaryTitleNode, true)),
    ...withPlace('seriesAxisTitle', titlePlacementOf(titleOf(serAxNode), false)),
  };
  // The chart's own group is the first; another of the same kind on the same axes is one with it.
  const beside = new Map<string, ChartGroup>();
  for (const g of groups.slice(1)) {
    const own = TYPE_OF_TAG[poTag(g)!] ?? 'unknown';
    const secondaryAxis = groupAxIds(g).some((id) => !primaryAxIds.has(id));
    const standing = standingOf(g);
    const key = `${own} ${secondaryAxis}`;
    if ((own === type && !secondaryAxis) || beside.has(key) || Object.keys(standing).length === 0)
      continue;
    beside.set(key, { type: own, ...(secondaryAxis ? { secondaryAxis } : {}), ...standing });
  }

  const undrawn = [
    ...undrawnIn(plotArea, by2007),
    ...undrawnFills(chart, chartSpace),
    ...(chartSpace && losesEffects(chartSpace, !groups.some(isDeep)) ? ['effects' as const] : []),
    ...lost,
  ];
  const frameShadow = chartShadowOf(spaceSpPr, resolveColor);
  const plotShadow = chartShadowOf(plotSpPr, resolveColor);
  const automatic: ChartAutomatic = {
    ...(style !== 2 && style >= 1 && style <= 48 ? { style } : {}),
    ...(greyRules ? { greyRules } : {}),
    ...(host.ownTheme || hasItsOwnMap(tree) ? { ownTheme: true } : {}),
    ...(title !== undefined && isMadeUp ? { title } : {}),
    ...(autoRules
      ? {
          frame: { fillHex: AUTO_FRAME_FILL, line: autoRules.frame },
          axisLine: autoRules.axis,
          minorGridLine: autoRules.minorGrid,
        }
      : {}),
    ...(plotSpPr ? {} : { barePlot: true }),
    ...(autoOutline ? { outline: autoOutline } : {}),
    ...(textDefaults
      ? {
          ...chartBaseText(chartSpace, resolveColor, readFill, hostText),
          ...(loTitles ? { titlesByLibreOffice: loTitles } : {}),
        }
      : {}),
    ...(Object.keys(formats).length > 0 ? { formats } : {}),
    ...(overlaid.title && overlayOf(titleNode) === undefined ? { titleOver: true } : {}),
    ...(overlaid.legend && overlayOf(legend) === undefined ? { legendOver: true } : {}),
    ...(Object.keys(unsaidAxes).length > 0 ? { axes: unsaidAxes } : {}),
    ...(Object.keys(unsaidView).length > 0 ? { viewByLibreOffice: unsaidView } : {}),
    ...(variedUnsaid.length > 0 ? { varied: variedUnsaid } : {}),
    ...(type === 'pie' && dataLabels && dataLabels.showLeaderLines === undefined && !by2007
      ? { leaderLines: true }
      : {}),
  };

  return {
    type,
    ...(undrawn.length > 0 ? { undrawn } : {}),
    ...(title ? { title } : {}),
    ...(text ? { text } : {}),
    ...(group ? standingOf(group) : {}),
    ...(beside.size > 0 ? { groups: [...beside.values()] } : {}),
    categories,
    ...(categoriesRef ? { categoriesRef } : {}),
    ...(categoryGroups && categoryGroups.length > 0 ? { categoryGroups } : {}),
    series,
    ...(dispBlanksAs ? { dispBlanksAs } : {}),
    ...(plotsHiddenCells ? { plotsHiddenCells: true } : {}),
    hasLegend: legend !== undefined,
    ...(isLegendPos(legendPos) ? { legendPos } : {}),
    ...(legendEntries.length > 0 ? { legendEntries } : {}),
    ...(Object.keys(boxes).length > 0 ? { boxes } : {}),
    ...(Object.keys(overlaid).length > 0 ? { overlaid } : {}),
    ...(barDir === 'col' || barDir === 'bar' ? { barDir } : {}),
    ...(doughnut ? { doughnut: true, ...holeOf(group) } : {}),
    ...(ofPie ? { ofPie } : {}),
    ...(dataTable ? { dataTable } : {}),
    ...(radarStyle ? { radarStyle } : {}),
    ...(radarSpokes ? { radarSpokes } : {}),
    ...(axisOrientation(valRoleAx) === 'maxMin' ? { valAxisReversed: true } : {}),
    ...(pie3D ? { pie3D } : {}),
    ...(bar3D ? { bar3D } : {}),
    ...(layers3D ? { layers3D } : {}),
    ...(surface ? { surface } : {}),
    ...(seriesAxis ? { seriesAxis } : {}),
    ...(floor ? { floor } : {}),
    ...(backWall ? { backWall } : {}),
    ...(sideWall ? { sideWall } : {}),
    ...(plotBox ? { plotBox } : {}),
    ...(Object.keys(placed).length > 0 ? { placements: placed } : {}),
    ...(firstSliceAngle ? { firstSliceAngle } : {}),
    ...(showValues ? { showValues: true } : {}),
    ...(dataLabels ? { dataLabels } : {}),
    ...(catAxisTitle ? { catAxisTitle } : {}),
    ...(catAxisReversed ? { catAxisReversed } : {}),
    ...(catAxisCrosses !== undefined ? { catAxisCrosses } : {}),
    ...(valAxisCrosses !== undefined ? { valAxisCrosses } : {}),
    ...(catTickLabelPos ? { catTickLabelPos } : {}),
    ...(valTickLabelPos ? { valTickLabelPos } : {}),
    ...(catLabelAngleDeg !== undefined ? { catLabelAngleDeg } : {}),
    ...(catLabelStep !== undefined ? { catLabelStep } : {}),
    ...(valAxisTitle ? { valAxisTitle } : {}),
    ...(secondaryValAxisTitle ? { secondaryValAxisTitle } : {}),
    ...(scatterStyle ? { scatterStyle } : {}),
    ...(bubbles ? { bubbles } : {}),
    ...(lineMarkers ? { lineMarkers: true } : {}),
    ...(lineGroups.length > 0 ? { lineGroups } : {}),
    ...(catAxisLine ? { catAxisLine } : {}),
    ...(valAxisLine ? { valAxisLine } : {}),
    ...(secondaryValAxisLine ? { secondaryValAxisLine } : {}),
    ...(catAxisMarks ? { catAxisMarks } : {}),
    ...(valAxisMarks ? { valAxisMarks } : {}),
    ...(secondaryValAxisMarks ? { secondaryValAxisMarks } : {}),
    ...(gridLine ? { gridLine } : {}),
    ...(xGridLine ? { xGridLine } : {}),
    ...(catGridLine && !catGridLine.none ? { catGridLine } : {}),
    ...(crossBetween === 'between' || crossBetween === 'midCat' ? { crossBetween } : {}),
    ...dated,
    ...(catAxisDeleted ? { catAxisDeleted: true } : {}),
    ...(valAxisDeleted ? { valAxisDeleted: true } : {}),
    ...(valAxisMin !== undefined ? { valAxisMin } : {}),
    ...(valAxisMax !== undefined ? { valAxisMax } : {}),
    ...(valAxisMajorUnit !== undefined ? { valAxisMajorUnit } : {}),
    ...(valAxisLogBase !== undefined ? { valAxisLogBase } : {}),
    ...(secondaryValAxisMin !== undefined ? { secondaryValAxisMin } : {}),
    ...(secondaryValAxisMax !== undefined ? { secondaryValAxisMax } : {}),
    ...(secondaryValAxisMajorUnit !== undefined ? { secondaryValAxisMajorUnit } : {}),
    ...(secondaryValAxisLogBase !== undefined ? { secondaryValAxisLogBase } : {}),
    ...(secondaryValAx && axisOrientation(secondaryValAx) === 'maxMin'
      ? { secondaryValAxisReversed: true }
      : {}),
    ...(secondaryValAx ? crossingOfSecond(secondaryValAx) : {}),
    ...(secondaryCatAx && (axisOrientation(secondaryCatAx) === 'maxMin') !== catAxisReversed
      ? { secondaryCatAxisReversed: !catAxisReversed }
      : {}),
    ...(secondaryNumberFormat ? { secondaryNumberFormat } : {}),
    ...(secondaryDeleted ? { secondaryValAxisDeleted: true } : {}),
    ...(xAxisMin !== undefined ? { xAxisMin } : {}),
    ...(xAxisMax !== undefined ? { xAxisMax } : {}),
    ...(xAxisMajorUnit !== undefined ? { xAxisMajorUnit } : {}),
    ...(xAxisLogBase !== undefined ? { xAxisLogBase } : {}),
    ...(xNumberFormat ? { xNumberFormat } : {}),
    ...(frameFillHex ? { frameFillHex } : {}),
    ...withFillOf('frameFill', frameFill),
    ...(frameFill?.imageResource !== undefined
      ? {
          frameFillImage: {
            resource: frameFill.imageResource,
            ...(frameFill.tiled ? { tiled: true } : {}),
          },
        }
      : {}),
    ...(frameLineHex ? { frameLineHex } : {}),
    ...(frameLineWidthPt !== undefined ? { frameLineWidthPt } : {}),
    ...(frameStyle?.dash ? { frameLineDash: frameStyle.dash } : {}),
    ...(isRounded ? { roundedCorners: true } : {}),
    ...(frameShadow ? { frameShadow } : {}),
    ...(plotFillHex ? { plotFillHex } : {}),
    ...withFillOf('plotFill', plotFill),
    ...(plotLine && plotLine.none !== true ? { plotLine } : {}),
    ...(plotShadow ? { plotShadow } : {}),
    ...(numberFormat ? { numberFormat } : {}),
    ...(catNumberFormat ? { catNumberFormat } : {}),
    ...(autoLinePt !== undefined ? { autoLinePt } : {}),
    ...(seriesColorCycle ? { seriesColorCycle } : {}),
    ...(autoSeriesLinePt !== undefined ? { autoSeriesLinePt } : {}),
    automatic,
  };
}

/** What a chart stands on that says nothing of it. */
const AUTO_FRAME_FILL = 'FFFFFF';

/** The rules Office draws where a chart states none: its axes' and gridlines', and its frame's. */
interface AutomaticRules {
  readonly axis: ChartLineStyle;
  readonly minorGrid: ChartLineStyle;
  readonly frame: ChartLineStyle;
}

/**
 * The rule Office draws for an axis, its gridlines and the chart's frame where
 * the chart gives them none, as Excel for Mac prints our probes x9h to x9t and
 * Word for Mac our wc1: the theme's first line style wide, and grey in a file
 * Office 2007 wrote and where the chart carries Office 2010's `c14:style`.
 * With neither, the axes and gridlines are black and only the frame is grey.
 * The grey is 898989, and 868686 in a workbook made with Excel 2010's default
 * theme or an older one, whoever saved it last. Minor gridlines are a lighter
 * grey, BCBCBC or B7B7B7, wherever they are automatic.
 */
function automaticRules(host: ChartHost, widthPt: number, greyRules: boolean): AutomaticRules {
  const grey = { colorHex: host.autoRuleGrey ?? AUTO_RULE_GREY, widthPt };
  const axis = greyRules ? grey : { colorHex: '000000', widthPt };
  const minorHex = grey.colorHex === OLD_THEME_RULE_GREY ? 'B7B7B7' : 'BCBCBC';
  return { axis, minorGrid: { colorHex: minorHex, widthPt }, frame: grey };
}

/**
 * The chart's style, 1 to 48 (`c:style`; Office 2010 on writes its own first,
 * `c14:style` 101 to 148, and the old one for those who cannot read it).
 * Absent, 2, the schema's default.
 */
function chartStyle(tree: ReadonlyArray<PoNode>): number {
  const [first] = styleNodes(tree);
  const val = Number(first ? poVal(first) : undefined);
  if (!first || !Number.isFinite(val)) return 2;
  return poIs(first, 'c14:style') ? val - 100 : val;
}

/** The chart groups whose series are as deep as they say. */
const DEEP_GROUPS: ReadonlySet<string> = new Set([
  'c:bar3DChart',
  'c:line3DChart',
  'c:area3DChart',
]);

/**
 * What of a plot area nothing draws: the look of its 3-D groups, and in every
 * group §21.2.2.211 `c:trendline`, §21.2.2.55 `c:errBars` and the like.
 */
function undrawnIn(plotArea: PoNode, by2007: boolean): ReadonlyArray<ChartUndrawn> {
  const found = new Set<ChartUndrawn>();
  // Whether a surface stands beside another kind of chart, and is left out.
  const beside = poChildren(plotArea).some((c) => {
    const type = TYPE_OF_TAG[poTag(c) ?? ''];
    return type !== undefined && type !== 'surface';
  });
  const hasSheet = poChildren(plotArea).some((c) => TYPE_OF_TAG[poTag(c) ?? ''] === 'surface');
  for (const part of poChildren(plotArea)) {
    const tag = poTag(part) ?? '';
    // A sheet over its floor has none of ours under it.
    if (tag === 'c:dTable' && hasSheet) found.add('dataTable');
    if (TYPE_OF_TAG[tag] === 'surface' && beside) found.add('surfacePart');
    if (!(tag in TYPE_OF_TAG)) continue;
    const sers = poChildren(part).filter((c) => poIs(c, 'c:ser'));
    const isLine = ['line', 'scatter', 'radar'].includes(TYPE_OF_TAG[tag] ?? '');
    if (isLine && variesALine(part) && varyColorsOf(part, sers.length, by2007))
      found.add('oneColorLine');
    for (const own of poChildren(part)) {
      if (isSolidBubble(own)) found.add('flatBubbles');
      if (showsKeyAlone(own, by2007)) found.add('labelKeys');
      if (!poIs(own, 'c:ser')) continue;
      for (const said of poChildren(own)) {
        if (showsKeyAlone(said, by2007)) found.add('labelKeys');
        if (tag === 'c:bubbleChart' && isSolidBubble(said)) found.add('flatBubbles');
      }
    }
  }
  return [...found];
}

/**
 * What of the fills of a chart's parts nothing draws: a pattern as such
 * (§20.1.8.47), a gradient along a line or over a band of a surface, and pictures
 * stacked up a bar (`c:pictureFormat`) or round a 3-D one.
 */
function undrawnFills(chart: PoNode, chartSpace: PoNode | undefined): ReadonlyArray<ChartUndrawn> {
  const found = new Set<ChartUndrawn>();
  const isSolid = poChildren(chart).some((c) => poIs(c, 'c:view3D'));
  const look = (node: PoNode, banded: boolean): void => {
    for (const child of poChildren(node)) {
      const inBand = banded || poIs(child, 'c:bandFmt');
      if (poIs(child, 'c:spPr')) {
        const ln = poChildren(child).find((c) => poIs(c, 'a:ln'));
        const flat = [...poChildren(ln), ...(inBand ? poChildren(child) : [])];
        const patterned = [...poChildren(child), ...poChildren(ln)];
        if (flat.some((c) => poIs(c, 'a:gradFill'))) found.add('evenTone');
        if (patterned.some((c) => poIs(c, 'a:pattFill'))) found.add('evenTone');
        const hasSides = isSolid && (poIs(node, 'c:ser') || poIs(node, 'c:dPt'));
        if (hasSides && !inBand && hasPicture(child)) found.add('stretchedPicture');
      } else if (poIs(child, 'c:pictureOptions')) {
        const format = poVal(poChildren(child).find((c) => poIs(c, 'c:pictureFormat')));
        if ((format ?? 'stretch') !== 'stretch') found.add('stretchedPicture');
      } else if (!poIs(child, 'c:txPr') && !poIs(child, 'c:tx')) look(child, inBand);
    }
  };
  if (chartSpace) look(chartSpace, false);
  return [...found];
}

const hasPicture = (spPr: PoNode): boolean => poChildren(spPr).some((c) => poIs(c, 'a:blipFill'));

/** §21.2.3.42 ST_Shape. */
const BAR_SHAPES: ReadonlySet<string | undefined> = new Set<ChartBarShape>([
  'box',
  'cylinder',
  'cone',
  'coneToMax',
  'pyramid',
  'pyramidToMax',
]);

/** §21.2.2.177 `c:shape` — what a group's or a series' 3-D bars are. */
function barShapeOf(node: PoNode): ChartBarShape | undefined {
  const shape = poVal(poChildren(node).find((c) => poIs(c, 'c:shape')));
  return BAR_SHAPES.has(shape) ? (shape as ChartBarShape) : undefined;
}

/** What a label may say besides its key. */
const LABEL_WORDS: ReadonlyArray<string> = [
  'c:showVal',
  'c:showCatName',
  'c:showSerName',
  'c:showPercent',
  'c:showBubbleSize',
];

/** §21.2.2.184 — whether data labels, or one of them, show the key of their series and nothing else. */
function showsKeyAlone(labels: PoNode, by2007: boolean): boolean {
  if (!(poIs(labels, 'c:dLbls') || poIs(labels, 'c:dLbl')) || isDeleted(labels)) return false;
  const kids = poChildren(labels);
  const says = (tag: string): boolean => poToggle(kids.find((c) => poIs(c, tag))) ?? !by2007;
  const isTyped = kids.some((c) => poIs(c, 'c:tx'));
  const alone = says('c:showLegendKey') && !isTyped && !LABEL_WORDS.some(says);
  return alone || kids.some((own) => showsKeyAlone(own, by2007));
}

/** A `c:bubble3D` that has bubbles drawn as balls. */
const isSolidBubble = (node: PoNode): boolean =>
  poIs(node, 'c:bubble3D') && poToggle(node) === true;

/** A chart's `c:style` and `c14:style` elements, in the order it writes them. */
function styleNodes(tree: ReadonlyArray<PoNode>): Array<PoNode> {
  const space = poFindByPath(tree, ['c:chartSpace']);
  const own = (space ? poChildren(space) : []).flatMap((c) =>
    poIs(c, 'mc:AlternateContent') ? poChildren(c).flatMap((branch) => poChildren(branch)) : [c],
  );
  return own.filter((c) => poIs(c, 'c:style') || poIs(c, 'c14:style'));
}

/**
 * How many times the theme's first line style a series' automatic line is
 * wide, by the chart's style: 3 for 1 to 8, 7 for 25 to 32, 5 for the rest, as
 * Excel for Mac prints them over an Office 2007 theme's 0.75 pt and an Office
 * 2013 theme's 0.5 (probe x9j, both ends of each family of eight).
 */
function seriesLineFactor(style: number): number {
  if (style > 8 && style <= 48) return style > 24 && style <= 32 ? 7 : 5;
  return AUTO_SERIES_LINE_FACTOR;
}

/** …in a chart of the default style. */
export const AUTO_SERIES_LINE_FACTOR = 3;

/**
 * What fills a stock chart's up and down bars where the chart does not say: black
 * at a tint of 5% and of 95%, as LibreOffice reads the standard's table of chart
 * styles for style 2, and as Office takes a tint. Not seen in Office.
 */
export const AUTO_UP_BAR = 'F9F9F9';
export const AUTO_DOWN_BAR = '3F3F3F';

/**
 * How the series of a group stand together, and its bars beside each other,
 * each where the group says it.
 *
 * §21.2.2.75 — the gap between category slots, as a percentage of the bar
 * width. Unread, every bar took 0.63 of its slot; 57362.xlsx asks for 219 and
 * its bars came out 2.6× too wide. The schema default is 150.
 * …and a chart that does not write one gets that default, which is NOT the
 * same as a gap of zero: `Number(undefined ?? '')` is 0, a finite number that
 * passed the guard below, so every chart silent about its gap drew its bars
 * touching (60255_extra_drawingparts.xlsx fills its whole slot where both
 * references leave half of it).
 */
function standingOf(group: PoNode): Pick<ChartGroup, 'grouping' | 'gapPercent' | 'overlapPercent'> {
  const part = (tag: string): PoNode | undefined => poChildren(group).find((c) => poIs(c, tag));
  const grouping = poVal(part('c:grouping'));
  // §21.2.3.16 ST_GapAmount / §21.2.3.31 ST_Overlap — whole percents, which
  // may carry their sign (`"150%"`).
  const gapPercent = poPercentAttr(part('c:gapWidth'), 'val', 1) ?? NaN;
  // §21.2.2.131 — and how far a cluster's bars lie over each other. Excel's
  // own charts space theirs a quarter of a bar apart (`-27`), which drawn
  // touching made every bar of chart.docx's clusters a tenth too wide.
  const overlapPercent = poPercentAttr(part('c:overlap'), 'val', 1) ?? NaN;
  return {
    ...(isGrouping(grouping) ? { grouping } : {}),
    ...(Number.isFinite(gapPercent) && gapPercent >= 0 ? { gapPercent } : {}),
    ...(Number.isFinite(overlapPercent) && overlapPercent !== 0
      ? { overlapPercent: Math.min(100, Math.max(-100, overlapPercent)) }
      : {}),
  };
}

/** The lines and bars a group's series draw together; undefined where it has none. */
function lineGroupOf(
  group: PoNode,
  secondary: boolean,
  resolveColor: ColorResolver,
  autoLinePt = 0.75,
  resolveImage?: ChartImageResolver,
): ChartLineGroup | undefined {
  const stock = poIs(group, 'c:stockChart');
  const type = TYPE_OF_TAG[poTag(group) ?? ''];
  if (!stock && type !== 'line' && type !== 'area' && type !== 'bar') return undefined;
  const part = (tag: string, of = group): PoNode | undefined =>
    poChildren(of).find((c) => poIs(c, tag));
  const ruled = (node: PoNode | undefined): ChartLineStyle => {
    const line = lineStyleOf(node, resolveColor);
    return line?.none ? line : { colorHex: '000000', widthPt: autoLinePt, ...line };
  };
  const barOf = (node: PoNode | undefined, autoHex: string): ChartSurface => {
    const spPr = node && part('c:spPr', node);
    const fillHex =
      spPr && part('a:noFill', spPr)
        ? undefined
        : ((spPr && frameFillOf(spPr, resolveColor)) ?? autoHex);
    const fill = chartFillOf(spPr, resolveColor, resolveImage);
    return { ...(fillHex ? { fillHex } : {}), ...withFill(fill), line: ruled(node) };
  };
  const drop = part('c:dropLines');
  const highLow = part('c:hiLowLines');
  const bars = part('c:upDownBars');
  const gapPercent = bars && poPercentAttr(part('c:gapWidth', bars), 'val', 1);
  const series = type === 'bar' ? part('c:serLines') : undefined;
  if (!stock && !drop && !highLow && !bars && !series) return undefined;
  return {
    ...(type === 'area' || type === 'bar' ? { of: type } : {}),
    ...(secondary ? { secondaryAxis: true as const } : {}),
    ...(stock ? { stock: true as const } : {}),
    ...(drop ? { dropLine: ruled(drop) } : {}),
    ...(highLow ? { highLowLine: ruled(highLow) } : {}),
    ...(series ? { seriesLine: ruled(series) } : {}),
    ...(bars
      ? {
          upDownBars: {
            ...(gapPercent !== undefined
              ? { gapPercent: Math.min(500, Math.max(0, gapPercent)) }
              : {}),
            up: barOf(part('c:upBars', bars), AUTO_UP_BAR),
            down: barOf(part('c:downBars', bars), AUTO_DOWN_BAR),
          },
        }
      : {}),
  };
}

/** `{ [role]: node }` when there is a node — the shape `ChartTextNodes` takes. */
function withNode<TRole extends string>(
  role: TRole,
  node: PoNode | undefined,
): { [P in TRole]?: PoNode } {
  return (node ? { [role]: node } : {}) as { [P in TRole]?: PoNode };
}

/** Whether a group is one of a 3-D chart, a surface included, whose parts cast no shadow here. */
const isDeep = (group: PoNode): boolean =>
  /3DChart$/u.test(poTag(group) ?? '') || TYPE_OF_TAG[poTag(group) ?? ''] === 'surface';

/** §21.2.2.84 `c:idx` — whose turn of the automatic formats a series or a point takes. */
function turnIn(node: PoNode): number | undefined {
  const idx = poIntAttr(
    poChildren(node).find((c) => poIs(c, 'c:idx')),
    'val',
  );
  return idx !== undefined && idx >= 0 ? idx : undefined;
}

/** §21.2.2.194 — whether a line is smoothed; unsaid, it is, but in a chart of Office 2007. */
const isSmoothed = (ser: PoNode, by2007: boolean): boolean =>
  poToggle(poChildren(ser).find((c) => poIs(c, 'c:smooth'))) ?? !by2007;

/** §21.2.2.86 — whether a series or a point says its fill is turned round below zero. */
const inverts = (node: PoNode): boolean | undefined =>
  poToggle(poChildren(node).find((c) => poIs(c, 'c:invertIfNegative')));

/** [MS-ODRAWXML] `c14:invertSolidFillFmt` — the colour a series gives its bars below zero. */
function invertedColor(ser: PoNode, resolveColor: ColorResolver): string | undefined {
  const within = (node: PoNode | undefined, tag: string): ReadonlyArray<PoNode> =>
    (node ? poChildren(node) : []).filter((c) => poIs(c, tag));
  const [format] = within(within(ser, 'c:extLst')[0], 'c:ext').flatMap((ext) =>
    within(ext, 'c14:invertSolidFillFmt'),
  );
  return frameFillOf(within(format, 'c14:spPr')[0], resolveColor);
}

function parseSeries(
  ser: PoNode,
  resolveColor: ColorResolver,
  most: number,
  index: number,
  group: {
    readonly autoSeriesLinePt: number | undefined;
    readonly invertsUnsaid: boolean;
    /** Whether its series are lines, whose colour is that of their outline. */
    readonly isDrawnInLines: boolean;
    readonly resolveImage: ChartImageResolver | undefined;
    readonly by2007: boolean;
  },
): ChartSeries {
  const { autoSeriesLinePt, invertsUnsaid, isDrawnInLines, resolveImage, by2007 } = group;
  // Category charts carry values in c:val; scatter carries them in c:yVal with
  // the independent variable in c:xVal.
  const valNode =
    poChildren(ser).find((c) => poIs(c, 'c:val')) ?? poChildren(ser).find((c) => poIs(c, 'c:yVal'));
  const values = valNode ? denseNumbers(valNode, most) : [];
  const xValNode = xValuesOf(ser);
  const xValues = xValNode ? scatterXs(xValNode, values.length, most) : undefined;
  const sizeNode = poChildren(ser).find((c) => poIs(c, 'c:bubbleSize'));
  const bubbleSizes = sizeNode ? denseNumbers(sizeNode, most) : undefined;
  const bubbleSizesRef = refFormula(sizeNode);
  const invertsNegative = inverts(ser) ?? invertsUnsaid;
  const barShape = barShapeOf(ser);
  const pointInverts = poChildren(ser).flatMap((dPt) => {
    const own = poIs(dPt, 'c:dPt') ? inverts(dPt) : undefined;
    const idx = poIntAttr(
      poChildren(dPt).find((c) => poIs(c, 'c:idx')),
      'val',
    );
    return own === undefined || idx === undefined || own === invertsNegative
      ? []
      : [{ idx, inverts: own }];
  });
  const negativeHex = invertedColor(ser, resolveColor);
  const name = seriesName(ser);
  const spPr = poChildren(ser).find((c) => poIs(c, 'c:spPr'));
  const colorHex = fillColorOf(spPr, resolveColor, isDrawnInLines);
  const fill = areaFillOf(spPr, resolveColor, resolveImage);
  const pointColors = dataPointColors(ser, resolveColor, colorHex, isDrawnInLines, resolveImage);
  const pointLabels = customDataLabels(ser);
  const explosion = explosionOf(ser);
  const pointExplosions = poChildren(ser)
    .filter((c) => poIs(c, 'c:dPt'))
    .flatMap((dPt) => {
      const percent = explosionOf(dPt);
      const idx = poIntAttr(
        poChildren(dPt).find((c) => poIs(c, 'c:idx')),
        'val',
      );
      return percent !== undefined && idx !== undefined ? [{ idx, percent }] : [];
    });
  const pointLabelPlacements = labelPlacements(ser);
  const trendlines = trendlinesOf(ser, by2007, resolveColor, resolveImage);
  const line = lineStyleOf(ser, resolveColor);
  const linePt = line?.widthPt ?? autoSeriesLinePt;
  const marker = seriesMarker(ser, resolveColor, index, linePt, resolveImage);
  const points = poChildren(ser)
    .filter((c) => poIs(c, 'c:dPt'))
    .map((dPt) => ({
      idx: Number(poVal(poChildren(dPt).find((c) => poIs(c, 'c:idx'))) ?? 0),
      line: lineStyleOf(dPt, resolveColor),
      marker: seriesMarker(dPt, resolveColor, index, linePt, resolveImage),
    }));
  const pointLines = points.flatMap((p) => (p.line ? [{ idx: p.idx, line: p.line }] : []));
  const pointMarkers = points.flatMap((p) => (p.marker ? [{ idx: p.idx, marker: p.marker }] : []));
  // The references are kept for the writer, which names the same cells.
  const valuesRef = valNode ? refFormula(valNode) : undefined;
  const xValuesRef = refFormula(xValNode);
  const nameRef = refFormula(poChildren(ser).find((c) => poIs(c, 'c:tx')));
  return {
    values,
    ...(valNode ? cachedFormats(valNode, values.length) : {}),
    ...(valuesRef ? { valuesRef } : {}),
    ...(nameRef ? { nameRef } : {}),
    ...(xValuesRef ? { xValuesRef } : {}),
    ...(xValues && xValues.length > 0 ? { xValues } : {}),
    ...(bubbleSizes ? { bubbleSizes } : {}),
    ...(bubbleSizesRef ? { bubbleSizesRef } : {}),
    ...(invertsNegative ? { invertsNegative } : {}),
    ...(barShape ? { barShape } : {}),
    ...(pointInverts.length > 0 ? { pointInverts } : {}),
    ...(negativeHex && negativeHex !== 'FFFFFF' ? { negativeHex } : {}),
    ...(name ? { name } : {}),
    ...(colorHex ? { colorHex } : {}),
    ...withFill(fill),
    ...(pointColors.length > 0 ? { pointColors } : {}),
    ...(pointLines.length > 0 ? { pointLines } : {}),
    ...(pointMarkers.length > 0 ? { pointMarkers } : {}),
    ...(pointLabels.length > 0 ? { pointLabels } : {}),
    ...(explosion ? { explosion } : {}),
    ...(pointExplosions.length > 0 ? { pointExplosions } : {}),
    ...(pointLabelPlacements.length > 0 ? { pointLabelPlacements } : {}),
    ...(marker ? { marker } : {}),
    ...(line ? { line } : {}),
    ...(trendlines.length > 0 ? { trendlines } : {}),
  };
}

const TREND_KINDS: ReadonlySet<string> = new Set<ChartTrendline['kind']>([
  'linear',
  'exp',
  'log',
  'power',
  'poly',
  'movingAvg',
]);

const isTrendKind = (type: string | undefined): type is ChartTrendline['kind'] =>
  type !== undefined && TREND_KINDS.has(type);

/** The number an element's child states, where it is one. */
function numberIn(node: PoNode, tag: string): number | undefined {
  const n = Number(poVal(poChildren(node).find((c) => poIs(c, tag))) ?? NaN);
  return Number.isFinite(n) ? n : undefined;
}

/**
 * §21.2.2.211 `c:trendline` — the curves through a series' points. One that says nothing of
 * its equation or its R² shows them, but in a file of Office 2007, as LibreOffice reads it.
 */
function trendlinesOf(
  ser: PoNode,
  by2007: boolean,
  resolveColor: ColorResolver,
  resolveImage: ChartImageResolver | undefined,
): ReadonlyArray<ChartTrendline> {
  return poChildren(ser).flatMap((node): ReadonlyArray<ChartTrendline> => {
    if (!poIs(node, 'c:trendline')) return [];
    const own = (tag: string): PoNode | undefined => poChildren(node).find((c) => poIs(c, tag));
    const type = poVal(own('c:trendlineType'));
    const kind = isTrendKind(type) ? type : 'linear';
    const nameNode = own('c:name');
    const name = nameNode && poText(nameNode).trim();
    const order = kind === 'poly' ? numberIn(node, 'c:order') : undefined;
    const period = kind === 'movingAvg' ? numberIn(node, 'c:period') : undefined;
    const forward = numberIn(node, 'c:forward') ?? 0;
    const backward = numberIn(node, 'c:backward') ?? 0;
    const intercept = numberIn(node, 'c:intercept');
    const shows = (tag: string): boolean => kind !== 'movingAvg' && (poToggle(own(tag)) ?? !by2007);
    const line = lineStyleOf(node, resolveColor);
    const label = trendLabelOf(own('c:trendlineLbl'), resolveColor, resolveImage);
    return [
      {
        kind,
        ...(name ? { name } : {}),
        ...(order !== undefined ? { order } : {}),
        ...(period !== undefined ? { period } : {}),
        ...(forward > 0 ? { forward } : {}),
        ...(backward > 0 ? { backward } : {}),
        ...(intercept !== undefined ? { intercept } : {}),
        ...(shows('c:dispEq') ? { showsEquation: true as const } : {}),
        ...(shows('c:dispRSqr') ? { showsRSquared: true as const } : {}),
        ...(line ? { line } : {}),
        ...(label ? { label } : {}),
      },
    ];
  });
}

/** §21.2.2.212 `c:trendlineLbl` — how the words beside a curve stand; its text style is read later. */
function trendLabelOf(
  node: PoNode | undefined,
  resolveColor: ColorResolver,
  resolveImage: ChartImageResolver | undefined,
): ChartTrendLabel | undefined {
  if (!node) return undefined;
  const own = (tag: string): PoNode | undefined => poChildren(node).find((c) => poIs(c, tag));
  const rich = own('c:tx') && poFindDescendant(own('c:tx'), 'c:rich');
  const paragraphs = rich ? poChildren(rich).filter((c) => poIs(c, 'a:p')) : [];
  const text = paragraphs.map(collectAT).join('\n');
  const format = own('c:numFmt') && poAttr(own('c:numFmt'), 'formatCode');
  const place = placementOf(node);
  const box = boxOf(node, resolveColor, resolveImage);
  if (!text && !format && !place && !box) return undefined;
  return {
    ...(text ? { text } : {}),
    ...(format && format !== 'General' ? { numberFormat: format } : {}),
    ...(place ? { place } : {}),
    ...(box ? { box } : {}),
  };
}

const ERROR_KINDS: Readonly<Record<string, ChartErrorBars['by']>> = {
  fixedVal: 'value',
  percentage: 'percent',
  stdDev: 'deviation',
  stdErr: 'error',
  cust: 'custom',
};

/** §21.2.2.55 `c:errBars` — how far off a series' points may be. */
function errorBarsOf(
  ser: PoNode,
  most: number,
  isScatter: boolean,
  resolveColor: ColorResolver,
): Pick<ChartSeries, 'errorBars'> {
  const errorBars = poChildren(ser).flatMap((node): ReadonlyArray<ChartErrorBars> => {
    if (!poIs(node, 'c:errBars')) return [];
    const own = (tag: string): PoNode | undefined => poChildren(node).find((c) => poIs(c, tag));
    const side = poVal(own('c:errBarType'));
    const by = ERROR_KINDS[poVal(own('c:errValType')) ?? ''] ?? 'value';
    const value = numberIn(node, 'c:val');
    const line = lineStyleOf(node, resolveColor);
    const listed = (tag: string): ReadonlyArray<number> | undefined => {
      const list = own(tag);
      return list && by === 'custom' ? denseNumbers(list, most) : undefined;
    };
    const [plus, minus] = [listed('c:plus'), listed('c:minus')];
    const [plusRef, minusRef] = [
      plus && refFormula(own('c:plus')),
      minus && refFormula(own('c:minus')),
    ];
    return [
      {
        // Along categories they go with the values, whatever they say.
        ...(isScatter && poVal(own('c:errDir')) === 'x' ? { along: 'x' as const } : {}),
        ends: side === 'plus' || side === 'minus' ? side : 'both',
        by,
        ...(value !== undefined && by !== 'error' && by !== 'custom' ? { value } : {}),
        ...(plus ? { plus } : {}),
        ...(minus ? { minus } : {}),
        ...(plusRef ? { plusRef } : {}),
        ...(minusRef ? { minusRef } : {}),
        ...(poToggle(own('c:noEndCap')) === true ? { noCap: true as const } : {}),
        ...(line ? { line } : {}),
      },
    ];
  });
  return errorBars.length > 0 ? { errorBars } : {};
}

const MARKER_SYMBOLS = new Set<string>([
  'circle',
  'dash',
  'diamond',
  'dot',
  'none',
  'plus',
  'square',
  'star',
  'triangle',
  'x',
]);

/**
 * §21.2.2.106 `c:marker` — the series' own point symbol. One that names none
 * (or `auto`, or a picture we cannot draw) and says nothing else reads as
 * absent, leaving the reader's default; one that says how large or how painted
 * its markers are keeps that, on the symbol Excel gives the series in turn.
 *
 * @param ser          The series.
 * @param resolveColor Maps a DrawingML colour reference to a 6-hex string.
 * @param index        The series' turn of the automatic symbols.
 * @param linePt       The width of its line, which an automatic size follows.
 * @returns The marker, or `undefined` for the reader's default.
 */
function seriesMarker(
  ser: PoNode,
  resolveColor: ColorResolver,
  index: number,
  linePt = SERIES_LINE_PT,
  resolveImage?: ChartImageResolver,
): ChartMarker | undefined {
  const node = poChildren(ser).find((c) => poIs(c, 'c:marker'));
  if (!node) return undefined;
  const symbol = poVal(poChildren(node).find((c) => poIs(c, 'c:symbol')));
  const named = symbol !== undefined && MARKER_SYMBOLS.has(symbol);
  // §21.2.2.153 — `c:size` is already in points (2–72).
  const sizePt = poIntAttr(
    poChildren(node).find((c) => poIs(c, 'c:size')),
    'val',
  );
  const spPr = poChildren(node).find((c) => poIs(c, 'c:spPr'));
  const fill = chartFillOf(spPr, resolveColor, resolveImage);
  const fillHex = frameFillOf(spPr, resolveColor) ?? (fill ? PICTURE_TONE : undefined);
  const noFill = spPr !== undefined && poChildren(spPr).some((c) => poIs(c, 'a:noFill'));
  const line = lineStyleOf(node, resolveColor);
  const sized = sizePt !== undefined && sizePt > 0;
  if (!named && !sized && !fillHex && !noFill && !line) return undefined;
  return {
    symbol: named ? (symbol as ChartMarkerSymbol) : AUTO_SYMBOLS[index % AUTO_SYMBOLS.length]!,
    ...(sized ? { sizePt } : named ? {} : { sizePt: autoMarkerPt(linePt) }),
    ...(fillHex ? { fillHex } : {}),
    ...withFill(fill),
    ...(noFill ? { noFill } : {}),
    ...(line ? { line } : {}),
    ...withShadow(chartShadowOf(spPr, resolveColor)),
  };
}

function seriesName(ser: PoNode): string | undefined {
  const tx = poChildren(ser).find((c) => poIs(c, 'c:tx'));
  if (!tx) return undefined;
  const direct = poChildren(tx).find((c) => poIs(c, 'c:v'));
  if (direct) return poText(direct) || undefined;
  // A name of several cells is their texts a space apart (our probe x9y).
  const texts = readPts(tx).map((p) => p.v);
  return texts.filter((t) => t !== '').join(' ') || undefined;
}

/**
 * §21.2.2.104 — the plot area's box where the author sized it: `edge` mode,
 * every one of x, y, w and h stated, each a fraction of the chart.
 */
function plotBoxOf(plotArea: PoNode): Chart['plotBox'] {
  const layout = poChildren(plotArea).find((c) => poIs(c, 'c:layout'));
  const manual = layout ? poChildren(layout).find((c) => poIs(c, 'c:manualLayout')) : undefined;
  if (!manual) return undefined;
  const kids = poChildren(manual);
  const val = (tag: string): string | undefined => poVal(kids.find((c) => poIs(c, tag)));
  if (val('c:xMode') !== 'edge' || val('c:yMode') !== 'edge') return undefined;
  const [x, y, w, h] = ['c:x', 'c:y', 'c:w', 'c:h'].map((tag) => Number(val(tag)));
  if (![x, y, w, h].every((v) => v !== undefined && Number.isFinite(v))) return undefined;
  if (w! <= 0 || h! <= 0) return undefined;
  return {
    x: x!,
    y: y!,
    w: w!,
    h: h!,
    ...(val('c:layoutTarget') === 'inner' ? { inner: true } : {}),
  };
}

/**
 * §21.2.2.227 — whether the points of a group's series take each its own turn of
 * the colours, where that is not what its kind does unsaid: `false` for a pie,
 * `true` for another kind, whose group must have one series alone. A chart of
 * Office 2007 leaves the element out of the groups that do not vary, a pie's as
 * well; anywhere else a group without it varies (our probe ch12).
 */
function varyColorsOf(group: PoNode, seriesCount: number, by2007: boolean): boolean | undefined {
  const node = poChildren(group).find((c) => poIs(c, 'c:varyColors'));
  const varies = poToggle(node) ?? (variesPoints(group) && !by2007);
  if (TYPE_OF_TAG[poTag(group) ?? ''] === 'pie') return varies === false ? false : undefined;
  return varies && seriesCount === 1 ? true : undefined;
}

/** Whether a group says if its points vary… */
const saysVaried = (group: PoNode): boolean =>
  poChildren(group).some((c) => poIs(c, 'c:varyColors'));

/** …and whether it may: a stock chart and a surface have no such element. */
const variesPoints = (group: PoNode): boolean =>
  !['c:stockChart', 'c:surfaceChart', 'c:surface3DChart'].includes(poTag(group) ?? '');

/** Whether the points of a group are marks along a line, or a line's or an area's own. */
const variesALine = (group: PoNode): boolean =>
  !['pie', 'bar'].includes(TYPE_OF_TAG[poTag(group) ?? ''] ?? '') && !poIs(group, 'c:bubbleChart');

/** §21.2.2.20 — how a bubble chart sizes its bubbles, what is as Office has it unsaid left out. */
function bubblesOf(group: PoNode): ChartBubbles {
  const part = (tag: string): PoNode | undefined => poChildren(group).find((c) => poIs(c, tag));
  // ST_BubbleScale — whole percents, `"150%"` as well as `150`, and 300 the most.
  const scale = poPercentAttr(part('c:bubbleScale'), 'val', 1);
  return {
    ...(scale !== undefined && scale !== 100
      ? { scalePercent: Math.min(300, Math.max(0, scale)) }
      : {}),
    ...(poVal(part('c:sizeRepresents')) === 'w' ? { byWidth: true } : {}),
    ...(poToggle(part('c:showNegBubbles')) ? { showNegative: true } : {}),
  };
}

const SPLIT_OF: Readonly<Record<string, NonNullable<ChartOfPie['split']>>> = {
  pos: 'position',
  val: 'value',
  percent: 'percent',
  cust: 'custom',
};

/** §21.2.2.126 — the second plot of a pie of pie, or of a bar of pie. */
function ofPieOf(group: PoNode, resolveColor: ColorResolver): ChartOfPie {
  const part = (tag: string): PoNode | undefined => poChildren(group).find((c) => poIs(c, tag));
  const split = SPLIT_OF[poVal(part('c:splitType')) ?? ''];
  const splitAt = Number(poVal(part('c:splitPos')) ?? NaN);
  const custom = part('c:custSplit');
  const size = poPercentAttr(part('c:secondPieSize'), 'val', 1);
  const lines = part('c:serLines');
  return {
    ...(poVal(part('c:ofPieType')) === 'bar' ? { asBar: true } : {}),
    ...(split ? { split } : {}),
    ...(Number.isFinite(splitAt) ? { splitAt } : {}),
    ...(custom
      ? {
          secondPoints: poChildren(custom)
            .filter((c) => poIs(c, 'c:secondPiePt'))
            .map((c) => Number(poVal(c)))
            .filter((idx) => Number.isInteger(idx) && idx >= 0),
        }
      : {}),
    ...(size !== undefined && size !== 75 ? { sizePercent: Math.min(200, Math.max(5, size)) } : {}),
    ...(lines ? { seriesLine: lineStyleOf(lines, resolveColor) ?? {} } : {}),
  };
}

/**
 * §21.2.2.54 `c:dTable` — what of the table is shown; what it does not say is off in a
 * file of Office 2007, and on in any other.
 */
function dataTableOf(
  table: PoNode,
  by2007: boolean,
  auto: ChartLineStyle | undefined,
  own: ChartLineStyle | undefined,
): ChartDataTable {
  const says = (tag: string): boolean =>
    poToggle(poChildren(table).find((c) => poIs(c, tag))) ?? !by2007;
  const line = own?.none ? own : auto || own ? { ...auto, ...own } : undefined;
  return {
    rowRules: says('c:showHorzBorder'),
    columnRules: says('c:showVertBorder'),
    outline: says('c:showOutline'),
    keys: says('c:showKeys'),
    ...(line ? { line } : {}),
  };
}

/**
 * §21.2.2.82 `c:holeSize` — 1 to 90 %, as Office reads it ([MS-OI29500] 2.1.1586). A ring
 * that does not say has none: Excel and Word print a pie (our probes ch13 and chw).
 */
function holeOf(group: PoNode | undefined): Pick<Chart, 'holePercent'> {
  const part = group && poChildren(group).find((c) => poIs(c, 'c:holeSize'));
  if (!part) return { holePercent: 0 };
  const size = poPercentAttr(part, 'val', 1);
  return size === undefined ? {} : { holePercent: Math.min(90, Math.max(1, size)) };
}

/** §21.2.2.61 `c:explosion` — a percentage of the pie's radius, at most 400. */
function explosionOf(owner: PoNode): number | undefined {
  const v = Number(poVal(poChildren(owner).find((c) => poIs(c, 'c:explosion'))));
  return Number.isFinite(v) && v >= 0 ? Math.min(v, 400) : undefined;
}

/** §21.2.2.47 `c:dLbl` — a series' own labels, each with the point it is of. */
function ownLabels(ser: PoNode): Array<{ readonly idx: number; readonly dLbl: PoNode }> {
  const dLbls = poChildren(ser).find((c) => poIs(c, 'c:dLbls'));
  if (!dLbls) return [];
  return poChildren(dLbls)
    .filter((c) => poIs(c, 'c:dLbl'))
    .map((dLbl) => {
      const idx = poChildren(dLbl).find((c) => poIs(c, 'c:idx'));
      return { idx: (idx && poIntAttr(idx, 'val')) ?? 0, dLbl };
    });
}

/** What Office 2013 calls the fields of a data label, and what they print. */
const LABEL_FIELDS: Readonly<Record<string, ChartLabelField>> = {
  VALUE: 'value',
  CATEGORYNAME: 'categoryName',
  SERIESNAME: 'seriesName',
  PERCENTAGE: 'percentage',
  XVALUE: 'xValue',
  YVALUE: 'yValue',
};

/**
 * §21.2.2.49 — the labels the author typed, by point index, and those they
 * deleted, which say nothing. A `<c:dLbl>` with its own `<c:tx><c:rich>` replaces
 * whatever the chart would have computed for that point, and it is the only
 * place that text exists. What it holds of the cells its series names for its
 * labels (`c15:datalabelsRange`) it keeps under a name in brackets, and the text
 * itself beside the series' values: tdf149985.pptx's growth over each year.
 */
function customDataLabels(ser: PoNode): Array<ChartPointLabel> {
  const range = poFindDescendant(ser, 'c15:dlblRangeCache');
  const ofCells = new Map(range ? pointsIn(range).map((p) => [p.idx, p.v]) : []);
  const out: Array<ChartPointLabel> = [];
  for (const { idx, dLbl } of ownLabels(ser)) {
    if (isDeleted(dLbl)) {
      out.push({ idx, text: '' });
      continue;
    }
    const tx = poChildren(dLbl).find((c) => poIs(c, 'c:tx'));
    const rich = tx && poChildren(tx).find((c) => poIs(c, 'c:rich'));
    if (!rich) {
      const cached = tx && readPts(tx)[0]?.v.trim();
      if (cached) out.push({ idx, text: cached });
      continue;
    }
    let text = '';
    const parts: Array<Exclude<ChartPointLabel['parts'], undefined>[number]> = [];
    const say = (words: string): void => {
      text += words;
      const last = parts.at(-1);
      if (typeof last === 'string') parts[parts.length - 1] = last + words;
      else if (words !== '') parts.push(words);
    };
    for (const [k, p] of poChildren(rich)
      .filter((c) => poIs(c, 'a:p'))
      .entries()) {
      if (k > 0) say('\n');
      for (const run of poChildren(p)) {
        if (poIs(run, 'a:br')) say('\n');
        else if (poIs(run, 'a:r')) say(collectAT(run));
        else if (poIs(run, 'a:fld')) {
          const kind = poAttr(run, 'type')?.toUpperCase() ?? '';
          const field = LABEL_FIELDS[kind];
          if (kind === 'CELLRANGE') say(ofCells.get(idx) ?? '');
          else if (field) {
            parts.push({ field });
            text += collectAT(run);
          } else say(collectAT(run));
        }
      }
    }
    const isField = parts.some((part) => typeof part !== 'string');
    // A label of nothing but the cells says nothing where its own is empty.
    if (text.trim() !== '' || range) {
      out.push({ idx, text: text.trim(), ...(isField ? { parts } : {}) });
    }
  }
  return out;
}

/**
 * `c:dPt` — what the points of a series are filled with that are not
 * as the rest of it.
 *
 * @param ser          The series.
 * @param resolveColor Maps a DrawingML colour reference to a 6-hex string.
 * @param seriesHex    The series' own colour, which stands in for a point's
 *                     picture, and for the fill of one that has none.
 * @param isDrawnInLines Whether a point is its stretch of a line, in its outline's colour.
 * @param resolveImage Maps a blip's relationship id to its picture.
 * @returns The points, in the order the series lists them.
 */
function dataPointColors(
  ser: PoNode,
  resolveColor: ColorResolver,
  seriesHex: string | undefined,
  isDrawnInLines: boolean,
  resolveImage?: ChartImageResolver,
): Array<ChartDataPoint> {
  const out: Array<ChartDataPoint> = [];
  for (const dPt of poChildren(ser)) {
    if (!poIs(dPt, 'c:dPt')) continue;
    const idxNode = poChildren(dPt).find((c) => poIs(c, 'c:idx'));
    const idx = idxNode ? (poIntAttr(idxNode, 'val') ?? 0) : 0;
    const spPr = poChildren(dPt).find((c) => poIs(c, 'c:spPr'));
    const fill = areaFillOf(spPr, resolveColor, resolveImage);
    const colorHex =
      fillColorOf(spPr, resolveColor, isDrawnInLines) ??
      (fill ? (seriesHex ?? PICTURE_TONE) : undefined);
    if (colorHex) out.push({ idx, colorHex, ...withFill(fill) });
  }
  return out;
}

/**
 * The BACKGROUND fill of a frame (the chart space, the plot rectangle): its own
 * fill and nothing else. Unlike a series, a frame that states `<a:noFill/>` is
 * not filled in the colour of its own rule — Chart_Plot_BorderLine_Style.docx
 * rules its plot in orange and we painted the whole plot orange. A gradient
 * (§20.1.8.33) and a pattern (§20.1.8.47) are drawn in the one colour nearest
 * them: tdf128207.docx writes its chart in near-white on a dark gradient, and
 * without the gradient on nothing.
 *
 * @param spPr         The frame's `c:spPr`, or `undefined`.
 * @param resolveColor Maps a DrawingML colour reference to 6-hex.
 * @returns The fill colour, or `undefined` when the frame states none.
 */
function frameFillOf(spPr: PoNode | undefined, resolveColor: ColorResolver): string | undefined {
  if (!spPr) return undefined;
  for (const fill of poChildren(spPr)) {
    if (poIs(fill, 'a:solidFill')) return colorFromSolidFill(fill, resolveColor);
    const part = (tag: string): PoNode | undefined => poChildren(fill).find((c) => poIs(c, tag));
    if (poIs(fill, 'a:gradFill')) {
      const stops = poChildren(part('a:gsLst')).flatMap((stop) => {
        const colorHex = colorFromSolidFill(stop, resolveColor);
        const at = Number(poAttr(stop, 'pos') ?? NaN) / 100_000;
        return colorHex && at >= 0 && at <= 1 ? [{ at, colorHex }] : [];
      });
      return meanOfStops(stops);
    }
    if (poIs(fill, 'a:pattFill')) {
      const colorOf = (tag: string): string | undefined => {
        const node = part(tag);
        return node && colorFromSolidFill(node, resolveColor);
      };
      const ink = colorOf('a:fgClr');
      const ground = colorOf('a:bgClr') ?? 'FFFFFF';
      return ink && blendHex(ink, ground, patternCoverage(poAttr(fill, 'prst')));
    }
  }
  return undefined;
}

// Series colour from a c:spPr: the fill (direct a:solidFill, used by bars/pie)
// or, failing that, of a line its outline (a:ln/a:solidFill). A bar, a slice or an
// area that states its outline alone has its own colour still inside it.
function fillColorOf(
  spPr: PoNode | undefined,
  resolveColor: ColorResolver,
  isDrawnInLines: boolean,
): string | undefined {
  if (!spPr) return undefined;
  const directFill = poChildren(spPr).find((c) => poIs(c, 'a:solidFill'));
  const fromFill = directFill ? colorFromSolidFill(directFill, resolveColor) : undefined;
  if (fromFill) return fromFill;
  // §20.1.8.33 a:gradFill — a series filled with a gradient still has a colour;
  // the scene model carries one per series, so take the first stop. Falling
  // through to the outline instead painted 123233_charts.xlsx's five gradient
  // bars in the black of their own hairline.
  const grad = poChildren(spPr).find((c) => poIs(c, 'a:gradFill'));
  const firstStop = grad
    ? poChildren(grad)
        .filter((c) => poIs(c, 'a:gsLst'))
        .flatMap((lst) => poChildren(lst))
        .find((gs) => poIs(gs, 'a:gs'))
    : undefined;
  const fromGrad = firstStop ? colorFromSolidFill(firstStop, resolveColor) : undefined;
  return (
    fromGrad ??
    frameFillOf(spPr, resolveColor) ??
    (isDrawnInLines
      ? frameFillOf(
          poChildren(spPr).find((c) => poIs(c, 'a:ln')),
          resolveColor,
        )
      : undefined)
  );
}

/**
 * §21.2.2.216 — how far an axis' labels are turned, as their `a:bodyPr` says:
 * `@rot` clockwise in 60000ths of a degree, or `@vert`. Office writes an angle
 * it is to choose itself as −1000°, which is none.
 *
 * @param ax The axis.
 * @returns Degrees counter-clockwise, or `undefined` where they are not said.
 */
function labelAngleOf(ax: PoNode | undefined): number | undefined {
  return bodyAngleOf(poChildren(ax).find((c) => poIs(c, 'c:txPr')));
}

/** How far the text of a `c:txPr` or a `c:rich` is turned. */
function bodyAngleOf(text: PoNode | undefined): number | undefined {
  const body = poChildren(text).find((c) => poIs(c, 'a:bodyPr'));
  if (!body) return undefined;
  const vert = poAttr(body, 'vert');
  if (vert === 'vert270') return 90;
  if (vert === 'vert' || vert === 'eaVert') return -90;
  const rot = poAttr(body, 'rot');
  const deg = rot === undefined ? NaN : -Number(rot) / 60_000;
  return Math.abs(deg) <= 90 ? deg + 0 : undefined;
}

/** §21.2.2.208 `c:tickLblSkip` — every how manieth category an axis labels, where it says. */
function labelStepOf(ax: PoNode | undefined): number | undefined {
  const step = Number(poVal(poChildren(ax).find((c) => poIs(c, 'c:tickLblSkip'))) ?? NaN);
  return Number.isInteger(step) && step >= 1 ? step : undefined;
}

/** What stands in for a picture where there is only room for a colour, and the chart names none. */
const PICTURE_TONE = 'BFBFBF';

/** {@link chartFillOf} of a series or a point, whose `a:noFill` leaves it unfilled. */
function areaFillOf(
  spPr: PoNode | undefined,
  resolveColor: ColorResolver,
  resolveImage: ChartImageResolver | undefined,
): ShapeFill | undefined {
  if (poChildren(spPr).some((c) => poIs(c, 'a:noFill'))) return { kind: 'none' };
  return chartFillOf(spPr, resolveColor, resolveImage);
}

/** `{ [key]: fill }`, or nothing where there is none. */
const withFillOf = <TKey extends string>(
  key: TKey,
  fill: ShapeFill | undefined,
): { [P in TKey]?: ShapeFill } => (fill ? { [key]: fill } : {}) as { [P in TKey]?: ShapeFill };

/** The colour elements a chart's fill names a colour by (§20.1.2.3). */
const CHART_COLOR_NODES = ['a:srgbClr', 'a:schemeClr', 'a:sysClr', 'a:prstClr'] as const;

function colorFromSolidFill(solid: PoNode, resolveColor: ColorResolver): string | undefined {
  for (const c of poChildren(solid)) {
    // …a system or a preset colour as much as a scheme or an RGB one: Excel
    // 2007 and 2010 outline a chart in `<a:sysClr val="windowText">`, and
    // skipped, dataValidationTableRange.xlsx lost the black frame round its
    // chart and round its plot.
    if (!CHART_COLOR_NODES.some((name) => poIs(c, name))) continue;
    if (!poAttr(c, 'val')) continue;
    // Chart semantics: stop at the first colour node, even when the resolver
    // does not know the colour (the word drawing-parser continues instead).
    return resolveColorNode(c, resolveColor);
  }
  return undefined;
}

// Concatenate every a:t run beneath a node (a c:title or rich-text body).
function collectAT(node: PoNode): string {
  let text = '';
  const walk = (n: PoNode): void => {
    for (const c of poChildren(n)) {
      if (poIs(c, 'a:t')) text += poText(c);
      else walk(c);
    }
  };
  walk(node);
  return text;
}

/**
 * §21.2.2.213 `c:title` — the chart's title, authored or generated.
 *
 * `c:tx` is OPTIONAL: a `<c:title>` with none asks the application to make the
 * title up, and §21.2.2.10's `c:autoTitleDeleted val="0"` says that generated
 * title has not been removed. Excel and LibreOffice agree on the rule — one
 * series means the series' name, anything else the placeholder "Chart Title" —
 * and reading only the `a:t` runs gave 56557.xlsx a blank page where the
 * reference draws its title. Eleven chart parts across eight corpus files are
 * written this way.
 *
 * The placeholder is an application string and therefore a locale: this file
 * was authored in Swedish, where Excel prints "Diagramrubrik". English is what
 * both references print here, and what we have to pick.
 *
 * Without a `c:title` a chart of one series that has a name is called by it all the
 * same, unless that title is deleted; one that says nothing of it is so, but in a file
 * of Office 2007 (our probe ch13).
 *
 * @param chart        The `c:chart` element.
 * @param series       The chart's series, for the single-series case.
 * @param by2007       Whether Office 2007 wrote the file.
 * @param isFirstAlone Whether the chart shows the first of its series alone, as a pie does.
 * @returns The title's text and whether it is made up; nothing when there is no title to draw.
 */
function chartTitle(
  chart: PoNode,
  series: ReadonlyArray<{ name?: string }>,
  by2007: boolean,
  isFirstAlone: boolean,
): { readonly title?: string; readonly isMadeUp?: boolean } {
  const node = poChildren(chart).find((c) => poIs(c, 'c:title'));
  const deleted = poToggle(poChildren(chart).find((c) => poIs(c, 'c:autoTitleDeleted')));
  if (!node) {
    const name = series.length === 1 || isFirstAlone ? series[0]?.name : undefined;
    return name !== undefined && !(deleted ?? !by2007) ? { title: name, isMadeUp: true } : {};
  }
  const authored = collectAT(node) || cachedTitleText(node);
  if (authored) return { title: authored };
  if (deleted === true) return {};
  const title = (series.length === 1 ? series[0]?.name : undefined) ?? 'Chart Title';
  return { title, isMadeUp: true };
}

/**
 * §21.2.2.215 — a title the author gave as a FORMULA: `c:tx/c:strRef` with the
 * text in its `c:strCache`, and not one `a:t` run anywhere. Read for rich text
 * alone, such a title came out as the generated placeholder —
 * chartTitle_withTitleFormula.xlsx printed "Chart Title" where both references
 * print "Formula Title from Excel 2016".
 *
 * @param title The `c:title` node.
 * @returns The cached text, or undefined when the title carries no cache.
 */
function cachedTitleText(title: PoNode): string | undefined {
  const tx = poChildren(title).find((c) => poIs(c, 'c:tx'));
  const ref = tx ? poChildren(tx).find((c) => poIs(c, 'c:strRef')) : undefined;
  if (!ref) return undefined;
  const cached = denseStrings(ref, MOST_CHART_POINTS).filter((t) => t.length > 0);
  return cached.length > 0 ? cached.join(' ') : undefined;
}

// c:catAx / c:valAx → c:title text.
//
// Like the chart's own title (§21.2.2.213), an axis title element with no
// `c:tx` asks the reader to generate one; Excel and LibreOffice both write the
// placeholder "Axis Title". 57362.xlsx leaves both of its value axes that way
// and we drew neither.
function axisTitle(plotArea: PoNode, axTag: string): string | undefined {
  return axisTitleOf(poChildren(plotArea).find((c) => poIs(c, axTag)));
}

/** An axis node's own `c:title`. */
const titleOf = (ax: PoNode | undefined): PoNode | undefined =>
  ax && poChildren(ax).find((c) => poIs(c, 'c:title'));

/** One part's place, under its name, where it states one. */
const withPlace = (
  part: keyof ChartPlacements,
  place: ChartTitlePlacement | undefined,
): ChartPlacements => (place ? { [part]: place } : {});

/** …and its text. */
function axisTitleOf(ax: PoNode | undefined): string | undefined {
  const title = titleOf(ax);
  if (!title) return undefined;
  return collectAT(title) || cachedTitleText(title) || 'Axis Title';
}

/**
 * §21.2.2.121 `c:numFmt` on the value axis — the number format its tick labels
 * and the chart's data labels are drawn in. It is the same code grammar cells
 * use (§18.8.31), so a currency axis reads as currency: without it a monthly
 * budget's axis ran 0/1000/2000 where every other reader shows $0/$1,000/$2,000.
 *
 * `sourceLinked="1"` means "whatever the source cells use", which the chart part
 * does not carry — those keep the plain numeric render.
 */
// §21.2.2.157 c:valAx/c:scaling/c:min|c:max — an axis end the author fixed.
/** §21.2.2.134 `c:scaling/c:orientation` — `minMax` (the default) or `maxMin`. */
/**
 * §21.2.2.33/§21.2.2.34 — where an axis crosses the one it is drawn against:
 * `crossesAt` a value, or `crosses` at that axis's minimum or maximum.
 * undefined for `autoZero`, the default.
 */
function axisCrossing(ax: PoNode | undefined): 'min' | 'max' | number | undefined {
  if (!ax) return undefined;
  const at = poChildren(ax).find((c) => poIs(c, 'c:crossesAt'));
  const value = at ? Number(poAttr(at, 'val')) : Number.NaN;
  if (Number.isFinite(value)) return value;
  const crosses = poVal(poChildren(ax).find((c) => poIs(c, 'c:crosses')));
  return crosses === 'min' || crosses === 'max' ? crosses : undefined;
}

const CATEGORY_AXES: ReadonlySet<string> = new Set(['c:catAx', 'c:dateAx']);

/** Where the secondary value axis and its labels stand, where not at the far end and beside it. */
function crossingOfSecond(
  ax: PoNode,
): Pick<Chart, 'secondaryValAxisCrosses' | 'secondaryValTickLabelPos'> {
  const crosses = axisCrossing(ax) ?? 'autoZero';
  const labels = tickLabelPosOf(ax);
  return {
    ...(crosses !== 'max' ? { secondaryValAxisCrosses: crosses } : {}),
    ...(labels ? { secondaryValTickLabelPos: labels } : {}),
  };
}

/** §21.2.2.207 `c:tickLblPos` — where an axis' labels stand, but for `nextTo`. */
function tickLabelPosOf(ax: PoNode | undefined): 'low' | 'high' | 'none' | undefined {
  const at = ax ? poVal(poChildren(ax).find((c) => poIs(c, 'c:tickLblPos'))) : undefined;
  return at === 'low' || at === 'high' || at === 'none' ? at : undefined;
}

/**
 * What an axis draws at its units. An axis that names no marks has them across
 * it, major and minor both, the schema's default and what Excel for Mac prints
 * (our probe x9i).
 *
 * @param ax           The axis.
 * @param resolveColor Maps a DrawingML colour reference to 6-hex.
 * @param minorRule    The rule its minor gridlines take where they state none.
 * @param isShown      Whether the axis is drawn: a deleted one is its gridlines alone.
 */
function axisMarksOf(
  ax: PoNode | undefined,
  resolveColor: ColorResolver,
  minorRule: ChartLineStyle | undefined,
  by2007: boolean,
  isShown: boolean,
): ChartAxisMarks | undefined {
  if (!ax) return undefined;
  const kids = poChildren(ax);
  const valOf = (tag: string): string | undefined => poVal(kids.find((c) => poIs(c, tag)));
  const side = (tag: string, in2007: string): ChartTickMark | undefined => {
    const v = valOf(tag) ?? (by2007 ? in2007 : 'cross');
    return v === 'in' || v === 'out' || v === 'cross' ? v : undefined;
  };
  const above = (least: number, tag: string): number | undefined => {
    const v = Number(valOf(tag));
    return Number.isFinite(v) && v > least ? v : undefined;
  };
  const major = isShown ? side('c:majorTickMark', 'out') : undefined;
  const minor = isShown ? side('c:minorTickMark', 'none') : undefined;
  const minorUnit = above(0, 'c:minorUnit');
  const markSkip = above(1, 'c:tickMarkSkip');
  const grid = kids.find((c) => poIs(c, 'c:minorGridlines'));
  const line = grid && { ...minorRule, ...lineStyleOf(grid, resolveColor) };
  const marks: ChartAxisMarks = {
    ...(major ? { major } : {}),
    ...(minor ? { minor } : {}),
    ...(minorUnit !== undefined ? { minorUnit } : {}),
    ...(line && !line.none ? { minorGridLine: line } : {}),
    ...(markSkip !== undefined ? { markSkip: Math.round(markSkip) } : {}),
  };
  return Object.keys(marks).length > 0 ? marks : undefined;
}

function axisOrientation(ax: PoNode | undefined): string | undefined {
  const scaling = ax ? poChildren(ax).find((c) => poIs(c, 'c:scaling')) : undefined;
  return scaling ? poVal(poChildren(scaling).find((c) => poIs(c, 'c:orientation'))) : undefined;
}

/** §21.2.2.103 `c:valAx/c:majorUnit` — a positive step, or undefined for "auto". */
function majorUnitOfAxis(ax: PoNode | undefined): number | undefined {
  const node = ax ? poChildren(ax).find((c) => poIs(c, 'c:majorUnit')) : undefined;
  const v = node ? Number(poAttr(node, 'val')) : Number.NaN;
  return Number.isFinite(v) && v > 0 ? v : undefined;
}

function axisScalingOf(
  ax: PoNode | undefined,
  tag: 'c:min' | 'c:max' | 'c:logBase',
): number | undefined {
  const scaling = ax ? poChildren(ax).find((c) => poIs(c, 'c:scaling')) : undefined;
  const node = scaling ? poChildren(scaling).find((c) => poIs(c, tag)) : undefined;
  const v = node ? Number(poAttr(node, 'val')) : Number.NaN;
  return Number.isFinite(v) ? v : undefined;
}

/** §21.2.2.98 `c:scaling/c:logBase` — the base of a logarithmic axis, 2 to 1000 (§21.2.3.25). */
function logBaseOf(ax: PoNode | undefined): number | undefined {
  const base = axisScalingOf(ax, 'c:logBase');
  return base !== undefined && base >= 2 && base <= 1000 ? base : undefined;
}

/**
 * §21.2.2.196 `c:spPr/a:ln` — an axis's (or a series') own rule.
 * `<a:ln><a:noFill/>` means it draws nothing, which is not the same as having
 * no `c:spPr` at all: the first hides the line, the second leaves it to the
 * renderer's default.
 *
 * @param owner        The `c:catAx` / `c:valAx` / `c:majorGridlines` / `c:ser`
 *                     node.
 * @param resolveColor Maps a DrawingML colour reference to 6 hex digits.
 * @returns The rule, or undefined when the node says nothing about it.
 */
const DASHES = new Set<string>([
  'solid',
  'dot',
  'dash',
  'dashDot',
  'lgDash',
  'lgDashDot',
  'lgDashDotDot',
  'sysDash',
  'sysDot',
  'sysDashDot',
  'sysDashDotDot',
]);

/** A 3-D chart's wall or floor: what its `c:spPr` fills and rules it with. */
function surfaceOf(
  node: PoNode | undefined,
  resolveColor: ColorResolver,
  resolveImage?: ChartImageResolver,
): ChartSurface | undefined {
  const spPr = node ? poChildren(node).find((c) => poIs(c, 'c:spPr')) : undefined;
  if (!spPr) return undefined;
  const fillHex = frameFillOf(spPr, resolveColor);
  const line = lineStyleOf(node, resolveColor);
  const fill = chartFillOf(spPr, resolveColor, resolveImage);
  return { ...(fillHex ? { fillHex } : {}), ...withFill(fill), ...(line ? { line } : {}) };
}

/** What a title or a legend stands on: nothing, unless its `c:spPr` paints something. */
function boxOf(
  node: PoNode | undefined,
  resolveColor: ColorResolver,
  resolveImage?: ChartImageResolver,
): ChartBox | undefined {
  const box = surfaceOf(node, resolveColor, resolveImage);
  if (!box || !(box.fillHex || (box.fill && box.fill.kind !== 'none') || box.line?.colorHex)) {
    return undefined;
  }
  const spPr = poChildren(node).find((c) => poIs(c, 'c:spPr'));
  return { ...box, ...withShadow(chartShadowOf(spPr, resolveColor)) };
}

/** §21.2.2.132 — whether a title or a legend says it lies over the plot. */
const overlayOf = (node: PoNode | undefined): boolean | undefined =>
  poToggle(node && poChildren(node).find((c) => poIs(c, 'c:overlay')));

/** §21.2.2.94 — the entries of a legend that are deleted, or set in a face of their own. */
function legendEntriesOf(
  legend: PoNode | undefined,
  styleOf: (entry: PoNode) => ChartTextStyle | undefined,
): ReadonlyArray<ChartLegendEntry> {
  return (legend ? poChildren(legend) : []).flatMap((entry): ReadonlyArray<ChartLegendEntry> => {
    if (!poIs(entry, 'c:legendEntry')) return [];
    const own = (tag: string): PoNode | undefined => poChildren(entry).find((c) => poIs(c, tag));
    const at = own('c:idx');
    const idx = at && poIntAttr(at, 'val');
    if (idx === undefined) return [];
    const deleted = own('c:delete');
    if (deleted && poToggle(deleted) === true) return [{ idx, deleted: true }];
    const text = styleOf(entry);
    return text ? [{ idx, text }] : [];
  });
}

/** §21.2.2.204, §21.2.2.203 — what a surface chart says beyond its series. */
function surfaceSheetOf(
  group: PoNode,
  view: ChartView3D,
  resolveColor: ColorResolver,
): ChartSurfaceSheet {
  const own = (owner: PoNode | undefined, tag: string): PoNode | undefined =>
    owner && poChildren(owner).find((c) => poIs(c, tag));
  const bands = poChildren(own(group, 'c:bandFmts'))
    .filter((c) => poIs(c, 'c:bandFmt'))
    .flatMap((node): Array<ChartBand> => {
      const idx = Number(poVal(own(node, 'c:idx')) ?? NaN);
      if (!Number.isInteger(idx) || idx < 0) return [];
      const spPr = own(node, 'c:spPr');
      const fillHex = frameFillOf(spPr, resolveColor);
      const line = lineOfShape(spPr, resolveColor);
      return [{ idx, ...(fillHex ? { fillHex } : {}), ...(line ? { line } : {}) }];
    });
  // The contour form is seen from above, square on and from afar, which is the
  // view Office writes with it: whatever a view says there is not looked at.
  return {
    ...(poIs(group, 'c:surface3DChart') ? { view } : {}),
    ...(poToggle(own(group, 'c:wireframe')) === true ? { wireframe: true as const } : {}),
    ...(bands.length > 0 ? { bands } : {}),
  };
}

/** §21.2.2.228 `c:hPercent` — how high a 3-D chart's box is, of its width, as far as Office lets one be; unsaid, as its room. */
const heightOf = (percent: number): Pick<ChartView3D, 'heightPercent'> =>
  Number.isFinite(percent) ? { heightPercent: Math.min(500, Math.max(5, percent)) } : {};

/** §21.2.2.175 `c:serAx` — what a chart says of the axis its series stand along. */
function seriesAxisOf(
  ax: PoNode | undefined,
  resolveColor: ColorResolver,
  autoRule: ChartLineStyle | undefined,
  by2007: boolean,
  isShown: boolean,
): ChartSeriesAxis | undefined {
  if (!ax) return undefined;
  // A rule that states no colour or no width takes the automatic one's.
  const ruled = (style: ChartLineStyle | undefined): ChartLineStyle | undefined =>
    style?.none || !autoRule ? style : { ...autoRule, ...style };
  const titled = poChildren(ax).find((c) => poIs(c, 'c:title'));
  const title = titled ? collectAT(titled) || 'Axis Title' : undefined;
  const tickLabelPos = tickLabelPosOf(ax);
  const labelStep = labelStepOf(ax);
  const line = ruled(lineStyleOf(ax, resolveColor));
  const marks = axisMarksOf(ax, resolveColor, undefined, by2007, isShown);
  const grid = poChildren(ax).some((c) => poIs(c, 'c:majorGridlines'));
  return {
    ...(isShown ? {} : { deleted: true as const }),
    ...(axisOrientation(ax) === 'maxMin' ? { reversed: true as const } : {}),
    ...(title ? { title } : {}),
    ...(tickLabelPos ? { tickLabelPos } : {}),
    ...(labelStep !== undefined ? { labelStep } : {}),
    ...(line ? { line } : {}),
    ...(marks?.major ? { majorMark: marks.major } : {}),
    ...(grid ? { gridLine: ruled(gridlinesOf(ax, resolveColor)) ?? {} } : {}),
  };
}

/** §21.2.2.40 `c:delete`, as an axis or a data label states it. */
const deletedBy = (owner: PoNode | undefined): boolean | undefined =>
  poToggle(owner && poChildren(owner).find((c) => poIs(c, 'c:delete')));

/** …whether it says that it is deleted. */
const isDeleted = (owner: PoNode | undefined): boolean => deletedBy(owner) === true;

/** …and an axis, that is deleted where it does not say, but in a file of Office 2007. */
const isAxisDeleted = (ax: PoNode | undefined, by2007: boolean): boolean =>
  ax !== undefined && (deletedBy(ax) ?? !by2007);

/**
 * §21.2.2.100 — an axis's major gridlines: their rule, the default one where
 * they state none (undefined), and none at all where the axis has none.
 */
function gridlinesOf(
  ax: PoNode | undefined,
  resolveColor: ColorResolver,
): ChartLineStyle | undefined {
  const grid = ax ? poChildren(ax).find((c) => poIs(c, 'c:majorGridlines')) : undefined;
  return grid ? lineStyleOf(grid, resolveColor) : { none: true };
}

function lineStyleOf(
  owner: PoNode | undefined,
  resolveColor: ColorResolver,
): ChartLineStyle | undefined {
  return lineOfShape(
    owner ? poChildren(owner).find((c) => poIs(c, 'c:spPr')) : undefined,
    resolveColor,
  );
}

function lineOfShape(
  spPr: PoNode | undefined,
  resolveColor: ColorResolver,
): ChartLineStyle | undefined {
  const ln = spPr ? poChildren(spPr).find((c) => poIs(c, 'a:ln')) : undefined;
  if (!ln) return undefined;
  if (poChildren(ln).some((c) => poIs(c, 'a:noFill'))) return { none: true };
  const solid = poChildren(ln).find((c) => poIs(c, 'a:solidFill'));
  // A line in a colour of no opacity is one nobody sees: 64450.xlsx states its
  // minor gridlines so.
  const clear = (c: PoNode): boolean => poIs(c, 'a:alpha') && parseFloat(poVal(c) ?? '') === 0;
  if (solid && poChildren(solid).some((c) => poChildren(c).some(clear))) return { none: true };
  const colorHex = frameFillOf(ln, resolveColor);
  // §20.1.2.1 `w` is in EMU; 12 700 to the point.
  const emu = Number(poAttr(ln, 'w'));
  const widthPt = Number.isFinite(emu) && emu > 0 ? emu / 12700 : undefined;
  // §20.1.10.49 — a preset dash on the rule; Chart_BorderLine_Style.docx
  // outlines each of its bars in a different one.
  const prst = poChildren(ln).find((c) => poIs(c, 'a:prstDash'));
  const dashVal = prst ? poAttr(prst, 'val') : undefined;
  const dash = dashVal !== undefined && DASHES.has(dashVal) ? (dashVal as ShapeDash) : undefined;
  if (!colorHex && widthPt === undefined && !dash) return undefined;
  return {
    ...(colorHex ? { colorHex } : {}),
    ...(widthPt !== undefined ? { widthPt } : {}),
    ...(dash ? { dash } : {}),
  };
}

/** What a shape properties element (`spPr`) on its own states of a fill and a line. */
export interface ShapeProperties {
  readonly fillHex?: string;
  /** …and what more it is than that colour: a gradient, or a colour one sees through. */
  readonly fill?: ShapeFill;
  /** `<a:noFill/>`: nothing is filled. */
  readonly noFill?: boolean;
  readonly line?: ChartLineStyle;
}

/**
 * Read a shape properties element that stands as a document of its own, as
 * Excel keeps a chart part's in the ShapePropsStream records of an `.xls`.
 *
 * @param xml          The XML, UTF-8.
 * @param resolveColor Maps a DrawingML colour reference to a 6-hex string.
 * @returns The fill and the line it states, each absent where it does not.
 */
export function parseShapeProperties(
  xml: Uint8Array,
  resolveColor: ColorResolver,
): ShapeProperties {
  const tree = parser.parse(decoder.decode(xml)) as Array<PoNode>;
  const spPr = tree.find((c) => poTag(c)?.endsWith(':spPr') === true);
  if (!spPr) return {};
  const fillHex = frameFillOf(spPr, resolveColor);
  const line = lineOfShape(spPr, resolveColor);
  return {
    ...(fillHex ? { fillHex } : {}),
    ...withFill(chartFillOf(spPr, resolveColor)),
    ...(poChildren(spPr).some((c) => poIs(c, 'a:noFill')) ? { noFill: true } : {}),
    ...(line ? { line } : {}),
  };
}

/**
 * @param ax     The axis.
 * @param source The format of the values it measures, which an axis linked to
 *               its source writes in — as one with no `c:numFmt` is: Excel for
 *               Mac runs our probe x9y's axis over currency cells in dollars.
 * @returns The code, or undefined for General.
 */
function formatCodeOf(ax: PoNode | undefined, source?: string): string | undefined {
  if (!ax) return undefined;
  const numFmt = poChildren(ax).find((c) => poIs(c, 'c:numFmt'));
  const code = ownFormatOf(ax) ?? source ?? (numFmt && poAttr(numFmt, 'formatCode'));
  return code === undefined || isGeneral(code) ? undefined : code;
}

/** The format an axis states over its cells' own: one linked to its source, or with none, has none. */
function ownFormatOf(ax: PoNode | undefined): string | undefined {
  const numFmt = poChildren(ax).find((c) => poIs(c, 'c:numFmt'));
  return numFmt && !isLinked(ax) ? poAttr(numFmt, 'formatCode') : undefined;
}

/** §21.2.2.121 — whether an axis says that its number format is its cells'. */
const isLinked = (ax: PoNode | undefined): boolean =>
  ['1', 'true'].includes(
    poAttr(
      poChildren(ax).find((c) => poIs(c, 'c:numFmt')),
      'sourceLinked',
    ) ?? '',
  );

const isGeneral = (code: string): boolean => /^(?:general)?$/i.test(code.trim());

/**
 * The formats of the cells a series' numbers came from, as its cache keeps them
 * (`c:formatCode`, and a `c:pt`'s own): what its data labels are written in
 * where they state none.
 */
function cachedFormats(
  container: PoNode | undefined,
  length: number,
): Pick<ChartSeries, 'numberFormat' | 'pointNumberFormats'> {
  const cache = container ? pointSource(container) : undefined;
  const code = cache ? poChildren(cache).find((c) => poIs(c, 'c:formatCode')) : undefined;
  if (!cache || !code) return {};
  const numberFormat = poText(code) || 'General';
  const own = poChildren(cache).flatMap((pt) => {
    const formatCode = poIs(pt, 'c:pt') ? poAttr(pt, 'formatCode') : undefined;
    const idx = poIntAttr(pt, 'idx') ?? 0;
    return formatCode && idx < length ? [{ idx, formatCode }] : [];
  });
  return { numberFormat, ...(own.length > 0 ? { pointNumberFormats: own } : {}) };
}

// A c:dLbls with <c:showVal val="1"/> — group-level or on any series.
function dLblsShowVal(dLbls: PoNode | undefined, by2007: boolean): boolean {
  if (!dLbls || isDeleted(dLbls)) return false;
  const v = poVal(poChildren(dLbls).find((c) => poIs(c, 'c:showVal')));
  return v === undefined ? !by2007 : v === '1' || v === 'true';
}

/** §21.2.2.49 — an element's own `c:dLbls`. */
const labelsNode = (owner: PoNode | undefined): PoNode | undefined =>
  owner && poChildren(owner).find((c) => poIs(c, 'c:dLbls'));

/**
 * §21.2.2.49 — what a series' data labels show: its group's `c:dLbls` with its
 * own over it. `c:delete` shows nothing; one with no `c:dLbls` anywhere has no
 * labels, which is not one that shows its percentages — Excel prints nothing on
 * such a pie.
 *
 * @param group The chart group (`c:pieChart`, …).
 * @param ser   The series.
 * @returns The switches, or undefined for a series without data labels.
 */
function dataLabelsOf(
  group: PoNode | undefined,
  ser: PoNode | undefined,
  resolveColor: ColorResolver,
  by2007: boolean,
): ChartDataLabels | undefined {
  const groupLabels = labelsNode(group);
  const seriesLabels = labelsNode(ser);
  if (!groupLabels && !seriesLabels) return undefined;
  return sayingLess({
    ...shownBy(groupLabels, resolveColor, by2007),
    ...shownBy(seriesLabels, resolveColor, by2007),
  });
}

/** Labels without what most charts say of theirs: no bubble's size, no key, not turned. */
function sayingLess({
  showBubbleSize,
  showLegendKey,
  angleDeg,
  ...labels
}: ChartDataLabels): ChartDataLabels {
  return {
    ...labels,
    ...(showBubbleSize ? { showBubbleSize } : {}),
    ...(showLegendKey ? { showLegendKey } : {}),
    ...(angleDeg ? { angleDeg } : {}),
  };
}

/**
 * What one `c:dLbls` or `c:dLbl` says its labels show. A part it does not name is
 * shown, but in a chart of Office 2007 (our probe ch12).
 */
function shownBy(
  dLbls: PoNode | undefined,
  resolveColor: ColorResolver,
  by2007: boolean,
): ChartDataLabels {
  if (!dLbls) return {};
  const kids = poChildren(dLbls);
  if (isDeleted(dLbls)) return NO_LABELS;
  const flag = (tag: string): Partial<Record<string, boolean>> => {
    const v = poVal(kids.find((c) => poIs(c, tag)));
    return v === undefined ? {} : { [tag.slice(2)]: v === '1' || v === 'true' };
  };
  const part = (tag: string): Partial<Record<string, boolean>> => {
    const said = flag(tag);
    return by2007 || Object.keys(said).length > 0 ? said : { [tag.slice(2)]: true };
  };
  const separatorNode = kids.find((c) => poIs(c, 'c:separator'));
  const numFmt = kids.find((c) => poIs(c, 'c:numFmt'));
  const code = numFmt ? poAttr(numFmt, 'formatCode') : undefined;
  const linked = numFmt ? poAttr(numFmt, 'sourceLinked') : undefined;
  const position = labelPosition(kids);
  // A pie's lines are the standard's; every other chart's came with Office
  // 2013, which keeps them apart and `c:showLeaderLines` at 0 beside them.
  const ext = kids.find((c) => poIs(c, 'c:extLst'));
  const newer = poToggle(poFindDescendant(ext, 'c15:showLeaderLines'));
  const lines =
    poFindDescendant(ext, 'c15:leaderLines') ?? kids.find((c) => poIs(c, 'c:leaderLines'));
  const leaderLine = lineStyleOf(lines, resolveColor);
  const angleDeg = labelAngleOf(dLbls);
  return {
    ...part('c:showVal'),
    ...part('c:showCatName'),
    ...part('c:showSerName'),
    ...part('c:showPercent'),
    ...part('c:showLegendKey'),
    ...flag('c:showBubbleSize'),
    ...flag('c:showLeaderLines'),
    ...(newer ? { showLeaderLines: true } : {}),
    ...(leaderLine ? { leaderLine } : {}),
    ...(position ? { position } : {}),
    ...(angleDeg !== undefined ? { angleDeg } : {}),
    ...(separatorNode ? { separator: poText(separatorNode) } : {}),
    ...(code && code.trim() !== '' && linked !== '1' && linked !== 'true'
      ? { numberFormat: code }
      : {}),
  };
}

/**
 * §21.2.2.47 — the labels of a series that show other than the rest of it. One
 * with words of its own is not among them, but where it is turned another way or
 * has another key: those are what it shows.
 */
function pointDataLabels(
  ser: PoNode,
  shown: ChartDataLabels | undefined,
  resolveColor: ColorResolver,
  by2007: boolean,
): NonNullable<ChartSeries['pointDataLabels']> {
  const typed = new Set(customDataLabels(ser).map((label) => label.idx));
  const words = (l: ChartDataLabels): string =>
    JSON.stringify([
      ...[l.showSerName, l.showCatName, l.showVal, l.showPercent, l.showBubbleSize].map(Boolean),
      l.showLegendKey === true,
      l.separator,
      l.numberFormat,
      l.angleDeg,
    ]);
  const rest = { ...NO_LABELS, ...shown };
  return ownLabels(ser).flatMap(({ idx, dLbl }) => {
    if (typed.has(idx)) {
      const own = shownBy(dLbl, resolveColor, by2007);
      const showLegendKey = own.showLegendKey ?? rest.showLegendKey === true;
      const angleDeg =
        bodyAngleOf(poFindDescendant(dLbl, 'c:rich')) ?? own.angleDeg ?? rest.angleDeg ?? 0;
      const isSame =
        angleDeg === (rest.angleDeg ?? 0) && showLegendKey === (rest.showLegendKey === true);
      return isSame ? [] : [{ ...sayingLess({ ...rest, angleDeg, showLegendKey }), idx }];
    }
    const own = sayingLess({ ...rest, ...shownBy(dLbl, resolveColor, by2007) });
    return words(own) === words(rest) ? [] : [{ ...own, idx }];
  });
}

/** The labels of a series that has none. */
const NO_LABELS: ChartDataLabels = {
  showVal: false,
  showCatName: false,
  showSerName: false,
  showPercent: false,
};

const LABEL_POSITIONS: ReadonlySet<string> = new Set([
  'bestFit',
  'b',
  'ctr',
  'inBase',
  'inEnd',
  'l',
  'outEnd',
  'r',
  't',
]);

/** §21.2.2.48 — a label's `c:dLblPos` among its siblings, when it states one. */
function labelPosition(kids: ReadonlyArray<PoNode>): ChartLabelPosition | undefined {
  const v = poVal(kids.find((c) => poIs(c, 'c:dLblPos')));
  return v !== undefined && LABEL_POSITIONS.has(v) ? (v as ChartLabelPosition) : undefined;
}

/**
 * §21.2.2.47 — where each point's own label stands, for the points that say:
 * their `c:dLblPos`, and the `c:manualLayout` an author dragged them to
 * (45544.xlsx sets every one of its slices' names out by hand).
 */
function labelPlacements(ser: PoNode): NonNullable<ChartSeries['pointLabelPlacements']> {
  return ownLabels(ser).flatMap(({ idx, dLbl }) => {
    const position = labelPosition(poChildren(dLbl));
    const place = placementOf(dLbl);
    if (position === undefined && !place) return [];
    return [{ idx, ...(position ? { position } : {}), ...place }];
  });
}

function chartShowsValues(group: PoNode, by2007: boolean): boolean {
  if (
    dLblsShowVal(
      poChildren(group).find((c) => poIs(c, 'c:dLbls')),
      by2007,
    )
  )
    return true;
  for (const ser of poChildren(group)) {
    const own = poIs(ser, 'c:ser') && poChildren(ser).find((c) => poIs(c, 'c:dLbls'));
    if (own && dLblsShowVal(own, by2007)) return true;
  }
  return false;
}

/** The `<c:f>` inside a c:val / c:cat / c:tx, or undefined when there is none. */
function refFormula(container: PoNode | undefined): string | undefined {
  if (!container) return undefined;
  const f = poFindDescendant(container, 'c:f');
  const text = f ? poText(f).trim() : '';
  return text.length > 0 ? text : undefined;
}

/**
 * Where a c:cat / c:val / c:tx / c:xVal / c:yVal keeps its points: the cache of
 * the cells a reference names, or the values the chart states itself. Both
 * hold the same c:ptCount and c:pt. §21.2.2.122 `c:numLit` and §21.2.2.200
 * `c:strLit` are the second, a chart's data written in the chart and nowhere
 * else: simple-monthly-budget.xlsx names its two bars "Income" and
 * "Expenses" in a `c:strLit`, and we labelled them 1 and 2.
 */
function pointSource(container: PoNode): PoNode | undefined {
  return (
    poFindDescendant(container, 'c:numCache') ??
    poFindDescendant(container, 'c:strCache') ??
    poFindDescendant(container, 'c:numLit') ??
    poFindDescendant(container, 'c:strLit')
  );
}

// Read c:pt entries from the cache or literal inside a c:cat / c:val / c:tx.
function readPts(container: PoNode): Array<{ idx: number; v: string }> {
  const cache = pointSource(container);
  return cache ? pointsIn(cache) : [];
}

/** The points a cache holds, each with its index. */
function pointsIn(cache: PoNode): Array<{ idx: number; v: string }> {
  const out: Array<{ idx: number; v: string }> = [];
  for (const pt of poChildren(cache)) {
    if (!poIs(pt, 'c:pt')) continue;
    const idx = poIntAttr(pt, 'idx') ?? 0;
    const vNode = poChildren(pt).find((c) => poIs(c, 'c:v'));
    out.push({ idx, v: vNode ? poText(vNode) : '' });
  }
  return out;
}

function ptCountOf(container: PoNode): number {
  const cache = pointSource(container);
  const pc = cache ? poChildren(cache).find((c) => poIs(c, 'c:ptCount')) : undefined;
  return pc ? (poIntAttr(pc, 'val') ?? 0) : 0;
}

/** Whether `n` can index a point: a whole number from zero. */
const isPointIndex = (n: number): boolean => Number.isInteger(n) && n >= 0;

/**
 * How many slots `count` points and those at `indexes` take — the count, or
 * past it the last of them, and never more than `most`. A count or an index
 * that is no whole number (2.5) asked for an array of no possible length and
 * threw; it counts for nothing.
 */
function denseLength(count: number, indexes: ReadonlyArray<number>, most: number): number {
  let length = isPointIndex(count) ? count : 0;
  for (const idx of indexes) if (isPointIndex(idx)) length = Math.max(length, idx + 1);
  return Math.min(length, most);
}

/** A cache's values by point index, gaps 0, at most `most` of them. */
function denseNumbers(container: PoNode, most: number): Array<number> {
  const pts = readPts(container);
  const length = denseLength(
    ptCountOf(container),
    pts.map((p) => p.idx),
    most,
  );
  const arr = new Array<number>(length).fill(0);
  for (const p of pts) {
    const n = Number(p.v);
    if (Number.isFinite(n) && isPointIndex(p.idx) && p.idx < length) arr[p.idx] = n;
  }
  return arr;
}

/**
 * §21.2.2.42 `c:dispBlanksAs` — `gap` or `span`, or undefined for `zero` (the
 * schema's default, and what Excel writes for a chart that does not say). One of
 * Office 2007 that does not say breaks its lines, as LibreOffice has it.
 */
function blanksAsOf(chart: PoNode, by2007: boolean): 'gap' | 'span' | undefined {
  const said = poChildren(chart).find((c) => poIs(c, 'c:dispBlanksAs'));
  const v = said || !by2007 ? poVal(said) : 'gap';
  return v === 'gap' || v === 'span' ? v : undefined;
}

/**
 * The points below `length` that have no value, or a scatter's no x: those its
 * caches leave out, and those that are `#N/A`. Any other error plots as 0, as
 * Excel for Mac prints our probe x9v's `#DIV/0!`.
 */
function missingPoints(
  ser: PoNode,
  length: number,
): { readonly blanks: Array<number>; readonly notAvailable: Array<number> } {
  const xs = xValuesOf(ser);
  const values =
    poChildren(ser).find((c) => poIs(c, 'c:val')) ?? poChildren(ser).find((c) => poIs(c, 'c:yVal'));
  const blanks = new Set<number>();
  const notAvailable = new Set<number>();
  for (const container of [values, xs && !holdsText(xs) ? xs : undefined]) {
    if (!container || !pointSource(container)) continue;
    const held = new Map(readPts(container).map((p) => [p.idx, p.v.trim()]));
    for (let i = 0; i < length; i++) {
      const v = held.get(i) ?? '';
      if (v === '#N/A') notAvailable.add(i);
      else if (v === '' || !(Number.isFinite(Number(v)) || v.startsWith('#'))) blanks.add(i);
    }
  }
  const sorted = (points: Iterable<number>): Array<number> => [...points].sort((a, b) => a - b);
  return {
    blanks: sorted([...blanks].filter((i) => !notAvailable.has(i))),
    notAvailable: sorted(notAvailable),
  };
}

const xValuesOf = (ser: PoNode | undefined): PoNode | undefined =>
  poChildren(ser).find((c) => poIs(c, 'c:xVal'));

/** Whether a container's points are text (`c:strCache`, `c:strLit`). */
function holdsText(container: PoNode): boolean {
  const source = pointSource(container);
  return source !== undefined && (poIs(source, 'c:strCache') || poIs(source, 'c:strLit'));
}

/**
 * A scatter series' x values. Where any of them is text Excel counts the points
 * instead, 1, 2, 3 (our probe x9w, one word among four numbers), and caches the
 * cells as text: read as numbers, every point stood at 0.
 */
function scatterXs(xVal: PoNode, points: number, most: number): Array<number> | undefined {
  return holdsText(xVal)
    ? Array.from({ length: points }, (_, i) => i + 1)
    : denseNumbers(xVal, most);
}

/** A cache's texts by point index, gaps empty, at most `most` of them. */
function denseStrings(container: PoNode, most: number): Array<string> {
  const pts = readPts(container);
  const length = denseLength(
    ptCountOf(container),
    pts.map((p) => p.idx),
    most,
  );
  const arr = new Array<string>(length).fill('');
  for (const p of pts) if (isPointIndex(p.idx) && p.idx < length) arr[p.idx] = p.v;
  return arr;
}

/**
 * The categories of an axis of one level as its labels print them. Numbers are
 * cached as they are stored, a date as its serial, beside the format of the
 * cells they came from: the axis writes them in that one where its own
 * `c:numFmt` (§21.2.2.121) is linked to the source, and in its own where not.
 * Read bare, tdf82824.docx's days ran 37261, 37262, 37263 along the axis.
 *
 * @param cat      The `c:cat` element.
 * @param most     The most categories it keeps (see {@link pointsPerSeries}).
 * @param plotArea The `c:plotArea`, for the axis.
 * @param tree     The chart part, for §21.2.2.38 `c:date1904`.
 * @returns One label per category.
 */
function categoryLabels(
  cat: PoNode,
  most: number,
  plotArea: PoNode,
  tree: ReadonlyArray<PoNode>,
): Array<string> {
  const labels = denseStrings(cat, most);
  const cache = pointSource(cat);
  if (!cache || !(poIs(cache, 'c:numCache') || poIs(cache, 'c:numLit'))) return labels;
  const axis = poChildren(plotArea).find((c) => poIs(c, 'c:catAx') || poIs(c, 'c:dateAx'));
  const own = ownFormatOf(axis);
  const linked = own === undefined;
  const source = poChildren(cache).find((c) => poIs(c, 'c:formatCode'));
  const shared = own ?? (source && poText(source));
  const date1904 = countsFrom1904(tree);
  const codes = new Map<number, string>();
  if (linked) {
    for (const pt of poChildren(cache)) {
      const code = poIs(pt, 'c:pt') ? poAttr(pt, 'formatCode') : undefined;
      if (code !== undefined) codes.set(poIntAttr(pt, 'idx') ?? 0, code);
    }
  }
  return labels.map((label, i) => {
    const code = codes.get(i) ?? shared;
    if (label === '' || !code?.trim() || code.trim().toLowerCase() === 'general') return label;
    return formatterOf(code, date1904)?.(label) ?? label;
  });
}

/** §21.2.2.38 `c:date1904` — whether a chart's dates count from 1904. */
function countsFrom1904(tree: ReadonlyArray<PoNode>): boolean {
  const space = tree.find((c) => poIs(c, 'c:chartSpace'));
  const epoch = space && poChildren(space).find((c) => poIs(c, 'c:date1904'));
  return epoch !== undefined && !['0', 'false'].includes(poAttr(epoch, 'val') ?? '1');
}

const timeUnitOf = (ax: PoNode, tag: string): ChartTimeUnit | undefined => {
  const unit = poVal(poChildren(ax).find((c) => poIs(c, tag)));
  return unit === 'days' || unit === 'months' || unit === 'years' ? unit : undefined;
};

/**
 * §21.2.2.39 `c:dateAx` — the dates a category axis is scaled by. An axis that
 * finds out for itself what it is (§21.2.2.6 `c:auto`) is one of dates where its
 * categories are, whichever element it is written as; told not to, it is what it
 * is written as. That is the standard's word: which of them Office draws so is
 * not measured. Where a point has a value and no date the axis is taken for one
 * of texts, on which the point has a place.
 *
 * @param series The chart's `c:ser` nodes, the first with categories of which has them.
 * @param axis   The category axis.
 * @param count  How many categories it has.
 * @param tree   The chart part.
 * @returns The dates, or that its author says the categories are text; nothing
 *          for any other axis.
 */
function dateAxisOf(
  series: ReadonlyArray<PoNode>,
  axis: PoNode | undefined,
  count: number,
  tree: ReadonlyArray<PoNode>,
): Pick<Chart, 'dateAxis' | 'catAxisIsText'> {
  if (!axis) return {};
  const auto = poChildren(axis).find((c) => poIs(c, 'c:auto'));
  const automatic = auto !== undefined && !['0', 'false'].includes(poAttr(auto, 'val') ?? '1');
  const written = poIs(axis, 'c:dateAx');
  const cat = series
    .map((ser) => poChildren(ser).find((c) => poIs(c, 'c:cat')))
    .find((c) => c !== undefined);
  const cache = cat && pointSource(cat);
  if (!cache || !(poIs(cache, 'c:numCache') || poIs(cache, 'c:numLit'))) return {};
  const source = poChildren(cache).find((c) => poIs(c, 'c:formatCode'));
  const cells = source && poText(source);
  const own = ownFormatOf(axis);
  if (!written && !automatic) return auto && printsDate(cells) ? { catAxisIsText: true } : {};
  if (automatic && !printsDate(cells) && !(written && printsDate(own))) return {};
  const serials = new Array<number | undefined>(count).fill(undefined);
  for (const { idx, v } of readPts(cat)) {
    if (!isPointIndex(idx) || idx >= count || v.trim() === '' || v.startsWith('#')) continue;
    if (!Number.isFinite(Number(v))) return {};
    serials[idx] = Number(v);
  }
  const undated = series.some((ser) => {
    const values = poChildren(ser).find((c) => poIs(c, 'c:val'));
    return values && readPts(values).some((p) => p.v.trim() !== '' && !isSerial(serials[p.idx]));
  });
  if (undated || !serials.some(isSerial)) return {};
  const numberFormat = own ?? cells;
  const baseUnit = timeUnitOf(axis, 'c:baseTimeUnit');
  const every = majorUnitOfAxis(axis);
  const min = axisScalingOf(axis, 'c:min');
  const max = axisScalingOf(axis, 'c:max');
  return {
    dateAxis: {
      serials,
      ...(countsFrom1904(tree) ? { date1904: true } : {}),
      ...(numberFormat ? { numberFormat } : {}),
      ...(baseUnit ? { baseUnit } : {}),
      ...(every !== undefined
        ? {
            majorUnit: {
              count: every,
              unit: timeUnitOf(axis, 'c:majorTimeUnit') ?? baseUnit ?? 'days',
            },
          }
        : {}),
      ...(min !== undefined ? { min } : {}),
      ...(max !== undefined ? { max } : {}),
    },
  };
}

/**
 * §21.2.2.115 `c:multiLvlStrCache` — categories labelled on several levels:
 * the first `c:lvl` labels each category, every later one groups them, a
 * group's label standing at the category it starts at. Read as one flat cache
 * it read as none, and an xlsx chart fell back to the cells its reference
 * names, both columns of them in turn: WithChartSheet.xlsx's six bars stood in
 * the first six of sixteen slots under a jumble of years and measure names.
 *
 * @param cat  The `c:cat` element.
 * @param most The most categories it keeps (see {@link pointsPerSeries}).
 * @returns The innermost labels and the outer levels' groups, or undefined
 *   for a category axis of one level.
 */
function multiLevelCategories(
  cat: PoNode,
  most: number,
): { categories: Array<string>; groups: NonNullable<Chart['categoryGroups']> } | undefined {
  const cache = poFindDescendant(cat, 'c:multiLvlStrCache');
  if (!cache) return undefined;
  const count = poIntAttr(poChildren(cache).find((c) => poIs(c, 'c:ptCount')) ?? cache, 'val') ?? 0;
  const levels = poChildren(cache)
    .filter((c) => poIs(c, 'c:lvl'))
    .map((lvl) =>
      poChildren(lvl)
        .filter((pt) => poIs(pt, 'c:pt'))
        .map((pt) => {
          const v = poChildren(pt).find((c) => poIs(c, 'c:v'));
          return { start: poIntAttr(pt, 'idx') ?? 0, label: v ? poText(v) : '' };
        }),
    );
  const [inner, ...outer] = levels;
  if (!inner) return undefined;
  const length = denseLength(
    count,
    inner.map((p) => p.start),
    most,
  );
  const categories = new Array<string>(length).fill('');
  // A label past the axis's last slot has none to stand in, and a group
  // starting past it groups nothing.
  const kept = (p: { start: number }): boolean => isPointIndex(p.start) && p.start < length;
  for (const p of inner) if (kept(p)) categories[p.start] = p.label;
  return {
    categories,
    groups: outer.map((level) => level.filter(kept).sort((a, b) => a.start - b.start)),
  };
}

function isLegendPos(v: string | undefined): v is NonNullable<Chart['legendPos']> {
  return v === 'tr' || v === 'r' || v === 'l' || v === 't' || v === 'b';
}

function isGrouping(
  v: string | undefined,
): v is 'clustered' | 'stacked' | 'percentStacked' | 'standard' {
  return v === 'clustered' || v === 'stacked' || v === 'percentStacked' || v === 'standard';
}

/**
 * MS-ODRAWXML chartColorStyle (charts/colorsN.xml): the top-level colour list is
 * the series cycle (`meth="cycle"` — the common case; variations are luminance
 * tweaks for `>N` series and are ignored in v1).
 *
 * @param colorsXml    The raw colorsN.xml part bytes.
 * @param resolveColor Maps a DrawingML colour reference to a 6-hex string.
 * @returns The resolved series-colour cycle, in order (empty if none resolve).
 */
export function parseChartColorStyle(
  colorsXml: Uint8Array,
  resolveColor: ColorResolver,
): Array<string> {
  const tree = parser.parse(new TextDecoder().decode(colorsXml)) as Array<PoNode>;
  const root = tree.find((n) => {
    const tag = Object.keys(n).find((k) => k !== ':@' && k !== '#text');
    return tag !== undefined && tag.endsWith('colorStyle');
  });
  if (!root) return [];
  const out: Array<string> = [];
  for (const child of poChildren(root)) {
    const hex = resolveColorNode(child, resolveColor);
    if (hex !== undefined) out.push(hex);
  }
  return out;
}

/**
 * Augment a parsed {@link Chart} with its custom series-colour cycle when the
 * chart part's own relationships carry a chartColorStyle (colorsN.xml). Returns
 * the chart unchanged when no such relationship resolves to a non-empty cycle.
 * Shared by the docx and xlsx readers.
 *
 * @param chart         The parsed chart to augment.
 * @param pkg           The OPC package, for relationship lookup.
 * @param chartPartPath The chart part path, used as the relationship source.
 * @param resolveColor  Maps a DrawingML colour reference to a 6-hex string.
 * @returns The chart, with `seriesColorCycle` set when a cycle is found.
 */
export function withChartColorStyle(
  chart: Chart,
  pkg: OpcPackage,
  chartPartPath: string,
  resolveColor: ColorResolver,
): Chart {
  for (const rel of pkg.getPartRelationships(chartPartPath)) {
    if (rel.type !== REL_CHART_COLOR_STYLE) continue;
    const resolved = pkg.resolveRelatedPart(chartPartPath, rel);
    if (!resolved) continue;
    const cycle = parseChartColorStyle(resolved.data, resolveColor);
    if (cycle.length > 0) return { ...chart, seriesColorCycle: cycle };
  }
  // The chart's style says it, where that is not the accents one after another.
  if (chart.seriesColorCycle) return chart;
  // No `colorsN.xml` — an Office 2011 extension a chart from 2007 does not
  // carry. The cycle is then the THEME's own accents (§20.1.4.1.5), which is
  // what both references paint: WithThreeCharts.xlsx keeps the Office 2007
  // scheme, so its second series is C0504D red and its pie runs blue, red,
  // green, purple, cyan, orange — where our built-in 2013 accents drew orange
  // and blue, orange, grey, yellow, light blue, green.
  const themed = ACCENT_SLOTS.map((scheme) => resolveColor({ scheme }));
  return themed.every((c): c is string => c !== undefined)
    ? { ...chart, seriesColorCycle: themed }
    : chart;
}

/** The tints of the first text colour that a grey chart style cycles its series through. */
const GREY_TINTS: ReadonlyArray<number> = [0.885, 0.55, 0.78, 0.925, 0.7, 0.3];

/**
 * The colours the chart's style has its series take in turn, where they are not the
 * accents one after another: of each eight styles the first is grey, the second all
 * six accents, and the third to the eighth one accent each in shades of it. The
 * standard names the styles and gives no table of them (§21.2.2.202); this
 * is LibreOffice's, read off its print of our probe ch5. Not seen in Office.
 */
function styleCycle(style: number, resolveColor: ColorResolver): ReadonlyArray<string> | undefined {
  const kind = (style - 1) % 8;
  if (kind === 1 || style < 1 || style > 48) return undefined;
  const color = resolveColor({ scheme: kind === 0 ? 'tx1' : `accent${kind - 1}` });
  if (color === undefined) return undefined;
  return kind === 0
    ? GREY_TINTS.map((val) => applyColorMods(color, [{ kind: 'tint', val }]))
    : [color];
}

/**
 * The rule round the filled parts of a chart that state none: the paper's colour in the
 * styles 9 to 16, as LibreOffice rules aascu's columns, and nothing in the first eight,
 * as Excel for Mac prints them. The others are not looked at.
 */
function styleOutline(
  style: number,
  widthPt = 0.75,
  resolveColor: ColorResolver,
): ChartLineStyle | undefined {
  if (style < 9 || style > 16) return undefined;
  return { colorHex: resolveColor({ scheme: 'bg1' }) ?? 'FFFFFF', widthPt };
}

/** §20.1.4.1.5 — the accent slots a chart cycles its series through. */
const ACCENT_SLOTS: ReadonlyArray<string> = [
  'accent1',
  'accent2',
  'accent3',
  'accent4',
  'accent5',
  'accent6',
];

/** What the file a chart stands in says of the rules the chart leaves automatic. */
export interface ChartHost {
  /** The theme's `a:lnStyleLst` widths, in points. */
  readonly themeLineWidths?: ReadonlyArray<number>;
  /**
   * Whether Office 2007 wrote it: its charts' automatic rules are all grey, and what
   * they leave unsaid is off, where a chart of any other file has it on.
   */
  readonly office2007?: boolean;
  /** The grey of its charts' automatic rules, where it is not 898989. */
  readonly autoRuleGrey?: string;
  /** The language of the file's East Asian text, where the chart names none. */
  readonly eastAsianLang?: string;
  /** Whether the theme is the chart's own (`a:themeOverride`) and not the file's. */
  readonly ownTheme?: boolean;
  /** The workbook whose cells the chart plots, read in place of its caches. */
  readonly cells?: ChartCellSource;
}

const AUTO_RULE_GREY = '898989';
/** The same in a workbook made with Excel 2010's default theme or an older one. */
export const OLD_THEME_RULE_GREY = '868686';

/** Whether Office 2007 wrote a file, by its extended properties: `AppVersion` 12. */
export function isOfOffice2007(pkg: OpcPackage): boolean {
  const app = pkg.getPart('docProps/app.xml');
  return app !== undefined && /<AppVersion>\s*12\./.test(decoder.decode(app));
}

/**
 * What a document or a deck says of the rules its charts leave automatic: the
 * widths of its theme's lines, and whether Office 2007 wrote it.
 *
 * @param pkg             The document's package.
 * @param themeLineWidths The theme's `a:lnStyleLst` widths, in points.
 * @param eastAsianLang   The language of the file's East Asian text, if known.
 * @returns The host its charts are parsed for.
 */
export function chartHostOf(
  pkg: OpcPackage,
  themeLineWidths: ReadonlyArray<number> | undefined,
  eastAsianLang?: string,
): ChartHost {
  return {
    ...(themeLineWidths ? { themeLineWidths } : {}),
    office2007: isOfOffice2007(pkg),
    ...(eastAsianLang !== undefined ? { eastAsianLang } : {}),
  };
}

const RADAR_STYLES = new Set(['standard', 'marker', 'filled']);

/** §21.2.2.154 `c:radarStyle` of a radar group: `standard` where it states none, or none there is. */
function radarStyleOf(group: PoNode): NonNullable<Chart['radarStyle']> {
  const style = poVal(poChildren(group).find((c) => poIs(c, 'c:radarStyle')));
  return RADAR_STYLES.has(style ?? '') ? (style as NonNullable<Chart['radarStyle']>) : 'standard';
}

const SCATTER_STYLES = new Set(['none', 'line', 'lineMarker', 'marker', 'smooth', 'smoothMarker']);

const REL_CHART_COLOR_STYLE =
  'http://schemas.microsoft.com/office/2011/relationships/chartColorStyle';
