// ISO/IEC 29500 dml-chart.xsd — the content models of what a chart part we write
// is made of. Excel, Word and PowerPoint take a part whose elements stand out of
// order, or which lacks one the schema requires, for a damaged file, and put up
// a dialog instead of the document.

import { XMLParser } from 'fast-xml-parser';

import type { PoNode } from '@/core/po-helpers';
import { poAttr, poChildren, poTag } from '@/core/po-helpers';

const SER = 'idx order tx? spPr?';
const LABEL =
  'numFmt? spPr? txPr? dLblPos? showLegendKey? showVal? showCatName? showSerName? showPercent? showBubbleSize? separator?';
const AXIS =
  'axId scaling delete? axPos majorGridlines? minorGridlines? title? numFmt? majorTickMark? minorTickMark? tickLblPos? spPr? txPr? crossAx (crosses|crossesAt)?';
const GROUPS =
  'areaChart|area3DChart|lineChart|line3DChart|scatterChart|bubbleChart|pieChart|ofPieChart|pie3DChart|doughnutChart|barChart|bar3DChart|surfaceChart|surface3DChart';

/** Each element's children as a pattern over their names; one not listed is not looked into. */
const MODELS: Readonly<Record<string, string>> = {
  chartSpace:
    'date1904? lang? roundedCorners? AlternateContent? style? clrMapOvr? pivotSource? protection? chart spPr? txPr? externalData? printSettings? userShapes?',
  chart:
    'title? autoTitleDeleted? pivotFmts? view3D? floor? sideWall? backWall? plotArea legend? plotVisOnly? dispBlanksAs?',
  title: 'tx? layout? overlay? spPr? txPr?',
  view3D: 'rotX? hPercent? rotY? depthPercent? rAngAx? perspective?',
  floor: 'thickness? spPr? pictureOptions?',
  sideWall: 'thickness? spPr? pictureOptions?',
  backWall: 'thickness? spPr? pictureOptions?',
  plotArea: `layout? (${GROUPS})+ (valAx|catAx|dateAx|serAx)* dTable? spPr?`,
  layout: 'manualLayout?',
  manualLayout: 'layoutTarget? xMode? yMode? wMode? hMode? x? y? w? h?',
  barChart: 'barDir grouping? varyColors? ser* dLbls? gapWidth? overlap? serLines* axId axId',
  bar3DChart: 'barDir grouping? varyColors? ser* dLbls? gapWidth? gapDepth? shape? axId axId axId?',
  lineChart:
    'grouping varyColors? ser* dLbls? dropLines? hiLowLines? upDownBars? marker? smooth? axId axId',
  areaChart: 'grouping? varyColors? ser* dLbls? dropLines? axId axId',
  line3DChart: 'grouping varyColors? ser* dLbls? dropLines? gapDepth? axId axId axId',
  area3DChart: 'grouping? varyColors? ser* dLbls? dropLines? gapDepth? axId axId axId?',
  pieChart: 'varyColors? ser* dLbls? firstSliceAng?',
  pie3DChart: 'varyColors? ser* dLbls?',
  doughnutChart: 'varyColors? ser* dLbls? firstSliceAng? holeSize?',
  scatterChart: 'scatterStyle varyColors? ser* dLbls? axId axId',
  // [MS-OI29500] §21.2.2.20 — Office does not take the `bubble3D` the standard lets stand here.
  bubbleChart: 'varyColors? ser* dLbls? bubbleScale? showNegBubbles? sizeRepresents? axId axId',
  'barChart/ser': `${SER} invertIfNegative? pictureOptions? dPt* dLbls? trendline* errBars? cat? val? shape? extLst?`,
  'bar3DChart/ser': `${SER} invertIfNegative? pictureOptions? dPt* dLbls? trendline* errBars? cat? val? shape? extLst?`,
  'lineChart/ser': `${SER} marker? dPt* dLbls? trendline* errBars? cat? val? smooth?`,
  'line3DChart/ser': `${SER} marker? dPt* dLbls? trendline* errBars? cat? val? smooth?`,
  'area3DChart/ser': `${SER} pictureOptions? dPt* dLbls? trendline* errBars* cat? val?`,
  'areaChart/ser': `${SER} pictureOptions? dPt* dLbls? trendline* errBars* cat? val?`,
  trendline:
    'name? spPr? trendlineType order? period? forward? backward? intercept? dispRSqr? dispEq? trendlineLbl?',
  trendlineLbl: 'layout? tx? numFmt? spPr? txPr?',
  // [MS-OI29500] — Office takes one of each direction, and wants both of its types said.
  errBars: 'errDir? errBarType errValType noEndCap? plus? minus? val? spPr?',
  ofPieChart:
    'ofPieType varyColors? ser* dLbls? gapWidth? splitType? splitPos? custSplit? secondPieSize? serLines*',
  custSplit: 'secondPiePt*',
  surfaceChart: 'wireframe? ser* bandFmts? axId axId axId?',
  surface3DChart: 'wireframe? ser* bandFmts? axId axId axId',
  bandFmts: 'bandFmt*',
  bandFmt: 'idx spPr?',
  'surfaceChart/ser': `${SER} cat? val?`,
  'surface3DChart/ser': `${SER} cat? val?`,
  'ofPieChart/ser': `${SER} explosion? dPt* dLbls? cat? val?`,
  'pieChart/ser': `${SER} explosion? dPt* dLbls? cat? val?`,
  'pie3DChart/ser': `${SER} explosion? dPt* dLbls? cat? val?`,
  'doughnutChart/ser': `${SER} explosion? dPt* dLbls? cat? val?`,
  'scatterChart/ser': `${SER} marker? dPt* dLbls? trendline* errBars* xVal? yVal? smooth?`,
  'bubbleChart/ser': `${SER} invertIfNegative? dPt* dLbls? trendline* errBars* xVal? yVal? bubbleSize bubble3D?`,
  dPt: 'idx invertIfNegative? marker? bubble3D? explosion? spPr? pictureOptions?',
  'ser/marker': 'symbol? size? spPr?',
  'dPt/marker': 'symbol? size? spPr?',
  dLbls: `dLbl* (delete|${LABEL} showLeaderLines? leaderLines?)`,
  dLbl: `idx (delete|layout? tx? ${LABEL})`,
  tx: '(strRef|rich|v)',
  cat: '(multiLvlStrRef|numRef|numLit|strRef|strLit)',
  xVal: '(multiLvlStrRef|numRef|numLit|strRef|strLit)',
  val: '(numRef|numLit)',
  yVal: '(numRef|numLit)',
  numRef: 'f numCache?',
  strRef: 'f strCache?',
  multiLvlStrRef: 'f multiLvlStrCache?',
  numCache: 'formatCode? ptCount? pt*',
  numLit: 'formatCode? ptCount? pt*',
  strCache: 'ptCount? pt*',
  strLit: 'ptCount? pt*',
  multiLvlStrCache: 'ptCount? lvl*',
  lvl: 'pt*',
  pt: 'v',
  catAx: `${AXIS} auto? lblAlgn? lblOffset? tickLblSkip? tickMarkSkip? noMultiLvlLbl?`,
  valAx: `${AXIS} crossBetween? majorUnit? minorUnit? dispUnits?`,
  serAx: `${AXIS} tickLblSkip? tickMarkSkip?`,
  scaling: 'logBase? orientation? max? min?',
  majorGridlines: 'spPr?',
  legend: 'legendPos? legendEntry* layout? overlay? spPr? txPr?',
};

const parser = new XMLParser({ preserveOrder: true, ignoreAttributes: false });

const pattern = (model: string): RegExp =>
  new RegExp(`^${model.replace(/[a-zA-Z0-9]+/g, '(?:$&,)').replace(/ /g, '')}$`);

const local = (node: PoNode): string => (poTag(node) ?? '').replace(/^(?:c|mc):/, '');

/**
 * What of a chart part is against its schema: a child out of place, one
 * missing, and what Office asks beyond it — an axis that crosses none of the
 * chart's, a group on an axis that is not there, a value axis that does not say
 * where it crosses the categories.
 *
 * @param xml The chart part.
 * @returns The faults, none for a sound part.
 */
export function chartFaults(xml: string): Array<string> {
  const faults: Array<string> = [];
  const walk = (node: PoNode, parent: string): void => {
    const name = local(node);
    const model = MODELS[`${parent}/${name}`] ?? (name === 'marker' ? undefined : MODELS[name]);
    const children = poChildren(node).filter((c) => poTag(c) !== '#text');
    if (model !== undefined) {
      const names = children.map(local);
      if (!pattern(model).test(names.map((n) => `${n},`).join(''))) {
        faults.push(`${name}: ${names.join(' ')}`);
      }
    }
    for (const child of children) if ((poTag(child) ?? '').startsWith('c:')) walk(child, name);
  };
  const root = (parser.parse(xml) as Array<PoNode>).find((n) => poTag(n) === 'c:chartSpace');
  if (!root) return ['no c:chartSpace'];
  walk(root, '');
  const chart = poChildren(root).find((n) => local(n) === 'chart');
  const plot = poChildren(chart).find((n) => local(n) === 'plotArea');
  const vals = (owner: PoNode, tag: string): Array<string> =>
    poChildren(owner)
      .filter((c) => local(c) === tag)
      .map((c) => poAttr(c, 'val') ?? '');
  const axes = poChildren(plot).filter((c) => /Ax$/.test(local(c)));
  const ids = axes.flatMap((ax) => vals(ax, 'axId'));
  for (const ax of axes) {
    if (!ids.includes(vals(ax, 'crossAx')[0] ?? '')) faults.push(`${local(ax)} crosses no axis`);
    if (local(ax) === 'valAx' && vals(ax, 'crossBetween').length === 0) {
      faults.push('valAx: no crossBetween');
    }
  }
  for (const group of poChildren(plot).filter((c) => /Chart$/.test(local(c)))) {
    for (const id of vals(group, 'axId')) {
      // Excel's own 3-D bars and areas name a third axis, 0, which no chart has.
      if (!ids.includes(id) && !(id === '0' && /^(bar|area)3DChart$/.test(local(group)))) {
        faults.push(`${local(group)}: axis ${id} is not there`);
      }
    }
  }
  return faults;
}

/** Every reference a chart part names cells by. */
export const chartReferences = (xml: string): Array<string> =>
  [...xml.matchAll(/<c:f>([^<]*)<\/c:f>/g)].map((m) => m[1]!.replace(/&amp;/g, '&'));
