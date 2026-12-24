// What may stand in a chart's part that goes back into a written workbook as it was read:
// the elements of a chart, each where ECMA-376 §21.2.2 has it and in the order of the schema.
//
// Left out are the ones that lead to another part or program: a workbook of the chart's own
// (`externalData`), a pivot table, the shapes over it, the pictures of its header; and of
// DrawingML pictures, links and sounds. A part with any of them, or with elements where the
// schema has none, is not to go back: Excel offers to repair a file for less.

import { transitional, withoutComments } from '@/core/opc';

const SERIES = 'idx order tx? spPr?';
const POINTS = 'dPt* dLbls?';
const SURFACE = 'thickness? spPr? pictureOptions? extLst?';
const NUMBERS = '(numRef|numLit)';
const CATEGORIES = '(multiLvlStrRef|numRef|numLit|strRef|strLit)';
const COPY = 'ptCount? pt* extLst?';
const NUMBER_COPY = `formatCode? ${COPY}`;
const LABEL =
  'numFmt? spPr? txPr? dLblPos? showLegendKey? showVal? showCatName? showSerName? showPercent? ' +
  'showBubbleSize? separator?';
const AXIS =
  'axId scaling delete? axPos majorGridlines? minorGridlines? title? numFmt? majorTickMark? ' +
  'minorTickMark? tickLblPos? spPr? txPr? crossAx (crosses|crossesAt)?';
const PLOTS =
  '(areaChart|area3DChart|lineChart|line3DChart|stockChart|radarChart|scatterChart|pieChart|pie3DChart|' +
  'doughnutChart|barChart|bar3DChart|ofPieChart|surfaceChart|surface3DChart|bubbleChart)+';

/**
 * The elements a chart's element holds, by its name, or by its parent's and its own where the
 * standard has two of that name. Read as in a DTD: `?` once or not at all, `*` any number.
 */
const CONTENT: Readonly<Record<string, string>> = {
  chartSpace:
    'date1904? lang? roundedCorners? (AlternateContent|style)? clrMapOvr? protection? chart spPr? txPr? printSettings? extLst?',
  protection: 'chartObject? data? formatting? selection? userInterface?',
  chart:
    'title? autoTitleDeleted? view3D? floor? sideWall? backWall? plotArea legend? plotVisOnly? ' +
    'dispBlanksAs? showDLblsOverMax? extLst?',
  title: 'tx? layout? overlay? spPr? txPr? extLst?',
  tx: '(strRef|rich)',
  layout: 'manualLayout? extLst?',
  manualLayout: 'layoutTarget? xMode? yMode? wMode? hMode? x? y? w? h? extLst?',
  view3D: 'rotX? hPercent? rotY? depthPercent? rAngAx? perspective? extLst?',
  floor: SURFACE,
  sideWall: SURFACE,
  backWall: SURFACE,
  pictureOptions: 'applyToFront? applyToSides? applyToEnd? pictureFormat? pictureStackUnit?',
  plotArea: `layout? ${PLOTS} (valAx|catAx|dateAx|serAx)* dTable? spPr? extLst?`,
  legend: 'legendPos? legendEntry* layout? overlay? spPr? txPr? extLst?',
  legendEntry: 'idx (delete|txPr?) extLst?',
  dTable: 'showHorzBorder? showVertBorder? showOutline? showKeys? spPr? txPr? extLst?',
  printSettings: 'headerFooter? pageMargins? pageSetup?',
  headerFooter: 'oddHeader? oddFooter? evenHeader? evenFooter? firstHeader? firstFooter?',

  areaChart: 'grouping? varyColors? ser* dLbls? dropLines? axId{2} extLst?',
  area3DChart: 'grouping? varyColors? ser* dLbls? dropLines? gapDepth? axId{2,3} extLst?',
  barChart: 'barDir grouping? varyColors? ser* dLbls? gapWidth? overlap? serLines* axId{2} extLst?',
  bar3DChart:
    'barDir grouping? varyColors? ser* dLbls? gapWidth? gapDepth? shape? axId{2,3} extLst?',
  bubbleChart:
    'varyColors? ser* dLbls? bubble3D? bubbleScale? showNegBubbles? sizeRepresents? axId{2} extLst?',
  doughnutChart: 'varyColors? ser* dLbls? firstSliceAng? holeSize? extLst?',
  lineChart:
    'grouping varyColors? ser* dLbls? dropLines? hiLowLines? upDownBars? marker? smooth? axId{2} extLst?',
  line3DChart: 'grouping varyColors? ser* dLbls? dropLines? gapDepth? axId{3} extLst?',
  ofPieChart:
    'ofPieType varyColors? ser* dLbls? gapWidth? splitType? splitPos? custSplit? secondPieSize? serLines* extLst?',
  pieChart: 'varyColors? ser* dLbls? firstSliceAng? extLst?',
  pie3DChart: 'varyColors? ser* dLbls? extLst?',
  radarChart: 'radarStyle varyColors? ser* dLbls? axId{2} extLst?',
  scatterChart: 'scatterStyle varyColors? ser* dLbls? axId{2} extLst?',
  stockChart: 'ser{3,4} dLbls? dropLines? hiLowLines? upDownBars? axId{2} extLst?',
  surfaceChart: 'wireframe? ser* bandFmts? axId{2,3} extLst?',
  surface3DChart: 'wireframe? ser* bandFmts? axId{3} extLst?',
  bandFmts: 'bandFmt*',
  bandFmt: 'idx spPr?',
  custSplit: 'secondPiePt*',
  dropLines: 'spPr?',
  hiLowLines: 'spPr?',
  serLines: 'spPr?',
  leaderLines: 'spPr?',
  majorGridlines: 'spPr?',
  minorGridlines: 'spPr?',
  upDownBars: 'gapWidth? upBars? downBars? extLst?',
  upBars: 'spPr?',
  downBars: 'spPr?',

  'area ser': `${SERIES} pictureOptions? ${POINTS} trendline* errBars{0,2} cat? val? extLst?`,
  'bar ser': `${SERIES} invertIfNegative? pictureOptions? ${POINTS} trendline* errBars? cat? val? shape? extLst?`,
  'bubble ser': `${SERIES} invertIfNegative? ${POINTS} trendline* errBars{0,2} xVal? yVal? bubbleSize? bubble3D? extLst?`,
  'line ser': `${SERIES} marker? ${POINTS} trendline* errBars? cat? val? smooth? extLst?`,
  'pie ser': `${SERIES} explosion? ${POINTS} cat? val? extLst?`,
  'radar ser': `${SERIES} marker? ${POINTS} cat? val? extLst?`,
  'scatter ser': `${SERIES} marker? ${POINTS} trendline* errBars{0,2} xVal? yVal? smooth? extLst?`,
  'surface ser': `${SERIES} cat? val? extLst?`,
  'ser tx': '(strRef|v)',
  marker: 'symbol? size? spPr? extLst?',
  'lineChart marker': '',
  dPt: 'idx invertIfNegative? marker? bubble3D? explosion? spPr? pictureOptions? extLst?',
  dLbls: `dLbl* (delete|${LABEL} showLeaderLines? leaderLines?) extLst?`,
  dLbl: `idx (delete|layout? tx? ${LABEL}) extLst?`,
  trendline:
    'name? spPr? trendlineType order? period? forward? backward? intercept? dispRSqr? dispEq? ' +
    'trendlineLbl? extLst?',
  trendlineLbl: 'layout? tx? numFmt? spPr? txPr? extLst?',
  errBars: 'errDir? errBarType errValType noEndCap? plus? minus? val? spPr? extLst?',
  'errBars val': '',
  cat: CATEGORIES,
  xVal: CATEGORIES,
  val: NUMBERS,
  yVal: NUMBERS,
  bubbleSize: NUMBERS,
  plus: NUMBERS,
  minus: NUMBERS,
  numRef: 'f numCache? extLst?',
  strRef: 'f strCache? extLst?',
  multiLvlStrRef: 'f multiLvlStrCache? extLst?',
  numCache: NUMBER_COPY,
  numLit: NUMBER_COPY,
  strCache: COPY,
  strLit: COPY,
  multiLvlStrCache: 'ptCount? lvl* extLst?',
  lvl: 'pt*',
  pt: 'v',

  catAx: `${AXIS} auto? lblAlgn? lblOffset? tickLblSkip? tickMarkSkip? noMultiLvlLbl? extLst?`,
  valAx: `${AXIS} crossBetween? majorUnit? minorUnit? dispUnits? extLst?`,
  dateAx: `${AXIS} auto? lblOffset? baseTimeUnit? majorUnit? majorTimeUnit? minorUnit? minorTimeUnit? extLst?`,
  serAx: `${AXIS} tickLblSkip? tickMarkSkip? extLst?`,
  scaling: 'logBase? orientation? max? min? extLst?',
  dispUnits: '(custUnit|builtInUnit) dispUnitsLbl? extLst?',
  dispUnitsLbl: 'layout? tx? spPr? txPr?',
  extLst: 'ext*',
};

const names = (...lines: ReadonlyArray<string>): ReadonlySet<string> =>
  new Set(lines.join(' ').split(' '));

/** The elements of a chart that hold a value alone, in an attribute or as their text. */
const VALUES = names(
  'applyToEnd applyToFront applyToSides auto autoTitleDeleted axId axPos backward barDir baseTimeUnit',
  'bubble3D bubbleScale builtInUnit chartObject crossAx crossBetween crosses crossesAt custUnit dLblPos',
  'data date1904 delete depthPercent dispBlanksAs dispEq dispRSqr errBarType errDir errValType explosion',
  'firstSliceAng formatting forward gapDepth gapWidth grouping h hMode hPercent holeSize idx intercept',
  'invertIfNegative lang layoutTarget lblAlgn lblOffset legendPos logBase majorTickMark majorTimeUnit',
  'majorUnit max min minorTickMark minorTimeUnit minorUnit noEndCap noMultiLvlLbl numFmt ofPieType order',
  'orientation overlap overlay pageMargins pageSetup period perspective pictureFormat pictureStackUnit',
  'plotVisOnly ptCount rAngAx radarStyle rotX rotY roundedCorners scatterStyle secondPiePt secondPieSize',
  'selection shape showBubbleSize showCatName showDLblsOverMax showHorzBorder showKeys showLeaderLines',
  'showLegendKey showNegBubbles showOutline showPercent showSerName showVal showVertBorder size',
  'sizeRepresents smooth splitPos splitType style symbol thickness tickLblPos tickLblSkip tickMarkSkip',
  'trendlineType userInterface varyColors w wMode wireframe x xMode y yMode',
  'f v formatCode separator name oddHeader oddFooter evenHeader evenFooter firstHeader firstFooter',
);
/** …and those that hold DrawingML. */
const DRAWN = names('spPr txPr rich clrMapOvr');

/** §20.1 and §21.1 — fills without pictures, lines, effects, and words without links. */
const DRAWING = names(
  'noFill solidFill gradFill gsLst gs lin path fillToRect tileRect pattFill fgClr bgClr ln prstDash',
  'custDash ds round bevel miter headEnd tailEnd effectLst blur glow outerShdw innerShdw prstShdw',
  'reflection softEdge scene3d camera rot lightRig sp3d bevelT bevelB extrusionClr contourClr xfrm off',
  'ext prstGeom avLst gd srgbClr schemeClr sysClr prstClr scrgbClr hslClr tint shade comp inv gray',
  'alpha alphaOff alphaMod hue hueOff hueMod sat satOff satMod lum lumOff lumMod red redOff redMod',
  'green greenOff greenMod blue blueOff blueMod gamma invGamma bodyPr noAutofit normAutofit spAutoFit',
  'prstTxWarp flatTx lstStyle defPPr lvl1pPr lvl2pPr lvl3pPr lvl4pPr lvl5pPr lvl6pPr lvl7pPr lvl8pPr',
  'lvl9pPr p pPr r rPr t br fld defRPr endParaRPr latin ea cs sym highlight uLnTx uLn uFillTx uFill',
  'lnSpc spcBef spcAft spcPct spcPts tabLst tab',
);

/** What is in one of the extensions that go back, §21.2.2.62, by the `uri` it is known by. */
const EXTENSIONS: ReadonlyMap<string, ReadonlySet<string>> = new Map([
  [
    '{CE6537A1-D6FC-4f65-9D91-7224C49458BB}',
    names(
      'layout spPr showLeaderLines leaderLines showDataLabelsRange xForSave dlblFieldTable dlblFTEntry',
      'txfldGUID f dlblFieldTableCache',
    ),
  ],
  ['{02D57815-91ED-43cb-92C2-25804820EDAC}', names('datalabelsRange f dlblRangeCache')],
  ['{C3380CC4-5D6E-409C-BE32-E72D297353CC}', names('uniqueId')],
  ['{6F2FDCE9-48DA-4B69-8628-5D25D57E5C99}', names('invertSolidFillFmt spPr')],
  ['{56B9EC1D-385E-4148-901F-78D8002777C0}', names('dataDisplayOptions16 dispNaAsBlank')],
]);

/** The elements whose text says something. */
const TEXTS = names(
  'c:f c:v c:formatCode c:separator c:name c:oddHeader c:oddFooter c:evenHeader c:evenFooter',
  'c:firstHeader c:firstFooter a:t x:f x:txfldGUID',
);

/** Whose an element is, by its namespace; `x`, of a later Office. */
const FAMILIES: ReadonlyMap<string, string> = new Map([
  ['http://schemas.openxmlformats.org/drawingml/2006/chart', 'c'],
  ['http://schemas.openxmlformats.org/drawingml/2006/main', 'a'],
  ['http://schemas.openxmlformats.org/markup-compatibility/2006', 'mc'],
  ['http://schemas.microsoft.com/office/drawing/2007/8/2/chart', 'x'],
  ['http://schemas.microsoft.com/office/drawing/2012/chart', 'x'],
  ['http://schemas.microsoft.com/office/drawing/2014/chart', 'x'],
  ['http://schemas.microsoft.com/office/drawing/2017/03/chart', 'x'],
]);

/** A tag: whether it closes, its prefix, its name, what it says, whether it is all there is. */
export const TAG = /<(\/?)(?:([\w.-]+):)?([\w.-]+)((?:"[^"<]*"|'[^'<]*'|[^"'<>/])*)(\/?)>/g;
const ATTRIBUTE = /\s(?:([\w.-]+):)?([\w.-]+)\s{0,9}=\s{0,9}(?:"([^"]*)"|'([^']*)')/g;
/** §22.8.2.1 — the relationships an attribute can name. */
const RELATIONSHIPS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

/** An element that is open. */
interface Open {
  readonly family: string;
  readonly name: string;
  /** What it holds of an extension; undefined outside one. */
  readonly extension: ReadonlySet<string> | undefined;
  /** The names of its children, a `;` after each. */
  held: string;
}

/** A chart's part that may go back. */
export interface KnownChart {
  /** Its text, by the names of a transitional file and without its comments. */
  readonly xml: string;
  /** Whether that is all of it: a comment can repeat anything. */
  readonly isWhole: boolean;
  /** The references to cells its extensions make. */
  readonly inExtensions: ReadonlyArray<string>;
}

/**
 * Look a chart's part through.
 *
 * @param data The part.
 * @returns It; undefined where it holds anything that is not listed above, or not in its place.
 */
export function knownChart(data: Uint8Array): KnownChart | undefined {
  const text = transitional(new TextDecoder().decode(data));
  const xml = withoutComments(text);
  const start = /^\uFEFF?\s*<\?xml[^>]*\?>/.exec(xml)?.[0].length ?? 0;
  const bound = boundNames(xml);
  // Every other prefix of it would be another name for all that is read here.
  if (bound?.get('c') !== 'c' || [...bound.values()].filter((is) => is === 'c').length > 1) {
    return undefined;
  }

  const inExtensions: Array<string> = [];
  const root: Open = { family: '', name: '', extension: undefined, held: '' };
  const open: Array<Open> = [root];
  let past = start;
  for (const tag of xml.slice(start).matchAll(TAG)) {
    const [whole, close, prefix = '', name = '', said = '', alone] = tag;
    const within = open.at(-1)!;
    const at = start + tag.index;
    const words = xml.slice(past, at);
    past = at + whole.length;
    if (words.trim() !== '' && !TEXTS.has(`${within.family}:${within.name}`)) return undefined;
    if (close === '/') {
      if (within === root || within.name !== name || !holdsItsOwn(open)) return undefined;
      if (within.family === 'x' && name === 'f') inExtensions.push(words);
      open.pop();
      continue;
    }
    const family = bound.get(prefix) ?? '';
    const own = family !== '' && attributesOf(said, bound);
    if (!own) return undefined;
    const extension =
      family === 'c' && name === 'ext' ? EXTENSIONS.get(own.uri ?? '') : within.extension;
    const element: Open = { family, name, extension, held: '' };
    if (!mayStandIn(within, element)) return undefined;
    within.held += family === 'c' || family === 'mc' ? `${name};` : `${family}:${name};`;
    open.push(element);
    if (alone === '/') {
      if (!holdsItsOwn(open)) return undefined;
      open.pop();
    }
  }
  const isOne = open.length === 1 && root.held === 'chartSpace;' && xml.slice(past).trim() === '';
  return isOne ? { xml, isWhole: xml === text, inExtensions } : undefined;
}

/** Whose each prefix of a part is; undefined where one is bound to two things. */
function boundNames(xml: string): ReadonlyMap<string, string> | undefined {
  const uris = new Map<string, string>();
  for (const [, prefix = '', name = '', double, single = ''] of xml.matchAll(ATTRIBUTE)) {
    if (prefix !== 'xmlns' && (prefix !== '' || name !== 'xmlns')) continue;
    const [own, uri] = [prefix === '' ? '' : name, double ?? single];
    if (uris.has(own) && uris.get(own) !== uri) return undefined;
    uris.set(own, uri);
  }
  return new Map(
    [...uris].map(([own, uri]) => [own, uri === RELATIONSHIPS ? 'r' : (FAMILIES.get(uri) ?? '')]),
  );
}

/** What an element says of an extension's kind; undefined where it names a relationship. */
function attributesOf(
  said: string,
  bound: ReadonlyMap<string, string>,
): { readonly uri?: string } | undefined {
  let uri: string | undefined;
  for (const [, prefix = '', name, double, single] of said.matchAll(ATTRIBUTE)) {
    if (prefix !== '' && bound.get(prefix) === 'r') return undefined;
    if (prefix === '' && name === 'uri') uri = double ?? single;
  }
  return uri === undefined ? {} : { uri };
}

// Whether an element is known, and one of a kind its parent holds. In what order a
// chart's own children stand is asked when all of them are there.
function mayStandIn(parent: Open, { family, name, extension }: Open): boolean {
  switch (family) {
    case 'c':
      return parent.family !== 'a' && (name !== 'ext' || extension !== undefined);
    case 'a':
      return DRAWING.has(name) && parent.family !== 'mc' && parent.family !== '';
    case 'mc':
      return name === 'AlternateContent'
        ? parent.name === 'chartSpace'
        : /^(?:Choice|Fallback)$/.test(name) && parent.name === 'AlternateContent';
    default:
      return parent.name === 'Choice' ? name === 'style' : extension?.has(name) === true;
  }
}

const models = new Map<string, RegExp>();

/** Whether an element's children are those the standard gives it, in their order. */
function holdsItsOwn(open: ReadonlyArray<Open>): boolean {
  const { family, name, held } = open.at(-1)!;
  if (family === 'mc') {
    // The style of Office 2010's list, and the one of 2007's that is nearest.
    return (name === 'AlternateContent' ? /^Choice;(?:Fallback;)?$/ : /^(?:x:)?style;$/).test(held);
  }
  if (family !== 'c') return true;
  if (name === 'ext') return /^(?:x:\w+;)*$/.test(held);
  if (DRAWN.has(name)) return /^(?:a:\w+;)*$/.test(held);
  const known = contentOf(open.at(-2)!.name, name);
  if (known === '' && !(name in CONTENT)) return VALUES.has(name) && held === '';
  let model = models.get(known);
  if (!model) {
    const each = known.replace(/[A-Za-z]\w*/g, '(?:$&;)').replace(/ /g, '');
    models.set(known, (model = new RegExp(`^${each}$`)));
  }
  return model.test(held);
}

/**
 * What an element of a chart holds, in the order it is to stand in.
 *
 * @param parent The name of the element it is in.
 * @param name   Its own.
 * @returns Its content as in a DTD; '' for one that holds a value alone.
 */
export function contentOf(parent: string, name: string): string {
  const kind = name === 'ser' ? kindOfSeries(parent) : parent;
  return CONTENT[`${kind} ${name}`] ?? CONTENT[name] ?? '';
}

/**
 * Which of the kinds of series a plot's are: a stock chart's are lines, a ring's are a pie's.
 *
 * @param plot The name of the plot's element.
 * @returns The kind, `bar` for a `bar3DChart`.
 */
export function kindOfSeries(plot: string): string {
  const kind = plot.replace(/(?:3D)?Chart$/, '');
  if (kind === 'stock') return 'line';
  return kind === 'doughnut' || kind === 'ofPie' ? 'pie' : kind;
}
