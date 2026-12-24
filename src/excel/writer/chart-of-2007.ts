// A chart of Office 2007 as it is to stand in a workbook that does not say so.
//
// What a chart leaves out is off in a file of Office 2007 and on in any other: Excel goes
// by the version in `docProps/app.xml` (our prints of 2026-12-23, probes ch12 and ch13). A
// written workbook names no program, so its axes would be gone, its lines bent and its
// legend over the plot. What such a chart left unsaid is said here, where the schema has it.

import { chartStyleXml } from '@/core/drawingml/chart-serializer';
import { TAG, contentOf, kindOfSeries } from '@/excel/writer/chart-content';

type Values = Readonly<Record<string, string>>;

const off = (names: string): Values =>
  Object.fromEntries(names.split(' ').map((name) => [name, '0']));

const AXIS: Values = { ...off('delete'), majorTickMark: 'out', minorTickMark: 'none' };
const LABELS = off('showLegendKey showVal showCatName showSerName showPercent showBubbleSize');

/**
 * What an element holds in Office 2007 though it is not there. Measured: the axes' own, the
 * overlays, the title made up, the corners, the blanks, colours by point, bent lines, bars
 * turned round, parts of labels, angles. The rest, by the same rule, is inferred.
 */
const UNSAID: Readonly<Record<string, Values>> = {
  chartSpace: off('roundedCorners'),
  chart: { ...off('autoTitleDeleted'), dispBlanksAs: 'gap' },
  title: off('overlay'),
  legend: off('overlay'),
  catAx: { ...AXIS, ...off('auto noMultiLvlLbl') },
  dateAx: { ...AXIS, ...off('auto') },
  valAx: AXIS,
  serAx: AXIS,
  dTable: off('showHorzBorder showVertBorder showOutline showKeys'),
  view3D: { rotX: '15', rotY: '20', ...off('rAngAx') },
  bubbleChart: off('varyColors showNegBubbles'),
  surfaceChart: off('wireframe'),
  surface3DChart: off('wireframe'),
  stockChart: {},
  trendline: off('dispRSqr dispEq'),
  errBars: off('noEndCap'),
  'bar ser': off('invertIfNegative'),
  'bubble ser': off('invertIfNegative bubble3D'),
  'line ser': off('smooth'),
  'scatter ser': off('smooth'),
  'bar dPt': off('invertIfNegative'),
  'bubble dPt': off('invertIfNegative bubble3D'),
  'pie dLbls': { ...LABELS, ...off('showLeaderLines') },
  dLbls: LABELS,
  dLbl: LABELS,
};

/** An element that is open, and where its children begin. */
interface Open {
  readonly name: string;
  readonly from: number;
  readonly children: Array<{ readonly name: string; readonly at: number }>;
}

/** A text to put in, over what stands from one place to another. */
interface Edit {
  readonly from: number;
  readonly to: number;
  readonly text: string;
}

/**
 * Say in a chart what it left to Office 2007.
 *
 * @param xml   The chart's part, which `knownChart` has looked through.
 * @param style The number of its style, §21.2.2.202.
 * @returns It, with every switch and mark said that a reader would take otherwise; undefined
 *          where labels leave out what those around them show, which is not known to be off.
 */
export function withOffice2007Said(xml: string, style: number): string | undefined {
  const edits: Array<Edit> = [];
  const shown: Array<{ readonly name: string; readonly around: Open }> = [];
  const unsaid: Array<{ readonly name: string; readonly within: ReadonlyArray<Open> }> = [];
  const open: Array<Open> = [];
  const isPie3D = xml.includes('<c:pie3DChart>');
  for (const { 0: tag, 1: close, 2: prefix, 3: local = '', 5: alone, index } of xml.matchAll(TAG)) {
    const name = prefix === 'c' || prefix === 'mc' ? local : `${prefix ?? ''}:${local}`;
    if (close !== '/') {
      open.at(-1)?.children.push({ name, at: index });
      open.push({ name, from: index, children: [] });
      if (alone !== '/') continue;
    }
    const element = open.pop();
    if (!element) return xml;
    // An empty element is opened for what it gets.
    const end = alone === '/' ? element.from + tag.length : index;
    const said = saidIn(element, open, end, { style, isPie3D });
    if (/^dLbls?$/.test(name) && !element.children.some((child) => child.name === 'delete')) {
      const within = [...open];
      unsaid.push(...Object.keys(LABELS).map((label) => ({ name: label, within })));
      for (const child of element.children) {
        const isSaid = unsaid.findIndex((o) => o.within === within && o.name === child.name);
        if (isSaid < 0) continue;
        unsaid.splice(isSaid, 1);
        if (name === 'dLbls' && !/^<[^>]* val="(?:0|false)"/.test(xml.slice(child.at))) {
          shown.push({ name: child.name, around: open.at(-1)! });
        }
      }
    }
    if (alone !== '/') edits.push(...said);
    else if (said.length > 0) {
      const text = `${tag.replace(/\s*\/>$/, '>')}${said.map((one) => one.text).join('')}</c:${name}>`;
      edits.push({ from: element.from, to: end, text });
    }
  }
  if (shown.some((on) => unsaid.some((o) => o.name === on.name && o.within.includes(on.around)))) {
    return undefined;
  }
  // What goes before an element goes before what replaces it.
  edits.sort((a, b) => a.from - b.from || a.to - b.to);
  let out = '';
  let past = 0;
  for (const { from, to, text } of edits) {
    out += xml.slice(past, from) + text;
    past = to;
  }
  return out + xml.slice(past);
}

/** What an element gets, each before the first of its children that the schema has after it. */
function saidIn(
  { name, children }: Open,
  parents: ReadonlyArray<Open>,
  end: number,
  { style, isPie3D }: { readonly style: number; readonly isPie3D: boolean },
): ReadonlyArray<Edit> {
  const plot = parents.find((one) => one.name.endsWith('Chart'))?.name ?? '';
  const kind = kindOfSeries(plot);
  const values =
    UNSAID[`${kind} ${name}`] ?? UNSAID[name] ?? (name.endsWith('Chart') ? off('varyColors') : {});
  const has = (child: string): boolean => children.some((one) => one.name === child);
  // Labels that are deleted say nothing else.
  if (/^dLbls?$/.test(name) && has('delete')) return [];
  const order: ReadonlyArray<string> =
    contentOf(parents.at(-1)?.name ?? '', name).match(/[A-Za-z]\w*/g) ?? [];
  const before = (child: string): number =>
    children.find((one) => order.indexOf(one.name) > order.indexOf(child))?.at ?? end;
  const edits = Object.entries(values)
    .filter(([child]) => !has(child))
    .map(([child, value]): Edit => {
      const val = child === 'rotY' && isPie3D ? '0' : value;
      return { from: before(child), to: before(child), text: `<c:${child} val="${val}"/>` };
    });
  // The grey rules of 2007 are told by Office 2010's word for the style.
  if (name === 'chartSpace' && !has('AlternateContent')) {
    const from = children.find((one) => one.name === 'style')?.at ?? before('style');
    const to = has('style') ? children[children.findIndex((one) => one.at === from) + 1]!.at : from;
    edits.push({ from, to, text: chartStyleXml({ style, greyRules: true }) });
  }
  return edits.sort((a, b) => a.from - b.from);
}
