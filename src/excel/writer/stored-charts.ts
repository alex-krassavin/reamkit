// The charts of a workbook as its file had them, for one that is written from the tree.
//
// The tree has of a chart what is drawn. A written workbook is to have the rest as well: its
// page setup, the colours that follow the theme, the look Excel offers for it. So a chart
// nobody has changed goes back as its part is, and one whose cells hold something else now
// with its copies of those written anew. One with anything in it that is not on the list
// (chart-content.ts), or that a caller has changed, is written from the tree.

import { XMLParser } from 'fast-xml-parser';
import type { Chart } from '@/core/document-model';
import type { ChartCellSource } from '@/core/drawingml/chart-caches';
import type { SheetDoc } from '@/core/ir/sheet';
import type { StoredPart } from '@/core/opc';
import type { PoNode, PoTree } from '@/core/po-helpers';

import { withCellCaches } from '@/core/drawingml/chart-caches';
import { pointsPerSeries } from '@/core/drawingml/chart-parser';
import { poAttrs, poChildren, poIs, poTag, poText } from '@/core/po-helpers';
import { sameTree } from '@/core/same-tree';
import { knownChart } from '@/excel/writer/chart-content';
import { withOffice2007Said } from '@/excel/writer/chart-of-2007';
import { escapeAttr, escapeText } from '@/excel/writer/xml';

/** A name with a pair of brackets after it, or a bar: a function to work out, or another program (DDE). */
const ASKS = /[\w.]\(|\|/;

const parser = new XMLParser({
  htmlEntities: true,
  ignoreAttributes: false,
  attributeNamePrefix: '@_',
  preserveOrder: true,
  parseAttributeValue: false,
  parseTagValue: false,
  trimValues: false,
});

/** A copy a chart has of cells: as it was, to be written anew, or left out; undefined, not known. */
type Copy = 'same' | 'anew' | 'none' | undefined;

/** A chart as its file had it. */
export interface StoredChart {
  readonly part: StoredPart;
  /** Whether it has no copy of cells it names in a way not read here. */
  readonly lacksCopies?: true;
}

/** The charts of the file a workbook was read from. */
export class StoredCharts {
  private readonly found = new Map<string, StoredChart | undefined>();

  /**
   * @param parts   Their parts, by the places the tree knows them by; none for a workbook
   *                that is not written in the theme of its file, whose colours they take.
   * @param isOf2007 Whether Office 2007 wrote that file.
   * @param doc     The workbook that is written.
   * @param asItWas It as its file is read.
   * @param isSame  Whether all its cells hold what they did.
   * @param cellsOf What the charts of a workbook read of its cells.
   */
  constructor(
    private readonly parts: ReadonlyMap<string, StoredPart>,
    private readonly isOf2007: boolean,
    private readonly doc: SheetDoc,
    private readonly asItWas: () => SheetDoc,
    private readonly isSame: () => boolean,
    private readonly cellsOf: (doc: SheetDoc) => ChartCellSource,
  ) {}

  /**
   * The part of a chart nobody has changed.
   *
   * @param path  Its place in the file.
   * @param chart The chart, as it is to be written.
   * @returns The chart, with what its cells hold now; undefined for one to write from the tree.
   */
  chartAt(path: string, chart: Chart): StoredChart | undefined {
    if (!this.found.has(path)) this.found.set(path, this.find(path, chart));
    return this.found.get(path);
  }

  /**
   * What a chart that is written from the tree has no more.
   *
   * @param path    Its place in the file.
   * @param written The part it is written as.
   * @returns What that is, in words; nothing for a chart of no file.
   */
  leftOf(path: string, written: string): ReadonlyArray<string> {
    const part = this.parts.get(path);
    if (!part) return [];
    const text = new TextDecoder().decode(part.data);
    // What a pivot chart keeps for the series its table does not show now is a part of the tie.
    const [before = '', ...rest] = text.split('<c:pivotFmts>');
    const was = namesIn(before + rest.map((r) => r.split('</c:pivotFmts>').at(-1)).join(''));
    const is = namesIn(written);
    const gone = [...was].filter((name) => !is.has(name));
    const said = SAID.filter(([element]) => gone.includes(element)).map(([, words]) => words);
    const others = gone.filter((name) => !UNSAID.has(name) && !SAID.some(([el]) => el === name));
    return [
      ...said,
      ...(part.relationships.some(({ type }) => /\/chart(?:Color)?Style$/.test(type))
        ? ['the look Excel offers for it']
        : []),
      ...others.map((name) => `"${name}"`),
    ];
  }

  private find(path: string, chart: Chart): StoredChart | undefined {
    const part = this.parts.get(path);
    const known = part && knownChart(part.data);
    if (!known) return undefined;
    const was = this.asItWas();
    if (!sameTree(was.chartData?.get(path), chart) || was.date1904 !== this.doc.date1904) {
      return undefined;
    }
    const xml = this.isOf2007
      ? withOffice2007Said(known.xml, chart.automatic?.style ?? 2)
      : known.xml;
    if (xml === undefined) return undefined;
    const tree = parser.parse(xml) as PoTree;
    const references = referencesIn(tree);
    const [then, now] = [this.cellsOf(was), this.cellsOf(this.doc)];
    const most = pointsPerSeries(countOf(tree, 'c:ser'));
    const copyOf = (formula: string): Copy => {
      const spelled = formula.replace(/'(?:[^']|'')*'/g, (name) =>
        /\[(?!0\])/.test(name) ? '[1]' : '',
      );
      if (ASKS.test(spelled)) return undefined;
      const cells = now.cellsOf(formula, false, most);
      const before = then.cellsOf(formula, false, most);
      if (!cells && !before) return this.copyOfOthers(spelled);
      // One cut short is not known to its end.
      if (!cells || !before || cells.flat().length >= most) return undefined;
      return sameTree(before, cells) &&
        sameTree(then.cellsOf(formula, true, most), now.cellsOf(formula, true, most))
        ? 'same'
        : 'anew';
    };
    const copies = references.map((reference) => copyOf(formulaOf(reference)));
    if (copies.includes(undefined)) return undefined;
    if (known.inExtensions.some((formula) => copyOf(formula) !== 'same')) return undefined;
    if (known.isWhole && xml === known.xml && copies.every((copy) => copy === 'same'))
      return { part };

    const anew = referencesIn(withCellCaches(tree, now, pointsPerSeries));
    const written = referencesOf(xml);
    if (written.length !== references.length || anew.length !== references.length) return undefined;
    let out = '';
    let past = 0;
    written.forEach(({ from, to }, i) => {
      if (copies[i] === 'same') return;
      const reference = references[i]!;
      const is = copies[i] === 'none' ? reference : anew[i]!;
      out += xml.slice(past, from) + referenceXml(reference, is);
      past = to;
    });
    const data = new TextEncoder().encode(out + xml.slice(past));
    return {
      part: { ...part, data },
      ...(copies.includes('none') ? { lacksCopies: true } : {}),
    };
  }

  // The copy of cells that are not found here. Another workbook's goes with the link to it. A
  // name can stand for cells of this one in a way not read, a table's column or a formula:
  // that copy is good only while no cell has changed. What stands for nothing any more, `#REF!`,
  // has the copy alone, and is not to be parted from it.
  private copyOfOthers(formula: string): Copy {
    const was = this.asItWas();
    if (/\[(?!0\])/.test(formula)) {
      return sameTree(was.externalBooks, this.doc.externalBooks) ? 'same' : undefined;
    }
    if (this.isSame() && sameTree(was.definedNames, this.doc.definedNames)) return 'same';
    return formula === '' || formula.includes('#') ? undefined : 'none';
  }
}

/** A chart's own element, by its name with the prefix all of Office gives it. */
const namesIn = (xml: string): ReadonlySet<string> =>
  new Set([...xml.matchAll(/<([\w.-]+:[\w.-]+)/g)].map(([, name]) => name!));

/** What a chart written from the tree lacks, by an element that says so. */
const SAID: ReadonlyArray<readonly [element: string, words: string]> = [
  ['c:pivotSource', 'its tie to a pivot table'],
  ['c:printSettings', 'the page it prints on by itself'],
  ['a:schemeClr', 'colours that follow the theme'],
];

/** What it lacks and says in another way, or what goes with something named already, here or among the chart's own losses. */
const UNSAID: ReadonlySet<string> = new Set(
  [
    'c:lang c:date1904 c:roundedCorners c:showDLblsOverMax c:extLst c:ext c16:uniqueId c:style c14:style',
    'mc:AlternateContent mc:Choice mc:Fallback c:pageMargins c:pageSetup c:headerFooter c:oddHeader',
    'c:oddFooter c:name c:fmtId c:pivotFmts c:pivotFmt c14:pivotOptions c14:dropZoneFilter',
    'c14:dropZoneCategories c14:dropZoneData c14:dropZoneSeries c14:dropZonesVisible c16:pivotOptions16',
    'c16:showExpandCollapseFieldButtons a:lumMod a:lumOff a:tint a:shade a:satMod a:sysClr a:prstClr',
    'a:latin a:ea a:cs a:bodyPr a:lstStyle a:pPr a:defRPr a:endParaRPr a:effectLst a:round a:ln c:layout',
    'c:spPr c:txPr c:f c:strRef c:strCache c:numRef c:numCache c:multiLvlStrRef c:multiLvlStrCache c:lvl',
    'c:formatCode c:ptCount c:pt c:v c:clrMapOvr c:userShapes c:bubble3D c:pictureOptions c:pictureFormat',
    'c:applyToFront c:applyToSides c:applyToEnd c:pictureStackUnit a:blipFill a:blip a:stretch a:fillRect',
    'c:trendline c:trendlineType c:trendlineLbl c:dispRSqr c:dispEq c:forward c:backward c:intercept',
    'c:period c:errBars c:errDir c:errBarType c:errValType c:noEndCap c:plus c:minus',
  ].flatMap((line) => line.split(' ')),
);

const REFERENCES = new Set(['c:numRef', 'c:strRef', 'c:multiLvlStrRef']);
/** §21.2.2.122, .201, .95 — the reference each copy stands in. */
const HOLDS: Readonly<Record<string, string>> = {
  'c:numCache': 'c:numRef',
  'c:strCache': 'c:strRef',
  'c:multiLvlStrCache': 'c:multiLvlStrRef',
};

/** Where the references to cells stand in a chart's text; as many as there are ends of them. */
function referencesOf(xml: string): Array<{ readonly from: number; readonly to: number }> {
  const out: Array<{ from: number; to: number }> = [];
  for (const { 0: start, 1: name, index } of xml.matchAll(/<(c:(?:num|str|multiLvlStr)Ref)>/g)) {
    const end = xml.indexOf(`</${name}>`, index + start.length);
    if (end < 0) break;
    out.push({ from: index, to: end + `</${name}>`.length });
  }
  return out;
}

/** The references to cells of a chart, in the order they are written. */
function referencesIn(tree: PoTree): Array<PoNode> {
  return tree.flatMap((node) =>
    REFERENCES.has(poTag(node) ?? '') ? [node] : referencesIn(poChildren(node)),
  );
}

const countOf = (tree: PoTree, tag: string): number =>
  tree.reduce((n, node) => n + (poIs(node, tag) ? 1 : countOf(poChildren(node), tag)), 0);

const formulaOf = (reference: PoNode): string =>
  poText(poChildren(reference).find((c) => poIs(c, 'c:f'))).trim();

// A reference with the copy of its cells as they are now: none, where they are not worked
// out and the copy that was there is of what they held before.
function referenceXml(was: PoNode, is: PoNode): string {
  const cache = was === is ? undefined : poChildren(is).find((c) => (poTag(c) ?? '') in HOLDS);
  const tag = cache ? HOLDS[poTag(cache)!]! : poTag(was)!;
  return `<${tag}><c:f>${escapeText(formulaOf(was))}</c:f>${cache ? xmlOf(cache) : ''}</${tag}>`;
}

function xmlOf(node: PoNode): string {
  const tag = poTag(node);
  // A text stands in the tree as a child of its element.
  if (tag === undefined) return escapeText(String(node['#text'] ?? ''));
  const attributes = poAttrs(node).map(([name, value]) => ` ${name}="${escapeAttr(value)}"`);
  const within = poChildren(node).map(xmlOf).join('');
  return `<${tag}${attributes.join('')}${within === '' ? '/>' : `>${within}</${tag}>`}`;
}
