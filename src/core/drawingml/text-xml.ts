// §21.1.2 — the words of a shape as DrawingML writes them: those of a shape on a
// sheet and of one in a locked canvas, which know no style and no list of the
// document's.

import type {
  BodyElement,
  Paragraph,
  ParagraphProperties,
  Run,
  RunProperties,
  UnderlineStyle,
} from '@/core/document-model';

import { gradFillXml, shadowXml, srgbXml } from '@/core/drawingml/fill-xml';
import { EMU_PER_PT } from '@/core/drawingml/shape-render';
import { withSymbolsRead } from '@/core/drawingml/symbol-text';
import { escapeAttr, escapeXml } from '@/core/xml-escape';

/** What such text cannot hold, in the words a loss reports it by. */
export type DrawnTextLoss =
  | 'a table'
  | 'a drawing'
  | 'an equation'
  | 'a list marker'
  | 'a border or a fill'
  | 'a field'
  | 'a link'
  | 'a note';

type TellLoss = (what: DrawnTextLoss) => void;

const ALGN: Readonly<Record<string, string>> = {
  left: 'l',
  center: 'ctr',
  right: 'r',
  both: 'just',
  distribute: 'dist',
};

/** §20.1.10.82 ST_TextUnderlineType — the kinds DrawingML names otherwise than Word. */
const UNDERLINE: { readonly [K in UnderlineStyle]?: string } = {
  single: 'sng',
  double: 'dbl',
  thick: 'heavy',
  dashDotHeavy: 'dotDashHeavy',
  dashDotDotHeavy: 'dotDotDashHeavy',
  wave: 'wavy',
  wavyDouble: 'wavyDbl',
};

/**
 * The paragraphs of a shape's words.
 *
 * @param content The words. What a paragraph and a run state is written, no more.
 * @param lose    Told of what such text cannot hold.
 * @returns The `a:p` elements, one at least.
 */
export function drawnParagraphsXml(content: ReadonlyArray<BodyElement>, lose: TellLoss): string {
  const paragraphs = paragraphsOf(content, lose);
  const list = new ListMarkers(paragraphs);
  return paragraphs.map((p) => paragraphXml(p, list, lose)).join('') || '<a:p/>';
}

/** The paragraphs of a text, those of its tables one after another. */
function paragraphsOf(content: ReadonlyArray<BodyElement>, lose: TellLoss): Array<Paragraph> {
  return content.flatMap((el): Array<Paragraph> => {
    if (el.kind === 'paragraph') return [el.paragraph];
    if (el.kind !== 'table') {
      lose('a drawing');
      return [];
    }
    lose('a table');
    return el.table.rows.flatMap((row) =>
      row.cells.flatMap((cell) => paragraphsOf(cell.content, lose)),
    );
  });
}

function paragraphXml(paragraph: Paragraph, list: ListMarkers, lose: TellLoss): string {
  const { properties: p, runs } = paragraph;
  if (p.numbering !== undefined) lose('a list marker');
  if (p.borders !== undefined || p.shading !== undefined) lose('a border or a fill');
  const marker = list.next(paragraph);
  const words = runs.filter((run) => run.listMarker !== true);
  for (const { inlineImage } of runs) if (inlineImage !== undefined) lose('a drawing');
  const emu = (name: string, v: number | undefined, isSaid = false): string =>
    v || isSaid ? ` ${name}="${emuOf(v ?? 0)}"` : '';
  const points = (tag: string, v: number | undefined): string =>
    v ? `<a:${tag}><a:spcPts val="${String(Math.round(v * 100))}"/></a:${tag}>` : '';
  const { spacingLine: line, spacingLineRule: rule } = p;
  const spacing =
    rule === 'exact'
      ? points('lnSpc', line)
      : rule === 'auto' && line !== undefined && line !== 12
        ? `<a:lnSpc><a:spcPct val="${String(Math.round((line / 12) * 100000))}"/></a:lnSpc>`
        : '';
  const hasTabs = words.some((run) => run.text.includes('\t'));
  // A level has indents of its own, which a paragraph of it that has none says.
  const isDeeper = marker !== undefined && marker.level > 0;
  const attrs =
    emu('marL', p.indentLeft, isDeeper) +
    emu('marR', p.indentRight) +
    (isDeeper ? ` lvl="${String(marker.level)}"` : '') +
    emu('indent', p.indentFirstLine, isDeeper) +
    sideAttr(p) +
    (hasTabs && p.defaultTabStopPt ? ` defTabSz="${emuOf(p.defaultTabStopPt)}"` : '') +
    (p.bidi ? ' rtl="1"' : '');
  const inner =
    spacing +
    points('spcBef', p.spacingBefore) +
    points('spcAft', p.spacingAfter) +
    (marker?.xml ?? '') +
    (hasTabs ? tabsXml(p) : '');
  const pPr = inner !== '' ? `<a:pPr${attrs}>${inner}</a:pPr>` : attrs && `<a:pPr${attrs}/>`;
  return (
    `<a:p>${pPr}${words.map((run) => runXml(run, lose)).join('')}` +
    `${p.runProperties ? runPrXml('a:endParaRPr', p.runProperties) : ''}</a:p>`
  );
}

const emuOf = (points: number): string => String(Math.round(points * EMU_PER_PT));

// §21.1.2.2.7 `@algn` names a side of the box, a `bidi` paragraph's "left" its start.
function sideAttr({ alignment, bidi }: ParagraphProperties): string {
  if (alignment === undefined) return '';
  const side = ALGN[alignment] ?? 'l';
  return ` algn="${bidi ? (side === 'l' ? 'r' : side === 'r' ? 'l' : side) : side}"`;
}

const TAB_ALGN: Readonly<Record<string, string>> = { center: 'ctr', right: 'r', decimal: 'dec' };

// §21.1.2.2.14 `a:tabLst`.
function tabsXml({ tabs }: ParagraphProperties): string {
  if (!tabs || tabs.length === 0) return '';
  const xml = tabs.map(
    (tab) => `<a:tab pos="${emuOf(tab.positionPt)}" algn="${TAB_ALGN[tab.alignment] ?? 'l'}"/>`,
  );
  return `<a:tabLst>${xml.join('')}</a:tabLst>`;
}

/** How deep in its list a paragraph is, from 0, and its marker's elements. */
interface Marker {
  readonly level: number;
  readonly xml: string;
}

/**
 * The bullets and the numbers of a text's paragraphs, which the tree has as runs.
 * A paragraph is as deep in the list as it is indented among the others of it.
 */
class ListMarkers {
  private readonly indents: ReadonlyArray<number>;
  /** Of each level the number its list begins with, how it is set, and the next one. */
  private readonly counted: Array<Counted | undefined> = [];
  private asked = 0;

  constructor(private readonly paragraphs: ReadonlyArray<Paragraph>) {
    const listed = paragraphs.filter((p) => p.runs.some((run) => run.listMarker === true));
    const indents = listed.map((p) => p.properties.indentLeft ?? 0);
    this.indents = [...new Set(indents)].sort((a, b) => a - b).slice(0, 9);
  }

  /** The marker of the paragraph after those asked about before. */
  next(paragraph: Paragraph): Marker | undefined {
    this.asked++;
    const { runs } = paragraph;
    const [marker] = runs.filter((run) => run.listMarker === true);
    if (!marker) return isEmpty(paragraph) ? this.passedOver(paragraph) : undefined;
    const level = this.levelOf(paragraph);
    const led = runs.find((run) => run.listMarker !== true)?.properties;
    return {
      level,
      xml: markerLook(marker.properties, led) + this.kind(markerText(paragraph), level),
    };
  }

  private levelOf({ properties }: Paragraph): number {
    return Math.max(0, this.indents.indexOf(properties.indentLeft ?? 0));
  }

  // An empty paragraph shows no number and takes none, but ends the list it stands in
  // unless it says the same of its numbers. It does where the next words go on in it.
  private passedOver(paragraph: Paragraph): Marker | undefined {
    const after = this.paragraphs.slice(this.asked).find((one) => !isEmpty(one));
    const level = after && this.levelOf(after);
    const open = level === undefined ? undefined : this.counted[level];
    const { type, number } = numberOf(after ? markerText(after) : '');
    const goesOn = open !== undefined && open.type === type && open.next === number;
    if (!goesOn || (paragraph.listPlace?.level ?? this.levelOf(paragraph)) !== level) {
      return undefined;
    }
    return { level, xml: autoNumXml(open) };
  }

  // §21.1.2.4.1 `a:buAutoNum`, §21.1.2.4.3 `a:buChar`. Paragraphs of one list say
  // the same number to begin with, and are counted on.
  private kind(text: string, level: number): string {
    this.counted.length = level + 1;
    const { type, number } = numberOf(text);
    if (number === undefined) {
      this.counted[level] = undefined;
      return `<a:buChar char="${escapeAttr(text || '•')}"/>`;
    }
    const before = this.counted[level];
    const isNext = before?.type === type && before.next === number;
    const counted = { type, startAt: isNext ? before.startAt : number, next: number + 1 };
    this.counted[level] = counted;
    return autoNumXml(counted);
  }
}

/** A list that is open: how its numbers are set, its first one and the next. */
interface Counted {
  readonly type: string;
  readonly startAt: number;
  readonly next: number;
}

const autoNumXml = ({ type, startAt }: Counted): string =>
  `<a:buAutoNum type="${type}"${startAt > 1 ? ` startAt="${String(startAt)}"` : ''}/>`;

const markerText = ({ runs }: Paragraph): string =>
  runs
    .filter((run) => run.listMarker === true)
    .map((run) => run.text)
    .join('')
    .trim();

const isEmpty = ({ runs }: Paragraph): boolean => runs.every((run) => run.text === '');

/** A marker's number and how it is set; no number for one that is none. */
function numberOf(marker: string): { readonly type: string; readonly number?: number } {
  const [, digits, after] = /^(\d{1,5})([.)]?)$/.exec(marker) ?? [];
  const type = after === '.' ? 'arabicPeriod' : after === ')' ? 'arabicParenR' : 'arabicPlain';
  return digits === undefined ? { type } : { type, number: Number(digits) };
}

// §21.1.2.4.4/.5/.10 — how a marker looks, where it is not as the words after it.
function markerLook(own: RunProperties, words: RunProperties = {}): string {
  const [colorHex, sizePt, face] = [own.colorHex, own.fontSizePt, own.fontFamily?.ascii];
  return (
    (colorHex !== undefined && colorHex !== words.colorHex
      ? `<a:buClr>${srgbXml(colorHex, undefined)}</a:buClr>`
      : '') +
    (sizePt !== undefined && sizePt !== words.fontSizePt
      ? `<a:buSzPts val="${String(Math.round(sizePt * 100))}"/>`
      : '') +
    (face !== undefined && face !== words.fontFamily?.ascii
      ? `<a:buFont typeface="${escapeAttr(face)}"/>`
      : '')
  );
}

function runXml(run: Run, lose: TellLoss): string {
  if (run.properties.hidden === true) return '';
  if (run.math !== undefined) lose('an equation');
  if (run.field !== undefined) lose('a field');
  if (run.href !== undefined || run.anchor !== undefined) lose('a link');
  if (run.footnoteRef !== undefined || run.endnoteRef !== undefined) lose('a note');
  const { text, besides } = codesOf(run);
  const rPr = runPrXml('a:rPr', run.properties, besides);
  return text
    .split('\n')
    .map((line) => (line === '' ? '' : `<a:r>${rPr}<a:t>${escapeXml(line)}</a:t></a:r>`))
    .join(`<a:br>${rPr}</a:br>`);
}

// What a symbol font drew was read as what it shows, and stands in the file as the font's own
// codes: a tick as the `ü` of Wingdings, which the run names as its font or beside it (`a:sym`,
// §21.1.2.3.10). Words that are no longer those the codes were read as are words.
function codesOf(run: Run): { readonly text: string; readonly besides?: string } {
  const { text, writtenAs, symbolFont } = run;
  if (writtenAs === undefined || symbolFont === undefined) return { text };
  const [read, ...more] = withSymbolsRead(
    { text: writtenAs, properties: run.properties },
    symbolFont,
  );
  if (more.length > 0 || read?.text !== text) return { text };
  return symbolFont === run.properties.fontFamily?.ascii
    ? { text: writtenAs }
    : { text: writtenAs, besides: symbolFont };
}

/** §21.1.2.3.9 `a:rPr` — how a run looks, as far as it says so, and the font of its symbols. */
function runPrXml(tag: 'a:rPr' | 'a:endParaRPr', r: RunProperties, symbolFont?: string): string {
  const lang = r.lang ?? r.eastAsianLang;
  const hundredths = (name: string, v: number | undefined): string =>
    v === undefined ? '' : ` ${name}="${String(Math.round(v * 100))}"`;
  const flag = (name: string, v: boolean | undefined): string =>
    v === undefined ? '' : ` ${name}="${v ? '1' : '0'}"`;
  const isRuled = r.underline !== undefined && r.underline !== 'none';
  const attrs =
    (lang ? ` lang="${escapeAttr(lang)}"` : '') +
    hundredths('sz', r.fontSizePt) +
    flag('b', r.bold) +
    flag('i', r.italic) +
    (isRuled ? ` u="${UNDERLINE[r.underline] ?? r.underline}"` : '') +
    (r.strike ? ` strike="${r.doubleStrike === true ? 'dblStrike' : 'sngStrike'}"` : '') +
    hundredths('kern', r.kerningMinPt) +
    (r.caps ? ' cap="all"' : r.smallCaps ? ' cap="small"' : '') +
    (r.letterSpacingPt ? hundredths('spc', r.letterSpacingPt) : '') +
    raisedAttr(r);
  const face = (name: string, typeface: string | undefined): string =>
    typeface ? `<a:${name} typeface="${escapeAttr(typeface)}"/>` : '';
  const { ascii, eastAsia, cs } = r.fontFamily ?? {};
  const inner =
    letterPaint(r) +
    shadowXml(r.letterShadow) +
    (r.highlightColorHex !== undefined
      ? `<a:highlight>${srgbXml(r.highlightColorHex, undefined)}</a:highlight>`
      : '') +
    (isRuled && r.underlineColorHex !== undefined
      ? `<a:uFill><a:solidFill>${srgbXml(r.underlineColorHex, undefined)}</a:solidFill></a:uFill>`
      : '') +
    face('latin', ascii) +
    face('ea', eastAsia) +
    face('cs', cs) +
    face('sym', symbolFont);
  return inner === '' ? `<${tag}${attrs}/>` : `<${tag}${attrs}>${inner}</${tag}>`;
}

// How far off its line a run stands, in thousandths of a percent of its size.
function raisedAttr({ verticalAlign, scriptRise }: RunProperties): string {
  if (verticalAlign !== 'superscript' && verticalAlign !== 'subscript') return '';
  const share = scriptRise ?? (verticalAlign === 'superscript' ? 0.3 : -0.25);
  return ` baseline="${String(Math.round(share * 100000))}"`;
}

// The line round the letters and what fills them.
function letterPaint({ textOutline, textGradient, textAlpha, colorHex }: RunProperties): string {
  const outline =
    textOutline && textOutline.widthPt > 0
      ? `<a:ln w="${emuOf(textOutline.widthPt)}"><a:solidFill>${srgbXml(textOutline.colorHex, undefined)}</a:solidFill></a:ln>`
      : '';
  const fill = textGradient
    ? gradFillXml(textGradient, textAlpha)
    : textAlpha === 0
      ? '<a:noFill/>'
      : colorHex !== undefined
        ? `<a:solidFill>${srgbXml(colorHex, textAlpha)}</a:solidFill>`
        : '';
  return outline + fill;
}
