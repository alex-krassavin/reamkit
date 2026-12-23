// §20.1.2.2.41 `a:txSp` — the words of a shape in a locked canvas (§20.3), which
// are DrawingML's and know no paragraph, style or list of the document's.

import type {
  BodyElement,
  Paragraph,
  Run,
  ShapeTextBody,
  UnderlineStyle,
} from '@/core/document-model';
import type { ResolvedParagraphProperties, ResolvedRunProperties } from '@/core/style-cascade';
import { escapeAttr, escapeXml } from '@/word/xml-escape';

/** What such text cannot hold, in the words a loss reports it by. */
export type CanvasTextLoss =
  | 'a table'
  | 'a drawing'
  | 'an equation'
  | 'a list marker'
  | 'a border or a fill'
  | 'a field'
  | 'a link'
  | 'a note';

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
 * The `a:txSp` of a shape in a locked canvas.
 *
 * @param text   The shape's text, its properties resolved.
 * @param bodyPr The `a:bodyPr` that places it.
 * @param lose   Told of what it cannot hold.
 */
export function canvasTextXml(
  text: ShapeTextBody,
  bodyPr: string,
  lose: (what: CanvasTextLoss) => void,
): string {
  const paragraphs = paragraphsOf(text.content, lose).map((p) => paragraphXml(p, lose));
  return (
    `<a:txSp><a:txBody>${bodyPr}<a:lstStyle/>${paragraphs.join('') || '<a:p/>'}</a:txBody>` +
    '<a:useSpRect/></a:txSp>'
  );
}

/** The paragraphs of a text, those of its tables one after another. */
function paragraphsOf(
  content: ReadonlyArray<BodyElement>,
  lose: (what: CanvasTextLoss) => void,
): Array<Paragraph> {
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

function paragraphXml(paragraph: Paragraph, lose: (what: CanvasTextLoss) => void): string {
  const p = paragraph.properties as ResolvedParagraphProperties;
  if (paragraph.properties.numbering !== undefined) lose('a list marker');
  if (p.borders !== undefined || p.shading !== undefined) lose('a border or a fill');
  const emu = (name: string, v: number): string =>
    v !== 0 ? ` ${name}="${String(Math.round(v * 12700))}"` : '';
  const points = (tag: string, v: number): string =>
    v !== 0 ? `<a:${tag}><a:spcPts val="${String(Math.round(v * 100))}"/></a:${tag}>` : '';
  const spacing =
    p.spacingLineRule === 'exact'
      ? points('lnSpc', p.spacingLine)
      : p.spacingLineRule === 'auto' && p.spacingLine !== 12
        ? `<a:lnSpc><a:spcPct val="${String(Math.round((p.spacingLine / 12) * 100000))}"/></a:lnSpc>`
        : '';
  const attrs =
    emu('marL', p.indentLeft) +
    emu('marR', p.indentRight) +
    emu('indent', p.indentFirstLine) +
    ` algn="${ALGN[p.alignment] ?? 'l'}"` +
    (p.bidi ? ' rtl="1"' : '');
  const inner = spacing + points('spcBef', p.spacingBefore) + points('spcAft', p.spacingAfter);
  const pPr = inner === '' ? `<a:pPr${attrs}/>` : `<a:pPr${attrs}>${inner}</a:pPr>`;
  const mark = paragraph.properties.runProperties as ResolvedRunProperties | undefined;
  return (
    `<a:p>${pPr}${paragraph.runs.map((run) => runXml(run, lose)).join('')}` +
    `${mark ? runPrXml('a:endParaRPr', mark) : ''}</a:p>`
  );
}

function runXml(run: Run, lose: (what: CanvasTextLoss) => void): string {
  const r = run.properties as ResolvedRunProperties;
  if (r.hidden === true) return '';
  if (run.inlineImage !== undefined) lose('a drawing');
  if (run.math !== undefined) lose('an equation');
  if (run.field !== undefined) lose('a field');
  if (run.href !== undefined || run.anchor !== undefined) lose('a link');
  if (run.footnoteRef !== undefined || run.endnoteRef !== undefined) lose('a note');
  const rPr = runPrXml('a:rPr', r);
  return run.text
    .split('\n')
    .map((line) => (line === '' ? '' : `<a:r>${rPr}<a:t>${escapeXml(line)}</a:t></a:r>`))
    .join(`<a:br>${rPr}</a:br>`);
}

/** §21.1.2.3.9 `a:rPr` — how a run looks, stated in full: a canvas has no styles to take it from. */
function runPrXml(tag: 'a:rPr' | 'a:endParaRPr', r: ResolvedRunProperties): string {
  const raised =
    r.verticalAlign === 'superscript' ? 30000 : r.verticalAlign === 'subscript' ? -25000 : 0;
  const attrs =
    (r.lang ? ` lang="${escapeAttr(r.lang)}"` : '') +
    ` sz="${String(Math.round(r.fontSizePt * 100))}" b="${r.bold ? '1' : '0'}" i="${r.italic ? '1' : '0'}"` +
    (r.underline === 'none' ? '' : ` u="${UNDERLINE[r.underline] ?? r.underline}"`) +
    (r.strike ? ' strike="sngStrike"' : '') +
    (r.caps ? ' cap="all"' : r.smallCaps ? ' cap="small"' : '') +
    (r.letterSpacingPt ? ` spc="${String(Math.round(r.letterSpacingPt * 100))}"` : '') +
    (raised !== 0 ? ` baseline="${String(raised)}"` : '');
  const face = (name: string, typeface: string | undefined): string =>
    typeface ? `<a:${name} typeface="${escapeAttr(typeface)}"/>` : '';
  const { ascii, eastAsia, cs } = r.fontFamily;
  return (
    `<${tag}${attrs}><a:solidFill><a:srgbClr val="${r.colorHex}"/></a:solidFill>` +
    `${face('latin', ascii)}${face('ea', eastAsia)}${face('cs', cs)}</${tag}>`
  );
}
