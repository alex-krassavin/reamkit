// HTML writer (ir-design §7): the fourth adapter — and the first one written
// against the FLOW tree. Where the SVG writer crash-tested the PageDoc
// contract, this one crash-tests FlowDoc: a semantic document in a flow
// medium, so there is no pagination, no layout engine and no fonts to embed —
// `Ream.parse(bytes).convert('html')` performs zero I/O.
//
// Stage-6 contract at work: `flow.body` already carries FINAL effective
// properties (the readers materialize list markers and resolve the style
// cascade), so this writer maps values straight to CSS. It still routes every
// property read through the cascade resolver over the EMPTY sheet — on reader
// output that is a memoized identity (the fixpoint registered at parse time),
// and on a hand-built raw tree it degrades to actually resolving, exactly
// like the PDF layout does.
//
// Deliberately out of scope (reported as losses): chart and shape geometry
// (text inside shapes IS emitted), inline math, headers/footers (no fixed
// pages to band them onto). Page-break hints map to CSS `break-before` so
// printing the HTML approximates the source pagination.

import type {
  BodyElement,
  Border,
  CellDataBar,
  CellIcon,
  CellNoteFlag,
  CellSparkline,
  Chart,
  ChartBlock,
  Comment,
  ImageBlock,
  ImageCrop,
  LinkTarget,
  Paragraph,
  ParagraphProperties,
  Run,
  ShapeBlock,
  ShapeDash,
  ShapeShadow,
  ShapeTextBody,
  ShapeTransform,
  Table,
  TableCell,
  TableRow,
} from '@/core/document-model';
import type {
  ChartLabel,
  ChartPolygon,
  ChartPolyline,
  ChartRect,
  ChartWedge,
  ScenePieces,
} from '@/core/drawingml/chart-geometry';
import type { PathBox, ShapeGradient, StrokeStyle, VectorPath } from '@/core/vector';
import type { ResolvedParagraphProperties, ResolvedRunProperties } from '@/core/style-cascade';
import type { DocumentWriter, WriteResult } from '@/core/ir/adapters';
import type { FamilyKey } from '@/core/fonts/remote-fonts';
import type { FillPage } from '@/html/chart-fills';
import type { ShapePicture } from '@/html/shape-picture';
import type { CellLean } from '@/core/document-model/leaned-row';
import type { FlowDoc } from '@/core/ir/flow';
import type { NoteLabels } from '@/core/numbering';
import type { Loss, Pt, ResourceId, ResourceStore } from '@/core/ir';
import type { PictureColors } from '@/core/drawingml/picture-colors';
import type { PictureLoss } from '@/core/web-picture';
import type { SvgKit } from '@/html/metafile-svg';
import type { AskedColumn } from '@/layout/word-table-columns';
import type { LetterScript, ScriptPlace } from '@/core/fonts/letter-scripts';
import { buildSparkline } from '@/core/drawingml/sparkline-geometry';

import { toBase64 } from '@/core/bytes';
import { buildChartScene } from '@/core/drawingml/chart-geometry';
import { endedLine } from '@/core/drawingml/line-ends';
import { drawnGradient, fillByShape } from '@/core/drawingml/office-shade';
import {
  DEFAULT_INSET_LR_PT,
  DEFAULT_INSET_TB_PT,
  buildShapePaths,
  buildShapeTransform,
  buildStroke,
  gradientSvgDef,
  gradientToSolid,
  paintedParts,
  shapeTextRect,
} from '@/core/drawingml/shape-render';
import { filledPaths, flipTransform, svgPathData } from '@/core/vector';
import { cellIconPrims, cellIconSide } from '@/core/drawingml/cell-icon';
import { isUnplayed, metafileOf } from '@/core/metafile/read';
import { metafileSvg } from '@/html/metafile-svg';
import { BEHIND_THE_PAGES, webPicture } from '@/core/web-picture';
import { gradientBoxOf, hasFadingStops, pathsBox } from '@/core/drawingml/gradient-axis';
import { outerSpaces } from '@/core/drawingml/outer-spaces';
import {
  castShadow,
  shadowOfLetters,
  shadowParts,
  shadowSigma,
} from '@/core/drawingml/shape-shadow';
import { pictureFilter } from '@/core/drawingml/picture-filter';
import { pictureSvgDef, shadowSvg } from '@/core/drawingml/shadow-svg';
import { languageTag } from '@/core/language-tag';
import { chartShapesAt } from '@/core/document-model/chart-frame';
import { hiddenMarkAt, holdsNothing, withFirstMark } from '@/core/document-model/hidden-cell-mark';
import { leanedRow } from '@/core/document-model/leaned-row';
import { isSmallCapital, smallCapitalPt } from '@/core/document-model/small-capitals';
import { chartFills } from '@/core/drawingml/chart-fill';
import { chartShadowSvg } from '@/html/chart-shadows';
import {
  polygonOutline,
  polylineOutline,
  rectOutline,
  wedgeOutline,
} from '@/core/drawingml/chart-outlines';
import { areaFillAttrs } from '@/html/chart-fills';
import { fmt } from '@/html/css-number';
import {
  growingBox,
  inItsRoom,
  isInItsRoom,
  reachOf,
  shadowOfTurnedWords,
  styleTurnOf,
  turnDegrees,
  unwrappedCss,
  wordsBoxCss,
} from '@/html/turned-shape';
import { leanHtml, turnedCellHtml } from '@/html/turned-cell';
import { withPageSpaces, withoutSpace } from '@/html/block-spaces';
import { withKeptBlanks } from '@/html/kept-blanks';
import { groundCss, leftShare, slidesOf, standsOut } from '@/html/slide-ground';
import { staysWhole } from '@/html/whole-words';
import { shapePicture } from '@/html/shape-picture';
import { tabPieces } from '@/html/tab-boxes';
import { shareThatFits, usuallyWideLetter } from '@/core/drawingml/words-room';
import { textBodySized } from '@/core/drawingml/text-body-sized';
import { flatScriptPlace, wordScriptOf } from '@/core/fonts/letter-scripts';
import { REFUSED_LINK, sanitizeHref } from '@/core/links';
import { askedColumns } from '@/layout/word-table-columns';
import { FEATURES, pt } from '@/core/ir';
import { headingLevelOf } from '@/core/outline';
import { NoteCount, noteFormatsOf, noteNumberingsOf, substituteNoteNumber } from '@/core/numbering';
import { resolveFamilyStyle } from '@/core/fonts/remote-fonts';
import { SLIDE_LINE } from '@/core/fonts/slide-face-lines';
import { excelLineParts } from '@/core/fonts/excel-face-lines';
import { WORD_LINE_BLANKS } from '@/core/fonts/word-bold';
import { wordLineOf } from '@/core/fonts/word-face-lines';
import {
  EMPTY_STYLE_SHEET,
  asksForKerning,
  asksForLigatures,
  documentWithoutHiddenText,
  resolveAutoTextColors,
  resolveAutoTextColorsOfEach,
  resolveMarkProperties,
  resolveParagraphProperties,
  resolveRunProperties,
  runBackgroundHex,
} from '@/core/style-cascade';

/**
 * §17.3.2.6 — a Word document's automatic text colour as Word chooses it,
 * white over a dark background (see `resolveAutoTextColors`): a browser draws
 * text with no colour of its own black on whatever the cell, the box or the
 * paragraph paints, and issue #137's header cell came out black on 25397D.
 * Other sources state their colours, and are left as they are.
 *
 * @param flow The document.
 * @returns The document with those colours stated.
 */
function withAutoTextColors(flow: FlowDoc): FlowDoc {
  if (flow.typesetBy !== 'word') return flow;
  return {
    ...flow,
    body: resolveAutoTextColors(flow.body, EMPTY_STYLE_SHEET),
    ...(flow.footnotes
      ? { footnotes: resolveAutoTextColorsOfEach(flow.footnotes, EMPTY_STYLE_SHEET) }
      : {}),
    ...(flow.endnotes
      ? { endnotes: resolveAutoTextColorsOfEach(flow.endnotes, EMPTY_STYLE_SHEET) }
      : {}),
  };
}

/**
 * Render a {@link FlowDoc} to a self-contained HTML document (ir-design §7).
 *
 * A flow medium: no pagination, no layout engine and no fonts to embed, so this
 * is a pure, zero-I/O transform. `flow.body` already carries FINAL effective
 * properties (the Stage-6 contract), so values map straight to CSS; every read
 * still routes through the cascade resolver over the empty sheet, a memoized
 * identity on reader output. Charts and shapes emit as inline SVG; deliberately
 * out of scope (reported as losses): inline math and headers/footers (no fixed
 * pages to band them onto). Page-break hints map to CSS `break-before`.
 *
 * @param source The format-neutral interlayer document tree.
 * @returns The encoded HTML bytes plus the recorded {@link Loss} list.
 */
export function writeHtml(source: FlowDoc): WriteResult {
  // §17.3.2.41 — hidden text is left out, and with it what Word hides on a web
  // page alone (§17.3.2.44): a table of contents' page numbers.
  const shown = documentWithoutHiddenText(source.body, source, { flowed: true });
  const flow = withAutoTextColors({ ...shown.parts, body: shown.body });
  const losses: Array<Loss> = [];
  const out: Array<string> = [];
  const notes = collectNoteNumbers(flow);
  // §21.1.2.3.9, §17.3.2.19 — the text of a deck and of a Word document is
  // kerned where the file asks for it, and a browser kerns whatever it sets.
  const slides = flow.typesetBy === 'powerpoint' || flow.markersStand === false;
  const widthPt = slides ? slideWidthPt(flow) : contentWidthPt(flow);
  const kernsByRun = slides || flow.typesetBy === 'word';
  const ctx: EmitCtx = {
    ...(slides ? { slides } : {}),
    ...(kernsByRun ? { kernsByRun } : {}),
    ...(flow.typesetBy === 'word' ? { isWord: true } : {}),
    ...(flow.compatibilityMode === undefined ? {} : { compatibilityMode: flow.compatibilityMode }),
    ...(flow.typesetBy === 'excel' ? { isExcel: true } : {}),
    typesetBy: flow.typesetBy,
    ...(flow.adjustLineHeightInTable ? { gridInCells: true } : {}),
    resources: flow.resources,
    losses,
    notes,
    referencedAnchors: collectReferencedAnchors(flow.body),
    ids: { n: 0 },
    back: {},
    metafiles: new Map(),
    chartFills: { count: 0 },
    columnPt: widthPt,
    ...(flow.defaultTabStopPt === undefined ? {} : { tabGridPt: flow.defaultTabStopPt }),
    uses: {},
    grounds: new Map(),
    ...(flow.charts ? { charts: flow.charts } : {}),
  };

  const lang = languageTag(flow.language) ?? 'en-US';
  const title = flow.info?.title ?? 'Document';
  out.push('<!DOCTYPE html>');
  out.push(`<html lang="${escapeAttr(lang)}">`);
  out.push('<head>');
  out.push('<meta charset="utf-8"/>');
  out.push('<meta name="viewport" content="width=device-width, initial-scale=1"/>');
  out.push(`<title>${escapeText(title)}</title>`);
  // The rules a number format's blanks and fills need (CELL_PIECES_CSS), only
  // where a cell has them: every other page stays as it was.
  const pieces = usesCellPieces(flow.body);
  const sheets = flow.sections.some((s) => s.sheet !== undefined);
  const styleAt = out.length;
  out.push('</head>');
  out.push('<body>');
  // A document-shaped column: the first section's content width, like the
  // page the source was authored for (A4 + 1" margins when unspecified —
  // the same fallback the layout engine uses). A workbook laid out for the
  // screen has no page: a sheet is as wide as its columns.
  out.push(sheets ? '<article>' : `<article style="max-width: ${fmt(widthPt)}pt">`);

  if (flow.headersFooters && flow.headersFooters.size > 0) {
    losses.push({
      severity: 'dropped',
      feature: FEATURES.headersFooters,
      detail: 'headers/footers have no fixed pages to band onto in flowed HTML',
    });
  }

  if (flow.pageBackgroundFill?.kind === 'picture') losePicture(ctx, BEHIND_THE_PAGES);

  if (sheets) emitSheets(out, flow, ctx);
  else if (slides) emitSlides(out, flow, ctx);
  else emitSections(out, flow, ctx);

  emitNotesSection(out, flow.footnotes, ctx.notes.footnotes, ctx.notes.labels.footnote, 'fn', ctx);
  emitNotesSection(out, flow.endnotes, ctx.notes.endnotes, ctx.notes.labels.endnote, 'en', ctx);
  emitCommentsSection(out, flow.comments, ctx.notes.comments, ctx);

  out.push('</article>');
  out.push('</body>');
  out.push('</html>');
  const css = [
    sheets && SHEETS_CSS,
    pieces && CELL_PIECES_CSS,
    ctx.uses.tabs && TABS_CSS,
    kernsByRun && UNKERNED_CSS,
    flow.typesetBy === 'word' && UNJOINED_CSS,
    slides && SLIDES_CSS,
    ...[...ctx.grounds].map(([css, name]) => `.${name}{${css}}`),
  ];
  out.splice(styleAt, 0, `<style>${BASE_CSS}${css.filter(Boolean).join('')}</style>`);
  return { bytes: new TextEncoder().encode(out.join('\n')), losses };
}

/**
 * The flow-medium {@link DocumentWriter} adapter (id `'html'`), wrapping
 * {@link writeHtml}, with the set of {@link FEATURES} it renders.
 */
export const htmlWriter: DocumentWriter<FlowDoc> = {
  id: 'html',
  consumes: 'flow',
  supports: new Set([
    FEATURES.text,
    FEATURES.tables,
    FEATURES.tablesNested,
    FEATURES.lists,
    FEATURES.images,
    FEATURES.hyperlinks,
    FEATURES.charts,
    FEATURES.shapes,
    FEATURES.rtl,
    FEATURES.trackedChanges,
  ]),
  write: (doc) => writeHtml(doc),
};

// Paragraph margins are zeroed in the base CSS because the document's own
// resolved spacing is emitted per element; `.tab` renders the tab the list
// markers carry ("1.\t…") as a fixed gap.
/**
 * What a browser's own style sheet makes of a tag is not in the file: a heading is as
 * large and as bold as its letters say, and so is a heading row's cell, and a link is
 * blue and underlined where its letters are.
 */
const BASE_CSS = [
  // A word wider than its line goes on in the next, as on the page, and does not run out of it.
  'body{margin:24pt;color:#000;background:#fff;overflow-wrap:break-word}',
  'article{margin:0 auto}',
  'p,h1,h2,h3,h4,h5,h6,figure{margin:0}',
  'h1,h2,h3,h4,h5,h6{font-size:inherit;font-weight:inherit}',
  'a{color:inherit;text-decoration:none}',
  'a:hover{text-decoration:underline}',
  // Raised and lowered letters stand off the line by themselves and leave it as it is.
  'sup,sub{vertical-align:baseline}',
  'sup span,sub span{line-height:0}',
  'table{border-collapse:collapse}',
  // …but not in a cell, where the browser has half of each rule in the room of the words.
  'td,th{vertical-align:top;overflow-wrap:normal}',
  'th{text-align:inherit;font-weight:inherit}',
  '.tab{display:inline-block;min-width:18pt}',
  'img{vertical-align:baseline}',
  // A worksheet laid out for the screen: its tab's name over a surface that
  // its drawings are placed on.
  '.sheet{margin:0 0 24pt}',
  '.sheet-name{font:600 11pt/1.4 sans-serif;margin:0 0 6pt;color:#333}',
  '.surface{position:relative}',
  // …and over the grid, positioned cells included: a cell flagging its note
  // is one, and it stood over the note's own box.
  '.drawing{z-index:1}',
  '.notes{margin-top:18pt;font-size:smaller}',
  // Each note prints its own mark (a number in its kind's numerals, or a mark
  // of its own): the list adds none.
  '.notes ol{list-style:none;padding:0}',
  '.notes hr{margin:0 0 6pt;border:none;border-top:0.75pt solid #000;width:144pt;margin-left:0}',
  // Comment-range highlight (CM2c) + nested reply indentation (CM4).
  '.comment-range{background:#fff3a3}',
  '.comment-replies{margin-left:18pt}',
  '.comments .resolved>.comment-meta::after{content:" \\2713";color:#3a7d3a}',
].join('');

/**
 * In a worksheet a text cut at the height of its row is not cut at its sides,
 * where a browser can tell the two apart. A word too long for a cell whose text
 * wraps goes on on the next line, as in Excel, and not over the cell beside it.
 */
const SHEETS_CSS = [
  '.sheet .cut{overflow:hidden;overflow:visible clip}',
  '.sheet table{overflow-wrap:break-word}',
].join('');

/** A slide's ground goes as far as what is on it, spaces included, and on paper too. */
const SLIDES_CSS =
  '.slide{display:flow-root;margin:0 0 12pt;-webkit-print-color-adjust:exact;print-color-adjust:exact}';

/** The text of a deck and of a Word document is not kerned but where a run asks for it. */
const UNKERNED_CSS = 'article{font-kerning:none}';

/** …and a Word document's has no ligatures but where a run asks for them (`w14:ligatures`). */
const UNJOINED_CSS = 'article{font-variant-ligatures:no-common-ligatures}';

/**
 * §18.8.31 — what a spreadsheet number format lays out besides text, for the
 * screen (Run.blankWidthOf, Run.fillChar, CellProperties.showHashes).
 *
 * A blank is as wide as the character it keeps room for: that character is
 * drawn, hidden, as the blank's `::before`, and the space the blank reads as
 * is its text — a grid does not render a text of white space alone, so the
 * width is the character's and the page's text still says what the cell says.
 * A plain space would be a third of a digit wide, and none at the end of a line.
 *
 * A fill takes the room its cell's line leaves (the line is a flex box) and
 * repeats its character there: written out more often than any cell needs and
 * broken at every character into lines, of which its height shows only the
 * first, so only WHOLE characters show, as in Excel, set by the cell's
 * alignment in what is left of the room. The box is higher than the cell's line,
 * for what hangs below it, and takes no more room than that; a character of no
 * width gives it a line to stand on the cell's with, where it repeats a blank.
 * Excel sets the text before the `*` with them; here it stays at the left edge,
 * a difference of less than one character. The `#` of a value no section admits
 * are a fill of their own, across the cell and centred, as Excel sets them.
 */
const CELL_PIECES_CSS = [
  '.nf-blank{display:inline-grid}',
  '.nf-blank::before{content:attr(data-w);visibility:hidden}',
  '.nf-line{display:flex;align-items:baseline}',
  '.nf-fill{flex:1 1 0;min-width:0;line-height:1.2;height:1.2em;margin:-0.1em 0;overflow:hidden;white-space:normal;word-break:break-all}',
  '.nf-fill::before,.nf-hashes::before{content:attr(data-fill) "\\200b"}',
  '.nf-hashes{display:block;line-height:1.2;height:1.2em;margin:-0.1em 0;overflow:hidden;white-space:normal;word-break:break-all;text-align:center}',
].join('');

/**
 * What stands before a tab, as wide as the way to its stop (tabPieces). Where the way is
 * filled, with a leader or a line, it is a row: the words, the gap, and what ends at the stop.
 */
const TABS_CSS = [
  '.tab,.mark{display:inline-block;box-sizing:border-box;text-indent:0;text-align:start}',
  // Words a little longer than tabPieces told still end short of the next ones.
  '.tab{padding-inline-end:.2em}',
  '.tab.way{padding:0;display:inline-flex;align-items:flex-end;align-items:last baseline}',
  // From the right: the dots of one line stand under those of another.
  '.gap{flex:1 1 0;inline-size:0;min-inline-size:0;overflow:hidden;white-space:nowrap;direction:rtl}',
  '.gap::before{content:attr(data-fill)}',
  '.end{flex:none}',
].join('');

/** How far a tab may go, in points, on a page as wide as a telephone. */
const SHORT_WAY_PT = 144;

/** How many characters the way to a tab stop is filled with at the most. */
const LONGEST_FILL = 600;

/**
 * How many times a fill's character is written out: enough to cross any cell
 * a sheet is likely to hold, at the narrowest character a fill repeats.
 */
const FILL_REPEAT = 200;

/** Whether any cell of the document shows a number format's blanks, fill or `#`. */
function usesCellPieces(body: ReadonlyArray<BodyElement>): boolean {
  for (const el of body) {
    if (el.kind !== 'table') continue;
    for (const row of el.table.rows) {
      for (const cell of row.cells) {
        if (cell.properties.showHashes === true) return true;
        for (const inner of cell.content) {
          if (inner.kind === 'paragraph') {
            if (
              inner.paragraph.runs.some(
                (r) => r.blankWidthOf !== undefined || r.fillChar !== undefined,
              )
            ) {
              return true;
            }
          } else if (inner.kind === 'table' && usesCellPieces([inner])) {
            return true;
          }
        }
      }
    }
  }
  return false;
}

interface EmitCtx {
  readonly resources: ResourceStore;
  readonly losses: Array<Loss>;
  readonly charts?: ReadonlyMap<string, Chart>;
  // Bookmark names referenced by at least one internal link — only these get
  // id attributes (unreferenced bookmarks are dead weight).
  readonly referencedAnchors: ReadonlySet<string>;
  // Note/comment id → its place in its count, assigned in reading order of
  // references, and what each note's reference and own mark print.
  readonly notes: {
    footnotes: ReadonlyMap<string, number>;
    endnotes: ReadonlyMap<string, number>;
    labels: NoteLabels;
    comments: ReadonlyMap<string, number>;
  };
  /** How many shapes have been drawn: what one defines is named by it. */
  readonly ids: { n: number };
  // Inside a worksheet's surface (Section.sheet): a float is placed where it
  // is anchored, from the surface's top-left corner, instead of in line.
  readonly surface?: boolean;
  /** The drawing has its place there. */
  readonly isPlaced?: true;
  /** The height of a worksheet cell's one line, where its letters are taller than the row. */
  readonly linePt?: number;
  /** How far apart the rows of the document grid are, where the text stands on one (§17.6.5). */
  readonly rowPt?: number;
  /** The cells of a table stand on it too (§17.15.3 `w:adjustLineHeightInTable`). */
  readonly gridInCells?: true;
  /** The letters the lines of the paragraph being written are as high as (lineLetters). */
  readonly letters?: Letters;
  /** How wide the column is that the text stands in, where that is known: not in a cell. */
  readonly columnPt?: number | undefined;
  /** §17.15.1.25 `w:defaultTabStop` — how far apart the automatic stops of the document are. */
  readonly tabGridPt?: Pt;
  /** The drawn grounds of the slides so far, by their rules, and the class of each. */
  readonly grounds: Map<string, string>;
  /** What the page has that needs rules of its own. */
  readonly uses: { tabs?: true };
  /** The metafiles drawn so far: one that comes again is shown again, not written again. */
  readonly metafiles: Map<string, DrawnMetafile>;
  /** Where the chart fills of the page are counted: an id is the whole page's. */
  readonly chartFills: { count: number };
  /** What stands behind the next picture (ShapeBlock.behindPicture), taken by it. */
  readonly back: { of?: ShapeBlock | undefined };
  /** The text is a deck's. */
  readonly slides?: true;
  /** …or a Word document's: kerned only where a run asks for it (UNKERNED_CSS). */
  readonly kernsByRun?: true;
  /**
   * A Word document: a row's height is without the margins of its cells, and an autofit
   * table's columns are what its cells ask for, not what its grid says.
   */
  readonly isWord?: true;
  /** …and the version of Word it is for: before 2013 no letters are joined (`w14:ligatures`). */
  readonly compatibilityMode?: number;
  /** …and a workbook's. */
  readonly isExcel?: true;
  /** The program whose rules set the text of the document. */
  readonly typesetBy: FlowDoc['typesetBy'];
  /** In a shape: a shadow its words state, as a style sheet that turns them has to say it. */
  readonly turnedShadow?: (shadow: ShapeShadow) => ShapeShadow;
  /** …and the shape's own, where the words cast that, said for the same style sheet. */
  readonly shadowOfBox?: ShapeShadow;
}

/** A document's text, section by section: each has its own document grid (§17.6.5). */
function emitSections(out: Array<string>, flow: FlowDoc, ctx: EmitCtx): void {
  let section = 0;
  const body = ctx.isWord ? withPageSpaces(withFirstMark(flow.body), 'document') : flow.body;
  body.forEach((el, i) => {
    while (section < flow.sections.length - 1 && i >= flow.sections[section]!.endIndex) section++;
    const rowPt = flow.sections[section]?.properties.gridLinePitchPt;
    emitBlock(out, el, ctx.isWord && rowPt !== undefined ? { ...ctx, rowPt } : ctx);
  });
}

/** A deck: each slide a section of its own, on its ground. A drawn ground is written once for all that have it. */
function emitSlides(out: Array<string>, flow: FlowDoc, ctx: EmitCtx): void {
  const draw = (shape: ShapeBlock): string =>
    drawnShape(shape, shape.height, true, { ...ctx, ids: { n: 0 } }).svg;
  const slidePt = slideWidthPt(flow);
  for (const { ground, content } of slidesOf(flow.body)) {
    const css = ground ? groundCss(ground, draw) : '';
    const keepsPlaces = standsOut(ground);
    if (css.includes('url(')) {
      const name = ctx.grounds.get(css) ?? `ground${String(ctx.grounds.size + 1)}`;
      ctx.grounds.set(css, name);
      out.push(`<section class="slide ${name}">`);
    } else out.push(`<section class="slide"${css && ` style="${css}"`}>`);
    for (const el of content) {
      const left = keepsPlaces ? leftShare(el, slidePt) : 0;
      if (left > 0) out.push(`<div style="margin-left:${fmt(left * 100)}%">`);
      emitBlock(out, el, ctx);
      if (left > 0) out.push('</div>');
    }
    out.push('</section>');
  }
}

/**
 * A workbook laid out for the screen: each sheet a section of its own, headed
 * by its tab's name, its grid and drawings on one surface. The surface is the
 * positioned box the drawings are placed in, and it is made as large as the
 * furthest of them — a chart below the last row is outside the grid, and a box
 * only as tall as the grid let the next sheet run under it.
 */
function emitSheets(out: Array<string>, flow: FlowDoc, ctx: EmitCtx): void {
  let start = 0;
  for (const section of flow.sections) {
    const els = flow.body.slice(start, section.endIndex);
    start = section.endIndex;
    if (!section.sheet) {
      for (const el of els) emitBlock(out, el, ctx);
      continue;
    }
    const name = section.sheet.name;
    out.push(`<section class="sheet" data-sheet="${escapeAttr(name)}">`);
    out.push(`<h2 class="sheet-name">${escapeText(name)}</h2>`);
    let right = 0;
    let bottom = 0;
    for (const el of els) {
      const at = surfaceBox(el);
      if (!at) continue;
      right = Math.max(right, at.x + at.width);
      bottom = Math.max(bottom, at.y + at.height);
    }
    const reach =
      right > 0 || bottom > 0 ? `min-width:${fmt(right)}pt;min-height:${fmt(bottom)}pt` : '';
    out.push(`<div class="surface"${reach ? ` style="${reach}"` : ''}>`);
    const onSurface: EmitCtx = { ...ctx, surface: true };
    for (const el of els) emitBlock(out, el, onSurface);
    out.push('</div>');
    out.push('</section>');
  }
  for (const el of flow.body.slice(start)) emitBlock(out, el, ctx);
}

/**
 * Where a floating drawing sits on a worksheet's surface, in points from its
 * top-left corner — or `undefined` for a block that is not a float placed by
 * offsets (a paragraph, a table, an inline picture).
 */
function surfaceBox(
  el: BodyElement,
): { x: number; y: number; width: number; height: number } | undefined {
  if (el.kind === 'paragraph' || el.kind === 'table') return undefined;
  const block = el.kind === 'image' ? el.image : el.kind === 'chart' ? el.chart : el.shape;
  const x = block.float?.posH?.offsetPt;
  const y = block.float?.posV?.offsetPt;
  if (x === undefined || y === undefined) return undefined;
  return { x, y, width: block.width, height: block.height };
}

// Anchor targets referenced by some internal link anywhere in the body.
function collectReferencedAnchors(body: ReadonlyArray<BodyElement>): ReadonlySet<string> {
  const out = new Set<string>();
  const visit = (els: ReadonlyArray<BodyElement>): void => {
    for (const el of els) {
      if (el.kind === 'paragraph') {
        for (const r of el.paragraph.runs) {
          if (r.anchor !== undefined) out.add(r.anchor);
        }
      } else if (el.kind === 'table') {
        for (const row of el.table.rows) for (const cell of row.cells) visit(cell.content);
      } else if (el.kind === 'shape') {
        visitShape(el.shape);
      } else if (el.kind === 'image' && el.image.link?.anchor !== undefined) {
        out.add(el.image.link.anchor);
      }
    }
  };
  // §20.5.2.17 — a group's members carry text of their own, however deep.
  const visitShape = (shape: ShapeBlock): void => {
    if (shape.link?.anchor !== undefined) out.add(shape.link.anchor);
    if (shape.text) visit(shape.text.content);
    for (const child of shape.children ?? []) visitShape(child.shape);
  };
  visit(body);
  return out;
}

// Number the notes by the order their references appear in the body, as the
// PDF layout does (§17.11: footnotes and endnotes each keep their own count;
// see NoteCount): each note's place, which its anchors are named by, and its
// label — its number in its kind's numerals (Word's endnotes i, ii, iii), or
// nothing for a note with a mark of its own.
function collectNoteNumbers(flow: FlowDoc): EmitCtx['notes'] {
  // Each note is numbered by the section its reference is in, as the layout
  // numbers it; a document of one section may state it as `section` alone.
  const sections =
    flow.sections.length > 0
      ? flow.sections.map((s) => s.properties)
      : flow.section
        ? [flow.section]
        : [];
  const count = new NoteCount(noteFormatsOf(flow), noteNumberingsOf(sections));
  let section = 0;
  const comments = new Map<string, number>();
  const visit = (els: ReadonlyArray<BodyElement>): void => {
    for (const el of els) {
      if (el.kind === 'paragraph') {
        for (const r of el.paragraph.runs) {
          if (r.footnoteRef !== undefined) {
            count.take('footnote', r.footnoteRef, r.customMark === true, section);
          }
          if (r.endnoteRef !== undefined) {
            count.take('endnote', r.endnoteRef, r.customMark === true, section);
          }
          if (r.commentRef !== undefined && !comments.has(r.commentRef)) {
            comments.set(r.commentRef, comments.size + 1);
          }
        }
      } else if (el.kind === 'table') {
        for (const row of el.table.rows) for (const cell of row.cells) visit(cell.content);
      } else if (el.kind === 'shape') {
        visitShape(el.shape);
      }
    }
  };
  const visitShape = (shape: ShapeBlock): void => {
    if (shape.text) visit(shape.text.content);
    for (const child of shape.children ?? []) visitShape(child.shape);
  };
  flow.body.forEach((el, idx) => {
    while (section < flow.sections.length - 1 && idx >= flow.sections[section]!.endIndex) {
      section++;
    }
    visit([el]);
  });
  return {
    footnotes: count.places.footnote,
    endnotes: count.places.endnote,
    labels: count.labels,
    comments,
  };
}

// The notes block: an <ol> whose items anchor back to their references, each
// note printing its own label where its own-number placeholder stands (or
// leading it), as the PDF does.
function emitNotesSection(
  out: Array<string>,
  content: ReadonlyMap<string, ReadonlyArray<BodyElement>> | undefined,
  numbers: ReadonlyMap<string, number>,
  labels: ReadonlyMap<string, string>,
  prefix: 'fn' | 'en',
  ctx: EmitCtx,
): void {
  if (!content || numbers.size === 0) return;
  const ordered = [...numbers.entries()].sort((a, b) => a[1] - b[1]);
  out.push('<section class="notes"><hr/><ol>');
  for (const [id, n] of ordered) {
    const body = content.get(id);
    out.push(`<li id="${prefix}-${n}">`);
    if (body) {
      const note = substituteNoteNumber(body, labels.get(id) ?? '');
      for (const el of withPageSpaces(note, 'other')) emitBlock(out, el, ctx);
    }
    out.push(`<a href="#${prefix}ref-${n}">\u21a9</a></li>`);
  }
  out.push('</ol></section>');
}

// The comments block: each referenced comment with its author/date attribution
// and content, anchoring back to its in-text marker (E-COMMENTS CM1). Replies
// (parentId) nest under their parent and resolved threads are flagged (CM4).
function emitCommentsSection(
  out: Array<string>,
  comments: ReadonlyMap<string, Comment> | undefined,
  numbers: ReadonlyMap<string, number>,
  ctx: EmitCtx,
): void {
  if (!comments || numbers.size === 0) return;
  // Build the reply forest over the numbered (referenced) comments only.
  const ordered = [...numbers.entries()].sort((a, b) => a[1] - b[1]).map(([id]) => id);
  const childrenOf = new Map<string, Array<string>>();
  const roots: Array<string> = [];
  for (const id of ordered) {
    const parent = comments.get(id)?.parentId;
    if (parent !== undefined && parent !== id && numbers.has(parent)) {
      const kids = childrenOf.get(parent);
      if (kids) kids.push(id);
      else childrenOf.set(parent, [id]);
    } else {
      roots.push(id);
    }
  }
  const seen = new Set<string>();
  const emitOne = (id: string): void => {
    if (seen.has(id)) return; // guard against a malformed parent cycle
    seen.add(id);
    const c = comments.get(id);
    const n = numbers.get(id);
    if (!c || n === undefined) return;
    out.push(`<li id="cm-${n}" class="${c.done ? 'comment resolved' : 'comment'}">`);
    // The author, with the people.xml identity (usually email) when resolved.
    const author =
      c.author !== undefined ? c.author + (c.authorId ? ` <${c.authorId}>` : '') : c.authorId;
    const who = [author, c.date].filter((s) => s !== undefined && s.length > 0).join(', ');
    const meta = [who, c.done ? 'Resolved' : undefined].filter((s) => s).join(' \u2014 ');
    if (meta) out.push(`<p class="comment-meta">${textHtml(meta)}</p>`);
    for (const el of c.content) emitBlock(out, el, ctx);
    out.push(`<a href="#cmref-${n}">\u21a9</a>`);
    const kids = childrenOf.get(id);
    if (kids && kids.length > 0) {
      out.push('<ol class="comment-replies">');
      for (const k of kids) emitOne(k);
      out.push('</ol>');
    }
    out.push('</li>');
  };
  out.push('<section class="comments"><hr/><h2>Comments</h2><ol>');
  for (const id of roots) emitOne(id);
  out.push('</ol></section>');
}

function emitBlock(out: Array<string>, el: BodyElement, ctx: EmitCtx): void {
  // On a worksheet's surface a drawing is where its anchor puts it, over the
  // grid — in line it was stacked above the grid, a chart beside the figures
  // it plots moved up and away from them.
  const at = ctx.surface ? surfaceBox(el) : undefined;
  if (at) {
    out.push(
      `<div class="drawing" style="position:absolute;left:${fmt(at.x)}pt;top:${fmt(at.y)}pt;` +
        `width:${fmt(at.width)}pt;height:${fmt(at.height)}pt">`,
    );
    emitBlock(out, el, { ...ctx, surface: false, isPlaced: true });
    out.push('</div>');
    return;
  }
  if (el.kind === 'paragraph') {
    emitParagraph(out, el.paragraph, ctx);
  } else if (el.kind === 'table') {
    emitTable(out, el.table, ctx);
  } else if (el.kind === 'image') {
    emitImageBlock(out, el.image, ctx);
  } else if (el.kind === 'chart') {
    emitChartBlock(out, el.chart, ctx);
  } else if (el.shape.behindPicture) {
    ctx.back.of = el.shape;
  } else {
    emitShapeBlock(out, el.shape, ctx);
  }
}

// ---------------------------------------------------------------------------
// Charts and shapes — inline SVG from the shared geometry modules
// ---------------------------------------------------------------------------

// Label placement inside the scene builder needs a text-width estimate (axis
// gutters, legend centering). The browser renders the actual glyphs and every
// label is emitted with its anchor + text-anchor, so a rough average-width
// approximation only shifts gutters by a point or two.
const approxTextWidth = (text: string, sizePt: number): number => text.length * sizePt * 0.55;

const blockFigureCss = (pp: ParagraphProperties): string => {
  const css: Array<string> = [];
  const align = pp.alignment === 'center' || pp.alignment === 'right' ? pp.alignment : undefined;
  if (align) css.push(`text-align:${align}`);
  if (pp.spacingBefore !== undefined && pp.spacingBefore > 0) {
    css.push(`margin-top:${fmt(pp.spacingBefore)}pt`);
  }
  if (pp.spacingAfter !== undefined && pp.spacingAfter > 0) {
    css.push(`margin-bottom:${fmt(pp.spacingAfter)}pt`);
  }
  return css.length > 0 ? ` style="${css.join(';')}"` : '';
};

// A straight line has no height, or no width — and a viewport with an empty
// side paints nothing at all, overflow or not: a horizontal rule, or a note's
// line to its cell, drew nothing. Such a side is widened by this much each
// way, and the element moved back by as much, so the line lands where it was.
const LINE_PAD_PT = 0.5;

/** Half a turn in sixty-thousandths of a degree: a box turned by it is as wide and as high. */
const HALF_TURN_60K = 10_800_000;

const svgOpen = (w: number, h: number, label: string | undefined, isStretched = false): string => {
  const named = `role="img"${label ? ` aria-label="${escapeAttr(label)}"` : ''}>`;
  if (isStretched) {
    return (
      `<svg viewBox="0 0 ${fmt(w)} ${fmt(h)}" preserveAspectRatio="none" ` +
      'style="display:block;width:100%;height:100%" overflow="visible" ' +
      `xmlns="http://www.w3.org/2000/svg" ${named}`
    );
  }
  const padX = w < 2 * LINE_PAD_PT ? LINE_PAD_PT : 0;
  const padY = h < 2 * LINE_PAD_PT ? LINE_PAD_PT : 0;
  const style =
    padX > 0 || padY > 0
      ? `margin:${fmt(-padY)}pt 0 0 ${fmt(-padX)}pt;vertical-align:top`
      : 'max-width:100%;height:auto';
  return (
    `<svg viewBox="${fmt(-padX)} ${fmt(-padY)} ${fmt(w + 2 * padX)} ${fmt(h + 2 * padY)}" ` +
    `width="${fmt(w + 2 * padX)}pt" height="${fmt(h + 2 * padY)}pt" ` +
    `style="${style}" overflow="visible" xmlns="http://www.w3.org/2000/svg" ${named}`
  );
};

/** A line's looks. In a drawing that stretches it stays as wide, and says so in points. */
const strokeAttrs = (stroke: StrokeStyle | undefined, isStretched = false): string => {
  if (!stroke) return '';
  const size = (n: number): string => (isStretched ? `${fmt(n)}pt` : fmt(n));
  let out = ` stroke="#${stroke.colorHex}" stroke-width="${size(stroke.widthPt)}"`;
  if (isStretched) out += ' vector-effect="non-scaling-stroke"';
  if (stroke.alpha !== undefined) out += ` stroke-opacity="${fmt(stroke.alpha)}"`;
  if (stroke.dash && stroke.dash.length > 0) {
    out += ` stroke-dasharray="${stroke.dash.map(size).join(' ')}"`;
  }
  if (stroke.cap && stroke.cap !== 'butt') out += ` stroke-linecap="${stroke.cap}"`;
  if (stroke.join) out += ` stroke-linejoin="${stroke.join}"`;
  return out;
};

function emitChartBlock(out: Array<string>, block: ChartBlock, ctx: EmitCtx): void {
  const chart = ctx.charts?.get(block.chartRelId);
  const label = block.altText ?? chart?.title;
  const figure = `<figure${blockFigureCss(block.paragraphProperties)}>`;
  if (!chart) {
    ctx.losses.push({
      severity: 'dropped',
      feature: FEATURES.charts,
      detail: `chart part '${block.chartRelId}' not supplied`,
    });
    return;
  }
  const w = block.width;
  const h = block.height;
  const scene = buildChartScene(chart, w, h, approxTextWidth);
  if (!scene) {
    // Same fallback as the PDF layout: a light box reserving the space.
    ctx.losses.push({
      severity: 'degraded',
      feature: FEATURES.charts,
      detail: `unsupported chart type '${chart.type}' — placeholder box`,
    });
    out.push(
      figure +
        svgOpen(w, h, label) +
        `<rect x="0.5" y="0.5" width="${fmt(w - 1)}" height="${fmt(h - 1)}" fill="none" stroke="#D9D9D9"/>` +
        '</svg></figure>',
    );
    return;
  }
  const svg: Array<string> = [svgOpen(w, h, label)];
  const unshown = new Set<ResourceId>();
  const page: FillPage = {
    nextId: () => `chart-fill-${String(++ctx.chartFills.count)}`,
    picture: (resource) => {
      const bytes = ctx.resources.get(resource);
      const uri = bytes && dataUri(resource, ctx.resources);
      if (bytes && uri) return { bytes, uri };
      unshown.add(resource);
      return undefined;
    },
  };
  const fillOf: AreaFill = (paint, box) => areaFillAttrs(paint, box, svg, page);
  // The scene is in a y-up frame (origin bottom-left, like the PDF path);
  // graphics flip into SVG's y-down viewport, text is emitted outside the
  // flip so glyphs stay upright.
  svg.push(`<g transform="matrix(1 0 0 -1 0 ${fmt(h)})">`);
  // The PDF's z-order: the chart's frame, its plot's own fill and rule, a 3-D
  // chart's walls, the gridlines, and the data over them all.
  const cast = (part: Casting, path: () => VectorPath, stroke: StrokeStyle | undefined): string => {
    if (!part.shadow) return '';
    const nextId = (): string => `chart-shadow-${String(++ctx.chartFills.count)}`;
    const { shadow, fillHex, fill } = part;
    const own = { ...(fillHex ? { fillHex } : {}), ...(fill ? { fill } : {}) };
    return chartShadowSvg(
      shadow,
      { path: path(), ...own, ...(stroke ? { stroke } : {}) },
      h,
      nextId,
      fmt,
    );
  };
  const rect = (r: ChartRect): void => {
    const rule = chartStroke(r.strokeHex, r.strokeWidthPt, r.strokeDash);
    svg.push(
      cast(r, () => rectOutline(r), rule),
      rectSvg(r, fillOf),
    );
  };
  const polygon = (p: ChartPolygon): void => {
    const rule = chartStroke(p.strokeHex, p.widthPt, p.strokeDash);
    svg.push(
      cast(p, () => polygonOutline(p), rule),
      polygonSvg(p, fillOf),
    );
  };
  if (scene.background) rect(scene.background);
  if (scene.plotBackground) rect(scene.plotBackground);
  for (const w of scene.walls ?? []) polygon(w);
  for (const g of scene.gridlines ?? []) svg.push(polylineSvg(g));
  // A figure shows what runs past its edges, but a chart nothing: a viewport of its own cuts it.
  const cuts = `<svg width="${fmt(w)}" height="${fmt(h)}" overflow="hidden">`;
  const draw = ({ polygons = [], rects, polylines, marks = [], wedges }: ScenePieces): void => {
    for (const pg of polygons) polygon(pg);
    for (const r of rects) rect(r);
    for (const pl of polylines) {
      const rule = chartStroke(pl.strokeHex, pl.widthPt, pl.strokeDash);
      svg.push(
        cast(pl, () => polylineOutline(pl), rule),
        polylineSvg(pl),
      );
    }
    for (const m of marks) polygon(m);
    for (const wd of wedges) {
      const rule = chartStroke(wd.strokeHex, wd.strokeWidthPt, undefined);
      const disc = cast(wd, () => wedgeOutline(wd), rule) + wedgeSvg(wd, fillOf);
      svg.push(wd.cut ? `${cuts}${disc}</svg>` : disc);
    }
  };
  for (const layer of [scene, ...(scene.over ?? [])]) draw(layer);
  for (const { ground } of scene.labels) if (ground) draw(ground);
  svg.push('</g>');
  const anchor = { left: 'start', center: 'middle', right: 'end' } as const;
  // What goes on with a line stands in its element: the browser sets it after the letters it has.
  const lines: Array<{ readonly from: ChartLabel; readonly on: Array<ChartLabel> }> = [];
  for (const l of scene.labels) {
    const line = l.goesOn ? lines.at(-1) : undefined;
    if (line) line.on.push(l);
    else lines.push({ from: l, on: [] });
  }
  for (const { from, on } of lines) svg.push(labelSvg(from, h, anchor[from.align], on));
  svg.push('</svg>');
  if (unshown.size > 0) {
    ctx.losses.push({
      severity: 'degraded',
      feature: FEATURES.charts,
      detail: 'a picture that fills a part of a chart is of a kind no browser shows',
    });
  }
  if (chartFills(chart).some((fill) => fill.duotone)) {
    ctx.losses.push({
      severity: 'degraded',
      feature: FEATURES.charts,
      detail: 'a picture that fills a part of a chart is shown in its own colours, not in two',
    });
  }
  const drawn = inLink(svg.join(''), block.link, ctx);
  const over = chartShapesAt(chart, w, h);
  if (over.length === 0) {
    out.push(`${figure}${drawn}</figure>`);
    return;
  }
  // The shapes drawn over it, each where it stands in the chart's frame.
  const size = `width:${fmt(w)}pt;height:${fmt(h)}pt`;
  out.push(`${figure}<div style="position:relative;${size};max-width:100%">${drawn}`);
  for (const { shape, xPt, yPt } of over) {
    out.push(`<div style="position:absolute;left:${fmt(xPt)}pt;top:${fmt(yPt)}pt">`);
    emitShapeBlock(out, shape, ctx, true);
    out.push('</div>');
  }
  out.push('</div></figure>');
}

/** A chart rule's stroke, its preset dash as the pattern the PDF draws. */
const chartStroke = (
  colorHex: string | undefined,
  widthPt: number | undefined,
  dash: ShapeDash | undefined,
): StrokeStyle | undefined =>
  colorHex
    ? buildStroke({ colorHex, width: pt(widthPt ?? 1), ...(dash ? { dash } : {}) })
    : undefined;

const chartStrokeAttrs = (...rule: Parameters<typeof chartStroke>): string =>
  strokeAttrs(chartStroke(...rule));

/** What of a part of a chart its shadow is cast by. */
type Casting = Pick<ChartRect, 'fillHex' | 'fill' | 'shadow'>;

/** The `fill` attributes of one area of a chart in its box, y up. */
type AreaFill = (paint: Pick<ChartRect, 'fillHex' | 'fill'>, box: PathBox | undefined) => string;

function rectSvg(r: ChartRect, fillOf: AreaFill): string {
  const fill = fillOf(r, { minX: r.x, minY: r.y, maxX: r.x + r.w, maxY: r.y + r.h });
  const stroke = chartStrokeAttrs(r.strokeHex, r.strokeWidthPt, r.strokeDash);
  const rounded = r.cornerPt ? ` rx="${fmt(r.cornerPt)}"` : '';
  return `<rect x="${fmt(r.x)}" y="${fmt(r.y)}" width="${fmt(r.w)}" height="${fmt(r.h)}"${rounded}${fill}${stroke}/>`;
}

const pointsAttr = (points: ReadonlyArray<readonly [number, number]>): string =>
  points.map(([x, y]) => `${fmt(x)},${fmt(y)}`).join(' ');

function polylineSvg(p: ChartPolyline): string {
  const stroke = chartStrokeAttrs(p.strokeHex, p.widthPt, p.strokeDash);
  if (p.curves)
    return `<path d="${svgPathData(polylineOutline(p).segments, fmt)}" fill="none"${stroke}/>`;
  return `<polyline points="${pointsAttr(p.points)}" fill="none"${stroke}/>`;
}

function polygonSvg(p: ChartPolygon, fillOf: AreaFill): string {
  const plain = p.strokeHex
    ? ` stroke="#${p.strokeHex}" stroke-width="${fmt(p.widthPt ?? 1)}"` +
      (p.join ? ` stroke-linejoin="${p.join}"` : '')
    : '';
  const stroke = p.strokeDash ? chartStrokeAttrs(p.strokeHex, p.widthPt, p.strokeDash) : plain;
  const xs = p.points.map(([x]) => x);
  const ys = p.points.map(([, y]) => y);
  const box = p.fill && {
    minX: Math.min(...xs),
    minY: Math.min(...ys),
    maxX: Math.max(...xs),
    maxY: Math.max(...ys),
  };
  const fill = fillOf(p, box);
  return `<polygon points="${pointsAttr(p.points)}"${fill}${stroke}/>`;
}

// Pie/doughnut wedge — the same center→arc→close path the PDF emitter draws,
// through the same bezier decomposition.
function wedgeSvg(w: ChartWedge, fillOf: AreaFill): string {
  const stroke = w.strokeHex
    ? ` stroke="#${w.strokeHex}" stroke-width="${fmt(w.strokeWidthPt ?? 1)}"`
    : '';
  const path = wedgeOutline(w);
  return `<path d="${svgPathData(path.segments, fmt)}"${fillOf(w, pathsBox([path]))}${stroke}/>`;
}

function labelSvg(
  l: ChartLabel,
  sceneH: number,
  anchor: 'start' | 'middle' | 'end',
  on: ReadonlyArray<ChartLabel>,
): string {
  // SVG's y grows downward, so a counter-clockwise rotation is negative here.
  const rot = l.rotationDeg
    ? ` transform="rotate(${fmt(-l.rotationDeg)} ${fmt(l.x)} ${fmt(sceneH - l.y)})"`
    : '';
  // The face the chart sets the text in, as a run's family is stacked; a chart
  // whose reader resolved none keeps the plain sans it always had.
  const family = l.family ? escapeAttr(fontStack(l.family)) : 'sans-serif';
  const weight = l.bold ? ' font-weight="bold"' : '';
  const slant = l.italic ? ' font-style="italic"' : '';
  const rest = on.map((next, i) => {
    const down = (on[i - 1] ?? l).y - next.y;
    return `<tspan dy="${fmt(down)}" font-size="${fmt(next.sizePt)}">${escapeText(next.text)}</tspan>`;
  });
  return (
    `<text x="${fmt(l.x)}" y="${fmt(sceneH - l.y)}"${rot} font-size="${fmt(l.sizePt)}" ` +
    `font-family="${family}"${weight}${slant} fill="#${l.colorHex}" text-anchor="${anchor}">${escapeText(l.text)}${rest.join('')}</text>`
  );
}

// §20.5.2.17 — a group draws nothing of its own and then draws its members.
// HTML has no canvas to place them on, so they follow the group in reading
// order; a group that is nothing BUT a container (a SmartArt diagram, a Word
// drawing canvas) contributes no figure of its own.
function emitShapeBlock(
  out: Array<string>,
  shape: ShapeBlock,
  ctx: EmitCtx,
  inPlace = ctx.isPlaced === true && surfaceBox({ kind: 'shape', shape }) !== undefined,
): void {
  const children = shape.children ?? [];
  const bare =
    children.length > 0 &&
    shape.fill.kind === 'none' &&
    shape.line === undefined &&
    (shape.text?.content.length ?? 0) === 0;
  if (!bare) emitOneShape(out, shape, ctx, inPlace);
  for (const child of children) emitShapeBlock(out, child.shape, ctx, inPlace);
}

/**
 * A shape without its words as an `<svg>`.
 *
 * @param h           How high it is drawn.
 * @param isStretched Whether it is as high as its frame turns out in the browser.
 */
function drawnShape(
  shape: ShapeBlock,
  h: number,
  isStretched: boolean,
  ctx: EmitCtx,
): { readonly svg: string; readonly isFilled: boolean } {
  const { transform: t, width: w } = shape;
  const paths = buildShapePaths(shape.geometry, w, h);
  // Paths are y-up; the same local→page matrix the PDF layout builds (rotation
  // about the center, flips), flipped into the y-down viewport.
  const m = flipTransform(
    buildShapeTransform(0, 0, w, h, t?.rotation60k ?? 0, t?.flipH ?? false, t?.flipV ?? false),
    h,
  );
  const gradient =
    shape.fill.kind === 'gradient' && shape.fill.gradient
      ? drawnGradient(fillByShape(shape.fill, shape.geometry).gradient ?? shape.fill.gradient)
      : undefined;
  const solid = shape.fill.kind === 'solid' ? shape.fill.colorHex : undefined;
  const strokeStyle = buildStroke(shape.line);
  const fillGradient = gradient ? { fillGradient: gradient } : {};
  const picture = pictureOf(shape, ctx);
  const isFilled = solid !== undefined || gradient !== undefined || picture !== undefined;
  // The line stops short of the heads it ends in; a note's line points at its cell with one.
  const ended = endedLine(paths, shape.line, strokeStyle, isFilled);
  const heads = ended?.heads ?? [];
  const outline = {
    paths: ended?.paths ?? paths,
    ...(strokeStyle ? { stroke: strokeStyle } : {}),
    transform: m,
  };
  const parts = paintedParts({
    ...outline,
    ...fillGradient,
    ...(solid ? { fillColorHex: solid } : {}),
  });
  // The names of a page's definitions are one list, whichever <svg> they stand in.
  const id = `shape${String(ctx.ids.n++)}`;
  // A gradient fill (EP16) becomes a <defs> gradient referenced by the path.
  const gradDefs = parts.map((part, i) =>
    part.fillGradient
      ? gradientSvgDef(`${id}g${String(i)}`, part.fillGradient, gradientBoxOf(part), m)
      : '',
  );
  // §20.1.2.3.1 — a see-through fill lets the page behind it show, and a line
  // has an opacity of its own.
  const opacity = (alpha: number | undefined): string =>
    alpha !== undefined && alpha < 1 ? ` fill-opacity="${fmt(alpha)}"` : '';
  const fillAlpha = isFilled && !hasFadingStops(gradient) ? opacity(shape.fill.alpha) : '';
  const transform = ` transform="matrix(${m.map(fmt).join(' ')})"`;
  const svg: Array<string> = [svgOpen(w, h, shape.altText, isStretched)];
  if (gradient) svg.push(`<defs>${gradDefs.join('')}</defs>`);
  // §20.1.8.45 — the drop shadow, under all of it.
  if (shape.shadow) {
    const shadow = { ...castShadow(shape.shadow, { ...outline, paths }, t ?? {}), heads };
    const alpha = shape.fill.alpha !== undefined ? { fillAlpha: shape.fill.alpha } : {};
    const seen = picture?.isClear ? picture.paint : isFilled;
    const cast = shadowParts({ ...outline, ...fillGradient, ...alpha, shadow }, seen);
    svg.push(...cast.map((part, i) => shadowSvg(part, `${id}s${String(i)}`, fmt, (uri) => uri)));
  }
  if (picture) {
    const box = { minX: 0, minY: 0, maxX: w, maxY: h };
    const filter = pictureFilter(`${id}c`, shape.fill);
    const paint = pictureSvgDef(
      `${id}p`,
      picture.paint,
      box,
      (uri) => uri,
      filter ? `${id}c` : undefined,
    );
    svg.push(`<defs>${filter}${paint}</defs>`);
    for (const path of filledPaths(paths)) {
      const rule = path.fillRule === 'evenodd' ? ' fill-rule="evenodd"' : '';
      svg.push(
        `<path d="${svgPathData(path.segments, fmt)}" fill="url(#${id}p)"${rule}${transform}/>`,
      );
    }
  }
  parts.forEach((part, i) => {
    const fill = part.fillGradient
      ? `url(#${id}g${String(i)})`
      : part.fillColorHex
        ? `#${part.fillColorHex}`
        : 'none';
    for (const path of part.paths) {
      const rule = path.fillRule === 'evenodd' ? ' fill-rule="evenodd"' : '';
      svg.push(
        `<path d="${svgPathData(path.segments, fmt)}" fill="${fill}"${fill === 'none' ? '' : fillAlpha}${rule}${strokeAttrs(part.stroke, isStretched)}${transform}/>`,
      );
    }
  });
  for (const end of heads) {
    svg.push(
      `<path d="${svgPathData(end.segments, fmt)}" fill="#${strokeStyle!.colorHex}"${opacity(strokeStyle!.alpha)}${transform}/>`,
    );
  }
  svg.push('</svg>');
  return { svg: svg.join(''), isFilled };
}

function emitOneShape(out: Array<string>, shape: ShapeBlock, ctx: EmitCtx, inPlace: boolean): void {
  const { transform: t } = shape;
  const text = shownWords(shape, ctx);
  // Words that do not fit their box are cut only in a box on a sheet that says so. Elsewhere
  // they run past the box, as far on every side as on the page, and where the next block
  // follows it, it makes room for them. In a Word box too, which the page cuts: a browser's
  // letters may need more room than Word's, and what the page has no room for is still to be read.
  const isCut = text?.overflowClip !== undefined;
  const grows =
    text !== undefined &&
    !isCut &&
    (text.columns === undefined || text.noWrap === true) &&
    !inPlace &&
    isInItsRoom(shape, text);
  // There the frame is as high as they are: words of a Word box never stand outside it.
  const isStretched =
    ctx.isWord === true &&
    grows &&
    text.content.length > 0 &&
    (t?.rotation60k ?? 0) % HALF_TURN_60K === 0;
  const w = shape.width;
  const h = isStretched ? Math.max(shape.height, 1) : shape.height;
  const { svg, isFilled } = drawnShape(shape, h, isStretched, ctx);

  const figureCss = blockFigureCss(shape.paragraphProperties);
  const inRoom = (html: string, look?: string): string =>
    inPlace ? html : inItsRoom(html, shape, look);
  const put = (html: string): void => {
    out.push(`<figure${figureCss}>${html}</figure>`);
  };
  if (!text || text.content.length === 0) {
    put(inRoom(inLink(svg, shape.link, ctx), 'display:inline-block;'));
    return;
  }
  // A text box: the geometry as a positioned backdrop, the content overlaid
  // within the bodyPr insets, anchored and turned like the PDF path.
  const justify =
    text.anchor === 'ctr' ? 'center' : text.anchor === 'b' ? 'flex-end' : 'flex-start';
  // §21.1.2.1.1 `@wrap="none"` — which Word knows nothing of in a drawing canvas and in a box
  // whose words go on in the next. Elsewhere a box of blanks alone is as large as it is.
  const isUnwrapped =
    text.noWrap === true &&
    (ctx.isWord === true
      ? text.insetFromEdge !== true && text.chain === undefined
      : !text.content.every(hasBlanksAlone));
  // §21.1.2.1.1 `@numCol` — columns fill one after another, so the text begins at the top. Words
  // that do not wrap have none.
  const columns = isUnwrapped ? undefined : text.columns;
  const flow = columns
    ? `column-count:${String(columns.count)};column-gap:${fmt(columns.gap ?? 0)}pt;column-fill:auto`
    : `display:flex;flex-direction:column;justify-content:${justify}`;
  // §20.1.10.28 `a:spAutoFit` — a box that is as high as its words says no height.
  const isFitted = isStretched && text.autoFit === true && text.vertical === undefined;
  // What is below its words gives way to them before the frame of any other Word box grows.
  const givesWay = isStretched && !isFitted && text.vertical === undefined;
  const roomPt = givesWay ? (text.insetBottom ?? DEFAULT_INSET_TB_PT) : undefined;
  const { insetLeft = DEFAULT_INSET_LR_PT, insetRight = DEFAULT_INSET_LR_PT } = text;
  const isOneColumn = !isUnwrapped && columns === undefined && text.vertical === undefined;
  const columnPt = isOneColumn ? w - insetLeft - insetRight : undefined;
  const turnedShadow = (shadow: ShapeShadow, turn = shape.transform): ShapeShadow =>
    shadowOfTurnedWords(shadow, turn ?? {}, styleTurnOf(shape, text, grows));
  // §20.1.8.45 — with no fill to be seen of the shape, its words cast its shadow, beside a line
  // too, but for one that is scaled or skewed (see letterShadows).
  const isBare = !isFilled && !shape.behindPicture && shape.shadow?.warp === undefined;
  const ofWords = shape.shadow && isBare ? turnedShadow(shape.shadow) : undefined;
  const castByWords = ofWords ? `;${shadowOfWordsCss([ofWords], 'letters')}` : '';
  const { words, below } = boxWords(text, roomPt, {
    ...ctx,
    columnPt,
    // Words are not mirrored with their shape, so neither is a shadow of their own.
    turnedShadow: (own) => turnedShadow(own, { rotation60k: shape.transform?.rotation60k ?? 0 }),
    ...(ofWords ? { shadowOfBox: ofWords } : {}),
  });
  if (text.cameraTurn60k) {
    // §20.1.5.5 — about the middle of the words themselves.
    const degrees = turnDegrees({ rotation60k: text.cameraTurn60k });
    words.unshift(`<div style="transform:rotate(${fmt(degrees)}deg)">`);
    words.push('</div>');
  }
  if (isUnwrapped && !grows) {
    words.unshift(`<div style="${unwrappedCss(text)}">`);
    words.push('</div>');
  }
  words.push(...below);
  // A link cannot stand in a link: where the words have their own, the shape is one without them.
  const isApart = words.some((html) => html.includes('<a href='));
  const drawn = isApart ? inLink(svg, shape.link, ctx) : svg;
  const grown = grows
    ? growingBox(shape, text, { isStretched, isFitted, isUnwrapped, hasFootRoom: !givesWay })
    : undefined;
  const open = grown
    ? `<div style="${grown.box}"><div style="${grown.drawing}">${inItsRoom(drawn, shape)}</div>` +
      `<div style="${grown.words};${flow}${castByWords}">`
    : `<div style="position:relative;width:${fmt(w)}pt;height:${fmt(h)}pt;max-width:100%">` +
      `<div style="position:absolute;left:0;top:0">${drawn}</div>` +
      `<div style="position:absolute;${wordsBoxCss(shape, text)};${flow}${isCut ? ';overflow:hidden' : ''}${castByWords}">`;
  const whole = [open, ...words, '</div></div>'].join('\n');
  // The words of a shape that is a link look like any others.
  const look = 'color:inherit;text-decoration:none';
  const linked = shape.link && !isApart ? inLink(whole, shape.link, ctx, look) : whole;
  put(grown ? linked : inRoom(linked));
}

/**
 * The text of a shape in the size it is shown in: words that nobody has fitted to their box,
 * a diagram's, are as large as they fit it (§20.1.10.42 `a:normAutofit`), as on the page, and
 * as the smallest of the boxes that share their size.
 */
function shownWords({ text, ...shape }: ShapeBlock, ctx: EmitCtx): ShapeTextBody | undefined {
  if (!text) return undefined;
  const boxes = [{ ...shape, text }, ...(text.sizedWith ?? [])];
  const share = Math.min(...boxes.map((box) => fittingShare(box, ctx)));
  return share === 1 ? text : textBodySized(text, (size) => size * share);
}

/** The share of their size at which a shape's words fit it, if they are to be fitted. */
function fittingShare({ text, geometry, width, height }: ShapeBlock, ctx: EmitCtx): number {
  if (text?.shrinkToFit !== true || text.warp) return 1;
  const { insetLeft = DEFAULT_INSET_LR_PT, insetRight = DEFAULT_INSET_LR_PT } = text;
  const { insetTop = DEFAULT_INSET_TB_PT, insetBottom = DEFAULT_INSET_TB_PT } = text;
  // §20.1.9.22 — the page sets them in the rectangle the shape has for its text.
  const rect = text.insetFromEdge === true ? null : shapeTextRect(geometry, width, height);
  const { left = 0, right = 0, top = 0, bottom = 0 } = rect ?? {};
  const widePt = width - insetLeft - insetRight - left - right;
  const highPt = height - insetTop - insetBottom - top - bottom;
  const counted = { ...text, content: spacedAsOnPage(text, ctx) };
  return shareThatFits(counted, widePt, highPt, (p) => singleLinePt(p, ctx), usuallyWideLetter);
}

/** The words of a box without the spaces at its two ends that the page leaves out. */
function spacedAsOnPage(text: ShapeTextBody, ctx: EmitCtx): ReadonlyArray<BodyElement> {
  const { before, after } = outerSpaces(text, ctx.typesetBy);
  const begun = before ? text.content : withoutFirstSpace(text.content);
  return after ? begun : withoutLastSpace(begun);
}

/**
 * The words of a text box, and what stands below them. The space before the first paragraph
 * and the one after the last are there where the page has them.
 *
 * @param roomPt Room below them that gives way to them, and with it the last space and the
 *               empty lines at their end: only where they do not fit without it is their box
 *               higher than it says. Left out, nothing gives way.
 */
function boxWords(
  text: ShapeTextBody,
  roomPt: number | undefined,
  ctx: EmitCtx,
): { readonly words: Array<string>; readonly below: ReadonlyArray<string> } {
  const content = spacedAsOnPage(text, ctx);
  const words: Array<string> = [];
  if (roomPt === undefined) {
    for (const child of content) emitBlock(words, child, ctx);
    return { words, below: [] };
  }
  let end = content.length;
  while (end > 0 && isEmpty(content[end - 1]!)) end--;
  const held = content.slice(0, end);
  for (const child of withoutLastSpace(held)) emitBlock(words, child, ctx);
  let belowPt = roomPt + lastSpacePt(held);
  const rest: Array<string> = [];
  for (const child of content.slice(end)) {
    if (child.kind === 'paragraph') belowPt += emptyLinePt(child.paragraph, ctx);
    emitBlock(rest, child, ctx);
  }
  const css = `flex:1 0 0;max-height:${fmt(belowPt)}pt;overflow:hidden`;
  return { words, below: [`<div style="${css}">`, ...rest, '</div>'] };
}

/** These blocks, the first without the space before it. */
function withoutFirstSpace(content: ReadonlyArray<BodyElement>): ReadonlyArray<BodyElement> {
  const [first, ...rest] = content;
  if (first?.kind !== 'paragraph') return content;
  const { properties } = first.paragraph;
  const { spacingBefore } = resolveParagraphProperties(properties, EMPTY_STYLE_SHEET);
  return spacingBefore === 0 ? content : [withoutSpace(first, 'before'), ...rest];
}

/** The space after the last of these blocks, where that is a paragraph, in points. */
function lastSpacePt(content: ReadonlyArray<BodyElement>): number {
  const last = content.at(-1);
  if (last?.kind !== 'paragraph') return 0;
  return resolveParagraphProperties(last.paragraph.properties, EMPTY_STYLE_SHEET).spacingAfter;
}

function withoutLastSpace(content: ReadonlyArray<BodyElement>): ReadonlyArray<BodyElement> {
  const last = content.at(-1);
  if (last?.kind !== 'paragraph' || lastSpacePt(content) === 0) return content;
  return [...content.slice(0, -1), withoutSpace(last, 'after')];
}

/** The picture a shape is filled with, where the page can show it; what it cannot is told. */
function pictureOf(shape: ShapeBlock, ctx: EmitCtx): ShapePicture | undefined {
  const { fill, transform } = shape;
  if (fill.kind !== 'picture') return undefined;
  const uri = pictureSrc(fill.imageResource, ctx);
  const bytes = fill.imageResource && ctx.resources.get(fill.imageResource);
  if (!uri || !bytes) return undefined;
  const degraded = (detail: string): void => {
    losePicture(ctx, { severity: 'degraded', detail });
  };
  if (fill.imageHeldToPage && transform?.rotation60k) {
    degraded('a picture held level in a turned shape is turned with it');
  }
  return shapePicture(shape, bytes, uri);
}

// ---------------------------------------------------------------------------
// Paragraphs
// ---------------------------------------------------------------------------

function emitParagraph(out: Array<string>, p: Paragraph, ctx: EmitCtx): void {
  const resolved = resolveParagraphProperties(p.properties, EMPTY_STYLE_SHEET);
  // The one heading rule every target reads the outline by (core/outline).
  const lvl = headingLevelOf(resolved);
  const tag = lvl !== undefined ? `h${String(lvl)}` : 'p';

  // A line of a worksheet's cell is as high as its row leaves it (linePt).
  const letters = ctx.surface ? undefined : lineLetters(p, ctx);
  const linePt = heldLinePt(resolved, letters, ctx);
  const end = ctx.surface ? undefined : wordlessEnd(p.runs);
  const css = paragraphCss(resolved, linePt, letters);
  // Blanks alone are kept as they are.
  const isBlankAlone = end?.above.length === 0 && end.last.length > 0;
  // What a break at the end leaves in a worksheet's text is Excel's business, as on the page.
  const last = end && end.above.length > 0 && (ctx.isWord || ctx.slides) ? end : undefined;
  const words = last?.above ?? p.runs;
  const kept = isBlankAlone ? undefined : keptBlanks(words, p, resolved);
  const keeps = isBlankAlone ? ';white-space:pre-wrap' : kept ? `;${KEEPS_BLANKS}` : '';
  const whole = hasWholeWords(p, resolved, ctx) ? ';overflow-wrap:normal' : '';
  const style = `${css}${keeps}${whole}`.replace(/^;/u, '');
  const dir = resolved.bidi ? ' dir="rtl"' : '';
  // §17.13.6.2 — a referenced bookmark anchors here. The first name becomes
  // the element id; additional ones ride as empty anchor spans.
  const anchored = (p.bookmarks ?? []).filter((b) => ctx.referencedAnchors.has(b));
  const idAttr = anchored.length > 0 ? ` id="bm-${encodeURIComponent(anchored[0]!)}"` : '';
  const extraAnchors = anchored
    .slice(1)
    .map((b) => `<span id="bm-${encodeURIComponent(b)}"></span>`)
    .join('');
  // A line a number format fills is a flex box: the fill grows into what the
  // text leaves of the cell (CELL_PIECES_CSS).
  const filled = p.runs.some((r) => r.fillChar !== undefined) ? ' class="nf-line"' : '';
  const open = `<${tag}${dir}${idAttr}${filled}${style ? ` style="${style}"` : ''}>${extraAnchors}`;

  const parts: Array<string> = [];
  const within: EmitCtx = letters ? { ...ctx, letters } : ctx;
  const runs = kept ?? words;
  const isTabbed = (run: Run): boolean =>
    run.text.includes('\t') || run.listMarkerIndentPt !== undefined;
  if (!ctx.surface && runs.some(isTabbed)) {
    parts.push(...tabbedRuns(runs, p, resolved, within));
  } else {
    for (const run of runs) parts.push(runHtml(run, p, within));
  }
  if (last) parts.push(lineAfterBreak(p, resolved, last.last, ctx));
  // An empty paragraph still occupies a line, like in the source document.
  out.push(`${open}${parts.join('') || '&nbsp;'}</${tag}>`);
}

/** Whether a word of a paragraph is not broken where its line has no room for it (staysWhole). */
function hasWholeWords(
  { runs, properties }: Paragraph,
  { indentLeft, indentRight, indentFirstLine }: ResolvedParagraphProperties,
  { columnPt }: EmitCtx,
): boolean {
  if (columnPt === undefined) return false;
  const indentsPt = indentLeft + indentRight;
  const linePt = columnPt - indentsPt;
  return staysWhole(runs, { linePt, firstPt: linePt - indentFirstLine, indentsPt }, (run) =>
    resolveRunProperties(run.properties, properties, EMPTY_STYLE_SHEET),
  );
}

/** Several blanks in a row are kept, whether the lines wrap or not. */
const KEEPS_BLANKS = 'white-space-collapse:preserve';

/** These runs of a paragraph, where they have blanks a browser would not show. */
function keptBlanks(
  runs: ReadonlyArray<Run>,
  p: Paragraph,
  { alignment }: ResolvedParagraphProperties,
): ReadonlyArray<Run> | undefined {
  const isRuled = (run: Run): boolean => {
    const look = resolveRunProperties(run.properties, p.properties, EMPTY_STYLE_SHEET);
    return look.underline !== 'none' || look.strike;
  };
  const endsCount = alignment === 'center' || alignment === 'right';
  // The words after a slide's bullet begin where its room ends, whatever blanks its run ends in.
  const shown = runs.map((run) =>
    run.listMarkerIndentPt === undefined ? run : { ...run, text: run.text.replace(/ +$/u, '') },
  );
  return withKeptBlanks(shown, { isDrawn, isRuled, endsCount });
}

/** The runs of a paragraph, cut before its last line. */
interface WordlessEnd {
  readonly above: ReadonlyArray<Run>;
  readonly last: ReadonlyArray<Run>;
}

/**
 * Where the last line of a paragraph begins, if that holds ordinary blanks alone, or nothing
 * after a break. The page has a line there, as high as the paragraph's mark, and a browser
 * none (CSS 2.1 §9.4.2).
 */
function wordlessEnd(runs: ReadonlyArray<Run>): WordlessEnd | undefined {
  for (let i = runs.length - 1; i >= 0; i--) {
    const run = runs[i]!;
    const at = run.text.lastIndexOf('\n') + 1;
    if (isDrawn(run) || /[^ ]/u.test(run.text.slice(at))) return undefined;
    if (at > 0) {
      const above = [...runs.slice(0, i), { ...run, text: run.text.slice(0, at) }];
      const blanks = at < run.text.length ? [{ ...run, text: run.text.slice(at) }] : [];
      return { above, last: [...blanks, ...runs.slice(i + 1).filter((r) => r.text !== '')] };
    }
  }
  return { above: [], last: runs.filter((run) => run.text !== '') };
}

/** Whether a run shows something here, whatever its text is: a formula does not. */
const isDrawn = (run: Run): boolean =>
  (isNoteMark(run) && run.customMark !== true) ||
  run.inlineImage !== undefined ||
  run.fillChar !== undefined ||
  run.blankWidthOf !== undefined;

/** The runs of a paragraph with tabs, each tab the way to its stop (tabPieces). */
function tabbedRuns(
  runs: ReadonlyArray<Run>,
  p: Paragraph,
  resolved: ResolvedParagraphProperties,
  ctx: EmitCtx,
): Array<string> {
  const lookOf = (run: Run): ResolvedRunProperties => {
    const look = resolveRunProperties(run.properties, p.properties, EMPTY_STYLE_SHEET);
    if (look.verticalAlign === 'baseline') return look;
    return { ...look, fontSizePt: pt(scriptPlaceOf(look.verticalAlign, look, ctx).sizePt) };
  };
  const written = (some: ReadonlyArray<Run>): string =>
    some.map((run) => runHtml(run, p, ctx)).join('');
  ctx.uses.tabs = true;
  const { columnPt, tabGridPt: gridPt, isWord: inWord = false } = ctx;
  const room = { lookOf, columnPt, gridPt, inWord };
  return tabPieces({ runs }, resolved, room).map((piece) => {
    if (!piece.box) return written(piece.runs);
    const { tab, leader, after, fromPt, widePt } = piece.box;
    const before = written(piece.box.runs);
    if (widePt === undefined) return `${before}<span class="tab"></span>`;
    if (widePt <= 0 && !after && tab.listMarkerIndentPt === undefined) return before;
    const look = lookOf(tab);
    const { highlightColorHex, shadingColorHex } = look;
    const ruled = (look.underline !== 'none' && look.underline !== 'words') || look.strike;
    // A long way ends at the edge of a window narrower than the page.
    const farthest = `100%${fromPt === 0 ? '' : ` ${fromPt > 0 ? '-' : '+'} ${fmt(Math.abs(fromPt))}pt`}`;
    const way = `${fmt(Math.max(0, widePt))}pt`;
    const wide = `min-inline-size:${widePt > SHORT_WAY_PT ? `min(${way},${farthest})` : way}`;
    if (!leader && !after && !ruled && !highlightColorHex && !shadingColorHex) {
      // A slide's words stand right behind a bullet as wide as its room.
      const name = tab.listMarkerIndentPt === undefined ? 'tab' : 'mark';
      return `<span class="${name}" style="${wide}">${before}</span>`;
    }
    // A blank is no wider than a fifth of its size in any face, nor is a dot.
    const fill = (leader ?? '\u00a0').repeat(
      leader || ruled ? Math.min(LONGEST_FILL, Math.ceil(widePt / (look.fontSizePt / 5))) : 1,
    );
    const gap = `<span class="gap" aria-hidden="true" style="${escapeAttr(runCss(look, ctx))}" data-fill="${fill}"></span>`;
    const end = after ? `<span class="end">${written(after)}</span>` : '';
    return `<span class="tab way" style="${wide}"><span>${before}</span>${gap}${end}</span>`;
  });
}

/** The line a break at the end of a paragraph leaves, as high as the paragraph's mark. */
function lineAfterBreak(
  p: Paragraph,
  resolved: ResolvedParagraphProperties,
  blanks: ReadonlyArray<Run>,
  ctx: EmitCtx,
): string {
  const letters = lineLetters({ ...p, runs: blanks }, ctx);
  const linePt = heldLinePt(resolved, letters, ctx);
  const css = [
    'display:block',
    ...(blanks.length > 0 ? ['white-space:pre-wrap'] : []),
    ...lineCss(resolved, linePt, letters),
  ].join(';');
  const html = blanks.map((run) => runHtml(run, p, { ...ctx, letters })).join('');
  return `<span style="${escapeAttr(css)}">${html || '&nbsp;'}</span>`;
}

/** The height the lines of a paragraph have from without: the document grid, or a sheet's row. */
function heldLinePt(
  r: ResolvedParagraphProperties,
  letters: Letters | undefined,
  ctx: EmitCtx,
): number | undefined {
  const onGrid = letters && r.snapToGrid !== false && ctx.rowPt;
  return onGrid ? gridLinePt(r, letters, onGrid) : ctx.linePt;
}

/**
 * How high a single line of a run's face is, in shares of its size: as Word sets it, or
 * Excel in a text box, and in all else 1.2, whatever the face. A face Word does not know
 * stands on the line of Times New Roman, and one Excel does not on Arial's.
 */
function faceLine(r: ResolvedRunProperties, ctx: EmitCtx): number {
  const family = r.fontFamily.ascii ?? '';
  if (ctx.isWord) {
    const own =
      wordLineOf(family, r.bold, r.italic) ?? wordLineOf('times new roman', r.bold, r.italic)!;
    return own.above + own.below;
  }
  if (!ctx.isExcel) return SLIDE_LINE;
  const [above, gap, below] = excelLineParts(family) ?? excelLineParts('arial')!;
  return (above + gap + below) / 2048;
}

/** The letters a paragraph's lines are as high as. */
interface Letters {
  /** The smallest, whose size and face the paragraph itself has: of two faces that with more text. */
  readonly least: ResolvedRunProperties;
  /** The size of the largest. */
  readonly tallestPt: number;
  /** A single line of theirs, in shares of that size. */
  readonly line: number;
}

/**
 * The letters that make a paragraph's lines. A line in CSS is no lower than the font of
 * its paragraph, the browser's own 12pt where none is told, though every letter in it
 * is smaller (CSS 2.1 §10.8.1), and lines of small letters stood too high; and CSS
 * counts spacing in letter sizes where Word and PowerPoint count it in lines of the
 * face, and the rest stood too low.
 *
 * Blanks do not count, however large, nor does a slide's bullet; a break does where no word
 * stands on any line.
 *
 * @param p   The paragraph.
 * @param ctx What the document is.
 * @returns Its letters, its mark's where it has nothing or blanks alone (§17.3.1.29).
 */
function lineLetters(p: Paragraph, ctx: EmitCtx): Letters {
  const { properties } = p;
  const inked = p.runs.filter((r) => isNoteMark(r) || (r.text !== '' && !isBlank(r.text, ctx)));
  const worded = ctx.slides ? inked.filter((r) => r.listMarker !== true) : inked;
  const broken = p.runs.filter((r) => r.text.includes('\n'));
  const counted = [worded, inked, broken].find((some) => some.length > 0);
  const runs = counted?.map((r) =>
    resolveRunProperties(r.properties, properties, EMPTY_STYLE_SHEET),
  ) ?? [resolveMarkProperties(properties.runProperties ?? {}, properties, EMPTY_STYLE_SHEET)];
  const leastPt = Math.min(...runs.map((r) => r.fontSizePt));
  const textOf = new Map<string | undefined, number>();
  runs.forEach((r, i) => {
    if (r.fontSizePt > leastPt) return;
    const face = r.fontFamily.ascii;
    textOf.set(face, (textOf.get(face) ?? 0) + (counted?.[i]?.text.length ?? 0));
  });
  const [main] = [...textOf].reduce((a, b) => (b[1] > a[1] ? b : a));
  const heights = runs.map((r) => r.fontSizePt * faceLine(r, ctx));
  const tallestPt = Math.max(...runs.map((r) => r.fontSizePt));
  return {
    least: runs.find((r) => r.fontSizePt === leastPt && r.fontFamily.ascii === main)!,
    tallestPt,
    line: Math.max(...heights) / tallestPt,
  };
}

/**
 * How high a line on the document grid is: as many of its rows as the letters need at
 * single spacing, or what the paragraph's spacing makes of one row where that is more, as
 * the page has it (§17.6.5, `onGridRows` of the layout).
 *
 * @returns Its height in points, or `undefined` where the paragraph states one exactly.
 */
function gridLinePt(
  { spacingLine, spacingLineRule }: ResolvedParagraphProperties,
  { line, tallestPt }: Letters,
  rowPt: number,
): number | undefined {
  if (spacingLineRule === 'exact') return undefined;
  const rows = Math.ceil((line * tallestPt) / rowPt - 1e-6) * rowPt;
  return Math.max(rows, spacingLineRule === 'auto' ? (spacingLine / 12) * rowPt : spacingLine);
}

const isNoteMark = (r: Run): boolean =>
  r.footnoteRef !== undefined || r.endnoteRef !== undefined || r.commentRef !== undefined;

/** Whether a text is only blanks, without those that stand on a line of Word's as letters do. */
const isBlank = (text: string, ctx: EmitCtx): boolean =>
  /^\s*$/u.test(text) &&
  !(ctx.isWord && [...text].some((ch) => WORD_LINE_BLANKS.has(ch.codePointAt(0)!)));

/** How high the lines of a paragraph are: so many points, or so many times its letters. */
type LineHeight =
  | { readonly pt: number }
  | { readonly times: number; readonly pt?: undefined }
  | undefined;

function lineHeight(
  r: ResolvedParagraphProperties,
  linePt: number | undefined,
  letters: Letters | undefined,
): LineHeight {
  if (linePt !== undefined) return { pt: linePt };
  if (r.spacingLine <= 0) return undefined;
  // §17.3.1.33 w:spacing — rule 'auto' means a multiple of single spacing
  // (240 twips = 12pt = 1.0); exact/atLeast are absolute.
  const own = letters?.line ?? 1;
  if (r.spacingLineRule === 'auto') return { times: (r.spacingLine / 12) * own };
  const isHigher = own * (letters?.tallestPt ?? 0) > r.spacingLine;
  return r.spacingLineRule === 'atLeast' && isHigher ? { times: own } : { pt: r.spacingLine };
}

/** How high an empty paragraph is with the space round it, in points. */
function emptyLinePt(p: Paragraph, ctx: EmitCtx): number {
  const r = resolveParagraphProperties(p.properties, EMPTY_STYLE_SHEET);
  return r.spacingBefore + singleLinePt(p, ctx) + r.spacingAfter;
}

/** How high one line of a paragraph is, in points. */
function singleLinePt(p: Paragraph, ctx: EmitCtx): number {
  const r = resolveParagraphProperties(p.properties, EMPTY_STYLE_SHEET);
  const letters = lineLetters(p, ctx);
  const line = lineHeight(r, heldLinePt(r, letters, ctx), letters);
  return line?.pt ?? (line?.times ?? letters.line) * letters.tallestPt;
}

/** The letters a line has without any, and its height. */
function lineCss(
  r: ResolvedParagraphProperties,
  linePt?: number,
  letters?: Letters,
): Array<string> {
  const css = letters ? faceCss(letters.least) : [];
  const line = lineHeight(r, linePt, letters);
  if (line)
    css.push(`line-height:${line.pt === undefined ? fmt(line.times) : `${fmt(line.pt)}pt`}`);
  return css;
}

function paragraphCss(r: ResolvedParagraphProperties, linePt?: number, letters?: Letters): string {
  const css: Array<string> = [];
  // §17.3.1.13 / §17.3.1.12 — in a `w:bidi` paragraph "left" and "right" are
  // the START and END of the line, so the alignment and the indents cross over
  // into sides, exactly as the paginated layout crosses them. CSS's own sides
  // are physical whatever `dir` says, and `text-align:right` on a bidi "right"
  // paragraph put it at the right where Word puts it at the left.
  const bidi = r.bidi === true;
  const align =
    bidi && r.alignment === 'left'
      ? 'right'
      : bidi && r.alignment === 'right'
        ? 'left'
        : r.alignment;
  if (align === 'center' || align === 'right' || (bidi && align === 'left')) {
    css.push(`text-align:${align}`);
  } else if (align === 'both' || align === 'distribute') css.push('text-align:justify');
  if (r.spacingBefore > 0) css.push(`margin-top:${fmt(r.spacingBefore)}pt`);
  if (r.spacingAfter > 0) css.push(`margin-bottom:${fmt(r.spacingAfter)}pt`);
  const indentLeft = bidi ? r.indentRight : r.indentLeft;
  const indentRight = bidi ? r.indentLeft : r.indentRight;
  if (indentLeft !== 0) css.push(`margin-left:${fmt(indentLeft)}pt`);
  if (indentRight !== 0) css.push(`margin-right:${fmt(indentRight)}pt`);
  if (r.indentFirstLine !== 0) css.push(`text-indent:${fmt(r.indentFirstLine)}pt`);
  css.push(...lineCss(r, linePt, letters));
  if (r.pageBreakBefore) css.push('break-before:page');
  // §17.3.1.31 — the band behind the paragraph, which the page draws and this
  // did not; text whose colour is automatic is judged against it.
  if (r.shading) css.push(`background-color:#${r.shading.colorHex}`);
  return css.join(';');
}

// ---------------------------------------------------------------------------
// Runs
// ---------------------------------------------------------------------------

function runHtml(run: Run, p: Paragraph, ctx: EmitCtx): string {
  if (run.footnoteRef !== undefined || run.endnoteRef !== undefined) {
    const isFoot = run.footnoteRef !== undefined;
    const id = isFoot ? run.footnoteRef : run.endnoteRef!;
    const n = (isFoot ? ctx.notes.footnotes : ctx.notes.endnotes).get(id);
    if (n === undefined) return '';
    const prefix = isFoot ? 'fn' : 'en';
    const ids = `href="#${prefix}-${n}" id="${prefix}ref-${n}"`;
    // §17.11.14 — a mark of its own prints as it is, in its run's own style,
    // and takes no number; a mark with no text leaves the backlink a place to
    // land and nothing to click.
    if (run.customMark) {
      const mark = runHtml({ text: run.text, properties: run.properties }, p, ctx);
      return mark === '' ? `<a id="${prefix}ref-${n}"></a>` : `<a ${ids}>${mark}</a>`;
    }
    const label = (isFoot ? ctx.notes.labels.footnote : ctx.notes.labels.endnote).get(id) ?? '';
    return raisedMark(label, run, p, ctx, (html) => `<a ${ids}>${html}</a>`);
  }
  // §17.13.4.1 comment reference: a bracketed superscript marker linking to the
  // comment's entry in the end section. A dangling id (no comments part) → no
  // marker.
  if (run.commentRef !== undefined) {
    const n = ctx.notes.comments.get(run.commentRef);
    if (n === undefined) return '';
    const mark = `<a href="#cm-${n}" id="cmref-${n}">`;
    return raisedMark(`[${n}]`, run, p, ctx, (html) => `${mark}${html}</a>`, 'comment-ref');
  }
  // Inside note content the w:footnoteRef placeholder prints the note's own
  // label, which emitNotesSection has put in its text (substituteNoteNumber).
  if (run.math !== undefined) {
    ctx.losses.push({
      severity: 'dropped',
      feature: FEATURES.math,
      detail: 'inline math not rendered by the HTML writer (v0)',
    });
    return '';
  }
  if (run.inlineImage) {
    const img = run.inlineImage;
    return pictureHtml(img, ctx);
  }
  // §18.8.31 — a number format's fill and blanks (CELL_PIECES_CSS), in the
  // run's own font: that is what their width is measured in.
  if (run.fillChar !== undefined || run.blankWidthOf !== undefined) {
    const css = runCss(resolveRunProperties(run.properties, p.properties, EMPTY_STYLE_SHEET), ctx);
    const styleAttr = css ? ` style="${escapeAttr(css)}"` : '';
    if (run.fillChar !== undefined) {
      // A fill of spaces draws nothing: the room is all it takes.
      const fill = /\s/.test(run.fillChar) ? '' : run.fillChar.repeat(FILL_REPEAT);
      return `<span class="nf-fill"${styleAttr}${fill ? ` data-fill="${escapeAttr(fill)}"` : ''}></span>`;
    }
    return `<span class="nf-blank"${styleAttr} data-w="${escapeAttr(run.blankWidthOf!)}">${textHtml(run.text)}</span>`;
  }
  if (run.text.length === 0) return '';

  const resolved = resolveRunProperties(run.properties, p.properties, EMPTY_STYLE_SHEET);
  let html = lettersHtml(run.text, resolved, ctx);
  // §17.13.4 comment range: highlight the commented span (CM2c).
  if (run.commentRangeRefs && run.commentRangeRefs.length > 0) {
    html = `<span class="comment-range">${html}</span>`;
  }
  return inLink(html, run, ctx);
}

/** The mark of a note or a comment: raised, whatever its run says, as on the page. */
function raisedMark(
  text: string,
  run: Run,
  p: Paragraph,
  ctx: EmitCtx,
  linked: (html: string) => string,
  className?: string,
): string {
  const own = resolveRunProperties(run.properties, p.properties, EMPTY_STYLE_SHEET);
  return lettersHtml(text, { ...own, verticalAlign: 'superscript' }, ctx, linked, className);
}

/**
 * Letters in their run's looks. Raised or lowered they are as small and as far off the
 * line as on the page, in a tag of their run's own size: that is what the line is as
 * high as, one of such letters alone too.
 */
function lettersHtml(
  text: string,
  r: ResolvedRunProperties,
  ctx: EmitCtx,
  within: (html: string) => string = (html) => html,
  className?: string,
): string {
  const script = r.verticalAlign === 'baseline' ? undefined : r.verticalAlign;
  const place = script && scriptPlaceOf(script, r, ctx);
  const style = [
    ...(place ? [`vertical-align:${fmt(place.risePt)}pt`] : []),
    runCss(place ? { ...r, fontSizePt: pt(place.sizePt) } : r, ctx),
    ...(ctx.kernsByRun && asksForKerning(r) ? ['font-kerning:normal'] : []),
    ...(ctx.isWord && asksForLigatures(r, ctx.compatibilityMode)
      ? ['font-variant-ligatures:normal']
      : []),
    ...(!place && takesNoRoom(r, ctx.letters) ? ['line-height:0'] : []),
  ].join(';');
  tellOfShadow(r.letterShadow, ctx);
  const dir = r.rtl ? ' dir="rtl"' : '';
  const shown =
    r.smallCaps && !r.caps ? smallCapitalsHtml(text, r, place?.sizePt, ctx) : textHtml(text);
  const html = within(`<span${dir} style="${escapeAttr(style)}">${shown}</span>`);
  if (!place) return html;
  const tag = script === 'superscript' ? 'sup' : 'sub';
  const family = r.fontFamily.ascii;
  const own =
    `${family ? `font-family:${fontStack(family)};` : ''}font-size:${fmt(r.fontSizePt)}pt` +
    (takesNoRoom(r, ctx.letters) ? ';line-height:0' : '');
  const named = className === undefined ? '' : ` class="${className}"`;
  return `<${tag}${named} style="${escapeAttr(own)}">${html}</${tag}>`;
}

/**
 * The text of a run in small capitals (§17.3.2.33), as the page sets it: the letters that are
 * lower case smaller, in the capitals of the run's own face and not in what a face may have
 * for small ones, which neither Word nor PowerPoint shows. The run's own tag has its size,
 * which the line is as high as.
 *
 * @param scriptPt The size raised or lowered letters have, if they are.
 */
function smallCapitalsHtml(
  text: string,
  r: ResolvedRunProperties,
  scriptPt: number | undefined,
  ctx: EmitCtx,
): string {
  const inWord = ctx.isWord === true;
  const share = (scriptPt ?? r.fontSizePt) / r.fontSizePt;
  const css = `font-size:${fmt(smallCapitalPt(r.fontSizePt, inWord) * share)}pt`;
  /** How a character is set: small, small but as it is, which Word sets "ß", or in full. */
  const kindAt = (i: number): 'small' | 'kept' | 'full' =>
    !isSmallCapital(text[i]!, inWord) ? 'full' : inWord && text[i] === '\u00df' ? 'kept' : 'small';
  const out: Array<string> = [];
  let from = 0;
  for (let i = 1; i <= text.length; i++) {
    const kind = kindAt(from);
    if (i < text.length && kindAt(i) === kind) continue;
    const part = textHtml(text.slice(from, i));
    const style = kind === 'small' ? `${css};text-transform:uppercase` : css;
    out.push(kind === 'full' ? part : `<span style="${style}">${part}</span>`);
    from = i;
  }
  return out.join('');
}

/**
 * Whether a run leaves the height of its line to the paragraph's own letters: one larger
 * than all that count, and one no larger than those in another face. A browser puts the
 * middle of each face's letters in the middle of its line, and two faces, such as a bullet
 * and its words, made one line higher than either.
 */
function takesNoRoom(r: ResolvedRunProperties, letters: Letters | undefined): boolean {
  if (!letters) return false;
  const { least, tallestPt } = letters;
  return (
    r.fontSizePt > tallestPt ||
    (r.fontSizePt <= least.fontSizePt && r.fontFamily.ascii !== least.fontFamily.ascii)
  );
}

/** Where a run's raised or lowered letters stand: Word's rule in its documents, else one share. */
function scriptPlaceOf(script: LetterScript, r: ResolvedRunProperties, ctx: EmitCtx): ScriptPlace {
  return ctx.isWord
    ? wordScriptOf(script, r.fontSizePt, r.fontFamily.ascii, r.bold, r.italic)
    : flatScriptPlace(script, r.fontSizePt, r.scriptRise);
}

/**
 * Something in the link a click on it follows; as it is where it has none, or one
 * a page may not have, which is told.
 *
 * @param html   What is clicked on.
 * @param target Where the link leads, if there is one.
 * @param ctx    The document.
 * @param css    The looks of the link itself.
 */
function inLink(html: string, target: LinkTarget | undefined, ctx: EmitCtx, css = ''): string {
  const style = css ? ` style="${css}"` : '';
  const { href, anchor } = target ?? {};
  if (href === undefined) {
    // Internal link: a #-fragment to the bookmark's id — a document-local
    // name, not a URL, so the scheme allowlist does not apply.
    if (anchor === undefined) return html;
    return `<a href="#bm-${encodeURIComponent(anchor)}"${style}>${html}</a>`;
  }
  // Untrusted input: only allowlisted schemes become clickable (core/links).
  const safe = sanitizeHref(href);
  if (safe !== undefined) return `<a href="${escapeAttr(safe)}"${style}>${html}</a>`;
  ctx.losses.push({
    severity: 'degraded',
    feature: FEATURES.hyperlinks,
    detail: REFUSED_LINK,
  });
  return html;
}

/** The family and the size of a run. */
function faceCss(r: ResolvedRunProperties): Array<string> {
  const family = r.fontFamily.ascii;
  const size = `font-size:${fmt(r.fontSizePt)}pt`;
  return family ? [`font-family:${fontStack(family)}`, size] : [size];
}

function runCss(
  r: ResolvedRunProperties,
  ctx: Pick<EmitCtx, 'turnedShadow' | 'shadowOfBox'>,
): string {
  const css = faceCss(r);
  if (r.bold) css.push('font-weight:700');
  if (r.italic) css.push('font-style:italic');
  // §17.3.2.5 `w:caps` — the text stays as it is stored, to be found and copied.
  if (r.caps) css.push('text-transform:uppercase');
  const deco: Array<string> = [];
  const underlined = r.underline !== 'none';
  if (underlined) deco.push('underline');
  if (r.strike) deco.push('line-through');
  if (deco.length > 0) {
    css.push(`text-decoration-line:${deco.join(' ')}`);
    // One kind of line for both: a page has no way to say two.
    const style = underlined
      ? decorationStyle(r.underline)
      : r.doubleStrike === true
        ? 'double'
        : undefined;
    if (style) css.push(`text-decoration-style:${style}`);
  }
  // Letters the page shows through, or that have an outline and no fill.
  const alpha = Math.round(Math.max(0, r.textAlpha ?? 1) * 255);
  const behind = runBackgroundHex(r);
  if (r.textGradient && alpha > 0 && behind === undefined) {
    css.push(...sweptCss(r.textGradient, alpha));
    if (deco.length > 0) css.push(`text-decoration-color:#${r.colorHex}`);
  } else if (alpha < 255) {
    css.push(`color:#${r.colorHex}${hexByte(alpha)}`);
  } else if (r.colorHex !== '000000') css.push(`color:#${r.colorHex}`);
  if (r.textOutline) {
    css.push(`-webkit-text-stroke:${fmt(r.textOutline.widthPt)}pt #${r.textOutline.colorHex}`);
  }
  // A fill cut out of the run's ground lies under a shadow of its text.
  const isSwept = r.textGradient !== undefined && alpha > 0 && behind === undefined;
  const stated = r.letterShadow && shadowOfLetters(r.letterShadow, r.fontSizePt);
  const own = stated && (ctx.turnedShadow?.(stated) ?? stated);
  const cast = own?.warp ? undefined : own;
  // What the box states for all its letters is inherited, and wrong for those that are not solid.
  if (cast || (ctx.shadowOfBox && (isSwept || alpha < 255))) {
    const all = [cast, ctx.shadowOfBox].filter((shadow) => shadow !== undefined);
    css.push(shadowOfWordsCss(all, isSwept ? 'ground' : 'letters', alpha / 255));
    if (isSwept && ctx.shadowOfBox) css.push('text-shadow:none');
  }
  // §17.3.2.32 / §17.3.2.15 — the run's own background, its shading or its
  // highlight, which the page draws and this did not.
  if (behind !== undefined) css.push(`background-color:#${behind}`);
  return css.join(';');
}

/**
 * §20.1.8.45 — the shadows of letters: that of their run, over that of the box they are in,
 * which the first casts as they do (see letterShadows).
 *
 * @param shadows The shadows, the run's before the box's; none is scaled or skewed.
 * @param by      What casts them: the letters, or a ground that is cut to them.
 * @param seen    How opaque the letters are, `0..1`. Of a ground the filter sees it itself.
 */
function shadowOfWordsCss(
  shadows: ReadonlyArray<ShapeShadow>,
  by: 'letters' | 'ground',
  seen = 1,
): string {
  // The blur of a style sheet is two of its Gaussian's sigmas.
  const css = ({ dxPt, dyPt, blurPt, colorHex, alpha }: ShapeShadow, through: number): string =>
    [
      ...[dxPt, dyPt, 2 * shadowSigma(blurPt)].map((v) => `${fmt(v)}pt`),
      cssColor(colorHex, alpha * through),
    ].join(' ');
  // One filter is laid over what the one before it has made, its shadow with it.
  if (by === 'ground') {
    return `filter:${shadows.map((shadow) => `drop-shadow(${css(shadow, 1)})`).join(' ')}`;
  }
  const [own, ofBox] = shadows;
  const again =
    own && ofBox
      ? [
          {
            ...ofBox,
            dxPt: own.dxPt + ofBox.dxPt,
            dyPt: own.dyPt + ofBox.dyPt,
            blurPt: Math.hypot(own.blurPt, ofBox.blurPt),
            alpha: own.alpha * ofBox.alpha,
          },
        ]
      : [];
  return `text-shadow:${[...shadows, ...again].map((shadow) => css(shadow, seen)).join(',')}`;
}

/** Tells, once, of a run's shadow a style sheet has none of: it would be as large as the letters. */
function tellOfShadow(shadow: ShapeShadow | undefined, ctx: EmitCtx): void {
  const detail = 'a shadow of letters that is scaled or skewed';
  if (!shadow?.warp || ctx.losses.some((loss) => loss.detail === detail)) return;
  ctx.losses.push({ severity: 'dropped', feature: FEATURES.text, detail });
}

const hexByte = (n: number): string => n.toString(16).padStart(2, '0');

/**
 * §20.1.8.33 — letters filled with a sweep of colours: the ground of the run,
 * cut to its letters, and on each line anew, as PowerPoint draws it. A run on a
 * ground of its own keeps the one colour, since that would be cut as well.
 */
const sweptCss = (gradient: ShapeGradient, alpha: number): Array<string> => [
  `background-image:${gradientCss(gradient, alpha)}`,
  '-webkit-background-clip:text;background-clip:text',
  '-webkit-box-decoration-break:clone;box-decoration-break:clone',
  'color:transparent',
];

/**
 * A sweep of colours over a box, as CSS states one.
 *
 * @param gradient The sweep.
 * @param alpha    How opaque it is on the whole, 0..255; left out, each stop's own.
 */
function gradientCss(gradient: ShapeGradient, alpha?: number): string {
  const { kind, angle = 0, center = { x: 0.5, y: 0.5 }, sweep, stops } = drawnGradient(gradient);
  const list = stops.map((s) => {
    const opacity = alpha ?? Math.round((s.alpha ?? 1) * 255);
    return `#${s.colorHex}${opacity < 255 ? hexByte(opacity) : ''} ${fmt(s.offset * 100)}%`;
  });
  const form = sweep === undefined || sweep === 'circle' ? 'circle' : 'ellipse';
  // CSS counts its angles from straight up, DrawingML from the left to the right.
  const laid =
    kind === 'linear'
      ? `linear-gradient(${fmt(angle + 90)}deg`
      : `radial-gradient(${form} farthest-corner at ${fmt(center.x * 100)}% ${fmt(center.y * 100)}%`;
  return `${laid},${list.join(',')})`;
}

/**
 * A family as CSS asks for it: the document's own, then — where the page is
 * read without that font, which for Calibri is anywhere Office is not — its
 * open metric twin, then the class of face it is. Without the class a browser
 * that lacks the font falls to its default, a serif: a Calibri sheet came out
 * in Times.
 *
 * The name is a CSS string in SINGLE quotes. The declaration goes into a
 * double-quoted `style` attribute, where a double quote ended the attribute
 * and took the size, weight and colour after the family with it.
 */
function fontStack(family: string): string {
  const name = family.replace(/\s+/gu, ' ').replaceAll('\\', '\\\\').replaceAll("'", "\\'");
  return [`'${name}'`, ...FALLBACKS[resolveFamilyStyle(family).key]].join(',');
}

/** What follows a family in its stack, by the open substitute it maps to. */
const FALLBACKS: Readonly<Record<FamilyKey, ReadonlyArray<string>>> = {
  carlito: ['Carlito', 'sans-serif'],
  // Caladea draws no Cyrillic and no Greek; a browser takes each letter it
  // lacks from the next family in the stack, and Noto Serif is the one the
  // PDF borrows them from (see `companionOf`).
  caladea: ['Caladea', 'Noto Serif', 'serif'],
  gelasio: ['Gelasio', 'Noto Serif', 'serif'],
  comicrelief: ['Comic Relief', 'sans-serif'],
  arimo: ['sans-serif'],
  tinos: ['serif'],
  cousine: ['monospace'],
  notoserif: ['Noto Serif', 'serif'],
};

function decorationStyle(u: ResolvedRunProperties['underline'] & string): string | undefined {
  switch (u) {
    case 'double':
      return 'double';
    case 'dotted':
    case 'dottedHeavy':
      return 'dotted';
    case 'dash':
    case 'dashHeavy':
    case 'dashLong':
    case 'dashLongHeavy':
    case 'dotDash':
    case 'dashDotHeavy':
    case 'dotDotDash':
    case 'dashDotDotHeavy':
      return 'dashed';
    case 'wave':
    case 'wavyHeavy':
    case 'wavyDouble':
      return 'wavy';
    default:
      return undefined; // single/thick → solid (the default)
  }
}

// Escape, then map the control characters the model uses: '\t' (list markers,
// w:tab) → a fixed gap, '\n' (w:br) → a line break.
function textHtml(text: string): string {
  return escapeText(text).replaceAll('\t', '<span class="tab"></span>').replaceAll('\n', '<br/>');
}

// ---------------------------------------------------------------------------
// Tables
// ---------------------------------------------------------------------------

function emitTable(out: Array<string>, table: Table, ctx: EmitCtx): void {
  const { rowPt, ...offGrid } = { ...ctx, columnPt: undefined };
  const inCells: EmitCtx = ctx.gridInCells && rowPt !== undefined ? { ...offGrid, rowPt } : offGrid;
  const css: Array<string> = [];
  const fixed = table.properties.layout === 'fixed';
  const columns = ctx.isWord ? askedColumns(table) : table.grid.map((widthPt) => ({ widthPt }));
  // §17.4.63 — Word writes an automatic width as one of 0: the table is then as wide as
  // its columns, and not squeezed to the longest word of each.
  const { widthPt: statedPt = 0, widthFraction = 0, widthType = 'dxa' } = table.properties;
  if (widthType === 'dxa' && statedPt > 0) css.push(`width:${fmt(statedPt)}pt`);
  else if (widthType === 'pct' && widthFraction > 0) css.push(`width:${fmt(widthFraction * 100)}%`);
  else if (fixed && table.grid.length > 0) {
    // A fixed table is as wide as its columns. CSS lays a table out by its
    // columns only when the table has a width of its own (CSS 2.1 §17.5.2.1):
    // left `auto`, `table-layout:fixed` is ignored and the browser sizes the
    // columns to their content — a sheet's column widths are the author's.
    const widthOf = (c: AskedColumn | undefined, i: number): number =>
      c && 'widthPt' in c ? c.widthPt : (table.grid[i] ?? 0);
    css.push(`width:${fmt(sumOf(columns.map(widthOf)))}pt`);
  }
  if (fixed) css.push('table-layout:fixed');
  // A line is no lower than the font of its paragraph, though every letter in it
  // is smaller: at the browser's own 12pt no row of a sheet was under 12pt high.
  const least = ctx.surface ? leastSize(table) : undefined;
  if (least !== undefined) css.push(`font-size:${fmt(least)}pt`);
  // What a leaned cell draws stands behind the table's text and no further.
  if (table.rows.some((r) => r.cells.some((c) => c.properties.turnedText?.leans))) {
    // The left edge is the sheet's: Excel cuts there what leans out over it.
    css.push('clip-path:inset(-1pt -999pt -1pt -1pt)');
  }
  // §17.4.1 — a table that reads from right to left begins at the right.
  const { alignment, rightToLeft } = table.properties;
  if (alignment === 'center') css.push('margin-left:auto;margin-right:auto');
  else if ((alignment === 'right') !== (rightToLeft === true)) css.push('margin-left:auto');
  out.push(`<table${css.length > 0 ? ` style="${css.join(';')}"` : ''}>`);

  if (columns.length > 0) {
    out.push('<colgroup>');
    for (const c of columns) {
      const width = c && ('widthPt' in c ? `${fmt(c.widthPt)}pt` : `${fmt(c.share * 100)}%`);
      out.push(width === undefined ? '<col/>' : `<col style="width:${width}"/>`);
    }
    out.push('</colgroup>');
  }

  // Grid-column starts per cell (cells carry no explicit position; vertical
  // merges are resolved by column like the layout's rowSpan derivation).
  const colStarts = table.rows.map((row) => {
    let col = 0;
    return row.cells.map((cell) => {
      const start = col;
      col += cell.properties.colSpan ?? 1;
      return start;
    });
  });

  // Which cell stands at each grid position — wanted only where the window's
  // gridlines are drawn, to know whose edge each one is (claimedEdges).
  const cellGrid = table.properties.gridlines ? gridOfCells(table, colStarts) : undefined;

  // Sticky-pane offsets for a frozen worksheet view (E-SHEET SE3). Left offsets
  // are exact (cumulative grid column widths); top offsets sum each row's height,
  // falling back to Excel's ~15pt default for rows without an explicit one.
  const frozen = table.properties.frozen;
  const leftOffsets: Array<number> = [];
  const topOffsets: Array<number> = [];
  if (frozen) {
    let left = 0;
    for (const w of table.grid) {
      leftOffsets.push(left);
      left += w;
    }
    let top = 0;
    for (const row of table.rows) {
      topOffsets.push(top);
      top += row.properties.height ?? 15;
    }
  }

  for (let ri = 0; ri < table.rows.length; ri++) {
    const row = table.rows[ri]!;
    // §17.4.81 — a row as tall as it says, or taller where its content needs
    // it: a browser grows a row past its `height` as `atLeast` does. A
    // spreadsheet row is always given one, and its default is not a browser's
    // line — Calibri 11's row is 15pt where the text needs about 13.
    const { height, heightRule } = row.properties;
    const besidePt = ctx.isWord && height !== undefined ? marginsBesideHeight(row, table) : 0;
    out.push(
      height !== undefined && heightRule !== 'auto'
        ? `<tr style="height:${fmt(height + besidePt)}pt">`
        : '<tr>',
    );
    const { cells, leans } = leanedCells(row, colStarts[ri]!, table.grid);
    // In a frozen row a cell's text that runs on to the right goes over the
    // next cell's white ground, which stands in front of it otherwise.
    const runsOn =
      frozen !== undefined &&
      ri < frozen.rows &&
      cells.some(({ properties: { turnedText: t } }) => t && Number(t.turn) > 0 && t.turn !== 90);
    for (let ci = 0; ci < cells.length; ci++) {
      const cell = cells[ci]!;
      const merge = cell.properties.merge;
      // Continuation cells are covered by the start cell's rowspan.
      if (merge === 'middle' || merge === 'end') continue;
      const cs = colStarts[ri]![ci]!;
      const rowSpan = merge === 'start' ? mergeRowSpan(table, colStarts, ri, cs) : 1;
      const claimed = cellGrid
        ? claimedEdges(cellGrid, ri, cs, cs + (cell.properties.colSpan ?? 1) - 1, rowSpan)
        : undefined;
      const flagInsetPt = noteFlagInset(cell, cs, table.grid);
      const lean = leans.get(ci);
      const { textRoom: room, textAcross = 0 } = cell.properties;
      const widthPt = sumOf(table.grid.slice(cs, cs + (cell.properties.colSpan ?? 1)));
      const boxEnd = cs + 1 + textAcross;
      // Its text goes over its neighbours' grounds as well, on either side.
      const runsOver =
        (room !== undefined || textAcross > 0) && frozen !== undefined && ri < frozen.rows;
      emitCell(out, cell, table, inCells, {
        ...(lean ? { lean } : {}),
        ...(cell.properties.turnedText
          ? {
              boxPt: {
                width: widthPt,
                height: sumOf(
                  table.rows.slice(ri, ri + rowSpan).map((r) => r.properties.height ?? 15),
                ),
                isFixed: heightRule === 'exact' || rowSpan > 1,
              },
            }
          : {}),
        ...(ctx.surface ? { text: { roomPt: cellRoomPt(table, ri, rowSpan, cell), widthPt } } : {}),
        ...(runsOn || runsOver ? { inFrontOf: cells.length - ci } : {}),
        ...(room || textAcross > 0
          ? {
              textBoxPt: {
                before: sumOf(table.grid.slice(Math.max(0, cs - (room?.before ?? 0)), cs)),
                across: sumOf(table.grid.slice(cs + 1, boxEnd)),
                after: sumOf(table.grid.slice(boxEnd, boxEnd + (room?.after ?? 0))),
              },
            }
          : {}),
        ...(leans.size > 0 && !lean ? { byLeaned: true } : {}),
        ...(flagInsetPt > 0 ? { flagInsetPt } : {}),
        ...(claimed && claimed.size > 0 ? { claimed } : {}),
        ...(ctx.isWord && heightRule === 'exact' ? { isExact: true } : {}),
        isHeader: row.properties.isHeader === true,
        firstRow: ri === 0,
        lastRow: ri === table.rows.length - 1,
        firstCol: cs === 0,
        lastCol: cs + (cell.properties.colSpan ?? 1) >= table.grid.length,
        rowSpan,
        ...(frozen && ri < frozen.rows ? { stickyTop: topOffsets[ri]! } : {}),
        ...(frozen && cs < frozen.cols ? { stickyLeft: leftOffsets[cs]! } : {}),
      });
    }
    out.push('</tr>');
  }
  out.push('</table>');
}

/**
 * How far a note's flag stands in from the cell's side: the width of the
 * columns its text only borrowed (CellProperties.paintColumns) — after its own
 * column, or before it where the span runs leftwards (paintAtEnd).
 */
function noteFlagInset(cell: TableCell, colStart: number, grid: ReadonlyArray<number>): number {
  const p = cell.properties;
  const span = p.colSpan ?? 1;
  if (!p.noteFlag || p.paintColumns === undefined || p.paintColumns >= span) return 0;
  const borrowed = p.paintAtEnd
    ? grid.slice(colStart, colStart + span - p.paintColumns)
    : grid.slice(colStart + p.paintColumns, colStart + span);
  return borrowed.reduce((sum, w) => sum + w, 0);
}

/** The cell at each row × grid column (a spanning cell at every column it covers). */
function gridOfCells(
  table: Table,
  colStarts: ReadonlyArray<ReadonlyArray<number>>,
): Array<Array<TableCell | undefined>> {
  return table.rows.map((row, ri) => {
    const line = new Array<TableCell | undefined>(table.grid.length).fill(undefined);
    row.cells.forEach((cell, ci) => {
      const start = colStarts[ri]![ci]!;
      for (let k = 0; k < (cell.properties.colSpan ?? 1); k++) line[start + k] = cell;
    });
    return line;
  });
}

/**
 * The edges of a cell (rows `ri`…`ri + rowSpan − 1`, columns `c0`…`c1`) that a
 * neighbour across them CLAIMS: one that rules its facing side, or is filled.
 * A window's gridline gives way there. Collapsed borders are settled edge by
 * edge, wider first and then by position, and a gridline is as wide as a
 * thin rule once the browser rounds both to a pixel — so the cell above or to
 * the left won, and a merged range ruled all round showed only two of its four
 * sides. Excel draws no gridline along a filled cell either. Where only some of
 * the neighbours claim the edge, the others draw their own gridline on it.
 */
function claimedEdges(
  grid: ReadonlyArray<ReadonlyArray<TableCell | undefined>>,
  ri: number,
  c0: number,
  c1: number,
  rowSpan: number,
): Set<'top' | 'bottom' | 'left' | 'right'> {
  const claims = (
    cell: TableCell | undefined,
    facing: 'top' | 'bottom' | 'left' | 'right',
  ): boolean => {
    if (!cell) return false;
    if (cell.properties.shading) return true;
    const b = cell.properties.borders?.[facing];
    return b !== undefined && b.style !== 'none';
  };
  const out = new Set<'top' | 'bottom' | 'left' | 'right'>();
  for (let c = c0; c <= c1; c++) {
    if (claims(grid[ri - 1]?.[c], 'bottom')) out.add('top');
    if (claims(grid[ri + rowSpan]?.[c], 'top')) out.add('bottom');
  }
  for (let r = ri; r < ri + rowSpan; r++) {
    if (claims(grid[r]?.[c0 - 1], 'right')) out.add('left');
    if (claims(grid[r]?.[c1 + 1], 'left')) out.add('right');
  }
  return out;
}

/**
 * A row's cells as they stand upright, and what those that lean with their
 * text draw besides (leanedRow). An upright rule that a leaned cell runs over
 * is left out, as the page leaves it out: from the foot of the cell's far side
 * to its top, where that side has a rule or the cell a ground.
 *
 * @param row       The row.
 * @param colStarts The grid column each cell begins at.
 * @param grid      The columns' widths.
 * @returns The cells, and what each leaned one draws by its place in the row.
 */
function leanedCells(
  row: TableRow,
  colStarts: ReadonlyArray<number>,
  grid: ReadonlyArray<number>,
): ReturnType<typeof leanedRow> {
  const leaned = leanedRow(row.cells);
  if (leaned.leans.size === 0) return leaned;
  const edge = (ci: number): number => sumOf(grid.slice(0, colStarts[ci] ?? grid.length));
  const under: Array<readonly [number, number]> = [];
  for (const [ci, lean] of leaned.leans) {
    const turn = Number(row.cells[ci]!.properties.turnedText!.turn);
    const off = (row.properties.height ?? 15) / Math.tan((turn * Math.PI) / 180);
    const [left, right] = [edge(ci), edge(ci + 1)];
    if (off > 0 && (lean.shading || lean.right)) under.push([right, right + off]);
    if (off < 0 && (lean.shading || lean.left)) under.push([left + off, left]);
  }
  const isUnder = (x: number): boolean =>
    under.some(([from, to]) => x >= from - 0.01 && x <= to + 0.01);
  const none: Border = { style: 'none' };
  return {
    leans: leaned.leans,
    cells: leaned.cells.map((cell, ci) => {
      const [left, right] = [isUnder(edge(ci)), isUnder(edge(ci + 1))];
      if (!left && !right) return cell;
      const borders = {
        ...cell.properties.borders,
        ...(left ? { left: none } : {}),
        ...(right ? { right: none } : {}),
      };
      return { ...cell, properties: { ...cell.properties, borders } };
    }),
  };
}
/**
 * §17.4.81 — what a Word document's row has beside its stated height, in points: the
 * margins of its cells, the one under the text alone where the height is an exact one.
 * A browser counts a cell's padding in the row's height.
 *
 * @param row   The row.
 * @param table Its table, which states the margins its cells do not.
 * @returns The margins every cell of the row stands in.
 */
function marginsBesideHeight(row: TableRow, table: Table): number {
  const around = table.properties.defaultCellMargins;
  const widest = (side: 'top' | 'bottom'): number =>
    Math.max(
      0,
      ...row.cells
        .filter(({ properties: { merge } }) => merge !== 'middle' && merge !== 'end')
        .map(({ properties: { margins } }) => margins?.[side] ?? around?.[side] ?? 0),
    );
  return widest('bottom') + (row.properties.heightRule === 'exact' ? 0 : widest('top'));
}

function mergeRowSpan(
  table: Table,
  colStarts: ReadonlyArray<ReadonlyArray<number>>,
  startRow: number,
  colStart: number,
): number {
  let span = 1;
  for (let r = startRow + 1; r < table.rows.length; r++) {
    const row = table.rows[r]!;
    const idx = colStarts[r]!.findIndex((c) => c === colStart);
    const cell = idx >= 0 ? row.cells[idx] : undefined;
    const merge = cell?.properties.merge;
    if (merge !== 'middle' && merge !== 'end') break;
    span++;
    if (merge === 'end') break;
  }
  return span;
}

/** How far a cell's text may stand beyond its sides, in points. */
interface TextBoxPt {
  /** Over empty neighbours to the left, and to the right (CellProperties.textRoom). */
  readonly before: number;
  readonly after: number;
  /** The cells after it that it is centred across (CellProperties.textAcross). */
  readonly across: number;
}

interface CellPos {
  readonly isHeader: boolean;
  readonly firstRow: boolean;
  readonly lastRow: boolean;
  readonly firstCol: boolean;
  readonly lastCol: boolean;
  readonly rowSpan: number;
  // Sticky-pane offsets (pt) for a frozen-pane sheet (E-SHEET SE3): present when
  // this cell sits in a frozen top row / left column. undefined ⇒ scrolls.
  readonly stickyTop?: number;
  readonly stickyLeft?: number;
  /** The sides whose edge a neighbour claims — see {@link claimedEdges}. */
  readonly claimed?: ReadonlySet<'top' | 'bottom' | 'left' | 'right'>;
  /** What the cell draws along its slope where it leans (see leanedRow). */
  readonly lean?: CellLean;
  /** The cell's columns and rows together, for its turned text. */
  readonly boxPt?: { readonly width: number; readonly height: number; readonly isFixed: boolean };
  /** How high its text may stand, and the width of its columns, in a worksheet. */
  readonly text?: { readonly roomPt: number; readonly widthPt: number };
  /** Whether it stands upright in a row where others lean, whose grounds go over its own. */
  readonly byLeaned?: boolean;
  /** How many cells of a frozen row this one stands in front of. */
  readonly inFrontOf?: number;
  /**
   * How far in from its side a note's flag stands: a cell whose text ran on
   * over its neighbours spans them, and the flag belongs at its OWN edge.
   */
  readonly flagInsetPt?: number;
  /** Where its text may stand beyond its own sides. */
  readonly textBoxPt?: TextBoxPt;
  /** It is in a row of a Word table whose height is an exact one. */
  readonly isExact?: true;
}

/**
 * Whether a drawing or a table in a cell stands out of its text's flow. It has no part in
 * the width of the column then, on the page either: there it stands over what is beside
 * it, here it takes the width the column has without it.
 */
function standsApart(el: BodyElement): boolean {
  if (el.kind === 'paragraph') return false;
  if (el.kind === 'table') return el.table.properties.float !== undefined;
  const block = el.kind === 'image' ? el.image : el.kind === 'chart' ? el.chart : el.shape;
  return block.float !== undefined;
}

/** Whether a paragraph has nothing in it but its mark. */
const isEmpty = (el: BodyElement): boolean =>
  el.kind === 'paragraph' && el.paragraph.runs.every(holdsNothing);

/** Whether a paragraph has nothing in it but blanks. */
const hasBlanksAlone = (el: BodyElement): boolean =>
  el.kind === 'paragraph' &&
  el.paragraph.runs.every((run) => holdsNothing({ ...run, text: run.text.trim() }));

function emitCell(
  out: Array<string>,
  cell: TableCell,
  table: Table,
  ctx: EmitCtx,
  pos: CellPos,
): void {
  const tag = pos.isHeader ? 'th' : 'td';
  const attrs: Array<string> = [];
  const colSpan = cell.properties.colSpan ?? 1;
  if (colSpan > 1) attrs.push(`colspan="${colSpan}"`);
  if (pos.rowSpan > 1) attrs.push(`rowspan="${pos.rowSpan}"`);

  const css: Array<string> = [];
  // Each cell takes its own border, inheriting the table default (outer side
  // on edge cells, insideH/insideV between cells). The layout's §17.4
  // heavier-border conflict pass is page-rendering territory; with
  // border-collapse the browser performs its own conflict resolution.
  const t = table.properties.borders;
  const c = cell.properties.borders;
  // A worksheet's grid on a screen: whatever edge the cell's own borders and
  // the table's leave bare — unless the cell is filled, which covers it, or
  // the neighbour across the edge claims it.
  const g = cell.properties.shading || pos.lean?.shading ? undefined : table.properties.gridlines;
  const gridOn = (side: 'top' | 'bottom' | 'left' | 'right'): Border | undefined =>
    pos.claimed?.has(side) ? undefined : g;
  const top = c?.top ?? (pos.firstRow ? t?.top : t?.insideH) ?? gridOn('top');
  const bottom = c?.bottom ?? (pos.lastRow ? t?.bottom : t?.insideH) ?? gridOn('bottom');
  pushBorder(css, 'top', top);
  pushBorder(css, 'bottom', bottom);
  const left = c?.left ?? (pos.firstCol ? t?.left : t?.insideV) ?? gridOn('left');
  const right = c?.right ?? (pos.lastCol ? t?.right : t?.insideV) ?? gridOn('right');
  pushBorder(css, 'left', left);
  pushBorder(css, 'right', right);
  const sticks = pos.stickyTop !== undefined || pos.stickyLeft !== undefined;
  const { shading } = cell.properties;
  // A sweep over the whole table is the one colour it comes to.
  const ground =
    shading &&
    (shading.sweep && !shading.sweep.overTable
      ? `background-image:${gradientCss(shading.sweep.gradient)}`
      : `background-color:#${shading.colorHex}`);
  const isGroundBehind = ground !== undefined && pos.byLeaned === true && !sticks;
  if (ground !== undefined && !isGroundBehind) css.push(ground);
  // Where the content sits in a box taller than itself: the top unless the
  // cell says — and a spreadsheet cell says the bottom by default (§18.8.1).
  if (cell.properties.verticalAlign === 'center') css.push('vertical-align:middle');
  else if (cell.properties.verticalAlign === 'bottom') css.push('vertical-align:bottom');
  // §18.8.1 — a cell that does not wrap shows ONE line, cut at its own box.
  // The paginated writers cut it themselves (the PDF and SVG emitters clip the
  // line to the cell); HTML renders the document model rather than a laid-out
  // page, so the browser does the cutting and only needs to be told to.
  // Where the text may run on over empty neighbours, a box of its own does the
  // cutting (runningText).
  if (cell.properties.noWrap) css.push('white-space:nowrap');
  if (cell.properties.noWrap && !pos.textBoxPt) css.push('overflow:hidden');
  // Conditional-format data bar (E-SHEET SC1c): a gradient stop paints the bar
  // over the background colour and under the cell text. startFraction offsets it
  // for axis (mixed-sign) bars (tail TC4).
  if (cell.properties.dataBar) css.push(...dataBarCss(cell.properties.dataBar));
  // Side by side, as the page layout reads them: a cell that states only its
  // left margin keeps the table's right one. Word's default cell padding (108
  // twips = 5.4pt left/right) keeps text off the rules even when the document
  // does not specify margins.
  const own = cell.properties.margins;
  const tableMar = table.properties.defaultCellMargins;
  // PowerPoint draws a table's rules over its cells, and a browser gives each cell
  // half a rule's width of room for one (CSS 2.1 §17.6.2).
  const beside = (margin: number, rule: Border | undefined): number =>
    ctx.slides ? Math.max(0, margin - ruleWidth(rule) / 2) : margin;
  const padTop = beside(own?.top ?? tableMar?.top ?? 0, top);
  const padRight = beside(own?.right ?? tableMar?.right ?? 5.4, right);
  const padBottom = beside(own?.bottom ?? tableMar?.bottom ?? 0, bottom);
  const padLeft = beside(own?.left ?? tableMar?.left ?? 5.4, left);
  css.push(`padding:${fmt(padTop)}pt ${fmt(padRight)}pt ${fmt(padBottom)}pt ${fmt(padLeft)}pt`);

  // Frozen-pane stickiness (E-SHEET SE3): pin a frozen-row / frozen-column cell
  // while the rest of the sheet scrolls. A corner cell (both) sits above a
  // row-only or column-only sticky cell; all need an opaque background so the
  // scrolled content does not show through.
  if (sticks) {
    css.push('position:sticky');
    if (pos.stickyTop !== undefined) css.push(`top:${fmt(pos.stickyTop)}pt`);
    if (pos.stickyLeft !== undefined) css.push(`left:${fmt(pos.stickyLeft)}pt`);
    const z =
      pos.stickyTop !== undefined && pos.stickyLeft !== undefined
        ? 3
        : pos.stickyTop !== undefined
          ? 2
          : 1;
    css.push(`z-index:${pos.inFrontOf === undefined ? z : z * 1000 + pos.inFrontOf}`);
    if (!cell.properties.shading) css.push('background-color:#fff');
  }
  // A cell carrying a note (E-SHEET W7): the window's corner flag, and the
  // note itself on hover, as Excel shows it. The flag is positioned in the
  // cell, which a sticky cell already is.
  const note = cell.properties.noteFlag;
  if (note) {
    attrs.push(`title="${escapeAttr(note.text)}"`);
  }
  if ((note || pos.lean || isGroundBehind) && !sticks) css.push('position:relative');

  out.push(`<${tag}${attrs.length > 0 ? ` ${attrs.join(' ')}` : ''} style="${css.join(';')}">`);
  if (note) out.push(cellNoteFlag(note, pos.flagInsetPt ?? 0));
  // Data-validation dropdown (E-SHEET SV1): a ▾ button floated to the right edge.
  if (cell.properties.dropdown) out.push(cellDropdownSvg(pos.text?.roomPt));
  // Conditional-format icon (E-SHEET SC1c): a glyph at the cell's left edge, on
  // the value's line. Floated — set in line ahead of the value's paragraph it
  // made a line of its own, and every row with an icon twice as tall.
  if (cell.properties.icon) out.push(cellIconSvg(cell.properties.icon));
  // Sparkline (E-SHEET SC2): a mini inline-SVG chart in the cell.
  if (cell.properties.sparkline) out.push(cellSparklineSvg(cell.properties.sparkline));
  const turn = cell.properties.turnedText?.turn;
  if (isGroundBehind) {
    out.push(`<div style="position:absolute;inset:0;z-index:-2;${ground}"></div>`);
  }
  if (pos.lean && typeof turn === 'number') out.push(leanHtml(pos.lean, turn, borderCss));
  if (cell.properties.showHashes === true) out.push(cellHashes(cell));
  else if (turn !== undefined && pos.boxPt) {
    const { width, height, isFixed } = pos.boxPt;
    const frame = {
      widthPt: width - padLeft - padRight,
      heightPt: height - padTop - padBottom,
      isFixed,
      padBottomPt: padBottom,
      sizePt: largestSize(cell),
    };
    const paragraphs = cell.content.map((child) => {
      const part: Array<string> = [];
      emitBlock(part, child, ctx);
      return part.join('');
    });
    out.push(turnedCellHtml(cell, frame, paragraphs));
  } else {
    // Half of a rule between two rows is in each of them (CSS 2.1 §17.6.2).
    const aroundPt = padTop + padBottom + (ruleWidth(top) + ruleWidth(bottom)) / 2;
    const { linePt, cutPt } = pos.text
      ? textFit(cell, pos.text.roomPt - aroundPt, pos.text.widthPt - padLeft - padRight)
      : {};
    if (cutPt !== undefined) out.push(`<div class="cut" style="max-height:${fmt(cutPt)}pt">`);
    if (pos.textBoxPt) out.push(runningText(cell, pos.textBoxPt, padLeft, padRight));
    const inCell = linePt === undefined ? ctx : { ...ctx, linePt };
    const hidden = hiddenMarkAt(cell);
    // An empty line makes no row of an exact height higher (§17.4.81).
    const isBare = pos.isExact === true && cell.content.every(isEmpty);
    const content = ctx.isWord ? withPageSpaces(cell.content, 'cell') : cell.content;
    content.forEach((child, i) => {
      const box = standsApart(child)
        ? 'width:0;min-width:100%'
        : (i === hidden || isBare) && 'height:0;overflow:hidden';
      if (box) out.push(`<div style="${box}">`);
      emitBlock(out, child, inCell);
      if (box) out.push('</div>');
    });
    if (pos.textBoxPt) out.push('</div></div>');
    if (cutPt !== undefined) out.push('</div>');
  }
  out.push(`</${tag}>`);
}

/**
 * The two boxes a cell's one line stands in where it may run on over its empty
 * neighbours. The outer one is the room, and cuts what goes past it. The inner
 * one reaches further than any line, on the sides the line runs out on: a
 * browser starts a line too wide for its box at the box's left edge, whatever
 * its alignment, and in this one a centred or right-aligned line always fits.
 * A text that wraps, centred across several cells, has the first box alone to
 * wrap in.
 */
function runningText(cell: TableCell, box: TextBoxPt, padLeft: number, padRight: number): string {
  if (!cell.properties.noWrap) return `<div style="margin-right:${fmt(-box.across)}pt"><div>`;
  const first = cell.content.find((el) => el.kind === 'paragraph');
  const alignment = first?.kind === 'paragraph' ? first.paragraph.properties.alignment : undefined;
  const [left, right] = [box.before + padLeft, box.after + padRight];
  const [outLeft, outRight] = [
    alignment === 'center' || alignment === 'right' ? LINE_REACH_PT : 0,
    alignment === 'right' ? 0 : LINE_REACH_PT,
  ];
  return (
    `<div style="overflow:hidden;margin:0 ${fmt(-right - box.across)}pt 0 ${fmt(-left)}pt">` +
    `<div style="margin:0 ${fmt(right - outRight)}pt 0 ${fmt(left - outLeft)}pt">`
  );
}

/** How far out of its cell a line is given room for on either side, in points. */
const LINE_REACH_PT = 10_000;

/**
 * A cell that shows `#` whatever it holds (CellProperties.showHashes): a row of
 * them across it, centred, in the font of its value (CELL_PIECES_CSS).
 */
function cellHashes(cell: TableCell): string {
  const first = cell.content.find((el) => el.kind === 'paragraph');
  const para = first?.kind === 'paragraph' ? first.paragraph : undefined;
  const run = para?.runs[0];
  const css =
    para && run
      ? runCss(resolveRunProperties(run.properties, para.properties, EMPTY_STYLE_SHEET), {})
      : '';
  return (
    `<p><span class="nf-hashes"${css ? ` style="${escapeAttr(css)}"` : ''}` +
    ` data-fill="${'#'.repeat(FILL_REPEAT)}"></span></p>`
  );
}

// The corner flag of a cell carrying a note: a small triangle, red for a note
// and purple for a threaded comment, in the top corner the cell ends at.
function cellNoteFlag(note: CellNoteFlag, insetPt: number): string {
  const side = note.atLeft ? 'left' : 'right';
  return (
    `<span aria-hidden="true" style="position:absolute;top:0;${side}:${fmt(insetPt)}pt;width:0;height:0;` +
    `border-top:4.5pt solid #${note.kind === 'thread' ? '7030A0' : 'FF0000'};` +
    `border-${note.atLeft ? 'right' : 'left'}:4.5pt solid transparent"></span>`
  );
}

// A mini inline-SVG sparkline, reusing the same geometry the PDF layout draws.
// The geometry is y-up; an SVG flip group puts it into SVG's y-down frame.
function cellSparklineSvg(sp: CellSparkline): string {
  const W = 56;
  const H = 16;
  if (sp.values.length === 0) return '';
  const prims = buildSparkline(sp.kind, sp.values, W, H, sp.colorHex);
  const fmt = (n: number): string => (Math.round(n * 100) / 100).toString();
  const parts: Array<string> = [];
  for (const prim of prims) {
    const d = prim.paths.map((p) => svgPathData(p.segments, fmt)).join(' ');
    parts.push(
      prim.stroke
        ? `<path d="${d}" fill="none" stroke="#${prim.stroke.colorHex}" stroke-width="${prim.stroke.widthPt}"/>`
        : `<path d="${d}" fill="#${prim.fillColorHex ?? '376092'}"/>`,
    );
  }
  return (
    `<svg width="${W}" height="${H}" viewBox="0 0 ${W} ${H}" style="vertical-align:middle">` +
    `<g transform="translate(0,${H}) scale(1,-1)">${parts.join('')}</g></svg>`
  );
}

// A data-validation dropdown affordance (E-SHEET SV1): a small light-grey button
// with a dark ▾, floated to the cell's right edge — mirroring the PDF layout.
function cellDropdownSvg(roomPt = Infinity): string {
  // No higher than the row, less a rule's width: 13px, 9.75pt, where there is room.
  const px = fmt(Math.max(1, Math.min(13, (roomPt * 4) / 3 - 1)));
  return (
    `<svg width="${px}" height="${px}" viewBox="0 0 13 13" style="float:right;margin-left:3px">` +
    '<rect x="0.5" y="0.5" width="12" height="12" fill="#F0F0F0" stroke="#B0B0B0"/>' +
    '<polygon points="3.4,5 9.6,5 6.5,8.6" fill="#595959"/></svg>'
  );
}

/**
 * A data bar as the grounds of its cell, the foremost first: the line at its axis,
 * the line round it, the bar. Each lies 1.5pt inside the cell, where Excel keeps a
 * bar, and is clear outside the stretch it colours.
 */
function dataBarCss(bar: CellDataBar): ReadonlyArray<string> {
  const share = (n: number): string => (Math.max(0, Math.min(1, n)) * 100).toFixed(2);
  const start = `${share(bar.startFraction ?? 0)}%`;
  const end = `${share((bar.startFraction ?? 0) + bar.fraction)}%`;
  const across = (from: string, to: string, ...colors: ReadonlyArray<string>): string =>
    `linear-gradient(to right,transparent ${from},#${colors[0]} ${from},` +
    `#${colors.at(-1)} ${to},transparent ${to})`;
  const layers: Array<{ readonly image: string; readonly height?: string; readonly at?: string }> =
    [];
  if (bar.axis) {
    const at = `${share(bar.axis.at)}%`;
    layers.push({ image: across(at, `calc(${at} + 0.75pt)`, bar.axis.colorHex), height: '100%' });
  }
  if (bar.fraction > 0) {
    const line = bar.borderColorHex;
    if (line !== undefined) {
      const edge = across(start, end, line);
      layers.push(
        { image: edge, height: '0.75pt' },
        { image: edge, height: '0.75pt', at: 'calc(100% - 1.5pt)' },
        { image: across(start, `calc(${start} + 0.75pt)`, line) },
        { image: across(`calc(${end} - 0.75pt)`, end, line) },
      );
    }
    // Faded from the axis the bar grows out of, unless it is solid.
    const c = bar.colorHex;
    layers.push({
      image: across(
        start,
        end,
        ...(bar.solid ? [c] : bar.negative ? ['FFFFFF', c] : [c, 'FFFFFF']),
      ),
    });
  }
  if (layers.length === 0) return [];
  const isWhole = (height: string | undefined): boolean => height === '100%';
  return [
    `background-image:${layers.map((l) => l.image).join(',')}`,
    'background-repeat:no-repeat',
    `background-size:${layers.map((l) => `calc(100% - 3pt) ${l.height ?? 'calc(100% - 3pt)'}`).join(',')}`,
    `background-position:${layers.map((l) => `1.5pt ${l.at ?? (isWhole(l.height) ? '0' : '1.5pt')}`).join(',')}`,
  ];
}

/** A conditional format's icon, as the page draws it, at the left of its cell. */
function cellIconSvg(icon: CellIcon): string {
  const size = cellIconSide(icon);
  const parts = cellIconPrims(icon, size).map((prim) => {
    const d = prim.paths.map((p) => svgPathData(p.segments, fmt)).join(' ');
    return prim.stroke
      ? `<path d="${d}" fill="none" stroke="#${prim.stroke.colorHex}" stroke-width="${fmt(prim.stroke.widthPt)}"/>`
      : `<path d="${d}" fill="#${prim.fillColorHex}"/>`;
  });
  return (
    `<svg width="${fmt(size)}pt" height="${fmt(size)}pt" viewBox="0 0 ${fmt(size)} ${fmt(size)}" ` +
    `style="float:left;margin-right:1.5pt">` +
    `<g transform="matrix(1 0 0 -1 0 ${fmt(size)})">${parts.join('')}</g></svg>`
  );
}

/** The largest letters of a worksheet cell's text, in points. */
function largestSize(cell: TableCell): number {
  const sizes = cell.content.flatMap((el) =>
    el.kind === 'paragraph' ? el.paragraph.runs.map((r) => r.properties.fontSizePt ?? 0) : [],
  );
  return Math.max(0, ...sizes) || 11;
}

/** The smallest letters of a table's own text, in points. */
function leastSize(table: Table): number | undefined {
  let least = Infinity;
  for (const row of table.rows) {
    for (const { content } of row.cells) {
      for (const el of content) {
        if (el.kind !== 'paragraph') continue;
        for (const r of el.paragraph.runs) least = Math.min(least, r.properties.fontSizePt ?? 11);
      }
    }
  }
  return least < Infinity ? least : undefined;
}

/**
 * How high the text of a worksheet's cell may stand: a row of a height of its own
 * keeps it, no row grows for a merged cell (CellProperties.leavesRowHeight), and
 * any other grows with its text as far as a row may (TableProperties.tallestRow).
 */
function cellRoomPt(table: Table, ri: number, rowSpan: number, cell: TableCell): number {
  const rows = table.rows.slice(ri, ri + rowSpan).map((r) => r.properties);
  const statedPt = sumOf(rows.map((r) => r.height ?? 15));
  const isHeld =
    rowSpan > 1 || cell.properties.leavesRowHeight === true || rows[0]?.heightRule === 'exact';
  return isHeld ? statedPt : Math.max(statedPt, table.properties.tallestRow ?? Infinity);
}

/**
 * How a worksheet cell's text is held in the room its row has for it. A text that
 * wraps, or may, is cut at whole lines, as on a page, or at what there is room for
 * of the first (`cutPt`). A single line taller than its row is told the row's
 * height instead (`linePt`), and is cut on either side. How many lines a text
 * comes to only a browser knows; at most it is as if each letter were as wide as
 * high, and a cut below the last line does nothing.
 */
function textFit(
  cell: TableCell,
  roomPt: number,
  widthPt: number,
): { readonly linePt?: number; readonly cutPt?: number } {
  const size = largestSize(cell);
  const lines = mostLines(cell, size, widthPt);
  if (lines * size <= roomPt) return {};
  const least = Math.max(0, roomPt);
  if (lines === 1) return { linePt: least };
  return { cutPt: Math.floor(least / size) * size || least };
}

/**
 * How many lines a cell's text may come to at most: no letter is wider than high,
 * and two lines on end hold more than one's width, or they were one.
 */
function mostLines(cell: TableCell, size: number, widthPt: number): number {
  const wrapped = (letters: number): number =>
    widthPt > 0 ? 2 * Math.ceil((letters * size) / widthPt) - 1 : letters;
  let lines = 0;
  for (const el of cell.content) {
    if (el.kind !== 'paragraph') continue;
    const text = el.paragraph.runs.map((r) => r.text).join('');
    for (const line of text.split('\n')) {
      lines += cell.properties.noWrap ? 1 : Math.max(1, wrapped(line.length));
    }
  }
  return lines;
}

/** The room a cell's rule takes, in points (pushBorder). */
function ruleWidth(border: Border | undefined): number {
  return !border || border.style === 'none' ? 0 : (border.width ?? 0.5);
}

function sumOf(lengths: ReadonlyArray<number>): number {
  return lengths.reduce((sum, n) => sum + n, 0);
}

/** A border's CSS, as {@link pushBorder} writes it. */
function borderCss(side: string, border: Border): Array<string> {
  const css: Array<string> = [];
  pushBorder(css, side, border);
  return css;
}

function pushBorder(css: Array<string>, side: string, border: Border | undefined): void {
  if (!border || border.style === 'none') return;
  const width = border.width ?? 0.5;
  // A double wave's two zigzags (Border.strokes) are as near a `double` as
  // CSS comes.
  const style =
    border.style === 'double' || border.strokes === 'doubleWave'
      ? 'double'
      : border.style === 'dotted'
        ? 'dotted'
        : border.style === 'dashed' || border.style === 'dashSmallGap'
          ? 'dashed'
          : 'solid'; // single + thick
  css.push(`border-${side}:${fmt(width)}pt ${style} #${border.colorHex ?? '000000'}`);
}

// ---------------------------------------------------------------------------
// Images
// ---------------------------------------------------------------------------

/** A colour as CSS writes one, see-through where it is. */
function cssColor(hex: string, alpha = 1): string {
  const seen = Math.round(Math.max(0, Math.min(1, alpha)) * 255);
  return `#${hex}${seen < 255 ? seen.toString(16).padStart(2, '0') : ''}`;
}

const UNTURNED: PictureTurn = { angle: 0, across: 1, down: 1 };

/** How a picture is turned, clockwise in radians, and which of its sides are mirrored. */
interface PictureTurn {
  readonly angle: number;
  readonly across: 1 | -1;
  readonly down: 1 | -1;
}

/** §20.1.7.6 — how a picture is turned and mirrored, or `undefined` for one that is neither. */
function pictureTurn(image: ShapeTransform): PictureTurn | undefined {
  const { flipH = false, flipV = false } = image;
  const angle = (turnDegrees(image) * Math.PI) / 180;
  if (angle === 0 && !flipH && !flipV) return undefined;
  return { angle, across: flipH ? -1 : 1, down: flipV ? -1 : 1 };
}

/**
 * Sets a picture turned about its middle, first mirrored, in a box as large as it reaches —
 * or as large as it is, `inPlace`, where the page has a place for it and no line makes room.
 *
 * @param setAs Writes the picture, with this look of its outermost element.
 */
function turnedHtml(
  { angle, across, down }: PictureTurn,
  { width, height }: Pick<ImageBlock, 'width' | 'height'>,
  inPlace: boolean,
  setAs: (turn: ReadonlyArray<string>) => string,
): string {
  const mirrored = across === 1 && down === 1 ? '' : `scale(${across},${down})`;
  if (angle === 0) return setAs([`transform:${mirrored}`]);
  const degrees = (angle * 180) / Math.PI;
  const { width: w, height: h } = inPlace ? { width, height } : reachOf(degrees, { width, height });
  const moves = `translate(-50%,-50%) rotate(${fmt(degrees)}deg) ${mirrored}`;
  const inside = setAs(['position:absolute;left:50%;top:50%', `transform:${moves.trim()}`]);
  return `<span style="display:inline-block;position:relative;width:${fmt(w)}pt;height:${fmt(h)}pt">${inside}</span>`;
}

/**
 * What stands behind a picture as the look of the picture's own box.
 *
 * @param back The shape behind it.
 * @param turn How the box is turned, and with it all that this says.
 */
function backCss(back: ShapeBlock, turn: PictureTurn | undefined): Array<string> {
  const { fill, line, shadow, behindPicture } = back;
  const css: Array<string> = [];
  const ground =
    fill.kind === 'gradient' && fill.gradient ? gradientToSolid(fill.gradient) : fill.colorHex;
  if (ground && fill.kind !== 'none') css.push(`background:${cssColor(ground, fill.alpha)}`);
  const pen = buildStroke(line);
  if (pen) {
    // A border of two lines is in thirds, as §20.1.10.15 `dbl` is; it knows no other of several.
    const whole = pen.compound === 'dbl' ? 'double' : 'solid';
    const style = pen.dash?.length ? 'dashed' : whole;
    css.push(`border:${fmt(pen.widthPt)}pt ${style} ${cssColor(pen.colorHex, pen.alpha)}`);
  }
  // §20.1.8.55 — where the frame reaches past its picture.
  const { imageFillRect: part, outsetPt = 0 } = behindPicture ?? {};
  if (part) {
    const [w, h] = [back.width - 2 * outsetPt, back.height - 2 * outsetPt];
    const sides = [part.top * h, part.right * w, part.bottom * h, part.left * w];
    css.push(`padding:${sides.map((side) => `${fmt(side)}pt`).join(' ')}`);
  }
  if (shadow) {
    const { dxPt, dyPt, blurPt } = shadow;
    // §20.1.8.45 `@rotWithShape="0"` — it falls as stated, however the box is turned.
    const { angle, across, down } = turn && !shadow.turnsWithShape ? turn : UNTURNED;
    const [cos, sin] = [Math.cos(angle), Math.sin(angle)];
    const falls = [across * (cos * dxPt + sin * dyPt), down * (cos * dyPt - sin * dxPt)];
    const cast = `${[...falls, blurPt].map((v) => `${fmt(v)}pt`).join(' ')} ${cssColor(shadow.colorHex, shadow.alpha)}`;
    // One with no ground casts the shadow of what is seen of it.
    css.push(ground ? `box-shadow:${cast}` : `filter:drop-shadow(${cast})`);
  }
  return css;
}

const NO_CROP: ImageCrop = { left: 0, top: 0, right: 0, bottom: 0 };

/**
 * A picture in its frame. One that is cropped (§20.1.8.55) is set as large as the
 * part its crop leaves asks for, behind a window of the frame's size.
 *
 * @param look  What stands behind the picture, as {@link backCss} has it.
 * @param drawn How the picture itself is drawn, and what stands behind it is not.
 * @param turn  How all of it is turned.
 */
function imgHtml(
  src: string,
  image: Pick<ImageBlock, 'width' | 'height' | 'altText' | 'crop'>,
  look: ReadonlyArray<string>,
  drawn: ReadonlyArray<string>,
  turn: ReadonlyArray<string>,
): string {
  const { width, height } = image;
  // A crop that leaves nothing is none.
  const { left, top, right, bottom } = image.crop ?? NO_CROP;
  const crop = image.crop && left + right < 1 && top + bottom < 1 ? image.crop : NO_CROP;
  const alt = escapeAttr(image.altText ?? '');
  const size = (w: number, h: number): string => `width:${fmt(w)}pt;height:${fmt(h)}pt`;
  const [across, down] = [1 - crop.left - crop.right, 1 - crop.top - crop.bottom];
  if (crop === NO_CROP && (look.length === 0 || drawn.length === 0)) {
    const css = [size(width, height), ...look, ...drawn, ...turn];
    return `<img src="${src}" style="${css.join(';')}" alt="${alt}"/>`;
  }
  const [w, h] = [width / across, height / down];
  const margins = `margin:${fmt(-crop.top * h)}pt 0 0 ${fmt(-crop.left * w)}pt`;
  const display = look.length > 0 ? 'block' : 'inline-block';
  const window = [`display:${display};overflow:hidden`, size(width, height)];
  if (look.length === 0) window.push(...turn);
  const part =
    `<span style="${window.join(';')}">` +
    `<img src="${src}" style="${['display:block;max-width:none', size(w, h), margins, ...drawn].join(';')}" alt="${alt}"/></span>`;
  return look.length > 0
    ? `<span style="${['display:inline-block', ...look, ...turn].join(';')}">${part}</span>`
    : part;
}

function emitImageBlock(out: Array<string>, image: ImageBlock, ctx: EmitCtx): void {
  const back = ctx.back.of;
  ctx.back.of = undefined;
  const inPlace = ctx.isPlaced === true && surfaceBox({ kind: 'image', image }) !== undefined;
  const picture = pictureHtml(image, ctx, back, inPlace);
  if (picture === '') return;
  const pp = image.paragraphProperties;
  const align = pp.alignment === 'center' || pp.alignment === 'right' ? pp.alignment : undefined;
  const css: Array<string> = [];
  if (align) css.push(`text-align:${align}`);
  if (pp.spacingBefore !== undefined && pp.spacingBefore > 0) {
    css.push(`margin-top:${fmt(pp.spacingBefore)}pt`);
  }
  if (pp.spacingAfter !== undefined && pp.spacingAfter > 0) {
    css.push(`margin-bottom:${fmt(pp.spacingAfter)}pt`);
  }
  out.push(
    `<figure${css.length > 0 ? ` style="${css.join(';')}"` : ''}>${inLink(picture, image.link, ctx)}</figure>`,
  );
}

/** What of a picture is shown, alone in its paragraph or in a line. */
type FramedPicture = Pick<
  ImageBlock,
  'width' | 'height' | 'altText' | 'crop' | 'resource' | 'alpha'
> &
  PictureColors &
  ShapeTransform;

/**
 * A picture of the document in its frame, or nothing where the page cannot show it.
 *
 * @param back    What stands behind it, if anything.
 * @param inPlace Whether the page has a place for it, and no line makes room.
 */
function pictureHtml(
  image: FramedPicture,
  ctx: EmitCtx,
  back?: ShapeBlock,
  inPlace = false,
): string {
  const turn = pictureTurn(image);
  const look = back ? backCss(back, turn) : [];
  const { compound = 'dbl' } = buildStroke(back?.line) ?? {};
  if (compound !== 'dbl') {
    const detail = 'a line of several round a picture is drawn as one';
    losePicture(ctx, { severity: 'degraded', detail });
  }
  const setAs = (how: ReadonlyArray<string>): string => framedHtml(image, ctx, look, how);
  return turn ? turnedHtml(turn, image, inPlace, setAs) : setAs([]);
}

function framedHtml(
  image: FramedPicture,
  ctx: EmitCtx,
  look: ReadonlyArray<string>,
  turn: ReadonlyArray<string>,
): string {
  const lines = metafileHtml(image, ctx, [...look, ...turn]);
  if (lines !== undefined) return lines;
  const src = pictureSrc(image.resource, ctx);
  if (!src) return '';
  const id = `picture${String(ctx.ids.n)}`;
  const filter = pictureFilter(id, image);
  if (filter) ctx.ids.n++;
  const drawn: Array<string> = [];
  if (filter) drawn.push(`filter:url(#${id})`);
  if (image.alpha !== undefined && image.alpha < 1) drawn.push(`opacity:${fmt(image.alpha)}`);
  // A filter is of no size and out of the way of what stands beside the picture.
  const kept = filter && `<svg style="position:absolute;width:0;height:0">${filter}</svg>`;
  return kept + imgHtml(src, image, look, drawn, turn);
}

/** A metafile the page holds: the id it is named by, and the size it was drawn at. */
interface DrawnMetafile {
  readonly id: string;
  readonly width: number;
  readonly height: number;
}

/**
 * An EMF or WMF picture as an `<svg>` of the frame's size. The whole picture is drawn
 * and the frame a view of it, so that one cropped or sized in several ways is written
 * once. `undefined` where the picture is no metafile, or one that draws nothing.
 */
function metafileHtml(
  image: FramedPicture,
  ctx: EmitCtx,
  look: ReadonlyArray<string>,
): string | undefined {
  const { width, height, resource, colorChange, wash, duotone, alpha = 1 } = image;
  const bytes = resource === undefined ? undefined : ctx.resources.get(resource);
  const pic = bytes && metafileOf(bytes);
  if (!pic || !(pic.width > 0 && pic.height > 0)) return undefined;
  // An empty one is shown as it is; one that is all records not read is a picture left out.
  if (isUnplayed(pic)) return undefined;
  if (!(width > 0 && height > 0)) return undefined;
  const { left, top, right, bottom } = image.crop ?? { left: 0, top: 0, right: 0, bottom: 0 };
  const [across, down] = [1 - left - right, 1 - top - bottom];
  if (!(across > 0 && down > 0)) return undefined;
  const whole = { width: width / across, height: height / down };
  const colors = {
    ...(colorChange ? { colorChange } : {}),
    ...(wash ? { wash } : {}),
    ...(duotone ? { duotone } : {}),
  };
  // Drawn at another size it is the same picture where its sides are as one to the other.
  const shape = (whole.width / whole.height).toPrecision(3);
  const key = JSON.stringify([resource, shape, colors]);
  const known = ctx.metafiles.get(key);
  const drawn = known ?? { id: `picture${String(ctx.ids.n++)}`, ...whole };
  ctx.metafiles.set(key, drawn);
  const inside = known
    ? `<use href="#${known.id}"/>`
    : `<g id="${drawn.id}">${metafileSvg(pic, whole.width, whole.height, colors, SVG_KIT)}</g>`;
  const view = [left, top, across, down].map((part, i) =>
    fmt(part * (i % 2 === 0 ? drawn.width : drawn.height)),
  );
  const label = image.altText ? ` aria-label="${escapeAttr(image.altText)}"` : '';
  const style = [`width:${fmt(width)}pt;height:${fmt(height)}pt`, ...look].join(';');
  return (
    `<svg viewBox="${view.join(' ')}" preserveAspectRatio="none" style="${style}" ` +
    `overflow="${image.crop ? 'hidden' : 'visible'}" role="img"${label}>` +
    `${alpha < 1 ? `<g opacity="${fmt(alpha)}">${inside}</g>` : inside}</svg>`
  );
}

const SVG_KIT: SvgKit = {
  fmt,
  escape: escapeText,
  family: (name) => (name ? escapeAttr(fontStack(name)) : 'sans-serif'),
  strokeAttrs,
  base64: toBase64,
};

const MIME_BY_FORMAT = {
  jpeg: 'image/jpeg',
  png: 'image/png',
  jpeg2000: 'image/jp2',
  gif: 'image/gif',
  tiff: 'image/tiff',
  bmp: 'image/bmp',
} as const;

function dataUri(resource: ResourceId | undefined, store: ResourceStore): string | undefined {
  const { shown } = webPicture(resource, store);
  return shown && `data:${MIME_BY_FORMAT[shown.format]};base64,${toBase64(shown.bytes)}`;
}

/** {@link dataUri} for a picture of the document, telling what of it is not seen. */
function pictureSrc(resource: ResourceId | undefined, ctx: EmitCtx): string | undefined {
  const { loss } = webPicture(resource, ctx.resources);
  if (loss) losePicture(ctx, loss);
  return dataUri(resource, ctx.resources);
}

/** Tells of a picture that is not seen, once for each kind of loss. */
function losePicture(ctx: EmitCtx, { severity, detail }: PictureLoss): void {
  if (ctx.losses.some((loss) => loss.detail === detail)) return;
  ctx.losses.push({ severity, feature: FEATURES.images, detail });
}

// ---------------------------------------------------------------------------
// Plumbing
// ---------------------------------------------------------------------------

/** How wide a deck's slides are: what stands on them has no margins to keep to. */
function slideWidthPt(flow: FlowDoc): number {
  const { pageSize } = flow.sections[0]?.properties ?? flow.section ?? {};
  return pageSize?.width ?? contentWidthPt(flow);
}

// First section's content width — the column the document was authored for.
// Falls back to the layout engine's A4 + 1" margins.
function contentWidthPt(flow: FlowDoc): number {
  const props = flow.sections[0]?.properties ?? flow.section;
  const pageWidth = props?.pageSize?.width ?? 595;
  const left = props?.margins?.left ?? 72;
  const right = props?.margins?.right ?? 72;
  return Math.max(72, pageWidth - left - right);
}

function escapeText(s: string): string {
  return s.replaceAll('&', '&amp;').replaceAll('<', '&lt;').replaceAll('>', '&gt;');
}

function escapeAttr(s: string): string {
  return escapeText(s).replaceAll('"', '&quot;');
}
