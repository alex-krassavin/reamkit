// ECMA-376 Part 1 §17 — WordprocessingML document parser.
//
// Produces BodyElement[] preserving the original interleaving of paragraphs
// and tables in the body. Uses fast-xml-parser in preserveOrder mode for
// traversal; for per-element property extraction we adapt PO subtrees to the
// flat shape the rPr/pPr parsers consume (po-to-flat).

import { XMLParser } from 'fast-xml-parser';

import type {
  BodyElement,
  Comment,
  HeaderFooterReference,
  HeaderFooterType,
  InlineImage,
  NoteSeparatorKind,
  NumberingFormat,
  PageMargins,
  PageSize,
  Paragraph,
  ParagraphProperties,
  Run,
  RunProperties,
  Section,
  SectionColumns,
  SectionProperties,
  ShapeFill,
  TabStop,
} from '@/core/document-model';

import type { ColorResolver } from '@/core/drawingml/colors';
import type { BulletPictures } from '@/core/drawingml/picture-bullet';
import type { TellUndrawn } from '@/core/drawingml/shape-losses';
import type { Loss, Pt, ResourceId } from '@/core/ir';
import type { PoNode } from '@/core/po-helpers';
import type { ThemeFonts } from '@/core/drawingml/theme-parser';
import type {
  DrawingContent,
  ParseBody,
  ParseDrawingText,
  ThemeStyles,
  VmlShapeTypes,
} from '@/word/drawing-parser';
import type { PageFieldCode } from '@/core/numbering/page-fields';
import type { ThemeLine } from '@/core/drawingml/theme-line';
import { pictureLook } from '@/core/drawingml/picture-colors';
import { resolveInternalEntities } from '@/core/opc/xml-entities';
import { emuToPt, pt, twipsToPt } from '@/core/ir';
import { mathParaSide, parseMathRuns } from '@/word/omml-parser';
import { pageFieldCode } from '@/core/numbering/page-fields';
import { isSymbolFace, symbolFontChar, symbolOwnGlyph } from '@/core/metafile/symbol-fonts';
import { defaultColorResolver } from '@/core/drawingml/colors';
import { saysHidden } from '@/core/drawingml/hidden-object';
import { tellOfDrawing } from '@/core/drawingml/undrawn';
import {
  apartFromDocument,
  expandMcChildren,
  isPlacedVml,
  parseDrawing,
  parseVmlPicture,
  resolveMcTree,
  vmlFill,
  vmlShapeTypes,
} from '@/word/drawing-parser';
import {
  diagramTransform,
  noDiagramOverrideLoss,
  parseDiagramNodes,
  parseTxBody,
} from '@/pptx/slide-parser';
import { withSharedSizes } from '@/core/drawingml/diagram/shared-size';
import { joinedAtDeletedMarks } from '@/word/deleted-marks';
import { parseParagraphProperties } from '@/word/paragraph-properties';
import {
  poAttr,
  poAttrLocal,
  poChildren,
  poFindByPath,
  poFindDescendant,
  poIntAttr,
  poIs,
  poIsLocal,
  poText,
} from '@/core/po-helpers';
import { poElementToFlat } from '@/word/po-to-flat';
import { parseRunProperties } from '@/word/run-properties';
import { parseBorders, parseTable } from '@/word/table-parser';
import { FORMATS } from '@/word/numbering-parser';
import { sectionDirection } from '@/word/vertical-words';
import { noteNumberFormat, noteNumbering } from '@/word/settings-parser';

const decoder = new TextDecoder('utf-8');

// §21.1.2 — the DrawingML text reader a drawing needs for an `a:txBody`. It
// lives with the PresentationML shapes, which is the other place a shape may
// carry one; the drawing parser takes it as a parameter rather than import it,
// so the two stay independent of one another.
const drawingTextParser =
  ({ bulletPicture }: ParseContext): ParseDrawingText =>
  (txBody, resolveColor) =>
    parseTxBody(
      txBody,
      undefined,
      undefined,
      resolveColor,
      bulletPicture ? { bulletPicture } : undefined,
    );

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
  // The parser's own guard against runaway nesting defaults to 100 tags, which
  // real documents reach: deep-table-cell.docx nests tables past it and the
  // whole file went unread over a limit meant for pathological input. Deep
  // enough for any document a word processor can produce, and still bounded.
  maxNestedTags: 1000,
});

/** `ctx` for the content of one part, whose pictures may name a type another of them declares. */
function inPart(ctx: ParseContext, content: ReadonlyArray<PoNode>): ParseContext {
  let types: ReturnType<typeof vmlShapeTypes> | undefined;
  return { ...ctx, vmlTypes: { get: (id) => (types ??= vmlShapeTypes(content)).get(id) } };
}

/** A part that holds text, parsed, with the blanks of its `w:t`s settled. */
function parseTextPart(xml: Uint8Array): Array<PoNode> {
  const tree = parser.parse(resolveInternalEntities(decoder.decode(xml))) as Array<PoNode>;
  settleBlanks(tree, false);
  return tree;
}

/**
 * §17.3.3.31 `w:t` with XML 1.0 §2.10 `xml:space`: what Word makes of the blanks,
 * tabs and line ends in a text. Unless the text or an element around it says
 * `preserve`, those at its two ends are dropped and each inside it is a blank;
 * with it a tab is a tab, and a line end still a blank. A space that is none of
 * XML's own (U+00A0, U+2003) stays. LibreOffice reads all 57 cases of our probe
 * wst15 as Word for Mac does. That an element around the text may say it is XML's
 * own rule, not asked of Word: tdf124670.docx says it on the root, and its words
 * have no blanks between them otherwise.
 */
function settleBlanks(nodes: ReadonlyArray<PoNode>, preserved: boolean): void {
  for (const node of nodes) {
    const own = poAttr(node, 'xml:space');
    const keeps = own === undefined ? preserved : own === 'preserve';
    if (!poIs(node, 'w:t')) {
      settleBlanks(poChildren(node), keeps);
      continue;
    }
    const read = poText(node);
    const text = keeps ? read : trimBlanks(read).replaceAll('\t', ' ');
    const settled = text.replaceAll('\r\n', ' ').replaceAll(/[\r\n]/gu, ' ');
    if (settled !== read) node['w:t'] = [{ '#text': settled }];
  }
}

/** `text` without the XML white space at its ends. */
function trimBlanks(text: string): string {
  const blank = (i: number): boolean => ' \t\r\n'.includes(text.charAt(i));
  let from = 0;
  let to = text.length;
  while (from < to && blank(from)) from++;
  while (to > from && blank(to - 1)) to--;
  return text.slice(from, to);
}

const RUN_CONTAINER_TAGS = new Set([
  'w:hyperlink',
  'w:sdt',
  'w:sdtContent',
  'w:smartTag',
  'w:fldSimple',
  // Tracked changes — "accept all / final document" semantics: descend into
  // inserted (§17.13.5.18) and moved-in (§17.13.5.31) runs so their text
  // renders. w:del / w:moveFrom are deliberately NOT here, so deleted /
  // moved-out runs are dropped (their text lives in w:delText, not w:t).
  'w:ins',
  'w:moveTo',
]);

/**
 * Resolves a drawing relationship id to a content-addressed `ResourceId` —
 * supplied by the converter (which owns the OPC package and the `ResourceStore`).
 */
export type ImageResolver = (relId: string) => ResourceId | undefined;
/** Resolves a `w:hyperlink` `r:id` to its external target URL. */
export type HyperlinkResolver = (relId: string) => string | undefined;

/**
 * A SmartArt diagram's pre-rendered drawing override: its `dsp:spTree`, plus a
 * resolver for the picture fills its nodes name — those relationships belong to
 * the drawing part, not to the part that references the diagram.
 */
export interface ResolvedDiagram {
  readonly spTree: PoNode;
  readonly resolveImage?: ImageResolver;
  /** The pictures of its text's bullets, by the same relationships. */
  readonly bulletPicture?: BulletPictures;
}

/**
 * Document-wide resolvers every nested parser needs — one context object instead
 * of threading a parameter pair through ten signatures (oop-design §8).
 */
export interface ParseContext {
  /** Resolver for theme/scheme/auto colours. */
  readonly resolveColor: ColorResolver;
  /** Resolver for a drawing relationship id to a stored image. */
  readonly resolveImage?: ImageResolver;
  /** The pictures of bullets in DrawingML text (`a:buBlip`), by the part's relationships. */
  readonly bulletPicture?: BulletPictures;
  /**
   * §17.16.22 `w:hyperlink` `r:id` → external target URL from the owning part's
   * rels (`TargetMode="External"` only). Absent ⇒ links unwrap to plain text.
   */
  readonly resolveHyperlink?: HyperlinkResolver;
  /**
   * SmartArt: a data relationship id (`dgm:relIds` `@r:dm`) → the diagram's
   * pre-rendered drawing override, or `undefined` when the file ships none
   * (E-SMARTART SA2).
   */
  readonly resolveDiagram?: (
    relId: string,
    frame: { readonly cx: number; readonly cy: number },
  ) => ResolvedDiagram | undefined;
  /**
   * §21.2 a `c:chart` `@r:id` → the chart part's path, the key the reader files
   * parsed charts under. Relationship ids are scoped to their owning part, so a
   * footer's `rId1` and the body's `rId1` are different charts. Absent ⇒ the
   * raw rel id is kept.
   */
  readonly resolveChartPart?: (relId: string) => string | undefined;
  /**
   * §20.1.4.1.21 — the theme's `a:lnStyleLst`, which a gallery-styled shape's
   * `a:lnRef idx` indexes for its outline.
   */
  readonly themeLines?: ReadonlyArray<ThemeLine>;
  /**
   * §20.1.4.1.14/§20.1.4.1.15 — the theme's format scheme: the fill, background
   * fill and effect styles a `<wps:style>` reference indexes for the fill and
   * the shadow a gallery-drawn shape wears.
   */
  readonly themeStyles?: ThemeStyles;
  /**
   * §20.1.4.1.16 — the theme's font scheme, for the typefaces a run names by
   * slot (`w:asciiTheme="minorHAnsi"`) rather than by name.
   */
  readonly themeFonts?: ThemeFonts;
  /**
   * Sink for graceful-degradation notices (E-SMARTART SA3): a SmartArt with no
   * drawing override records a dropped-feature {@link Loss} rather than vanishing.
   */
  readonly onLoss?: (loss: Loss) => void;
  /** Told what the pictures ask for that is not drawn. */
  readonly undrawn?: TellUndrawn;
  /**
   * §17.13.4 comment ranges currently open as the body is read — a mutable set
   * the run collector stamps onto each run (`commentRangeRefs`). A comment range
   * can span paragraphs, so the state is document-level, not per-paragraph. The
   * reference is readonly; its contents mutate during the walk (CM2c).
   */
  readonly openCommentRanges?: Set<string>;
  /**
   * §17.3.2.41 — whether a run is hidden text, its own `w:vanish` and its and
   * its paragraph's styles' taken together: asked of a run that holds a
   * drawing, which leaves the run as a block of its own. Absent ⇒ its own alone.
   */
  readonly isHiddenRun?: (run: RunProperties, paragraph: ParagraphProperties) => boolean;
  /**
   * §17.9 — whether a paragraph is an item of a list, by its own `w:numPr` or its
   * style's: one that holds a drawing and nothing else is still a paragraph, with
   * its number, and no block. Absent ⇒ it is not.
   */
  readonly isListItem?: (paragraph: ParagraphProperties) => boolean;
  /** §14.1.2.19 — the VML shape types the part being read declares. */
  readonly vmlTypes?: VmlShapeTypes;
  /** The properties of the paragraph whose runs are read, for {@link isHiddenRun}. */
  readonly paragraph?: ParagraphProperties;
}

/** The default {@link ParseContext} — just the default colour resolver. */
export const DEFAULT_PARSE_CONTEXT: ParseContext = { resolveColor: defaultColorResolver };

/**
 * Parse `word/document.xml` (ECMA-376 Part 1 §17) into a flat list of
 * {@link BodyElement}, preserving the original interleaving of paragraphs and
 * tables.
 *
 * @param documentXml The raw `document.xml` bytes.
 * @param ctx         The document-wide parse context.
 * @returns The body elements; empty when the `w:body` is absent.
 */
export function parseDocument(
  documentXml: Uint8Array,
  ctx: ParseContext = DEFAULT_PARSE_CONTEXT,
  blocks?: BlockCounter,
): Array<BodyElement> {
  // A DTD is forbidden in OPC and fast-xml-parser refuses one outright when it
  // declares an EXTERNAL entity — which is the right instinct and the wrong
  // outcome: ExternalEntityInText.docx names http://poi.apache.org/ and the
  // whole document went unread over it. The subset is resolved and stripped
  // here, and a reference to something we will not fetch simply drops.
  const children = documentBodyChildren(parseTextPart(documentXml));
  if (children.length === 0) return [];
  return parseBodyElements(children, inPart(ctx, children), blocks);
}

/**
 * §17.2.2 — the `w:document`'s body content. The schema allows one `w:body`
 * and producers have written several: MultipleBodyBug.docx carries three, and
 * reading only the first printed one paragraph of its three. They are read as
 * the one body they stand for, in order.
 *
 * @param tree The parsed `document.xml`.
 * @returns Every body's children, concatenated.
 */
function documentBodyChildren(tree: ReadonlyArray<PoNode>): Array<PoNode> {
  const doc = poFindByPath(tree, ['w:document']);
  if (!doc) return [];
  const out: Array<PoNode> = [];
  for (const child of poChildren(doc)) {
    if (poIs(child, 'w:body')) out.push(...poChildren(child));
  }
  return out;
}

/**
 * §17.2.1 `w:background` — the colour the whole page is painted, as a six-digit
 * hex. Read from `@w:color` (Word's own attribute), falling back to the VML
 * `v:background @fillcolor` beside it. `auto` and a gradient-only background
 * (which carries no flat colour of its own) both come back undefined.
 *
 * @param documentXml The raw `document.xml` bytes.
 * @returns The colour, or undefined when the document names none.
 */
export function parseBackgroundColor(documentXml: Uint8Array): string | undefined {
  const bg = backgroundNode(documentXml);
  if (!bg) return undefined;
  const vml = poChildren(bg).find((c) => poIs(c, 'v:background'));
  const raw = poAttr(bg, 'color') ?? (vml ? poAttr(vml, 'fillcolor') : undefined);
  const hex = raw?.replace(/^#/u, '');
  return hex !== undefined && /^[0-9A-Fa-f]{6}$/u.test(hex) ? hex.toUpperCase() : undefined;
}

/**
 * §17.2.1 — the page background as the FILL it is. `@w:color` is only the flat
 * fallback: the `v:background` beside it carries the gradient or the picture
 * Word actually paints, and both references draw those. fill.docx runs a
 * five-stop radial sweep where we painted its fallback navy, and
 * tdf126533_pageBitmap.docx papers the page with an image.
 *
 * @param documentXml  The raw `document.xml` bytes.
 * @param resolveImage Resolver for a picture background's `r:id`.
 * @returns The fill, or undefined when the document names no background.
 */
export function parseBackgroundFill(
  documentXml: Uint8Array,
  resolveImage?: (relId: string) => ResourceId | undefined,
): ShapeFill | undefined {
  const bg = backgroundNode(documentXml);
  // §17.2.1 — the shape is drawn only when the element carries `@w:color` too.
  // The pair tdf126533_pageBitmap / _noPageBitmap differ in nothing else: same
  // `v:fill type="frame"`, same picture, same `w:displayBackgroundShape`, and
  // the one without the attribute is the one no reader paints.
  if (!bg || poAttr(bg, 'color') === undefined) return undefined;
  const vml = poChildren(bg).find((c) => poIs(c, 'v:background'));
  if (!vml) return undefined;
  const fill = vmlFill(vml, undefined, resolveImage);
  // A flat fill says nothing `@w:color` has not said already; the caller keeps
  // using the colour for that, so the writers that know only a colour still see
  // one.
  return fill.kind === 'gradient' || fill.kind === 'picture' ? fill : undefined;
}

function backgroundNode(documentXml: Uint8Array): PoNode | undefined {
  const tree = parser.parse(resolveInternalEntities(decoder.decode(documentXml))) as Array<PoNode>;
  const doc = poFindByPath(tree, ['w:document']);
  return doc ? poChildren(doc).find((c) => poIs(c, 'w:background')) : undefined;
}

/**
 * Lines a parsed body up with anything counted in SOURCE blocks. `index[i]` is
 * the ordinal of the `w:p`/`w:tbl` that produced body element `i`; `next` is the
 * running count. A paragraph carrying anchored drawings produces several
 * elements, so the two counts diverge — and {@link parseSections} counts blocks.
 */
export interface BlockCounter {
  readonly index: Array<number>;
  next: number;
}

/** A fresh {@link BlockCounter}. */
export function newBlockCounter(): BlockCounter {
  return { index: [], next: 0 };
}

/**
 * Translate a section boundary counted in source blocks into one counted in body
 * elements: the number of elements that came from a block before `blockEnd`.
 *
 * @param blocks   The counter filled while parsing the body.
 * @param blockEnd The section's `endIndex`, in source blocks.
 * @returns The matching body-element index.
 */
export function bodyIndexForBlock(blocks: BlockCounter, blockEnd: number): number {
  let n = 0;
  while (n < blocks.index.length && blocks.index[n]! < blockEnd) n++;
  return n;
}

const HF_TYPES = new Set<HeaderFooterType>(['default', 'first', 'even']);

/**
 * The empty {@link SectionProperties} fallback (no headers/footers). §17.6.13 —
 * on the page a document with no `w:sectPr` of its own is made on, which is the
 * same US Letter a section with no `w:pgSz` gets.
 */
export const EMPTY_SECTION: SectionProperties = {
  pageSize: { width: twipsToPt(12240), height: twipsToPt(15840) },
  headers: [],
  footers: [],
};

/**
 * Parse the document's final section properties (ECMA-376 Part 1 §17.6.17 — the
 * body-level `sectPr` is the last child of `w:body` and describes the final
 * section). Returned as a single {@link SectionProperties} for backward
 * compatibility; multi-section documents use {@link parseSections} instead.
 *
 * @param documentXml The raw `document.xml` bytes.
 * @returns The final section's properties, or {@link EMPTY_SECTION} when there is none.
 */
export function parseSection(documentXml: Uint8Array): SectionProperties {
  const sections = parseSections(documentXml);
  if (sections.length === 0) return EMPTY_SECTION;
  // Use the final section as the document-wide fallback; it usually carries
  // pgSz/pgMar even when intermediate sections only override headers.
  return sections[sections.length - 1]!.properties;
}

/**
 * Collect every section in the document (ECMA-376 §17.6): one `sectPr` per
 * intermediate paragraph plus the body-final one. Each {@link Section} carries
 * the exclusive `endIndex` into the body-element list, so section `i` applies to
 * `body[sections[i-1].endIndex .. endIndex)`. A document with no `sectPr` at all
 * returns a single empty section spanning the whole body.
 *
 * @param documentXml The raw `document.xml` bytes.
 * @returns The sections in document order; empty when the `w:body` is absent.
 */
export function parseSections(documentXml: Uint8Array): Array<Section> {
  const xml = resolveInternalEntities(decoder.decode(documentXml));
  const tree = parser.parse(xml) as Array<PoNode>;
  const children = documentBodyChildren(tree);
  if (children.length === 0) return [];

  const sections: Array<Section> = [];
  let bodyIdx = 0;
  let trailing: SectionProperties | undefined;

  const walk = (nodes: ReadonlyArray<PoNode>): void => {
    for (const child of joinedAtDeletedMarks(nodes)) {
      if (poIs(child, 'w:sectPr')) {
        // §17.6.17 — the body carries ONE sectPr, and it describes the section
        // holding everything after the last break, wherever the element itself
        // sits. tdf108849.docx writes two of them in the MIDDLE of its body:
        // taken as sections in their own right they became a portrait page of
        // nothing and pushed the last paragraph onto a fourth, A4 page. Only
        // the last one counts, and it closes at the end of the body.
        trailing = parseSectPrNode(child);
        continue;
      }
      if (poIs(child, 'w:p')) {
        // Mid-document section break: sectPr inside pPr ends the section at the
        // *end* of this paragraph (paragraph belongs to the closing section).
        const pPrNode = poChildren(child).find((c) => poIs(c, 'w:pPr'));
        const sectPrInPPr = pPrNode
          ? poChildren(pPrNode).find((c) => poIs(c, 'w:sectPr'))
          : undefined;
        // tryExtractImageFromParagraph and parseTable count toward bodyIdx
        // identically — we mirror parseBodyElements' "one BodyElement per w:p
        // or w:tbl" semantics here.
        bodyIdx++;
        if (sectPrInPPr) {
          sections.push({ properties: parseSectPrNode(sectPrInPPr), endIndex: bodyIdx });
        }
      } else if (poIs(child, 'w:tbl')) {
        bodyIdx++;
      } else if (poIs(child, 'w:sdt')) {
        // A block-level content control is chrome: its children are body flow,
        // and parseBodyElements counts them, so this must too — section breaks
        // included. multi-page-toc.docx ends its table of contents, control and
        // all, with the break that starts the chapters on a page of their own,
        // and counted without looking inside we drew the whole document on one.
        const content = poChildren(child).find((c) => poIs(c, 'w:sdtContent'));
        walk(content ? poChildren(content) : []);
      }
    }
  };
  walk(children);

  if (trailing) sections.push({ properties: trailing, endIndex: bodyIdx });
  if (sections.length === 0 || sections[sections.length - 1]!.endIndex < bodyIdx) {
    sections.push({ properties: EMPTY_SECTION, endIndex: bodyIdx });
  }
  return sections;
}

function parseSectPrNode(sectPr: PoNode): SectionProperties {
  // §17.6.13 — a section that states no `w:pgSz` is on the page Word makes a
  // document on: US Letter, 12240×15840 twips. Left to the library's own A4
  // fallback, every hand-written fixture that omits the element — 39 of the
  // corpus, tdf104713_undefinedStyles.docx among them — came out on a page
  // 30pt narrower and 50pt taller than both references draw.
  let pageSize: PageSize | undefined = { width: twipsToPt(12240), height: twipsToPt(15840) };
  let margins: PageMargins | undefined;
  let titlePg = false;
  let pageNumberStart: number | undefined;
  let pageNumberFormat: NumberingFormat | undefined;
  let footnoteFormat: NumberingFormat | undefined;
  let endnoteFormat: NumberingFormat | undefined;
  let footnoteNumbering: ReturnType<typeof noteNumbering> = {};
  let endnoteNumbering: ReturnType<typeof noteNumbering> = {};
  let lineNumbering: SectionProperties['lineNumbering'];
  let columns: SectionColumns | undefined;
  let footnoteColumns: number | undefined;
  let sectionStart: SectionProperties['sectionStart'];
  let pageBorders: SectionProperties['pageBorders'];
  let gridLinePitchPt: Pt | undefined;
  let direction: ReturnType<typeof sectionDirection> = {};
  const headers: Array<HeaderFooterReference> = [];
  const footers: Array<HeaderFooterReference> = [];

  for (const child of poChildren(sectPr)) {
    if (poIs(child, 'w:pgSz')) {
      const w = poIntAttr(child, 'w');
      const h = poIntAttr(child, 'h');
      const orientRaw = poAttr(child, 'orient');
      if (w !== undefined && h !== undefined) {
        pageSize = {
          width: twipsToPt(w),
          height: twipsToPt(h),
          ...(orientRaw === 'portrait' || orientRaw === 'landscape'
            ? { orientation: orientRaw }
            : {}),
        };
      }
    } else if (poIs(child, 'w:pgMar')) {
      const top = poIntAttr(child, 'top');
      const right = poIntAttr(child, 'right');
      const bottom = poIntAttr(child, 'bottom');
      const left = poIntAttr(child, 'left');
      const header = poIntAttr(child, 'header');
      const footer = poIntAttr(child, 'footer');
      // §17.6.11 — the binding space. gutter-left.docx asks for half an inch
      // of it and we set its text flush against the plain margin.
      const gutter = poIntAttr(child, 'gutter');
      margins = {
        top: twipsToPt(top ?? 1440),
        right: twipsToPt(right ?? 1440),
        bottom: twipsToPt(bottom ?? 1440),
        left: twipsToPt(left ?? 1440),
        ...(header !== undefined ? { header: twipsToPt(header) } : {}),
        ...(footer !== undefined ? { footer: twipsToPt(footer) } : {}),
        ...(gutter !== undefined && gutter > 0 ? { gutter: twipsToPt(gutter) } : {}),
      };
    } else if (poIs(child, 'w:headerReference')) {
      pushHeaderFooter(child, headers);
    } else if (poIs(child, 'w:footerReference')) {
      pushHeaderFooter(child, footers);
    } else if (poIs(child, 'w:titlePg')) {
      const val = poAttr(child, 'val');
      titlePg = val === undefined || val === '' || (val !== '0' && val !== 'false');
    } else if (poIs(child, 'w:lnNumType')) {
      // §17.6.8 — line numbers in the margin. fdo66543.docx counts by three and
      // we printed none of them. A count by 0 prints none (tdf131594.docx, in
      // Word and LibreOffice), nor one left out, 0 being what a .doc's section
      // has where it states nothing (inferred for Word). `w:start` is how many
      // numbers are passed over, not the first (MS-OI29500 2.1.215):
      // fdo66543.docx, with 1, has 3 beside its second line.
      const countBy = poIntAttr(child, 'countBy') ?? 0;
      const start = poIntAttr(child, 'start') ?? 0;
      const distance = poIntAttr(child, 'distance');
      const restartRaw = poAttr(child, 'restart');
      if (countBy <= 0) continue;
      lineNumbering = {
        countBy,
        start: start + 1,
        ...(distance !== undefined ? { distancePt: twipsToPt(distance) } : {}),
        restart:
          restartRaw === 'newSection' || restartRaw === 'continuous' ? restartRaw : 'newPage',
      };
    } else if (poIs(child, 'w:pgNumType')) {
      // §17.6.12 — the number this section's first page carries.
      // fdo44689_start_page_0.docx asks for 0 and its footer printed 1.
      const start = poIntAttr(child, 'start');
      if (start !== undefined) pageNumberStart = start;
      // …and the numerals it prints them in: a thesis numbers its front
      // matter i, ii, iii before the body starts again at 1.
      const fmt = poAttr(child, 'fmt');
      if (fmt !== undefined && FORMATS.has(fmt as NumberingFormat) && fmt !== 'decimal') {
        pageNumberFormat = fmt as NumberingFormat;
      }
    } else if (poIs(child, 'w:footnotePr')) {
      // §17.11.11 — the numerals the section's notes print in, the number
      // they start at and where their count starts again.
      footnoteFormat = noteNumberFormat(child);
      footnoteNumbering = noteNumbering(child);
    } else if (poIs(child, 'w:endnotePr')) {
      endnoteFormat = noteNumberFormat(child);
      endnoteNumbering = noteNumbering(child);
    } else if (poIs(child, 'w:cols')) {
      columns = parseColumns(child);
    } else if (poIsLocal(child, 'footnoteColumns')) {
      // [MS-DOCX] w15:footnoteColumns — the columns the section's footnotes
      // are set in. tdf124637_sectionMargin.docx asks for one under two.
      const n = poIntAttr(child, 'val');
      if (n !== undefined && n >= 1) footnoteColumns = n;
    } else if (poIs(child, 'w:pgBorders')) {
      // §17.6.10 — the rules around the page, spelled exactly as a cell's are,
      // each with the shadow it may cast. `@w:offsetFrom` defaults to the text
      // margin (§17.18.65 ST_PageBorderOffset).
      const borders = parseBorders(child, true);
      const display = poAttr(child, 'display');
      if (borders) {
        pageBorders = {
          borders,
          offsetFrom: poAttr(child, 'offsetFrom') === 'page' ? 'page' : 'text',
          ...(display === 'firstPage' || display === 'notFirstPage' ? { display } : {}),
        };
      }
    } else if (poIs(child, 'w:docGrid')) {
      // §17.6.5 — the document grid. `lines` (and `linesAndChars`) puts every
      // line of the section's text on a grid of `@w:linePitch` twips; the
      // default `default` sets no grid at all. fdo80902.docx rules an 18pt
      // grid, and its two paragraphs sat a plain line height apart.
      const type = poAttr(child, 'type') ?? 'default';
      const pitch = poIntAttr(child, 'linePitch');
      if ((type === 'lines' || type === 'linesAndChars') && pitch !== undefined && pitch > 0) {
        gridLinePitchPt = twipsToPt(pitch);
      }
    } else if (poIs(child, 'w:type')) {
      // §17.6.22 ST_SectionMark. `continuous` keeps the page; `oddPage` and
      // `evenPage` ask for a sheet of that parity, which the layout pads to.
      const val = poAttr(child, 'val');
      sectionStart =
        val === 'continuous' || val === 'nextColumn' || val === 'oddPage' || val === 'evenPage'
          ? val
          : 'nextPage';
    } else if (poIs(child, 'w:textDirection')) {
      // §17.6.20 — the section's lines run down the sheet, each to the left
      // of the one before. `lrTb`, the default, says nothing.
      direction = sectionDirection(poAttr(child, 'val'));
    }
  }

  return {
    pageSize,
    ...(margins ? { margins } : {}),
    headers,
    footers,
    ...(titlePg ? { titlePg: true } : {}),
    ...(pageNumberStart !== undefined ? { pageNumberStart } : {}),
    ...(pageNumberFormat !== undefined ? { pageNumberFormat } : {}),
    ...(footnoteFormat !== undefined ? { footnoteFormat } : {}),
    ...(endnoteFormat !== undefined ? { endnoteFormat } : {}),
    ...(footnoteNumbering.start !== undefined
      ? { footnoteNumberStart: footnoteNumbering.start }
      : {}),
    ...(footnoteNumbering.restart !== undefined
      ? { footnoteNumberRestart: footnoteNumbering.restart }
      : {}),
    ...(endnoteNumbering.start !== undefined ? { endnoteNumberStart: endnoteNumbering.start } : {}),
    ...(endnoteNumbering.restart !== undefined
      ? { endnoteNumberRestart: endnoteNumbering.restart }
      : {}),
    ...(lineNumbering ? { lineNumbering } : {}),
    ...(columns ? { columns } : {}),
    ...(sectionStart ? { sectionStart } : {}),
    ...(footnoteColumns !== undefined ? { footnoteColumns } : {}),
    ...(pageBorders ? { pageBorders } : {}),
    ...(gridLinePitchPt !== undefined ? { gridLinePitchPt } : {}),
    ...direction,
  };
}

// §17.6.4 w:cols: @w:num equal-width columns separated by @w:space, OR
// explicit w:col children each with their own width/trailing space.
function parseColumns(cols: PoNode): SectionColumns | undefined {
  // §17.6.4 `w:sep` — the rule Word draws down each gutter.
  const sepRaw = poAttr(cols, 'sep');
  const separator = sepRaw !== undefined && sepRaw !== '0' && sepRaw !== 'false';
  const explicit: Array<{ widthPt: number; spacePt: number }> = [];
  for (const col of poChildren(cols)) {
    if (!poIs(col, 'w:col')) continue;
    const w = poIntAttr(col, 'w');
    if (w === undefined) continue;
    explicit.push({ widthPt: twipsToPt(w), spacePt: twipsToPt(poIntAttr(col, 'space') ?? 0) });
  }
  const num = poIntAttr(cols, 'num');
  const count = explicit.length > 0 ? explicit.length : (num ?? 1);
  if (count <= 1) return undefined;
  return {
    count,
    spacePt: twipsToPt(poIntAttr(cols, 'space') ?? 720),
    ...(explicit.length > 0 ? { explicit } : {}),
    ...(separator ? { separator: true } : {}),
  };
}

function pushHeaderFooter(node: PoNode, list: Array<HeaderFooterReference>): void {
  const rId = poAttr(node, 'id');
  if (!rId) return;
  const typeRaw = poAttr(node, 'type') ?? 'default';
  const type: HeaderFooterType = HF_TYPES.has(typeRaw as HeaderFooterType)
    ? (typeRaw as HeaderFooterType)
    : 'default';
  list.push({ type, relationshipId: rId });
}

/**
 * Parse `word/header*.xml` or `word/footer*.xml`. The root is `w:hdr` or
 * `w:ftr`, whose children are the same body-element shape as the main document.
 *
 * @param xml The raw header/footer part bytes.
 * @param ctx The document-wide parse context.
 * @returns The body elements; empty when neither root is found.
 */
export function parseHeaderFooter(
  xml: Uint8Array,
  ctx: ParseContext = DEFAULT_PARSE_CONTEXT,
): Array<BodyElement> {
  const root = parseTextPart(xml).find((n) => poIs(n, 'w:hdr') || poIs(n, 'w:ftr'));
  if (!root) return [];
  return parseBodyElements(poChildren(root), inPart(ctx, poChildren(root)));
}

/**
 * Parse a sequence of body-level children (`w:p`, `w:tbl`, `w:sdt`,
 * `w:bookmarkStart`) into {@link BodyElement}s, preserving order. A lone-drawing
 * paragraph collapses to a standalone image/shape/chart block; a block-level SDT
 * unwraps to its content; a body-level bookmark anchors onto the next paragraph.
 *
 * @param children The body-level child nodes.
 * @param ctx      The document-wide parse context.
 * @returns The parsed body elements.
 */
export function parseBodyElements(
  children: ReadonlyArray<PoNode>,
  ctx: ParseContext = DEFAULT_PARSE_CONTEXT,
  // Out-param: for each emitted element, the ordinal of the `w:p`/`w:tbl` it
  // came from. A paragraph carrying anchored drawings emits several elements,
  // so this is what lets a caller line the body up with something counted in
  // source blocks — {@link parseSections}' endIndex, for one.
  blocks?: BlockCounter,
  // §17.5.2.28 — the run properties a content control around this content
  // lends it, under whatever each run states for itself.
  sdtRunProps?: RunProperties,
): Array<BodyElement> {
  const out: Array<BodyElement> = [];
  const mark = (n: number): void => {
    if (!blocks) return;
    for (let i = 0; i < n; i++) blocks.index.push(blocks.next);
  };
  // Body-level w:bookmarkStart (between block elements) anchors to the NEXT
  // paragraph.
  let pendingBookmarks: Array<string> | undefined;
  // §17.3.3.1 — a `w:br` belongs in a RUN, but producers do write one straight
  // into the body, and both references honour it. tdf108714.docx separates its
  // paragraphs with body-level page breaks and nothing else, so read as
  // unknown chrome its four pages came out as one.
  let pendingPageBreak = false;
  for (const child of joinedAtDeletedMarks(children)) {
    if (poIs(child, 'w:br')) {
      if (poAttr(child, 'type') === 'page') pendingPageBreak = true;
      continue;
    }
    if (poIs(child, 'w:bookmarkStart')) {
      const bookmarkName = poAttr(child, 'name');
      if (bookmarkName !== undefined && bookmarkName !== '' && bookmarkName !== '_GoBack') {
        (pendingBookmarks ??= []).push(bookmarkName);
      }
    } else if (poIs(child, 'w:p')) {
      const drawings = tryExtractDrawingFromParagraph(child, ctx);
      if (drawings) {
        out.push(...drawings);
        mark(drawings.length);
      } else {
        const anchored: Array<BodyElement> = [];
        const parsed = parseParagraph(child, ctx, pendingBookmarks, anchored, sdtRunProps);
        const paragraph = pendingPageBreak
          ? { ...parsed, properties: { ...parsed.properties, pageBreakBefore: true } }
          : parsed;
        pendingPageBreak = false;
        // The floats first: each places itself against the paragraph it hangs
        // off, and one emitted after it would hang off whatever follows.
        out.push(...openingThePage(anchored, paragraph));
        mark(anchored.length + 1);
        pendingBookmarks = undefined;
      }
      if (blocks) blocks.next++;
    } else if (poIs(child, 'w:tbl')) {
      out.push({ kind: 'table', table: parseTable(child, ctx) });
      mark(1);
      if (blocks) blocks.next++;
    } else if (poIs(child, 'w:sdt')) {
      // §17.5.2 block-level structured document tag (content control): the
      // wrapper is chrome — its sdtContent children are ordinary body flow.
      const content = poChildren(child).find((c) => poIs(c, 'w:sdtContent'));
      if (content) {
        // §17.5.2.28 — a BLOCK-level control's `w:sdtPr/w:rPr` is the placeholder
        // it shows when empty, not the formatting of the paragraphs inside it:
        // those keep their own styles. fdo83044.docx wraps its cover page in a
        // `Cover Pages` docPartObj that states 16pt italic, and lending that to
        // the contents set the title in it — where Word and LibreOffice print
        // the large bold face the CoverPage style asks for.
        out.push(...parseBodyElements(poChildren(content), ctx, blocks, sdtRunProps));
      }
    }
  }
  return out;
}

// ECMA-376 Part 1 §17.3.3 (drawing) + §20 (DrawingML).
// A paragraph containing ONLY a w:drawing (no text alongside it) collapses to
// a standalone block: an ImageBlock for an embedded picture, or a ShapeBlock
// for a wps:wsp shape. Mixed text+drawing paragraphs keep a picture on the run
// via Run.inlineImage (shapes in mixed runs are dropped in M5) and are emitted
// as paragraphs by parseBodyElements.
// Run wrappers a lone picture can hide inside that the writer flattens away:
// tracked-change insals/moves (§17.13.5) and content controls / smart tags
// (§17.5.2). A re-read of the writer's output sees the bare <w:drawing>, so to
// keep paragraph counts stable across the round-trip these must be transparent
// to the standalone-image collapse too. w:hyperlink and w:fldSimple are
// deliberately excluded — the writer preserves a link / field on an inline
// image, so such a paragraph must stay a paragraph, not collapse to a block.
const COLLAPSE_TRANSPARENT_TAGS = new Set([
  'w:ins',
  'w:moveTo',
  'w:sdt',
  'w:sdtContent',
  'w:smartTag',
  // And the embedding and the override written as elements (see
  // `withBidiElement`), whose text keeps the paragraph a paragraph.
  'w:dir',
  'w:bdo',
]);

interface LoneDrawingScan {
  /**
   * Every drawing in the paragraph, in order. A paragraph may anchor several —
   * LineStyle_DashType.docx hangs all seven of its rectangles off one — and
   * keeping only the first dropped the other six on the floor.
   */
  drawings: Array<PoNode>;
  /** And every legacy VML picture or WordArt, in order. */
  vml: Array<PoNode>;
  /** The runs those stand in. */
  runs: Array<PoNode>;
  hasOther: boolean;
}

// Scan a paragraph (descending through the transparent wrappers above) for a
// single drawing / VML picture with no sibling content. hasOther trips on real
// text, math, fields or hyperlinks — anything the writer would keep, which
// means the paragraph must not collapse to a standalone image block.
function scanForLoneDrawing(container: PoNode, acc: LoneDrawingScan): void {
  for (const child of expandMcChildren(poChildren(container))) {
    if (poIs(child, 'w:pPr')) continue;
    if (poIs(child, 'w:r')) {
      for (const rc of expandMcChildren(poChildren(child))) {
        if (poIs(rc, 'w:drawing')) {
          acc.drawings.push(rc);
          acc.runs.push(child);
        } else if (poIs(rc, 'w:pict') || poIs(rc, 'w:object')) {
          // Only a VML node that actually bears something to draw is a
          // candidate — a picture (`v:imagedata`) or §14.1.2.22 WordArt
          // (`v:textpath`). An empty frame or a bare ActiveX/OLE control object
          // is ignored, so a paragraph that pairs a picture run with a control
          // run still collapses on the picture.
          if (
            (poFindDescendant(rc, 'v:imagedata') ?? poFindDescendant(rc, 'v:textpath')) !==
            undefined
          ) {
            acc.vml.push(rc);
            acc.runs.push(child);
          }
        } else if (poIs(rc, 'w:t') && poText(rc).length > 0) {
          acc.hasOther = true;
        } else if (poIs(rc, 'w:footnoteReference') || poIs(rc, 'w:endnoteReference')) {
          // §17.11.14 — a note's reference is text: it prints its number, and
          // its note stands where the line does. form_footnotes.docx refers to
          // its only footnote just before the picture in its first cell, and
          // collapsed to the picture, the paragraph lost the reference and
          // the note never printed.
          acc.hasOther = true;
        } else if (
          poIs(rc, 'w:tab') ||
          poIs(rc, 'w:ptab') ||
          poIs(rc, 'w:br') ||
          poIs(rc, 'w:noBreakHyphen')
        ) {
          acc.hasOther = true;
        }
      }
      continue;
    }
    if (poIs(child, 'm:oMath') || poIs(child, 'm:oMathPara')) {
      acc.hasOther = true;
      continue;
    }
    const tag = elementTag(child);
    if (tag && COLLAPSE_TRANSPARENT_TAGS.has(tag)) {
      scanForLoneDrawing(child, acc);
    } else if (tag && RUN_CONTAINER_TAGS.has(tag)) {
      // A hyperlink / field wrapping the picture: keep the paragraph (the
      // writer preserves the link or field on the inline image).
      acc.hasOther = true;
    }
  }
}

function tryExtractDrawingFromParagraph(p: PoNode, ctx: ParseContext): Array<BodyElement> | null {
  const scan: LoneDrawingScan = { hasOther: false, drawings: [], vml: [], runs: [] };
  scanForLoneDrawing(p, scan);
  const { drawings, vml } = scan;
  if (scan.hasOther || (drawings.length === 0 && vml.length === 0)) return null;
  // Several drawings, one of them VML: they share the paragraph's line, or hang
  // off it each in its place, and the paragraph's own runs carry both.
  // Collapsed to the first, tdf119200.docx kept one of the seven formulas of
  // its line, and fdo78659.docx its header's picture without its watermark.
  if (vml.length > 0 && vml.length + drawings.length > 1) return null;
  // §20.4.2.3 — an ANCHORED drawing leaves the flow; the paragraph it hangs
  // off does not. Its mark still stands on a line of its own, so a paragraph
  // that holds nothing else is an EMPTY line with a drawing beside it — which
  // is what the collapse below throws away. tdf101627.docx anchors its page
  // number in the footer that way and the band, measured as nothing, sat a
  // line lower than the footer margin puts it. An INLINE drawing still
  // collapses: it IS the line, and the writer re-emits it as one.
  if (vml.length === 0 && drawings.every((d) => poChildren(d).some((c) => poIs(c, 'wp:anchor'))))
    return null;
  // §14.1.2.19 — the same of a VML drawing that states its place.
  if (vml.some(isPlacedVml)) return null;

  // Inject parseBodyElements (bound to this context) so a shape's text box is
  // parsed without a module cycle. A modern <w:drawing> takes precedence over a
  // legacy <w:pict>/<w:object> VML picture (§14). Collapsing a lone picture to
  // a standalone block here is what keeps the round-trip symmetric: the writer
  // re-emits a block image as its own lone-drawing paragraph, which a re-read
  // collapses again — so the FIRST read must collapse too, or paragraph counts
  // drift by one on every standalone VML image.
  const parseBody = (children: ReadonlyArray<PoNode>): Array<BodyElement> =>
    parseBodyElements(children, ctx);
  const pPrNode = poChildren(p).find((c) => poIs(c, 'w:pPr'));
  const paragraphProperties = pPrNode
    ? parseParagraphProperties(poElementToFlat(pPrNode), ctx.themeFonts)
    : {};
  // An item of a list has its number beside the drawing, and is counted. As a
  // block it had none: tdf118701.docx's third page went on with "2." after a
  // picture that is the second item.
  if (ctx.isListItem?.(paragraphProperties)) return null;
  // §17.3.2.41 — a hidden drawing leaves its paragraph behind, a line as tall
  // as its mark, where the mark shows; and where the mark is hidden, the
  // paragraph runs on into the next, drawing and all.
  const runCtx: ParseContext = { ...ctx, paragraph: paragraphProperties };
  if (isHiddenRun(paragraphProperties.runProperties ?? {}, runCtx)) return null;
  if (scan.runs.some((r) => isHiddenRun(runPropertiesOf(r, ctx), runCtx))) return null;

  const own = runPropertiesOf(scan.runs[0]!, ctx);
  if (drawings.length === 0) {
    const content = parseVmlPicture(vml[0]!, parseBody, ctx.vmlTypes, ctx.resolveImage);
    if (!content) return null;
    // A dangling VML <v:imagedata r:id> (referenced media absent from the
    // package) carries nothing to render; skip it so the paragraph stays empty
    // on both read passes rather than materialising an un-writable phantom.
    if (content.kind === 'image' && ctx.resolveImage?.(content.imageId) === undefined) return null;
    return blocksForDrawing(content, paragraphProperties, ctx, own);
  }

  // Every drawing the paragraph holds, in order — not just the first. Each
  // becomes a block of its own, which is right for a drawing that PLACES
  // itself (an anchored float) and for the lone inline picture the writer
  // re-emits as its own paragraph. Several INLINE drawings share a line, and
  // blocks cannot: issue_51265_3.docx sets four pictures in one paragraph and
  // we stacked them down the page where two fit across it.
  const contents = drawings
    .map((d) => drawingOf(d, parseBody, ctx))
    .filter((c): c is DrawingContent => c !== null);
  if (contents.length > 1 && contents.some((c) => !c.float)) return null;
  const out: Array<BodyElement> = [];
  for (const content of contents) {
    out.push(...(blocksForDrawing(content, paragraphProperties, ctx, own) ?? []));
  }
  return out.length > 0 ? out : null;
}

const isDocPr = (node: PoNode): boolean => poIs(node, 'wp:docPr');

/** A `w:drawing` read with what its part resolves, and told of where it asks for more than is drawn. */
function drawingOf(node: PoNode, parseBody: ParseBody, ctx: ParseContext): DrawingContent | null {
  const drawing = resolveMcTree(node);
  const content = parseDrawing(
    drawing,
    ctx.resolveColor,
    parseBody,
    ctx.resolveImage,
    ctx.resolveChartPart,
    ctx.themeLines,
    ctx.themeStyles,
    drawingTextParser(ctx),
  );
  const isHidden = poChildren(drawing).some((c) => saysHidden(poChildren(c).find(isDocPr)));
  if (ctx.undrawn && (content || !isHidden)) {
    const isHeld = (relId: string): boolean => ctx.resolveImage?.(relId) !== undefined;
    tellOfDrawing(drawing, isHeld, ctx.resolveColor, ctx.undrawn);
  }
  return content;
}

/** How a parsed picture is shown, in a line of text or a block of its own. */
const framedPicture = (
  content: Extract<DrawingContent, { kind: 'image' }>,
  resource: ResourceId | undefined,
): InlineImage => ({
  ...(resource ? { resource } : {}),
  ...(content.outline ? { outline: content.outline } : {}),
  ...(content.shadow ? { shadow: content.shadow } : {}),
  ...pictureLook(content),
  width: content.width,
  height: content.height,
  ...(content.crop ? { crop: content.crop } : {}),
  ...(content.rotation60k ? { rotation60k: content.rotation60k } : {}),
  ...(content.flipH ? { flipH: true } : {}),
  ...(content.flipV ? { flipV: true } : {}),
});

/** A parsed picture that stands in a line of text, with its words and the room round it. */
const inlineImageOf = (
  content: Extract<DrawingContent, { kind: 'image' }>,
  resource: ResourceId | undefined,
): InlineImage => ({
  ...framedPicture(content, resource),
  ...(content.altText ? { altText: content.altText } : {}),
  ...(content.effectExtent ? { effectExtent: content.effectExtent } : {}),
});

/**
 * One parsed drawing as the body elements it becomes: a picture, a chart, a
 * shape, or the several shapes a SmartArt diagram draws.
 *
 * @param content              The parsed drawing.
 * @param paragraphProperties  The owning paragraph's properties, which a block
 *                             carries for its spacing and alignment.
 * @param ctx                  The document-wide parse context.
 * @param runProperties        Those of the drawing's run, where it is alone in
 *                             its paragraph.
 * @returns The blocks, or `null` when the drawing renders nothing.
 */
function blocksForDrawing(
  content: DrawingContent,
  paragraphProperties: ParagraphProperties,
  ctx: ParseContext,
  runProperties?: RunProperties,
): Array<BodyElement> | null {
  const { altText, float, effectExtent } = content;
  const frame = {
    ...(runProperties && !float ? { runProperties } : {}),
    ...(altText ? { altText } : {}),
    ...(float ? { float } : {}),
    ...(effectExtent ? { effectExtent } : {}),
  };
  if (content.kind === 'image') {
    const resource = ctx.resolveImage?.(content.imageId);
    return [
      {
        kind: 'image',
        image: {
          ...framedPicture(content, resource),
          ...(content.relativeSize ? { relativeSize: content.relativeSize } : {}),
          paragraphProperties,
          ...frame,
        },
      },
    ];
  }
  if (content.kind === 'chart') {
    return [
      {
        kind: 'chart',
        chart: {
          chartRelId: content.chartRelId,
          width: content.width,
          height: content.height,
          paragraphProperties,
          ...frame,
        },
      },
    ];
  }
  if (content.kind === 'diagram') {
    // SmartArt: resolve the drawing override and render its nodes (E-SMARTART
    // SA2). No override ⇒ keep the (empty) paragraph, byte-stable.
    // The frame goes with the id: a file that ships no cached drawing has its
    // layout RUN, and a layout is a program whose answer depends on the size it
    // is given.
    const diagram = ctx.resolveDiagram?.(content.dmRelId, {
      cx: content.widthEmu,
      cy: content.heightEmu,
    });
    if (!diagram) {
      // No drawing override shipped — record a graceful loss and keep the
      // (empty) paragraph, byte-stable (SA3).
      ctx.onLoss?.(noDiagramOverrideLoss());
      return null;
    }
    const room = { x: 0, y: 0, cx: content.widthEmu, cy: content.heightEmu };
    const nodes = parseDiagramNodes(
      diagram.spTree,
      diagramTransform(diagram.spTree, room),
      ctx.resolveColor,
      diagram.bulletPicture ? { bulletPicture: diagram.bulletPicture } : undefined,
      diagram.resolveImage,
      undefined,
      ctx.themeStyles?.effects,
    );
    // One box holding the nodes at their offsets inside it, rather than a
    // scatter of floats each anchored to the paragraph: a diagram is a drawing
    // like any other, and an INLINE one has to reserve its height the way the
    // reference does. fdo87488 stacks two full-page diagrams — the second of
    // them empty — and we drew one page where the reference draws two.
    return [
      {
        kind: 'shape',
        shape: {
          width: emuToPt(content.widthEmu),
          height: emuToPt(content.heightEmu),
          // Its words are the drawing engine's, as a locked canvas's are.
          children: withSharedSizes(
            nodes.map(({ shape, ...node }) => ({
              ...node,
              shape: shape.text ? { ...shape, text: apartFromDocument(shape.text) } : shape,
            })),
          ).map((shape, i) => ({
            shape,
            xPt: emuToPt(nodes[i]!.box.x),
            yPt: emuToPt(nodes[i]!.box.y),
          })),
          geometry: { kind: 'preset', preset: 'rect', adjust: new Map() },
          fill: { kind: 'none' },
          paragraphProperties,
          ...frame,
        },
      },
    ];
  }
  return [
    {
      kind: 'shape',
      shape: {
        ...content.data,
        paragraphProperties,
        ...frame,
      },
    },
  ];
}

function parseParagraph(
  p: PoNode,
  ctx: ParseContext,
  extraBookmarks?: Array<string>,
  // §20.4.2.3 — out-param: the anchored drawings the paragraph's runs carry.
  // They hang off the paragraph rather than sitting in its lines, so the caller
  // emits them as blocks beside it.
  anchored?: Array<BodyElement>,
  // §17.5.2.28 — what a content control around this paragraph lends its runs.
  sdtRunProps?: RunProperties,
): Paragraph {
  // §17.13.6.2 — bookmarks opening in this paragraph (plus any the caller
  // carried over from between-paragraph positions). The hidden _GoBack
  // edit-cursor bookmark is noise in every Word save — skipped.
  const bookmarks: Array<string> = [...(extraBookmarks ?? [])];
  for (const child of poChildren(p)) {
    if (!poIs(child, 'w:bookmarkStart')) continue;
    const bookmarkName = poAttr(child, 'name');
    if (bookmarkName !== undefined && bookmarkName !== '' && bookmarkName !== '_GoBack') {
      bookmarks.push(bookmarkName);
    }
  }
  const pPr = poChildren(p).find((c) => poIs(c, 'w:pPr'));
  let properties = parseParagraphProperties(pPr ? poElementToFlat(pPr) : undefined, ctx.themeFonts);
  // §17.6.17 — a `w:sectPr` in the paragraph mark makes this paragraph the last
  // of its section, and the mark itself the break. An otherwise empty one is
  // therefore not a blank line: fdo73596_RunInStyle brackets its index with two
  // of them and we opened a 20pt hole on either side.
  if (pPr && poChildren(pPr).some((c) => poIs(c, 'w:sectPr'))) {
    properties = { ...properties, sectionBreak: true };
  }
  // A display equation (m:oMathPara) centres its paragraph by default
  // (m:oMathParaPr/m:jc may override). Only applied when the paragraph has no
  // explicit alignment of its own.
  const mathPara = poChildren(p).find((c) => poIs(c, 'm:oMathPara'));
  if (mathPara && properties.alignment === undefined) {
    const side = mathParaSide(mathPara);
    properties = { ...properties, alignment: side === 'centerGroup' ? 'center' : side };
  }
  // §17.3.3.15 — every `w:ptab` in the paragraph becomes a stop of its own, in
  // the order they appear: the tab that reaches it is an ordinary one, and the
  // resolver takes the next stop past where the line has run. Read nowhere,
  // SimpleHeadThreeColFoot.docx printed "Footer LeftFooter MiddleFooter Right".
  const pTabs = collectPositionTabs(p);
  if (pTabs.length > 0) {
    properties = { ...properties, tabs: [...(properties.tabs ?? []), ...pTabs] };
  }
  const collected: Array<CollectedRun> = [];
  collectRuns(
    p,
    collected,
    { ...ctx, paragraph: properties },
    undefined,
    undefined,
    anchored,
    sdtRunProps,
  );
  return {
    properties,
    runs: applyFieldFsm(collected),
    ...(bookmarks.length > 0 ? { bookmarks } : {}),
  };
}

/**
 * §17.3.3.15 `w:ptab` — the absolute-position tabs a paragraph holds, as stops.
 *
 * `@w:alignment` says which edge of the text column the tab reaches for; the
 * `left` alignment reaches for no edge at all (it goes to where the text
 * already is) and states no stop. `@w:relativeTo` distinguishes the margin from
 * the paragraph's indent, which for a stop measured from the text margin is the
 * same place.
 *
 * @param p The `w:p` element.
 * @returns One stop per position tab, in document order.
 */
function collectPositionTabs(p: PoNode): Array<TabStop> {
  const out: Array<TabStop> = [];
  const visit = (node: PoNode): void => {
    for (const child of poChildren(node)) {
      if (poIs(child, 'w:ptab')) {
        const alignment = poAttr(child, 'alignment');
        if (alignment === 'center' || alignment === 'right') {
          out.push({ positionPt: pt(0), alignment, relativeTo: alignment });
        }
        continue;
      }
      if (poIs(child, 'w:r') || poIs(child, 'w:hyperlink') || poIs(child, 'w:ins')) visit(child);
    }
  };
  visit(p);
  return out;
}

// A parsed run plus the complex-field markers the FSM consumes (§17.16.18
// w:fldChar / w:instrText). Internal to run collection.
interface CollectedRun {
  readonly run: Run;
  readonly fldChar?: 'begin' | 'separate' | 'end';
  readonly instrText?: string;
  /** §17.16.5.20 — a FORMCHECKBOX field's state and size, carried on its `begin`. */
  readonly checkBox?: FormCheckBox;
  /** §17.16.18 `w:fldLock` — the field its `begin` opens is locked. */
  readonly fieldLocked?: true;
}

/** §17.16.32 `w:checkBox` — whether a form checkbox is ticked, and its stated size. */
type FormCheckBox = NonNullable<Run['formCheckBox']>;

/**
 * §17.16.5.44 `MACROBUTTON macroName displayText` — the display text, which is
 * everything after the macro's name and is all a reader ever sees of the field.
 *
 * @param instr The field instruction.
 * @returns The display text, or `undefined` when this is not a MACROBUTTON.
 */
function macroButtonText(instr: string): string | undefined {
  const m = /^\s*MACROBUTTON\s+\S+\s(.*)$/su.exec(instr);
  const shown = m?.[1]?.trimEnd();
  return shown !== undefined && shown !== '' ? shown : undefined;
}

function fieldKeyword(instr: string | undefined): string | undefined {
  if (instr === undefined) return undefined;
  return /^\s*([A-Za-z]+)/.exec(instr)?.[1]?.toUpperCase();
}

// The fields §17.16.5 defines as having NO result: they do their work — bind a
// bookmark, prompt, record an index or contents entry — and display nothing.
// Word caches a result for them all the same, and printing it put "Praun et
// al. 20012001" in the middle of fdo76163's bibliography, where both
// references print nothing.
// §17.16.5.20 — what a form checkbox looks like: BALLOT BOX and BALLOT BOX
// WITH X, the pair Word and LibreOffice both draw one of.
const CHECKBOX_CLEAR = '\u2610';
const CHECKBOX_CHECKED = '\u2612';

const SILENT_FIELDS = new Set([
  'SET', // §17.16.5.53 — binds a bookmark to a value
  'ASK', // §17.16.5.2 — prompts, then binds
  'XE', // §17.16.5.71 — index entry
  'TC', // §17.16.5.63 — table-of-contents entry
  'RD', // §17.16.5.50 — referenced document for an index/TOC
  'PRIVATE', // §17.16.5.48 — data another format left behind
]);

// Fold a page field's stored-result runs into ONE field run: the stored text
// concatenated (the layout replaces it wholesale), any hyperlink carried along.
// Its formatting is the code's, as Word sets the number it works out, unless
// the code asks to keep the result's (`\* MERGEFORMAT`) or the field is locked
// and prints that very result.
function synthesizeFieldRun(
  result: ReadonlyArray<Run>,
  code: PageFieldCode,
  codeProperties: Run['properties'],
  locked: boolean,
  href?: string,
): Run {
  const stored = result[0]?.properties;
  const linked = href ?? result.find((r) => r.href !== undefined)?.href;
  return {
    text: result.map((r) => r.text).join(''),
    properties: code.keepsResultFormat || locked ? (stored ?? codeProperties) : codeProperties,
    field: code.field,
    ...(code.switches !== undefined ? { fieldSwitches: code.switches } : {}),
    ...(locked ? { fieldLocked: true as const } : {}),
    ...(linked !== undefined ? { href: linked } : {}),
  };
}

// §17.16.18 complex fields: begin → instrText* → separate → cached result →
// end, spread across sibling runs. A page field (`PageField`) collapses to one
// field run; everything else keeps its cached result exactly as before (the
// zero-glyph marker runs were never rendered, so dropping them is inert).
function applyFieldFsm(collected: ReadonlyArray<CollectedRun>): Array<Run> {
  const out: Array<Run> = [];
  let st: {
    phase: 'instr' | 'result';
    instr: string;
    result: Array<Run>;
    depth: number;
    checkBox?: FormCheckBox;
    properties?: Run['properties'];
    // The run the field's name begins in, and whether the field is locked.
    codeProperties?: Run['properties'];
    locked?: boolean;
  } | null = null;
  for (const c of collected) {
    if (c.fldChar === 'begin') {
      if (st) {
        if (st.phase === 'instr') st.depth++;
        else {
          // A new field opening inside a result: flush what we have and track
          // the new one (nested result fields are rare; keep it simple).
          out.push(...st.result);
          st = { phase: 'instr', instr: '', result: [], depth: 0 };
        }
      } else {
        st = {
          phase: 'instr',
          instr: '',
          result: [],
          depth: 0,
          ...(c.checkBox !== undefined ? { checkBox: c.checkBox } : {}),
          properties: c.run.properties,
          ...(c.fieldLocked === true ? { locked: true } : {}),
        };
      }
      continue;
    }
    if (!st) {
      out.push(c.run);
      continue;
    }
    if (c.fldChar === 'separate') {
      if (st.depth === 0) st.phase = 'result';
      continue;
    }
    if (c.fldChar === 'end') {
      if (st.depth > 0) {
        st.depth--;
        continue;
      }
      const field = pageFieldCode(st.instr);
      const silent = SILENT_FIELDS.has(fieldKeyword(st.instr) ?? '');
      if (silent) {
        // The field shows nothing; its cached result is bookkeeping.
      } else if (field) {
        const own = st.codeProperties ?? st.properties ?? {};
        out.push(synthesizeFieldRun(st.result, field, own, st.locked === true));
      } else if (st.result.length > 0) out.push(...st.result);
      else {
        // §17.16.5.44 MACROBUTTON — the words a reader SEES are in the
        // instruction, after the macro's name, and the field caches no result
        // of its own. Unsupportedtextfields.docx asks for "contacts  ssss" and
        // we printed a blank line where LibreOffice prints them.
        const shown = macroButtonText(st.instr);
        // §17.16.5.20 FORMCHECKBOX — the box IS the field: it caches no result
        // and Word draws it from the state on the opening character. Read
        // nowhere, checkboxes.docx printed a form with no boxes at all. Word
        // draws it, not a face, on the line of the run's face, which the
        // character standing in for it keeps (`symbolsRead`): a box in Times
        // New Roman 13.80 pt apart at 12 pt, as its `x` (our probe formbox1),
        // not on the line of a face holding ☐.
        const checkBox = fieldKeyword(st.instr) === 'FORMCHECKBOX' ? st.checkBox : undefined;
        if (shown !== undefined) out.push({ text: shown, properties: {} });
        else if (checkBox !== undefined) {
          out.push({
            text: checkBox.checked ? CHECKBOX_CHECKED : CHECKBOX_CLEAR,
            properties: st.properties ?? {},
            symbolsRead: true,
            formCheckBox: checkBox,
          });
        }
      }
      st = null;
      continue;
    }
    if (st.phase === 'instr') {
      if (c.instrText !== undefined) {
        if (st.instr.trim() === '' && c.instrText.trim() !== '') {
          st.codeProperties = c.run.properties;
        }
        st.instr += c.instrText;
      }
      continue;
    }
    st.result.push(c.run);
  }
  if (st) out.push(...st.result); // unterminated field: keep the visible part
  return out;
}

function collectRuns(
  container: PoNode,
  out: Array<CollectedRun>,
  ctx: ParseContext,
  href?: string,
  anchor?: string,
  // §20.4.2.3 — out-param threaded to parseRun: the anchored drawings the
  // paragraph's runs carry, which are blocks of their own rather than glyphs.
  anchored?: Array<BodyElement>,
  // §17.5.2.28 — the run properties a `w:sdt` lends its contents, under
  // whatever each run states for itself.
  sdtRunProps?: RunProperties,
): void {
  for (const child of poChildren(container)) {
    if (poIs(child, 'w:pPr')) continue;
    // §17.13.4.3/4 — comment range bounds (siblings of w:r). Track the open set
    // so runs in between carry commentRangeRefs (the highlighted span).
    if (poIs(child, 'w:commentRangeStart')) {
      const id = poAttr(child, 'id');
      if (id !== undefined) ctx.openCommentRanges?.add(id);
      continue;
    }
    if (poIs(child, 'w:commentRangeEnd')) {
      const id = poAttr(child, 'id');
      if (id !== undefined) ctx.openCommentRanges?.delete(id);
      continue;
    }
    if (poIs(child, 'w:r')) {
      const parsed = parseRun(child, ctx, anchored);
      const ranges =
        ctx.openCommentRanges && ctx.openCommentRanges.size > 0
          ? [...ctx.openCommentRanges]
          : undefined;
      // A run cut at its breaks is several, each in the link, the comment and
      // the control the whole one is in. A field's run is never cut, so the
      // field's markers ride on the only one.
      for (const own of parsed.runs) {
        const run =
          href !== undefined || anchor !== undefined || ranges !== undefined || sdtRunProps
            ? {
                ...own,
                ...(sdtRunProps ? { properties: { ...sdtRunProps, ...own.properties } } : {}),
                ...(href !== undefined ? { href } : {}),
                ...(anchor !== undefined ? { anchor } : {}),
                ...(ranges !== undefined ? { commentRangeRefs: ranges } : {}),
              }
            : own;
        out.push({
          run,
          ...(parsed.fldChar ? { fldChar: parsed.fldChar } : {}),
          ...(parsed.instrText !== undefined ? { instrText: parsed.instrText } : {}),
          ...(parsed.checkBox !== undefined ? { checkBox: parsed.checkBox } : {}),
          ...(parsed.fieldLocked === true ? { fieldLocked: true } : {}),
        });
      }
      continue;
    }
    // OfficeMath: an inline equation (m:oMath) or a display paragraph
    // (m:oMathPara, holding one or more m:oMath) → math runs.
    const formulas = parseMathRuns(child, mathRunProperties);
    if (formulas.length > 0) {
      out.push(...formulas.map((run) => ({ run })));
      continue;
    }
    const tag = elementTag(child);
    if (tag === 'w:fldSimple') {
      // §17.16.19 — the instruction is an attribute, the children are the
      // cached result. A page field collapses to one field run; anything else
      // keeps its cached runs (the old unwrap behavior).
      const field = pageFieldCode(poAttr(child, 'instr'));
      if (field) {
        const inner: Array<CollectedRun> = [];
        collectRuns(child, inner, ctx, href, anchor, anchored, sdtRunProps);
        const locked = onAttr(poAttr(child, 'fldLock'));
        out.push({ run: synthesizeFieldRun(applyFieldFsm(inner), field, {}, locked, href) });
        continue;
      }
      collectRuns(child, out, ctx, href, anchor, anchored, sdtRunProps);
      continue;
    }
    if (tag === 'w:dir' || tag === 'w:bdo') {
      const inner: Array<CollectedRun> = [];
      collectRuns(child, inner, ctx, href, anchor, anchored, sdtRunProps);
      out.push(...withBidiElement(tag, poAttr(child, 'val'), inner));
      continue;
    }
    if (tag && RUN_CONTAINER_TAGS.has(tag)) {
      // A hyperlink container stamps its target onto every run inside (nested
      // containers inherit the outer link): @r:id resolves to an external URL,
      // @w:anchor names a bookmark in this document (§17.16.22).
      let childHref = href;
      let childAnchor = anchor;
      if (tag === 'w:hyperlink') {
        const rId = poAttr(child, 'id');
        const resolved = rId ? ctx.resolveHyperlink?.(rId) : undefined;
        if (resolved !== undefined) {
          childHref = resolved;
        } else {
          const bookmark = poAttr(child, 'anchor');
          if (bookmark !== undefined && bookmark !== '') childAnchor = bookmark;
        }
      }
      // §17.5.2.28 — a content control lends its `w:sdtPr/w:rPr` to what it
      // holds. fdo78469.docx's cover date is a Date control whose only white
      // is stated there, and we drew it in the body colour on a dark red cell.
      const childProps =
        tag === 'w:sdt' ? (sdtRunProperties(child, ctx.themeFonts) ?? sdtRunProps) : sdtRunProps;
      collectRuns(child, out, ctx, childHref, childAnchor, anchored, childProps);
    }
  }
}

/** What the `w:rPr` of an `m:r` states. */
function mathRunProperties(r: PoNode): RunProperties {
  const rPr = poChildren(r).find((c) => poIs(c, 'w:rPr'));
  return rPr ? parseRunProperties(poElementToFlat(rPr)) : {};
}

/** A `w:r`'s own properties. */
function runPropertiesOf(r: PoNode, ctx: ParseContext): RunProperties {
  const rPr = poChildren(r).find((c) => poIs(c, 'w:rPr'));
  return parseRunProperties(rPr ? poElementToFlat(rPr) : undefined, ctx.themeFonts);
}

/** Whether a run read in `ctx` is hidden text (see `ParseContext.isHiddenRun`). */
function isHiddenRun(run: RunProperties, ctx: ParseContext): boolean {
  return ctx.isHiddenRun?.(run, ctx.paragraph ?? {}) ?? run.hidden === true;
}

/** A drawing as a block whose run is hidden (§17.3.2.41): the block, marked so. */
function hiddenBlock(el: BodyElement): BodyElement {
  switch (el.kind) {
    case 'image':
      return { ...el, image: { ...el.image, hidden: true } };
    case 'shape':
      return { ...el, shape: { ...el.shape, hidden: true } };
    case 'chart':
      return { ...el, chart: { ...el.chart, hidden: true } };
    default:
      return el;
  }
}

/**
 * `w:dir` and `w:bdo`, an embedding and an override a .docx writes as elements
 * around runs, `@w:val` `rtl` or `ltr`: the runs they hold, between the
 * character each stands for (RLE or LRE, RLO or LRO) and a PDF, each in the
 * properties of the run it stands next to, so that it keeps that run's
 * direction (see `Run.bidiElement`). Their runs went unread, and
 * tdf119143.docx lost the half of its paragraph a `w:dir` holds. Word for Mac
 * sets each as the characters typed (our probe emb3, 21.12).
 *
 * @param tag   The element.
 * @param val   Its `@w:val`.
 * @param inner The runs it holds.
 * @returns The runs, between the element's characters where its `@w:val` is one.
 */
function withBidiElement(
  tag: 'w:dir' | 'w:bdo',
  val: string | undefined,
  inner: ReadonlyArray<CollectedRun>,
): ReadonlyArray<CollectedRun> {
  if ((val !== 'rtl' && val !== 'ltr') || inner.length === 0) return inner;
  const rtl = val === 'rtl';
  const opening = tag === 'w:dir' ? (rtl ? 0x202b : 0x202a) : rtl ? 0x202e : 0x202d;
  const control = (next: Run, cp: number): CollectedRun => ({
    run: { text: String.fromCharCode(cp), properties: next.properties, bidiElement: true },
  });
  return [
    control(inner[0]!.run, opening),
    ...inner,
    control(inner[inner.length - 1]!.run, POP_DIRECTIONAL_FORMATTING),
  ];
}

/** U+202C POP DIRECTIONAL FORMATTING, which closes an embedding or an override. */
const POP_DIRECTIONAL_FORMATTING = 0x202c;

/**
 * §17.5.2.28 `w:sdt/w:sdtPr/w:rPr` — the run properties a content control
 * lends what it holds, when it states any.
 *
 * @param sdt The `w:sdt` element.
 * @returns The properties, or `undefined` when the control states none.
 */
export function sdtRunProperties(sdt: PoNode, themeFonts?: ThemeFonts): RunProperties | undefined {
  const sdtPr = poChildren(sdt).find((c) => poIs(c, 'w:sdtPr'));
  const rPr = sdtPr ? poChildren(sdtPr).find((c) => poIs(c, 'w:rPr')) : undefined;
  if (!rPr) return undefined;
  const props = parseRunProperties(poElementToFlat(rPr), themeFonts);
  return Object.keys(props).length > 0 ? props : undefined;
}

// §17.3.3.30 — the Unicode a `w:sym` stands for: `@w:char` is the code in
// the font's own encoding, read through the symbol fonts' tables (see
// `symbolFontChar`), so that what the face draws reaches the page in any font.
function symbolChar(font: string | undefined, char: string | undefined): string {
  const cp = char !== undefined ? Number.parseInt(char, 16) : Number.NaN;
  if (!Number.isFinite(cp) || cp <= 0 || cp > 0x10ffff) return '';
  return symbolFontChar(font, cp);
}

// §17.3.3.29 — the character a `w:softHyphen` reads as, and one typed in `w:t` is.
const SOFT_HYPHEN = '\u00AD';

/**
 * What a shape or a chart lifted out of a line keeps of its paragraph. The space
 * around the paragraph is the paragraph's, and stands once. The side its line
 * goes to is the drawing's too: fdo77727.docx centres a WordArt that a page break
 * follows in its line, and it stood at the left margin.
 *
 * @param paragraph The paragraph's own properties.
 * @returns The properties of the block the drawing becomes.
 */
function inLineProperties(paragraph: ParagraphProperties | undefined): ParagraphProperties {
  const side = paragraph?.alignment;
  return {
    spacingBefore: pt(0),
    spacingAfter: pt(0),
    spacingLine: pt(12),
    spacingLineRule: 'auto',
    ...(side === 'center' || (side === 'right' && paragraph?.bidi !== true)
      ? { alignment: side }
      : {}),
  };
}

/**
 * A paragraph's drawings and the paragraph. One lifted out of its line stands
 * above it, so the page the paragraph opens is opened by the drawing: left
 * behind, it was drawn at the foot of the page before (wart14 6).
 *
 * @param drawings  The paragraph's drawings, floats and lifted ones, in order.
 * @param paragraph The paragraph as read.
 * @returns The blocks, in order.
 */
function openingThePage(
  drawings: ReadonlyArray<BodyElement>,
  paragraph: Paragraph,
): ReadonlyArray<BodyElement> {
  const own: BodyElement = { kind: 'paragraph', paragraph };
  if (paragraph.properties.pageBreakBefore !== true) return [...drawings, own];
  const opens = <T extends { readonly paragraphProperties: ParagraphProperties }>(block: T): T => ({
    ...block,
    paragraphProperties: { ...block.paragraphProperties, pageBreakBefore: true },
  });
  const first = drawings.findIndex(
    (d) => (d.kind === 'shape' && !d.shape.float) || (d.kind === 'chart' && !d.chart.float),
  );
  if (first < 0) return [...drawings, own];
  return [
    ...drawings.map((d, i) => {
      if (i !== first) return d;
      if (d.kind === 'shape') return { ...d, shape: opens(d.shape) };
      return d.kind === 'chart' ? { ...d, chart: opens(d.chart) } : d;
    }),
    {
      kind: 'paragraph',
      paragraph: { ...paragraph, properties: { ...paragraph.properties, pageBreakBefore: false } },
    },
  ];
}

function parseRun(
  r: PoNode,
  ctx: ParseContext,
  // §20.4.2.3 — out-param: the ANCHORED drawings this run carries. They are not
  // part of the line at all; the caller emits them as blocks of their own.
  anchored?: Array<BodyElement>,
): {
  runs: ReadonlyArray<Run>;
  fldChar?: 'begin' | 'separate' | 'end';
  instrText?: string;
  checkBox?: FormCheckBox;
  fieldLocked?: true;
} {
  const properties = runPropertiesOf(r, ctx);
  const children = expandMcChildren(poChildren(r));
  // The blocks of a drawing that leaves the run, hidden where the run is.
  const blocksOf = (
    content: DrawingContent,
    own: ParagraphProperties = {},
  ): ReadonlyArray<BodyElement> => {
    const blocks = blocksForDrawing(content, own, ctx) ?? [];
    return blocks.length > 0 && isHiddenRun(properties, ctx) ? blocks.map(hiddenBlock) : blocks;
  };
  // §17.3.3.1 — a page or column break happens WHERE IT STANDS in the run: what
  // comes before it ends its line there, what comes after starts the next page
  // or column. Read as a flag on the whole run, "Latin", a page break and
  // "Second" in one `w:r` set both words on the first page and the break after
  // the paragraph. So the run is cut at each such break into runs of the same
  // properties, the break a run of its own, the way Word itself writes one. A
  // field's run is read whole: what it holds belongs to the field.
  const cuts = !children.some((c) => poIs(c, 'w:fldChar') || poIs(c, 'w:instrText'));
  const runs: Array<Run> = [];
  let text = '';
  let pageBreak = false;
  let columnBreak = false;
  let clearBreak: Run['clearBreak'];
  let inlineImage: InlineImage | undefined;
  let liftedDrawing = false;
  let fldChar: 'begin' | 'separate' | 'end' | undefined;
  let instrText: string | undefined;
  let checkBox: FormCheckBox | undefined;
  let fieldLocked = false;
  let footnoteRef: string | undefined;
  let endnoteRef: string | undefined;
  let customMark = false;
  let commentRef: string | undefined;
  let noteNumber = false;
  let noteSeparator: NoteSeparatorKind | undefined;
  let symbolsRead = false;
  // A U+00AD typed in `w:t` (see `Run.literalSoftHyphen`): the run is cut around it.
  let literalSoftHyphen = false;
  // The face a `w:sym` of an ordinary face is drawn in: the run is cut around it.
  let symbolFace: string | undefined;
  // The symbol face a `w:sym` read as Unicode is drawn in (see `Run.symbolFont`).
  let symbolFont: string | undefined;
  // A `w:sym`'s text and the code it was read from (see `Run.writtenAs`).
  let symbolText: string | undefined;
  let symbolCode: string | undefined;
  // The run read since the last cut, ended: kept when it holds anything, or
  // when it is all the run there is.
  const cut = (last: boolean): void => {
    const holds =
      text !== '' ||
      inlineImage !== undefined ||
      liftedDrawing ||
      pageBreak ||
      columnBreak ||
      footnoteRef !== undefined ||
      endnoteRef !== undefined ||
      commentRef !== undefined ||
      noteNumber ||
      noteSeparator !== undefined;
    if (holds || (last && runs.length === 0)) {
      runs.push({
        text,
        properties:
          symbolFace === undefined
            ? properties
            : {
                ...properties,
                fontFamily: {
                  ascii: symbolFace,
                  hAnsi: symbolFace,
                  eastAsia: symbolFace,
                  cs: symbolFace,
                },
              },
        ...(inlineImage ? { inlineImage } : {}),
        ...(liftedDrawing ? { liftedDrawing: true } : {}),
        ...(pageBreak ? { pageBreak: true } : {}),
        ...(columnBreak ? { columnBreak: true } : {}),
        ...(clearBreak !== undefined ? { clearBreak } : {}),
        ...(footnoteRef !== undefined ? { footnoteRef } : {}),
        ...(endnoteRef !== undefined ? { endnoteRef } : {}),
        ...(customMark && (footnoteRef ?? endnoteRef) !== undefined ? { customMark: true } : {}),
        ...(commentRef !== undefined ? { commentRef } : {}),
        ...(noteNumber ? { noteNumber: true } : {}),
        ...(noteSeparator !== undefined ? { noteSeparator } : {}),
        ...(symbolsRead && text !== '' ? { symbolsRead: true } : {}),
        ...(symbolFont !== undefined && text !== '' ? { symbolFont } : {}),
        ...(symbolCode !== undefined && text === symbolText ? { writtenAs: symbolCode } : {}),
        ...(literalSoftHyphen && text !== '' ? { literalSoftHyphen: true } : {}),
      });
    }
    text = '';
    pageBreak = false;
    columnBreak = false;
    clearBreak = undefined;
    inlineImage = undefined;
    liftedDrawing = false;
    footnoteRef = undefined;
    endnoteRef = undefined;
    customMark = false;
    commentRef = undefined;
    noteNumber = false;
    noteSeparator = undefined;
    symbolsRead = false;
    literalSoftHyphen = false;
    symbolFace = undefined;
    symbolFont = undefined;
    symbolText = undefined;
    symbolCode = undefined;
  };
  for (const child of children) {
    if (poIs(child, 'w:rPr')) continue;
    if (poIs(child, 'w:fldChar')) {
      const t = poAttr(child, 'fldCharType');
      if (t === 'begin' || t === 'separate' || t === 'end') fldChar = t;
      // §17.16.32 `w:ffData/w:checkBox` — a form checkbox's state rides on the
      // field's OPENING character, not on its (absent) result.
      if (t === 'begin') checkBox = fieldCheckBoxState(child);
      if (t === 'begin') fieldLocked = onAttr(poAttr(child, 'fldLock'));
      continue;
    }
    if (poIs(child, 'w:instrText')) {
      instrText = (instrText ?? '') + poText(child);
      continue;
    }
    // §17.11.14 — a reference whose custom mark follows prints that mark, the
    // run's text, and not a number.
    if (poIs(child, 'w:footnoteReference')) {
      const id = poAttr(child, 'id');
      if (id !== undefined) footnoteRef = id;
      customMark = onAttr(poAttr(child, 'customMarkFollows'));
      continue;
    }
    if (poIs(child, 'w:endnoteReference')) {
      const id = poAttr(child, 'id');
      if (id !== undefined) endnoteRef = id;
      customMark = onAttr(poAttr(child, 'customMarkFollows'));
      continue;
    }
    if (poIs(child, 'w:commentReference')) {
      const id = poAttr(child, 'id');
      if (id !== undefined) commentRef = id;
      continue;
    }
    if (poIs(child, 'w:footnoteRef') || poIs(child, 'w:endnoteRef')) {
      noteNumber = true;
      continue;
    }
    // §17.11.23 / §17.11.1 — the rule over a notes band, which only a
    // separator note holds.
    if (poIs(child, 'w:separator')) {
      noteSeparator = 'separator';
      continue;
    }
    if (poIs(child, 'w:continuationSeparator')) {
      noteSeparator = 'continuationSeparator';
      continue;
    }
    if (poIs(child, 'w:t')) {
      // §17.3.3.29 — a U+00AD typed in the text is not the optional hyphen a
      // `w:softHyphen` is, though it reads as the same character: Word draws it
      // and never breaks at it (our probe shy1, 17.12). A run of its own,
      // marked (`Run.literalSoftHyphen`); a field's run is read whole.
      const read = poText(child);
      if (cuts && read.includes(SOFT_HYPHEN)) {
        read.split(SOFT_HYPHEN).forEach((part, i) => {
          if (i > 0) {
            cut(false);
            text = SOFT_HYPHEN;
            literalSoftHyphen = true;
            cut(false);
          }
          text += part;
        });
      } else text += read;
    } else if (poIs(child, 'w:tab')) {
      text += '\t';
    } else if (poIs(child, 'w:ptab')) {
      // §17.3.3.15 — an absolute position tab is a tab: what makes it absolute
      // is where it goes, and parseParagraph collects that from the same run.
      text += '\t';
    } else if (poIs(child, 'w:br')) {
      // §17.3.3.1 — `page` forces a page break, `column` sends what follows to
      // the next column; either way the line ends here, and any other break
      // type (textWrapping/none) is a soft line break within the text flow.
      const breakType = poAttr(child, 'type');
      const clear = breakType === 'page' || breakType === 'column' ? '' : poAttr(child, 'clear');
      const clears = clear === 'left' || clear === 'right' || clear === 'all';
      const forced = cuts && (breakType === 'page' || breakType === 'column' || clears);
      if (forced) cut(false);
      if (breakType === 'page') pageBreak = true;
      else {
        if (breakType === 'column') columnBreak = true;
        if (cuts && clears) clearBreak = clear;
        text += '\n';
      }
      if (forced) cut(false);
    } else if (poIs(child, 'w:cr')) {
      // §17.3.3.4 — a carriage return ends the line like a `w:br` of type
      // textWrapping does. Read as nothing, "P11", a `w:cr` and the next
      // words ran together; Word and LibreOffice break the line there, and
      // one at a paragraph's end leaves the empty line a `w:br` leaves.
      text += '\n';
    } else if (poIs(child, 'w:sym')) {
      // §17.3.3.30 — a character from a SYMBOL font, named by the font and the
      // code point it sits at there (usually in the private-use area). Read
      // nowhere, fdo78384.docx's one arrow left a blank page. What reaches the
      // page is the Unicode character it stands for, which any font may have.
      // Read here in its own font, whatever the run names (see `symbolsRead`),
      // as a run of its own: the run's text is read in the run's fonts. In an
      // ordinary face Word draws the code as that face's character, in the
      // face (our probe wsym2, 16.12), and a symbol face's missing glyph, or
      // a glyph no character stands for, in that face too. After a note's
      // reference it is the reference's own mark (`w:customMarkFollows`,
      // tdf129912), not cut off.
      const font = poAttr(child, 'font')?.trim();
      const symbol = symbolChar(font, poAttr(child, 'char'));
      const mark = footnoteRef !== undefined || endnoteRef !== undefined;
      if (symbol !== '') {
        if (!mark) cut(false);
        text += symbol;
        symbolsRead = true;
        const code = Number.parseInt(poAttr(child, 'char') ?? '', 16);
        if ([...symbol].length === 1) {
          symbolText = symbol;
          symbolCode = String.fromCodePoint(code);
        }
        if (font !== undefined && font !== '' && (!isSymbolFace(font) || symbolOwnGlyph(symbol)))
          symbolFace = font;
        else if (font !== undefined && font !== '') symbolFont = font;
        if (!mark) cut(false);
      }
    } else if (poIs(child, 'w:noBreakHyphen')) {
      text += '‑';
    } else if (poIs(child, 'w:softHyphen')) {
      text += SOFT_HYPHEN;
    } else if (poIs(child, 'w:drawing')) {
      // Only pictures render inline in M5; a wps shape in a mixed run is
      // dropped (its text is preserved). Colour is irrelevant for pictures,
      // so this deliberately does NOT take ctx.resolveColor (byte-parity with
      // the pre-context code; revisit if inline shapes ever render).
      // A shape here is drawn, not skipped, so it gets the same parsers a lone
      // drawing does: its own theme colours, its text box, its pictures.
      // chart-size.docx anchors a text box beside a run of text and we drew the
      // empty frame — its "Before.", its chart and its "After." all gone.
      const content = drawingOf(child, (children) => parseBodyElements(children, ctx), ctx);
      // §20.4.2.3 — an ANCHORED drawing is not in the line: it hangs off the
      // paragraph at a position of its own, and the text flows past it. Read as
      // an inline picture it split the line it sat in — anchor-position.docx
      // put its picture between the "A" and the "B" where every other reader
      // sets "AB" beside it.
      if (content?.float && anchored) {
        anchored.push(...blocksOf(content));
      } else if (
        (content?.kind === 'chart' || content?.kind === 'shape' || content?.kind === 'diagram') &&
        anchored
      ) {
        // A chart, a drawn shape or a SmartArt diagram in a line of text leaves
        // the run and becomes a block ahead of the paragraph: a run carries
        // pictures and nothing else. The run keeps its place, and the page's
        // lines take it back there (`bodyInLines`). fdo82492.docx sets an
        // ellipse beside its title, chart-dupe.docx a chart beside a space and
        // strict.docx a diagram beside "And this is a smart-art:".
        const lifted = blocksOf(content, inLineProperties(ctx.paragraph));
        if (lifted.length > 0) {
          // A run of its own, as a picture's is: the words of one `w:r` stand
          // on either side of it.
          if (cuts) cut(false);
          anchored.push(...lifted);
          liftedDrawing = true;
          if (cuts) cut(false);
        }
      } else if (content && content.kind === 'image') {
        const resource = ctx.resolveImage?.(content.imageId);
        // A run of its own: a run that carries a picture draws nothing else,
        // so the words beside it in one `w:r`, or a second picture, were lost.
        if (cuts) cut(false);
        inlineImage = inlineImageOf(content, resource);
        if (cuts) cut(false);
      }
    } else if (poIs(child, 'w:pict') || poIs(child, 'w:object')) {
      // §14 legacy VML picture (and OLE-object image previews). Modern
      // <w:drawing> wins under MC resolution, so this fires only for pure-VML
      // content — common in headers and older files. Unlike a DrawingML blip,
      // a VML image is materialised only when its part actually resolves to
      // bytes: a dangling <v:imagedata r:id> (the referenced media stripped
      // from the package, as some corpus files have) carries nothing to render,
      // so we skip the phantom rather than emit an empty picture.
      const content = parseVmlPicture(
        child,
        (children) => parseBodyElements(children, ctx),
        ctx.vmlTypes,
        ctx.resolveImage,
      );
      if (content?.float && anchored) {
        // §14.1.2 — a POSITIONED VML drawing hangs off the paragraph, picture
        // or shape alike: drawinglayer-pic-pos.docx sets its photo two inches
        // down the page and we drew it in the line.
        anchored.push(...blocksOf(content));
      } else if (content && content.kind === 'image') {
        const resource = ctx.resolveImage?.(content.imageId);
        if (resource) {
          if (cuts) cut(false);
          inlineImage = inlineImageOf(content, resource);
          if (cuts) cut(false);
        }
      } else if (content && anchored) {
        // §14.1.2 — a drawn VML shape in a run of text: a block of its own,
        // the way an anchored drawing is. drawinglayer-pic-pos.docx frames its
        // title in one beside the paragraph's text.
        const lifted = blocksOf(content, inLineProperties(ctx.paragraph));
        if (lifted.length > 0) {
          // A run of its own, as a picture's is: the words of one `w:r` stand
          // on either side of it.
          if (cuts) cut(false);
          anchored.push(...lifted);
          liftedDrawing = true;
          if (cuts) cut(false);
        }
      }
    }
  }
  cut(true);
  return {
    runs,
    ...(fldChar ? { fldChar } : {}),
    ...(instrText !== undefined ? { instrText } : {}),
    ...(checkBox !== undefined ? { checkBox } : {}),
    ...(fieldLocked ? { fieldLocked } : {}),
  };
}

/**
 * §17.16.32 `w:fldChar/w:ffData/w:checkBox` — whether a form checkbox is
 * ticked: its current `w:checked` if it states one, else the `w:default` it was
 * created with, else clear; and its `w:size` in half points, where it states
 * one rather than `w:sizeAuto`.
 *
 * @param fldChar The field's `w:fldChar` (only a `begin` carries `w:ffData`).
 * @returns The state, or undefined when this is not a checkbox field.
 */
function fieldCheckBoxState(fldChar: PoNode): FormCheckBox | undefined {
  const ffData = poChildren(fldChar).find((c) => poIs(c, 'w:ffData'));
  const box = ffData ? poChildren(ffData).find((c) => poIs(c, 'w:checkBox')) : undefined;
  if (!box) return undefined;
  const flag = (name: string): boolean | undefined => {
    const el = poChildren(box).find((c) => poIs(c, name));
    if (!el) return undefined;
    const val = poAttr(el, 'val');
    return val === undefined || val === '' || (val !== '0' && val !== 'false');
  };
  const checked = flag('w:checked') ?? flag('w:default') ?? false;
  const size = poChildren(box).find((c) => poIs(c, 'w:size'));
  const halfPoints = size ? Number(poAttr(size, 'val')) : NaN;
  return halfPoints > 0 ? { checked, sizePt: pt(halfPoints / 2) } : { checked };
}

function elementTag(node: PoNode): string | undefined {
  for (const key of Object.keys(node)) {
    if (key !== ':@' && key !== '#text') return key;
  }
  return undefined;
}

/**
 * Parse `footnotes.xml` / `endnotes.xml` (§17.11) into note content by id. The
 * separator / continuationSeparator / continuationNotice stubs (negative ids or
 * an explicit `w:type`) are skipped — the layout draws its own separator.
 *
 * @param notesXml The raw notes-part bytes.
 * @param rootTag  The part's root element (`w:footnotes` or `w:endnotes`).
 * @param noteTag  The per-note element (`w:footnote` or `w:endnote`).
 * @param ctx      The document-wide parse context.
 * @returns A map from note id to its body content.
 */
export function parseNotes(
  notesXml: Uint8Array,
  rootTag: 'w:footnotes' | 'w:endnotes',
  noteTag: 'w:footnote' | 'w:endnote',
  ctx: ParseContext = DEFAULT_PARSE_CONTEXT,
): Map<string, Array<BodyElement>> {
  const root = poFindByPath(parseTextPart(notesXml), [rootTag]);
  const out = new Map<string, Array<BodyElement>>();
  if (!root) return out;
  const partCtx = inPart(ctx, poChildren(root));
  for (const note of poChildren(root)) {
    if (!poIs(note, noteTag)) continue;
    const type = poAttr(note, 'type');
    if (type !== undefined && type !== 'normal') continue;
    const id = poAttr(note, 'id');
    if (id === undefined) continue;
    out.set(id, parseBodyElements(poChildren(note), partCtx));
  }
  return out;
}

// §17.11.11 — Word's own separators, the ones it draws when the settings name
// none: a paragraph of the document's default font, single-spaced and with no
// space before or after it, holding the rule. Measured in Word for Mac: over
// Normal at 1.5 lines and 10 pt after, the band still opened one 12.65 pt line
// of Arial 11 above its notes.
const BUILT_IN_SEPARATOR_PPR =
  '<w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/></w:pPr>';

/**
 * The separator paragraphs of a notes part (§17.11.11): the separator and the
 * continuation separator, each the content of the special note the settings
 * name for it (`w:footnotePr/w:footnote`), else Word's own. Word reads a note
 * typed `separator` only when the settings list its id: measured in Word for
 * Mac, an empty separator note drew no rule and one of 24 pt stood 27.6 pt
 * tall, and the same notes with no settings drew the built-in 12.65 pt line.
 *
 * @param notesXml   The raw notes-part bytes, when the package has the part.
 * @param rootTag    The part's root element.
 * @param noteTag    The per-note element.
 * @param specialIds The special note ids the settings name.
 * @param ctx        The parse context of the notes part.
 * @returns Both separators by kind, as unresolved body content.
 */
export function parseNoteSeparators(
  notesXml: Uint8Array | undefined,
  rootTag: 'w:footnotes' | 'w:endnotes',
  noteTag: 'w:footnote' | 'w:endnote',
  specialIds: ReadonlyArray<string> | undefined,
  ctx: ParseContext = DEFAULT_PARSE_CONTEXT,
): Map<NoteSeparatorKind, Array<BodyElement>> {
  const out = new Map<NoteSeparatorKind, Array<BodyElement>>();
  const root =
    notesXml && specialIds && specialIds.length > 0
      ? poFindByPath(parseTextPart(notesXml), [rootTag])
      : undefined;
  for (const note of root ? poChildren(root) : []) {
    if (!poIs(note, noteTag)) continue;
    const type = poAttr(note, 'type');
    const id = poAttr(note, 'id');
    if (type !== 'separator' && type !== 'continuationSeparator') continue;
    if (id === undefined || !specialIds?.includes(id) || out.has(type)) continue;
    out.set(type, parseBodyElements(poChildren(note), ctx));
  }
  for (const kind of ['separator', 'continuationSeparator'] as const) {
    if (out.has(kind)) continue;
    const xml = `<w:p>${BUILT_IN_SEPARATOR_PPR}<w:r><w:${kind}/></w:r></w:p>`;
    out.set(kind, parseBodyElements(parser.parse(xml) as Array<PoNode>, ctx));
  }
  return out;
}

// §17.13.4 — comments.xml. Like parseNotes, but a comment carries author/date
// attribution alongside its block content, so it returns a richer Comment
// (parseNotes keeps content only). Comments have no separator/stub convention.
// Alongside the comments, capture each comment's last-paragraph w14:paraId —
// the key Microsoft's commentsExtended (w15) threads link on (CM4).
function parseCommentsRaw(
  commentsXml: Uint8Array,
  ctx: ParseContext,
): { comments: Map<string, Comment>; paraIds: Map<string, string> } {
  const root = poFindByPath(parseTextPart(commentsXml), ['w:comments']);
  const comments = new Map<string, Comment>();
  const paraIds = new Map<string, string>();
  if (!root) return { comments, paraIds };
  for (const c of poChildren(root)) {
    if (!poIs(c, 'w:comment')) continue;
    const id = poAttr(c, 'id');
    if (id === undefined) continue;
    const author = poAttr(c, 'author');
    const initials = poAttr(c, 'initials');
    const date = poAttr(c, 'date');
    comments.set(id, {
      content: parseBodyElements(poChildren(c), ctx),
      ...(author !== undefined ? { author } : {}),
      ...(initials !== undefined ? { initials } : {}),
      ...(date !== undefined ? { date } : {}),
    });
    // The thread key is the last paragraph's paraId (Word writes it on every
    // comment paragraph; commentsExtended references the final one).
    let paraId: string | undefined;
    for (const child of poChildren(c)) {
      if (!poIs(child, 'w:p')) continue;
      const pid = poAttrLocal(child, 'paraId');
      if (pid !== undefined) paraId = pid;
    }
    if (paraId !== undefined) paraIds.set(id, paraId);
  }
  return { comments, paraIds };
}

/**
 * Parse `word/comments.xml` (§17.13.4) into {@link Comment}s by id, each with its
 * block content and author/initials/date attribution. Thread metadata is added
 * separately by {@link parseCommentThreads}.
 *
 * @param commentsXml The raw `comments.xml` bytes.
 * @param ctx         The document-wide parse context.
 * @returns A map from comment id to the parsed comment.
 */
export function parseComments(
  commentsXml: Uint8Array,
  ctx: ParseContext = DEFAULT_PARSE_CONTEXT,
): Map<string, Comment> {
  return parseCommentsRaw(commentsXml, ctx).comments;
}

/** A commentsExtended entry, keyed by the comment's last-paragraph w14:paraId. */
export interface CommentExtension {
  /** The parent comment's paraId — present when this comment is a reply. */
  readonly paraIdParent?: string;
  /** w15:done — the thread is resolved. */
  readonly done: boolean;
}

/**
 * Parse `word/commentsExtended.xml` (Microsoft w15 `commentsEx`) — a flat list
 * of `commentEx`, each keyed by a comment's `paraId`: `paraIdParent` links a
 * reply to its parent, `done` flags a resolved thread. Prefix-agnostic (w15 by
 * convention).
 *
 * @param xml The raw `commentsExtended.xml` bytes.
 * @returns A map from `paraId` to its {@link CommentExtension}.
 */
export function parseCommentsExtended(xml: Uint8Array): Map<string, CommentExtension> {
  const tree = parser.parse(resolveInternalEntities(decoder.decode(xml))) as Array<PoNode>;
  const out = new Map<string, CommentExtension>();
  const root = tree.find((n) => poIsLocal(n, 'commentsEx'));
  if (!root) return out;
  for (const ex of poChildren(root)) {
    if (!poIsLocal(ex, 'commentEx')) continue;
    const paraId = poAttrLocal(ex, 'paraId');
    if (paraId === undefined) continue;
    const paraIdParent = poAttrLocal(ex, 'paraIdParent');
    const done = poAttrLocal(ex, 'done');
    out.set(paraId, {
      ...(paraIdParent !== undefined ? { paraIdParent } : {}),
      done: done === '1' || done === 'true',
    });
  }
  return out;
}

// Fold commentsExtended thread links onto the comments: a reply gains parentId
// (the comment owning its paraIdParent), a resolved thread gains done.
function linkCommentThreads(
  comments: Map<string, Comment>,
  paraIdByComment: Map<string, string>,
  ext: Map<string, CommentExtension>,
): Map<string, Comment> {
  if (ext.size === 0) return comments;
  const commentByParaId = new Map<string, string>();
  for (const [id, pid] of paraIdByComment) commentByParaId.set(pid, id);
  const out = new Map<string, Comment>();
  for (const [id, c] of comments) {
    const pid = paraIdByComment.get(id);
    const e = pid !== undefined ? ext.get(pid) : undefined;
    if (!e) {
      out.set(id, c);
      continue;
    }
    const parentId = e.paraIdParent !== undefined ? commentByParaId.get(e.paraIdParent) : undefined;
    out.set(id, {
      ...c,
      ...(parentId !== undefined ? { parentId } : {}),
      ...(e.done ? { done: true } : {}),
    });
  }
  return out;
}

/**
 * Read comments with their thread metadata: `comments.xml` for content /
 * attribution plus the optional `commentsExtended.xml` for reply links and
 * resolved flags (CM4). A reply gains `parentId`, a resolved thread gains `done`.
 *
 * @param commentsXml         The raw `comments.xml` bytes.
 * @param commentsExtendedXml The raw `commentsExtended.xml` bytes, or `undefined`.
 * @param ctx                 The document-wide parse context.
 * @returns A map from comment id to the parsed, thread-linked comment.
 */
export function parseCommentThreads(
  commentsXml: Uint8Array,
  commentsExtendedXml: Uint8Array | undefined,
  ctx: ParseContext = DEFAULT_PARSE_CONTEXT,
): Map<string, Comment> {
  const { comments, paraIds } = parseCommentsRaw(commentsXml, ctx);
  if (!commentsExtendedXml) return comments;
  return linkCommentThreads(comments, paraIds, parseCommentsExtended(commentsExtendedXml));
}

/**
 * Parse `word/people.xml` (Microsoft w15) — maps an author display name to a
 * presence identity (`w15:presenceInfo/@w15:userId`, usually an email), used to
 * enrich a comment's `authorId`. Prefix-agnostic.
 *
 * @param xml The raw `people.xml` bytes.
 * @returns A map from author name to userId.
 */
export function parsePeople(xml: Uint8Array): Map<string, string> {
  const tree = parser.parse(resolveInternalEntities(decoder.decode(xml))) as Array<PoNode>;
  const out = new Map<string, string>();
  const root = tree.find((n) => poIsLocal(n, 'people'));
  if (!root) return out;
  for (const person of poChildren(root)) {
    if (!poIsLocal(person, 'person')) continue;
    const author = poAttrLocal(person, 'author');
    if (author === undefined) continue;
    let userId: string | undefined;
    for (const child of poChildren(person)) {
      if (!poIsLocal(child, 'presenceInfo')) continue;
      const uid = poAttrLocal(child, 'userId');
      if (uid !== undefined) userId = uid;
    }
    if (userId !== undefined) out.set(author, userId);
  }
  return out;
}

/**
 * Attach each comment's `authorId` by matching its author name against the
 * {@link parsePeople} map. Comments without a matching author pass through
 * unchanged.
 *
 * @param comments The comments by id.
 * @param people   The author → userId map from `people.xml`.
 * @returns The comments with `authorId` filled in where resolvable.
 */
export function applyAuthorIds(
  comments: Map<string, Comment>,
  people: Map<string, string>,
): Map<string, Comment> {
  if (people.size === 0) return comments;
  const out = new Map<string, Comment>();
  for (const [id, c] of comments) {
    const userId = c.author !== undefined ? people.get(c.author) : undefined;
    out.set(id, userId !== undefined ? { ...c, authorId: userId } : c);
  }
  return out;
}

// §22.9.2.7 ST_OnOff as an attribute: on when it says so, off when absent.
function onAttr(val: string | undefined): boolean {
  return val === '1' || val === 'true' || val === 'on';
}
