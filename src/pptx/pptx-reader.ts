// E-PPTX PX0–PX5 — PresentationML (.pptx) reader: bytes → FlowDoc. A presentation
// is a positioned canvas, which maps cleanly onto the existing IR: each slide is a
// section at the deck's page size, and its shapes become absolutely positioned
// floating elements (Route A, epics.md). PX0 established the seam — sniff, slide
// size from p:sldSz, slide count from p:sldIdLst, one page per slide; the slide's
// shapes (slide-parser) fill each page. This module owns the part graph: it
// resolves each slide's layout → master → theme chain into the placeholder
// cascade (PX2), the deck colour resolver (PX5a) and the inherited background
// (PX5b), all memoized by layout path, plus the per-slide image (PX3a) and chart
// (PX4a) resolvers.

import type {
  BodyElement,
  Chart,
  Paragraph,
  SectionProperties,
  ShapeFill,
} from '@/core/document-model';
import type { DocumentReader, ReadResult } from '@/core/ir/adapters';
import type { FlowDoc } from '@/core/ir/flow';
import type { Loss, Pt, ResourceId } from '@/core/ir';
import type { PoNode } from '@/core/po-helpers';
import type { Relationship } from '@/core/opc';
import type { ChartSurroundings } from '@/core/drawingml/chart-part';
import type { BulletPictures } from '@/core/drawingml/picture-bullet';
import type { TellUndrawn } from '@/core/drawingml/shape-losses';
import type { ThemeFonts } from '@/core/drawingml/theme-parser';
import type { PlaceholderCascade } from '@/pptx/placeholder-cascade';
import type { LinkResolver, SlideJump } from '@/pptx/slide-places';
import type { ResolvedDiagram, SlideContext, ThemeFillStyles } from '@/pptx/slide-parser';

import type { ColorResolver, SchemeAliases } from '@/core/drawingml/colors';

import type { FontRegistry } from '@/core/font';
import type { TextStyleTag } from '@/pptx/powerpoint-text-styles';
import type { ThemeLine } from '@/core/drawingml/theme-line';
import { packageHasPart } from '@/core/bytes';
import { cachedDiagramTree, laidOutDiagramTree } from '@/core/drawingml/diagram/run';
import { chartHostOf } from '@/core/drawingml/chart-parser';
import { chartLosses, unreadChartLoss } from '@/core/drawingml/chart-losses';
import { shapeLosses, tellOnce } from '@/core/drawingml/shape-losses';
import { parseChartPart } from '@/core/drawingml/chart-part';
import { parseChartShapes } from '@/excel/chart-shape-parser';
import { bulletPictures } from '@/core/drawingml/picture-bullet';
import {
  DEFAULT_SCHEME_ALIAS,
  DEFAULT_THEME_PALETTE,
  defaultColorResolver,
  makeColorResolver,
} from '@/core/drawingml/colors';
import {
  parseTheme,
  parseThemeBgFillStyles,
  parseThemeEffectStyles,
  parseThemeFillStyles,
  parseThemeFonts,
  parseThemeLines,
} from '@/core/drawingml/theme-parser';
import { FEATURES, ResourceStore, pt } from '@/core/ir';
import { OpcPackage } from '@/core/opc';
import { loadPptxEmbeddedFonts } from '@/pptx/embedded-fonts';
import { presetTableStyle } from '@/pptx/preset-table-styles';
import { powerPointTextStyle } from '@/pptx/powerpoint-text-styles';
import { parseXml } from '@/core/opc/part-xml';
import { poAttr, poChildren, poFindDescendant, poIntAttr, poIs, poText } from '@/core/po-helpers';
import { inPaintOrder } from '@/pptx/paint-order';
import { SlidePlaces } from '@/pptx/slide-places';
import { parsePh } from '@/pptx/sp-helpers';
import { EMPTY_STYLE_SHEET, resolveBodyStyles } from '@/core/style-cascade';
import { buildPlaceholderCascade, parseLevelStyles } from '@/pptx/placeholder-cascade';
import { normalizeSpid, parseVmlImageRels } from '@/pptx/ole-preview';
import { asBackdrop, parseBackgroundFill, parseSlideShapes } from '@/pptx/slide-parser';
import { backdropElement } from '@/pptx/slide-backdrop';

const EMU_PER_PT = 12700;
// §19.2.1.39 sldSz default — a 4:3 deck (10" × 7.5"); real decks always declare it.
const DEFAULT_CX = 9144000;
const DEFAULT_CY = 6858000;

const decoder = new TextDecoder();
const encoder = new TextEncoder();

// Whether a slide is hidden (p:sld@show="0"). The attribute lives on the slide's
// root element; scan a bounded prefix (the root tag is at the very top) rather
// than parse the whole slide a second time just for this. If the root tag were
// improbably long and fell outside the window we simply render the slide — a
// harmless over-render, never a wrong omission.
function isSlideHidden(data: Uint8Array): boolean {
  const head = decoder.decode(data.subarray(0, 4096));
  const root = head.match(/<p:sld\b[^>]*>/);
  return root ? /\bshow\s*=\s*["']0["']/.test(root[0]) : false;
}

/**
 * The words of a slide's title: the text of its title placeholder (§19.3.1.36
 * `p:ph @type` `title` or `ctrTitle`), its paragraphs on one line; else the
 * slide's own name (§19.3.1.16 `p:cSld @name`), which PowerPoint leaves unset
 * unless someone names the slide.
 *
 * @param slideTree The slide part, parsed.
 * @returns The title, or `undefined` when the slide has neither.
 */
function slideTitleOf(slideTree: ReadonlyArray<PoNode>): string | undefined {
  const sld = slideTree.find((n) => poIs(n, 'p:sld'));
  const cSld = poChildren(sld).find((c) => poIs(c, 'p:cSld'));
  const spTree = poChildren(cSld).find((c) => poIs(c, 'p:spTree'));
  const textOf = (node: PoNode): string =>
    poChildren(node)
      .map((c) => (poIs(c, 'a:t') ? poText(c) : poIs(c, 'a:br') ? ' ' : textOf(c)))
      .join('');
  const find = (nodes: ReadonlyArray<PoNode>): string | undefined => {
    for (const n of nodes) {
      if (poIs(n, 'p:grpSp')) {
        const inGroup = find(poChildren(n));
        if (inGroup !== undefined) return inGroup;
        continue;
      }
      const type = poIs(n, 'p:sp') ? parsePh(n)?.type : undefined;
      if (type !== 'title' && type !== 'ctrTitle') continue;
      const txBody = poChildren(n).find((c) => poIs(c, 'p:txBody'));
      const paragraphs = poChildren(txBody).filter((c) => poIs(c, 'a:p'));
      const text = paragraphs.map(textOf).join(' ').replace(/\s+/gu, ' ').trim();
      if (text !== '') return text;
    }
    return undefined;
  };
  const named = poAttr(cSld, 'name')?.trim();
  return find(poChildren(spTree)) ?? (named ? named : undefined);
}

/**
 * Read a PresentationML (`.pptx`) package into a {@link FlowDoc}: one page per
 * slide at the deck size (`p:sldSz`), each slide's shapes placed as absolutely
 * positioned floating elements. Hidden slides (`p:sld@show="0"`) are omitted (and
 * recorded as a {@link Loss}, mirroring PowerPoint/LibreOffice export). Resolves
 * each slide's layout → master → theme chain into the placeholder cascade, colour
 * resolver and inherited background, plus its images and charts.
 *
 * @param bytes The raw `.pptx` (OPC ZIP) bytes.
 * @returns The {@link FlowDoc} plus the accumulated loss report.
 */
export function readPptx(bytes: Uint8Array): ReadResult<FlowDoc> {
  const losses: Array<Loss> = [];
  const pkg = OpcPackage.open(bytes);
  const presPath = pkg.getMainDocumentPath();
  const tableStyles = makeTableStyleResolver(pkg, presPath);
  const presData = pkg.getPart(presPath);
  const resources = new ResourceStore();
  const charts = new Map<string, Chart>();

  let cx = DEFAULT_CX;
  let cy = DEFAULT_CY;
  // §19.2.1.8 — the deck's own default text style, which is what a plain text
  // box on a slide is written in when it says nothing itself; PowerPoint's own
  // where the deck states none.
  let defaultTextStyle: PoNode | undefined;
  // §19.2.1.13 — the faces the deck brings with it, so it reads the same where
  // none of them are installed.
  let embeddedFonts = new Map<string, FontRegistry>();
  const slideParts: Array<{ path: string; data: Uint8Array }> = [];
  // Every slide of the deck by its number, the hidden ones among them.
  const numbered: Array<string> = [];
  // …and the numbers of those that are shown, counted from the deck's first.
  const numbers: Array<number> = [];
  if (presData) {
    const tree = parseXml(presData);
    const pres = tree.find((n) => poIs(n, 'p:presentation'));
    embeddedFonts = loadPptxEmbeddedFonts(pkg, presPath, pres, (loss: Loss) => losses.push(loss));
    const kids = pres ? poChildren(pres) : [];
    defaultTextStyle =
      kids.find((c) => poIs(c, 'p:defaultTextStyle')) ?? ownTextStyle('p:defaultTextStyle');
    const sldSz = kids.find((c) => poIs(c, 'p:sldSz'));
    cx = (sldSz ? poIntAttr(sldSz, 'cx') : undefined) || DEFAULT_CX;
    cy = (sldSz ? poIntAttr(sldSz, 'cy') : undefined) || DEFAULT_CY;
    // Slide order is p:sldIdLst/p:sldId@r:id, each resolving to a /slide rel of
    // the presentation part. Resolve them in declared order to the slide parts.
    const slideRelById = new Map<string, Relationship>(
      pkg
        .getPartRelationships(presPath)
        .filter((r) => r.type.endsWith('/slide'))
        .map((r) => [r.id, r] as const),
    );
    const lst = kids.find((c) => poIs(c, 'p:sldIdLst'));
    const ids = lst ? poChildren(lst).filter((c) => poIs(c, 'p:sldId')) : [];
    // `p:presentation @firstSlideNum`: the number the first slide bears, 1 where it is not stated.
    const firstNumber = (pres && poIntAttr(pres, 'firstSlideNum')) ?? 1;
    let hidden = 0;
    for (const sldId of ids) {
      const rid = poAttr(sldId, 'r:id');
      const rel = rid !== undefined ? slideRelById.get(rid) : undefined;
      const part = rel ? pkg.resolveRelatedPart(presPath, rel) : undefined;
      numbered.push(part?.path ?? '');
      if (!part) continue;
      // p:sld@show="0" marks a hidden slide; PowerPoint and LibreOffice both omit
      // hidden slides from a printed/exported deck, so we skip them too.
      if (isSlideHidden(part.data)) {
        hidden++;
        continue;
      }
      slideParts.push(part);
      numbers.push(firstNumber + numbered.length - 1);
    }
    if (hidden > 0) {
      losses.push({
        severity: 'dropped',
        feature: FEATURES.text,
        detail: `${hidden} hidden slide(s) omitted (p:sld@show="0")`,
      });
    }
  }
  if (slideParts.length === 0) {
    losses.push({
      severity: 'dropped',
      feature: FEATURES.text,
      detail: 'presentation has no slides',
    });
  }

  // One page per slide at the deck size. Each slide is anchored by an in-flow
  // paragraph that forces a page (pageBreakBefore after the first; a single
  // zero-width-space run gives the otherwise-empty page one line so it is
  // actually emitted). The slide's text-bearing shapes are floating elements
  // placed on that page at their EMU positions.
  const slideCount = Math.max(1, slideParts.length);
  const pageW = pt(cx / EMU_PER_PT);
  const pageH = pt(cy / EMU_PER_PT);
  const stylesByLayout = new Map<string, SlideStyles>();
  const places: DeckPlaces = {
    shown: new SlidePlaces(slideParts.map((part) => part.path)),
    numbered,
    numbers,
  };
  const slides: Array<{ readonly title: string; readonly content: Array<BodyElement> }> = [];
  for (let i = 0; i < slideCount; i++) {
    const part = slideParts[i];
    const slideTree = part ? parseXml(part.data) : undefined;
    // The slide's entry in a PDF outline (ISO 32000-1 §12.3.3) rides its
    // anchor: the words of its title, which is what a reader looks for in the
    // panel. LibreOffice's export names the entries "Slide 1", "Slide 2"…
    // after the slides' names, and falls back to that only here.
    const title = (slideTree && slideTitleOf(slideTree)) ?? `Slide ${String(i + 1)}`;
    const content: Array<BodyElement> = [];
    slides.push({ title, content });
    if (part && slideTree) {
      const onLoss = (loss: Loss): void => {
        losses.push(loss.where ? loss : { ...loss, where: `slide ${i + 1}` });
      };
      const undrawn = tellOnce(losses, `slide ${i + 1}`);
      const styles = slideStylesFor(
        pkg,
        part.path,
        stylesByLayout,
        resources,
        charts,
        onLoss,
        defaultTextStyle,
        { widthPt: pageW, heightPt: pageH },
        undrawn,
        places,
        overrideAlias(slideTree, 'p:sld'),
      );
      const ctx: SlideContext = {
        ...(styles.cascade ? { cascade: styles.cascade } : {}),
        colors: styles.colors,
        ...(styles.background ? { backgroundFill: styles.background } : {}),
        slideSize: { widthPt: pageW, heightPt: pageH },
        ...(styles.themeFonts ? { themeFonts: styles.themeFonts } : {}),
        ...(styles.themeFills ? { themeFills: styles.themeFills } : {}),
        ...(styles.themeLines ? { themeLines: styles.themeLines } : {}),
        ...(styles.themeEffects ? { themeEffects: styles.themeEffects } : {}),
        ...partPictures(pkg, part.path, resources, onLoss),
        resolveChart: makeSlideChartResolver(
          pkg,
          part.path,
          charts,
          styles.colors,
          resources,
          styles,
          onLoss,
        ),
        resolveHyperlink: makeLinkResolver(pkg, part.path, places, () => i),
        slideNumber: () => numbers[i],
        resolveDiagram: makeSlideDiagramResolver(pkg, part.path, resources, onLoss),
        resolveOlePreview: makeOlePreviewResolver(pkg, part.path, resources),
        resolveTableStyle: tableStyles,
        onLoss,
        undrawn,
      };
      // The deck's own decoration goes under the slide's content, over its
      // background — unless this slide says it shows none (§19.3.1.38).
      const inherited = showMasterShapes(slideTree, 'p:sld') ? styles.inheritedBy(i) : [];
      content.push(...parseSlide(slideTree, ctx, styles.background, pageW, pageH, inherited));
    }
  }
  // Which slides are led to is known when all of them are read.
  const body = slides.flatMap(({ title, content }, i): Array<BodyElement> => {
    const opening: Paragraph = {
      properties: i > 0 ? { pageBreakBefore: true } : {},
      runs: [{ text: '​', properties: {} }],
      outlineEntries: [{ title, level: 1 }],
      ...places.shown.bookmarksOf(i),
    };
    return [{ kind: 'paragraph', paragraph: opening }, ...content];
  });

  const section: SectionProperties = {
    pageSize: { width: pageW, height: pageH },
    // A slide is a margin-less canvas: floating shapes position from the page
    // edge (relativeFrom:'page'), and in-flow content (a table — PX4b) sits at
    // the top-left rather than inside a default print margin.
    margins: { top: pt(0), right: pt(0), bottom: pt(0), left: pt(0) },
    headers: [],
    footers: [],
  };
  const doc: FlowDoc = {
    kind: 'flow',
    // Set as PowerPoint sets it: a table cell's word wider than its line is
    // cut (see the layout's `TypesetBy`). Not a .ppt's yet: its reader sets
    // boxes and cells narrower than PowerPoint does, and cut there,
    // 23884_defense_FINAL's table came apart a letter a line.
    typesetBy: 'powerpoint',
    body: resolveBodyStyles([...body], EMPTY_STYLE_SHEET),
    sections: [],
    section,
    styles: EMPTY_STYLE_SHEET,
    resources,
    ...(charts.size > 0 ? { charts } : {}),
    ...(embeddedFonts.size > 0 ? { embeddedFonts } : {}),
  };
  losses.push(...shapeLosses(doc));
  return { doc, losses };
}

/**
 * PowerPoint's own text style for one a deck leaves out (see
 * {@link powerPointTextStyle}), read with this module's parser.
 *
 * @param tag The style's element: `p:defaultTextStyle`, or a `p:txStyles` family.
 */
function ownTextStyle(tag: TextStyleTag): PoNode | undefined {
  return powerPointTextStyle(tag, (xml) => parseXml(encoder.encode(xml)));
}

// A slide part's bytes → a full-slide backdrop (PX5b) followed by its floating
// shapes/images/frames. The background is the slide's own p:bg, else the
// inherited layout/master one.
function parseSlide(
  tree: ReadonlyArray<PoNode>,
  ctx: SlideContext,
  inheritedBg: ShapeFill | undefined,
  pageW: Pt,
  pageH: Pt,
  inheritedShapes: ReadonlyArray<BodyElement> = [],
): Array<BodyElement> {
  const sld = tree.find((n) => poIs(n, 'p:sld'));
  const cSld = sld ? poChildren(sld).find((c) => poIs(c, 'p:cSld')) : undefined;
  const colors = ctx.colors ?? defaultColorResolver;
  const bgNode = cSld ? poChildren(cSld).find((c) => poIs(c, 'p:bg')) : undefined;
  const own = bgNode
    ? parseBackgroundFill(bgNode, colors, ctx.resolveImage, ctx.themeFills)
    : undefined;
  const bg = own ?? inheritedBg;
  const spTree = cSld ? poChildren(cSld).find((c) => poIs(c, 'p:spTree')) : undefined;
  const shapeCtx: SlideContext = own ? { ...ctx, backgroundFill: own } : ctx;

  const out: Array<BodyElement> = [];
  if (bg) out.push(backdropElement(bg, pageW, pageH));
  // The deck's decoration paints UNDER everything the slide itself puts on the
  // page, whatever KIND each of them is (§19.3.1).
  out.push(...inheritedShapes.map(asBackdrop));
  if (spTree) out.push(...parseSlideShapes(spTree, shapeCtx));
  out.push(...parseSlideControls(cSld, shapeCtx));
  return inPaintOrder(out);
}

/**
 * §19.3.1.15 `p:controls` — the ActiveX controls a slide carries.
 *
 * They sit BESIDE the shape tree rather than in it, so a reader that walks
 * `p:spTree` alone never sees them. Each one's `mc:Fallback` is a `p:pic` of
 * what the control looks like — the picture PowerPoint cached precisely so that
 * a reader which cannot run the control still draws it — and by the time the
 * slide is parsed the alternate content is already resolved to that fallback.
 * activex_picture.pptx is seventeen of them over an EMPTY `p:spTree`, and it
 * rendered as a blank page.
 *
 * @param cSld The slide's `p:cSld`.
 * @param ctx  The slide's parsing context.
 * @returns The controls' cached pictures as ordinary floating pictures.
 */
function parseSlideControls(cSld: PoNode | undefined, ctx: SlideContext): Array<BodyElement> {
  const controls = cSld ? poChildren(cSld).find((c) => poIs(c, 'p:controls')) : undefined;
  if (!controls) return [];
  const pics = poChildren(controls).flatMap((c) =>
    poIs(c, 'p:control') ? poChildren(c).filter((k) => poIs(k, 'p:pic')) : [],
  );
  return pics.length === 0 ? [] : parseSlideShapes({ 'p:spTree': pics }, ctx);
}

// A layout's or master's p:cSld/p:bg → its background fill (PX5b). A picture
// background names its blip through the relationships of the part it is
// written in, which is why the resolver is bound to that part and not the slide.
function partBackground(
  tree: ReadonlyArray<PoNode>,
  root: 'p:sldLayout' | 'p:sldMaster',
  colors: ColorResolver,
  resolveImage: (relId: string) => ResourceId | undefined,
  themeFills: ThemeFillStyles | undefined,
): ShapeFill | undefined {
  const sld = tree.find((n) => poIs(n, root));
  const cSld = sld ? poChildren(sld).find((c) => poIs(c, 'p:cSld')) : undefined;
  const bg = cSld ? poChildren(cSld).find((c) => poIs(c, 'p:bg')) : undefined;
  return bg ? parseBackgroundFill(bg, colors, resolveImage, themeFills) : undefined;
}

// An image resolver scoped to one slide: a blip relationship id (a:blip
// @r:embed) → the media bytes, stored (content-addressed, deduped) in the
// document's ResourceStore. Relationship ids are scoped to their owning part,
// so this resolves against the slide's own .rels (mirrors docx).
function makeSlideImageResolver(
  pkg: OpcPackage,
  slidePath: string,
  resources: ResourceStore,
): (relId: string) => ResourceId | undefined {
  const cache = new Map<string, ResourceId | undefined>();
  return (relId) => {
    if (cache.has(relId)) return cache.get(relId);
    const rel = pkg.getPartRelationships(slidePath).find((r) => r.id === relId);
    const resolved = rel ? pkg.resolveRelatedPart(slidePath, rel) : undefined;
    const id = resolved ? resources.put(resolved.data) : undefined;
    cache.set(relId, id);
    return id;
  };
}

/** The pictures one part names: those it draws, and those of its bullets. */
function partPictures(
  pkg: OpcPackage,
  partPath: string,
  resources: ResourceStore,
  onLoss: (loss: Loss) => void,
): {
  readonly resolveImage: (relId: string) => ResourceId | undefined;
  readonly bulletPicture: BulletPictures;
} {
  const resolveImage = makeSlideImageResolver(pkg, partPath, resources);
  return { resolveImage, bulletPicture: bulletPictures(resolveImage, resources, onLoss) };
}

/**
 * The preview picture resolver for one slide's embedded objects: a `p:oleObj`
 * `@spid` → the media the slide's legacy VML drawing hangs off that shape.
 *
 * Two relationship hops, and neither is the slide's own: the slide names the
 * VML part, and the VML part names the picture. The whole part is read once,
 * lazily — most slides have no embedded object at all.
 */
function makeOlePreviewResolver(
  pkg: OpcPackage,
  slidePath: string,
  resources: ResourceStore,
): (spid: string) => ResourceId | undefined {
  let byShape: Map<string, string> | undefined;
  let vmlPath: string | undefined;
  const cache = new Map<string, ResourceId | undefined>();
  return (spid) => {
    const key = normalizeSpid(spid);
    if (cache.has(key)) return cache.get(key);
    if (byShape === undefined) {
      const rel = pkg
        .getPartRelationships(slidePath)
        .find((r) => r.type.endsWith('/vmlDrawing') || r.type.endsWith('/legacyDrawing'));
      const part = rel ? pkg.resolveRelatedPart(slidePath, rel) : undefined;
      byShape = part ? parseVmlImageRels(part.data) : new Map();
      vmlPath = part?.path;
    }
    const relId = byShape.get(key);
    const imgRel =
      relId !== undefined && vmlPath !== undefined
        ? pkg.getPartRelationships(vmlPath).find((r) => r.id === relId)
        : undefined;
    const media =
      imgRel && vmlPath !== undefined ? pkg.resolveRelatedPart(vmlPath, imgRel) : undefined;
    const id = media ? resources.put(media.data) : undefined;
    cache.set(key, id);
    return id;
  };
}

/**
 * §20.1.4.2.24 — the deck's table styles, by the GUID a table names.
 *
 * The list's own `@def` is NOT a fallback: it is the style PowerPoint applies
 * when a table is INSERTED, and the table then records that GUID itself. A
 * table that names none wears none — table-with-no-theme's two rows are bare
 * text in a plain frame, not the blue banding `@def` points at.
 *
 * A GUID the part does not hold may still be one of the GALLERY's own, which
 * every deck names and none ships (see `preset-table-styles`).
 *
 * The part is read once, on the first table in the deck.
 */
function makeTableStyleResolver(
  pkg: OpcPackage,
  presPath: string,
): (styleId: string | undefined) => PoNode | undefined {
  let byId: Map<string, PoNode> | undefined;
  return (styleId) => {
    if (byId === undefined) {
      byId = new Map();
      const rel = pkg.getPartRelationships(presPath).find((r) => r.type.endsWith('/tableStyles'));
      const part = rel ? pkg.resolveRelatedPart(presPath, rel) : undefined;
      for (const root of part ? parseXml(part.data) : []) {
        const list = poIs(root, 'a:tblStyleLst') ? root : poFindDescendant(root, 'a:tblStyleLst');
        if (!list) continue;
        for (const style of poChildren(list)) {
          const id = poIs(style, 'a:tblStyle') ? poAttr(style, 'styleId') : undefined;
          if (id !== undefined) byId.set(id, style);
        }
      }
    }
    if (styleId === undefined) return undefined;
    return byId.get(styleId) ?? presetTableStyle(styleId, (xml) => parseXml(encoder.encode(xml)));
  };
}

/** The deck's slides as its links name them. */
interface DeckPlaces {
  /** Those the document shows, by the paths of their parts. */
  readonly shown: SlidePlaces<string>;
  /** Every slide's path by its number, the hidden ones among them. */
  readonly numbered: ReadonlyArray<string>;
  /** The numbers of those it shows. */
  readonly numbers: ReadonlyArray<number>;
}

/** The place of what stands on no slide in particular: neither next to one nor before one. */
const NO_SLIDE = Number.NEGATIVE_INFINITY;

/** The jumps of `ppaction://hlinkshowjump` that lead to a slide whatever was seen before it. */
const SHOW_JUMPS: ReadonlyMap<string, SlideJump> = new Map([
  ['firstslide', 'first'],
  ['lastslide', 'last'],
  ['nextslide', 'next'],
  ['previousslide', 'previous'],
]);

/**
 * What the links of a part lead to (PX6): the URL a relationship names, or a slide
 * of the deck. [MS-OI29500] §21.1.2.3.5 lists the actions PowerPoint knows. One that
 * starts a program or a macro, plays something, ends the show or starts another
 * leads nowhere in a document, whatever address it brings.
 *
 * @param pkg    The deck.
 * @param path   The part, by whose relationships its links go.
 * @param places The deck's slides.
 * @param from   Asked for the place of the slide a link stands on, by a link that needs it.
 */
function makeLinkResolver(
  pkg: OpcPackage,
  path: string,
  places: DeckPlaces,
  from: () => number,
): LinkResolver {
  return (relId, action = '') => {
    const rel = pkg.getPartRelationships(path).find((r) => r.id === relId);
    const [, verb = '', query = ''] = /^ppaction:\/\/([^?]*)\??(.*)$/.exec(action) ?? [];
    if (action === '' || verb === 'hlinkfile' || verb === 'hlinkpres') {
      return rel?.targetMode === 'External' ? { href: rel.target } : undefined;
    }
    if (verb === 'hlinksldjump') {
      const slide = rel && pkg.resolveRelatedPart(path, rel);
      return slide && places.shown.to(slide.path);
    }
    const asked = verb === 'hlinkshowjump' ? /^jump=(\w+)$/.exec(query)?.[1] : undefined;
    if (asked === undefined) return undefined;
    const jump = SHOW_JUMPS.get(asked);
    if (jump) return places.shown.jump(jump, from());
    return places.shown.to(places.numbered[Number(asked) - 1] ?? '');
  };
}

// A chart resolver scoped to one slide: a c:chart relationship id → the parsed
// chart, stored in the document's charts map under a globally-unique key
// (relationship ids are part-scoped, so two slides can reuse the same id). The
// ChartBlock carries that key as its chartRelId. Chart colours resolve through
// the deck's theme palette (PX5).
function makeSlideChartResolver(
  pkg: OpcPackage,
  slidePath: string,
  charts: Map<string, Chart>,
  colors: ColorResolver,
  resources: ResourceStore,
  theme: Pick<SlideContext, 'themeFonts' | 'themeLines' | 'themeFills' | 'themeEffects'>,
  onLoss: (loss: Loss) => void,
): (relId: string) => string | undefined {
  const { themeFonts, themeFills, themeEffects, themeLines } = theme;
  const around: ChartSurroundings = {
    resolveColor: colors,
    textDefaults: {
      ...(themeFonts ? { themeFonts } : {}),
      ...(themeFonts?.minor.latin ? { family: themeFonts.minor.latin } : {}),
    },
    host: chartHostOf(
      pkg,
      themeLines?.map((line) => line.widthPt),
    ),
    ...(themeFills ? { styles: { fills: themeFills.fills, effects: themeEffects ?? [] } } : {}),
    readShapes: parseChartShapes,
  };
  const cache = new Map<string, string | undefined>();
  return (relId) => {
    if (cache.has(relId)) return cache.get(relId);
    const rel = pkg.getPartRelationships(slidePath).find((r) => r.id === relId);
    const resolved = rel ? pkg.resolveRelatedPart(slidePath, rel) : undefined;
    const chart = resolved
      ? parseChartPart(pkg, resolved.path, resolved.data, around, resources)
      : null;
    for (const loss of chart ? chartLosses(chart) : [unreadChartLoss()]) onLoss(loss);
    let key: string | undefined;
    if (chart && resolved) {
      key = `${slidePath}!${relId}`;
      charts.set(key, chart);
    }
    cache.set(relId, key);
    return key;
  };
}

// SmartArt: a data relationship id (dgm:relIds @r:dm) → the diagram's
// pre-rendered drawing override (its dsp:spTree). Follows slide →
// diagrams/data#.xml → (rel type .../diagramDrawing) → diagrams/drawing#.xml.
// Undefined when the file ships no drawing override (E-SMARTART SA0).
function makeSlideDiagramResolver(
  pkg: OpcPackage,
  slidePath: string,
  resources: ResourceStore,
  onLoss: (loss: Loss) => void,
): (
  relId: string,
  frame: { readonly cx: number; readonly cy: number },
) => ResolvedDiagram | undefined {
  const cache = new Map<string, ResolvedDiagram | undefined>();
  return (relId, frame) => {
    if (cache.has(relId)) return cache.get(relId);
    const dataRel = pkg.getPartRelationships(slidePath).find((r) => r.id === relId);
    const data = dataRel ? pkg.resolveRelatedPart(slidePath, dataRel) : undefined;
    const draw = data ? drawingPart(pkg, slidePath, data) : undefined;
    let spTree = draw ? cachedDiagramTree(draw.data, parseXml) : undefined;
    // A picture that fills a node is named by the part that says so: the drawing,
    // or the data a layout is run from.
    let named = draw?.path;
    if (!spTree && data) {
      // No cached drawing: run the layout the file DOES carry. A generator
      // writes data, layout, colours and style and leaves the picture to the
      // reader, which is the whole reason this engine exists.
      spTree = laidOutDiagram(pkg, slidePath, data, frame);
      named = data.path;
    }
    const resolved =
      spTree && named !== undefined
        ? { spTree, ...partPictures(pkg, named, resources, onLoss) }
        : undefined;
    cache.set(relId, resolved);
    return resolved;
  };
}

// §21.4.3 — the layout part beside the data, run to the boxes it describes,
// in the frame the slide gives the diagram.
function laidOutDiagram(
  pkg: OpcPackage,
  slidePath: string,
  data: { readonly path: string; readonly data: Uint8Array },
  frame: { readonly cx: number; readonly cy: number },
): PoNode | undefined {
  const related = (type: string): Uint8Array | undefined => {
    const rel = pkg.getPartRelationships(slidePath).find((r) => r.type.endsWith(type));
    return rel ? pkg.resolveRelatedPart(slidePath, rel)?.data : undefined;
  };
  return laidOutDiagramTree(
    {
      data: data.data,
      layout: related('/diagramLayout'),
      colors: related('/diagramColors'),
    },
    frame,
    parseXml,
  );
}

/**
 * The pre-rendered drawing a diagram's data part points at.
 *
 * PowerPoint names it from INSIDE the data: `<dsp:dataModelExt relId>` in the
 * data's extension list, and that id is a relationship of the SLIDE, not of the
 * data part. Looked for on the data part alone — where some producers do put it
 * — two corpus decks with a `drawing1.xml` sitting right there reported having
 * no drawing at all and rendered nothing (smartart-missing-bullet,
 * tdf145528_SmartArt_Matrix).
 *
 * @param pkg       The package.
 * @param slidePath The slide the diagram is on.
 * @param data      The resolved `dgm:relIds@r:dm` data part.
 * @returns The drawing part, or undefined when the deck ships none.
 */
function drawingPart(
  pkg: OpcPackage,
  slidePath: string,
  data: { readonly path: string; readonly data: Uint8Array },
): { readonly path: string; readonly data: Uint8Array } | undefined {
  // Every root, not just the first: with `preserveOrder` the XML declaration is
  // a node of its own, so a search that starts at [0] finds nothing and every
  // diagram on the slide fell through to the same fallback drawing —
  // tdf125551 has four and drew one of them four times.
  const extRelId = parseXml(data.data)
    .map((root) => poFindDescendant(root, 'dsp:dataModelExt'))
    .map((ext) => (ext ? poAttr(ext, 'relId') : undefined))
    .find((id) => id !== undefined);
  const bySlide =
    extRelId !== undefined
      ? pkg.getPartRelationships(slidePath).find((r) => r.id === extRelId)
      : undefined;
  if (bySlide) {
    const part = pkg.resolveRelatedPart(slidePath, bySlide);
    if (part) return part;
  }
  const own = pkg.getPartRelationships(data.path).find((r) => r.type.endsWith('/diagramDrawing'));
  if (own) return pkg.resolveRelatedPart(data.path, own);
  // Last resort: the slide's own drawing relationship — but only when there is
  // exactly ONE, since with several there is nothing to say which is whose.
  const onSlide = pkg
    .getPartRelationships(slidePath)
    .filter((r) => r.type.endsWith('/diagramDrawing'));
  return onSlide.length === 1 && onSlide[0]
    ? pkg.resolveRelatedPart(slidePath, onSlide[0])
    : undefined;
}

// The placeholder cascade + colour resolver for a slide, derived from its
// slideLayout → slideMaster (→ theme) chain and memoized by layout path (slides
// that share a layout share both).
interface SlideStyles {
  readonly cascade?: PlaceholderCascade;
  readonly colors: ColorResolver;
  /**
   * §19.3.1.38 — the shapes a slide inherits: the master's, then the layout's,
   * both without their placeholders, in the order they are drawn UNDER the
   * slide's own content. The slide matters only to its number, and to a link to
   * the next one or the one before.
   */
  readonly inheritedBy: (slide: number) => ReadonlyArray<BodyElement>;
  /** The deck theme's `a:fillStyleLst`/`a:bgFillStyleLst`, for a `p:bgRef`. */
  readonly themeFills?: ThemeFillStyles;
  /** §20.1.4.1.16 — the two typefaces a `+mn-lt`/`+mj-lt` token stands for. */
  readonly themeFonts?: ThemeFonts;
  /** §20.1.4.1.21 — the lines an `a:lnRef` indexes. */
  readonly themeLines?: ReadonlyArray<ThemeLine>;
  /** §20.1.4.1.15 — the effects an `a:effectRef` indexes. */
  readonly themeEffects?: ReadonlyArray<PoNode>;
  // The inherited background fill (layout, else master) for slides that have no
  // p:bg of their own (PX5b).
  readonly background?: ShapeFill;
}

function slideStylesFor(
  pkg: OpcPackage,
  slidePath: string,
  cache: Map<string, SlideStyles>,
  resources: ResourceStore,
  charts: Map<string, Chart>,
  onLoss: (loss: Loss) => void,
  deckDefaultTextStyle: PoNode | undefined,
  slideSize: { readonly widthPt: Pt; readonly heightPt: Pt },
  undrawn: TellUndrawn,
  places: DeckPlaces,
  slideAlias?: SchemeAliases,
): SlideStyles {
  const layoutRel = pkg
    .getPartRelationships(slidePath)
    .find((r) => r.type.endsWith('/slideLayout'));
  const layout = layoutRel ? pkg.resolveRelatedPart(slidePath, layoutRel) : undefined;
  if (!layout) return { colors: defaultColorResolver, inheritedBy: () => [] };
  // Slides sharing a layout share everything below — unless one of them states
  // a colour map of its own, which makes every colour in the chain read
  // differently, so that slide gets its own entry.
  const key = slideAlias ? `${layout.path}|${aliasKey(slideAlias)}` : layout.path;
  const cached = cache.get(key);
  if (cached) return cached;

  const masterRel = pkg
    .getPartRelationships(layout.path)
    .find((r) => r.type.endsWith('/slideMaster'));
  const master = masterRel ? pkg.resolveRelatedPart(layout.path, masterRel) : undefined;
  const layoutTree = parseXml(layout.data);
  const masterTree = master ? parseXml(master.data) : undefined;
  // §19.3.1.6/§19.3.1.7 — the master states which theme slot each of bg1/tx1/
  // bg2/tx2 means, and a layout or a slide may override that mapping. The
  // nearest one wins.
  //
  // A slide's override governs the SLIDE, though, not the design it sits on:
  // what the master and the layout draw keeps reading under their own map.
  // chart_pt_color_bg1 flips bg1 to dk1 for its own content, and applied to
  // the master's background as well it turned a white deck black.
  const inheritedAlias =
    overrideAlias(layoutTree, 'p:sldLayout') ?? (masterTree ? masterAlias(masterTree) : undefined);
  const alias = slideAlias ?? inheritedAlias;
  const theme = master ? themePart(pkg, master.path) : undefined;
  const colors = master ? deckColorResolver(theme?.data, alias) : defaultColorResolver;
  const inheritedColors =
    slideAlias === undefined || !master ? colors : deckColorResolver(theme?.data, inheritedAlias);
  const themeFills = theme
    ? {
        fills: parseThemeFillStyles(theme.data),
        backgrounds: parseThemeBgFillStyles(theme.data),
        resolveImage: makeSlideImageResolver(pkg, theme.path, resources),
      }
    : undefined;
  const themeLines = theme ? parseThemeLines(theme.data) : undefined;
  const themeEffects = theme ? parseThemeEffectStyles(theme.data) : undefined;
  // §20.1.4.1.16 — the two typefaces the deck names once; a slide refers to
  // them by token (`+mn-lt`), which is what most of its runs actually say.
  const themeFonts = theme ? parseThemeFonts(theme.data) : undefined;
  const bullets = {
    layout: partPictures(pkg, layout.path, resources, onLoss).bulletPicture,
    ...(master ? { master: partPictures(pkg, master.path, resources, onLoss).bulletPicture } : {}),
  };
  const cascadeIn = (scheme: ColorResolver): PlaceholderCascade =>
    buildPlaceholderCascade(
      layoutTree,
      masterTree,
      scheme,
      parseLevelStyles(deckDefaultTextStyle, scheme, themeFonts),
      themeFonts,
      ownTextStyle,
      bullets,
    );
  const cascade = cascadeIn(colors);
  const background =
    partBackground(
      layoutTree,
      'p:sldLayout',
      inheritedColors,
      makeSlideImageResolver(pkg, layout.path, resources),
      themeFills,
    ) ??
    (masterTree && master
      ? partBackground(
          masterTree,
          'p:sldMaster',
          inheritedColors,
          makeSlideImageResolver(pkg, master.path, resources),
          themeFills,
        )
      : undefined);
  // The background is resolved FIRST: a shape among the inherited ones may be
  // painted with it (§19.3.1.43 `useBgFill`).
  const deps: Omit<PartDeps, 'linksOf' | 'slideNumber'> = {
    colors: inheritedColors,
    resources,
    charts,
    onLoss,
    undrawn,
    slideSize,
    // The words of a plain box take the deck's defaults on a master as they do
    // on a slide, in the colours the master itself is drawn with.
    cascade: inheritedColors === colors ? cascade : cascadeIn(inheritedColors),
    ...(themeFills ? { themeFills } : {}),
    ...(themeLines && themeLines.length > 0 ? { themeLines } : {}),
    ...(themeEffects ? { themeEffects } : {}),
    ...(themeFonts ? { themeFonts } : {}),
    ...(background ? { background } : {}),
  };
  // §19.3.1.38 `@showMasterSp` — the decoration a deck states once and every
  // slide carries: rules, bands, a logo. A layout may refuse the master's, and
  // a slide may refuse both (read at the slide, below).
  const shapesOf = (told: PartDeps): ReadonlyArray<BodyElement> => [
    ...(masterTree && master && showMasterShapes(layoutTree, 'p:sldLayout')
      ? partShapes(pkg, master.path, masterTree, 'p:sldMaster', told)
      : []),
    ...partShapes(pkg, layout.path, layoutTree, 'p:sldLayout', told),
  ];
  // They are the same for every slide unless something of theirs asks which it is on.
  let asksSlide = false;
  const onSlide = (from: () => number): Pick<PartDeps, 'linksOf' | 'slideNumber'> => ({
    linksOf: (path) => makeLinkResolver(pkg, path, places, from),
    slideNumber: () => places.numbers[from()],
  });
  const shared = shapesOf({
    ...deps,
    ...onSlide(() => {
      asksSlide = true;
      return NO_SLIDE;
    }),
  });
  // What they do not show is told of once.
  const silent = { onLoss: () => {}, undrawn: () => {} };
  const styles: SlideStyles = {
    cascade,
    colors,
    ...(themeFonts ? { themeFonts } : {}),
    ...(themeFills ? { themeFills } : {}),
    ...(themeLines && themeLines.length > 0 ? { themeLines } : {}),
    ...(themeEffects ? { themeEffects } : {}),
    ...(background ? { background } : {}),
    inheritedBy: (slide) =>
      asksSlide ? shapesOf({ ...deps, ...silent, ...onSlide(() => slide) }) : shared,
  };
  cache.set(key, styles);
  return styles;
}

/**
 * A master's or layout's own drawn shapes — everything in its `p:spTree` that
 * is not a placeholder, read with resolvers bound to THAT part: a logo's image
 * relationship, a chart's, a hyperlink's are all scoped to the part that names
 * them.
 */
function partShapes(
  pkg: OpcPackage,
  path: string,
  tree: ReadonlyArray<PoNode>,
  root: 'p:sldLayout' | 'p:sldMaster',
  deps: PartDeps,
): Array<BodyElement> {
  const part = tree.find((n) => poIs(n, root));
  const cSld = part ? poChildren(part).find((c) => poIs(c, 'p:cSld')) : undefined;
  const spTree = cSld ? poChildren(cSld).find((c) => poIs(c, 'p:spTree')) : undefined;
  if (!spTree) return [];
  const ctx: SlideContext = {
    cascade: deps.cascade,
    colors: deps.colors,
    ...(deps.themeFonts ? { themeFonts: deps.themeFonts } : {}),
    ...(deps.themeFills ? { themeFills: deps.themeFills } : {}),
    ...(deps.themeLines ? { themeLines: deps.themeLines } : {}),
    ...(deps.themeEffects ? { themeEffects: deps.themeEffects } : {}),
    ...(deps.background ? { backgroundFill: deps.background } : {}),
    slideSize: deps.slideSize,
    ...partPictures(pkg, path, deps.resources, deps.onLoss),
    resolveChart: makeSlideChartResolver(
      pkg,
      path,
      deps.charts,
      deps.colors,
      deps.resources,
      deps,
      deps.onLoss,
    ),
    resolveHyperlink: deps.linksOf(path),
    slideNumber: deps.slideNumber,
    resolveDiagram: makeSlideDiagramResolver(pkg, path, deps.resources, deps.onLoss),
    onLoss: deps.onLoss,
    undrawn: deps.undrawn,
  };
  return parseSlideShapes(spTree, ctx, undefined, true);
}

/** What {@link partShapes} needs from the document being read. */
interface PartDeps {
  readonly colors: ColorResolver;
  /** What their words inherit: a plain box takes the deck's default text style. */
  readonly cascade: PlaceholderCascade;
  readonly themeFills?: ThemeFillStyles;
  readonly themeLines?: ReadonlyArray<ThemeLine>;
  readonly themeEffects?: ReadonlyArray<PoNode>;
  /** The theme's typefaces, for their words and the text of their charts. */
  readonly themeFonts?: ThemeFonts;
  /** The background these shapes sit on, for a `useBgFill` one among them. */
  readonly background?: ShapeFill;
  /** The slide's size, which says where that background lies under a shape. */
  readonly slideSize: { readonly widthPt: Pt; readonly heightPt: Pt };
  readonly resources: ResourceStore;
  readonly charts: Map<string, Chart>;
  readonly onLoss: (loss: Loss) => void;
  readonly undrawn: TellUndrawn;
  /** What the links of a part lead to. */
  readonly linksOf: (path: string) => LinkResolver;
  /** The number of the slide they are drawn on. */
  readonly slideNumber: () => number | undefined;
}

/**
 * §19.3.1.38/§19.3.1.39 `@showMasterSp` — whether this part draws the shapes it
 * inherits. Absent, it does.
 */
function showMasterShapes(tree: ReadonlyArray<PoNode>, root: 'p:sldLayout' | 'p:sld'): boolean {
  const part = tree.find((n) => poIs(n, root));
  return part === undefined || poAttr(part, 'showMasterSp') !== '0';
}

/** The master's `p:clrMap` (§19.3.1.6) as a scheme-alias table. */
function masterAlias(masterTree: ReadonlyArray<PoNode>): SchemeAliases | undefined {
  const master = masterTree.find((n) => poIs(n, 'p:sldMaster'));
  const map = master ? poChildren(master).find((c) => poIs(c, 'p:clrMap')) : undefined;
  return map ? aliasFromAttrs(map) : undefined;
}

/**
 * A layout's or slide's `p:clrMapOvr` (§19.3.1.7) as a scheme-alias table, or
 * `undefined` when it holds `a:masterClrMapping` — which says "the master's",
 * i.e. nothing of its own.
 */
function overrideAlias(
  tree: ReadonlyArray<PoNode>,
  root: 'p:sldLayout' | 'p:sld',
): SchemeAliases | undefined {
  const part = tree.find((n) => poIs(n, root));
  const ovr = part ? poChildren(part).find((c) => poIs(c, 'p:clrMapOvr')) : undefined;
  const own = ovr ? poChildren(ovr).find((c) => poIs(c, 'a:overrideClrMapping')) : undefined;
  return own ? aliasFromAttrs(own) : undefined;
}

// Both spellings of the map carry the same twelve attributes: name → theme slot.
function aliasFromAttrs(node: PoNode): SchemeAliases {
  const alias: Record<string, string> = {};
  for (const name of ['bg1', 'tx1', 'bg2', 'tx2']) {
    const slot = poAttr(node, name);
    if (slot !== undefined) alias[name] = slot;
  }
  return alias;
}

/** A stable key for an alias table, so the per-layout cache can include it. */
function aliasKey(alias: SchemeAliases): string {
  return Object.entries(alias)
    .sort(([a], [b]) => (a < b ? -1 : 1))
    .map(([k, v]) => `${k}=${v}`)
    .join(',');
}

// The slide master's theme part (a:clrScheme) → a ColorResolver: the built-in
// Office palette with the deck's scheme colours merged over it (mirrors the
// docx/xlsx readers). The Office palette stands in when there is no theme, and
// `alias` is the deck's own reading of the bg/tx names.
function deckColorResolver(theme: Uint8Array | undefined, alias: SchemeAliases | undefined) {
  const palette = new Map(DEFAULT_THEME_PALETTE);
  if (theme) for (const [slot, hex] of parseTheme(theme)) palette.set(slot, hex);
  if (!theme && !alias) return defaultColorResolver;
  return makeColorResolver(palette, { ...DEFAULT_SCHEME_ALIAS, ...alias });
}

/** The master's theme part, if it has one — its path names its own pictures. */
function themePart(
  pkg: OpcPackage,
  masterPath: string,
): { readonly path: string; readonly data: Uint8Array } | undefined {
  const rel = pkg.getPartRelationships(masterPath).find((r) => r.type.endsWith('/theme'));
  return rel ? pkg.resolveRelatedPart(masterPath, rel) : undefined;
}

/**
 * The {@link DocumentReader} for PresentationML (`.pptx`): sniffs the OPC ZIP for
 * `ppt/presentation.xml` (a cheap substring probe, no unzip) and reads it via
 * {@link readPptx}.
 */
export const pptxReader: DocumentReader<FlowDoc> = {
  id: 'pptx',
  produces: 'flow',
  supports: new Set([
    FEATURES.text,
    FEATURES.images,
    FEATURES.shapes,
    FEATURES.charts,
    FEATURES.tables,
  ]),
  // A pptx is a ZIP whose parts include ppt/presentation.xml — read off the
  // archive's own directory, no unzip needed (mirrors the docx/xlsx sniff).
  sniff: (bytes) =>
    bytes[0] === 0x50 && bytes[1] === 0x4b && packageHasPart(bytes, 'ppt/presentation.xml'),
  read: (bytes) => readPptx(bytes),
};
