// Legacy `.ppt` reader (PPT-1..8) — the DocumentReader that sniffs a PowerPoint
// 97–2003 binary file (an OLE2/CFB container with a `PowerPoint Document` stream)
// and reads each slide's text into the same FlowDoc the OOXML pptx reader
// produces, so the whole render pipeline (projection → PDF/SVG/HTML, re-write to
// .docx) works on a legacy `.ppt` the way it already does for `.xls` and `.doc`.
// The shared CFB container reader (`src/core/ole`) is the keystone all three reuse.
//
// Like pptxReader, each slide becomes one page at the deck size. PPT-2 adds run
// formatting (bold/italic/underline/size/colour from the StyleTextPropAtom) and
// paragraph alignment/indent level; PPT-3 reads embedded images; PPT-4 positions a
// shape that carries a slide anchor as a floating ShapeBlock (text) / ImageBlock
// (picture), falling back to reading-order flow for un-anchored shapes; PPT-5 reads
// decorative autoshapes (preset geometry + literal fill/line); PPT-6 resolves a
// shape's scheme-relative fill/line colour through the slide's colour scheme;
// PPT-7 reads a freeform's exact custom geometry (pVertices + pSegmentInfo); PPT-8
// resolves a system colour (fSysIndex) through the default Windows scheme. The only
// colour left unresolved is a palette-relative one (which a real `.ppt` shape
// essentially never uses).

import type {
  Alignment,
  BehindPicture,
  BodyElement,
  FloatAnchor,
  ImageBlock,
  Paragraph,
  ParagraphProperties,
  Run,
  RunProperties,
  ShapeBlock,
  ShapeFill,
  ShapeShadow,
  ShapeTransform,
  UnderlineStyle,
} from '@/core/document-model';
import type { TextRectInsets } from '@/core/drawingml/preset-geometry';
import type { DocumentReader, ReadOptions, ReadResult } from '@/core/ir/adapters';
import type { FlowDoc } from '@/core/ir/flow';
import type { Pt } from '@/core/ir/units';
import type { Loss } from '@/core/ir';
import type {
  PptAutoShape,
  PptBackground,
  PptContent,
  PptImage,
  PptParagraph,
  PptRect,
  PptRun,
  PptShape,
} from '@/pptx/ppt/ppt-text';

import type { BulletPicture } from '@/core/drawingml/picture-bullet';
import { FEATURES, ResourceStore, pt } from '@/core/ir';
import { isTurned } from '@/core/drawingml/group-turn';
import { tellOfUpright } from '@/core/drawingml/undrawn';
import { tellOnce } from '@/core/drawingml/shape-losses';
import { officeGradient } from '@/core/drawingml/office-shade';
import {
  DEFAULT_INSET_LR_PT,
  DEFAULT_INSET_TB_PT,
  gradientToSolid,
  shapeTextRect,
} from '@/core/drawingml/shape-render';
import {
  pictureAspect,
  pictureBulletRuns,
  unreadBulletLoss,
} from '@/core/drawingml/picture-bullet';
import { cropInFrame, pictureInFrame } from '@/core/drawingml/picture-frame';
import { withSymbolsRead } from '@/core/drawingml/symbol-text';
import { knockOutColor } from '@/core/images';
import { wordlessLineProps } from '@/pptx/blank-line';
import { inPaintOrder } from '@/pptx/paint-order';
import { behindPicture } from '@/pptx/picture-back';
import { DEFAULT_TAB_PT } from '@/pptx/placeholder-cascade';
import { textScript } from '@/pptx/sp-helpers';
import { isCfb, openCfb } from '@/core/ole/cfb';
import {
  customGeometryOf,
  isLineShapeType,
  shapeLineOf,
  textAnchorCentred,
  textAnchorOf,
} from '@/core/ole/office-art';
import { legacyGeometry } from '@/core/ole/legacy-shapes';
import { isEmf } from '@/core/metafile/emf';
import { isWmf } from '@/core/metafile/wmf';
import { EMPTY_STYLE_SHEET, resolveBodyStyles } from '@/core/style-cascade';
import { extractPptContent, paragraphText } from '@/pptx/ppt/ppt-text';
import { turnedBox } from '@/core/ole/art-place';

const ZERO_WIDTH_SPACE = '​';

// PowerPoint's default deck: 10in × 7.5in (4:3) in points, the fallback when the
// DocumentAtom gives no usable slide size.
const DEFAULT_SLIDE_W = 720;
const DEFAULT_SLIDE_H = 540;
// A half-inch margin insets the reading-order fallback content off the page edge;
// positioned shapes anchor page-relative and so are unaffected by it.
const SLIDE_MARGIN = 36;
// A quarter-inch indent per bullet/outline level (mirrors the .doc list reader).
const LEVEL_INDENT_PT = 18;
const HALF_TURN_60K = 180 * 60000;

// A legacy `.ppt` is an OLE2 container with a `PowerPoint Document` stream. The
// check also keeps a `.xls`/`.doc` (or an encrypted OOXML, also a CFB) from
// mis-routing here.
function looksLikePpt(bytes: Uint8Array): boolean {
  if (!isCfb(bytes)) return false;
  try {
    return openCfb(bytes).hasStream('PowerPoint Document');
  } catch {
    return false;
  }
}

// The slide text, its run/paragraph formatting, embedded images, per-shape
// placement, decorative autoshapes (preset and freeform geometry) and their
// fill/line colour — literal, scheme- or system-resolved — are read. Reported
// (degraded, keyed on text) so a caller's loss report is honest about the format.
const PPT_TEXT_LOSS: Loss = {
  severity: 'degraded',
  feature: FEATURES.text,
  detail:
    "legacy .ppt: each slide's text (with run formatting — bold/italic/underline/size/colour — and paragraph alignment/indent), embedded images, per-shape placement and decorative autoshapes (preset or exact freeform geometry with literal, scheme- or system-resolved fill/line colours) are read into one page per slide (re-save as .pptx for full fidelity)",
};

const PPT_DATE_LOSS: Loss = {
  severity: 'dropped',
  feature: FEATURES.text,
  detail:
    'a date that follows the day the presentation is opened is left empty: the file does not state it, and `now` tells it in US English only',
};

const hiddenSlidesLoss = (hidden: number): Loss => ({
  severity: 'dropped',
  feature: FEATURES.text,
  detail: `${String(hidden)} hidden slide(s) omitted`,
});

const PPT_ENCRYPTED_LOSS: Loss = {
  severity: 'dropped',
  feature: FEATURES.text,
  detail: 'legacy .ppt is encrypted/obfuscated — its text cannot be read',
};

/**
 * Read a legacy `.ppt` (PowerPoint 97–2003 OLE2/CFB) into the same
 * {@link FlowDoc} the OOXML pptx reader produces: one page per slide at the deck
 * size, with each slide's text (run + paragraph formatting), embedded images,
 * per-shape placement and decorative autoshapes. Always reports a
 * {@link Loss} — degraded (the format is read best-effort; re-save as `.pptx` for
 * full fidelity), or dropped when the file is encrypted/obfuscated — and another
 * for a date that follows the day the deck is opened, where it is left empty, for the
 * slides the deck hides, which are left out as those of a `.pptx` are, and for
 * a bullet's picture that cannot be read.
 *
 * @param bytes   The raw `.ppt` (CFB) bytes.
 * @param options Its `now` is the day such a date tells.
 * @returns The {@link FlowDoc} plus the loss report.
 */
export function readPpt(bytes: Uint8Array, options: ReadOptions = {}): ReadResult<FlowDoc> {
  const content = extractPptContent(bytes, options.now);
  const width = pt(content.slideWidthPt ?? DEFAULT_SLIDE_W);
  const height = pt(content.slideHeightPt ?? DEFAULT_SLIDE_H);
  const resources = new ResourceStore();
  const losses: Array<Loss> = [];
  const body = buildBody(content, resources, width, height, losses);

  const doc: FlowDoc = {
    kind: 'flow',
    // PowerPoint stands no line by its bullet (probe i9m).
    markersStand: false,
    body: resolveBodyStyles(body, EMPTY_STYLE_SHEET),
    sections: [],
    section: {
      pageSize: { width, height },
      margins: {
        top: pt(SLIDE_MARGIN),
        right: pt(SLIDE_MARGIN),
        bottom: pt(SLIDE_MARGIN),
        left: pt(SLIDE_MARGIN),
      },
      headers: [],
      footers: [],
    },
    styles: EMPTY_STYLE_SHEET,
    resources,
  };
  const lacksDate = content.slides.some((slide) =>
    slide.shapes.some((shape) => shape.paragraphs?.some((p) => p.lacksDate)),
  );
  return {
    doc,
    losses: [
      content.encrypted ? PPT_ENCRYPTED_LOSS : PPT_TEXT_LOSS,
      ...(lacksDate ? [PPT_DATE_LOSS] : []),
      ...(content.hiddenSlides === undefined ? [] : [hiddenSlidesLoss(content.hiddenSlides)]),
      ...losses,
    ],
    ...(lacksDate && !options.now ? { dated: (now) => readPpt(bytes, { now }) } : {}),
  };
}

// One page per slide. A shape carrying an anchor is positioned (a floating
// ShapeBlock for text, a floating ImageBlock for a picture); an un-anchored shape
// flows in reading order. The page break sits on a paragraph (the layout honors it
// only there): an in-flow-first slide breaks on its first paragraph, a floating-
// only slide gets a breaking anchor paragraph to force its page.
function buildBody(
  content: PptContent,
  resources: ResourceStore,
  pageW: Pt,
  pageH: Pt,
  losses: Array<Loss>,
): Array<BodyElement> {
  const body: Array<BodyElement> = [];
  const read = new Map<PptImage, BulletPicture | undefined>();
  const bulletPicture: SlideLook['bulletPicture'] = (image) => {
    if (!read.has(image)) {
      const aspect = pictureAspect(image.bytes);
      if (aspect === undefined) losses.push(unreadBulletLoss());
      read.set(
        image,
        aspect === undefined ? undefined : { resource: resources.put(image.bytes), aspect },
      );
    }
    return read.get(image);
  };
  content.slides.forEach((slide, slideIndex) => {
    const inFlowParas: Array<BodyElement> = [];
    const inFlowImages: Array<BodyElement> = [];
    const floats: Array<BodyElement> = [];
    // The background is laid first and behind: everything the slide draws sits
    // on it, and the page itself shows through only where there is none.
    if (slide.background) {
      const backdrop = slideBackdrop(slide.background, resources, pageW, pageH);
      if (backdrop) floats.push(backdrop);
    }
    const look: SlideLook = { bulletPicture, isDark: isDarkGround(slide.background) };
    for (const shape of slide.shapes) {
      if (shape.rectPt) {
        const hasWords = shape.paragraphs?.some((p) => paragraphText(p).length > 0) === true;
        // What of the shape lies on top is what is clicked on.
        const link = shape.link && !hasWords ? { link: shape.link } : {};
        // The box first, then the picture, then the words on top of both.
        const box =
          shape.autoShape && positionedAutoShape(shape.rectPt, shape.autoShape, resources);
        const picture =
          shape.image && positionedImage(shape.rectPt, shape.image, resources, turnOf(shape));
        if (box && picture) {
          const { image, behind } = picture;
          floats.push(
            { kind: 'shape', shape: behindPicture(box, behind) },
            { kind: 'image', image: { ...image, ...link } },
          );
        } else if (box && !shape.image) floats.push({ kind: 'shape', shape: { ...box, ...link } });
        else if (picture) floats.push({ kind: 'image', image: { ...picture.image, ...link } });
        if (hasWords) {
          floats.push(positionedTextShape(shape.rectPt, shape, look));
          if (shape.runsDown === true) {
            const words = (shape.paragraphs ?? []).map(paragraphText).join('\n');
            tellOfUpright(words, tellOnce(losses));
          }
        }
      } else {
        for (const para of shape.paragraphs ?? []) {
          if (paragraphText(para).length > 0) inFlowParas.push(flowParagraph(para, look));
        }
        if (shape.image) {
          const block = inFlowImage(shape.image, resources);
          if (block) inFlowImages.push(block);
        }
      }
    }
    // In-flow text reads before in-flow pictures (a slide's outline then its media).
    const slideBody: Array<BodyElement> = [];
    pushSlide(slideBody, [...inFlowParas, ...inFlowImages], inPaintOrder(floats), slideIndex > 0);
    body.push(...(slide.bookmarks ? openingUnder(slide.bookmarks, slideBody) : slideBody));
  });
  if (body.length === 0) body.push(anchorParagraph(false));
  return body;
}

/** A slide's elements with its bookmarks on the first paragraph, which is its first element but for a picture. */
function openingUnder(
  bookmarks: ReadonlyArray<string>,
  slide: ReadonlyArray<BodyElement>,
): ReadonlyArray<BodyElement> {
  const at = slide.findIndex((el) => el.kind === 'paragraph');
  return slide.map((el, i) =>
    i === at && el.kind === 'paragraph' ? { ...el, paragraph: { ...el.paragraph, bookmarks } } : el,
  );
}

// Append one slide's elements with the page break on a paragraph.
function pushSlide(
  body: Array<BodyElement>,
  inFlow: Array<BodyElement>,
  floats: Array<BodyElement>,
  breakBefore: boolean,
): void {
  if (inFlow.length === 0 && floats.length === 0) {
    body.push(anchorParagraph(breakBefore));
    return;
  }
  if (inFlow.length > 0) {
    const first = inFlow[0]!;
    if (breakBefore && first.kind === 'paragraph') {
      inFlow[0] = {
        kind: 'paragraph',
        paragraph: {
          ...first.paragraph,
          properties: { ...first.paragraph.properties, pageBreakBefore: true },
        },
      };
    } else if (breakBefore) {
      body.push(anchorParagraph(true));
    }
    body.push(...inFlow);
  } else {
    // Floating-only slide: an in-flow anchor forces the page the floats land on.
    body.push(anchorParagraph(breakBefore));
  }
  body.push(...floats);
}

/** What a paragraph has from the slide it is on. */
interface SlideLook {
  /** The picture of a bullet, or `undefined` for one that cannot be read. */
  readonly bulletPicture: (image: PptImage) => BulletPicture | undefined;
  /** Whether its ground is dark, for the colour of the shadow of letters. */
  readonly isDark: boolean;
}

function flowParagraph(para: PptParagraph, look: SlideLook): BodyElement {
  const text = paragraphText(para);
  // The mark has a line to itself in an empty paragraph, which draws no bullet,
  // and after a line break at the end: a line as tall as the mark.
  const mark = wordlessLineProps(
    para.runs.map((r) => toRun(r, look)),
    para.mark && toRun(para.mark, look).properties,
  );
  return {
    kind: 'paragraph',
    paragraph: {
      properties: {
        ...toParaProperties(para, false),
        ...(mark && Object.keys(mark).length > 0 ? { runProperties: mark } : {}),
      },
      runs: text.length === 0 ? [] : bulletedRuns(para, look),
      ...listPlace(para),
    },
  };
}

// The place in its list of a paragraph, where that is not a bullet of the outer level.
function listPlace({ level = 0, number }: PptParagraph): Partial<Pick<Paragraph, 'listPlace'>> {
  if (level === 0 && number === undefined) return {};
  return { listPlace: { level, ...(number !== undefined ? { number } : {}) } };
}

// §2.9.20 — a bulleted paragraph draws its bullet before its words. Stated as a
// character rather than a list, it goes in front as one, which is what every
// reader shows and what the outline levels are indented for.
function bulletedRuns(para: PptParagraph, look: SlideLook): Array<Run> {
  const runs = para.runs.flatMap((r) => withSymbolsRead(toRun(r, look), r.symbolFontFamily));
  const picture = para.bulletPicture && look.bulletPicture(para.bulletPicture);
  const bullet = para.bullet ?? (para.bulletPicture ? '•' : undefined);
  if (bullet === undefined) return runs;
  // …and not raised where its first word is, nor ruled, nor part of its link.
  const { link: _link, ...led } = para.runs[0] ?? { text: '' };
  const {
    bold: _b,
    italic: _i,
    underline: _ruled,
    verticalAlign: _align,
    scriptRise: _rise,
    ...first
  } = toRun(led, look).properties;
  // …in the face its bulletFontRef names, where that is no symbol face, and at
  // the size its bulletSize states: a percentage of the first run's, or points.
  const textSize = first.fontSizePt;
  const sizePt =
    para.bulletSize === undefined
      ? undefined
      : para.bulletSize < 0
        ? -para.bulletSize
        : textSize === undefined
          ? undefined
          : (textSize * para.bulletSize) / 100;
  const rest = {
    ...first,
    ...(para.bulletFont
      ? { fontFamily: { ...first.fontFamily, ascii: para.bulletFont, hAnsi: para.bulletFont } }
      : {}),
    ...(sizePt !== undefined ? { fontSizePt: pt(sizePt) } : {}),
    ...(para.bulletColorHex !== undefined ? { colorHex: para.bulletColorHex } : {}),
  };
  // The bullet sits at the paragraph's FIRST-LINE indent and its words at the
  // body indent, or right behind it where it reaches that far, as a .pptx's.
  // The tab or the space is for the formats that lay nothing out.
  const hang = hangOf(para);
  if (picture) return [...pictureBulletRuns(picture, rest, pt(hang)), ...runs];
  const gap = hang > 0 ? '\t' : ' ';
  // A list marker, as a .pptx's bullet is: PowerPoint stands no line by it,
  // whatever its size (see `FlowDoc.markersStand`).
  const marker = {
    text: `${bullet}${gap}`,
    properties: rest,
    listMarker: true as const,
    listMarkerIndentPt: pt(hang),
  };
  return [marker, ...runs];
}

// A slide's background → a page-sized shape behind the content. A picture
// background is stretched over the whole slide, which is what `stretch` means.
function slideBackdrop(
  bg: PptBackground,
  resources: ResourceStore,
  pageW: Pt,
  pageH: Pt,
): BodyElement | undefined {
  const fill = backdropFill(bg, resources);
  if (!fill) return undefined;
  return {
    kind: 'shape',
    shape: {
      float: {
        wrap: 'none',
        behind: true,
        posH: { relativeFrom: 'page', offsetPt: pt(0) },
        posV: { relativeFrom: 'page', offsetPt: pt(0) },
      },
      width: pageW,
      height: pageH,
      geometry: { kind: 'preset', preset: 'rect', adjust: new Map() },
      fill,
      paragraphProperties: {},
    },
  };
}

function backdropFill(bg: PptBackground, resources: ResourceStore): ShapeFill | undefined {
  if (bg.image) {
    return {
      kind: 'picture',
      imageResource: resources.put(bg.image.bytes),
      // MS-ODRAW §2.3.7.13 — a texture's grid is centred on the shape, where
      // DrawingML's is pinned to its top-left corner.
      ...(bg.imageTiled ? { tiled: true, tileFromCentre: true } : {}),
    };
  }
  if (bg.gradient) {
    return { kind: 'gradient', gradient: officeGradient(bg.gradient) };
  }
  return bg.fillColorHex ? { kind: 'solid', colorHex: bg.fillColorHex } : undefined;
}

// A page-relative float anchor at the shape's slide rectangle (slide coords = page
// coords on a margin-positioned canvas).
function floatAt(rect: PptRect): FloatAnchor {
  return {
    wrap: 'none',
    posH: { relativeFrom: 'page', offsetPt: pt(rect.x) },
    posV: { relativeFrom: 'page', offsetPt: pt(rect.y) },
  };
}

// A positioned text box: a borderless, fill-less ShapeBlock at the shape rectangle,
// its paragraphs where its anchorText stands them (textAnchorOf), at the top
// where it states none. Every box stood its words at the top, so 23884's
// centred labels and 2cade576's title, set at the foot of its box, rode up.
function positionedTextShape(rect: PptRect, words: PptShape, look: SlideLook): BodyElement {
  const { textInsetsPt: insets, textAnchor, link } = words;
  const centred = words.wordArt === true;
  const transform = turnOf({ rotationDeg: words.rotationDeg ?? 0 });
  // …turned over with a box that is flipped top to bottom, as in a .pptx: the
  // trapezoids of 41246-2's pyramid are, and turn their words by half again.
  const turns = centred ? 0 : ((words.textTurns ?? 0) + (words.flipV === true ? 2 : 0)) % 4;
  const own = turnedBox(rect, transform);
  const area = centred ? null : textRectOf(words.autoShape, own);
  // Words on their head turn about the middle of the box, and their area with them.
  const within =
    area && turns === 2
      ? { left: area.right, top: area.bottom, right: area.left, bottom: area.top }
      : area;
  // The insets the shape states count from its text rectangle; a side it
  // leaves unstated keeps the default.
  const inset = (stated: number | undefined, usual: number, rectPt = 0): Pt | undefined =>
    rectPt > 0 ? pt((stated ?? usual) + rectPt) : stated === undefined ? undefined : pt(stated);
  const insetLeft = inset(insets?.left, DEFAULT_INSET_LR_PT, within?.left);
  const insetTop = inset(insets?.top, DEFAULT_INSET_TB_PT, within?.top);
  const insetRight = inset(insets?.right, DEFAULT_INSET_LR_PT, within?.right);
  const insetBottom = inset(insets?.bottom, DEFAULT_INSET_TB_PT, within?.bottom);
  const shape: ShapeBlock = {
    float: floatAt(own),
    width: pt(own.w),
    height: pt(own.h),
    ...(isTurned(transform) ? { transform } : {}),
    geometry: { kind: 'preset', preset: 'rect', adjust: new Map() },
    fill: { kind: 'none' },
    text: {
      // Every paragraph, the empty ones too: each takes a line, and a box set
      // at its foot or in its middle stands its words by all of them, as
      // 41246-2's list keeps its gaps between pairs.
      content: (words.paragraphs ?? []).map((p) => flowParagraph(p, look)),
      // WordArt IS its box: the word sits in the middle of it.
      anchor: centred ? 'ctr' : textAnchor !== undefined ? textAnchorOf(textAnchor) : 't',
      // …and a *Centered kind stands the text's own bounds in the middle of
      // the box across: 41246-2's pyramid labels, left-aligned, stand in the
      // middle of their bands, where we set them at the left.
      ...(!centred && textAnchor !== undefined && textAnchorCentred(textAnchor)
        ? { anchorCtr: true }
        : {}),
      ...(insetLeft !== undefined ? { insetLeft } : {}),
      ...(insetTop !== undefined ? { insetTop } : {}),
      ...(insetRight !== undefined ? { insetRight } : {}),
      ...(insetBottom !== undefined ? { insetBottom } : {}),
      ...(words.noWrap === true ? { noWrap: true } : {}),
      ...(turns === 1 ? { vertical: 'vert' as const } : {}),
      ...(turns === 2 ? { rotation60k: HALF_TURN_60K } : {}),
      ...(turns === 3 ? { vertical: 'vert270' as const } : {}),
      ...(turns === 1 && words.runsDown === true ? { uprightEastAsian: true as const } : {}),
    },
    ...(link ? { link } : {}),
    paragraphProperties: {},
  };
  return { kind: 'shape', shape };
}

// The part of an autoshape its words are set in, as insets from its box: the
// text rectangle of what draws its type, where PowerPoint sets a .pptx's
// (shapeTextRect). A flip mirrors the rectangle; the words stay level.
function textRectOf(auto: PptAutoShape | undefined, box: PptRect): TextRectInsets | null {
  const geometry =
    auto && !auto.geometry ? legacyGeometry(auto.shapeType, box.w, box.h, auto.adjust) : undefined;
  if (!auto || !geometry) return null;
  const r = shapeTextRect(geometry, box.w, box.h);
  return (
    r && {
      left: auto.flipH ? r.right : r.left,
      right: auto.flipH ? r.left : r.right,
      top: auto.flipV ? r.bottom : r.top,
      bottom: auto.flipV ? r.top : r.bottom,
    }
  );
}

/**
 * A positioned picture: a floating ImageBlock filling the shape's rectangle, or
 * the part of it that a crop past the picture's own edges leaves.
 */
function positionedImage(
  rect: PptRect,
  image: PptImage,
  resources: ResourceStore,
  transform: ShapeTransform,
): { readonly image: ImageBlock; readonly behind: BehindPicture } | undefined {
  // A raster must decode before it is placed; a METAFILE has no pixels to
  // count — it is a drawing program, and the anchor already says how big to
  // draw it. Gated on pixels, every EMF/WMF on a slide vanished.
  if (!isMetafile(image.bytes) && !imagePixelSize(image.bytes)) return undefined;
  const own = turnedBox(rect, transform);
  const frame = { x: own.x, y: own.y, width: own.w, height: own.h };
  const { crop, part } = cropInFrame(image.crop);
  const { x, y, width, height } = pictureInFrame(frame, part, transform);
  const resource = resources.put(drawnBytes(image));
  return {
    image: {
      float: floatAt({ x, y, w: width, h: height }),
      resource,
      width: pt(width),
      height: pt(height),
      ...transform,
      ...image.tints,
      ...(crop ? { crop } : {}),
      paragraphProperties: {},
    },
    behind: {
      resource,
      ...(part ? { imageFillRect: part } : {}),
      ...(crop ? { imageCrop: crop } : {}),
    },
  };
}

// How a shape is mirrored and turned, in DrawingML's terms.
function turnOf(shape: Pick<PptShape, 'rotationDeg' | 'flipH' | 'flipV'>): ShapeTransform {
  const turn = Math.round((shape.rotationDeg ?? 0) * 60000) % 21600000;
  return {
    ...(turn !== 0 ? { rotation60k: turn < 0 ? turn + 21600000 : turn } : {}),
    ...(shape.flipH ? { flipH: true } : {}),
    ...(shape.flipV ? { flipV: true } : {}),
  };
}

// A decorative autoshape → a positioned vector ShapeBlock with its preset geometry
// (or its exact freeform geometry — PPT-7) and any literal fill / line colour.
function positionedAutoShape(
  anchor: PptRect,
  auto: PptAutoShape,
  resources: ResourceStore,
): ShapeBlock {
  const transform = turnOf(auto);
  const rect = turnedBox(anchor, transform);
  // A line, an arc or a connector is a stroke with no area to fill.
  const line = isLineShapeType(auto.shapeType);
  // MS-ODRAW §2.3.7.1 — a shaded fill is two colours and a direction, which is
  // the same gradient every other reader in here already draws.
  const fill: ShapeFill = line
    ? { kind: 'none' }
    : auto.image
      ? {
          kind: 'picture',
          imageResource: resources.put(auto.image.bytes),
          ...(auto.imageTiled ? { tiled: true, tileFromCentre: true } : {}),
          ...(auto.tileSizePt ? { tileSizePt: auto.tileSizePt } : {}),
        }
      : auto.gradient
        ? {
            kind: 'gradient',
            gradient: officeGradient(auto.gradient),
          }
        : auto.fillColorHex
          ? {
              kind: 'solid',
              colorHex: auto.fillColorHex,
              ...(auto.fillAlpha !== undefined ? { alpha: auto.fillAlpha } : {}),
            }
          : { kind: 'none' };
  return {
    float: floatAt(rect),
    width: pt(rect.w),
    height: pt(rect.h),
    geometry: auto.geometry
      ? customGeometryOf(auto.geometry)
      : (legacyGeometry(auto.shapeType, rect.w, rect.h, auto.adjust) ?? {
          kind: 'preset',
          preset: 'rect',
          adjust: new Map(),
        }),
    fill,
    ...(auto.line ? { line: shapeLineOf(auto.line) } : {}),
    ...(isTurned(transform) ? { transform } : {}),
    paragraphProperties: {},
  };
}

// An un-anchored picture → an in-flow ImageBlock sized from its intrinsic pixels
// (at 96 dpi); the layout engine clamps the width to the page. The dimensions come
// from the PNG/JPEG header directly, which also gates out formats the renderer
// cannot embed (a metafile, say).
function inFlowImage(image: PptImage, resources: ResourceStore): BodyElement | undefined {
  // Only a raster flows: an un-anchored metafile has neither pixels to size it
  // nor a rectangle to place it, and every guess at a box put 23884's slides
  // onto twice the pages the reference prints.
  const size = imagePixelSize(image.bytes);
  if (!size) return undefined;
  const block: ImageBlock = {
    resource: resources.put(drawnBytes(image)),
    width: pt(size.w * 0.75),
    height: pt(size.h * 0.75),
    ...(image.crop ? { crop: image.crop } : {}),
    ...image.tints,
    paragraphProperties: {},
  };
  return { kind: 'image', image: block };
}

/**
 * The bytes a picture is actually DRAWN from.
 *
 * §2.3.23 `pictureTransparent` names a colour the picture is drawn without, and
 * a raster carries no alpha channel to say so — so the knock-out is baked into
 * bytes of its own. The resource store hashes content, so two shapes knocking
 * different colours out of the same blip stay two resources by themselves, and
 * one that knocks out nothing keeps the bytes it arrived with.
 *
 * @param image The picture as the shape states it.
 * @returns The bytes to store, knocked out where the shape asks for it.
 */
function drawnBytes(image: PptImage): Uint8Array {
  if (image.transparentHex === undefined || isMetafile(image.bytes)) return image.bytes;
  return knockOutColor(image.bytes, image.transparentHex) ?? image.bytes;
}

// Whether the bytes are a metafile the layout can replay (MS-EMF / MS-WMF).
function isMetafile(d: Uint8Array): boolean {
  return isEmf(d) || isWmf(d);
}

// Intrinsic pixel dimensions from a PNG (IHDR) or JPEG (SOF) header, or undefined
// when the bytes are neither (so the picture is skipped rather than mis-sized).
function imagePixelSize(d: Uint8Array): { w: number; h: number } | undefined {
  if (d.length >= 24 && d[0] === 0x89 && d[1] === 0x50 && d[2] === 0x4e && d[3] === 0x47) {
    const w = u32be(d, 16);
    const h = u32be(d, 20);
    return w > 0 && h > 0 ? { w, h } : undefined;
  }
  if (d.length >= 4 && d[0] === 0xff && d[1] === 0xd8) {
    let off = 2;
    while (off + 9 < d.length) {
      if (d[off] !== 0xff) {
        off++;
        continue;
      }
      const marker = d[off + 1]!;
      if (
        marker >= 0xc0 &&
        marker <= 0xcf &&
        marker !== 0xc4 &&
        marker !== 0xc8 &&
        marker !== 0xcc
      ) {
        const h = (d[off + 5]! << 8) | d[off + 6]!;
        const w = (d[off + 7]! << 8) | d[off + 8]!;
        return w > 0 && h > 0 ? { w, h } : undefined;
      }
      const len = (d[off + 2]! << 8) | d[off + 3]!;
      if (len < 2) break;
      off += 2 + len;
    }
  }
  return undefined;
}

function u32be(d: Uint8Array, o: number): number {
  return ((d[o]! << 24) | (d[o + 1]! << 16) | (d[o + 2]! << 8) | d[o + 3]!) >>> 0;
}

/** [MS-PPT] SlideContainer's ground, dark or light by its luma; a picture counts as light. */
function isDarkGround(ground: PptBackground | undefined): boolean {
  const hex = ground?.gradient
    ? gradientToSolid(officeGradient(ground.gradient))
    : ground?.fillColorHex;
  if (hex === undefined) return false;
  const [r = 0, g = 0, b = 0] = [0, 2, 4].map((at) => parseInt(hex.slice(at, at + 2), 16));
  return 0.299 * r + 0.587 * g + 0.114 * b < 128;
}

/**
 * The shadow of letters whose CFStyle has the `shadow` bit, which states neither a colour
 * nor a place. As in the decks PowerPoint made .pptx of (45541_Header, 45545_Comment,
 * alterman_security, tdf131554, tdf169088): three points off and three soft, silver on a
 * light ground, on a dark one black, and white under black letters.
 */
function letterShadow(colorHex: string | undefined, isDark: boolean): ShapeShadow {
  const onDark = colorHex === '000000' ? 'FFFFFF' : '000000';
  const off = 3 * Math.SQRT1_2;
  return { dxPt: off, dyPt: off, blurPt: 3, alpha: 1, colorHex: isDark ? onDark : 'C0C0C0' };
}

function toRun(r: PptRun, look: SlideLook): Run {
  // Linked words are ruled and in the scheme's colour for them, over their own.
  const underline: UnderlineStyle | undefined = r.underline || r.link ? 'single' : undefined;
  const colorHex = r.link?.colorHex ?? r.colorHex;
  const properties: RunProperties = {
    ...(r.bold ? { bold: true } : {}),
    ...(r.italic ? { italic: true } : {}),
    ...(underline ? { underline } : {}),
    ...(r.sizePt ? { fontSizePt: pt(r.sizePt) } : {}),
    ...(r.fontFamily || r.eastAsianFontFamily
      ? {
          fontFamily: {
            ...(r.fontFamily ? { ascii: r.fontFamily, hAnsi: r.fontFamily } : {}),
            ...(r.eastAsianFontFamily ? { eastAsia: r.eastAsianFontFamily } : {}),
          },
        }
      : {}),
    ...(colorHex ? { colorHex } : {}),
    ...(r.shadow ? { letterShadow: letterShadow(colorHex, look.isDark) } : {}),
    ...(r.eastAsianLang ? { eastAsianLang: r.eastAsianLang } : {}),
    ...(r.positionPct !== undefined ? textScript(r.positionPct / 100) : {}),
  };
  return { text: r.text, properties, ...r.link?.target };
}

function toParaProperties(p: PptParagraph, breakBefore: boolean): ParagraphProperties {
  // §2.9.20 — a paragraph reads right to left only when it or its master's
  // level says so; PowerPoint does not guess from the letters (probe rd2). Its
  // alignment names a side of the box whatever the direction, and a `bidi`
  // paragraph's "left" is its start, so the side is stored crossed over.
  const rtl = p.rtl === true;
  const side =
    p.align === 0 && rtl ? 'left' : p.align !== undefined ? alignmentFrom(p.align) : undefined;
  const alignment = rtl && side === 'left' ? 'right' : rtl && side === 'right' ? 'left' : side;
  const level = p.level ?? 0;
  // §2.9.20 — a paragraph placed by its own margins is placed by them; only one
  // that states none (nor inherits any from its master) falls back to a flat
  // indent per outline level.
  const leftPt = p.leftMarginPt ?? (level > 0 ? level * LEVEL_INDENT_PT : undefined);
  // …its first line never outside the box's text, as a .pptx's.
  const firstPt = p.indentPt !== undefined ? Math.max(0, p.indentPt) - (leftPt ?? 0) : undefined;
  const tabbed = p.runs.some((r) => r.text.includes('\t'));
  return {
    ...(breakBefore ? { pageBreakBefore: true } : {}),
    ...(alignment ? { alignment } : {}),
    bidi: rtl,
    ...(leftPt !== undefined ? { indentLeft: pt(leftPt) } : {}),
    ...(firstPt !== undefined && firstPt !== 0 ? { indentFirstLine: pt(firstPt) } : {}),
    ...(tabbed ? { defaultTabStopPt: p.defaultTabPt ? pt(p.defaultTabPt) : DEFAULT_TAB_PT } : {}),
    ...(tabbed && p.tabs
      ? { tabs: p.tabs.map((t) => ({ ...t, positionPt: pt(t.positionPt) })) }
      : {}),
    ...(p.spaceBeforePt !== undefined ? { spacingBefore: pt(p.spaceBeforePt) } : {}),
    ...(p.spaceAfterPt !== undefined ? { spacingAfter: pt(p.spaceAfterPt) } : {}),
    // §2.2.20 — a percentage of the line's height, and the model's `auto` rule
    // states the same thing as a multiple of the 12pt single line it counts in;
    // or, below 0, the line's height in eighths of a point.
    ...(p.lineSpacing !== undefined && p.lineSpacing !== 0
      ? p.lineSpacing > 0
        ? { spacingLineRule: 'auto' as const, spacingLine: pt((p.lineSpacing / 100) * 12) }
        : { spacingLineRule: 'exact' as const, spacingLine: pt(-p.lineSpacing / 8) }
      : {}),
  };
}

/** How far LEFT of its body the paragraph's first line starts, in points: a bullet's hang. */
function hangOf(p: PptParagraph): number {
  return p.indentPt !== undefined && p.leftMarginPt !== undefined
    ? Math.max(0, p.leftMarginPt - p.indentPt)
    : 0;
}

// PowerPoint TextAlignmentEnum → the document-model alignment (0 = left default).
function alignmentFrom(a: number): Alignment | undefined {
  switch (a) {
    case 1:
      return 'center';
    case 2:
      return 'right';
    case 3:
    case 6: // justifyLow ≈ justify
      return 'both';
    case 4:
    case 5: // thaiDistributed ≈ distribute
      return 'distribute';
    default:
      return undefined;
  }
}

// An (otherwise empty) page anchor: a single zero-width-space run gives the page
// one line so it is actually emitted.
function anchorParagraph(breakBefore: boolean): BodyElement {
  return {
    kind: 'paragraph',
    paragraph: {
      properties: breakBefore ? { pageBreakBefore: true } : {},
      runs: [{ text: ZERO_WIDTH_SPACE, properties: {} }],
    },
  };
}

/**
 * The {@link DocumentReader} for legacy `.ppt`: sniffs an OLE2/CFB container with
 * a `PowerPoint Document` stream (which also keeps an `.xls`/`.doc` or an
 * encrypted OOXML from mis-routing here) and reads it via {@link readPpt}.
 */
export const pptReader: DocumentReader<FlowDoc> = {
  id: 'ppt',
  produces: 'flow',
  supports: new Set([FEATURES.text]),
  sniff: looksLikePpt,
  read: readPpt,
};
