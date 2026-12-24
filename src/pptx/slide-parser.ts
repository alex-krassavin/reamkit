// E-PPTX PX1–PX5 — slide shapes → positioned FlowDoc elements.
//
// A PresentationML slide (p:cSld/p:spTree) is a canvas of shapes. Under Route A
// (epics.md) each shape becomes a floating element anchored at its EMU position,
// reusing the docx drawing model and DrawingML readers.
//   * PX1/PX2 — p:sp text boxes: own a:xfrm + direct a:rPr, else the placeholder
//     cascade (geometry + master p:txStyles) for a p:ph with no own transform.
//   * PX3 — p:pic floating images; p:sp visible geometry/fill/stroke (p:spPr).
//   * PX4 — p:graphicFrame: a c:chart floating ChartBlock or an a:tbl Table.
//   * PX5 — colours via the deck theme resolver; p:grpSp groups (a child→slide
//     transform). Backgrounds + theme wiring live in pptx-reader.
// Bullets/levels/alignment/anchor/autofit + hyperlinks come in PX6.

import type {
  Alignment,
  BehindPicture,
  BodyElement,
  Border,
  CellBorders,
  CellMerge,
  CellShading,
  ChartBlock,
  FloatAnchor,
  ImageBlock,
  LinkTarget,
  Paragraph,
  ParagraphProperties,
  Run,
  RunProperties,
  ShapeBlock,
  ShapeFill,
  ShapeGeometry,
  ShapeLine,
  ShapeTextBody,
  ShapeTransform,
  Table,
  TableCell,
  TableRow,
} from '@/core/document-model';
import type { ColorResolver } from '@/core/drawingml/colors';
import type { BulletPictures } from '@/core/drawingml/picture-bullet';
import type { TellUndrawn } from '@/core/drawingml/shape-losses';
import type { ThemeFonts } from '@/core/drawingml/theme-parser';
import type { Loss, Pt, ResourceId } from '@/core/ir';
import type { PoNode } from '@/core/po-helpers';
import type { AutoNumbering } from '@/pptx/auto-numbers';
import type { LevelBullet, PlaceholderCascade } from '@/pptx/placeholder-cascade';
import type { LinkResolver } from '@/pptx/slide-places';
import type { PlaceholderRef, ShapeBoxEmu } from '@/pptx/sp-helpers';

import type { TableStyleTheme } from '@/pptx/table-style';
import type { ThemeLine } from '@/core/drawingml/theme-line';
import { lineOver } from '@/core/drawingml/theme-line';
import { defaultColorResolver, placeholderColors, resolveColorNode } from '@/core/drawingml/colors';
import {
  blipLook,
  fillRectBox,
  fillRectCrop,
  parseFill,
  parseSrcRect,
} from '@/core/drawingml/fill-parser';
import {
  FULL_TURN_60K,
  carriedByGroup,
  isTurned,
  scaleOf,
  turnWithin,
} from '@/core/drawingml/group-turn';
import { withSharedSizes } from '@/core/drawingml/diagram/shared-size';
import { SIZED_WITH, UNFITTED } from '@/core/drawingml/diagram/to-drawing';
import { isHiddenObject } from '@/core/drawingml/hidden-object';
import { cameraTurn, shapeEffects, statesEffects } from '@/core/drawingml/shape-effects';
import { withComplexScriptFaces } from '@/core/drawingml/complex-script-text';
import { cropInFrame, pictureInFrame } from '@/core/drawingml/picture-frame';
import { pictureBulletRuns } from '@/core/drawingml/picture-bullet';
import { withSymbolsRead } from '@/core/drawingml/symbol-text';
import { followsPath, textWarp } from '@/core/drawingml/text-warp';
import {
  isUprightEastAsian,
  tellOfBody,
  tellOfCell,
  tellOfDirection,
  tellOfFrame,
  tellOfGroup,
  tellOfLetters,
  tellOfParagraph,
  tellOfPicture,
  tellOfTable,
} from '@/core/drawingml/undrawn';
import { fromSymbolFont, isSymbolFont } from '@/core/metafile/symbol-fonts';
import { resolveThemeFont } from '@/core/drawingml/theme-parser';
import { FEATURES, emuToPt, pt } from '@/core/ir';
import {
  poAttr,
  poChildren,
  poFindDescendant,
  poIntAttr,
  poIs,
  poPercentAttr,
  poTag,
  poText,
} from '@/core/po-helpers';
import {
  parseCustGeom,
  parseLine,
  parsePrstGeom,
  parseXfrm,
  statesFill,
  styleRefFill,
  styleRefFontColor,
  styleRefLine,
  withLentDirection,
  withStatedDirection,
} from '@/word/drawing-parser';
import { drawingFormulas, formulaSide } from '@/pptx/drawing-formula';
import { wordlessLineProps } from '@/pptx/blank-line';
import { behindPicture } from '@/pptx/picture-back';
import {
  DEFAULT_TAB_PT,
  lineSpacing,
  mergeBullet,
  parseBullet,
  spacingFractions,
  spacingFromLineFraction,
  statedColumns,
  tabProps,
} from '@/pptx/placeholder-cascade';
import {
  boxFromXfrm,
  layerRunProps,
  parsePh,
  parseXfrmBox,
  rPrToRunProps,
  settleRunProps,
} from '@/pptx/sp-helpers';
import {
  cellFill,
  cellShading,
  cellStyle,
  cellTextProps,
  lineBorder,
  tableStyleFlags,
  tableStyleId,
  textFace,
  withCellStyle,
  withoutFill,
} from '@/pptx/table-style';
import { AutoCount, DEFAULT_SCHEME, autoNumberText } from '@/pptx/auto-numbers';
import { linkedLook, textLinkOf } from '@/pptx/text-links';

const CHART_URI = 'http://schemas.openxmlformats.org/drawingml/2006/chart';
const OLE_URI = 'http://schemas.openxmlformats.org/presentationml/2006/ole';
const TABLE_URI = 'http://schemas.openxmlformats.org/drawingml/2006/table';
const DIAGRAM_URI = 'http://schemas.openxmlformats.org/drawingml/2006/diagram';

/**
 * Per-slide parsing context: the placeholder cascade (PX2), an image resolver
 * that turns a slide-scoped relationship id (`a:blip @r:embed`) into a
 * {@link ResourceId} (PX3a), and a chart resolver that parses a referenced chart
 * part (`c:chart @r:id`) and returns its document-unique key (PX4a). All optional
 * — a bare slide needs none.
 */
export interface SlideContext {
  readonly cascade?: PlaceholderCascade;
  /** A slide-scoped blip relationship id (`a:blip @r:embed`) → a stored resource (PX3a). */
  readonly resolveImage?: (relId: string) => ResourceId | undefined;
  /** The deck theme's fill style lists, for a `p:bgRef` on this slide. */
  readonly themeFills?: ThemeFillStyles;
  /**
   * §20.1.4.1.16 — the two typefaces the deck's theme names. A run states its
   * own by TOKEN (`+mn-lt`) more often than by name.
   */
  readonly themeFonts?: ThemeFonts;
  /** §20.1.4.1.21 `a:lnStyleLst` — the lines an `a:lnRef` indexes. */
  readonly themeLines?: ReadonlyArray<ThemeLine>;
  /** §20.1.4.1.15 `a:effectStyleLst` — the effects an `a:effectRef` indexes. */
  readonly themeEffects?: ReadonlyArray<PoNode>;
  /**
   * §19.3.1.43 — the slide's own background fill, which a shape marked
   * `useBgFill` is painted with.
   */
  readonly backgroundFill?: ShapeFill;
  /** The slide's size, which says WHERE that background lies under a shape. */
  readonly slideSize?: { readonly widthPt: Pt; readonly heightPt: Pt };
  /**
   * §19.3.2.4 — the picture an embedded object shows, by the `@spid` of its
   * shape in the slide's legacy VML drawing.
   */
  readonly resolveOlePreview?: (spid: string) => ResourceId | undefined;
  /**
   * §20.1.4.2.24 — the `a:tblStyle` a table names by GUID, from the deck's
   * `tableStyles.xml`. A table that names none wears none.
   */
  readonly resolveTableStyle?: (styleId: string | undefined) => PoNode | undefined;
  /** A chart relationship id (`c:chart @r:id`) → its document-unique key (PX4a). */
  readonly resolveChart?: (relId: string) => string | undefined;
  /**
   * The deck's colour resolver (master theme palette, PX5); defaults to the
   * Office palette when absent.
   */
  readonly colors?: ColorResolver;
  /** Where an `a:hlinkClick` leads (PX6). */
  readonly resolveHyperlink?: LinkResolver;
  /** The number of the slide, which a field of the text may show. */
  readonly slideNumber?: () => number | undefined;
  /** A bullet's picture (`a:buBlip/a:blip @r:embed`) and its proportions. */
  readonly bulletPicture?: BulletPictures;
  /**
   * A SmartArt data relationship (`dgm:relIds @r:dm`) → the diagram's pre-rendered
   * drawing override (its `dsp:spTree`) and the pictures it names, or `undefined`
   * when the file ships no override (E-SMARTART SA0).
   */
  readonly resolveDiagram?: (
    relId: string,
    frame: { readonly cx: number; readonly cy: number },
  ) => ResolvedDiagram | undefined;
  /**
   * Sink for graceful-degradation notices (E-SMARTART SA3): a SmartArt that
   * declares a diagram but ships no drawing override records a dropped-feature
   * {@link Loss} here rather than vanishing without a trace.
   */
  readonly onLoss?: (loss: Loss) => void;
  /** Told of what a shape, a picture or a text asks for and does not get, each kind once a deck. */
  readonly undrawn?: TellUndrawn;
}

/** What a text names by the relationships of the part it stands in. */
export interface TextRefs {
  /** Where an `a:hlinkClick` leads. */
  readonly hyperlink?: LinkResolver;
  /** `a:buBlip/a:blip @r:embed` → the picture of a bullet. */
  readonly bulletPicture?: BulletPictures;
  /** The number of the slide it is drawn on, for an `a:fld` that shows it. */
  readonly slideNumber?: () => number | undefined;
  /** Told of what the text asks for and does not get, in plain words. */
  readonly undrawn?: TellUndrawn;
}

/** What the text of a slide's own shapes names. */
const textRefs = (ctx: SlideContext): TextRefs => ({
  ...(ctx.undrawn ? { undrawn: ctx.undrawn } : {}),
  ...(ctx.resolveHyperlink ? { hyperlink: ctx.resolveHyperlink } : {}),
  ...(ctx.bulletPicture ? { bulletPicture: ctx.bulletPicture } : {}),
  ...(ctx.slideNumber ? { slideNumber: ctx.slideNumber } : {}),
});

const ALGN_TO_ALIGNMENT: Readonly<Record<string, Alignment>> = {
  l: 'left',
  ctr: 'center',
  r: 'right',
  just: 'both',
  dist: 'distribute',
};

const RECT_GEOMETRY: ShapeGeometry = { kind: 'preset', preset: 'rect', adjust: new Map() };

// A group transform maps a child-space EMU box to slide-space EMU (PX5c): a
// p:grpSp positions its children in its own coordinate frame (a:chOff/a:chExt),
// which scales + offsets onto the group's slide box (a:off/a:ext). `spin` is the
// turn of what stands in the box, which is its frame before it is turned.
type GroupTransform = (box: ShapeBoxEmu, spin?: ShapeTransform) => ShapeBoxEmu;

/** What the groups a shape stands in do to it. */
interface GroupFrame {
  /** Maps a box of the group's own space to the slide, its centre where the group's turn takes it. */
  readonly place: GroupTransform;
  /** The turn and flips of the groups, all together. */
  readonly turn: ShapeTransform;
  /** Where a click on a member without a link of its own leads: the group's link. */
  readonly link?: LinkTarget;
}
const NO_GROUP: GroupFrame = { place: (box) => box, turn: {} };

/**
 * Walk a shape container (`p:spTree` or a `p:grpSp`), turning each `p:sp` into a
 * floating text/graphic shape, each `p:pic` into a floating image, each
 * `p:graphicFrame` into a chart/table, and recursing into nested `p:grpSp` groups
 * (composing their transforms).
 *
 * @param container The shape container node.
 * @param ctx       The per-slide parsing context.
 * @param group     The group the container is; none at the top level.
 * @returns The container's shapes as positioned {@link BodyElement}s.
 */
export function parseSlideShapes(
  container: PoNode,
  ctx: SlideContext = {},
  group: GroupFrame = NO_GROUP,
  skipPlaceholders = false,
): Array<BodyElement> {
  const out: Array<BodyElement> = [];
  for (const child of poChildren(container)) {
    // On a master or a layout, a placeholder is a PROTOTYPE — the geometry and
    // text properties a slide's own placeholder inherits (PX2), and its text is
    // the prompt PowerPoint shows while editing. Drawn as a shape it would put
    // "Click to edit Master title style" on every slide.
    if (skipPlaceholders && isPlaceholder(child)) continue;
    // §20.1.2.2.8 — hidden in the Selection Pane, a group with all it holds.
    // hidden_group_shape.pptx showed the group its author had hidden.
    if (isHiddenObject(child)) continue;
    // §19.3.1.19 `p:cxnSp` — a connector is a shape without text: the same
    // `p:spPr` and `p:style`, so the same path draws it. Anything drawn with
    // PowerPoint's line and arrow tools is one, and skipped it left a diagram's
    // boxes with nothing between them.
    if (poIs(child, 'p:sp') || poIs(child, 'p:cxnSp')) {
      const shape = parseSp(child, ctx, group);
      if (shape) out.push({ kind: 'shape', shape });
    } else if (poIs(child, 'p:pic')) {
      // §19.3.1.37 — a picture may name a GEOMETRY of its own, and then it is
      // CLIPPED to it: crop-to-shape.pptx is one photograph in an ellipse. That
      // is the same thing as a shape wearing a picture fill, and the shape path
      // already draws one, so the picture is handed to it rather than given a
      // clip of its own. Drawn as a plain rectangle the ellipse was square.
      if (ctx.undrawn) {
        const blipFill = poChildren(child).find((c) => poIs(c, 'p:blipFill'));
        const blip = blipFill && poChildren(blipFill).find((c) => poIs(c, 'a:blip'));
        const relId = blip && poAttr(blip, 'embed');
        const held = relId !== undefined && ctx.resolveImage?.(relId) !== undefined;
        tellOfPicture(blipFill, held, ctx.undrawn);
      }
      const clipped = pictureAsShape(child, ctx.cascade);
      const shape = clipped ? parseSp(clipped, ctx, group) : undefined;
      if (shape) {
        out.push({ kind: 'shape', shape: { ...shape, fill: { ...shape.fill, ofPicture: true } } });
      } else {
        out.push(...parsePic(child, ctx, group));
      }
    } else if (poIs(child, 'p:graphicFrame')) {
      out.push(...parseGraphicFrame(child, ctx, group.place));
      if (linkOfDrawing(child, ctx, group)) ctx.onLoss?.(FRAME_LINK_LOSS);
    } else if (poIs(child, 'p:grpSp')) {
      const grpSpPr = poChildren(child).find((c) => poIs(c, 'p:grpSpPr'));
      if (ctx.undrawn) tellOfGroup(grpSpPr, ctx.colors ?? defaultColorResolver, ctx.undrawn);
      const within = { ...frameWithin(child, group), ...linkOfDrawing(child, ctx, group) };
      out.push(...parseSlideShapes(child, ctx, within, skipPlaceholders));
    }
  }
  return out;
}

/** A chart, a table and a diagram have no place in the output for a link of their own. */
const FRAME_LINK_LOSS: Loss = {
  severity: 'dropped',
  feature: FEATURES.hyperlinks,
  detail: 'a link on a chart, a table or a diagram as a whole is left out',
};

/**
 * §21.1.2.3.5 — the link of a drawing as a whole, an `a:hlinkClick` in its name:
 * of a shape, a connector, a picture or a group, else that of the group it is in.
 *
 * @param drawing Its node.
 * @param ctx     The slide.
 * @param group   The groups it stands in.
 * @returns The link, ready to spread; nothing for a drawing that leads nowhere.
 */
function linkOfDrawing(
  drawing: PoNode,
  ctx: SlideContext,
  group: GroupFrame,
): { readonly link: LinkTarget } | undefined {
  const nv = poChildren(drawing).find((c) => poTag(c)?.startsWith('p:nv') === true);
  const name = nv && poChildren(nv).find((c) => poIs(c, 'p:cNvPr'));
  const click = name && poChildren(name).find((c) => poIs(c, 'a:hlinkClick'));
  // One that starts a program or a film, or does nothing, is the drawing's own all the same.
  const link = click
    ? ctx.resolveHyperlink?.(poAttr(click, 'id') ?? '', poAttr(click, 'action'))
    : group.link;
  return link && { link };
}

/**
 * A `p:pic` that names a geometry of its own, rewritten as the `p:sp` it is.
 *
 * A picture holds its `p:blipFill` BESIDE `p:spPr`; a shape holds its fill
 * INSIDE it, under the drawing namespace. Moving the one into the other is the
 * whole difference, and it buys the shape path entire — the geometry, the
 * outline, the crop, the recolour — instead of a second clipper that would
 * drift from it.
 *
 * @param pic     The `p:pic` node.
 * @param cascade What a picture in a placeholder takes its geometry from when it
 *                states none: customshape-bitmapfill-srcrect.pptx's stands in a
 *                rounded rectangle of its layout's.
 * @returns The equivalent `p:sp`, or undefined when the picture is a plain
 *          rectangle and wants no clipping at all.
 */
function pictureAsShape(pic: PoNode, cascade?: PlaceholderCascade): PoNode | undefined {
  const spPr = poChildren(pic).find((c) => poIs(c, 'p:spPr'));
  const ph = parsePh(pic);
  const lent = ph && cascade ? cascade.shapePropsFor(ph) : [];
  const outlined = spPr && statesGeometry(spPr) ? spPr : lent.find(statesGeometry);
  const prst = outlined ? poChildren(outlined).find((c) => poIs(c, 'a:prstGeom')) : undefined;
  const custom = outlined ? poChildren(outlined).find((c) => poIs(c, 'a:custGeom')) : undefined;
  const shape = poAttr(prst, 'prst');
  // A rectangle is what a picture is drawn in anyway, and the plain image path
  // measures and embeds one far more directly than a filled shape would.
  if (custom === undefined && (shape === undefined || shape === 'rect')) return undefined;
  const blipFill = poChildren(pic).find((c) => poIs(c, 'p:blipFill'));
  if (!blipFill || !spPr) return undefined;
  const nv = poChildren(pic).find((c) => poIs(c, 'p:nvPicPr'));
  return {
    'p:sp': [
      ...(nv ? [{ 'p:nvSpPr': poChildren(nv) } as PoNode] : []),
      { 'p:spPr': [{ 'a:blipFill': poChildren(blipFill) } as PoNode, ...poChildren(spPr)] },
    ],
  };
}

/** Whether a shape properties node has an `a:ln` that states its own fill. */
function statesLineFill(spPr: PoNode): boolean {
  const ln = poChildren(spPr).find((c) => poIs(c, 'a:ln'));
  return (
    ln !== undefined &&
    poChildren(ln).some(
      (c) =>
        poIs(c, 'a:noFill') ||
        poIs(c, 'a:solidFill') ||
        poIs(c, 'a:gradFill') ||
        poIs(c, 'a:pattFill'),
    )
  );
}

/**
 * Whether a shape is a placeholder — `p:ph` in its OWN non-visual properties.
 * Read as "anywhere below", a group holding one would take the whole group
 * with it.
 */
function isPlaceholder(shape: PoNode): boolean {
  const nv = poChildren(shape).find((c) => poTag(c)?.startsWith('p:nv') === true);
  const nvPr = nv ? poChildren(nv).find((c) => poIs(c, 'p:nvPr')) : undefined;
  return nvPr !== undefined && poChildren(nvPr).some((c) => poIs(c, 'p:ph'));
}

/**
 * What a `p:grpSp` does to its members, under what the groups around it do.
 * `a:chOff`/`a:chExt` name the space the members are written in, `a:off`/`a:ext`
 * the box it fills, and the turn and the flips take the box round its centre.
 * Read for the box alone, the seventeen pairs of bars group-rot.pptx sets round
 * a ring all stood upright.
 *
 * @param grpSp  The group.
 * @param parent The groups around it.
 * @returns The frame; the parent's where the group states no box.
 */
function frameWithin(grpSp: PoNode, parent: GroupFrame): GroupFrame {
  const grpSpPr = poChildren(grpSp).find((c) => poIs(c, 'p:grpSpPr'));
  const xfrm = grpSpPr ? poChildren(grpSpPr).find((c) => poIs(c, 'a:xfrm')) : undefined;
  if (!xfrm) return parent;
  const off = poChildren(xfrm).find((c) => poIs(c, 'a:off'));
  const ext = poChildren(xfrm).find((c) => poIs(c, 'a:ext'));
  const chOff = poChildren(xfrm).find((c) => poIs(c, 'a:chOff'));
  const chExt = poChildren(xfrm).find((c) => poIs(c, 'a:chExt'));
  const [extCx, extCy, chExtCx, chExtCy] = [ext, chExt].flatMap((n) =>
    (['cx', 'cy'] as const).map((k) => (n ? (poIntAttr(n, k) ?? 0) : 0)),
  ) as [number, number, number, number];
  if (extCx + extCy <= 0 || chExtCx + chExtCy <= 0) return parent;
  const offX = (off ? poIntAttr(off, 'x') : undefined) ?? 0;
  const offY = (off ? poIntAttr(off, 'y') : undefined) ?? 0;
  const chOffX = (chOff ? poIntAttr(chOff, 'x') : undefined) ?? 0;
  const chOffY = (chOff ? poIntAttr(chOff, 'y') : undefined) ?? 0;
  // A group of lines all one way has no breadth, and neither has its space.
  const sx = chExtCx > 0 ? extCx / chExtCx : 1;
  const sy = chExtCy > 0 ? extCy / chExtCy : 1;
  const own = parseXfrm(xfrm);
  const centre = { x: offX + extCx / 2, y: offY + extCy / 2 };
  return {
    place: (box, spin = {}) => {
      const { across, down } = scaleOf(spin, sx, sy);
      const [cx, cy] = [box.cx * across, box.cy * down];
      const x = offX + (box.x + box.cx / 2 - chOffX) * sx;
      const y = offY + (box.y + box.cy / 2 - chOffY) * sy;
      const to = isTurned(own) ? carriedByGroup(own, centre, { x, y }) : { x, y };
      return parent.place(
        { x: to.x - cx / 2, y: to.y - cy / 2, cx, cy },
        isTurned(own) ? turnWithin(own, spin) : spin,
      );
    },
    turn: turnWithin(parent.turn, own),
  };
}

// A page-absolute float anchor at the shape's EMU offset (the slide is the page).
function floatAt(box: ShapeBoxEmu): FloatAnchor {
  return {
    wrap: 'none',
    posH: { relativeFrom: 'page', offsetPt: emuToPt(box.x) },
    posV: { relativeFrom: 'page', offsetPt: emuToPt(box.y) },
  };
}

/** A shape's own turn and flips under those of the groups it stands in. */
function turnedBy(group: GroupFrame, own: ShapeTransform): ShapeTransform {
  return isTurned(group.turn) ? turnWithin(group.turn, own) : own;
}

// p:sp or p:cxnSp → a floating shape: its geometry, fill and stroke (PX3), plus a text body
// (PX1/PX2). The box comes from the shape's own a:xfrm, else (for a placeholder)
// the cascade. Undefined when there is no geometry, or the shape is entirely
// invisible (no fill, no stroke, no text).
function parseSp(
  sp: PoNode,
  ctx: SlideContext,
  group: GroupFrame,
  // The picture the shape is the back of (see backOfPicture), whose shadow is seen
  // where the shape itself has nothing to show.
  picture?: BehindPicture,
): ShapeBlock | undefined {
  const ph = parsePh(sp);
  const colors = ctx.colors ?? defaultColorResolver;
  const spPr = poChildren(sp).find((c) => poIs(c, 'p:spPr'));
  let own: ShapeBoxEmu | undefined = parseXfrmBox(spPr);
  if (!own && ph && ctx.cascade) own = ctx.cascade.geometryFor(ph);
  if (!own) return undefined;
  // §20.1.7.6 — a shape may be turned or mirrored in its box, and a slide says
  // so on the same `a:xfrm` its position comes from. Unread, the blue triangle
  // ArtisticEffectSample's layout stands on its side (`rot="5400000"`) pointed
  // up instead of right.
  const xfrm = spPr ? poChildren(spPr).find((c) => poIs(c, 'a:xfrm')) : undefined;
  const ownSpin = xfrm ? parseXfrm(xfrm) : {};
  const box = group.place(own, ownSpin);
  const spin = turnedBy(group, ownSpin);

  // §20.1.4.2.10/§20.1.4.2.19/§20.1.4.2.14 — a shape drawn from a gallery keeps
  // its fill, its outline and the colour of its TEXT in `p:style` and carries
  // none of them in `spPr`: customGeo's title banner and the ellipse under it
  // are a theme gradient each, and read from `spPr` alone they were an empty
  // outline and nothing at all.
  const style = poChildren(sp).find((c) => poIs(c, 'p:style'));
  const txBody = poChildren(sp).find((c) => poIs(c, 'p:txBody'));
  // What the style gives the text is read BEFORE it, because it belongs UNDER
  // the run's own and OVER the deck's default: themes.pptx's green box asks for
  // `lt1`, and stamped on afterwards it lost to the `tx1` every run inherits
  // from `p:defaultTextStyle` — white text drawn black on green.
  const styleRun = style ? styleTextProps(style, colors, ctx.themeFonts) : undefined;
  const text = txBody
    ? parseTxBody(txBody, ph, ctx.cascade, colors, textRefs(ctx), styleRun, ctx.themeFonts)
    : undefined;

  // Geometry/fill/stroke from p:spPr via the shared DrawingML readers, resolving
  // colours through the deck's theme palette (PX5).
  // A placeholder inherits what it does not state — its geometry, its fill and
  // its outline — from the prototype in the layout, else the master.
  // tdf95932's slide holds one placeholder with a word in it; the green
  // rounded panel it sits on, and the white the word is written in, are both
  // the layout's, and without the panel the word was white on white.
  const protos = ph && ctx.cascade ? ctx.cascade.shapePropsFor(ph) : [];
  // Per PROPERTY, nearest first: the shape's own, then the layout's prototype,
  // then the master's. A prototype that states a box and nothing else must not
  // stop the search for a fill.
  const from = (states: (n: PoNode) => boolean): PoNode | undefined =>
    spPr && states(spPr) ? spPr : (protos.find(states) ?? spPr);
  /** What the shape states ITSELF, before anything is inherited. */
  const stated = (states: (n: PoNode) => boolean): PoNode | undefined =>
    spPr && states(spPr) ? spPr : undefined;
  /** …and what a prototype lends it, nearest first. */
  const lent = (states: (n: PoNode) => boolean): PoNode | undefined => protos.find(states);
  const geomFrom = from(statesGeometry);
  const geometry = parseGeometry(geomFrom);
  // §19.3.1.43 `p:sp@useBgFill` — the shape is filled with the SLIDE's
  // background, which is how a deck cuts a hole in the decoration above it:
  // tdf93868's master lays a white rectangle over the whole slide and then a
  // rounded one on top that lets the slide's black gradient back through.
  const useBgFill = poAttr(sp, 'useBgFill') === '1';
  const themeStyles = ctx.themeFills
    ? { fills: ctx.themeFills.fills, bgFills: ctx.themeFills.backgrounds }
    : undefined;
  // §19.3.1.36 — what the shape says about itself outranks what it inherits,
  // and its `p:style` reference is one of the things it SAYS: customGeo's title
  // names a blue gallery fill while the master's prototype is grey, and reading
  // the prototype first painted it grey.
  const ownFill = stated(statesFill);
  const styleFill = style ? styleRefFill(style, colors, themeStyles) : undefined;
  const lentFill = lent(statesFill);
  const resolved: ShapeFill = useBgFill
    ? backgroundThrough(ctx.backgroundFill, box, ctx.slideSize)
    : ownFill
      ? withLentDirection(parseFill(ownFill, colors, ctx.resolveImage), ownFill, styleFill)
      : styleFill && styleFill.kind !== 'none'
        ? styleFill
        : lentFill
          ? parseFill(lentFill, colors, ctx.resolveImage)
          : spPr
            ? parseFill(spPr, colors, ctx.resolveImage)
            : { kind: 'none' };
  // …and whichever of those it came from, a bare `a:gradFill` on the shape
  // turns it: the colours are the style's, the direction is the shape's.
  const styled = withStatedDirection(resolved, spPr);
  // Its line comes the way its fill does: what the shape states, then its style's,
  // then the prototypes'. customGeo's titles name a white one and the master none.
  const statesLine = (n: PoNode): boolean => poChildren(n).some((c) => poIs(c, 'a:ln'));
  const fromStyle = style ? styleRefLine(style, colors, ctx.themeLines) : undefined;
  const lineFrom = stated(statesLine) ?? (fromStyle ? undefined : lent(statesLine));
  let line = lineFrom ? parseLine(lineFrom, colors) : undefined;
  if (fromStyle) {
    line = line ? lineOver(fromStyle, line) : fromStyle;
  } else if (line && lineFrom && !statesLineFill(lineFrom)) {
    // §20.1.2.2.24 — an `a:ln` with no fill of its own, such as a bare width, says
    // nothing about the colour. It comes from further up, and with nothing up
    // there the shape has no outline: drawn anyway, it came out black.
    const lentLine = protos.find(statesLineFill);
    const lentProps = lentLine ? parseLine(lentLine, colors) : undefined;
    line = lentProps ? lineOver(lentProps, line) : undefined;
  }
  // Its effects come the way its fill does: tdf104015's title casts the master's
  // shadow.
  const effects = shapeEffects(spPr, style, colors, ctx.themeEffects, lent(statesEffects));
  const visibleLine = line !== undefined && line.fill !== 'none';
  const isSeen = visibleLine || (picture !== undefined && effects.shadow !== undefined);
  if (!text && styled.kind === 'none' && !isSeen) return undefined;

  return {
    float: floatAt(box),
    width: emuToPt(box.cx),
    height: emuToPt(box.cy),
    geometry,
    fill: styled,
    ...(line ? { line } : {}),
    ...effects,
    ...(Object.keys(spin).length > 0 ? { transform: spin } : {}),
    ...(text ? { text } : {}),
    // …a picture's back leaves the link to the picture.
    ...(picture ? { behindPicture: picture } : linkOfDrawing(sp, ctx, group)),
    paragraphProperties: {},
  };
}

/**
 * What stands behind a plain picture: the fill its `p:spPr` states, which is seen
 * where the picture lets it through or does not reach, the line round it and the
 * shadow (see {@link behindPicture}).
 *
 * @param pic     The `p:pic` node.
 * @param picture The picture and how it lies in its frame.
 * @param ctx     The slide.
 * @param group   The groups the picture stands in.
 * @returns The shape, or `undefined` for a picture with none of them.
 */
function backOfPicture(
  pic: PoNode,
  picture: BehindPicture,
  ctx: SlideContext,
  group: GroupFrame,
): ShapeBlock | undefined {
  const parts = poChildren(pic).flatMap((c): Array<PoNode> => {
    if (poIs(c, 'p:nvPicPr')) return [{ 'p:nvSpPr': poChildren(c) }];
    return poIs(c, 'p:spPr') || poIs(c, 'p:style') ? [c] : [];
  });
  const back = parseSp({ 'p:sp': parts }, ctx, group, picture);
  if (!back) return undefined;
  const { undrawnEffects: _told, ...shape } = back;
  return behindPicture(shape, picture);
}

// p:graphicFrame → floating chart (c:chart, PX4a), table (a:tbl, PX4b) or a
// SmartArt diagram's shapes (dgm, E-SMARTART SA0). Returns an array because a
// diagram expands to many shapes; chart/table yield one element. The frame's
// transform is p:xfrm (a:off + a:ext), not the a:xfrm of a shape.
function parseGraphicFrame(
  gf: PoNode,
  ctx: SlideContext,
  transform: GroupTransform,
): Array<BodyElement> {
  const own = boxFromXfrm(poChildren(gf).find((c) => poIs(c, 'p:xfrm')));
  if (!own) return [];
  const box = transform(own);
  const graphicData = poFindDescendant(gf, 'a:graphicData');
  const uri = graphicData ? poAttr(graphicData, 'uri') : undefined;

  if (uri === CHART_URI) {
    const cChart = poFindDescendant(gf, 'c:chart');
    const relId = cChart ? poAttr(cChart, 'id') : undefined; // r:id
    const key = relId !== undefined ? ctx.resolveChart?.(relId) : undefined;
    if (key === undefined) return [];
    const chart: ChartBlock = {
      float: floatAt(box),
      chartRelId: key,
      width: emuToPt(box.cx),
      height: emuToPt(box.cy),
      paragraphProperties: {},
    };
    return [{ kind: 'chart', chart }];
  }

  if (uri === TABLE_URI) {
    // §19.3.1.19 — a slide table stands where its FRAME says, like every other
    // graphic on the slide: the same float anchor a docx floating table uses.
    // Flowing it in-block put every table on the corpus at the top-left corner,
    // over the title (table_test2, and two conference decks besides).
    const tbl = poFindDescendant(gf, 'a:tbl');
    if (!tbl) return [];
    const table = parseTable(
      tbl,
      ctx.colors ?? defaultColorResolver,
      ctx.resolveTableStyle,
      {
        ...(ctx.themeFills ? { fills: ctx.themeFills.fills } : {}),
        ...(ctx.themeLines ? { lines: ctx.themeLines } : {}),
        ...(ctx.themeFonts ? { fonts: ctx.themeFonts } : {}),
        ...(ctx.themeEffects ? { effects: ctx.themeEffects } : {}),
      },
      ctx.cascade,
      {
        ...(ctx.bulletPicture ? { bulletPicture: ctx.bulletPicture } : {}),
        ...(ctx.undrawn ? { undrawn: ctx.undrawn } : {}),
        ...(ctx.resolveHyperlink ? { hyperlink: ctx.resolveHyperlink } : {}),
      },
    );
    return [
      {
        kind: 'table',
        table: { ...table, properties: { ...table.properties, float: floatAt(box) } },
      },
    ];
  }

  // §19.3.2.4 — an embedded OLE object shows a snapshot of itself. Modern decks
  // put a `p:pic` inside the `p:oleObj`; older ones point at a shape in the
  // slide's VML drawing with `@spid`, and the picture hangs off that.
  if (uri === OLE_URI) {
    const oleObj = poFindDescendant(gf, 'p:oleObj');
    if (!oleObj) return [];
    const pic = poChildren(oleObj).find((c) => poIs(c, 'p:pic'));
    if (pic) return parsePic(pic, ctx, { place: transform, turn: {} });
    const spid = poAttr(oleObj, 'spid');
    const resource = spid !== undefined ? ctx.resolveOlePreview?.(spid) : undefined;
    if (resource === undefined) {
      ctx.onLoss?.({
        severity: 'dropped',
        feature: FEATURES.images,
        detail: 'embedded object with no preview picture — the object is not drawn',
      });
      return [];
    }
    return [
      {
        kind: 'image',
        image: {
          float: floatAt(box),
          resource,
          width: emuToPt(box.cx),
          height: emuToPt(box.cy),
          paragraphProperties: {},
        },
      },
    ];
  }

  // SmartArt: render the pre-rendered drawing override (dsp:spTree) as floating
  // shapes positioned within the frame box. No override ⇒ no shapes (SA0).
  if (uri === DIAGRAM_URI) {
    const relIds = poFindDescendant(gf, 'dgm:relIds');
    const dmRelId = relIds ? poAttr(relIds, 'dm') : undefined; // r:dm → data part
    // The frame the slide gives the diagram is what a layout computed from the
    // data has to fill: how many boxes fit across it is the frame's question.
    const diagram =
      dmRelId !== undefined ? ctx.resolveDiagram?.(dmRelId, { cx: box.cx, cy: box.cy }) : undefined;
    if (!diagram) {
      // SmartArt is declared but ships no pre-rendered drawing override; record
      // a graceful loss instead of silently dropping the diagram (SA3).
      if (dmRelId !== undefined) ctx.onLoss?.(noDiagramOverrideLoss());
      return [];
    }
    const drawn = parseDiagramDrawing(
      diagram.spTree,
      diagramTransform(diagram.spTree, box),
      floatAt,
      ctx.colors ?? defaultColorResolver,
      {
        ...(ctx.resolveHyperlink ? { hyperlink: ctx.resolveHyperlink } : {}),
        ...(diagram.bulletPicture ? { bulletPicture: diagram.bulletPicture } : {}),
      },
      ctx.themeFonts,
      diagram.resolveImage,
      ctx.themeEffects,
    );
    // A drawing override that holds no shapes is a stub — the producer left the
    // layout to the reader, which is the same position as having none at all.
    if (drawn.length === 0) ctx.onLoss?.(noDiagramOverrideLoss());
    return drawn.map((shape) => ({ kind: 'shape', shape }));
  }
  ctx.undrawn?.(
    'dropped',
    FEATURES.shapes,
    `a graphic of a kind that is not drawn: ${uri ?? 'none'}`,
  );
  return [];
}

/**
 * The diagram's child shapes live in the spTree's own coordinate space
 * (`dsp:grpSpPr/a:xfrm` `chOff`/`chExt`); map that onto a target box (the frame on
 * a slide, or the inline/anchored box in docx). Usually the child space equals
 * the box, so the scale is 1. Shared by pptx and docx (E-SMARTART).
 *
 * @param spTree The diagram drawing's `dsp:spTree`.
 * @param frame  The target box the diagram is placed into.
 * @returns A transform mapping diagram-space boxes onto `frame`.
 */
export function diagramTransform(spTree: PoNode, frame: ShapeBoxEmu): GroupTransform {
  const grpSpPr = poChildren(spTree).find((c) => poIs(c, 'dsp:grpSpPr'));
  const xfrm = grpSpPr ? poChildren(grpSpPr).find((c) => poIs(c, 'a:xfrm')) : undefined;
  const chOff = xfrm ? poChildren(xfrm).find((c) => poIs(c, 'a:chOff')) : undefined;
  const chExt = xfrm ? poChildren(xfrm).find((c) => poIs(c, 'a:chExt')) : undefined;
  const chExtCx = chExt ? poIntAttr(chExt, 'cx') : undefined;
  const chExtCy = chExt ? poIntAttr(chExt, 'cy') : undefined;
  const chOffX = (chOff ? poIntAttr(chOff, 'x') : undefined) ?? 0;
  const chOffY = (chOff ? poIntAttr(chOff, 'y') : undefined) ?? 0;
  const sx = chExtCx && chExtCx > 0 ? frame.cx / chExtCx : 1;
  const sy = chExtCy && chExtCy > 0 ? frame.cy / chExtCy : 1;
  return (b) => ({
    x: frame.x + (b.x - chOffX) * sx,
    y: frame.y + (b.y - chOffY) * sy,
    cx: b.cx * sx,
    cy: b.cy * sy,
  });
}

/**
 * A {@link Loss} for a SmartArt diagram that declares its data part but ships no
 * pre-rendered drawing override (older files, or a generator that omitted the
 * fallback). Ream renders the override rather than executing Office's layout
 * engine, so without it the diagram can't be drawn — this records the gap as a
 * dropped feature instead of letting it vanish. Shared by pptx and docx
 * (E-SMARTART SA3).
 *
 * @param where Optional location tag for the loss report (e.g. `slide 3`).
 */
export function noDiagramOverrideLoss(where?: string): Loss {
  return {
    severity: 'dropped',
    feature: FEATURES.smartArt,
    detail:
      'SmartArt diagram has no pre-rendered drawing override; its layout is not reconstructed',
    ...(where ? { where } : {}),
  };
}

/** A diagram's drawing, and the pictures it names by the relationships of its own part. */
export interface ResolvedDiagram {
  /** Its `dsp:spTree`, read or laid out. */
  readonly spTree: PoNode;
  readonly resolveImage?: (relId: string) => ResourceId | undefined;
  readonly bulletPicture?: BulletPictures;
}

/** One SmartArt node: the box it occupies in the target space, and its shape. */
export interface DiagramNode {
  readonly box: ShapeBoxEmu;
  readonly shape: ShapeBlock;
  /** The kind of box whose words are all of one size, in a drawing we laid out ourselves. */
  readonly sizedWith?: string;
}

/**
 * Read a SmartArt drawing override (a `dsp:spTree`) into its nodes. The `dsp:`
 * wrapper holds an ordinary `a:` `spPr`/`txBody`, so the shared DrawingML
 * readers apply unchanged. Shared by pptx and docx (E-SMARTART); diagrams carry
 * no placeholder cascade.
 *
 * @param spTree       The diagram drawing's `dsp:spTree`.
 * @param transform    Maps each shape's diagram-space box to the target space.
 * @param colors       The colour resolver for the shapes' fills/strokes/text.
 * @param refs         What the nodes' text names, by the DRAWING part's own
 *                     relationships.
 * @param resolveImage Resolves a picture fill's `r:embed` against the DRAWING
 *                     part's own relationships, or `undefined`.
 * @param themeFonts   The deck's two faces, which `<a:fontRef idx>` names;
 *                     absent, a run that names no face keeps none.
 * @param themeEffects The theme's effect styles, which `<a:effectRef idx>` names.
 * @returns The diagram's visible nodes, in drawing order.
 */
export function parseDiagramNodes(
  spTree: PoNode,
  transform: GroupTransform,
  colors: ColorResolver,
  refs: TextRefs | undefined,
  resolveImage?: (relId: string) => ResourceId | undefined,
  themeFonts?: ThemeFonts,
  themeEffects?: ReadonlyArray<PoNode>,
): Array<DiagramNode> {
  const out: Array<DiagramNode> = [];
  for (const sp of poChildren(spTree)) {
    if (!poIs(sp, 'dsp:sp')) continue;
    const spPr = poChildren(sp).find((c) => poIs(c, 'dsp:spPr'));
    const own = parseXfrmBox(spPr);
    if (!own) continue;
    const box = transform(own);

    const txBody = poChildren(sp).find((c) => poIs(c, 'dsp:txBody'));
    const parsed = txBody
      ? parseTxBody(txBody, undefined, undefined, colors, refs, undefined, themeFonts)
      : undefined;
    // §20.1.4.2.14 — a diagram node states its text colour nowhere in the runs;
    // it is in the node's `dsp:style/a:fontRef`, and for the stock SmartArt
    // galleries that is `lt1`. smartart.docx puts white labels on three blue
    // boxes and we drew them black.
    const geometry = parseGeometry(spPr);
    const fill: ShapeFill = spPr ? parseFill(spPr, colors, resolveImage) : { kind: 'none' };
    const text = parsed
      ? { ...withDiagramFont(parsed, sp, colors, fill, themeFonts), insetFromEdge: true }
      : undefined;
    const line = spPr ? parseLine(spPr, colors) : undefined;
    const style = poChildren(sp).find((c) => poIs(c, 'dsp:style'));
    const effects = shapeEffects(spPr, style, colors, themeEffects);
    const visibleLine = line !== undefined && line.fill !== 'none';
    if (!text && fill.kind === 'none' && !visibleLine) continue;

    // §20.1.7.6 — a node may be turned in its box. fdo87488 stands one panel on
    // end with `rot="5400000"` and we drew it lying down, twice as wide as the
    // page. The LABEL does not turn with it, and need not fill it: its own frame
    // is `dsp:txXfrm`, whose turn is counted from the node's and undoes it in
    // most. A target list's rings are concentric and their words stand in the
    // band each one leaves free: set in the middle of its ring, every word but
    // the innermost was under the next one.
    const xfrm = spPr ? poChildren(spPr).find((c) => poIs(c, 'a:xfrm')) : undefined;
    const spin = xfrm ? parseXfrm(xfrm) : undefined;
    const labelXfrm = poChildren(sp).find((c) => poIs(c, 'dsp:txXfrm'));
    const label = boxFromXfrm(labelXfrm);
    const labelSpin = (labelXfrm ? parseXfrm(labelXfrm).rotation60k : undefined) ?? 0;
    const apart =
      label !== undefined &&
      (labelSpin % FULL_TURN_60K !== 0 ||
        label.x !== own.x ||
        label.y !== own.y ||
        label.cx !== own.cx ||
        label.cy !== own.cy);
    const txBox = apart ? label : undefined;
    const turn = ((spin?.rotation60k ?? 0) + labelSpin) % FULL_TURN_60K;
    const fit = txBody && poFindDescendant(txBody, 'a:normAutofit');
    const kind = fit && poAttr(fit, SIZED_WITH);
    const shared = kind === undefined ? {} : { sizedWith: kind };

    out.push({
      ...(txBox ? {} : shared),
      box,
      shape: {
        width: emuToPt(box.cx),
        height: emuToPt(box.cy),
        geometry,
        fill,
        ...(line ? { line } : {}),
        ...(text && !txBox ? { text } : {}),
        ...(spin && Object.keys(spin).length > 0 ? { transform: spin } : {}),
        ...effects,
        paragraphProperties: {},
      },
    });
    if (text && txBox) {
      const placed = transform(txBox);
      out.push({
        ...shared,
        box: placed,
        shape: {
          width: emuToPt(placed.cx),
          height: emuToPt(placed.cy),
          geometry: RECT_GEOMETRY,
          fill: { kind: 'none' },
          text,
          ...(turn !== 0 ? { transform: { rotation60k: turn } } : {}),
          paragraphProperties: {},
        },
      });
    }
  }
  return out;
}

/**
 * The same nodes as free-standing floating shapes — what a slide wants, where
 * every shape is anchored to the page.
 *
 * @param spTree      The diagram drawing's `dsp:spTree`.
 * @param transform   Maps each shape's diagram-space box to the target space.
 * @param makeFloat   Anchors a node's box.
 * @param colors      The colour resolver for the shapes' fills/strokes/text.
 * @param refs        What its text names, by the drawing's own relationships.
 * @param themeFonts  The deck's two faces, which `<a:fontRef idx>` names.
 * @param resolveImage The pictures its nodes are filled with, by the drawing's own
 *                    relationships.
 * @param themeEffects The theme's effect styles, which `<a:effectRef idx>` names.
 * @returns The diagram's visible shapes as positioned {@link ShapeBlock}s.
 */
export function parseDiagramDrawing(
  spTree: PoNode,
  transform: GroupTransform,
  makeFloat: (box: ShapeBoxEmu) => FloatAnchor,
  colors: ColorResolver,
  refs: TextRefs | undefined,
  themeFonts?: ThemeFonts,
  resolveImage?: (relId: string) => ResourceId | undefined,
  themeEffects?: ReadonlyArray<PoNode>,
): Array<ShapeBlock> {
  const nodes = parseDiagramNodes(
    spTree,
    transform,
    colors,
    refs,
    resolveImage,
    themeFonts,
    themeEffects,
  );
  return withSharedSizes(nodes).map((shape, i) => ({ ...shape, float: makeFloat(nodes[i]!.box) }));
}

// The text body with the colour and the face of the node's
// `dsp:style/a:fontRef` filled in wherever a run states none.
//
// The font reference belongs to the STYLE, and its colour is chosen to sit on
// the fill the style's `a:fillRef` names — white lettering for a filled node.
// A node that paints itself something else keeps the colour anyway, EXCEPT
// where the two are the same: tdf149551's gears state a white fill and a white
// font reference, and the labels inside them were white on white.
//
// Its face is one of the theme's two, by `idx`. No placeholder stands behind a
// diagram to name one, and customGeo.pptx's boxes, sized for the theme's
// Calibri, broke a word of theirs in the wider face they were set in.
function withDiagramFont(
  text: ShapeTextBody,
  sp: PoNode,
  colors: ColorResolver,
  fill: ShapeFill,
  themeFonts: ThemeFonts | undefined,
): ShapeTextBody {
  const style = poChildren(sp).find((c) => poIs(c, 'dsp:style'));
  const ref = style ? poChildren(style).find((c) => poIs(c, 'a:fontRef')) : undefined;
  if (!ref) return text;
  const child = poChildren(ref).find((c) => poTag(c) !== undefined);
  const stated = child ? resolveColorNode(child, colors) : undefined;
  const colorHex = fill.kind === 'solid' && fill.colorHex === stated ? undefined : stated;
  const idx = poAttr(ref, 'idx');
  const face = idx === 'major' || idx === 'minor' ? themeFonts?.[idx].latin : undefined;
  if (colorHex === undefined && face === undefined) return text;
  const filled = (properties: RunProperties): RunProperties => ({
    ...properties,
    ...(colorHex !== undefined && properties.colorHex === undefined ? { colorHex } : {}),
    ...(face !== undefined && properties.fontFamily?.ascii === undefined
      ? { fontFamily: { ...properties.fontFamily, ascii: face, hAnsi: face } }
      : {}),
  });
  return {
    ...text,
    content: text.content.map((block) =>
      block.kind === 'paragraph'
        ? {
            ...block,
            paragraph: {
              ...block.paragraph,
              runs: block.paragraph.runs.map((run) => ({
                ...run,
                properties: filled(run.properties),
              })),
            },
          }
        : block,
    ),
  };
}

/**
 * The theme fill styles a `p:bgRef` indexes into (§19.3.1.2), as the raw nodes
 * the fill readers take.
 */
export interface ThemeFillStyles {
  /** `a:fillStyleLst` — what an index of 1…999 names. */
  readonly fills: ReadonlyArray<PoNode>;
  /** `a:bgFillStyleLst` — what an index past 1000 names, 1001 being the first. */
  readonly backgrounds: ReadonlyArray<PoNode>;
  /**
   * A picture named inside a style belongs to the THEME part: the Office
   * "Berlin" background is a photograph the theme carries and its `r:embed`
   * means nothing in the master's relationships (corpus: tdf123684, where it
   * resolved to a different image entirely).
   */
  readonly resolveImage?: (relId: string) => ResourceId | undefined;
}

/**
 * `p:bg` → the background fill, or `undefined` when it declares none.
 *
 * Two spellings. `p:bgPr` carries the fill itself — solid, gradient, or a
 * PICTURE, which needs the owning part's image resolver since the blip's
 * relationship is scoped to the part the background is written in. `p:bgRef`
 * (§19.3.1.2) carries no fill at all: an index into the theme's style lists and
 * the colour to put wherever that style says `phClr`. Read as its colour alone
 * — which is all this did — a deck whose theme opens with a black-to-grey
 * gradient came out flat, and one whose first background slot is a picture came
 * out a single colour.
 *
 * Used for the slide's own background and the inherited layout/master one (PX5b).
 *
 * @param bg           The `p:bg` node.
 * @param colors       The deck's colour resolver.
 * @param resolveImage Resolver for a picture background's relationship, scoped
 *                     to the part this `p:bg` is written in.
 * @param theme        The theme's fill style lists, for a `p:bgRef`.
 */
export function parseBackgroundFill(
  bg: PoNode,
  colors: ColorResolver,
  resolveImage?: (relId: string) => ResourceId | undefined,
  theme?: ThemeFillStyles,
): ShapeFill | undefined {
  const bgPr = poChildren(bg).find((c) => poIs(c, 'p:bgPr'));
  if (bgPr) {
    const fill = parseFill(bgPr, colors, resolveImage);
    return fill.kind !== 'none' ? fill : undefined;
  }
  const bgRef = poChildren(bg).find((c) => poIs(c, 'p:bgRef'));
  if (!bgRef) return undefined;
  const child = poChildren(bgRef).find((c) => poTag(c) !== undefined);
  const hex = child ? resolveColorNode(child, colors) : undefined;
  const idx = poIntAttr(bgRef, 'idx');
  const slot =
    idx === undefined
      ? undefined
      : idx > 1000
        ? theme?.backgrounds[idx - 1001]
        : theme?.fills[idx - 1];
  if (slot) {
    // The slot is a whole fill in the theme's own vocabulary; read it with the
    // shared reader, under a resolver where `phClr` is the colour named here.
    const themed = parseFill(
      { 'a:spPr': [slot] },
      hex === undefined ? colors : placeholderColors(colors, hex),
      theme?.resolveImage ?? resolveImage,
    );
    if (themed.kind !== 'none') return themed;
  }
  return hex === undefined ? undefined : { kind: 'solid', colorHex: hex };
}

/**
 * A full-slide backdrop element for a background fill: a rectangle covering the
 * page, anchored behind the content (PX5b).
 *
 * @param fill     The resolved background fill.
 * @param widthPt  The page width in points.
 * @param heightPt The page height in points.
 */
export function backdropElement(fill: ShapeFill, widthPt: Pt, heightPt: Pt): BodyElement {
  return {
    kind: 'shape',
    shape: {
      float: {
        wrap: 'none',
        behind: true,
        posH: { relativeFrom: 'page', offsetPt: emuToPt(0) },
        posV: { relativeFrom: 'page', offsetPt: emuToPt(0) },
      },
      width: widthPt,
      height: heightPt,
      geometry: RECT_GEOMETRY,
      fill,
      paragraphProperties: {},
    },
  };
}

// §19.3.1.43 — a shape that wears the slide's background wears the PIECE of it
// that lies under the shape, not a copy squeezed into its box. A picture
// background is stretched over the whole slide, so the destination rect is the
// SLIDE stated in fractions of the shape (§20.1.8.30 `a:fillRect`, where a
// negative inset reaches outside the box and the shape's own outline clips it
// back). Squeezed, tdf123684's text box drew a little diagonal of its own.
function backgroundThrough(
  bg: ShapeFill | undefined,
  box: ShapeBoxEmu,
  slide: { readonly widthPt: Pt; readonly heightPt: Pt } | undefined,
): ShapeFill {
  if (!bg) return { kind: 'none' };
  if (bg.kind !== 'picture' || !slide || box.cx <= 0 || box.cy <= 0) return bg;
  const [x, y] = [emuToPt(box.x), emuToPt(box.y)];
  const [w, h] = [emuToPt(box.cx), emuToPt(box.cy)];
  return {
    ...bg,
    imageFillRect: {
      left: -x / w,
      top: -y / h,
      right: -(slide.widthPt - x - w) / w,
      bottom: -(slide.heightPt - y - h) / h,
    },
  };
}

/**
 * The same element, painted BEHIND the slide's own content.
 *
 * §19.3.1 — a slide's shape tree is drawn over its layout's, and that over the
 * master's; nothing a deck states once can bury what a slide puts on it. Our
 * page paints by KIND (every image, then every shape), so without this a
 * layout's white card landed on top of the photograph the slide is made of —
 * themes.pptx's fifth slide is one picture and it vanished under the card.
 *
 * @param el The inherited element.
 * @returns The element with its float sunk to the backdrop layer.
 */
export function asBackdrop(el: BodyElement): BodyElement {
  const sink = <T extends { readonly float?: FloatAnchor }>(item: T): T =>
    item.float ? { ...item, float: { ...item.float, behind: true } } : item;
  switch (el.kind) {
    case 'shape':
      return { ...el, shape: sink(el.shape) };
    case 'image':
      return { ...el, image: sink(el.image) };
    case 'table':
      return { ...el, table: { ...el.table, properties: sink(el.table.properties) } };
    case 'chart':
      return { ...el, chart: sink(el.chart) };
    default:
      return el;
  }
}

/**
 * `p:spPr` geometry: `a:prstGeom` (preset) or `a:custGeom` (custom path), default
 * rect. Exported for sheet shapes (E-SHEET W2), whose `xdr:spPr` carries the same
 * `a:` children.
 */
/** Whether an `spPr` states a geometry of its own, rather than inheriting one. */
function statesGeometry(spPr: PoNode): boolean {
  return poChildren(spPr).some((c) => poIs(c, 'a:prstGeom') || poIs(c, 'a:custGeom'));
}

export function parseGeometry(spPr: PoNode | undefined): ShapeGeometry {
  if (!spPr) return RECT_GEOMETRY;
  const prst = poChildren(spPr).find((c) => poIs(c, 'a:prstGeom'));
  if (prst) return parsePrstGeom(prst);
  const cust = poChildren(spPr).find((c) => poIs(c, 'a:custGeom'));
  if (cust) return parseCustGeom(cust);
  return RECT_GEOMETRY;
}

// p:pic → a floating image. The bytes come from p:blipFill/a:blip @r:embed,
// resolved against the slide's relationships (PX3a); geometry from p:spPr/a:xfrm,
// or — for a picture that fills a PLACEHOLDER — from the layout, exactly as a
// shape's does. customshape-bitmapfill-srcrect.pptx is one `p:pic` with an empty
// `p:spPr` and it drew nothing at all.
// What it is backed and framed with stands right behind it, as a shape.
function parsePic(pic: PoNode, ctx: SlideContext, group: GroupFrame): Array<BodyElement> {
  const spPr = poChildren(pic).find((c) => poIs(c, 'p:spPr'));
  const ph = parsePh(pic);
  let own = parseXfrmBox(spPr);
  if (!own && ph && ctx.cascade) own = ctx.cascade.geometryFor(ph);
  if (!own) return [];
  // §20.1.7.6 — a picture turns and mirrors in its frame exactly as a shape
  // does, and states it in the same `a:xfrm`.
  const xfrm = spPr ? poChildren(spPr).find((c) => poIs(c, 'a:xfrm')) : undefined;
  const ownSpin = xfrm ? parseXfrm(xfrm) : {};
  const box = group.place(own, ownSpin);
  const spin = turnedBy(group, ownSpin);

  const blipFill = poChildren(pic).find((c) => poIs(c, 'p:blipFill'));
  const blip = blipFill ? poChildren(blipFill).find((c) => poIs(c, 'a:blip')) : undefined;
  const relId = blip ? poAttr(blip, 'embed') : undefined;
  const resource = relId !== undefined ? ctx.resolveImage?.(relId) : undefined;
  const colors = ctx.colors ?? defaultColorResolver;
  if (ctx.undrawn) tellOfFrame(blipFill, spPr, colors, ctx.undrawn);

  // §20.1.8.55 `a:srcRect` — the picture's own edges, cut away before it is
  // stretched into its frame. Unread, every one of 54542_cropped_bitmap.pptx's
  // six cuts of the same logo came out as the whole logo squeezed into a frame
  // shaped for a corner of it.
  // A crop past the picture's edge leaves that part of the frame free, and so does
  // a rectangle of its own to be stretched over (§20.1.8.30 `a:fillRect`).
  const srcRect = blipFill ? poFindDescendant(blipFill, 'a:srcRect') : undefined;
  const stated = cropInFrame(parseSrcRect(srcRect));
  const crop = stated.crop ?? (blipFill ? fillRectCrop(blipFill) : undefined);
  const part = (blipFill ? fillRectBox(blipFill) : undefined) ?? stated.part;
  const frame = { x: box.x, y: box.y, width: box.cx, height: box.cy };
  const drawn = pictureInFrame(frame, part, spin);

  const altText = picAltText(pic);
  const image: ImageBlock = {
    float: floatAt({ x: drawn.x, y: drawn.y, cx: drawn.width, cy: drawn.height }),
    ...(resource !== undefined ? { resource } : {}),
    ...blipLook(blip, colors),
    ...(crop ? { crop } : {}),
    ...(spin.rotation60k ? { rotation60k: spin.rotation60k } : {}),
    ...(spin.flipH ? { flipH: true } : {}),
    ...(spin.flipV ? { flipV: true } : {}),
    width: emuToPt(drawn.width),
    height: emuToPt(drawn.height),
    paragraphProperties: {},
    ...(altText ? { altText } : {}),
    ...linkOfDrawing(pic, ctx, group),
  };
  const seen: BehindPicture = {
    ...(resource !== undefined ? { resource } : {}),
    ...(part ? { imageFillRect: part } : {}),
    ...(crop ? { imageCrop: crop } : {}),
    ...(image.alpha !== undefined ? { alpha: image.alpha } : {}),
  };
  const back = backOfPicture(pic, seen, ctx, group);
  return [...(back ? [{ kind: 'shape' as const, shape: back }] : []), { kind: 'image', image }];
}

// p:nvPicPr/p:cNvPr @descr (preferred) or @title → the picture's alternate text.
function picAltText(pic: PoNode): string | undefined {
  const nvPicPr = poChildren(pic).find((c) => poIs(c, 'p:nvPicPr'));
  const cNvPr = nvPicPr ? poChildren(nvPicPr).find((c) => poIs(c, 'p:cNvPr')) : undefined;
  const descr = cNvPr ? poAttr(cNvPr, 'descr') : undefined;
  const title = cNvPr ? poAttr(cNvPr, 'title') : undefined;
  return (descr ?? title)?.trim() || undefined;
}

const wordsOf = (content: ReadonlyArray<BodyElement>): string =>
  content
    .flatMap((el) => (el.kind === 'paragraph' ? el.paragraph.runs.map((run) => run.text) : []))
    .join('');

// a:txBody → its paragraphs as BodyElements (shared by shape text bodies and
// table cells). Runs inherit the placeholder defaults when a cascade is given,
// then what the shape's or the table's style says over them, and resolve
// colours through the deck's palette.
function txBodyParagraphs(
  txBody: PoNode,
  ph: PlaceholderRef | undefined,
  cascade: PlaceholderCascade | undefined,
  colors: ColorResolver,
  refs: TextRefs | undefined,
  styleRun?: RunProperties,
  themeFonts?: ThemeFonts,
): Array<BodyElement> {
  const content: Array<BodyElement> = [];
  const counters = new AutoCount();
  const marks: ParagraphMarks = {}; // the mark an empty paragraph carries on
  // The body's own `a:lstStyle` is the nearest of its level styles, over what
  // the shape's or the table's style gives the text (probes i8l, i8o). Never
  // read, a text box's own 28 pt red centred list had set it at the deck's
  // 18 pt, black and flush left.
  const lstStyle = poChildren(txBody).find((c) => poIs(c, 'a:lstStyle'));
  const owned =
    cascade && lstStyle && poChildren(lstStyle).length > 0
      ? cascade.withOwnList(lstStyle, styleRun, refs?.bulletPicture)
      : undefined;
  for (const child of poChildren(txBody)) {
    if (!poIs(child, 'a:p')) continue;
    content.push({
      kind: 'paragraph',
      paragraph: parseSlideParagraph(
        child,
        ph,
        owned ?? cascade,
        colors,
        refs,
        counters,
        marks,
        owned ? undefined : styleRun,
        themeFonts,
      ),
    });
  }
  return content;
}

/**
 * §20.1.4.2.14 `a:fontRef` — what a shape's style gives its words: the theme
 * font it names, and the colour. customGeo.pptx's callouts name the minor one,
 * Calibri, where the deck's default text style says Arial, and in Arial
 * "Standards" is wider than the callout drawn round it.
 *
 * @param style  The shape's `p:style`.
 * @param colors The deck's colour resolver.
 * @param fonts  The theme's two faces.
 */
function styleTextProps(
  style: PoNode,
  colors: ColorResolver,
  fonts: ThemeFonts | undefined,
): RunProperties {
  const colorHex = styleRefFontColor(style, colors);
  const face = textFace(style, fonts);
  return {
    ...(colorHex !== undefined ? { colorHex } : {}),
    ...(face !== undefined ? { fontFamily: { ascii: face, hAnsi: face } } : {}),
  };
}

/**
 * `p:txBody` → {@link ShapeTextBody}. `a:bodyPr` carries the insets and the
 * vertical anchor (PX6: anchor `t`/`ctr`/`b`). Exported for sheet shapes
 * (E-SHEET W2) — like SmartArt, they pass no placeholder cascade, so runs use
 * their direct `a:rPr` formatting.
 *
 * @param txBody      The `p:txBody` node.
 * @param ph          The owning placeholder ref, when this is a placeholder shape.
 * @param cascade     The placeholder cascade supplying inherited run defaults.
 * @param colors      The colour resolver for run colours.
 * @param refs        What the text names, by its part's relationships.
 * @param styleRun    What the shape's `p:style` gives its text, over what the
 *                    cascade supplies.
 * @param themeFonts  The deck's two faces, which a typeface may name.
 * @returns The text body, or `undefined` when it holds no paragraphs.
 */
export function parseTxBody(
  txBody: PoNode,
  ph: PlaceholderRef | undefined,
  cascade: PlaceholderCascade | undefined,
  colors: ColorResolver,
  refs: TextRefs | undefined,
  styleRun?: RunProperties,
  themeFonts?: ThemeFonts,
): ShapeTextBody | undefined {
  const content = txBodyParagraphs(txBody, ph, cascade, colors, refs, styleRun, themeFonts);
  if (content.length === 0) return undefined;

  const bodyPr = poChildren(txBody).find((c) => poIs(c, 'a:bodyPr'));
  // §21.1.2.1.2 `a:normAutofit` — the shrink PowerPoint already worked out and
  // wrote down: `@fontScale` is the percentage every run is set at, and
  // `@lnSpcReduction` the percentage taken off the line spacing.
  const fitted = fitToBody(content, bodyPr);
  const lineReduction = lineReductionOf(bodyPr);
  // An attribute the slide's placeholder leaves out is its layout's, or its master's.
  const bodies = [bodyPr, ...((ph && cascade?.bodyPropsFor(ph)) ?? [])];
  const stating = (name: string): PoNode | undefined =>
    bodies.find((body) => poAttr(body, name) !== undefined);
  const stated = (name: string): string | undefined => poAttr(stating(name), name);
  const isOn = (name: string): boolean => ['1', 'true'].includes(stated(name) ?? '');
  const lIns = poIntAttr(stating('lIns'), 'lIns');
  const tIns = poIntAttr(stating('tIns'), 'tIns');
  const rIns = poIntAttr(stating('rIns'), 'rIns');
  const bIns = poIntAttr(stating('bIns'), 'bIns');
  // ST_TextWrappingType §20.1.10.85 — `wrap="none"` lets every line run as far
  // as its words do, whatever the box's width. The layout already reads
  // `noWrap` as an unbounded inner width; nothing fed it from a slide.
  const wrap = stated('wrap');
  // §20.1.10.42 — a `normAutofit` states what PowerPoint settled on, and an
  // attribute it leaves out is its default: no scale is 100 %, which is how it
  // writes text that fits at the size it states. customGeo.pptx's slide 41
  // gives up a tenth of its line spacing and none of its size. Of the slides of
  // the corpus whose text we measured a little too tall and set smaller, all
  // had it right (the thumbnail of GeomLec1.pptx, LibreOffice for the others).
  // Only a diagram we laid out ourselves is text nobody has fitted. Text at a
  // stated scale is left there, whatever its face.
  const autofit = bodyPr ? poChildren(bodyPr).find((c) => poIs(c, 'a:normAutofit')) : undefined;
  const shrinkToFit: ShapeTextBody['shrinkToFit'] =
    autofit === undefined || poPercentAttr(autofit, 'fontScale', 1000) !== undefined
      ? undefined
      : poAttr(autofit, UNFITTED) === '1'
        ? true
        : 'in stand-in';
  // Old WordArt that follows a path is set as large as fills it, whatever size
  // its runs state (tdf125573_FontWorkScaleX.pptx, in PowerPoint's own thumbnail).
  const bent = bodyPr ? textWarp(bodyPr) : undefined;
  const old = ['1', 'true'].includes((bodyPr && poAttr(bodyPr, 'fromWordArt')) ?? '');
  const warp = bent && old && followsPath(bent.preset) ? { ...bent, fillsPath: true } : bent;
  // §20.1.10.83 `vert` — text set along the box's long axis. The docx side has
  // read this for as long as it has had text boxes; the slide side never did,
  // and shape-text-rotate.pptx's word lay flat across a pentagon that both
  // references set on its side. The East-Asian stacked modes read top-to-bottom
  // the way `vert` does; only the quarter turn differs.
  const v = stated('vert');
  const vertical: ShapeTextBody['vertical'] | undefined =
    v === 'vert270' ? 'vert270' : v !== undefined && v !== 'horz' ? 'vert' : undefined;
  // §20.1.10.55 — the words stay level however far the shape is turned.
  const upright = isOn('upright');
  if (refs?.undrawn) {
    tellOfBody(bodyPr, refs.undrawn);
    tellOfDirection(v, wordsOf(content), refs.undrawn);
  }
  const anchorCtr = isOn('anchorCtr');
  const rotation60k = (poIntAttr(stating('rot'), 'rot') ?? 0) % FULL_TURN_60K;
  const cameraTurn60k = cameraTurn(bodyPr);
  // A master title anchored `ctr` centres the slide's title in its box.
  const anchor = bodies
    .map((body) => poAttr(body, 'anchor'))
    .find((at): at is 't' | 'ctr' | 'b' => at === 't' || at === 'ctr' || at === 'b');
  // multicol.pptx states its columns in its layout alone.
  const [own, near, far] = bodies.map(statedColumns);
  const { count = 1, gap, rightToLeft } = { ...far, ...near, ...own };
  return {
    content: fitted,
    ...(count > 1
      ? {
          columns: {
            count,
            ...(gap !== undefined ? { gap } : {}),
            ...(rightToLeft === true ? { rightToLeft } : {}),
          },
        }
      : {}),
    ...(lIns !== undefined ? { insetLeft: emuToPt(lIns) } : {}),
    ...(tIns !== undefined ? { insetTop: emuToPt(tIns) } : {}),
    ...(rIns !== undefined ? { insetRight: emuToPt(rIns) } : {}),
    ...(bIns !== undefined ? { insetBottom: emuToPt(bIns) } : {}),
    ...(anchor ? { anchor } : {}),
    ...(anchorCtr ? { anchorCtr } : {}),
    ...(rotation60k !== 0 ? { rotation60k } : {}),
    ...(cameraTurn60k ? { cameraTurn60k } : {}),
    ...(vertical ? { vertical } : {}),
    ...(isUprightEastAsian(v) ? { uprightEastAsian: true as const } : {}),
    ...(upright ? { upright } : {}),
    ...(wrap === 'none' ? { noWrap: true } : {}),
    ...(isOn('spcFirstLastPara') ? { keepsOuterSpace: true as const } : {}),
    ...(shrinkToFit !== undefined ? { shrinkToFit } : {}),
    ...(lineReduction !== undefined ? { lineReduction } : {}),
    ...(warp ? { warp } : {}),
  };
}

/**
 * §21.1.2.1.2 — the body's text at the size the autofit settled on.
 *
 * The scale is a property of the BODY that reaches every run in it, so it is
 * applied here rather than carried down: a run in the model already holds the
 * size it inherited, and the shrink multiplies exactly that. Unread, the text
 * PowerPoint squeezed to 62% of its style overflowed the placeholder it was
 * squeezed to fit.
 *
 * @param content The body's paragraphs.
 * @param bodyPr  The body's `a:bodyPr`, which carries the autofit.
 * @returns The paragraphs, scaled; the same array when nothing is stated.
 */
function fitToBody(content: Array<BodyElement>, bodyPr: PoNode | undefined): Array<BodyElement> {
  const fit = bodyPr ? poChildren(bodyPr).find((c) => poIs(c, 'a:normAutofit')) : undefined;
  // §20.1.10.67 / §20.1.10.77 — either may be spelled as a percentage with
  // its sign (the standard's own example is `fontScale="92.000%"`), the same
  // scale as 92000.
  const scale = fit ? poPercentAttr(fit, 'fontScale', 1000) : undefined;
  const fontScale = scale !== undefined && scale > 0 ? scale / 100000 : undefined;
  const reduction = lineReductionOf(bodyPr);
  if (fontScale === undefined && reduction === undefined) return content;
  return content.map((el) => {
    if (el.kind !== 'paragraph') return el;
    const p = el.paragraph;
    // §17.3.1.33 — the model states "single" as 12pt under the `auto` rule
    // (240 twips), so a fifth off the spacing is 2.4pt of the same unit less.
    // It comes off spacing stated in percent and leaves an exact one alone.
    const { spacingLine = SINGLE_LINE, spacingLineRule = 'auto' } = p.properties;
    const line =
      reduction === undefined || spacingLineRule !== 'auto'
        ? undefined
        : pt(Math.max(spacingLine - reduction * SINGLE_LINE, 0));
    // The mark is set at the scale too: an empty paragraph is as tall as its
    // mark, and left at its stated size it kept the box's blank lines at full
    // height under text set at a fraction of its own.
    const mark = p.properties.runProperties;
    const markSize =
      fontScale === undefined || mark?.fontSizePt === undefined
        ? undefined
        : pt(mark.fontSizePt * fontScale);
    return {
      ...el,
      paragraph: {
        ...p,
        properties: {
          ...p.properties,
          ...(line !== undefined ? { spacingLine: line, spacingLineRule: 'auto' as const } : {}),
          ...(markSize !== undefined ? { runProperties: { ...mark, fontSizePt: markSize } } : {}),
        },
        runs:
          fontScale === undefined
            ? p.runs
            : p.runs.map((run) =>
                run.properties.fontSizePt === undefined
                  ? run
                  : {
                      ...run,
                      properties: {
                        ...run.properties,
                        fontSizePt: pt(run.properties.fontSizePt * fontScale),
                      },
                    },
              ),
      },
    };
  });
}

/** The model's "single" line, under the `auto` rule. */
const SINGLE_LINE = 12;

/** `a:normAutofit @lnSpcReduction`, 0.2 for a fifth of a line; `undefined` where there is none. */
function lineReductionOf(bodyPr: PoNode | undefined): number | undefined {
  const fit = bodyPr ? poChildren(bodyPr).find((c) => poIs(c, 'a:normAutofit')) : undefined;
  const reduction = poPercentAttr(fit, 'lnSpcReduction', 1000) ?? 0;
  return reduction > 0 ? Math.min(reduction, 100000) / 100000 : undefined;
}

// The paragraph mark the body's last paragraph ended on, which an empty
// paragraph that states none of its own carries on (probes i8k2, i8k3).
interface ParagraphMarks {
  previous?: RunProperties;
}

// a:p → Paragraph. The outline level (a:pPr @lvl) selects the placeholder's
// default run formatting; @algn sets the alignment; @marL/@indent (else the
// level's) the indent; a:buChar/a:buAutoNum a materialized list marker
// run (PX6). Runs come from a:r, a:fld (a text field's cached a:t) and a14:m.
function parseSlideParagraph(
  aP: PoNode,
  ph: PlaceholderRef | undefined,
  cascade: PlaceholderCascade | undefined,
  colors: ColorResolver,
  refs: TextRefs | undefined,
  counters: AutoCount,
  marks: ParagraphMarks,
  styleRun?: RunProperties,
  themeFonts?: ThemeFonts,
): Paragraph {
  const pPr = poChildren(aP).find((c) => poIs(c, 'a:pPr'));
  const level = (pPr ? poIntAttr(pPr, 'lvl') : undefined) ?? 0;
  // Each face is a property of its own in the levels (probe pea), and so here:
  // a style that names a Latin face leaves the East Asian one where it was, by
  // analogy, not measured.
  const layers = layerRunProps(cascade ? cascade.defaultsFor(ph, level) : {}, styleRun ?? {});
  const defaults: RunProperties = settleRunProps(layers);
  // What the deck, the master and the prototypes say this paragraph looks like
  // — the paragraph's own pPr states only where it differs.
  const inherited: ParagraphProperties = cascade ? cascade.paragraphDefaultsFor(ph, level) : {};
  const algn = pPr ? poAttr(pPr, 'algn') : undefined;
  // A formula on a line of its own says where it stands where the paragraph does not, as
  // in a document (not measured in PowerPoint).
  const side =
    (algn !== undefined ? ALGN_TO_ALIGNMENT[algn] : undefined) ??
    formulaSide(aP) ??
    inherited.alignment;
  // §21.1.2.2.7 `@rtl` — the paragraph reads right to left only when it, or
  // the level it inherits from, says so. PowerPoint never guesses: Hebrew
  // without rtl="1" runs left to right, flush left (probe rd2). `algn` names a
  // SIDE of the box whatever the direction: an rtl paragraph set "l" stands at
  // the left, one that names none at the right. A `bidi` paragraph's "left" is
  // its start, so the side is stored crossed over.
  const rtlAttr = pPr ? poAttr(pPr, 'rtl') : undefined;
  const rtl =
    rtlAttr !== undefined ? rtlAttr === '1' || rtlAttr === 'true' : inherited.bidi === true;
  const alignment = rtl && side === 'left' ? 'right' : rtl && side === 'right' ? 'left' : side;

  const runs: Array<Run> = [];
  // What linked words look like but for the link.
  const unlinked = new Map<Run, RunProperties>();
  for (const child of poChildren(aP)) {
    // §21.1.2.2.1 `a:br` — the break the author typed inside a paragraph. Read
    // as nothing, the two halves ran together and the box broke the result
    // wherever it fell: smartart-font-size's node reads "Max size(65 / pt)"
    // where every reader has "Max size / (65 pt)".
    if (poIs(child, 'a:br')) {
      const last = runs[runs.length - 1];
      if (last && !last.math && /[^\n]$/.test(last.text)) {
        runs[runs.length - 1] = { ...last, text: `${last.text}\n` };
        continue;
      }
      // With no words before it, it is all its line has, and the line is as
      // tall as the break: PowerPoint leaves a line of 54 pt between the two of
      // KEY02's title. One that opens its paragraph was lost.
      const rPr = poChildren(child).find((c) => poIs(c, 'a:rPr'));
      const own = rPr ? rPrToRunProps(rPr, colors, themeFonts) : {};
      runs.push({ text: '\n', properties: settleRunProps(layerRunProps(defaults, own)) });
      continue;
    }
    if (poIs(child, 'a14:m')) {
      runs.push(...drawingFormulas(child, defaults, colors, themeFonts));
      continue;
    }
    if (poIs(child, 'a:r') || poIs(child, 'a:fld')) {
      runs.push(...parseSlideRun(child, layers, colors, refs, unlinked, themeFonts));
    }
  }
  // §21.1.2.2.3 `a:endParaRPr` — the properties of the paragraph MARK, over
  // the level's like a run's. On a paragraph with no runs it is the only thing
  // that says how tall the line is, and a blank line that measures the
  // layout's default instead of the size the file names is the wrong height:
  // shape-macro-ext-ref.xlsx opens its button's text with an empty 14pt
  // paragraph, and collapsing it drew the caption 12pt above where both
  // references put it. A paragraph that states no mark ends on its last run,
  // and an EMPTY one that states none carries on the mark before it, as
  // pressing Enter does: PowerPoint sets it 24 pt after a 24 pt line, 12 after
  // a 12, 10 after a 24 pt line whose mark says 10, and at its level's size
  // only where nothing comes before it (probes i8k, i8k2, i8k3). Set at the
  // level's 32 pt, alterman_security's blank lines between its 18 pt bullets
  // pushed the last of them off the slide.
  const endRPr = poChildren(aP).find((c) => poIs(c, 'a:endParaRPr'));
  const mark: RunProperties = endRPr
    ? settleRunProps(layerRunProps(defaults, rPrToRunProps(endRPr, colors, themeFonts)))
    : (runs[runs.length - 1]?.properties ?? marks.previous ?? defaults);
  marks.previous = mark;
  const empty = runs.length === 0;
  // The mark's properties belong to the PARAGRAPH (§17.3.1.31 `w:pPr/w:rPr`
  // is the same idea): an empty run carries no token, so a blank line took the
  // layout's 12pt default rather than the size its level gives it — and a deck
  // that spaces its bullets with blank lines set them a third too close
  // (GeomLec1). So did a line of blanks alone, whose size is theirs.
  const markProps = wordlessLineProps(runs, mark);
  if (refs?.undrawn) tellOfParagraph(pPr, runs, refs.undrawn);

  // §21.1.2.2.7 — marL is the text's left margin, @indent the first-line/hang.
  // Absent, the level's own says it, and a level that names none sets the
  // text at the box's edge: PowerPoint indents a body's second level by the
  // master's 54 pt, and a text box's or a title's second and third level that
  // nothing indents not at all (probe i8c), where half an inch a level had
  // stood in for both.
  const marL = pPr ? poIntAttr(pPr, 'marL') : undefined;
  const indent = pPr ? poIntAttr(pPr, 'indent') : undefined;
  const indentLeft = marL !== undefined ? emuToPt(marL) : undefined;
  // `@marR` stands in from the paragraph's end: from the right of one read left
  // to right, where a centred line centres on what is left of the box, and
  // from the left of one read right to left (probes i8o, rd3). Never read.
  const marR = pPr ? poIntAttr(pPr, 'marR') : undefined;
  // The first line begins at the margin and the indent together, but never
  // outside the text area, at every alignment: PowerPoint sets a paragraph
  // whose indent is -27 pt and whose margin is 0 or 13.5 pt from the edge on,
  // and centres its first line where the rest are centred (probes i10a A1 to
  // A9). Read as stated, "Poor grades" on a slide of aascu.org's summit deck
  // stood 13 pt left of the middle of its box.
  const hang = indent !== undefined ? emuToPt(indent) : (inherited.indentFirstLine ?? 0);
  const left = indentLeft ?? inherited.indentLeft ?? 0;
  const first = pt(Math.max(hang, -left));
  // Each part of a bullet inherits on its own: the paragraph may restate the
  // size and leave the character to its level.
  const bullet = mergeBullet(
    cascade?.bulletFor(ph, level),
    parseBullet(pPr, colors, refs?.bulletPicture),
  );
  // An empty paragraph is no item of the list: PowerPoint numbers the lines
  // around it 1, 2, 3 where it stands between them (probe i8n), and
  // LibreOffice draws nothing in front of it either. Drawn, a deck that spaces
  // its bullets with blank lines showed a dot on each of them.
  const picture = empty || bullet?.kind !== 'picture' ? undefined : bullet.picture?.();
  const number = counters.step(level, numberingOf(bullet), !empty);
  const marker = empty || picture ? undefined : bulletMarker(bullet, number);
  // The bullet of linked words is no part of the link: it is the text's colour
  // in the thumbnail PowerPoint left in tdf54037.pptx.
  const led = runs[0];
  const base = (led && (unlinked.get(led) ?? led.properties)) ?? mark;
  if (picture && bullet) {
    runs.unshift(
      ...pictureBulletRuns(picture, bulletProps(base, bullet, themeFonts), pt(Math.max(0, -hang))),
    );
  } else if (marker !== undefined && bullet) {
    // §21.1.2.4.2/.3 — a bullet is drawn at the size of the TEXT IT LEADS,
    // scaled by `a:buSzPct` or overruled by `a:buSzPts`. Drawn at the level's
    // inherited size instead, ArtisticEffectSample's dots came out 48pt in
    // front of 18pt text and every line stood three times too tall.
    runs.unshift({
      // The words begin the indent's length after the bullet does, or right
      // behind it. What the run ends in is for the formats that lay nothing out.
      text: marker + (hang < 0 ? '\t' : '  '),
      properties: bulletProps(base, bullet, themeFonts),
      listMarker: true,
      listMarkerIndentPt: pt(Math.max(0, -hang)),
    });
  }

  // The size of the paragraph's TEXT, not its bullet's: a bullet three times
  // the size of its 18 pt text took 20 % before as 12.96 pt where PowerPoint
  // leaves 4.32, with the bullet or without (probe i8m).
  const text = runs.find((r) => r.listMarker !== true);
  const sizePt = (empty ? mark : text?.properties)?.fontSizePt ?? defaults.fontSizePt;
  // Only a paragraph with a tab among its words says where its tabs go. An
  // automatic stop stands every inch where nobody states a size (probe i10a C1).
  const { tabs, defaultTabStopPt, ...rest } = { ...inherited, ...tabProps(pPr) };
  const tabbed = runs.some((r) => r.listMarker !== true && r.text.includes('\t'));

  return {
    properties: {
      ...rest,
      ...(tabbed ? { defaultTabStopPt: defaultTabStopPt ?? DEFAULT_TAB_PT } : {}),
      ...(tabbed && tabs ? { tabs } : {}),
      ...(alignment ? { alignment } : {}),
      bidi: rtl,
      ...(indentLeft !== undefined ? { indentLeft } : {}),
      ...(marR !== undefined ? { indentRight: emuToPt(marR) } : {}),
      ...(indent !== undefined || first !== hang ? { indentFirstLine: first } : {}),
      // §21.1.2.2.5/.9/.10 — the paragraph's own line height and the space
      // around it, including the spelling that states a FRACTION of a line:
      // that fraction is of THIS paragraph's text, whose size is settled here.
      ...lineSpacing(pPr),
      // A fraction the paragraph inherits is of its own text too, not of the
      // size its level names: PowerPoint sets 20 % before 18 pt text at
      // 4.32 pt under a body style of 32 pt (probe i8k), where 7.68 had
      // stood, and alterman_security's bullets had drifted apart by it.
      ...inheritedSpacing(cascade?.spacingFractionsFor(ph, level), sizePt),
      ...ownSpacing(pPr, sizePt),
      ...(markProps && markProps.fontSizePt !== undefined ? { runProperties: markProps } : {}),
    },
    runs,
    ...(level > 0 || number !== undefined
      ? { listPlace: { level, ...(number !== undefined ? { number } : {}) } }
      : {}),
  };
}

// The space its level states as a fraction of a line, of this paragraph's
// text.
function inheritedSpacing(
  fractions: { readonly before?: number; readonly after?: number } | undefined,
  sizePt: number | undefined,
): ParagraphProperties {
  const before = spacingFromLineFraction(fractions?.before, sizePt);
  const after = spacingFromLineFraction(fractions?.after, sizePt);
  return {
    ...(before !== undefined ? { spacingBefore: before } : {}),
    ...(after !== undefined ? { spacingAfter: after } : {}),
  };
}

// The paragraph's own `a:spcBef`/`a:spcAft`, whichever spelling it uses: the
// distance as stated, the fraction resolved against the size just settled.
function ownSpacing(pPr: PoNode | undefined, sizePt: number | undefined): ParagraphProperties {
  const fractions = spacingFractions(pPr);
  const before = spacingFromLineFraction(fractions?.before, sizePt);
  const after = spacingFromLineFraction(fractions?.after, sizePt);
  const points = (tag: string): Pt | undefined => {
    const holder = pPr ? poChildren(pPr).find((c) => poIs(c, tag)) : undefined;
    const node = holder ? poChildren(holder).find((c) => poIs(c, 'a:spcPts')) : undefined;
    const val = node ? poIntAttr(node, 'val') : undefined;
    return val === undefined ? undefined : pt(val / 100);
  };
  const [beforePt, afterPt] = [points('a:spcBef') ?? before, points('a:spcAft') ?? after];
  return {
    ...(beforePt !== undefined ? { spacingBefore: beforePt } : {}),
    ...(afterPt !== undefined ? { spacingAfter: afterPt } : {}),
  };
}

// §21.1.2.4 — the marker's own formatting: the size of the text it leads (a
// percentage of it, or a size stated outright), the colour the paragraph
// gives it and the face `a:buFont` states its character in (§21.1.2.4.5).
// A symbol face's character is read out of it as Unicode (bulletMarker) and
// drawn in the text's face; any other face draws it: an Arial "•" in front of
// Calibri text is Arial's larger dot, and `a:buFontTx` keeps the text's.
function bulletProps(
  base: RunProperties,
  bullet: LevelBullet,
  themeFonts?: ThemeFonts,
): RunProperties {
  const named = bullet.kind === 'char' && !bullet.faceFollowsText ? bullet.face : undefined;
  const face = named ? resolveThemeFont(named, themeFonts) || undefined : undefined;
  const ownFace = face !== undefined && !isSymbolFont(face) && !isSymbolFont(named);
  const sizePt =
    bullet.sizePts ??
    (bullet.sizePct !== undefined && base.fontSizePt !== undefined
      ? base.fontSizePt * bullet.sizePct
      : undefined);
  // A raised first word raises no bullet, and no line under it or through it
  // runs on under the bullet: the same thumbnail, and LibreOffice.
  const {
    verticalAlign: _align,
    scriptRise: _rise,
    underline: _ruled,
    underlineColorHex: _ruledIn,
    strike: _struck,
    doubleStrike: _struckTwice,
    ...onLine
  } = base;
  const { textAlpha: _alpha, textGradient: _sweep, plainColor: _plain, ...filled } = onLine;
  return {
    ...(bullet.colorHex !== undefined ? filled : onLine),
    ...(sizePt !== undefined ? { fontSizePt: pt(sizePt) } : {}),
    ...(bullet.colorHex !== undefined ? { colorHex: bullet.colorHex } : {}),
    ...(ownFace ? { fontFamily: { ...base.fontFamily, ascii: face, hAnsi: face } } : {}),
  };
}

// a:pPr bullet → the marker text to prepend, or undefined for no bullet (the
// gap after it is the caller's, since only a hanging indent earns a tab).
// a:buNone suppresses; a:buChar is literal; a:buAutoNum writes the number its
// text's count has come to.
function bulletMarker(
  bullet: LevelBullet | undefined,
  number: number | undefined,
): string | undefined {
  // A paragraph states a bullet only where it differs from the one its level
  // already carries — from the prototype, the master's family style or the
  // deck's default. Read as "no bullet unless this paragraph draws one", every
  // list that leaves its dot to the master came out flat (themes.pptx writes
  // one bare line on its second slide and the dot in front of it is nine
  // levels up).
  if (!bullet || bullet.kind === 'none' || bullet.kind === undefined) return undefined;
  // §21.1.2.4.5 `a:buFont` — the character is stated IN THAT FACE, and the
  // symbol faces are not alphabets: Wingdings `l` is a filled circle, not a
  // letter. 45541_Header's every bullet is one, and drawn in the text's own
  // font it printed a column of `l`s down the slide. The face inherits on its
  // own, so it is read once the levels are merged (probe i9k).
  if (bullet.kind === 'picture') return '•'; // it cannot be read
  if (bullet.kind === 'char') {
    return fromSymbolFont(bullet.char ?? '•', bullet.faceFollowsText ? undefined : bullet.face);
  }
  return autoNumberText(bullet.type ?? DEFAULT_SCHEME, number ?? 1);
}

/** What a bullet states of a number, where it is one. */
const numberingOf = (bullet: LevelBullet | undefined): AutoNumbering | undefined =>
  bullet?.kind === 'autoNum'
    ? { scheme: bullet.type ?? DEFAULT_SCHEME, startAt: bullet.startAt ?? 1 }
    : undefined;

// a:r / a:fld → Run. The placeholder defaults sit under the run's own a:rPr, so
// direct formatting always wins. a:rPr/a:hlinkClick @r:id resolves to a run href
// (PX6), and `unlinked` is told what linked words look like without it.
function parseSlideRun(
  node: PoNode,
  defaults: RunProperties,
  colors: ColorResolver,
  refs: TextRefs | undefined,
  unlinked: Map<Run, RunProperties>,
  themeFonts?: ThemeFonts,
): Array<Run> {
  const t = poChildren(node).find((c) => poIs(c, 'a:t'));
  // §21.1.2.2.4 `a:fld @type` — the saved text of a slide's number is "‹#›" on a
  // master, whose own shapes every slide shows.
  const number = poAttr(node, 'type') === 'slidenum' ? refs?.slideNumber?.() : undefined;
  const text = number !== undefined ? String(number) : t ? poText(t) : '';
  if (text.length === 0) return [];
  const rPr = poChildren(node).find((c) => poIs(c, 'a:rPr'));
  if (refs?.undrawn && text.trim() !== '') tellOfLetters(rPr, refs.undrawn);
  const link = textLinkOf(rPr, refs?.hyperlink);
  const layered = layerRunProps(defaults, rPrToRunProps(rPr, colors, themeFonts));
  const run: Run = {
    text,
    properties: link ? linkedLook(layered, link, colors) : settleRunProps(layered),
    ...link?.target,
  };
  const sym = rPr ? poChildren(rPr).find((c) => poIs(c, 'a:sym')) : undefined;
  const read = withSymbolsRead(
    run,
    sym ? resolveThemeFont(poAttr(sym, 'typeface')?.trim(), themeFonts) : undefined,
  ).flatMap((r) =>
    r.symbolsRead ? [r] : withComplexScriptFaces(r, layered.fontFamily?.cs, themeFonts),
  );
  if (link && read[0]) unlinked.set(read[0], settleRunProps(layered));
  return read;
}

// §21.1.3 a:tbl → a FlowDoc Table: grid column widths (a:tblGrid/a:gridCol @w),
// rows (a:tr) and cells (a:tc) with their text and merge state.
function parseTable(
  tbl: PoNode,
  colors: ColorResolver,
  resolveTableStyle?: (styleId: string | undefined) => PoNode | undefined,
  theme?: TableStyleTheme,
  cascade?: PlaceholderCascade,
  refs?: TextRefs,
): Table {
  const grid: Array<Pt> = [];
  const tblGrid = poChildren(tbl).find((c) => poIs(c, 'a:tblGrid'));
  if (tblGrid) {
    for (const col of poChildren(tblGrid)) {
      if (poIs(col, 'a:gridCol')) grid.push(emuToPt(poIntAttr(col, 'w') ?? 0));
    }
  }
  // §20.1.4.2.24 — almost everything a table LOOKS like is in the style it
  // names: the header's fill, the banding, the rules between the cells.
  const tblPr = poChildren(tbl).find((c) => poIs(c, 'a:tblPr'));
  const style = resolveTableStyle?.(tableStyleId(tblPr));
  if (refs?.undrawn) {
    const ground = style && poChildren(style).find((c) => poIs(c, 'a:tblBg'));
    tellOfTable({ tblPr, ground, effects: theme?.effects }, colors, refs.undrawn);
  }
  const flags = tableStyleFlags(tblPr);
  // The table's own fill lies under all its cells: a cell that has none, of
  // its own or from the style, shows it. tdf127237 says `a:noFill` on every
  // cell over a blue table, and drew white under the style's white text.
  const tableFill = tableOwnFill(tblPr, colors);
  const onTable = (cell: TableCell): TableCell =>
    tableFill === undefined || cell.properties.shading
      ? cell
      : { ...cell, properties: { ...cell.properties, shading: tableFill } };
  const trs = poChildren(tbl).filter((tr) => poIs(tr, 'a:tr'));
  // A table sets its text in the theme's minor font wherever its style names
  // no face, and where it has no style at all: over the master's otherStyle,
  // whose size and alignment still reach the cell but whose face does not.
  // PowerPoint reads Georgia, our probes' minor font, back from every cell
  // of a styleless table whose otherStyle says `+mj-lt` (i9b) or Tahoma (i9d),
  // empty or `lang="ja-JP"`; the deck default's face reaches only a text box
  // (i9c). A run that names its own face keeps it.
  const minorFace = theme?.fonts?.minor.latin || undefined;
  const tableFace: RunProperties | undefined = minorFace
    ? { fontFamily: { ascii: minorFace, hAnsi: minorFace } }
    : undefined;
  // §21.1.3.16 `a:tc@rowSpan` — a vertical merge ends on the row its origin's
  // span reaches, and that continuation is the merge's 'end' (CellMerge), as the
  // .docx, .doc and .xlsx readers mark it: left a 'middle', it kept the merged
  // box's bottom rule from being drawn, which no row below put back when the
  // merge ran to the foot of the table (tdf135843_insideH's last left cell).
  const mergeEnds = new Set<string>();
  trs.forEach((tr, r) => {
    poChildren(tr)
      .filter((tc) => poIs(tc, 'a:tc'))
      .forEach((tc, col) => {
        const span = poIntAttr(tc, 'rowSpan') ?? 1;
        if (span > 1) mergeEnds.add(`${Math.min(r + span, trs.length) - 1}:${col}`);
      });
  });
  // A merge down is one cell, in the fill of the one that opens it: a row under it
  // paints its slice of the merge, and had its own band's or its own cell's fill there.
  const opened = new Map<number, TableCell>();
  const inMerge = (cell: TableCell, col: number): TableCell => {
    const { merge, shading: _own, ...rest } = cell.properties;
    if (merge === 'start') opened.set(col, cell);
    const above = merge === 'middle' || merge === 'end' ? opened.get(col) : undefined;
    if (!above) return cell;
    const { shading } = above.properties;
    return {
      ...cell,
      properties: { ...rest, ...(merge ? { merge } : {}), ...(shading ? { shading } : {}) },
    };
  };
  // A cell's text is read with its part of the style already known: the style
  // sets it over the master's text style and under the cell's own runs, so the
  // master's `tx1` cannot turn a white header black.
  const rows = trs.map((tr, r) => {
    // A cell stands in the grid column its place among ALL the row's cells
    // gives, the ones a span covers included.
    const all = poChildren(tr).filter((tc) => poIs(tc, 'a:tc'));
    return parseTableRow(tr, rowCells(tr), (tc) => {
      const at = {
        row: r,
        rowCount: trs.length,
        col: all.indexOf(tc),
        colCount: grid.length,
        colSpan: poIntAttr(tc, 'gridSpan') ?? 1,
        rowSpan: poIntAttr(tc, 'rowSpan') ?? 1,
      };
      const part = style ? cellStyle(style, flags, at, colors, theme) : undefined;
      const read = parseTableCell(
        tc,
        colors,
        cascade?.tableCells,
        part ? { ...tableFace, ...cellTextProps(part) } : tableFace,
        theme?.fonts,
        refs,
      );
      const cell =
        read.properties.merge === 'middle' && mergeEnds.has(`${r}:${at.col}`)
          ? { ...read, properties: { ...read.properties, merge: 'end' as const } }
          : read;
      return inMerge(
        onTable(part ? withCellStyle(cell, cellSaysNoFill(tc) ? withoutFill(part) : part) : cell),
        at.col,
      );
    });
  });
  return { properties: {}, grid, rows };
}

// The cells a row HAS: a horizontal-merge continuation is covered by the
// gridSpan origin, so it is dropped and the origin's colSpan carries the width
// (the FlowDoc model omits placeholder cells for spanned columns).
function rowCells(tr: PoNode): Array<PoNode> {
  return poChildren(tr).filter((tc) => poIs(tc, 'a:tc') && poAttr(tc, 'hMerge') !== '1');
}

function parseTableRow(
  tr: PoNode,
  cells: Array<PoNode>,
  parseCell: (tc: PoNode, col: number) => TableCell,
): TableRow {
  const h = poIntAttr(tr, 'h');
  // §21.1.3.18 `a:tr@h` — the height the row asks for, which it keeps unless
  // its own text needs more. Stated without a rule it was ignored entirely, and
  // every slide table came out as tight as its text (table_test2's rows are
  // 36pt, 29pt, 15pt and we drew four equal thin ones).
  return {
    properties: { ...(h !== undefined ? { height: emuToPt(h), heightRule: 'atLeast' } : {}) },
    cells: cells.map(parseCell),
  };
}

function parseTableCell(
  tc: PoNode,
  colors: ColorResolver,
  cascade: PlaceholderCascade | undefined,
  styleRun: RunProperties | undefined,
  themeFonts: ThemeFonts | undefined,
  refs: TextRefs | undefined,
): TableCell {
  const txBody = poChildren(tc).find((c) => poIs(c, 'a:txBody'));
  const content = txBody
    ? txBodyParagraphs(txBody, undefined, cascade, colors, refs, styleRun, themeFonts)
    : [];
  const gridSpan = poIntAttr(tc, 'gridSpan');
  const rowSpan = poIntAttr(tc, 'rowSpan');
  // Vertical merge: the origin carries @rowSpan (→ 'start'); a continuation cell
  // carries @vMerge="1" (→ 'middle') and is kept so the column slot stays filled.
  const merge: CellMerge | undefined =
    rowSpan !== undefined && rowSpan > 1
      ? 'start'
      : poAttr(tc, 'vMerge') === '1'
        ? 'middle'
        : undefined;
  const tcPr = poChildren(tc).find((c) => poIs(c, 'a:tcPr'));
  if (refs?.undrawn) tellOfCell(tcPr, wordsOf(content), refs.undrawn);
  // §21.1.3.17 `@marL`/`@marR`/`@marT`/`@marB` — the cell's margins, a tenth of
  // an inch at the sides and half that above and below when it states none:
  // PowerPoint reads 7.2 and 3.6 pt back on every cell of probe i6a. Left to
  // Word's 5.4 pt sides and no top at all, a slide table's text touched the
  // rule above it, and a turned cell's lines, which run along the height,
  // began at the cell's very edge.
  const mar = (name: string, emu: number): Pt =>
    emuToPt((tcPr ? poIntAttr(tcPr, name) : undefined) ?? emu);
  const margins = {
    left: mar('marL', 91440),
    right: mar('marR', 91440),
    top: mar('marT', 45720),
    bottom: mar('marB', 45720),
  };
  const fill = cellFill(tcPr, colors);
  const borders = tcPr ? cellOwnBorders(tcPr, colors) : undefined;
  // §21.1.3.17 `@vert` — the cell's text turned a quarter. `eaVert` is the East
  // Asian spelling of the same clockwise turn; `wordArtVert` stacks upright
  // glyphs, which is not a turn (CellProperties.stacked).
  const vert = tcPr ? poAttr(tcPr, 'vert') : undefined;
  const textDirection =
    vert === 'vert' || vert === 'eaVert' || vert === 'mongolianVert'
      ? ('vert' as const)
      : vert === 'vert270'
        ? ('vert270' as const)
        : undefined;
  // §21.1.3.17 `@anchor` — where the text sits in a cell taller than it: at
  // the top, the middle or the bottom between the top and bottom margins
  // (probe i8p). A turned cell's text sits across it the same way, from the
  // side its lines' tops face (see CellProperties.turnedMeasure). Unread,
  // every cell's text stood at the top: tdf131905's and tdf149785's figures,
  // which the deck sets in the middle of their rows.
  const anchor = tcPr ? poAttr(tcPr, 'anchor') : undefined;
  const verticalAlign =
    anchor === 'ctr'
      ? ('center' as const)
      : anchor === 'b'
        ? ('bottom' as const)
        : anchor === 't'
          ? ('top' as const)
          : undefined;
  return {
    properties: {
      ...(gridSpan !== undefined && gridSpan > 1 ? { colSpan: gridSpan } : {}),
      ...(merge ? { merge } : {}),
      ...(fill ? { shading: cellShading(fill) } : {}),
      ...(borders ? { borders } : {}),
      margins,
      ...(verticalAlign ? { verticalAlign } : {}),
      // …and its lines break at the height its row asks for, which the row then
      // keeps: PowerPoint wraps tdf100926's "Top to Bottom vertical text" in
      // two lines in its 119 pt row, and breaks a word longer than a 100 pt
      // row inside the word (probe i6c).
      ...(textDirection ? { textDirection, turnedMeasure: 'row' as const } : {}),
      ...(isUprightEastAsian(vert) ? { uprightEastAsian: true as const } : {}),
      // …and stacked, its characters upright one under another (probe i8v).
      ...(vert === 'wordArtVert' ? { stacked: true as const } : {}),
    },
    content,
  };
}

// §21.1.3.17 — a cell states its own four rules as `a:lnL`/`a:lnR`/`a:lnT`/
// `a:lnB`, each an ordinary `a:ln`, and they beat the table style's. tdf164936
// is one empty cell with three blue rules and a fourth at zero alpha.
const CELL_LINES: ReadonlyArray<readonly [string, keyof CellBorders]> = [
  ['a:lnL', 'left'],
  ['a:lnR', 'right'],
  ['a:lnT', 'top'],
  ['a:lnB', 'bottom'],
];

function cellOwnBorders(tcPr: PoNode, colors: ColorResolver): CellBorders | undefined {
  const out: { -readonly [K in keyof CellBorders]?: Border } = {};
  for (const [tag, side] of CELL_LINES) {
    const ln = poChildren(tcPr).find((c) => poIs(c, tag));
    if (ln) out[side] = lineBorder(ln, colors);
  }
  return Object.keys(out).length > 0 ? out : undefined;
}

// §20.1.8.44 `a:noFill` on the cell — the cell is transparent BY ITS OWN WORD,
// which is not the same as saying nothing: the table style's fill applies to
// the silent one and not to this one.
function cellSaysNoFill(tc: PoNode): boolean {
  const tcPr = poChildren(tc).find((c) => poIs(c, 'a:tcPr'));
  return tcPr !== undefined && poChildren(tcPr).some((c) => poIs(c, 'a:noFill'));
}

/**
 * `a:tblPr` — the table's own fill. A sweep of colours runs over the
 * whole table, as that of its style's `a:tblBg` does; LibreOffice does not draw it.
 */
function tableOwnFill(tblPr: PoNode | undefined, colors: ColorResolver): CellShading | undefined {
  const fill = cellFill(tblPr, colors);
  const shading = fill && cellShading(fill);
  return shading?.sweep
    ? { ...shading, sweep: { ...shading.sweep, overTable: true, libreOffice: 'none' } }
    : shading;
}
