// Office Drawing (Escher / MS-ODRAW) reader for `.xls` (XLS-5) — the binary
// predecessor of DrawingML that carries a workbook's pictures and shapes. The
// workbook globals hold one MSODrawingGroup record whose BLIP store is the image
// pool; each sheet holds an MSODrawing record whose shape containers reference a
// pool entry (the `pib` property) and carry a cell anchor, or a place in the
// group round them. This module walks the nested record tree and says what each
// shape is and where it stands; the BIFF reader maps them onto the pictures and
// the shapes the renderer already draws.
//
// Records are `[verInstance:u16][type:u16][len:u32]` then `len` bytes; a record
// is a container (children follow) when its version nibble is 0xF.

import type { ImageCrop, ShapeTransform } from '@/core/document-model';
import type { ArtGroup, ArtRect } from '@/core/ole/art-place';
import type { OfficeArtGeometry, OfficeArtPaint } from '@/core/ole/office-art';
import type { TextPath } from '@/word/word-art';
import { ART_GROUP_SHAPE_BOOLS, isHiddenArt } from '@/core/drawingml/hidden-object';
import { readEscherBlip } from '@/core/ole/escher-blip';
import {
  PROP_ADJUST_VALUE,
  directColor,
  optComplex,
  optProperty,
  pictureCrop,
  readFreeformGeometry,
  readOfficeArtPaint,
} from '@/core/ole/office-art';
import { artGroup, artTransform, childRect, inTurnedGroup, turnedBox } from '@/core/ole/art-place';
import { binaryArc, statedAdjust } from '@/core/ole/legacy-shapes';
import { readTextPath } from '@/word/word-art';

const FBT_BSTORE_CONTAINER = 0xf001;
const FBT_BSE = 0xf007;
const FBT_SP_CONTAINER = 0xf004;
const FBT_OPT = 0xf00b;
const FBT_TERTIARY_OPT = 0xf122;
const FBT_CLIENT_ANCHOR = 0xf010;
const PROP_PIB = 0x0104; // OPT property: 1-based index into the BLIP store
const PROP_VERTICES = 0x0145; // §2.3.6.6 pVertices, the points of a freeform's path

const MAX_DEPTH = 24;
// §2.2.32 OfficeArtFBSE — the fixed fields before the BLIP record it holds.
const BSE_HEADER_BYTES = 36;

interface EscherRecord {
  readonly type: number;
  readonly instance: number;
  readonly isContainer: boolean;
  readonly data: Uint8Array;
}

/**
 * §2.5.193 OfficeArtClientAnchorSheet — the two cells a shape reaches from and
 * to: an offset across is in 1024ths of its column's width, one down in 256ths
 * of its row's height.
 */
export interface EscherAnchor {
  readonly col1: number;
  readonly row1: number;
  readonly col2: number;
  readonly row2: number;
  readonly dx1: number;
  readonly dy1: number;
  readonly dx2: number;
  readonly dy2: number;
  /** Whether the shape keeps its place and its size, or its size alone, when the cells change. */
  readonly editAs?: 'absolute' | 'oneCell';
}

// Iterate the Escher records at one nesting level.
function* records(d: Uint8Array): Generator<EscherRecord> {
  let off = 0;
  while (off + 8 <= d.length) {
    const verInstance = u16(d, off);
    const type = u16(d, off + 2);
    const len = u32(d, off + 4);
    const start = off + 8;
    const end = Math.min(d.length, start + len);
    yield {
      type,
      instance: verInstance >> 4,
      isContainer: (verInstance & 0x0f) === 0x0f,
      data: d.subarray(start, end),
    };
    if (end <= off) break; // zero-length guard
    off = end;
  }
}

/**
 * Read the workbook-globals MSODrawingGroup's BLIP store: one entry per BSE (so a
 * `pib` index lines up), holding the extracted image bytes — or `undefined` for
 * an entry we cannot read (a metafile blip, an empty slot), which keeps the
 * indices aligned.
 *
 * @param msoDrawingGroup The concatenated MSODrawingGroup record bytes.
 * @returns The image pool, indexed so `pib − 1` selects an entry.
 */
export function parseBlipStore(msoDrawingGroup: Uint8Array): Array<Uint8Array | undefined> {
  const store = findContainer(msoDrawingGroup, FBT_BSTORE_CONTAINER, 0);
  if (!store) return [];
  const out: Array<Uint8Array | undefined> = [];
  for (const r of records(store)) {
    if (r.type !== FBT_BSE) continue;
    // §2.2.32 — the BSE's own fields come first and the BLIP record follows;
    // the nested record header says which kind it is, which is what a metafile
    // needs to be unpacked rather than scanned past.
    const nested = [...records(r.data.subarray(BSE_HEADER_BYTES))][0];
    out.push(
      nested
        ? (readEscherBlip(nested.type, nested.instance, nested.data) ?? findImageBytes(r.data))
        : findImageBytes(r.data),
    );
  }
  return out;
}

// Depth-first search for the first container of `type`.
function findContainer(d: Uint8Array, type: number, depth: number): Uint8Array | undefined {
  if (depth > MAX_DEPTH) return undefined;
  for (const r of records(d)) {
    if (r.type === type) return r.data;
    if (r.isContainer) {
      const found = findContainer(r.data, type, depth + 1);
      if (found) return found;
    }
  }
  return undefined;
}

/** A shape of a sheet's drawing, a picture and a chart's host among them. */
export interface EscherShape {
  /** The MSOSPT preset shape type (the Sp record's instance). */
  readonly shapeType: number;
  /** The path a freeform or an arc draws. */
  readonly path?: OfficeArtGeometry;
  /** Set for a freeform whose path has a piece {@link readFreeformGeometry} does not know. */
  readonly unreadPath?: true;
  /** The part of its picture its author shows (see {@link pictureCrop}). */
  readonly crop?: ImageCrop;
  /** The words of a shape that is a text path: WordArt. */
  readonly textPath?: TextPath;
  /** The adjust values it states, in its type's own order (see {@link statedAdjust}). */
  readonly adjust?: ReadonlyArray<number | undefined>;
  /** Set for a group's own shape, which draws nothing. */
  readonly isGroup?: true;
  /** Whether the shape carries a client text box. */
  readonly hasText: boolean;
  /** How the words of that text box stand in the shape. */
  readonly textBox: EscherTextBox;
  /** Whether an Obj record of the sheet says what the shape is (its client data). */
  readonly hasObject: boolean;
  /** A picture's 1-based index into the BLIP store (the OPT `pib` property). */
  readonly blipIndex?: number;
  /** Its box on the sheet as it lies unturned about its centre, in points. */
  readonly rect?: ArtRect;
  /** How it is mirrored and turned, by itself and with the groups it is in. */
  readonly transform: ShapeTransform;
  /** The cells it is anchored to, for one that is in no group. */
  readonly anchor?: EscherAnchor;
  /** What it is painted with. */
  readonly paint: OfficeArtPaint;
  /** Whether it casts a shadow. */
  readonly castsShadow?: boolean;
  /** §2.4.11 MSOFILLTYPE of a ground that is a pattern or a picture, and the picture's place in the BLIP store, from 1. */
  readonly fillPicture?: { readonly type: number; readonly blipIndex: number };
  /** Set where the shape, or a group it is in, says it is not to be shown. */
  readonly hidden?: boolean;
  /**
   * Its shape container's place among the drawing's, counted in the order the
   * drawing writes them: the order Excel paints a sheet's drawings in, whatever
   * their kind (Excel for Mac's PDF of the BIFF8 it saves from our probe x8f).
   * What a group holds has the group's own place and a part of one for its own.
   */
  readonly order: number;
  /** Where in the drawing's bytes its container begins. */
  readonly offset: number;
}

/** §2.3.21 — how a shape's words stand in it. */
export interface EscherTextBox {
  /**
   * How far they stand in from its sides, in points, where the file states it;
   * `'automatic'` where it leaves that to Excel (fAutoTextMargin).
   */
  readonly insets: 'automatic' | { readonly [S in 'left' | 'top' | 'right' | 'bottom']?: number };
  /** Whether a line runs on for as long as its words do. */
  readonly noWrap: boolean;
  /** Whether Excel has made the shape as large as its words (fFitShapeToText). */
  readonly isFitted: boolean;
  /** Whether an Excel that knows DrawingML left its own copy of the shape beside it. */
  readonly hasDrawingMLCopy: boolean;
  /** §2.4.7 MSOTXDIR — which way they read. */
  readonly direction: 'left to right' | 'right to left' | 'by its letters';
}

const FBT_SP = 0xf00a;
const FBT_CLIENT_TEXTBOX = 0xf00d;
const FBT_CLIENT_DATA = 0xf011;
const FBT_SPGR_CONTAINER = 0xf003; // a group: its own shape first, then its children
const FBT_SPGR = 0xf009; // the group's coordinate space, which its children live in
const FBT_CHILD_ANCHOR = 0xf00f; // a grouped shape's rectangle, in that space
// §2.2.40 OfficeArtFSP — the shape is a group, or the drawing's own outermost one.
const FSP_GROUP = 0x0001;
const FSP_PATRIARCH = 0x0004;
const PROP_ROTATION = 0x0004; // §2.3.18.5
const PROP_TEXT_LEFT = 0x0081; // §2.3.21.2, in EMU as the three after it
const PROP_TEXT_TOP = 0x0082;
const PROP_TEXT_RIGHT = 0x0083;
const PROP_TEXT_BOTTOM = 0x0084;
const PROP_WRAP_TEXT = 0x0085; // §2.3.21.6 MSOWRAPMODE
const WRAP_NONE = 2;
const PROP_TEXT_DIR = 0x008b; // §2.3.21.12
const TEXT_DIRS = ['left to right', 'right to left', 'by its letters'] as const;
const PROP_TEXT_BOOLS = 0x00bf; // §2.3.21.15
const AUTO_TEXT_MARGIN = 0x0008; // fAutoTextMargin; whether it is stated, 16 bits up
const FIT_SHAPE_TO_TEXT = 0x0002; // fFitShapeToText
const EMU_PER_POINT = 12700;
const PROP_DRAWINGML_COPY = 0x03a9; // §2.3.4.41 metroBlob
const PROP_FILL_TYPE = 0x0180; // §2.3.7.1
const PROP_SHADOW_BOOLS = 0x023f; // §2.3.13.23: fShadow, and whether it is stated
const SHADOW_STATED = 0x00020002;
const PROP_FILL_BLIP = 0x0186; // a pattern's or a picture's FBSE, counted from 1
const FILL_PATTERN = 1;
/** MSOFILLTYPE: a picture repeated at its own size. */
export const FILL_TEXTURE = 2;
/** MSOFILLTYPE: a picture stretched over the shape. */
export const FILL_PICTURE = 3;

/** What the workbook says of all its drawings. */
export interface DrawingDefaults {
  /** The value of a simple property that a shape does not state (§2.2.12 drawingPrimaryOptions). */
  readonly prop: (id: number) => number | undefined;
  /** The workbook's colour for an OfficeArtCOLORREF (§2.2.2). */
  readonly color: (colorRef: number) => string | undefined;
}

/**
 * The properties a workbook's drawings have where a shape states none.
 *
 * @param msoDrawingGroup The concatenated MSODrawingGroup record bytes.
 * @returns Reads one by its id.
 */
export function drawingDefaults(msoDrawingGroup: Uint8Array): DrawingDefaults['prop'] {
  const [group] = records(msoDrawingGroup);
  const opt = group?.isContainer
    ? [...records(group.data)].find((r) => r.type === FBT_OPT)
    : undefined;
  return (id) => (opt ? optProperty(opt.data, opt.instance, id) : undefined);
}

// A property the last of every 64 is a set of flags, the upper half of which says
// which of them are stated: a shape's own come before the drawing's.
const FLAGS = 0x3f;
function withDefault(
  id: number,
  own: number | undefined,
  byDrawing: number | undefined,
): number | undefined {
  if (own === undefined || byDrawing === undefined || (id & FLAGS) !== FLAGS)
    return own ?? byDrawing;
  const stated = own >>> 16;
  const left = (byDrawing >>> 16) & ~stated;
  return (((stated | left) << 16) | (own & stated) | (byDrawing & left)) >>> 0;
}

/**
 * The shapes of a sheet's drawing in the order it writes them: what each is, and
 * where it stands.
 *
 * @param msoDrawing The sheet's concatenated MSODrawing bytes.
 * @param rectOf     The rectangle a cell anchor names on the sheet, in points.
 * @param defaults   What the workbook says of all its drawings.
 * @returns The shapes, the hidden ones and the groups' own among them.
 */
export function parseSheetShapes(
  msoDrawing: Uint8Array,
  rectOf: (anchor: EscherAnchor) => ArtRect,
  defaults?: DrawingDefaults,
): Array<EscherShape> {
  const place = (data: Uint8Array): AnchorPlace | undefined => {
    const anchor = parseAnchor(data);
    return anchor && { anchor, rect: rectOf(anchor) };
  };
  return shapesOf(msoDrawing, place, defaults);
}

/**
 * The shapes of the drawing over a chart, as {@link parseSheetShapes} has a sheet's.
 *
 * @param msoDrawing The chart's concatenated MSODrawing bytes.
 * @param frame      The size of the chart, in points.
 * @param defaults   What the workbook says of all its drawings.
 * @returns The shapes, their places counted from the chart's top left.
 */
export function parseChartShapes(
  msoDrawing: Uint8Array,
  frame: { readonly widthPt: number; readonly heightPt: number },
  defaults?: DrawingDefaults,
): Array<EscherShape> {
  // [MS-XLS] OfficeArtClientAnchorChart: past its flags, the shape's left, top, right
  // and bottom, in 4000ths of the chart.
  const place = (data: Uint8Array): AnchorPlace | undefined => {
    if (data.length < 18) return undefined;
    const [left = 0, top = 0, right = 0, bottom = 0] = [2, 6, 10, 14].map(
      (at) => (u32(data, at) | 0) / PER_CHART,
    );
    const { widthPt, heightPt } = frame;
    return {
      rect: {
        x: left * widthPt,
        y: top * heightPt,
        w: Math.max(0, right - left) * widthPt,
        h: Math.max(0, bottom - top) * heightPt,
      },
    };
  };
  return shapesOf(msoDrawing, place, defaults);
}

const PER_CHART = 4000;

/** Where an anchor puts its shape, in points, and the cells it names if it is a sheet's. */
interface AnchorPlace {
  readonly rect: ArtRect;
  readonly anchor?: EscherAnchor;
}

type PlaceOf = (clientAnchor: Uint8Array) => AnchorPlace | undefined;

function shapesOf(
  msoDrawing: Uint8Array,
  placeOf: PlaceOf,
  defaults: DrawingDefaults = { prop: () => undefined, color: directColor },
): Array<EscherShape> {
  const out: Array<EscherShape> = [];
  let order = 0;
  const walk = (
    d: Uint8Array,
    depth: number,
    hidden: boolean,
    group?: ArtGroup,
    outermost?: number,
  ): void => {
    if (depth > MAX_DEPTH) return;
    for (const r of records(d)) {
      if (r.type === FBT_SP_CONTAINER) {
        const place = order++;
        const at = {
          order:
            outermost === undefined ? place : outermost + (place - outermost) * PART_OF_A_PLACE,
          offset: r.data.byteOffset - msoDrawing.byteOffset,
        };
        const shape = readShape(r.data, placeOf, defaults, group);
        out.push({ ...shape, ...at, ...(hidden || shape.hidden ? { hidden: true } : {}) });
      } else if (r.type === FBT_SPGR_CONTAINER) {
        // A grouped shape carries no cell anchor of its own — the GROUP does,
        // and the child's rectangle is in the group's coordinate space. Read
        // without the group, forty shapes of an engineering drawing had no
        // anchor at all and were laid out one after another down eleven blank
        // pages.
        const frame = groupFrame(r.data, placeOf, group);
        const first = outermost ?? (frame && order);
        walk(r.data, depth + 1, hidden || isHiddenGroup(r), frame, first);
      } else if (r.isContainer) {
        walk(r.data, depth + 1, hidden, group, outermost);
      }
    }
  };
  walk(msoDrawing, 0, false);
  return out;
}

/**
 * Whether a drawing ends where its first record says it does: one that goes on
 * past the bytes there are has lost the shapes that stood there.
 *
 * @param msoDrawing The sheet's concatenated MSODrawing bytes.
 * @returns Whether nothing of it is missing.
 */
export function isWholeDrawing(msoDrawing: Uint8Array): boolean {
  return msoDrawing.length < 8 || 8 + u32(msoDrawing, 4) <= msoDrawing.length;
}

// So small that the most a sheet can hold comes before the shape after the group.
const PART_OF_A_PLACE = 2 ** -20;

const TEXT_SIDES = [PROP_TEXT_LEFT, PROP_TEXT_TOP, PROP_TEXT_RIGHT, PROP_TEXT_BOTTOM];

// Whether a set of flags states this one, 16 bits up, and as true.
const says = (flags: number | undefined, flag: number): boolean =>
  (((flags ?? 0) >>> 16) & (flags ?? 0) & flag) !== 0;

// How a shape's words stand in it, by its own properties and, where it is silent,
// the drawing's. A shape that states a margin has it, though the drawing leaves
// margins to Excel, unless it does so itself: every book Excel for Mac saves says
// so of its drawing, and the boxes in it that state 0 are set at 0 (probe prs1).
// An Excel that knows DrawingML says it of a box with the usual margins, and has
// them (probe mar1): it is told by the copy of the shape it leaves beside this one.
function textBoxOf(
  own: (id: number) => number | undefined,
  prop: (id: number) => number | undefined,
  hasDrawingMLCopy: boolean,
): EscherTextBox {
  const statesOne = TEXT_SIDES.some((id) => own(id) !== undefined);
  const isAutomatic =
    !hasDrawingMLCopy && says((statesOne ? own : prop)(PROP_TEXT_BOOLS), AUTO_TEXT_MARGIN);
  const side = (name: string, id: number): Record<string, number> => {
    const emu = prop(id);
    return emu === undefined ? {} : { [name]: (emu | 0) / EMU_PER_POINT };
  };
  return {
    insets: isAutomatic
      ? 'automatic'
      : {
          ...side('left', PROP_TEXT_LEFT),
          ...side('top', PROP_TEXT_TOP),
          ...side('right', PROP_TEXT_RIGHT),
          ...side('bottom', PROP_TEXT_BOTTOM),
        },
    noWrap: prop(PROP_WRAP_TEXT) === WRAP_NONE,
    isFitted: says(prop(PROP_TEXT_BOOLS), FIT_SHAPE_TO_TEXT),
    hasDrawingMLCopy,
    direction: TEXT_DIRS[prop(PROP_TEXT_DIR) ?? 0] ?? TEXT_DIRS[0],
  };
}

// What one shape container says of its shape.
function readShape(
  sp: Uint8Array,
  placeOf: PlaceOf,
  defaults: DrawingDefaults,
  group: ArtGroup | undefined,
): Omit<EscherShape, 'order' | 'offset'> {
  let shapeType = 0;
  let flags = 0;
  let isGroup = false;
  let hasText = false;
  let hasObject = false;
  let blipIndex: number | undefined;
  let anchor: EscherAnchor | undefined;
  let box: ArtRect | undefined;
  let rotation: number | undefined;
  let stated = (_id: number): number | undefined => undefined;
  let path: OfficeArtGeometry | undefined;
  let adjust: EscherShape['adjust'];
  let textPath: TextPath | undefined;
  let unreadPath = false;
  let crop: ImageCrop | undefined;
  let hasDrawingMLCopy = false;
  for (const child of records(sp)) {
    if (child.type === FBT_SPGR) isGroup = true;
    else if (child.type === FBT_SP) {
      shapeType = child.instance;
      flags = child.data.length >= 8 ? u32(child.data, 4) : 0;
    } else if (child.type === FBT_OPT) {
      const own = (id: number): number | undefined => optProperty(child.data, child.instance, id);
      blipIndex = own(PROP_PIB);
      rotation = own(PROP_ROTATION);
      stated = own;
      textPath = readTextPath(shapeType, { data: child.data, count: child.instance });
      path =
        readFreeformGeometry(child.data, child.instance) ??
        binaryArc(shapeType, { data: child.data, count: child.instance });
      unreadPath =
        path === undefined && optComplex(child.data, child.instance, PROP_VERTICES) !== undefined;
      crop = pictureCrop(own);
      adjust = statedAdjust((i) => own(PROP_ADJUST_VALUE + i));
    } else if (child.type === FBT_TERTIARY_OPT) {
      hasDrawingMLCopy = optComplex(child.data, child.instance, PROP_DRAWINGML_COPY) !== undefined;
    } else if (child.type === FBT_CLIENT_ANCHOR) {
      ({ anchor, rect: box } = placeOf(child.data) ?? { anchor: undefined, rect: undefined });
    } else if (child.type === FBT_CHILD_ANCHOR && group) box = childRect(child.data, group);
    else if (child.type === FBT_CLIENT_DATA) hasObject = true;
    else if (child.type === FBT_CLIENT_TEXTBOX) hasText = true;
  }
  const own = artTransform(rotation, flags);
  const carried = box && group ? inTurnedGroup(box, own, group) : undefined;
  const transform = carried?.transform ?? own;
  const rect = box && turnedBox(carried?.rect ?? box, transform);
  const prop = (id: number): number | undefined => withDefault(id, stated(id), defaults.prop(id));
  const paint = readOfficeArtPaint(prop, shapeType, defaults.color);
  const fillType = prop(PROP_FILL_TYPE) ?? 0;
  return {
    shapeType,
    ...(path ? { path } : {}),
    ...(unreadPath ? { unreadPath } : {}),
    ...(crop ? { crop } : {}),
    ...(textPath ? { textPath } : {}),
    ...(adjust?.length ? { adjust } : {}),
    ...(isGroup || (flags & (FSP_GROUP | FSP_PATRIARCH)) !== 0 ? { isGroup: true } : {}),
    hasText,
    textBox: textBoxOf(stated, prop, hasDrawingMLCopy),
    hasObject,
    ...(blipIndex !== undefined && blipIndex > 0 ? { blipIndex } : {}),
    ...(rect ? { rect } : {}),
    transform,
    ...(anchor ? { anchor } : {}),
    paint,
    ...(((prop(PROP_SHADOW_BOOLS) ?? 0) & SHADOW_STATED) === SHADOW_STATED
      ? { castsShadow: true }
      : {}),
    ...(paint.fillHex !== undefined && fillType >= FILL_PATTERN && fillType <= FILL_PICTURE
      ? { fillPicture: { type: fillType, blipIndex: prop(PROP_FILL_BLIP) ?? 0 } }
      : {}),
    ...(isHiddenSp(sp) ? { hidden: true } : {}),
  };
}

// Whether a shape container's property tables hide its shape.
function isHiddenSp(sp: Uint8Array): boolean {
  return [...records(sp)].some(
    (r) =>
      (r.type === FBT_OPT || r.type === FBT_TERTIARY_OPT) &&
      isHiddenArt(optProperty(r.data, r.instance, ART_GROUP_SHAPE_BOOLS)),
  );
}

// …and whether a group container's do: its first shape is the group's own, the
// one that states the space the others are in (§2.2.38).
function isHiddenGroup(group: EscherRecord): boolean {
  if (group.type !== FBT_SPGR_CONTAINER) return false;
  const own = [...records(group.data)].find((r) => r.type === FBT_SP_CONTAINER);
  if (!own || ![...records(own.data)].some((r) => r.type === FBT_SPGR)) return false;
  return isHiddenSp(own.data);
}

// A group container's first SpContainer is the group shape itself: its FSPGR
// (§2.2.38) states the coordinate space its members' places count in, its own
// anchor where that space lands: on the sheet, or in the group round it.
function groupFrame(
  spgr: Uint8Array,
  placeOf: PlaceOf,
  parent: ArtGroup | undefined,
): ArtGroup | undefined {
  const sp = [...records(spgr)].find((r) => r.type === FBT_SP_CONTAINER);
  if (!sp) return undefined;
  let space: Uint8Array | undefined;
  let box: ArtRect | undefined;
  let rotation: number | undefined;
  let flags = 0;
  for (const child of records(sp.data)) {
    if (child.type === FBT_SPGR) space = child.data;
    else if (child.type === FBT_SP && child.data.length >= 8) flags = u32(child.data, 4);
    else if (child.type === FBT_OPT) {
      rotation = optProperty(child.data, child.instance, PROP_ROTATION);
    } else if (child.type === FBT_CLIENT_ANCHOR) {
      box = placeOf(child.data)?.rect;
    } else if (child.type === FBT_CHILD_ANCHOR && parent) box = childRect(child.data, parent);
  }
  return space && box ? artGroup(space, box, artTransform(rotation, flags), parent) : undefined;
}

// §2.5.193 OfficeArtClientAnchorSheet: nine u16s, the first of them its flags.
const ANCHOR_KEEPS_PLACE = 1; // fMove
const ANCHOR_KEEPS_SIZE = 2; // fSize
function parseAnchor(d: Uint8Array): EscherAnchor | undefined {
  if (d.length < 18) return undefined;
  const flags = u16(d, 0);
  return {
    ...(flags & ANCHOR_KEEPS_PLACE
      ? { editAs: 'absolute' as const }
      : flags & ANCHOR_KEEPS_SIZE
        ? { editAs: 'oneCell' as const }
        : {}),
    col1: u16(d, 2),
    dx1: u16(d, 4),
    row1: u16(d, 6),
    dy1: u16(d, 8),
    col2: u16(d, 10),
    dx2: u16(d, 12),
    row2: u16(d, 14),
    dy2: u16(d, 16),
  };
}

// A last-resort scan for a raster's signature, for a BSE whose nested record
// header does not read. Image magics, scanned for inside a BSE's bytes — robust against the variable
// BLIP header (1 vs 2 UIDs, metafile sub-headers). The renderer sniffs the
// format from these same bytes. Metafiles (EMF/WMF) carry a sub-header before
// their payload, so they are not extracted by a raw scan and are skipped.
const MAGICS: ReadonlyArray<ReadonlyArray<number>> = [
  [0x89, 0x50, 0x4e, 0x47], // PNG
  [0xff, 0xd8, 0xff], // JPEG
  [0x47, 0x49, 0x46, 0x38], // GIF
  [0x42, 0x4d], // BMP
  [0x49, 0x49, 0x2a, 0x00], // TIFF (LE)
  [0x4d, 0x4d, 0x00, 0x2a], // TIFF (BE)
];

function findImageBytes(bse: Uint8Array): Uint8Array | undefined {
  // The header (BSE prefix + BLIP UID) is short; scan a bounded window.
  const limit = Math.min(bse.length, 80);
  for (let off = 0; off < limit; off++) {
    for (const magic of MAGICS) {
      if (matches(bse, off, magic)) return bse.subarray(off);
    }
  }
  return undefined;
}

function matches(d: Uint8Array, off: number, magic: ReadonlyArray<number>): boolean {
  if (off + magic.length > d.length) return false;
  for (let i = 0; i < magic.length; i++) if (d[off + i] !== magic[i]) return false;
  return true;
}

function u16(d: Uint8Array, off: number): number {
  return (d[off] ?? 0) | ((d[off + 1] ?? 0) << 8);
}
function u32(d: Uint8Array, off: number): number {
  return (
    ((d[off] ?? 0) |
      ((d[off + 1] ?? 0) << 8) |
      ((d[off + 2] ?? 0) << 16) |
      ((d[off + 3] ?? 0) << 24)) >>>
    0
  );
}
