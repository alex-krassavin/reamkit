// [MS-ODRAW] — what every binary Office format's drawing layer says alike: a
// shape's FOPT properties, simple and complex, and the freeform path its
// `pVertices` and `pSegmentInfo` arrays draw. The `.ppt` and `.doc` readers both
// reach shapes through these records, by routes of their own.

import type {
  CustomGeometry,
  CustomPathCmd,
  LineEnd,
  ShapeLine,
  ShapeTextBody,
} from '@/core/document-model';
import { pt } from '@/core/ir';

// Freeform geometry OPT properties (§2.3.6 / [MS-ODRAW]); the bounds are simple
// LONGs, the vertices / segment info complex array properties (PPT-7).
const PROP_GEO_LEFT = 0x0140;
const PROP_GEO_TOP = 0x0141;
const PROP_GEO_RIGHT = 0x0142;
const PROP_GEO_BOTTOM = 0x0143;
const PROP_VERTICES = 0x0145;
const PROP_SEGMENT_INFO = 0x0146;
/** §2.3.6.10 `adjustValue` — a shape type's first adjust handle; the next follow it. */
export const PROP_ADJUST_VALUE = 0x0147;
const PROP_FILL_OPACITY = 0x0182; // §2.3.7.3, 16.16 fixed
// The outline's properties (§2.3.8).
const PROP_LINE_WIDTH = 0x01cb; // EMUs
const PROP_LINE_DASHING = 0x01ce; // MSOLINEDASHING
const PROP_LINE_START_ARROW = 0x01d0; // MSOLINEEND at the line's first point …
const PROP_LINE_END_ARROW = 0x01d1; // … and at its last
const PROP_LINE_START_WIDTH = 0x01d2; // MSOLINEENDWIDTH / MSOLINEENDLENGTH: 0–2
const PROP_LINE_START_LENGTH = 0x01d3;
const PROP_LINE_END_WIDTH = 0x01d4;
const PROP_LINE_END_LENGTH = 0x01d5;
const PROP_LINE_CAP = 0x01d7; // MSOLINECAP
const DEFAULT_LINE_EMU = 9525; // three quarters of a point
const EMU_PER_PT = 12700;

/** A shape's outline: its colour, width, dashes and arrowheads. */
export interface OfficeArtLine {
  readonly colorHex: string;
  readonly widthEmu: number;
  /** MSOLINEDASHING — 0 solid. */
  readonly dashing: number;
  /** §2.4.20 MSOLINECAP — 0 round, 1 square, 2 flat, as a line that states none is. */
  readonly cap?: number;
  /** The arrowhead at the line's first point. */
  readonly startArrow?: OfficeArtArrow;
  /** The arrowhead at the line's last point. */
  readonly endArrow?: OfficeArtArrow;
}

/** An arrowhead: its MSOLINEEND (1 to 5) and its width and length, 0 to 2 (narrow to wide). */
export interface OfficeArtArrow {
  readonly type: number;
  readonly width: number;
  readonly length: number;
}

/**
 * One command of a freeform path, in geometry-bounds space
 * (`0..pathWidth`, `0..pathHeight`, y down) — the same path-space the DrawingML
 * custom geometry uses.
 */
export type OfficeArtPathCmd =
  | { readonly kind: 'move'; readonly x: number; readonly y: number }
  | { readonly kind: 'line'; readonly x: number; readonly y: number }
  | {
      readonly kind: 'cubic';
      readonly x1: number;
      readonly y1: number;
      readonly x2: number;
      readonly y2: number;
      readonly x: number;
      readonly y: number;
    }
  | { readonly kind: 'close' };
/**
 * A shape's exact custom geometry: the freeform path from the OPT's
 * `pVertices` + `pSegmentInfo` arrays, in its geometry-bounds coordinate space.
 */
export interface OfficeArtGeometry {
  readonly pathWidth: number;
  readonly pathHeight: number;
  readonly commands: ReadonlyArray<OfficeArtPathCmd>;
}

/**
 * §2.3.7.2 OfficeArtFOPT — `count` properties, each a 2-byte id (low 14 bits) and
 * a 4-byte value.
 *
 * @param d      The FOPT record's body.
 * @param count  Its property count (the record's instance).
 * @param wantId The property id.
 * @returns The simple (non-complex) value of `wantId`, or `undefined`.
 */
export function optProperty(d: Uint8Array, count: number, wantId: number): number | undefined {
  for (let i = 0; i < count && i * 6 + 6 <= d.length; i++) {
    const id = u16(d, i * 6);
    if ((id & 0x3fff) === wantId && (id & 0x8000) === 0) return u32(d, i * 6 + 2);
  }
  return undefined;
}

/**
 * A complex FOPT property's blob: the `count` fixed 6-byte entries come first,
 * then each complex entry's data follows in entry order, its byte length given
 * by that entry's 4-byte value.
 *
 * @param d      The FOPT record's body.
 * @param count  Its property count.
 * @param wantId The property id.
 * @returns The bytes of `wantId`'s blob (bounds-checked), or `undefined`.
 */
export function optComplex(d: Uint8Array, count: number, wantId: number): Uint8Array | undefined {
  let offset = count * 6; // the complex region starts after the fixed entries
  for (let i = 0; i < count && i * 6 + 6 <= d.length; i++) {
    const id = u16(d, i * 6);
    if ((id & 0x8000) === 0) continue; // fComplex clear ⇒ no trailing data
    const len = arrayBlobLength(d, offset, id & 0x3fff, u32(d, i * 6 + 2));
    if ((id & 0x3fff) === wantId) {
      return offset + len <= d.length && len > 0 ? d.subarray(offset, offset + len) : undefined;
    }
    offset += len;
  }
  return undefined;
}

// The array properties whose blob is an IMsoArray, and whose stated length some
// producers write WITHOUT the 6-byte header.
const ARRAY_PROPS = new Set([0x0145, 0x0146, 0x0147, 0x0149, 0x014a, 0x0151, 0x0152, 0x0153]);

// How long an array property's blob really is. The length in the fixed entry is
// normally the whole blob, header and all — but when it is exactly `nElems ×
// cbElem` the header is extra, and every complex property AFTER it starts six
// bytes further on than the entry says (Apache POI EscherArrayProperty says the
// same, having met the same files). Read without this, 37625's chart curves were
// read as one lineTo apiece: the vertex array came up six bytes short and the
// segment array's header was six bytes of the previous blob.
function arrayBlobLength(d: Uint8Array, offset: number, id: number, len: number): number {
  if (!ARRAY_PROPS.has(id) || offset + 6 > d.length) return len;
  const nElems = u16(d, offset);
  const raw = u16(d, offset + 4);
  const signed = raw >= 0x8000 ? raw - 0x10000 : raw;
  const size = signed < 0 ? -signed >> 2 : signed;
  return size > 0 && nElems > 0 && nElems * size === len ? len + 6 : len;
}

// An IMsoArray complex property: a 6-byte header (nElems u16, nElemsAlloc u16,
// cbElem i16) then nElems × cbElem bytes. A negative cbElem (e.g. 0xFFF0 = −16)
// encodes the real element size as (−cbElem) >> 2 (Apache POI EscherArrayProperty).
function arrayHeader(blob: Uint8Array): { count: number; size: number; base: number } | undefined {
  if (blob.length < 6) return undefined;
  const raw = u16(blob, 4);
  const signed = raw >= 0x8000 ? raw - 0x10000 : raw;
  const size = signed < 0 ? -signed >> 2 : signed;
  if (size <= 0) return undefined;
  return { count: u16(blob, 0), size, base: 6 };
}

/**
 * A 4-byte FOPT value as a signed LONG (the geometry bounds may be negative).
 *
 * @param v The value as {@link optProperty} read it.
 * @returns The signed value, or `undefined` for none.
 */
export function signedLong(v: number | undefined): number | undefined {
  return v === undefined ? undefined : v >= 0x80000000 ? v - 0x100000000 : v;
}

const MAX_PATH_ELEMS = 20000; // a sane cap on a freeform's vertex / segment count

/**
 * A freeform shape's exact custom geometry: walk the pSegmentInfo opcodes,
 * pulling points from pVertices, into path commands in the geometry-bounds space.
 * The opcode's top 3 bits are the MSOPATHTYPE (lineTo 0, curveTo 1, moveTo 2,
 * close 3, end 4, escape 5); a lineTo/moveTo consumes one point, a curveTo three
 * (a cubic bezier), close/end none. An arc / ellipse escape (which would consume
 * points for a curve we do not synthesize) makes the whole path bail to its preset
 * — a missing custom geometry, never a mis-aligned one. Mirrors POI HSLFAutoShape.
 *
 * @param d     The FOPT record's body.
 * @param count Its property count.
 * @returns The path in its geometry-bounds space, or `undefined`.
 */
export function readFreeformGeometry(d: Uint8Array, count: number): OfficeArtGeometry | undefined {
  const vBlob = optComplex(d, count, PROP_VERTICES);
  const sBlob = optComplex(d, count, PROP_SEGMENT_INFO);
  if (!vBlob || !sBlob) return undefined;

  // The vertices: each a POINT — an i16 pair (4-byte element) or i32 pair (8-byte).
  const vh = arrayHeader(vBlob);
  if (!vh || vh.count > MAX_PATH_ELEMS) return undefined;
  const verts: Array<{ x: number; y: number }> = [];
  for (let i = 0; i < vh.count; i++) {
    const off = vh.base + i * vh.size;
    if (off + vh.size > vBlob.length) break;
    if (vh.size >= 8) verts.push({ x: i32(vBlob, off), y: i32(vBlob, off + 4) });
    else if (vh.size >= 4) verts.push({ x: i16(vBlob, off), y: i16(vBlob, off + 2) });
    else return undefined;
  }
  if (verts.length === 0) return undefined;

  const sh = arrayHeader(sBlob);
  if (!sh || sh.size < 2 || sh.count > MAX_PATH_ELEMS) return undefined;

  // The geometry-bounds box; absent extents fall back to the vertices' own range.
  let minX = Infinity;
  let minY = Infinity;
  let maxX = -Infinity;
  let maxY = -Infinity;
  for (const v of verts) {
    if (v.x < minX) minX = v.x;
    if (v.x > maxX) maxX = v.x;
    if (v.y < minY) minY = v.y;
    if (v.y > maxY) maxY = v.y;
  }
  const left = signedLong(optProperty(d, count, PROP_GEO_LEFT)) ?? minX;
  const top = signedLong(optProperty(d, count, PROP_GEO_TOP)) ?? minY;
  const right = signedLong(optProperty(d, count, PROP_GEO_RIGHT)) ?? maxX;
  const bottom = signedLong(optProperty(d, count, PROP_GEO_BOTTOM)) ?? maxY;
  const pathWidth = right - left;
  const pathHeight = bottom - top;
  if (!(pathWidth > 0) || !(pathHeight > 0) || pathWidth > 1e7 || pathHeight > 1e7)
    return undefined;

  const commands: Array<OfficeArtPathCmd> = [];
  let vi = 0;
  let drew = false; // a path needs at least one drawing (line / curve) segment
  for (let i = 0; i < sh.count; i++) {
    const off = sh.base + i * sh.size;
    if (off + 2 > sBlob.length) break;
    const type = (u16(sBlob, off) >> 13) & 0x7;
    if (type === 2) {
      const v = verts[vi++];
      if (!v) break;
      commands.push({ kind: 'move', x: v.x - left, y: v.y - top });
    } else if (type === 0) {
      const v = verts[vi++];
      if (!v) break;
      commands.push({ kind: 'line', x: v.x - left, y: v.y - top });
      drew = true;
    } else if (type === 1) {
      const c1 = verts[vi++];
      const c2 = verts[vi++];
      const e = verts[vi++];
      if (!c1 || !c2 || !e) break;
      commands.push({
        kind: 'cubic',
        x1: c1.x - left,
        y1: c1.y - top,
        x2: c2.x - left,
        y2: c2.y - top,
        x: e.x - left,
        y: e.y - top,
      });
      drew = true;
    } else if (type === 3) {
      commands.push({ kind: 'close' });
    } else if (type === 4) {
      break; // msopathEnd
    } else if (type === 5) {
      // An escape: low-range codes (arc / ellipse / extension) consume points for
      // geometry we do not model — bail; high-range codes are render hints, skip.
      if (((u16(sBlob, off) >> 8) & 0x1f) < 0x0a) return undefined;
    }
  }
  return drew ? { pathWidth, pathHeight, commands } : undefined;
}

/**
 * A freeform path as the document model's custom geometry: the `kind` tag
 * becomes `cmd`; the coordinates are already in path-bounds space.
 *
 * @param g The path {@link readFreeformGeometry} read.
 * @returns The custom geometry a ShapeBlock draws.
 */
export function customGeometryOf(g: OfficeArtGeometry): CustomGeometry {
  const commands: Array<CustomPathCmd> = g.commands.map((c) =>
    c.kind === 'move'
      ? { cmd: 'move', x: c.x, y: c.y }
      : c.kind === 'line'
        ? { cmd: 'line', x: c.x, y: c.y }
        : c.kind === 'cubic'
          ? { cmd: 'cubic', x1: c.x1, y1: c.y1, x2: c.x2, y2: c.y2, x: c.x, y: c.y }
          : { cmd: 'close' },
  );
  return { pathWidth: g.pathWidth, pathHeight: g.pathHeight, commands };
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
function i32(d: Uint8Array, off: number): number {
  return u32(d, off) | 0;
}
function i16(d: Uint8Array, off: number): number {
  const v = u16(d, off);
  return v >= 0x8000 ? v - 0x10000 : v;
}

// [MS-ODRAW] §2.4.24 MSOSPT → the DrawingML preset (ST_ShapeType) that draws the
// same shape. A text box (202) and a picture frame (75) are rectangles; a type
// with no preset of its own (the WordArt text paths, the action buttons with
// icons, a shape left `msosptNotPrimitive`) is not listed.
const SHAPE_TYPE_PRESETS: ReadonlyMap<number, string> = new Map([
  [1, 'rect'],
  [2, 'roundRect'],
  [3, 'ellipse'],
  [4, 'diamond'],
  [5, 'triangle'],
  [6, 'rtTriangle'],
  [7, 'parallelogram'],
  [8, 'trapezoid'],
  [9, 'hexagon'],
  [10, 'octagon'],
  [11, 'plus'],
  [12, 'star5'],
  [13, 'rightArrow'],
  [14, 'rightArrow'],
  [15, 'homePlate'],
  [16, 'cube'],
  [17, 'wedgeRoundRectCallout'],
  [18, 'star16'],
  [19, 'arc'],
  [20, 'line'],
  [21, 'plaque'],
  [22, 'can'],
  [23, 'donut'],
  [32, 'straightConnector1'],
  [33, 'bentConnector2'],
  [34, 'bentConnector3'],
  [35, 'bentConnector4'],
  [36, 'bentConnector5'],
  [37, 'curvedConnector2'],
  [38, 'curvedConnector3'],
  [39, 'curvedConnector4'],
  [40, 'curvedConnector5'],
  [41, 'callout1'],
  [42, 'callout2'],
  [43, 'callout3'],
  [44, 'accentCallout1'],
  [45, 'accentCallout2'],
  [46, 'accentCallout3'],
  [47, 'borderCallout1'],
  [48, 'borderCallout2'],
  [49, 'borderCallout3'],
  [50, 'accentBorderCallout1'],
  [51, 'accentBorderCallout2'],
  [52, 'accentBorderCallout3'],
  [53, 'ribbon'],
  [54, 'ribbon2'],
  [55, 'chevron'],
  [56, 'pentagon'],
  [57, 'noSmoking'],
  [58, 'star8'],
  [59, 'star16'],
  [60, 'star32'],
  [61, 'wedgeRectCallout'],
  [62, 'wedgeRoundRectCallout'],
  [63, 'wedgeEllipseCallout'],
  [64, 'wave'],
  [65, 'foldedCorner'],
  [66, 'leftArrow'],
  [67, 'downArrow'],
  [68, 'upArrow'],
  [69, 'leftRightArrow'],
  [70, 'upDownArrow'],
  [71, 'irregularSeal1'],
  [72, 'irregularSeal2'],
  [73, 'lightningBolt'],
  [74, 'heart'],
  [75, 'rect'],
  [76, 'quadArrow'],
  [77, 'leftArrowCallout'],
  [78, 'rightArrowCallout'],
  [79, 'upArrowCallout'],
  [80, 'downArrowCallout'],
  [81, 'leftRightArrowCallout'],
  [82, 'upDownArrowCallout'],
  [83, 'quadArrowCallout'],
  [84, 'bevel'],
  [85, 'leftBracket'],
  [86, 'rightBracket'],
  [87, 'leftBrace'],
  [88, 'rightBrace'],
  [89, 'leftUpArrow'],
  [90, 'bentUpArrow'],
  [91, 'bentArrow'],
  [92, 'star24'],
  [93, 'stripedRightArrow'],
  [94, 'notchedRightArrow'],
  [95, 'blockArc'],
  [96, 'smileyFace'],
  [97, 'verticalScroll'],
  [98, 'horizontalScroll'],
  [99, 'circularArrow'],
  [101, 'uturnArrow'],
  [102, 'curvedRightArrow'],
  [103, 'curvedLeftArrow'],
  [104, 'curvedUpArrow'],
  [105, 'curvedDownArrow'],
  [106, 'cloudCallout'],
  [107, 'ellipseRibbon'],
  [108, 'ellipseRibbon2'],
  [109, 'flowChartProcess'],
  [110, 'flowChartDecision'],
  [111, 'flowChartInputOutput'],
  [112, 'flowChartPredefinedProcess'],
  [113, 'flowChartInternalStorage'],
  [114, 'flowChartDocument'],
  [115, 'flowChartMultidocument'],
  [116, 'flowChartTerminator'],
  [117, 'flowChartPreparation'],
  [118, 'flowChartManualInput'],
  [119, 'flowChartManualOperation'],
  [120, 'flowChartConnector'],
  [121, 'flowChartPunchedCard'],
  [122, 'flowChartPunchedTape'],
  [123, 'flowChartSummingJunction'],
  [124, 'flowChartOr'],
  [125, 'flowChartCollate'],
  [126, 'flowChartSort'],
  [127, 'flowChartExtract'],
  [128, 'flowChartMerge'],
  [129, 'flowChartOfflineStorage'],
  [130, 'flowChartOnlineStorage'],
  [131, 'flowChartMagneticTape'],
  [132, 'flowChartMagneticDisk'],
  [133, 'flowChartMagneticDrum'],
  [134, 'flowChartDisplay'],
  [135, 'flowChartDelay'],
  [176, 'flowChartAlternateProcess'],
  [177, 'flowChartOffpageConnector'],
  [178, 'callout1'],
  [179, 'accentCallout1'],
  [180, 'borderCallout1'],
  [181, 'accentBorderCallout1'],
  [182, 'leftRightUpArrow'],
  [183, 'sun'],
  [184, 'moon'],
  [185, 'bracketPair'],
  [186, 'bracePair'],
  [187, 'star4'],
  [188, 'doubleWave'],
  [189, 'actionButtonBlank'],
  [202, 'rect'],
]);

/**
 * The DrawingML preset that draws an OfficeArt shape type.
 *
 * @param shapeType The MSOSPT (an FSP's recInstance).
 * @returns The ST_ShapeType name, or `undefined` for a type with none.
 */
export function presetOfShapeType(shapeType: number): string | undefined {
  return SHAPE_TYPE_PRESETS.get(shapeType);
}

/**
 * Whether an OfficeArt shape type is one a preset draws.
 *
 * @param shapeType The MSOSPT.
 * @returns `true` when {@link presetOfShapeType} names a preset for it.
 */
export function isKnownShapeType(shapeType: number): boolean {
  return SHAPE_TYPE_PRESETS.has(shapeType);
}

/**
 * The path a shape type draws when it is not the DrawingML preset of the same
 * name. msosptTrapezoid stands on its SHORT side — its long side on top, the
 * first adjust handle (default 5400 of 21600) setting in each lower corner —
 * where the DrawingML `trapezoid` stands on its long one. Drawn as the preset,
 * 41246-2's pyramid stood upside down once its flips were read.
 *
 * @param shapeType The MSOSPT.
 * @param opt       The shape's FOPT body and property count, for its adjust
 *                  handle; absent, the type's default.
 * @returns The path, or `undefined` when the preset draws the type as it is.
 */
export function shapeTypeGeometry(
  shapeType: number,
  opt?: { readonly data: Uint8Array; readonly count: number },
): OfficeArtGeometry | undefined {
  if (shapeType !== 8) return undefined;
  const raw = opt ? optProperty(opt.data, opt.count, PROP_ADJUST_VALUE) : undefined;
  const inset = Math.min(10800, Math.max(0, raw === undefined ? 5400 : raw | 0));
  return {
    pathWidth: 21600,
    pathHeight: 21600,
    commands: [
      { kind: 'move', x: 0, y: 0 },
      { kind: 'line', x: 21600, y: 0 },
      { kind: 'line', x: 21600 - inset, y: 21600 },
      { kind: 'line', x: inset, y: 21600 },
      { kind: 'close' },
    ],
  };
}

// The elbow and curved connectors of three legs and more, by how many bends they state.
const CONNECTOR_BENDS: ReadonlyMap<number, number> = new Map([
  [34, 1],
  [35, 2],
  [36, 3],
  [38, 1],
  [39, 2],
  [40, 3],
]);

/**
 * Where a connector bends, as the guides of its DrawingML preset. A binary or
 * VML shape states it in 21600ths of its box, DrawingML in 100000ths, and both
 * go past the box's edges for a connector that runs round a shape.
 *
 * @param shapeType The MSOSPT.
 * @param adjust    Reads an adjust value by its place, from 0.
 * @returns `adj1` to `adj3`, those the shape states; none for any other type.
 */
export function connectorBends(
  shapeType: number,
  adjust: (index: number) => number | undefined,
): ReadonlyMap<string, number> {
  const bends = new Map<string, number>();
  for (let i = 0; i < (CONNECTOR_BENDS.get(shapeType) ?? 0); i++) {
    const value = adjust(i);
    if (value !== undefined) bends.set(`adj${i + 1}`, ((value | 0) / 21600) * 100000);
  }
  return bends;
}

/**
 * Whether an OfficeArt `rotation` turns a shape through a quarter: 45° up to
 * 135°, or 225° up to 315°. Such a shape is anchored by the box it fills once
 * turned, so its own box is the anchor's with width and height swapped, about
 * the same centre — as Word, PowerPoint and LibreOffice all read it.
 *
 * @param rotation The FOPT `rotation` (0x0004), 16.16 fixed-point degrees.
 * @returns `true` when the anchor holds the turned box.
 */
export function isQuarterTurned(rotation: number | undefined): boolean {
  if (rotation === undefined) return false;
  const deg = ((((rotation | 0) / 65536) % 360) + 360) % 360;
  return (deg >= 45 && deg < 135) || (deg >= 225 && deg < 315);
}

// anchorText → where a text box's lines stand: 0, 3, 6 and 8 at the top, 1
// and 4 in the middle, the rest at the bottom.
const TEXT_ANCHORS: ReadonlyArray<NonNullable<ShapeTextBody['anchor']>> = [
  't',
  'ctr',
  'b',
  't',
  'ctr',
  'b',
  't',
  'b',
  't',
  'b',
];

/**
 * Where an OfficeArt text box's lines stand, from its FOPT `anchorText`
 * (0x0087): 0, 3, 6 and 8 at the top, 1 and 4 in the middle, the rest at the
 * bottom, as Word, PowerPoint and LibreOffice place them. Kinds 3 to 5 and 8
 * and 9 also centre the block across the box, which is not kept.
 *
 * @param anchorText The MSOANCHOR value.
 * @returns The vertical anchor, top for a value out of range.
 */
export function textAnchorOf(anchorText: number): NonNullable<ShapeTextBody['anchor']> {
  return TEXT_ANCHORS[anchorText] ?? 't';
}

/**
 * Whether an OfficeArt text box's anchorText centres its text's bounds across
 * the box ([MS-ODRAW] MSOANCHOR: msoanchorTopCentered, MiddleCentered,
 * BottomCentered, TopCenteredBaseline, BottomCenteredBaseline), as DrawingML's
 * `anchorCtr` does.
 *
 * @param anchorText The FOPT `anchorText` (0x0087).
 * @returns `true` for the centred kinds 3, 4, 5, 8 and 9.
 */
export function textAnchorCentred(anchorText: number): boolean {
  return anchorText === 3 || anchorText === 4 || anchorText === 5 || anchorText >= 8;
}

// Brackets and braces: leftBracket … rightBrace, bracketPair and bracePair.
const BRACKET_SHAPES = new Set([85, 86, 87, 88, 185, 186]);

/**
 * Whether a shape of a type is filled where nothing it states says so: a line,
 * an arc, a connector, a bracket or a brace is not, whatever the drawing's own
 * defaults are. Word writes the first three so (`filled="f"` on their VML
 * shape types); the brackets are LibreOffice's reading.
 *
 * @param shapeType The MSOSPT.
 * @returns `false` for the types that are an outline alone.
 */
export function isFilledByDefault(shapeType: number): boolean {
  return !isLineShapeType(shapeType) && !BRACKET_SHAPES.has(shapeType);
}

/**
 * How opaque a shape's fill is (§2.3.7.3 `fillOpacity`).
 *
 * @param prop Reads a simple property by its id.
 * @returns `0..1` where something shows through the fill, else `undefined`.
 */
export function readFillAlpha(prop: (id: number) => number | undefined): number | undefined {
  const fixed = prop(PROP_FILL_OPACITY);
  return fixed !== undefined && fixed < 0x10000 ? fixed / 0x10000 : undefined;
}

/**
 * The outline a shape's properties state, but for its colour and whether it is
 * drawn at all: the formats read those by palettes and defaults of their own.
 *
 * @param prop     Reads a simple property by its id.
 * @param colorHex The outline's colour.
 * @returns The outline; a property the shape does not state has its default,
 *          a solid line three quarters of a point wide with no arrowheads.
 */
export function readOfficeArtLine(
  prop: (id: number) => number | undefined,
  colorHex: string,
): OfficeArtLine {
  const arrow = (type: number, width: number, length: number): OfficeArtArrow | undefined => {
    const t = prop(type);
    return t !== undefined && t > 0
      ? { type: t, width: prop(width) ?? 1, length: prop(length) ?? 1 }
      : undefined;
  };
  const startArrow = arrow(PROP_LINE_START_ARROW, PROP_LINE_START_WIDTH, PROP_LINE_START_LENGTH);
  const endArrow = arrow(PROP_LINE_END_ARROW, PROP_LINE_END_WIDTH, PROP_LINE_END_LENGTH);
  const cap = prop(PROP_LINE_CAP);
  return {
    colorHex,
    widthEmu: prop(PROP_LINE_WIDTH) ?? DEFAULT_LINE_EMU,
    dashing: prop(PROP_LINE_DASHING) ?? 0,
    ...(cap !== undefined ? { cap } : {}),
    ...(startArrow ? { startArrow } : {}),
    ...(endArrow ? { endArrow } : {}),
  };
}

// §2.4.15 MSOLINEDASHING → the dashes: the system dashes (1–4, sized to the line) and
// the GEL ones (5–10). The system dash-dot and the two dash-dot-dots are
// drawn as their pattern in line widths, the same as DrawingML's
// `sysDashDot`, `sysDashDotDot` and `lgDashDotDot`.
const DASHES: ReadonlyArray<Pick<ShapeLine, 'dash' | 'customDash'>> = [
  {},
  { dash: 'sysDash' },
  { dash: 'sysDot' },
  { customDash: [3, 1, 1, 1] },
  { customDash: [3, 1, 1, 1, 1, 1] },
  { dash: 'dot' },
  { dash: 'dash' },
  { dash: 'lgDash' },
  { dash: 'dashDot' },
  { dash: 'lgDashDot' },
  { customDash: [8, 3, 1, 3, 1, 3] },
];
// §2.4.16 MSOLINEEND 1–5 → the arrowhead; MSOLINEENDWIDTH / MSOLINEENDLENGTH 0–2.
const ARROWHEADS: ReadonlyArray<LineEnd['type'] | undefined> = [
  undefined,
  'triangle',
  'stealth',
  'diamond',
  'oval',
  'arrow',
];
const ARROW_SIZES = ['sm', 'med', 'lg'] as const;

/**
 * An outline as the document model has it.
 *
 * @param line The outline a shape's properties state.
 * @returns The line to draw.
 */
export function shapeLineOf(line: OfficeArtLine): ShapeLine {
  const end = (a: OfficeArtArrow | undefined): LineEnd | undefined => {
    const type = a ? ARROWHEADS[a.type] : undefined;
    return type && a
      ? {
          type,
          width: ARROW_SIZES[a.width] ?? 'med',
          length: ARROW_SIZES[a.length] ?? 'med',
        }
      : undefined;
  };
  const headEnd = end(line.startArrow);
  const tailEnd = end(line.endArrow);
  return {
    width: pt(line.widthEmu / EMU_PER_PT),
    colorHex: line.colorHex,
    fill: 'solid',
    ...(DASHES[line.dashing] ?? {}),
    ...(line.cap === 0 || line.cap === 1 ? { cap: line.cap === 0 ? 'round' : 'square' } : {}),
    ...(headEnd ? { headEnd } : {}),
    ...(tailEnd ? { tailEnd } : {}),
  };
}

/**
 * Whether an OfficeArt shape type is a line rather than an area: a line, an
 * arc or a connector.
 *
 * @param shapeType The MSOSPT.
 * @returns `true` for msosptLine (20), msosptArc (19) and the connectors (32–40).
 */
export function isLineShapeType(shapeType: number): boolean {
  return shapeType === 19 || shapeType === 20 || (shapeType >= 32 && shapeType <= 40);
}

/**
 * A binary or VML shape's turn as DrawingML counts it. The two agree but for a
 * shape mirrored on ONE axis: its angle is counted the other way there, as if
 * the shape were turned first and its mirror image taken after. Word writes one
 * shape both ways into a file: `rot="5400000" flipH="1"` beside
 * `rotation:-90;flip:x`, and 90 degrees in both where both flips are set.
 *
 * @param deg   The angle the shape states, in degrees.
 * @param flipH The shape is mirrored left to right.
 * @param flipV The shape is mirrored top to bottom.
 * @returns The clockwise degrees to turn the mirrored shape by.
 */
export function turnAfterFlips(deg: number, flipH: boolean, flipV: boolean): number {
  return flipH !== flipV && deg !== 0 ? -deg : deg;
}

/**
 * The angle to draw a shaded fill at in a shape's own box, so that on the page
 * it runs the way the file says.
 *
 * `fillAngle` is held against the page: a shape turned or mirrored keeps its
 * shade running the same way across the slide. 41246-2's frame is four bars
 * stood on end and turned a quarter, each fading along its length, and with
 * the shade turned with them every bar faded across its width instead. A
 * renderer that turns and mirrors the whole shape, fill and all, needs the
 * angle turned back: by the rotation, then through the flips.
 *
 * @param pageDeg     The shade's direction on the page, clockwise from
 *                    left-to-right.
 * @param rotationDeg The shape's clockwise rotation.
 * @param flipH       The shape is mirrored left to right.
 * @param flipV       The shape is mirrored top to bottom.
 * @returns The direction in the shape's own box, clockwise from left-to-right,
 *          in [0, 360).
 */
export function shadeAngleInShape(
  pageDeg: number,
  rotationDeg: number | undefined,
  flipH: boolean | undefined,
  flipV: boolean | undefined,
): number {
  let a = pageDeg - (rotationDeg ?? 0);
  if (flipH) a = 180 - a;
  if (flipV) a = -a;
  return ((a % 360) + 360) % 360;
}

/**
 * §2.3.7.6 `fillFocus` — the stops a shaded fill's two colours make.
 *
 * A focus of zero is the plain ramp everyone expects: the first colour at one
 * end, the second at the other. Any other value means the sweep runs OUT from
 * one of them — a focus of 50 puts the first colour halfway along with the
 * second at BOTH ends, which is what 23884's every slide asks for and why its
 * background read as a flat wash into violet where the reference is blue
 * across the middle and dark only at the corners.
 *
 * @param g The gradient as the file states it: its two colours and its focus.
 * @returns The stops, in order.
 */
export function shadeStops(g: {
  readonly fromHex: string;
  readonly toHex: string;
  readonly focusPct?: number;
}): Array<{ offset: number; colorHex: string }> {
  const focus = g.focusPct ?? 0;
  if (focus === 0) {
    return [
      { offset: 0, colorHex: g.fromHex },
      { offset: 1, colorHex: g.toHex },
    ];
  }
  // ±100 turns the ramp around rather than folding it.
  if (Math.abs(focus) >= 100) {
    return [
      { offset: 0, colorHex: g.toHex },
      { offset: 1, colorHex: g.fromHex },
    ];
  }
  // The peak is the FIRST colour for a positive focus and the second for a
  // negative one; the other colour stands at both ends.
  const peak = focus > 0 ? g.fromHex : g.toHex;
  const ends = focus > 0 ? g.toHex : g.fromHex;
  const at = focus > 0 ? focus / 100 : 1 + focus / 100;
  return [
    { offset: 0, colorHex: ends },
    { offset: at, colorHex: peak },
    { offset: 1, colorHex: ends },
  ];
}
