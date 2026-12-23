// [MS-ODRAW] — what every binary Office format's drawing layer says alike: a
// shape's FOPT properties, simple and complex, and the freeform path its
// `pVertices` and `pSegmentInfo` arrays draw. The `.ppt` and `.doc` readers both
// reach shapes through these records, by routes of their own.

import type {
  CustomPathCmd,
  FormulaPath,
  FormulaPathCmd,
  LineEnd,
  ShapeGeometry,
  ShapeLine,
  ShapeTextBody,
} from '@/core/document-model';
import type { ColorChange, OfficeShade } from '@/core/drawingml/office-shade';
import { changedColor } from '@/core/drawingml/office-shade';
import { pt } from '@/core/ir';

// Freeform geometry OPT properties (§2.3.6 / [MS-ODRAW]); the bounds are simple
// LONGs, the vertices / segment info complex array properties (PPT-7).
export const PROP_GEO_LEFT = 0x0140;
export const PROP_GEO_TOP = 0x0141;
export const PROP_GEO_RIGHT = 0x0142;
export const PROP_GEO_BOTTOM = 0x0143;
const PROP_VERTICES = 0x0145;
const PROP_SEGMENT_INFO = 0x0146;
/** §2.3.6.10 `adjustValue` — a shape type's first adjust handle; the next follow it. */
export const PROP_ADJUST_VALUE = 0x0147;
// The fill's (§2.3.7).
const PROP_FILL_TYPE = 0x0180; // MSOFILLTYPE
const PROP_FILL_COLOR = 0x0181;
const PROP_FILL_OPACITY = 0x0182; // §2.3.7.3, 16.16 fixed
const PROP_FILL_BACK_COLOR = 0x0183; // §2.3.7.4, a shade's last colour
const PROP_FILL_ANGLE = 0x018b; // §2.3.7.14, 16.16 degrees
const PROP_FILL_FOCUS = 0x018c; // §2.3.7.15, a signed percentage
const PROP_FILL_TO_LEFT = 0x018d; // §2.3.7.16, 16.16: the rectangle a shade runs out of …
const PROP_FILL_TO_TOP = 0x018e;
const PROP_FILL_TO_RIGHT = 0x018f;
const PROP_FILL_TO_BOTTOM = 0x0190;
const PROP_FILL_BOOLS = 0x01bf; // §2.3.7.43
const FILL_FILLED = 0x10; // fFilled
const FILL_USE_SHAPE_ANCHOR = 0x200020; // fUseShapeAnchor, said (fUsef…) and set
// §2.4.11 MSOFILLTYPE: the shades, from msofillShade on, the only one whose
// angle does not go by the proportions of its shape.
const FILL_SHADE = 4;
const FILL_SHADE_CENTER = 5;
const FILL_SHADE_SHAPE = 6;
const FILL_SHADE_TITLE = 8;
// The outline's properties (§2.3.8).
const PROP_LINE_COLOR = 0x01c0;
const PROP_LINE_BACK_COLOR = 0x01c2;
const PROP_LINE_BOOLS = 0x01ff;
const LINE_LINE = 0x08; // fLine
const PROP_SHADOW_COLOR = 0x0201; // §2.3.13.2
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
  /** What is filled, where it is not what `commands` go round: an arc's is its sector. */
  readonly face?: ReadonlyArray<OfficeArtPathCmd>;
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
 * A freeform path as the document model's geometry: the `kind` tag becomes
 * `cmd`; the coordinates are already in path-bounds space. It is filled by the
 * even-odd rule, as Word fills the same outline in VML (our probe cg2).
 *
 * @param g The path {@link readFreeformGeometry} or {@link shapeTypeGeometry} gave.
 * @returns The geometry a ShapeBlock draws.
 */
export function customGeometryOf(g: OfficeArtGeometry): ShapeGeometry {
  if (g.face) {
    const size = { width: g.pathWidth, height: g.pathHeight };
    const paths: ReadonlyArray<FormulaPath> = [
      { ...size, unstroked: true, commands: g.face.map(formulaCommand) },
      { ...size, fillMode: 'none', commands: g.commands.map(formulaCommand) },
    ];
    return { kind: 'custom', formulas: { adjust: [], guides: [], paths } };
  }
  const commands: Array<CustomPathCmd> = g.commands.map((c) =>
    c.kind === 'move'
      ? { cmd: 'move', x: c.x, y: c.y }
      : c.kind === 'line'
        ? { cmd: 'line', x: c.x, y: c.y }
        : c.kind === 'cubic'
          ? { cmd: 'cubic', x1: c.x1, y1: c.y1, x2: c.x2, y2: c.y2, x: c.x, y: c.y }
          : { cmd: 'close' },
  );
  const { pathWidth, pathHeight } = g;
  return { kind: 'custom', custom: { pathWidth, pathHeight, commands, evenOdd: true } };
}

function formulaCommand(c: OfficeArtPathCmd): FormulaPathCmd {
  if (c.kind === 'close') return { cmd: 'close' };
  const place = (x: number, y: number): { x: string; y: string } => ({ x: `${x}`, y: `${y}` });
  const points =
    c.kind === 'cubic'
      ? [place(c.x1, c.y1), place(c.x2, c.y2), place(c.x, c.y)]
      : [place(c.x, c.y)];
  return { cmd: c.kind, points };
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

// MSOSPT of the shapes a sweep follows round: an ellipse, a donut, a no-smoking
// sign, a block arc, a smiley face, a flowchart connector, a sun and a moon.
const ROUND_SHAPES = new Set([3, 23, 57, 95, 96, 120, 183, 184]);

/**
 * Whether a shade that sweeps out of a point grows in a shape's own ellipses.
 *
 * @param type The shape's type, an MSOSPT.
 * @returns True for one that is round.
 */
export const isRoundShapeType = (type: number): boolean => ROUND_SHAPES.has(type);

/**
 * The shaded fill a shape's properties ask for (§2.3.7): its two colours, the
 * way it runs, where on it the last colour stands, and whether it turns with the
 * shape. `fillShadeType` is not read: the pictures PowerPoint and Word make of a
 * shade mix its colours one way, whatever is stated.
 *
 * @param prop      Reads a simple property by its id.
 * @param shapeType The MSOSPT, whose outline a shade from the edges in follows.
 * @param fromHex   The `fillColor`.
 * @param toHex     The `fillBackColor`.
 * @returns The shade, or `undefined` for a fill of one colour, a pattern or a picture.
 */
export function readShade(
  prop: (id: number) => number | undefined,
  shapeType: number,
  fromHex: string,
  toHex: string,
): OfficeShade | undefined {
  const type = prop(PROP_FILL_TYPE) ?? 0;
  if (type < FILL_SHADE || type > FILL_SHADE_TITLE) return undefined;
  const fixed = (id: number): number => ((prop(id) ?? 0) | 0) / 0x10000;
  const bools = prop(PROP_FILL_BOOLS) ?? 0;
  const middle = (near: number, far: number): number =>
    Math.max(0, Math.min(1, (fixed(near) + fixed(far)) / 2));
  return {
    fromHex,
    toHex,
    angleDeg: fixed(PROP_FILL_ANGLE),
    focusPct: ((prop(PROP_FILL_FOCUS) ?? 0) << 16) >> 16,
    turnsWithShape: (bools & FILL_USE_SHAPE_ANCHOR) === FILL_USE_SHAPE_ANCHOR,
    scaled: type !== FILL_SHADE,
    ...(type === FILL_SHADE_CENTER || type === FILL_SHADE_SHAPE
      ? {
          centre: {
            x: middle(PROP_FILL_TO_LEFT, PROP_FILL_TO_RIGHT),
            y: middle(PROP_FILL_TO_TOP, PROP_FILL_TO_BOTTOM),
          },
          contour: type === FILL_SHADE_SHAPE && isRoundShapeType(shapeType) ? 'oval' : 'rect',
        }
      : {}),
  };
}

const COLORREF_SYS_INDEX = 0x10; // fSysIndex, in the high byte
const CHANGES: ReadonlyArray<ColorChange | undefined> = [
  undefined,
  'darken',
  'lighten',
  'add',
  'subtract',
  'reversesubtract',
  'blackwhite',
];

/**
 * A colour property of a shape (§2.2.2 OfficeArtCOLORREF), one that names
 * another colour of the same shape and what is done to it among them:
 * 2cade576….ppt's rules fade to their own colour darkened by half
 * (0x107F01F0).
 *
 * @param prop    Reads a simple property by its id.
 * @param id      The colour property.
 * @param resolve Reads a colour of the other kinds: a literal one, a scheme's or
 *                the system's.
 * @returns The colour as 6-hex, or `undefined` where the shape states none or
 *          one that cannot be told.
 */
export function readShapeColor(
  prop: (id: number) => number | undefined,
  id: number,
  resolve: (colorRef: number) => string | undefined,
): string | undefined {
  const v = prop(id);
  if (v === undefined) return undefined;
  if (v >>> 24 !== COLORREF_SYS_INDEX) return resolve(v);
  const named = v & 0xff;
  const stated = (other: number, byFormat: string): string | undefined => {
    const w = prop(other);
    return w === undefined ? byFormat : resolve(w);
  };
  const base = ((): string | undefined => {
    const fill = (): string | undefined => stated(PROP_FILL_COLOR, 'FFFFFF');
    const line = (): string | undefined => stated(PROP_LINE_COLOR, '000000');
    const drawn = (bools: number, flag: number): boolean => {
      const flags = prop(bools) ?? 0;
      return (flags & (flag << 16)) === 0 || (flags & flag) !== 0;
    };
    switch (named) {
      case 0xf0:
      case 0xf4: // the last colour used, which before a back colour is the fill's
        return fill();
      case 0xf1:
        return drawn(PROP_LINE_BOOLS, LINE_LINE) ? line() : fill();
      case 0xf2:
        return line();
      case 0xf3:
        return stated(PROP_SHADOW_COLOR, '808080');
      case 0xf5:
        return stated(PROP_FILL_BACK_COLOR, 'FFFFFF');
      case 0xf6:
        return stated(PROP_LINE_BACK_COLOR, 'FFFFFF');
      case 0xf7:
        return drawn(PROP_FILL_BOOLS, FILL_FILLED) ? fill() : line();
      default:
        return resolve((COLORREF_SYS_INDEX << 24) | named);
    }
  })();
  if (base === undefined) return undefined;
  const kind = (v >>> 8) & 0x0f;
  const grey = ((v >>> 8) & 0x80) !== 0 ? greyOf(base) : base;
  const change = CHANGES[kind];
  const made = change ? changedColor(grey, change, (v >>> 16) & 0xff) : grey;
  if (((v >>> 8) & 0x20) !== 0) return changedColor(made, 'invert', 0);
  return ((v >>> 8) & 0x40) !== 0
    ? (Number.parseInt(made, 16) ^ 0x808080).toString(16).padStart(6, '0').toUpperCase()
    : made;
}

/** A colour as the grey of its brightness (ITU-R BT.601). */
function greyOf(hex: string): string {
  const [r, g, b] = [0, 2, 4].map((i) => Number.parseInt(hex.slice(i, i + 2), 16));
  const y = Math.round(0.299 * r! + 0.587 * g! + 0.114 * b!);
  return y.toString(16).padStart(2, '0').repeat(3).toUpperCase();
}
