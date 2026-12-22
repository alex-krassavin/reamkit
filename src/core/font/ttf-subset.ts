// ISO/IEC 14496-22 — TrueType glyph subsetting.
//
// Strategy: keep the tables a PDF font program needs (cmap, hmtx,
// maxp.numGlyphs, etc.) so the CIDFontType2 /CIDToGIDMap /Identity contract
// holds. Only the glyf table is
// rebuilt with unused glyphs replaced by zero-length entries; loca is updated
// to match. The composite-glyph closure is taken (composites reference other
// glyphs by GID and those must be retained too).
//
// Tables a PDF font program has no use for (GPOS, GSUB, GDEF, name, post, …)
// are DROPPED — see EMBEDDABLE_TABLES. The /head table is updated in two places:
//   - indexToLocFormat is forced to "long" (1) so we don't need to detect
//     whether the new offsets fit in the short format
//   - checkSumAdjustment is recomputed after the file is fully assembled

import type { ParsedTtf, TtfTableInfo } from '@/core/font/ttf-parser';

const HEAD_CHECKSUM_ADJUSTMENT_OFFSET = 8;
const HEAD_INDEX_TO_LOC_FORMAT_OFFSET = 50;
const MAGIC_HEAD_CHECKSUM = 0xb1b0afba;

/**
 * The tables a `/FontFile2` may carry (ISO 32000-1 §9.9.2).
 *
 * The spec names `glyf`, `head`, `hhea`, `hmtx`, `loca` and `maxp` as required,
 * `cvt `/`fpgm`/`prep` when the glyphs are hinted, and `cmap` for a SYMBOLIC
 * font. A CIDFontType2 with `/CIDToGIDMap /Identity` is not symbolic in that
 * sense — §9.7.4.2 makes the CID the glyph index and never consults `cmap`, so
 * 9.3 KB of it rode along in every font we embedded. Everything else is dead
 * weight too, in a PDF that does its own positioning and text extraction: we copied `post`, `GPOS`, `GSUB`, `GDEF`, `name`,
 * `hdmx`, `LTSH` and the rest through untouched, and they were 120 KB of the
 * 136 KB font program in 55906-MultiSheetRefs.xlsx. `OS/2` is kept because
 * viewers read its metrics when a descriptor is incomplete.
 */
const EMBEDDABLE_TABLES = new Set([
  'glyf',
  'head',
  'hhea',
  'hmtx',
  'loca',
  'maxp',
  'cvt ',
  'fpgm',
  'prep',
  'OS/2',
]);

const COMPOSITE_ARG_1_AND_2_ARE_WORDS = 0x0001;
const COMPOSITE_ARGS_ARE_XY_VALUES = 0x0002;
const COMPOSITE_WE_HAVE_A_SCALE = 0x0008;
const COMPOSITE_MORE_COMPONENTS = 0x0020;
const COMPOSITE_WE_HAVE_AN_X_AND_Y_SCALE = 0x0040;
const COMPOSITE_WE_HAVE_A_TWO_BY_TWO = 0x0080;

const POINT_X_SHORT = 0x02;
const POINT_Y_SHORT = 0x04;
const POINT_REPEAT = 0x08;
const POINT_X_SAME_OR_POSITIVE = 0x10;
const POINT_Y_SAME_OR_POSITIVE = 0x20;

/**
 * Subset a TrueType font to the glyphs in `usedGids` (plus their composite
 * components and GID 0). All tables are kept intact so the CIDFontType2
 * `/CIDToGIDMap /Identity` contract holds; only `glyf`/`loca` are rebuilt, with
 * unused glyphs zero-length. A glyph only Unicode's format controls reach (the
 * zero-width non-joiner, the direction marks, the word joiner, …) is kept
 * without its outline: no reader draws those characters.
 *
 * @param parsed   The parsed source font (must have `glyf` + `loca`).
 * @param usedGids The glyph ids actually used.
 * @param options  `blankNotdef`: keep GID 0, the missing glyph, without its
 *                 outline, as Word's PDFs draw a missing glyph (a blank as wide
 *                 as the glyph, where the face draws a box). `missingAt`: draw
 *                 the missing glyph as this glyph too (see {@link spareGlyph}).
 * @returns The subset font bytes.
 * @throws Error when the font has no `glyf`/`loca` (e.g. a CFF/OTF font).
 */
export function subsetTtf(
  parsed: ParsedTtf,
  usedGids: Iterable<number>,
  options: { readonly blankNotdef?: boolean; readonly missingAt?: number } = {},
): Uint8Array {
  const glyf = parsed.tables.get('glyf');
  const loca = parsed.tables.get('loca');
  if (!glyf || !loca) {
    throw new Error('Subsetting requires a TrueType font with glyf+loca tables');
  }

  const closure = computeGlyphClosure(parsed, glyf, usedGids);
  for (const gid of formatControlGlyphs(parsed)) closure.delete(gid);
  if (options.missingAt !== undefined) closure.add(options.missingAt);
  if (options.blankNotdef === true) {
    closure.delete(0);
    if (options.missingAt !== undefined) closure.delete(options.missingAt);
  }
  const { newGlyf, newLoca } = rewriteGlyfLoca(parsed, glyf, closure, options.missingAt);
  return assembleSubsetTtf(parsed, newGlyf, newLoca, options.missingAt);
}

/**
 * A glyph of the face that a subset leaves out, so that its place is free: the
 * last one that is not among them and is no format control's.
 *
 * @param parsed   The parsed font.
 * @param usedGids The glyph ids the subset is made for.
 * @returns The glyph id, or undefined where the subset takes them all.
 */
export function spareGlyph(parsed: ParsedTtf, usedGids: Iterable<number>): number | undefined {
  const taken = glyphClosure(parsed, usedGids);
  const controls = formatControlGlyphs(parsed);
  for (let gid = parsed.numGlyphs - 1; gid > 0; gid--) {
    if (!taken.has(gid) && !controls.has(gid)) return gid;
  }
  return undefined;
}

// Unicode's format controls a text run may hold and no reader draws: the
// zero-width space, non-joiner and joiner, the direction marks and embeddings,
// the word joiner and the invisible operators, the isolates, the Arabic letter
// mark and the BOM (Default_Ignorable_Code_Point, the soft hyphen aside, which
// shows where a line breaks at it). Arimo and Noto Sans Arabic carry glyphs that
// SHOW them — a bar with a sign on top, there for editors that display
// controls — and drawn, every ZWNJ of a Persian word and every RLM Word puts
// before a Hebrew list number stood on the page as a stroke Word never draws.
const FORMAT_CONTROLS: ReadonlyArray<readonly [number, number]> = [
  [0x061c, 0x061c],
  [0x200b, 0x200f],
  [0x202a, 0x202e],
  [0x2060, 0x2064],
  [0x2066, 0x2069],
  [0xfeff, 0xfeff],
];

const formatControlCache = new WeakMap<ParsedTtf, ReadonlySet<number>>();

/**
 * The glyphs a face draws only format controls with — kept in the subset with
 * no outline, so the text keeps its character (the PDF's /ToUnicode still names
 * it) and its width (zero, as the face has it) and the page shows nothing.
 * A glyph some other character also reaches keeps its outline.
 */
export function formatControlGlyphs(parsed: ParsedTtf): ReadonlySet<number> {
  const cached = formatControlCache.get(parsed);
  if (cached) return cached;
  const isControl = (cp: number): boolean =>
    FORMAT_CONTROLS.some(([lo, hi]) => cp >= lo && cp <= hi);
  const hidden = new Set<number>();
  for (const [lo, hi] of FORMAT_CONTROLS) {
    for (let cp = lo; cp <= hi; cp++) {
      const gid = parsed.glyphForCodepoint(cp);
      if (gid !== 0) hidden.add(gid);
    }
  }
  if (hidden.size > 0) {
    for (let cp = 0x0020; cp <= 0xffff && hidden.size > 0; cp++) {
      if (cp >= 0xd800 && cp <= 0xdfff) continue;
      if (isControl(cp)) continue;
      hidden.delete(parsed.glyphForCodepoint(cp));
    }
  }
  formatControlCache.set(parsed, hidden);
  return hidden;
}

/**
 * The glyph ids actually present in a subset for `usedGids`: the seeds, their
 * composite components (transitively) and GID 0. With Identity CID↔GID this is
 * exactly the CID set of the embedded subset, used to build the PDF/A `/CIDSet`
 * (ISO 19005-1 §6.3.5). Mirrors {@link subsetTtf}'s own closure.
 *
 * @param parsed   The parsed font.
 * @param usedGids The seed glyph ids.
 * @returns The closed set of glyph ids.
 */
export function glyphClosure(parsed: ParsedTtf, usedGids: Iterable<number>): Set<number> {
  const glyf = parsed.tables.get('glyf');
  if (!glyf) return new Set<number>([0, ...usedGids]);
  return computeGlyphClosure(parsed, glyf, usedGids);
}

function computeGlyphClosure(
  parsed: ParsedTtf,
  glyf: TtfTableInfo,
  seed: Iterable<number>,
): Set<number> {
  const closure = new Set<number>([0]);
  for (const g of seed) closure.add(g);

  const stack: Array<number> = [...closure];
  while (stack.length > 0) {
    const gid = stack.pop()!;
    const data = readGlyphRaw(parsed, glyf, gid);
    if (!data || data.length < 10) continue;
    const numberOfContours = signedI16(data, 0);
    if (numberOfContours >= 0) continue;
    for (const ref of parseCompositeRefs(data)) {
      if (!closure.has(ref)) {
        closure.add(ref);
        stack.push(ref);
      }
    }
  }
  return closure;
}

function readGlyphRaw(parsed: ParsedTtf, glyf: TtfTableInfo, gid: number): Uint8Array | null {
  if (gid < 0 || gid >= parsed.numGlyphs) return null;
  const start = parsed.glyphOffsets[gid]!;
  const end = parsed.glyphOffsets[gid + 1]!;
  if (end <= start) return null;
  return parsed.raw.subarray(glyf.offset + start, glyf.offset + end);
}

function parseCompositeRefs(data: Uint8Array): Array<number> {
  const refs: Array<number> = [];
  let off = 10;
  let flags = 0;
  do {
    if (off + 4 > data.length) break;
    flags = (data[off]! << 8) | data[off + 1]!;
    off += 2;
    const glyphIndex = (data[off]! << 8) | data[off + 1]!;
    off += 2;
    refs.push(glyphIndex);
    off += flags & COMPOSITE_ARG_1_AND_2_ARE_WORDS ? 4 : 2;
    if (flags & COMPOSITE_WE_HAVE_A_SCALE) off += 2;
    else if (flags & COMPOSITE_WE_HAVE_AN_X_AND_Y_SCALE) off += 4;
    else if (flags & COMPOSITE_WE_HAVE_A_TWO_BY_TWO) off += 8;
  } while (flags & COMPOSITE_MORE_COMPONENTS);
  return refs;
}

/**
 * A glyph's data with its outline moved `dx` font units right (see
 * `ParsedTtf.glyphShifts`): a simple glyph's first point, from which the rest
 * are counted, and a composite's components, less what each component's own
 * outline is moved already, so that each glyph stands moved by its own shift
 * alone. A component placed by matching points follows its parent unmoved.
 *
 * @param data   The glyph's `glyf` data.
 * @param dx     How far its outline moves, in font units.
 * @param shifts Every glyph's shift, for a composite's components.
 * @returns The data, the same where nothing moves.
 */
function shiftedGlyph(
  data: Uint8Array,
  dx: number,
  shifts: ReadonlyMap<number, number>,
): Uint8Array {
  if (data.length < 10) return data;
  const contours = signedI16(data, 0);
  const move = Math.round(dx);
  if (contours >= 0) return move === 0 ? data : shiftedSimpleGlyph(data, contours, move);
  return shiftedCompositeGlyph(data, move, shifts);
}

/** A simple glyph moved `dx` units right: its bounding box and its first point. */
function shiftedSimpleGlyph(data: Uint8Array, contours: number, dx: number): Uint8Array {
  if (contours === 0) return withBox(data.slice(), dx);
  const u16 = (at: number): number => (data[at]! << 8) | data[at + 1]!;
  const points = u16(10 + (contours - 1) * 2) + 1;
  const instructionsAt = 10 + contours * 2;
  let at = instructionsAt + 2 + u16(instructionsAt);
  const flags: Array<number> = [];
  while (flags.length < points && at < data.length) {
    const flag = data[at++]!;
    flags.push(flag & ~POINT_REPEAT);
    if (flag & POINT_REPEAT) {
      const times = data[at++] ?? 0;
      for (let i = 0; i < times; i++) flags.push(flag & ~POINT_REPEAT);
    }
  }
  if (flags.length < points) return data;
  const xs: Array<number> = [];
  for (const flag of flags) {
    if (flag & POINT_X_SHORT) {
      const v = data[at++]!;
      xs.push(flag & POINT_X_SAME_OR_POSITIVE ? v : -v);
    } else if (flag & POINT_X_SAME_OR_POSITIVE) {
      xs.push(0);
    } else {
      xs.push(signedI16(data, at));
      at += 2;
    }
  }
  let yEnd = at;
  for (const flag of flags) {
    if (flag & POINT_Y_SHORT) yEnd += 1;
    else if (!(flag & POINT_Y_SAME_OR_POSITIVE)) yEnd += 2;
  }
  if (yEnd > data.length) return data;
  xs[0]! += dx;
  // The x of each point as its flag now says it: the same, one byte, or two.
  const outFlags: Array<number> = [];
  const xBytes: Array<number> = [];
  for (let i = 0; i < points; i++) {
    const x = xs[i]!;
    let flag = flags[i]! & ~(POINT_X_SHORT | POINT_X_SAME_OR_POSITIVE);
    if (x === 0) flag |= POINT_X_SAME_OR_POSITIVE;
    else if (Math.abs(x) <= 0xff) {
      flag |= POINT_X_SHORT | (x > 0 ? POINT_X_SAME_OR_POSITIVE : 0);
      xBytes.push(Math.abs(x));
    } else {
      xBytes.push((x >> 8) & 0xff, x & 0xff);
    }
    outFlags.push(flag);
  }
  const flagBytes: Array<number> = [];
  for (let i = 0; i < outFlags.length; ) {
    let run = 1;
    while (i + run < outFlags.length && outFlags[i + run] === outFlags[i] && run < 256) run++;
    if (run > 1) flagBytes.push(outFlags[i]! | POINT_REPEAT, run - 1);
    else flagBytes.push(outFlags[i]!);
    i += run;
  }
  const head = data.subarray(0, instructionsAt + 2 + u16(instructionsAt));
  const out = concatBytes([
    head,
    Uint8Array.from(flagBytes),
    Uint8Array.from(xBytes),
    data.subarray(at, yEnd),
  ]);
  return withBox(out, dx);
}

/**
 * A composite glyph moved `dx` units right: each component placed by an
 * offset moved by `dx` less the component's own shift (scaled as the
 * component is), in two bytes where one no longer holds it.
 */
function shiftedCompositeGlyph(
  data: Uint8Array,
  dx: number,
  shifts: ReadonlyMap<number, number>,
): Uint8Array {
  const parts: Array<Uint8Array> = [data.slice(0, 10)];
  let off = 10;
  let flags = 0;
  let moved = dx !== 0;
  do {
    if (off + 4 > data.length) return data;
    flags = (data[off]! << 8) | data[off + 1]!;
    const glyphIndex = (data[off + 2]! << 8) | data[off + 3]!;
    const words = (flags & COMPOSITE_ARG_1_AND_2_ARE_WORDS) !== 0;
    const argsAt = off + 4;
    const scaleAt = argsAt + (words ? 4 : 2);
    const scaleLength =
      flags & COMPOSITE_WE_HAVE_A_SCALE
        ? 2
        : flags & COMPOSITE_WE_HAVE_AN_X_AND_Y_SCALE
          ? 4
          : flags & COMPOSITE_WE_HAVE_A_TWO_BY_TWO
            ? 8
            : 0;
    if (scaleAt + scaleLength > data.length) return data;
    const scaleX = scaleLength > 0 ? signedI16(data, scaleAt) / 0x4000 : 1;
    const by = Math.round(dx - scaleX * (shifts.get(glyphIndex) ?? 0));
    if (by === 0 || !(flags & COMPOSITE_ARGS_ARE_XY_VALUES)) {
      parts.push(data.slice(off, scaleAt + scaleLength));
    } else {
      moved = true;
      const arg1 = words ? signedI16(data, argsAt) : (data[argsAt]! << 24) >> 24;
      const arg2 = words ? signedI16(data, argsAt + 2) : (data[argsAt + 1]! << 24) >> 24;
      const x = arg1 + by;
      const wide = words || x < -128 || x > 127;
      const head = new Uint8Array(4 + (wide ? 4 : 2));
      const view = new DataView(head.buffer);
      view.setUint16(0, wide ? flags | COMPOSITE_ARG_1_AND_2_ARE_WORDS : flags, false);
      view.setUint16(2, glyphIndex, false);
      if (wide) {
        view.setInt16(4, x, false);
        view.setInt16(6, arg2, false);
      } else {
        view.setInt8(4, x);
        view.setInt8(5, arg2);
      }
      parts.push(head, data.slice(scaleAt, scaleAt + scaleLength));
    }
    off = scaleAt + scaleLength;
  } while (flags & COMPOSITE_MORE_COMPONENTS);
  if (!moved) return data;
  parts.push(data.slice(off));
  return withBox(concatBytes(parts), dx);
}

/** The glyph data with its bounding box's xMin and xMax moved `dx`, in place. */
function withBox(data: Uint8Array, dx: number): Uint8Array {
  if (dx === 0) return data;
  const view = new DataView(data.buffer, data.byteOffset, data.byteLength);
  view.setInt16(2, view.getInt16(2, false) + dx, false);
  view.setInt16(6, view.getInt16(6, false) + dx, false);
  return data;
}

interface RewrittenGlyfLoca {
  readonly newGlyf: Uint8Array;
  readonly newLoca: ReadonlyArray<number>;
}

function rewriteGlyfLoca(
  parsed: ParsedTtf,
  glyf: TtfTableInfo,
  closure: ReadonlySet<number>,
  missingAt: number | undefined,
): RewrittenGlyfLoca {
  const parts: Array<Uint8Array> = [];
  const offsets: Array<number> = new Array(parsed.numGlyphs + 1);
  let cursor = 0;
  const shifts = parsed.glyphShifts;
  for (let gid = 0; gid < parsed.numGlyphs; gid++) {
    offsets[gid] = cursor;
    if (!closure.has(gid)) continue;
    const from = gid === missingAt ? 0 : gid;
    const raw = readGlyphRaw(parsed, glyf, from);
    if (!raw) continue;
    const data = shifts && shifts.size > 0 ? shiftedGlyph(raw, shifts.get(from) ?? 0, shifts) : raw;
    parts.push(data);
    cursor += data.length;
    if (cursor & 1) {
      parts.push(new Uint8Array(1));
      cursor++;
    }
  }
  offsets[parsed.numGlyphs] = cursor;
  return { newGlyf: concatBytes(parts), newLoca: offsets };
}

/**
 * §5.2 of the OpenType `hmtx` and `hhea` tables, rewritten for a face whose
 * advances are not its program's: one drawing the characters of a face of
 * cells a whole em wide (see `wordCellsOf` in the layout). The PDF's /W gives
 * the face's advances, and ISO 19005-2 §6.2.11.5 wants the program's to match.
 * Every glyph gets a long metric — its advance rounded to a unit, its left side
 * bearing kept, or moved with its outline (see `ParsedTtf.glyphShifts`).
 *
 * @param parsed    The face.
 * @param missingAt The glyph drawn as the missing one, which has its metrics.
 * @returns The two tables, or `undefined` where the advances and bearings are
 *          the program's.
 */
function ownMetrics(
  parsed: ParsedTtf,
  missingAt: number | undefined,
): { hhea: Uint8Array; hmtx: Uint8Array } | undefined {
  const hheaInfo = parsed.tables.get('hhea');
  const hmtxInfo = parsed.tables.get('hmtx');
  if (!hheaInfo || !hmtxInfo || hheaInfo.length < 36) return undefined;
  const raw = new DataView(parsed.raw.buffer, parsed.raw.byteOffset, parsed.raw.byteLength);
  const longs = raw.getUint16(hheaInfo.offset + 34, false);
  if (longs === 0 || hmtxInfo.length < longs * 4) return undefined;
  const count = parsed.numGlyphs;
  const advanceOf = (g: number): number =>
    raw.getUint16(hmtxInfo.offset + Math.min(g, longs - 1) * 4, false);
  const bearingOf = (g: number): number => {
    if (g < longs) return raw.getInt16(hmtxInfo.offset + g * 4 + 2, false);
    const at = hmtxInfo.offset + longs * 4 + (g - longs) * 2;
    return at + 2 <= hmtxInfo.offset + hmtxInfo.length ? raw.getInt16(at, false) : 0;
  };
  let differs = missingAt !== undefined || (parsed.glyphShifts?.size ?? 0) > 0;
  for (let g = 0; g < count && !differs; g++) {
    differs = Math.round(parsed.advanceWidths[g] ?? 0) !== advanceOf(g);
  }
  if (!differs) return undefined;
  const hmtx = new Uint8Array(count * 4);
  const out = new DataView(hmtx.buffer);
  let widest = 0;
  for (let at = 0; at < count; at++) {
    const g = at === missingAt ? 0 : at;
    const advance = Math.min(0xffff, Math.max(0, Math.round(parsed.advanceWidths[g] ?? 0)));
    widest = Math.max(widest, advance);
    out.setUint16(at * 4, advance, false);
    out.setInt16(at * 4 + 2, bearingOf(g) + Math.round(parsed.glyphShifts?.get(g) ?? 0), false);
  }
  const hhea = new Uint8Array(
    parsed.raw.subarray(hheaInfo.offset, hheaInfo.offset + hheaInfo.length),
  );
  const head = new DataView(hhea.buffer);
  head.setUint16(10, widest, false);
  head.setUint16(34, count, false);
  return { hhea, hmtx };
}

function assembleSubsetTtf(
  parsed: ParsedTtf,
  newGlyf: Uint8Array,
  newLoca: ReadonlyArray<number>,
  missingAt: number | undefined,
): Uint8Array {
  const newLocaBytes = new Uint8Array((parsed.numGlyphs + 1) * 4);
  const locaView = new DataView(newLocaBytes.buffer);
  for (let i = 0; i <= parsed.numGlyphs; i++) {
    locaView.setUint32(i * 4, newLoca[i]!, false);
  }

  const headInfo = parsed.tables.get('head')!;
  const oldHead = parsed.raw.subarray(headInfo.offset, headInfo.offset + headInfo.length);
  const newHead = new Uint8Array(oldHead);
  newHead[HEAD_CHECKSUM_ADJUSTMENT_OFFSET] = 0;
  newHead[HEAD_CHECKSUM_ADJUSTMENT_OFFSET + 1] = 0;
  newHead[HEAD_CHECKSUM_ADJUSTMENT_OFFSET + 2] = 0;
  newHead[HEAD_CHECKSUM_ADJUSTMENT_OFFSET + 3] = 0;
  newHead[HEAD_INDEX_TO_LOC_FORMAT_OFFSET] = 0;
  newHead[HEAD_INDEX_TO_LOC_FORMAT_OFFSET + 1] = 1;

  const orderedTags = [...parsed.tables.keys()].filter((t) => EMBEDDABLE_TABLES.has(t));
  const tableData = new Map<string, Uint8Array>();
  const metrics = ownMetrics(parsed, missingAt);
  for (const tag of orderedTags) {
    if (tag === 'glyf') tableData.set(tag, newGlyf);
    else if (tag === 'loca') tableData.set(tag, newLocaBytes);
    else if (tag === 'head') tableData.set(tag, newHead);
    else if (tag === 'hhea' && metrics) tableData.set(tag, metrics.hhea);
    else if (tag === 'hmtx' && metrics) tableData.set(tag, metrics.hmtx);
    else {
      const info = parsed.tables.get(tag)!;
      tableData.set(tag, parsed.raw.subarray(info.offset, info.offset + info.length));
    }
  }

  const numTables = orderedTags.length;
  const directoryBytes = 12 + 16 * numTables;

  interface PlacedTable {
    readonly tag: string;
    readonly offset: number;
    readonly length: number;
    readonly checksum: number;
    readonly data: Uint8Array;
  }
  const placed: Array<PlacedTable> = [];
  let cursor = directoryBytes;
  for (const tag of orderedTags) {
    const data = tableData.get(tag)!;
    const offset = cursor;
    const length = data.length;
    const checksum = paddedChecksum(data);
    placed.push({ tag, offset, length, checksum, data });
    cursor += length;
    while (cursor & 3) cursor++;
  }

  const totalSize = cursor;
  const out = new Uint8Array(totalSize);
  const outView = new DataView(out.buffer);

  outView.setUint32(0, parsed.sfntVersion, false);
  outView.setUint16(4, numTables, false);
  const { searchRange, entrySelector, rangeShift } = directoryGeometry(numTables);
  outView.setUint16(6, searchRange, false);
  outView.setUint16(8, entrySelector, false);
  outView.setUint16(10, rangeShift, false);

  for (let i = 0; i < placed.length; i++) {
    const entry = placed[i]!;
    const dirOff = 12 + i * 16;
    out[dirOff] = entry.tag.charCodeAt(0);
    out[dirOff + 1] = entry.tag.charCodeAt(1);
    out[dirOff + 2] = entry.tag.charCodeAt(2);
    out[dirOff + 3] = entry.tag.charCodeAt(3);
    outView.setUint32(dirOff + 4, entry.checksum, false);
    outView.setUint32(dirOff + 8, entry.offset, false);
    outView.setUint32(dirOff + 12, entry.length, false);
  }

  for (const entry of placed) {
    out.set(entry.data, entry.offset);
  }

  const fileChecksum = paddedChecksum(out);
  const adjustment = (MAGIC_HEAD_CHECKSUM - fileChecksum) >>> 0;
  const head = placed.find((p) => p.tag === 'head')!;
  outView.setUint32(head.offset + HEAD_CHECKSUM_ADJUSTMENT_OFFSET, adjustment, false);

  return out;
}

/**
 * The sfnt table directory's binary-search fields for `numTables` tables.
 *
 * @param numTables How many tables the font holds.
 * @returns `searchRange`, `entrySelector` and `rangeShift`, as the header states them.
 */
export function directoryGeometry(numTables: number): {
  searchRange: number;
  entrySelector: number;
  rangeShift: number;
} {
  let entrySelector = 0;
  let pow2 = 1;
  while (pow2 * 2 <= numTables) {
    pow2 *= 2;
    entrySelector++;
  }
  const searchRange = pow2 * 16;
  const rangeShift = numTables * 16 - searchRange;
  return { searchRange, entrySelector, rangeShift };
}

/**
 * An sfnt table checksum: the sum of its big-endian 32-bit words, the last one
 * padded with zeros.
 *
 * @param data The table's bytes (or the whole font's).
 * @returns The checksum, as an unsigned 32-bit value.
 */
export function paddedChecksum(data: Uint8Array): number {
  let sum = 0;
  const len = data.length;
  let i = 0;
  while (i + 4 <= len) {
    const b0 = data[i]!;
    const b1 = data[i + 1]!;
    const b2 = data[i + 2]!;
    const b3 = data[i + 3]!;
    const word = b0 * 0x1000000 + ((b1 << 16) | (b2 << 8) | b3);
    sum = (sum + word) >>> 0;
    i += 4;
  }
  if (i < len) {
    let tail = 0;
    for (let j = 0; j < 4; j++) {
      tail = tail * 0x100 + (i + j < len ? data[i + j]! : 0);
    }
    sum = (sum + tail) >>> 0;
  }
  return sum;
}

function signedI16(data: Uint8Array, offset: number): number {
  const v = (data[offset]! << 8) | data[offset + 1]!;
  return v >= 0x8000 ? v - 0x10000 : v;
}

function concatBytes(parts: ReadonlyArray<Uint8Array>): Uint8Array {
  let total = 0;
  for (const p of parts) total += p.length;
  const out = new Uint8Array(total);
  let off = 0;
  for (const p of parts) {
    out.set(p, off);
    off += p.length;
  }
  return out;
}
