// Minimal BIFF8 (.xls) builder for tests — assembles a Workbook record stream
// (globals substream + one substream per sheet, with the BoundSheet8 lbPlyPos
// offsets patched in) and wraps it in a CFB container. Plus low-level record
// builders so a test can hand-craft RK / MULRK / BOOLERR / FORMULA streams.

import { buildCfb } from './build-cfb';
import { buildSegmentsBlob, buildVerticesBlob } from './build-ppt';

const ascii = (s: string): Uint8Array => Uint8Array.from(s, (c) => c.charCodeAt(0) & 0xff);

// [type:u16][len:u16][data]
export function rec(type: number, data: Uint8Array): Uint8Array {
  const out = new Uint8Array(4 + data.length);
  const v = new DataView(out.buffer);
  v.setUint16(0, type, true);
  v.setUint16(2, data.length, true);
  out.set(data, 4);
  return out;
}

function cellHead(row: number, col: number, ixfe = 0): Uint8Array {
  const d = new Uint8Array(6);
  const v = new DataView(d.buffer);
  v.setUint16(0, row, true);
  v.setUint16(2, col, true);
  v.setUint16(4, ixfe, true); // ixfe (XF / style index)
  return d;
}

export function numberRec(row: number, col: number, value: number, ixfe = 0): Uint8Array {
  const d = new Uint8Array(14);
  d.set(cellHead(row, col, ixfe), 0);
  new DataView(d.buffer).setFloat64(6, value, true);
  return rec(0x0203, d);
}

export function rkRec(row: number, col: number, intValue: number): Uint8Array {
  const d = new Uint8Array(10);
  d.set(cellHead(row, col), 0);
  new DataView(d.buffer).setUint32(6, ((intValue << 2) | 0x02) >>> 0, true);
  return rec(0x027e, d);
}

export function mulRkRec(row: number, colFirst: number, ints: ReadonlyArray<number>): Uint8Array {
  const d = new Uint8Array(4 + ints.length * 6 + 2);
  const v = new DataView(d.buffer);
  v.setUint16(0, row, true);
  v.setUint16(2, colFirst, true);
  for (let k = 0; k < ints.length; k++) {
    v.setUint16(4 + k * 6, 0, true); // ixfe
    v.setUint32(4 + k * 6 + 2, ((ints[k]! << 2) | 0x02) >>> 0, true);
  }
  v.setUint16(4 + ints.length * 6, colFirst + ints.length - 1, true);
  return rec(0x00bd, d);
}

// BLANK record (0x0201): rw(2) col(2) ixfe(2) — a cell that has a format only.
export function blankRec(row: number, col: number, ixfe: number): Uint8Array {
  const d = new Uint8Array(6);
  const v = new DataView(d.buffer);
  v.setUint16(0, row, true);
  v.setUint16(2, col, true);
  v.setUint16(4, ixfe, true);
  return rec(0x0201, d);
}

// MULBLANK record (0x00BE): rw(2) colFirst(2) ixfe(2)… colLast(2).
export function mulBlankRec(
  row: number,
  colFirst: number,
  ixfes: ReadonlyArray<number>,
): Uint8Array {
  const d = new Uint8Array(6 + ixfes.length * 2);
  const v = new DataView(d.buffer);
  v.setUint16(0, row, true);
  v.setUint16(2, colFirst, true);
  ixfes.forEach((ixfe, k) => v.setUint16(4 + k * 2, ixfe, true));
  v.setUint16(4 + ixfes.length * 2, colFirst + ixfes.length - 1, true);
  return rec(0x00be, d);
}

export function labelSstRec(row: number, col: number, isst: number, ixfe = 0): Uint8Array {
  const d = new Uint8Array(10);
  d.set(cellHead(row, col, ixfe), 0);
  new DataView(d.buffer).setUint32(6, isst, true);
  return rec(0x00fd, d);
}

// FONT record (0x0031). bold via weight (700); italic/underline via flags.
export function fontRec(opts: {
  sizePt?: number;
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  strike?: boolean;
  colorIndex?: number;
  name?: string;
  charset?: number;
  /** 1 raised, 2 lowered. */
  sss?: number;
}): Uint8Array {
  const nm = ascii(opts.name ?? 'Arial');
  const d = new Uint8Array(14 + 2 + nm.length);
  const v = new DataView(d.buffer);
  v.setUint16(0, Math.round((opts.sizePt ?? 10) * 20), true); // height in twips
  v.setUint16(2, (opts.italic ? 0x0002 : 0) | (opts.strike ? 0x0008 : 0), true); // grbit
  v.setUint16(4, opts.colorIndex ?? 0x7fff, true); // icv (0x7FFF = auto)
  v.setUint16(6, opts.bold ? 700 : 400, true); // bls
  v.setUint16(8, opts.sss ?? 0, true); // sss
  d[10] = opts.underline ? 1 : 0; // uls
  d[12] = opts.charset ?? 0; // bCharSet
  d[14] = opts.name ? opts.name.length : 4; // cch
  d[15] = 0; // compressed
  d.set(nm, 16);
  return rec(0x0031, d);
}

// FORMAT record (0x041E) — a custom number-format code at index `ifmt`.
export function formatRec(ifmt: number, code: string): Uint8Array {
  const c = ascii(code);
  const d = new Uint8Array(2 + 3 + c.length);
  const v = new DataView(d.buffer);
  v.setUint16(0, ifmt, true);
  v.setUint16(2, code.length, true);
  d[4] = 0; // compressed
  d.set(c, 5);
  return rec(0x041e, d);
}

export interface XfBorder {
  readonly style: number; // dg line style 0..13
  readonly colorIndex?: number;
}

// XF record (0x00E0, 20-byte BIFF8 cell XF) — references a font + number format,
// with an inline fill (pattern fls + fg/bg palette indices) and per-edge borders.
export function xfRec(opts: {
  fontId?: number;
  numFmtId?: number;
  halign?: number;
  valign?: number;
  wrap?: boolean;
  rotation?: number;
  indent?: number;
  /** [MS-XLS] 2.4.353 iReadOrder: 0 context, 1 left to right, 2 right to left. */
  readOrder?: number;
  fill?: { pattern: number; fg?: number; bg?: number };
  left?: XfBorder;
  right?: XfBorder;
  top?: XfBorder;
  bottom?: XfBorder;
  /** grbitDiag: 1 from the top left down, 2 from the bottom left up, 3 both. */
  diagonal?: XfBorder & { readonly corners: number };
}): Uint8Array {
  const d = new Uint8Array(20);
  const v = new DataView(d.buffer);
  v.setUint16(0, opts.fontId ?? 0, true);
  v.setUint16(2, opts.numFmtId ?? 0, true);
  v.setUint16(4, 0, true); // attrs (cell XF)
  d[6] = (opts.halign ?? 0) | (opts.wrap ? 0x08 : 0) | ((opts.valign ?? 2) << 4);
  d[7] = opts.rotation ?? 0;
  d[8] = (opts.indent ?? 0) | ((opts.readOrder ?? 0) << 6);
  const brd1 =
    (opts.left?.style ?? 0) |
    ((opts.right?.style ?? 0) << 4) |
    ((opts.top?.style ?? 0) << 8) |
    ((opts.bottom?.style ?? 0) << 12);
  v.setUint16(10, brd1, true);
  const brd2 =
    ((opts.left?.colorIndex ?? 0) & 0x7f) |
    (((opts.right?.colorIndex ?? 0) & 0x7f) << 7) |
    (((opts.top?.colorIndex ?? 0) & 0x7f) << 16) |
    (((opts.bottom?.colorIndex ?? 0) & 0x7f) << 23);
  v.setUint32(12, brd2 >>> 0, true);
  // §2.4.353: the fill pattern is the top six bits of the four bytes at 14 —
  // bits 10–15 of the dword written here — and the colours are the word at 18.
  const f = opts.fill;
  const brd3 = f
    ? ((f.pattern & 0x3f) << 10) | (((f.fg ?? 0) & 0x7f) << 16) | (((f.bg ?? 0) & 0x7f) << 23)
    : 0;
  v.setUint32(16, brd3 >>> 0, true);
  if (opts.diagonal) {
    const { corners, style, colorIndex = 0 } = opts.diagonal;
    v.setUint32(12, (v.getUint32(12, true) | (corners << 14)) >>> 0, true);
    v.setUint32(14, (v.getUint32(14, true) | (colorIndex << 14) | (style << 21)) >>> 0, true);
  }
  return rec(0x00e0, d);
}

// PALETTE record (0x0092) — override colours from index 8; each is R,G,B,0.
export function paletteRec(colors: ReadonlyArray<[number, number, number]>): Uint8Array {
  const d = new Uint8Array(2 + colors.length * 4);
  const v = new DataView(d.buffer);
  v.setUint16(0, colors.length, true);
  colors.forEach(([r, g, b], i) => {
    const o = 2 + i * 4;
    d[o] = r;
    d[o + 1] = g;
    d[o + 2] = b;
  });
  return rec(0x0092, d);
}

export function boolRec(row: number, col: number, value: boolean): Uint8Array {
  const d = new Uint8Array(8);
  d.set(cellHead(row, col), 0);
  d[6] = value ? 1 : 0;
  d[7] = 0; // fError = 0
  return rec(0x0205, d);
}

export function errRec(row: number, col: number, code: number): Uint8Array {
  const d = new Uint8Array(8);
  d.set(cellHead(row, col), 0);
  d[6] = code;
  d[7] = 1; // fError = 1
  return rec(0x0205, d);
}

export function formulaNumberRec(row: number, col: number, value: number): Uint8Array {
  const d = new Uint8Array(22);
  d.set(cellHead(row, col), 0);
  new DataView(d.buffer).setFloat64(6, value, true); // cached double (bytes 12-13 ≠ 0xFFFF)
  return rec(0x0006, d);
}

export function formulaStringRecs(row: number, col: number, text: string): Array<Uint8Array> {
  const d = new Uint8Array(22);
  d.set(cellHead(row, col), 0);
  d[6] = 0; // result type: string
  d[12] = 0xff;
  d[13] = 0xff; // the 0xFFFF marker
  const s = ascii(text);
  const str = new Uint8Array(3 + s.length);
  const sv = new DataView(str.buffer);
  sv.setUint16(0, text.length, true);
  str[2] = 0; // flags: compressed
  str.set(s, 3);
  return [rec(0x0006, d), rec(0x0207, str)];
}

export function mergeCellsRec(
  ranges: ReadonlyArray<{ r0: number; r1: number; c0: number; c1: number }>,
): Uint8Array {
  const d = new Uint8Array(2 + ranges.length * 8);
  const v = new DataView(d.buffer);
  v.setUint16(0, ranges.length, true);
  ranges.forEach((r, k) => {
    const o = 2 + k * 8;
    v.setUint16(o, r.r0, true);
    v.setUint16(o + 2, r.r1, true);
    v.setUint16(o + 4, r.c0, true);
    v.setUint16(o + 6, r.c1, true);
  });
  return rec(0x00e5, d);
}

// The StdHlink and URLMoniker CLSIDs (on-disk LE bytes).
const STD_HLINK_CLSID = [
  0xd0, 0xc9, 0xea, 0x79, 0xf9, 0xba, 0xce, 0x11, 0x8c, 0x82, 0x00, 0xaa, 0x00, 0x4b, 0xa9, 0x0b,
];
const URL_MONIKER_CLSID = [
  0xe0, 0xc9, 0xea, 0x79, 0xf9, 0xba, 0xce, 0x11, 0x8c, 0x82, 0x00, 0xaa, 0x00, 0x4b, 0xa9, 0x0b,
];

// An HLink record (0x01B8): an external URL hyperlink over a cell range — a Ref8U
// range, the StdHlink CLSID, then a Hyperlink Object (streamVersion 2, flags
// HasMoniker|IsAbsolute) carrying a URLMoniker with a NUL-terminated UTF-16LE URL.
export function hlinkRec(opts: {
  readonly firstRow: number;
  readonly lastRow: number;
  readonly firstCol: number;
  readonly lastCol: number;
  readonly url: string;
}): Uint8Array {
  const ref8 = new Uint8Array(8);
  const rv = new DataView(ref8.buffer);
  rv.setUint16(0, opts.firstRow, true);
  rv.setUint16(2, opts.lastRow, true);
  rv.setUint16(4, opts.firstCol, true);
  rv.setUint16(6, opts.lastCol, true);

  const head = new Uint8Array(8);
  const hv = new DataView(head.buffer);
  hv.setUint32(0, 2, true); // streamVersion
  hv.setUint32(4, 0x03, true); // hlinkFlags: HasMoniker | IsAbsolute

  // URLMoniker data: a u32 byte length then a NUL-terminated UTF-16LE URL.
  const urlBytes = new Uint8Array((opts.url.length + 1) * 2); // + the NUL terminator
  for (let i = 0; i < opts.url.length; i++) {
    const c = opts.url.charCodeAt(i);
    urlBytes[i * 2] = c & 0xff;
    urlBytes[i * 2 + 1] = (c >> 8) & 0xff;
  }
  const urlLen = new Uint8Array(4);
  new DataView(urlLen.buffer).setUint32(0, urlBytes.length, true);

  return rec(
    0x01b8,
    concat([
      ref8,
      Uint8Array.from(STD_HLINK_CLSID),
      head,
      Uint8Array.from(URL_MONIKER_CLSID),
      urlLen,
      urlBytes,
    ]),
  );
}

// === Print model records (XLS-9) ============================================

// Setup (0x00A1): paper size, scale, fit-to-N, orientation (fPortrait 0x02 set
// unless landscape; fNoPls/fNoOrient clear so it is honoured) and header/footer
// margins (numHdr @16, numFtr @24 as doubles).
export function setupRec(opts: {
  readonly paperSize?: number;
  readonly scale?: number;
  readonly fitWidth?: number;
  readonly fitHeight?: number;
  readonly landscape?: boolean;
  readonly headerMarginInches?: number;
  readonly footerMarginInches?: number;
  /** Whether the sheet prints its notes, where it shows them or after itself. */
  readonly notes?: 'asDisplayed' | 'atEnd';
}): Uint8Array {
  const d = new Uint8Array(34);
  const v = new DataView(d.buffer);
  v.setUint16(0, opts.paperSize ?? 1, true);
  v.setUint16(2, opts.scale ?? 100, true);
  v.setUint16(6, opts.fitWidth ?? 1, true);
  v.setUint16(8, opts.fitHeight ?? 1, true);
  const notes = opts.notes === undefined ? 0 : opts.notes === 'atEnd' ? 0x0220 : 0x0020;
  v.setUint16(10, (opts.landscape ? 0x0000 : 0x0002) | notes, true); // grbit
  v.setFloat64(16, opts.headerMarginInches ?? 0.3, true);
  v.setFloat64(24, opts.footerMarginInches ?? 0.3, true);
  return rec(0x00a1, d);
}

// WsBool (0x0081): fFitToPage at 0x0100.
export function wsBoolRec(fitToPage: boolean): Uint8Array {
  const d = new Uint8Array(2);
  new DataView(d.buffer).setUint16(0, fitToPage ? 0x0100 : 0x0000, true);
  return rec(0x0081, d);
}

function boolU16Rec(type: number, on: boolean): Uint8Array {
  const d = new Uint8Array(2);
  new DataView(d.buffer).setUint16(0, on ? 1 : 0, true);
  return rec(type, d);
}
export const printGridlinesRec = (on: boolean): Uint8Array => boolU16Rec(0x002b, on);
export const hCenterRec = (on: boolean): Uint8Array => boolU16Rec(0x0083, on);
export const vCenterRec = (on: boolean): Uint8Array => boolU16Rec(0x0084, on);

function marginRec(type: number, inches: number): Uint8Array {
  const d = new Uint8Array(8);
  new DataView(d.buffer).setFloat64(0, inches, true);
  return rec(type, d);
}
export const leftMarginRec = (inches: number): Uint8Array => marginRec(0x0026, inches);
export const rightMarginRec = (inches: number): Uint8Array => marginRec(0x0027, inches);
export const topMarginRec = (inches: number): Uint8Array => marginRec(0x0028, inches);
export const bottomMarginRec = (inches: number): Uint8Array => marginRec(0x0029, inches);

// Header (0x0014) / Footer (0x0015): an XLUnicodeString (cch u16, flags u8, chars);
// an empty string emits a zero-length record (= no header/footer).
function hfRec(type: number, text: string): Uint8Array {
  if (text.length === 0) return rec(type, new Uint8Array(0));
  const d = new Uint8Array(3 + text.length);
  new DataView(d.buffer).setUint16(0, text.length, true);
  d[2] = 0; // flags: 8-bit chars
  for (let i = 0; i < text.length; i++) d[3 + i] = text.charCodeAt(i) & 0xff;
  return rec(type, d);
}
export const headerRec = (text: string): Uint8Array => hfRec(0x0014, text);
export const footerRec = (text: string): Uint8Array => hfRec(0x0015, text);

// HPageBreak (0x001B) / VPageBreak (0x001A): a u16 count then count×6-byte entries
// whose first u16 is the row/column that begins the next page.
function pageBreakRec(type: number, indices: ReadonlyArray<number>): Uint8Array {
  const d = new Uint8Array(2 + indices.length * 6);
  const v = new DataView(d.buffer);
  v.setUint16(0, indices.length, true);
  indices.forEach((idx, k) => v.setUint16(2 + k * 6, idx, true));
  return rec(type, d);
}
export const hPageBreakRec = (rows: ReadonlyArray<number>): Uint8Array =>
  pageBreakRec(0x001b, rows);
export const vPageBreakRec = (cols: ReadonlyArray<number>): Uint8Array =>
  pageBreakRec(0x001a, cols);

// NAME / Lbl (0x0018): a workbook defined name (XLS-10). A built-in (Print_Area
// 0x06 / Print_Titles 0x07) stores its id as the single name char; a regular name
// stores the ascii string. The rgce is one or more PtgArea3d (0x3B) tokens,
// optionally joined by tUnion (0x10) for a Print_Titles rows+cols pair.
export function nameRec(opts: {
  readonly builtinId?: number;
  readonly name?: string;
  readonly itab?: number; // 1-based sheet scope (0 = global)
  readonly areas: ReadonlyArray<{
    readonly r0: number;
    readonly r1: number;
    readonly c0: number;
    readonly c1: number;
    readonly ixti?: number;
  }>;
  readonly union?: boolean;
  readonly rgce?: Uint8Array; // the formula as its own tokens, in place of `areas`
}): Uint8Array {
  const ptgs: Array<Uint8Array> = [];
  opts.areas.forEach((a, i) => {
    const p = new Uint8Array(11);
    const v = new DataView(p.buffer);
    p[0] = 0x3b; // PtgArea3d (ref class)
    v.setUint16(1, a.ixti ?? 0, true); // ixti
    v.setUint16(3, a.r0, true);
    v.setUint16(5, a.r1, true);
    v.setUint16(7, a.c0, true);
    v.setUint16(9, a.c1, true);
    ptgs.push(p);
    if (opts.union && i > 0) ptgs.push(Uint8Array.of(0x10)); // tUnion
  });
  const rgce = opts.rgce ?? concat(ptgs);

  const nameChars =
    opts.builtinId !== undefined ? Uint8Array.of(opts.builtinId) : ascii(opts.name ?? 'Name');
  const cch = opts.builtinId !== undefined ? 1 : (opts.name ?? 'Name').length;

  const head = new Uint8Array(14);
  const hv = new DataView(head.buffer);
  hv.setUint16(0, opts.builtinId !== undefined ? 0x0020 : 0x0000, true); // grbit (fBuiltin)
  head[3] = cch;
  hv.setUint16(4, rgce.length, true); // cce
  hv.setUint16(8, opts.itab ?? 0, true); // itab (sheet scope)
  // Name = XLUnicodeStringNoCch: flags(1) = 0 (8-bit) then the chars.
  return rec(0x0018, concat([head, Uint8Array.of(0x00), nameChars, rgce]));
}

/** A shared string in more than one font: the character each begins at, and its index. */
export interface RichString {
  readonly text: string;
  readonly runs: ReadonlyArray<readonly [at: number, font: number]>;
}

function sstData(strings: ReadonlyArray<string | RichString>): Uint8Array {
  const parts: Array<Uint8Array> = [];
  const head = new Uint8Array(8);
  const hv = new DataView(head.buffer);
  hv.setUint32(0, strings.length, true); // cstTotal
  hv.setUint32(4, strings.length, true); // cstUnique
  parts.push(head);
  for (const given of strings) {
    const { text: s, runs } = typeof given === 'string' ? { text: given, runs: [] } : given;
    // A string with a character past U+00FF is stored as UTF-16 (fHighByte).
    const wide = Array.from(s).some((c) => c.charCodeAt(0) > 0xff);
    const bytes = wide
      ? new Uint8Array(Uint16Array.from(s, (c) => c.charCodeAt(0)).buffer)
      : ascii(s);
    const rich = runs.length > 0 ? 2 : 0;
    const sd = new Uint8Array(3 + rich);
    const v = new DataView(sd.buffer);
    v.setUint16(0, s.length, true);
    sd[2] = (wide ? 1 : 0) | (rich ? 8 : 0);
    if (rich) v.setUint16(3, runs.length, true);
    parts.push(sd, bytes, new Uint8Array(Uint16Array.from(runs.flat()).buffer));
  }
  return concat(parts);
}

function bofData(dt: number): Uint8Array {
  const d = new Uint8Array(16);
  const v = new DataView(d.buffer);
  v.setUint16(0, 0x0600, true); // BIFF8
  v.setUint16(2, dt, true); // 0x0005 globals, 0x0010 worksheet
  return d;
}

function dateModeData(date1904: boolean): Uint8Array {
  const d = new Uint8Array(2);
  new DataView(d.buffer).setUint16(0, date1904 ? 1 : 0, true);
  return d;
}

function boundSheetData(name: string, chart = false, hsState = 0): Uint8Array {
  const nm = ascii(name);
  const d = new Uint8Array(6 + 2 + nm.length);
  const v = new DataView(d.buffer);
  v.setUint32(0, 0, true); // lbPlyPos — patched later
  d[4] = hsState; // 0 visible, 1 hidden, 2 very hidden
  d[5] = chart ? 2 : 0; // dt = chart sheet / worksheet
  d[6] = name.length; // cch
  d[7] = 0; // flags: compressed
  d.set(nm, 8);
  return d; // raw record DATA wrapped below so we can patch in place
}

// --- Office Drawing (Escher) builders for embedded images (XLS-5) ------------

// `[verInstance:u16][type:u16][len:u32][data]`. A container sets ver = 0xF.
function escher(ver: number, instance: number, type: number, data: Uint8Array): Uint8Array {
  const out = new Uint8Array(8 + data.length);
  const v = new DataView(out.buffer);
  v.setUint16(0, ((instance << 4) | (ver & 0x0f)) & 0xffff, true);
  v.setUint16(2, type, true);
  v.setUint32(4, data.length, true);
  out.set(data, 8);
  return out;
}

// MSODrawingGroup BIFF record (0x00EB) — a DggContainer → BStoreContainer with
// one BSE per image. The image bytes sit after a filler prefix; the reader
// magic-scans for them.
// `props` is the group's own FOPT: what its shapes have that state nothing of it.
export function msoDrawingGroupRec(
  images: ReadonlyArray<Uint8Array>,
  props: ReadonlyArray<ArtProp> = [],
): Uint8Array {
  const bses = images.map((png) => {
    const d = new Uint8Array(44 + png.length); // 44-byte BSE/blip header filler
    d.set(png, 44);
    return escher(2, 0, 0xf007, d); // BSE
  });
  const bstore = escher(0xf, images.length, 0xf001, concat(bses)); // BStoreContainer
  const defaults = props.length > 0 ? [artOpt(props)] : [];
  return rec(0x00eb, escher(0xf, 0, 0xf000, concat([bstore, ...defaults]))); // DggContainer
}

// MSODrawing BIFF record (0x00EC) — a SpgrContainer of picture SpContainers,
// each with an OPT `pib` (BLIP index) and a cell anchor.
export function msoDrawingRec(
  pics: ReadonlyArray<{
    blipIndex: number;
    col1?: number;
    row1?: number;
    col2?: number;
    row2?: number;
  }>,
): Uint8Array {
  const sps = pics.map((p) => {
    const opt = new Uint8Array(6);
    const ov = new DataView(opt.buffer);
    ov.setUint16(0, 0x4104, true); // pib | fBid
    ov.setUint32(2, p.blipIndex, true);
    const optRec = escher(3, 1, 0xf00b, opt); // OPT, one property

    const anc = new Uint8Array(18);
    const av = new DataView(anc.buffer);
    av.setUint16(2, p.col1 ?? 0, true);
    av.setUint16(6, p.row1 ?? 0, true);
    av.setUint16(10, p.col2 ?? 2, true);
    av.setUint16(14, p.row2 ?? 3, true);
    const ancRec = escher(0, 0, 0xf010, anc); // ClientAnchor

    return escher(0xf, 0, 0xf004, concat([optRec, ancRec])); // SpContainer
  });
  return rec(0x00ec, escher(0xf, 0, 0xf003, concat(sps))); // SpgrContainer
}

// --- BIFF chart substream builders (XLS-6) -----------------------------------

interface ChartRange {
  r0: number;
  r1: number;
  c0: number;
  c1: number;
  /** The ExternSheet XTI the 3-D reference reads (0 when absent). */
  ixti?: number;
}

// An AI record (0x1051) whose formula is a ptgArea3d over `range`.
function aiRec(id: number, range: ChartRange): Uint8Array {
  const rgce = new Uint8Array(11);
  const rv = new DataView(rgce.buffer);
  rgce[0] = 0x3b; // ptgArea3d
  rv.setUint16(1, range.ixti ?? 0, true); // ixti
  rv.setUint16(3, range.r0, true);
  rv.setUint16(5, range.r1, true);
  rv.setUint16(7, range.c0, true);
  rv.setUint16(9, range.c1, true);
  const d = new Uint8Array(8 + rgce.length);
  const dv = new DataView(d.buffer);
  d[0] = id; // 0 = name, 1 = values, 2 = categories
  d[1] = 2; // rt = worksheet reference
  dv.setUint16(6, rgce.length, true); // cce
  d.set(rgce, 8);
  return rec(0x1051, d);
}

// The series-name AI (id 0) as Excel writes one read from a cell: a PtgRef3d.
function nameRefRec(ref: { row: number; col: number; ixti?: number }): Uint8Array {
  const d = new Uint8Array(8 + 7);
  const dv = new DataView(d.buffer);
  d[0] = 0; // id = series name
  d[1] = 2; // rt = worksheet reference
  dv.setUint16(6, 7, true); // cce
  d[8] = 0x3a; // ptgRef3d
  dv.setUint16(9, ref.ixti ?? 0, true);
  dv.setUint16(11, ref.row, true);
  dv.setUint16(13, ref.col, true);
  return rec(0x1051, d);
}

// §2.4.271 SupBook linking the workbook to itself (cch 0x0401), and §2.4.106
// ExternSheet's XTIs: each a SupBook index and a first and last sheet tab.
export function selfSupBookRec(sheets: number): Uint8Array {
  return rec(0x01ae, Uint8Array.of(sheets & 0xff, sheets >> 8, 0x01, 0x04));
}
export function externSheetRec(tabs: ReadonlyArray<number>): Uint8Array {
  const d = new Uint8Array(2 + tabs.length * 6);
  const v = new DataView(d.buffer);
  v.setUint16(0, tabs.length, true);
  tabs.forEach((tab, i) => {
    v.setUint16(2 + i * 6, 0, true);
    v.setUint16(2 + i * 6 + 2, tab, true);
    v.setUint16(2 + i * 6 + 4, tab, true);
  });
  return rec(0x0017, d);
}

function seriesTextRec(name: string): Uint8Array {
  const chars = ascii(name);
  const d = new Uint8Array(4 + chars.length);
  d[2] = name.length; // cch
  d.set(chars, 4);
  return rec(0x100d, d);
}

// A nested chart substream (BOF dt=0x20 … EOF) with one series, to embed in a
// sheet's records. The values / categories reference worksheet cells.
export function chartRecords(opts: {
  kind?: 'bar' | 'line' | 'pie' | 'area' | 'scatter';
  values: ChartRange;
  categories?: ChartRange;
  name?: string;
  nameRef?: { row: number; col: number; ixti?: number };
  /** MS-XLS §2.4.261 ShtProps' flags; absent, the chart has no such record. */
  shtProps?: number;
}): Array<Uint8Array> {
  const bof = new Uint8Array(16);
  const bv = new DataView(bof.buffer);
  bv.setUint16(0, 0x0600, true);
  bv.setUint16(2, 0x0020, true); // dt = chart
  const typeCode = {
    bar: 0x1017,
    line: 0x1018,
    pie: 0x1019,
    area: 0x101a,
    scatter: 0x101b,
  }[opts.kind ?? 'bar'];
  const out: Array<Uint8Array> = [
    rec(0x0809, bof),
    rec(typeCode, new Uint8Array(6)), // chart-type group
    rec(0x1003, new Uint8Array(12)), // SERIES
    aiRec(1, opts.values),
  ];
  if (opts.categories) out.push(aiRec(2, opts.categories));
  if (opts.shtProps !== undefined) out.push(rec(0x1044, Uint8Array.of(opts.shtProps, 0, 0, 0)));
  if (opts.nameRef) out.push(nameRefRec(opts.nameRef));
  if (opts.name) out.push(seriesTextRec(opts.name));
  out.push(rec(0x000a, new Uint8Array(0))); // chart EOF
  return out;
}

/** An FOPT property: an id and its value; a string or bytes for a complex one. */
export type ArtProp = readonly [id: number, value: number | string | Uint8Array];

// An OfficeArtFOPT: six bytes a property, then what the complex ones hold.
function artOpt(props: ReadonlyArray<ArtProp>, type = 0xf00b): Uint8Array {
  const head = new Uint8Array(6 * props.length);
  const v = new DataView(head.buffer);
  const blobs: Array<Uint8Array> = [];
  props.forEach(([id, value], i) => {
    const blob = typeof value === 'string' ? utf16z(value) : value;
    v.setUint16(i * 6, typeof blob === 'number' ? id : id | 0x8000, true);
    v.setUint32(i * 6 + 2, typeof blob === 'number' ? blob >>> 0 : blob.length, true);
    if (typeof blob !== 'number') blobs.push(blob);
  });
  return escher(3, props.length, type, concat([head, ...blobs]));
}

const utf16z = (text: string): Uint8Array =>
  Uint8Array.from([...text, '\0'].flatMap((c) => [c.charCodeAt(0) & 0xff, c.charCodeAt(0) >> 8]));

/** A freeform's pVertices and pSegmentInfo, and the space they are counted in where stated. */
export const pathProps = (
  vertices: ReadonlyArray<readonly [number, number]>,
  segments: ReadonlyArray<number>,
  sides: readonly [left?: number, top?: number, right?: number, bottom?: number] = [],
): Array<ArtProp> => [
  ...sides.flatMap((side, i): Array<ArtProp> => (side === undefined ? [] : [[0x0140 + i, side]])),
  [0x0145, buildVerticesBlob(vertices)],
  [0x0146, buildSegmentsBlob(segments)],
];

// MSODrawing (0x00EC) with non-picture shapes — each an SpContainer carrying an
// Sp record (instance = shape type), an optional fill colour, a cell anchor and an
// optional ClientTextbox marker (XLS-7).
export function msoDrawingShapesRec(
  shapes: ReadonlyArray<{
    shapeType: number;
    hasText?: boolean;
    /** Whether an Obj record after the drawing is its (its ClientData). */
    hasObject?: boolean;
    fillRgb?: [number, number, number];
    // A two-cell ClientAnchor: [col1, row1, col2, row2] (default 0,0 → 2,3).
    anchorCells?: [number, number, number, number];
    // That anchor's fMove (1) and fSize (2), §2.5.193.
    anchorFlags?: number;
    // A grouped shape's ChildAnchor: [left, top, right, bottom] in the group's
    // coordinate space. Emitted INSTEAD of a ClientAnchor.
    childAnchor?: [number, number, number, number];
    // [MS-ODRAW] Group Shape Boolean Properties, as stored (0x00020002 hides it).
    groupShapeBools?: number;
    // Any further FOPT properties: adjust values, fill booleans, a freeform's path.
    props?: ReadonlyArray<ArtProp>;
    // Properties of its third table (§2.2.11 OfficeArtTertiaryFOPT).
    tertiary?: ReadonlyArray<ArtProp>;
  }>,
  // The group shape that opens the container: its coordinate space and the cells
  // it covers, so a child's ChildAnchor resolves (XLS-5).
  group?: {
    box: [number, number, number, number]; // x, y, right, bottom
    cells: [number, number, number, number]; // col1, row1, col2, row2
    groupShapeBools?: number;
  },
): Uint8Array {
  const clientAnchor = (cells: [number, number, number, number], flags = 0): Uint8Array => {
    const anc = new Uint8Array(18);
    const av = new DataView(anc.buffer);
    av.setUint16(0, flags, true);
    av.setUint16(2, cells[0], true); // col1
    av.setUint16(6, cells[1], true); // row1
    av.setUint16(10, cells[2], true); // col2
    av.setUint16(14, cells[3], true); // row2
    return escher(0, 0, 0xf010, anc);
  };
  const sps = shapes.map((s) => {
    const children: Array<Uint8Array> = [escher(2, s.shapeType, 0xf00a, new Uint8Array(8))]; // Sp
    const props: Array<ArtProp> = [];
    if (s.fillRgb) {
      props.push([0x0181, s.fillRgb[0] | (s.fillRgb[1] << 8) | (s.fillRgb[2] << 16)]); // fillColor
    }
    if (s.groupShapeBools !== undefined) props.push([0x03bf, s.groupShapeBools]);
    if (s.props) props.push(...s.props);
    if (props.length > 0) children.push(artOpt(props));
    if (s.tertiary) children.push(artOpt(s.tertiary, 0xf122));
    if (s.childAnchor) {
      const ca = new Uint8Array(16);
      const cv = new DataView(ca.buffer);
      s.childAnchor.forEach((v, i) => cv.setInt32(i * 4, v, true));
      children.push(escher(0, 0, 0xf00f, ca)); // ChildAnchor
    } else {
      children.push(clientAnchor(s.anchorCells ?? [0, 0, 2, 3], s.anchorFlags));
    }
    if (s.hasObject) children.push(escher(0, 0, 0xf011, new Uint8Array(0))); // ClientData
    if (s.hasText) children.push(escher(0, 0, 0xf00d, new Uint8Array(0))); // ClientTextbox
    return escher(0xf, 0, 0xf004, concat(children)); // SpContainer
  });
  const head: Array<Uint8Array> = [];
  if (group) {
    const box = new Uint8Array(16);
    const bv = new DataView(box.buffer);
    group.box.forEach((v, i) => bv.setInt32(i * 4, v, true));
    head.push(
      escher(
        0xf,
        0,
        0xf004, // the group's own SpContainer: FSPGR + Sp + the cells it covers
        concat([
          escher(1, 0, 0xf009, box),
          escher(2, 0, 0xf00a, new Uint8Array(8)),
          ...(group.groupShapeBools !== undefined
            ? [artOpt([[0x03bf, group.groupShapeBools]])]
            : []),
          clientAnchor(group.cells),
        ]),
      ),
    );
  }
  return rec(0x00ec, escher(0xf, 0, 0xf003, concat([...head, ...sps]))); // SpgrContainer
}

// A TXO (0x01B6) text-object record + its CONTINUE record carrying the text.
export function txoRecs(
  text: string,
  look: {
    /** Where each stretch of one font begins, and the font's index. */
    readonly runs?: ReadonlyArray<readonly [at: number, font: number]>;
    /** hAlignment: 1 left, 2 centre, 3 right, 4 justified. */
    readonly across?: number;
    /** vAlignment: 1 top, 2 middle, 3 foot. */
    readonly down?: number;
    /** 1 letter under letter, 2 a quarter turn left, 3 a quarter turn right. */
    readonly turn?: number;
  } = {},
): Array<Uint8Array> {
  const { runs = [], across = 0, down = 0, turn = 0 } = look;
  const td = new Uint8Array(18);
  const head = new DataView(td.buffer);
  head.setUint16(0, (across << 1) | (down << 4), true);
  head.setUint16(2, turn, true);
  head.setUint16(10, text.length, true); // cchText
  const chars = ascii(text);
  const cont = new Uint8Array(1 + chars.length); // [grbit=compressed][chars]
  cont.set(chars, 1);
  if (runs.length === 0) return [rec(0x01b6, td), rec(0x003c, cont)];
  // §2.5.272 TxORuns: eight bytes a run, and one more that says where the text ends.
  const formats = new Uint8Array((runs.length + 1) * 8);
  const view = new DataView(formats.buffer);
  [...runs, [text.length, 0] as const].forEach(([at, font], i) => {
    view.setUint16(i * 8, at, true);
    view.setUint16(i * 8 + 2, font, true);
  });
  head.setUint16(12, formats.length, true); // cbRuns
  return [rec(0x01b6, td), rec(0x003c, cont), rec(0x003c, formats)];
}

// Note (0x001C): a cell comment's anchor + author + idObj (XLS-11).
export function noteRec(opts: {
  readonly row: number;
  readonly col: number;
  readonly idObj: number;
  readonly author?: string;
}): Uint8Array {
  const author = ascii(opts.author ?? '');
  const d = new Uint8Array(11 + author.length);
  const v = new DataView(d.buffer);
  v.setUint16(0, opts.row, true);
  v.setUint16(2, opts.col, true);
  v.setUint16(4, 0x0002, true); // grbit: fShow
  v.setUint16(6, opts.idObj, true); // idObj
  v.setUint16(8, opts.author?.length ?? 0, true); // cchAuthor
  d[10] = 0; // fHighByte = 0 (compressed)
  d.set(author, 11);
  return rec(0x001c, d);
}

// Obj (0x005D) for a comment text box: an FtCmo sub-record with ot 0x19 (comment).
export function commentObjRec(idObj: number): Uint8Array {
  const d = new Uint8Array(22);
  const v = new DataView(d.buffer);
  v.setUint16(0, 0x0015, true); // ft = FtCmo
  v.setUint16(2, 0x0012, true); // cb = 18
  v.setUint16(4, 0x0019, true); // ot = comment
  v.setUint16(6, idObj, true); // id (matches Note.idObj)
  return rec(0x005d, d);
}

// DV (0x01BE): one data-validation rule (XLS-12). dwDvFlags + four (empty) strings
// + two DVParsedFormulas + a SqRefU. A list literal is written as a PtgStr formula1.
export function dvRec(opts: {
  readonly valType: number; // 0=any,1=whole,2=decimal,3=list,4=date,5=time,6=textLength,7=custom
  readonly operator?: number; // typOperator 0..7
  readonly allowBlank?: boolean;
  readonly suppressCombo?: boolean; // fSuppressCombo (hides the dropdown)
  readonly listLiteral?: string; // for a list rule: "a,b,c" → a PtgStr in formula1
  readonly rgce1?: Uint8Array; // formula1 as its own tokens
  readonly rgce2?: Uint8Array; // formula2 as its own tokens
  readonly ranges: ReadonlyArray<{ r0: number; r1: number; c0: number; c1: number }>;
}): Uint8Array {
  const u16le = (v: number): Uint8Array => {
    const a = new Uint8Array(2);
    new DataView(a.buffer).setUint16(0, v, true);
    return a;
  };
  let flags = (opts.valType & 0x0f) | ((opts.operator ?? 0) << 20) | 0x40000 | 0x80000;
  if (opts.allowBlank) flags |= 0x100;
  if (opts.suppressCombo) flags |= 0x200;
  if (opts.listLiteral !== undefined) flags |= 0x80; // fStrLookup
  const flagsBytes = new Uint8Array(4);
  new DataView(flagsBytes.buffer).setUint32(0, flags >>> 0, true);

  const empty = (): Uint8Array => Uint8Array.of(0, 0, 0); // XLUnicodeString cch 0, flags 0
  let rgce1: Uint8Array<ArrayBufferLike> = opts.rgce1 ?? new Uint8Array(0);
  const rgce2 = opts.rgce2 ?? new Uint8Array(0);
  if (opts.listLiteral !== undefined) {
    const chars = ascii(opts.listLiteral.replaceAll(',', '\0')); // a NUL between two entries
    rgce1 = concat([Uint8Array.of(0x17, chars.length, 0x00), chars]); // PtgStr
  }

  const parts: Array<Uint8Array> = [
    flagsBytes,
    empty(), // promptTitle
    empty(), // errorTitle
    empty(), // prompt
    empty(), // error
    u16le(rgce1.length), // cce1
    u16le(0), // unused
    rgce1,
    u16le(rgce2.length), // cce2
    u16le(0), // unused
    rgce2,
    u16le(opts.ranges.length), // SqRefU count
  ];
  for (const r of opts.ranges) parts.push(u16le(r.r0), u16le(r.r1), u16le(r.c0), u16le(r.c1));
  return rec(0x01be, concat(parts));
}

// CondFmt (0x01B0): the CF group header (XLS-13) — ccf + flags + bounding Ref8U +
// SqRefU (the ranges the following CF rules apply to).
export function condFmtRec(opts: {
  readonly ccf: number;
  readonly id?: number; // nID, by which a CFEx names it
  readonly ranges: ReadonlyArray<{ r0: number; r1: number; c0: number; c1: number }>;
}): Uint8Array {
  const d = new Uint8Array(14 + opts.ranges.length * 8);
  const v = new DataView(d.buffer);
  v.setUint16(0, opts.ccf, true); // ccf
  v.setUint16(2, (opts.id ?? 0) << 1, true); // fToughRecalc, nID
  const b = opts.ranges[0] ?? { r0: 0, r1: 0, c0: 0, c1: 0 }; // refBound bbox
  v.setUint16(4, b.r0, true);
  v.setUint16(6, b.r1, true);
  v.setUint16(8, b.c0, true);
  v.setUint16(10, b.c1, true);
  v.setUint16(12, opts.ranges.length, true); // cref
  opts.ranges.forEach((r, k) => {
    const o = 14 + k * 8;
    v.setUint16(o, r.r0, true);
    v.setUint16(o + 2, r.r1, true);
    v.setUint16(o + 4, r.c0, true);
    v.setUint16(o + 6, r.c1, true);
  });
  return rec(0x01b0, d);
}

// DXFN: the format a match takes. Its flags say which parts are there and, by the
// "ninch" bits, which of their fields are not to be used.
export function dxfnBytes(opts: {
  readonly fillIcv?: number; // a solid ground, which is the background's colour
  readonly pattern?: { readonly fls: number; readonly fore: number; readonly back: number };
  readonly font?: {
    readonly bold?: boolean;
    readonly italic?: boolean;
    readonly underline?: boolean;
    readonly icv?: number;
  };
  readonly border?: {
    readonly side: 'left' | 'right' | 'top' | 'bottom';
    readonly dg: number;
    readonly icv: number;
  };
  readonly numFmt?: number | string; // an id, or the code itself
}): Uint8Array {
  let flags = 0x0038ffff; // nothing is to be used but what is stated below
  let user = 0;
  const parts: Array<Uint8Array> = [];
  if (opts.numFmt !== undefined) {
    flags = (flags | 0x02000000) & ~0x00080000;
    if (typeof opts.numFmt === 'number') parts.push(Uint8Array.of(0, opts.numFmt));
    else {
      user = 1;
      const code = ascii(opts.numFmt);
      parts.push(concat([Uint8Array.of(code.length + 5, 0, code.length, 0, 0), code]));
    }
  }
  if (opts.font) {
    flags |= 0x04000000;
    const f = new Uint8Array(118);
    const v = new DataView(f.buffer);
    v.setInt32(64, -1, true); // twpHeight
    v.setUint32(68, opts.font.italic ? 0x02 : 0, true); // ts
    v.setUint16(72, opts.font.bold ? 700 : 400, true); // bls
    v.setInt32(80, opts.font.icv ?? -1, true); // icvFore
    const styled = opts.font.bold !== undefined || opts.font.italic !== undefined;
    v.setUint32(88, styled ? 0x80 : 0x82, true); // tsNinch
    v.setUint32(92, 1, true); // fSssNinch
    f[76] = opts.font.underline ? 1 : 0; // uls
    v.setUint32(96, opts.font.underline === undefined ? 1 : 0, true); // fUlsNinch
    v.setUint32(100, styled ? 0 : 1, true); // fBlsNinch
    parts.push(f);
  }
  if (opts.border) {
    const n = ['left', 'right', 'top', 'bottom'].indexOf(opts.border.side);
    flags = (flags | 0x10000000) & ~(0x400 << n);
    const d = new Uint8Array(8);
    const v = new DataView(d.buffer);
    v.setUint16(0, opts.border.dg << (n * 4), true);
    if (n < 2) v.setUint16(2, opts.border.icv << (n * 7), true);
    else v.setUint32(4, opts.border.icv << ((n - 2) * 7), true);
    parts.push(d);
  }
  const pattern =
    opts.pattern ??
    (opts.fillIcv === undefined ? undefined : { fls: 1, fore: 0x40, back: opts.fillIcv });
  if (pattern) {
    flags = (flags | 0x20000000) & ~0x00070000;
    const d = new Uint8Array(4);
    new DataView(d.buffer).setUint32(
      0,
      ((pattern.fls << 10) | (pattern.fore << 16) | (pattern.back << 23)) >>> 0,
      true,
    );
    parts.push(d);
  } else flags |= 0x00070000;
  const head = new Uint8Array(6);
  const v = new DataView(head.buffer);
  v.setUint32(0, flags >>> 0, true);
  v.setUint16(4, user, true); // fIfmtUser
  return concat([head, ...parts]);
}

const ptgInt = (value: number): Uint8Array => Uint8Array.of(0x1e, value & 0xff, value >> 8);

// CF (0x01B1): one conditional-format rule (XLS-13). ct/cp/cce1/cce2, then a DXFN,
// then the operand formulas, as PtgInt constants or as their own tokens.
export function cfRec(opts: {
  readonly type?: 1 | 2; // 1 = cellIs (default), 2 = expression
  readonly operator?: number; // cp 1..8 (default 5 = greaterThan)
  readonly intValue?: number; // formula1 (PtgInt)
  readonly secondIntValue?: number; // formula2 (PtgInt, for between/notBetween)
  readonly rgce1?: Uint8Array; // formula1 as its own tokens
  readonly rgce2?: Uint8Array; // formula2 as its own tokens
  readonly fillIcv?: number; // the palette index of a solid ground
  readonly dxfn?: Uint8Array; // the whole format, in place of `fillIcv`
}): Uint8Array {
  const operand = (tokens: Uint8Array | undefined, value: number | undefined): Uint8Array =>
    tokens ?? (value !== undefined ? ptgInt(value) : new Uint8Array(0));
  const rgce1 = operand(opts.rgce1, opts.intValue);
  const rgce2 = operand(opts.rgce2, opts.secondIntValue);
  const head = new Uint8Array(6);
  const hv = new DataView(head.buffer);
  head[0] = opts.type ?? 1; // ct
  head[1] = opts.operator ?? (opts.type === 2 ? 0 : 5); // cp
  hv.setUint16(2, rgce1.length, true); // cce1
  hv.setUint16(4, rgce2.length, true); // cce2
  const dxfn = opts.dxfn ?? dxfnBytes(opts.fillIcv === undefined ? {} : { fillIcv: opts.fillIcv });
  return rec(0x01b1, concat([head, dxfn, rgce1, rgce2]));
}

// === Conditional formatting v12 (CondFmt12 + CF12) — XLS-CF12 =================
// Byte layouts mirror MS-XLS §2.4.42/§2.4.43 and a real Excel-authored sample.

// CFVO threshold type id (MS-XLS RangeType): 1 num, 2 min, 3 max, 4 percent,
// 5 percentile, 7 formula.
export interface Cf12Cfvo {
  readonly type: number;
  readonly value?: number; // present (and read) only when type is not min/max
  /** CFMStateItem.fEqual 0: a value that equals the threshold does not pass it. */
  readonly excludesEqual?: boolean;
}

// A Threshold (CFVO): type(1), cce(2)=0, then value(8) when there is a value, then
// `trailer` subclass bytes (colour-scale +8 position, icon-set +5, data-bar 0).
function cf12Cfvo(v: Cf12Cfvo, trailer: number): Uint8Array {
  const hasVal = v.value !== undefined;
  const d = new Uint8Array(3 + (hasVal ? 8 : 0) + trailer);
  d[0] = v.type; // cce stays 0
  if (v.value !== undefined) new DataView(d.buffer).setFloat64(3, v.value, true);
  return d;
}

// A FullColorExt (ExtendedColor, 16 bytes) carrying a literal sRGB value.
function cf12ExtColor([r, g, b]: readonly [number, number, number]): Uint8Array {
  const d = new Uint8Array(16);
  new DataView(d.buffer).setUint32(0, 2, true); // xclrType = RGB
  d[4] = r;
  d[5] = g;
  d[6] = b;
  d[7] = 0xff; // alpha
  return d; // numTint left 0
}

// The 48-byte CF12 header (FtrHeader … template_params) shared by every rule, with
// all formula lengths and the ext-formatting length zero.
function cf12Head(ct: number, priority: number, templateType: number): Uint8Array {
  const head = new Uint8Array(48);
  const v = new DataView(head.buffer);
  v.setUint16(0, 0x087a, true); // FtrHeader.rt
  head[12] = ct; // conditionType
  // cp @13, cce1 @14, cce2 @16, extLen @18(4), reserved @22, scale_len @24, ext_opts @26 = 0
  v.setUint16(27, priority, true); // priority
  v.setUint16(29, templateType, true); // template_type
  head[31] = 16; // template_param_length (params @32..47 = 0)
  return head;
}

// DXFN12: its length, a DXFN, and the colours the palette cannot say, each by what
// it colours (ExtProp) — one of the theme's here, with its tint in 32767ths.
export function dxfn12Bytes(
  dxfn: Uint8Array,
  ext: ReadonlyArray<{
    readonly type: number;
    readonly theme: number;
    readonly tint?: number;
  }> = [],
): Uint8Array {
  const props = ext.map(({ type, theme, tint }) => {
    const d = new Uint8Array(20);
    const v = new DataView(d.buffer);
    v.setUint16(0, type, true); // extType
    v.setUint16(2, 20, true); // cb, its own four bytes among them
    v.setUint16(4, 3, true); // xclrType: one of the theme's
    v.setInt16(6, tint ?? 0, true); // nTintShade
    v.setUint32(8, theme, true);
    return d;
  });
  const head = new Uint8Array(8); // XFExtNoFRT: six bytes of nothing, cexts
  new DataView(head.buffer).setUint16(6, ext.length, true);
  const body = concat([dxfn, ...(ext.length > 0 ? [head, ...props] : [])]);
  const size = new Uint8Array(4);
  new DataView(size.buffer).setUint32(0, body.length, true);
  return concat([size, body]);
}

const NO_DXFN12 = new Uint8Array(6); // no length, two bytes of nothing

// The sixteen bytes a rule's template is given: `value` in the first two.
function templateParams(value: number): Uint8Array {
  const d = new Uint8Array(17);
  d[0] = 16;
  new DataView(d.buffer).setUint16(1, value, true);
  return d;
}

// CF12 (0x087A) — a comparison (ct 1), a formula (2) or a top ten (5).
export function cf12Rec(opts: {
  readonly ct: 1 | 2 | 5;
  readonly operator?: number;
  readonly rgce1?: Uint8Array;
  readonly rgce2?: Uint8Array;
  readonly dxfn12?: Uint8Array;
  readonly priority: number;
  /** fStopIfTrue. */
  readonly stops?: boolean;
  readonly template?: number;
  readonly param?: number;
  readonly filter?: { readonly top: boolean; readonly percent: boolean; readonly rank: number };
}): Uint8Array {
  const head = new Uint8Array(18);
  const v = new DataView(head.buffer);
  v.setUint16(0, 0x087a, true);
  head[12] = opts.ct;
  head[13] = opts.operator ?? 0;
  v.setUint16(14, opts.rgce1?.length ?? 0, true);
  v.setUint16(16, opts.rgce2?.length ?? 0, true);
  const tail = new Uint8Array(7); // fmlaActive's length, flags, ipriority, icfTemplate
  const tv = new DataView(tail.buffer);
  tail[2] = opts.stops ? 2 : 0;
  tv.setUint16(3, opts.priority, true);
  tv.setUint16(5, opts.template ?? 0, true);
  const { filter } = opts;
  const own = filter
    ? Uint8Array.of(6, 0, 0, (filter.top ? 1 : 0) | (filter.percent ? 2 : 0), filter.rank, 0)
    : new Uint8Array(0);
  return rec(
    0x087a,
    concat([
      head,
      opts.dxfn12 ?? NO_DXFN12,
      opts.rgce1 ?? new Uint8Array(0),
      opts.rgce2 ?? new Uint8Array(0),
      tail,
      templateParams(opts.param ?? 0),
      own,
    ]),
  );
}

// CFEx (0x087B) — what Excel 2007 adds to a rule a CF states, or, with no `icf`,
// the word that the CF12 after it belongs to the CondFmt named.
export function cfExRec(opts: {
  readonly id: number;
  readonly icf?: number;
  readonly priority?: number;
  readonly active?: boolean;
  /** fStopIfTrue. */
  readonly stops?: boolean;
  readonly template?: number;
  readonly param?: number;
  readonly dxfn12?: Uint8Array;
}): Uint8Array {
  const head = new Uint8Array(18);
  const v = new DataView(head.buffer);
  v.setUint16(0, 0x087b, true);
  v.setUint32(12, opts.icf === undefined ? 1 : 0, true); // fIsCF12
  v.setUint16(16, opts.id, true);
  if (opts.icf === undefined) return rec(0x087b, head);
  const own = new Uint8Array(8);
  const ov = new DataView(own.buffer);
  ov.setUint16(0, opts.icf, true);
  own[3] = opts.template ?? 0;
  ov.setUint16(4, opts.priority ?? 1, true);
  own[6] = (opts.active === false ? 0 : 1) | (opts.stops ? 2 : 0);
  own[7] = opts.dxfn12 ? 1 : 0;
  return rec(
    0x087b,
    concat([head, own, opts.dxfn12 ?? new Uint8Array(0), templateParams(opts.param ?? 0)]),
  );
}

// CF12 (0x087A) — a colour-scale rule: N stops, each a CFVO (+ 8-byte position) and
// a literal-sRGB ExtendedColor (preceded by an 8-byte step counter).
export function cf12ColorScaleRec(opts: {
  readonly priority?: number;
  readonly stops: ReadonlyArray<{ cfvo: Cf12Cfvo; rgb: readonly [number, number, number] }>;
}): Uint8Array {
  const n = opts.stops.length;
  const sub = new Uint8Array(6);
  sub[3] = n; // numI
  sub[4] = n; // numG
  const thresholds = opts.stops.map((s) => cf12Cfvo(s.cfvo, 8));
  const colors = opts.stops.map((s) => concat([new Uint8Array(8), cf12ExtColor(s.rgb)]));
  const struct = concat([sub, ...thresholds, ...colors]);
  return rec(0x087a, concat([cf12Head(3, opts.priority ?? 1, 0x02), struct]));
}

// CF12 (0x087A) — a data-bar rule: options/percentMin/percentMax, the bar colour,
// then the lower and upper CFVO thresholds.
export function cf12DataBarRec(opts: {
  readonly priority?: number;
  readonly rgb: readonly [number, number, number];
  readonly percentMin?: number;
  readonly percentMax?: number;
  readonly hideValue?: boolean; // fShowValue left clear
  readonly min: Cf12Cfvo;
  readonly max: Cf12Cfvo;
}): Uint8Array {
  const sub = new Uint8Array(6);
  sub[3] = opts.hideValue ? 0 : 0x02;
  sub[4] = opts.percentMin ?? 0;
  sub[5] = opts.percentMax ?? 100;
  const struct = concat([
    sub,
    cf12ExtColor(opts.rgb),
    cf12Cfvo(opts.min, 0),
    cf12Cfvo(opts.max, 0),
  ]);
  return rec(0x087a, concat([cf12Head(4, opts.priority ?? 1, 0x03), struct]));
}

// CF12 (0x087A) — an icon-set rule: the icon-set id, options (bit 2 reverses), and
// one CFVO threshold per icon (each + a 5-byte trailer: fEqual, then 4 unused).
export function cf12IconSetRec(opts: {
  readonly priority?: number;
  readonly setId: number;
  readonly reverse?: boolean;
  readonly thresholds: ReadonlyArray<Cf12Cfvo>;
}): Uint8Array {
  const sub = new Uint8Array(6);
  sub[3] = opts.thresholds.length; // num
  sub[4] = opts.setId; // set
  sub[5] = opts.reverse ? 0x04 : 0; // options (REVERSED)
  const states = opts.thresholds.map((t) => {
    const d = cf12Cfvo(t, 5);
    d[d.length - 5] = t.excludesEqual ? 0 : 1;
    return d;
  });
  const struct = concat([sub, ...states]);
  return rec(0x087a, concat([cf12Head(6, opts.priority ?? 1, 0x04), struct]));
}

// CondFmt12 (0x0879) — the CF12 group header: numcf + a needs-recalc/id word, the
// enclosing CellRangeAddress, then the CellRangeAddressList the rules apply to.
export function condFmt12Rec(opts: {
  readonly numcf: number;
  readonly ranges: ReadonlyArray<{ r0: number; r1: number; c0: number; c1: number }>;
}): Uint8Array {
  const d = new Uint8Array(24 + 2 + opts.ranges.length * 8);
  const v = new DataView(d.buffer);
  v.setUint16(0, 0x0879, true); // FtrHeader.rt
  v.setUint16(12, opts.numcf, true); // numcf
  const b = opts.ranges[0] ?? { r0: 0, r1: 0, c0: 0, c1: 0 }; // enclosing bbox
  v.setUint16(16, b.r0, true);
  v.setUint16(18, b.r1, true);
  v.setUint16(20, b.c0, true);
  v.setUint16(22, b.c1, true);
  v.setUint16(24, opts.ranges.length, true); // CellRangeAddressList count
  opts.ranges.forEach((r, k) => {
    const o = 26 + k * 8;
    v.setUint16(o, r.r0, true);
    v.setUint16(o + 2, r.r1, true);
    v.setUint16(o + 4, r.c0, true);
    v.setUint16(o + 6, r.c1, true);
  });
  return rec(0x0879, d);
}

// === View records (frozen panes + row heights) — XLS-VIEW =====================

// Row (0x0208): row index + miyRw height in twips; option-flag bit 0x40 (fUnsynced)
// marks a manually-set (custom) height and 0x20 (fDyZero) a hidden row — only
// such rows are read back.
export function rowRec(opts: {
  readonly row: number;
  readonly heightPt: number;
  readonly custom?: boolean;
  readonly hidden?: boolean;
  /** ixfe with fGhostDirty (0x80): the format of the row's cells without a record. */
  readonly ixfe?: number;
}): Uint8Array {
  const d = new Uint8Array(16);
  const v = new DataView(d.buffer);
  v.setUint16(0, opts.row, true); // rw
  v.setUint16(6, Math.round(opts.heightPt * 20) & 0x7fff, true); // miyRw (twips)
  const own = opts.ixfe === undefined ? 0 : 0x80;
  v.setUint16(12, (opts.custom ? 0x40 : 0) | (opts.hidden ? 0x20 : 0) | own, true); // option flags
  v.setUint16(14, opts.ixfe ?? 0, true);
  return rec(0x0208, d);
}

// ColInfo (0x007D): a span of columns, their width in characters, and — bit 0x01
// of the option flags (fHidden) — whether they are hidden.
export function colInfoRec(opts: {
  readonly first: number;
  readonly last: number;
  readonly widthChars: number;
  readonly hidden?: boolean;
  /** The format of the columns' cells without a record; 15 is a cell's own default. */
  readonly ixfe?: number;
}): Uint8Array {
  const d = new Uint8Array(12);
  const v = new DataView(d.buffer);
  v.setUint16(0, opts.first, true);
  v.setUint16(2, opts.last, true);
  v.setUint16(4, Math.round(opts.widthChars * 256), true); // coldx
  v.setUint16(6, opts.ixfe ?? 0, true);
  v.setUint16(8, opts.hidden ? 0x01 : 0, true);
  return rec(0x007d, d);
}

// Window2 (0x023E): the sheet window option flags — bit 0x08 (fFrozen) tells the
// reader the Pane split holds frozen-row / frozen-column counts, and bit 0x02
// (fDspGrid) and 0x10 (fDspZerosRt), set as Excel sets them, that the window draws the
// gridlines and shows noughts.
export function window2Rec(frozen: boolean, showGrid = true, showZeros = true): Uint8Array {
  const d = new Uint8Array(18);
  const flags = (frozen ? 0x08 : 0x00) | (showGrid ? 0x02 : 0x00) | (showZeros ? 0x10 : 0x00);
  new DataView(d.buffer).setUint16(0, flags, true);
  return rec(0x023e, d);
}

// Pane (0x0041): the split position — x columns, y rows (frozen counts when
// Window2's fFrozen is set), then the top row / left column / active pane.
export function paneRec(opts: { readonly cols: number; readonly rows: number }): Uint8Array {
  const d = new Uint8Array(10);
  const v = new DataView(d.buffer);
  v.setUint16(0, opts.cols, true); // x
  v.setUint16(2, opts.rows, true); // y
  return rec(0x0041, d);
}

export interface XlsSheetInput {
  readonly name: string;
  readonly records: ReadonlyArray<Uint8Array>;
  /** A chart sheet (BoundSheet8 dt 2): its substream's BOF says dt 0x20. */
  readonly chart?: boolean;
  /** BoundSheet8's hsState: 1 hidden, 2 very hidden (by a macro). */
  readonly hsState?: 1 | 2;
}

// Assemble the full Workbook stream and wrap it in a CFB → `.xls` bytes.
export function buildXls(opts: {
  readonly sheets: ReadonlyArray<XlsSheetInput>;
  readonly sst?: ReadonlyArray<string | RichString>;
  readonly date1904?: boolean;
  readonly styleRecords?: ReadonlyArray<Uint8Array>;
  readonly globalRecords?: ReadonlyArray<Uint8Array>;
}): Uint8Array {
  return buildCfb([{ name: 'Workbook', data: buildWorkbookStream(opts) }]);
}

export function buildWorkbookStream(opts: {
  readonly sheets: ReadonlyArray<XlsSheetInput>;
  readonly sst?: ReadonlyArray<string | RichString>;
  readonly date1904?: boolean;
  // FONT/FORMAT/XF/PALETTE records (already wrapped) injected into the globals.
  readonly styleRecords?: ReadonlyArray<Uint8Array>;
  // Other already-wrapped workbook-global records (e.g. NAME / Lbl) — appended to
  // the globals substream after the style records, before EOF.
  readonly globalRecords?: ReadonlyArray<Uint8Array>;
}): Uint8Array {
  // BoundSheet8 data is kept patchable; lbPlyPos is filled in once sheet sizes
  // are known. Records are wrapped (length-prefixed) only AFTER patching, since
  // rec() copies the data. The EOF and the (pre-wrapped) style records bracket
  // the unwrapped globals records.
  const boundData = opts.sheets.map((s) => boundSheetData(s.name, s.chart === true, s.hsState));
  const globalRecs: Array<{ type: number; data: Uint8Array }> = [
    { type: 0x0809, data: bofData(0x0005) },
  ];
  if (opts.date1904 !== undefined) {
    globalRecs.push({ type: 0x0022, data: dateModeData(opts.date1904) });
  }
  for (const bd of boundData) globalRecs.push({ type: 0x0085, data: bd });
  if (opts.sst && opts.sst.length > 0) globalRecs.push({ type: 0x00fc, data: sstData(opts.sst) });

  const styleRecords = opts.styleRecords ?? [];
  const globalRecords = opts.globalRecords ?? [];
  const extraLen = [...styleRecords, ...globalRecords].reduce((n, r) => n + r.length, 0);
  const eof = rec(0x000a, new Uint8Array(0));
  const globalsLen = globalRecs.reduce((n, r) => n + 4 + r.data.length, 0) + extraLen + eof.length;

  const sheetStreams = opts.sheets.map((s) =>
    concat([
      rec(0x0809, bofData(s.chart === true ? 0x0020 : 0x0010)),
      ...s.records,
      rec(0x000a, new Uint8Array(0)),
    ]),
  );

  // Patch each BoundSheet8's lbPlyPos to its sheet substream's byte offset.
  let off = globalsLen;
  for (let i = 0; i < boundData.length; i++) {
    const bd = boundData[i]!;
    new DataView(bd.buffer, bd.byteOffset, bd.byteLength).setUint32(0, off, true);
    off += sheetStreams[i]!.length;
  }

  const globalsBytes = concat([
    ...globalRecs.map((r) => rec(r.type, r.data)),
    ...styleRecords,
    ...globalRecords,
    eof,
  ]);
  return concat([globalsBytes, ...sheetStreams]);
}

function concat(parts: ReadonlyArray<Uint8Array>): Uint8Array {
  const total = parts.reduce((n, p) => n + p.length, 0);
  const out = new Uint8Array(total);
  let o = 0;
  for (const p of parts) {
    out.set(p, o);
    o += p.length;
  }
  return out;
}
