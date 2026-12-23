// How a BIFF chart states its lines, fills and markers: the records Excel 97
// knows (LineFormat, AreaFormat, MarkerFormat, GelFrame), and beside them the
// DrawingML an Excel 2007 or later keeps of the same in a ShapePropsStream.
//
// What a file leaves automatic is painted as Excel for Mac prints our probes
// x9l to x9q (22.12.2026): the charts of an .xls it saved itself, the same file
// with the Excel 2007 records taken out, and that one with its formats varied.

import type {
  ChartLineStyle,
  ChartMarker,
  ChartMarkerSymbol,
  ShapeFill,
} from '@/core/document-model';
import type { BiffTheme } from '@/excel/xls/biff-theme';
import { AUTO_SERIES_LINE_FACTOR, parseShapeProperties } from '@/core/drawingml/chart-parser';
import { withFill } from '@/core/drawingml/chart-fill';
import { officeGradient } from '@/core/drawingml/office-shade';
import { optProperty, readShade } from '@/core/ole/office-art';

const REC_LINEFORMAT = 0x1007;
const REC_MARKERFORMAT = 0x1009;
const REC_AREAFORMAT = 0x100a;
const REC_PIEFORMAT = 0x100b;
const REC_SERFMT = 0x105d;
const SERIES_IS_SMOOTH = 0x0001;
const REC_GELFRAME = 0x1066;
const REC_SHAPEPROPSSTREAM = 0x08a4;

/** What a chart's formats are read against. */
export interface FormatHost {
  /** The workbook's palette: an icv to its colour. */
  readonly color: (icv: number) => string | undefined;
  readonly theme: BiffTheme;
}

/** The format records of one FRAME, series format (SS) or axis rule. */
export interface FormatRecords {
  readonly line?: Uint8Array;
  readonly area?: Uint8Array;
  readonly gel?: Uint8Array;
  readonly marker?: Uint8Array;
  readonly pie?: Uint8Array;
  /** §2.4.251 SerFmt's fSmoothedLine. */
  readonly smooth?: boolean;
  /** The ShapePropsStream records, by wObjContext. */
  readonly streams: ReadonlyMap<number, Uint8Array>;
}

/**
 * Gather the format records that stand side by side in one block.
 *
 * @param records The block's records.
 * @returns The formats, each absent where the block has no record of it.
 */
export function formatRecords(
  records: ReadonlyArray<{ readonly type: number; readonly data: Uint8Array }>,
): FormatRecords {
  const last = (type: number, least: number): Uint8Array | undefined =>
    records.filter((r) => r.type === type && r.data.length >= least).at(-1)?.data;
  const line = last(REC_LINEFORMAT, 12);
  const area = last(REC_AREAFORMAT, 16);
  // §2.4.131 — a second one goes on with what the first has no room for.
  const gel = records.find((r) => r.type === REC_GELFRAME && r.data.length >= 8)?.data;
  const marker = last(REC_MARKERFORMAT, 20);
  const pie = last(REC_PIEFORMAT, 2);
  const series = last(REC_SERFMT, 2);
  const streams = new Map<number, Uint8Array>();
  for (const { type, data } of records) {
    if (type === REC_SHAPEPROPSSTREAM && data.length >= STREAM_XML) {
      streams.set(u16(data, 12), data);
    }
  }
  return {
    ...(line ? { line } : {}),
    ...(area ? { area } : {}),
    ...(gel ? { gel } : {}),
    ...(marker ? { marker } : {}),
    ...(pie ? { pie } : {}),
    ...(series ? { smooth: (u16(series, 0) & SERIES_IS_SMOOTH) !== 0 } : {}),
    streams,
  };
}

// MS-XLS §2.4.156 LineFormat: lns (0 solid), we (−1 hairline to 2 wide), grbit.
const LINE_NONE = 5;
const LINE_AUTO = 0x0001;
const LINE_AXIS_ON = 0x0004;
const DASH_OF_LNS: ReadonlyArray<ChartLineStyle['dash']> = [
  undefined,
  'lgDash',
  'sysDash',
  'lgDashDot',
  'lgDashDotDot',
];
// The dark, medium and light grey patterns: how much of the line's colour they
// lay over the white.
const SHARE_OF_LNS: Readonly<Record<number, number>> = { 6: 0.75, 7: 0.5, 8: 0.25 };
/** The widths Excel prints `we` −1, 0, 1 and 2 in, in points. */
const LINE_WIDTHS: ReadonlyArray<number> = [0.25, 1, 2, 3];

/** An axis, a gridline or a frame an Excel before 2007 left automatic. */
export const AUTO_RULE: ChartLineStyle = { colorHex: '000000', widthPt: 0.25 };
/** The outline of an automatic column, area or slice. */
export const AUTO_OUTLINE: ChartLineStyle = { colorHex: '000000', widthPt: 1 };
/** The grey an Excel that has themes rules what is left automatic in. */
const THEMED_RULE_GREY = '898989';
/** …and the lighter one of its minor gridlines. */
const THEMED_MINOR_GRID_GREY = 'BCBCBC';

/** What a line is painted as where its record leaves it automatic. */
export interface AutoLine {
  /** …in a file an Excel before 2007 wrote. */
  readonly old: ChartLineStyle;
  /** …where a ShapePropsStream says so. */
  readonly themed: ChartLineStyle;
}

/** The automatic line of an axis, a gridline or a frame. */
export function autoRule(theme: BiffTheme): AutoLine {
  return {
    old: AUTO_RULE,
    themed: { colorHex: THEMED_RULE_GREY, widthPt: theme.lineWidths[0] ?? 0.75 },
  };
}

/** The automatic line of an axis' minor gridlines. */
export function autoMinorGrid(theme: BiffTheme): AutoLine {
  const { old, themed } = autoRule(theme);
  return { old, themed: { ...themed, colorHex: THEMED_MINOR_GRID_GREY } };
}

/** The automatic line of a line, radar or scatter series, `iss` its place in the plot order. */
export function autoSeriesLine(iss: number, host: FormatHost): AutoLine {
  return {
    old: { colorHex: autoLineColor(iss, host), widthPt: 1 },
    themed: {
      colorHex: themedColor(iss, host),
      widthPt: (host.theme.lineWidths[0] ?? 0.75) * AUTO_SERIES_LINE_FACTOR,
    },
  };
}

/** The automatic outline of a column, an area or a slice: black, and under a theme none. */
export const AUTO_BAR_OUTLINE: AutoLine = { old: AUTO_OUTLINE, themed: { none: true } };

/**
 * A line as its LineFormat states it, or as the ShapePropsStream beside it does
 * where that is still in step with it: an Excel that has themes writes the
 * nearest colour of the palette and the nearest of four widths into the one,
 * and what it draws into the other — nothing at all for an automatic line, for
 * which it leaves a black hairline in the LineFormat.
 *
 * @param f       The formats of the line's block.
 * @param auto    What it is painted as where it is automatic.
 * @param host    The palette and the theme.
 * @param context The stream's wObjContext (an axis's line and its gridlines
 *                each have one).
 * @returns The line; the old automatic one where there is no LineFormat.
 */
export function lineOf(
  f: FormatRecords,
  auto: AutoLine,
  host: FormatHost,
  context = 0,
): ChartLineStyle {
  const d = f.line;
  if (!d) return auto.old;
  const lns = u16(d, 4);
  const isAuto = (u16(d, 8) & LINE_AUTO) !== 0;
  if (lns === LINE_NONE && !isAuto) return { none: true };
  const stream = streamXml(f, context);
  if (stream) {
    const line =
      stream.length > 0 ? parseShapeProperties(stream, host.theme.resolveColor).line : undefined;
    // What it states over the automatic line — which, a bar's, is none at all.
    return line?.none || (line?.colorHex && auto.themed.none) ? line : { ...auto.themed, ...line };
  }
  if (isAuto) return auto.old;
  const dash = DASH_OF_LNS[lns];
  return {
    colorHex: blended(host.color(u16(d, 10)) ?? rgbAt(d, 0), SHARE_OF_LNS[lns] ?? 1),
    widthPt: LINE_WIDTHS[new DataView(d.buffer, d.byteOffset).getInt16(6, true) + 1] ?? 1,
    ...(dash ? { dash } : {}),
  };
}

/** Whether an axis's own LineFormat says the axis is deleted, not merely unruled. */
export function isDeletedAxisLine(line: Uint8Array | undefined): boolean {
  if (!line) return false;
  return u16(line, 4) === LINE_NONE && (u16(line, 8) & (LINE_AUTO | LINE_AXIS_ON)) === 0;
}

/** How far a slice stands out from its pie's centre (PieFormat's pcExplode), a percentage. */
export function explosionOf(f: FormatRecords): number {
  return f.pie ? u16(f.pie, 0) : 0;
}

/** A fill as AreaFormat and GelFrame state it: none, or a colour. */
export type BiffFill = 'none' | string;

// MS-XLS §2.4.3 AreaFormat: fls 0 fills nothing, grbit's lowest bit is fAuto.
const FILL_NONE = 0;
const FILL_AUTO = 0x0001;
const FILL_INVERTS = 0x0002;
// MS-ODRAW fillType (0x0180) and fillColor (0x0181), in GelFrame's OPT1.
const PROP_FILL_TYPE = 0x0180;
const PROP_FILL_COLOR = 0x0181;
const PROP_FILL_BACK_COLOR = 0x0183;
const SHAPE_RECTANGLE = 1;

/**
 * A fill as its AreaFormat states it, or the GelFrame after it. Excel reads
 * AreaFormat's fls, fAuto and palette index, not its rgbFore (product note 23),
 * and prints every pattern of it solid, in the foreground colour. Its own BIFF8
 * of x8n states the exact DDEEFF and 7030A0 it prints only in the GelFrame:
 * AreaFormat's palette holds CCFFFF and 666699 for them.
 *
 * @param f    The formats of the block.
 * @param auto What the fill is where it is automatic.
 * @param host The palette and the theme.
 * @returns The fill.
 */
export function fillOf(f: FormatRecords, auto: BiffFill, host: FormatHost): BiffFill {
  const d = f.area;
  if (!d) return auto;
  if ((u16(d, 10) & FILL_AUTO) !== 0) return auto;
  if (u16(d, 8) === FILL_NONE) return 'none';
  // The colour of a pattern, a gradient or a picture is AreaFormat's.
  const prop = gelProperties(f.gel);
  const solid = (prop?.(PROP_FILL_TYPE) ?? 0) === 0 ? gelColor(prop?.(PROP_FILL_COLOR)) : undefined;
  return solid ?? host.color(u16(d, 12)) ?? rgbAt(d, 0);
}

/**
 * What a fill is beyond the colour {@link fillOf} gives: nothing at all, a
 * gradient, or a colour one sees through. The ShapePropsStream beside the records
 * says it in DrawingML; without one a gradient is the GelFrame's, of two colours.
 *
 * @param f    The formats of the block.
 * @param host The palette and the theme.
 * @returns The fill; `undefined` where the colour is all of it, or it is automatic.
 */
export function areaFillOf(f: FormatRecords, host: FormatHost): ShapeFill | undefined {
  const d = f.area;
  if (!d || (u16(d, 10) & FILL_AUTO) !== 0) return undefined;
  if (u16(d, 8) === FILL_NONE) return { kind: 'none' };
  const xml = streamXml(f, 0);
  if (xml?.length) return parseShapeProperties(xml, host.theme.resolveColor).fill;
  const prop = gelProperties(f.gel);
  const from = gelColor(prop?.(PROP_FILL_COLOR)) ?? host.color(u16(d, 12)) ?? rgbAt(d, 0);
  const to = gelColor(prop?.(PROP_FILL_BACK_COLOR)) ?? host.color(u16(d, 14)) ?? rgbAt(d, 4);
  const shade = prop && readShade(prop, SHAPE_RECTANGLE, from, to);
  return shade && { kind: 'gradient', gradient: officeGradient(shade) };
}

/**
 * The colour a fill turns to where it is turned round below zero: AreaFormat's
 * fInvertNeg swaps its two colours (MS-XLS §2.4.3).
 *
 * @param f    The formats of the block.
 * @param host The palette and the theme.
 * @returns The colour, `undefined` where the fill is not turned round.
 */
export function invertedFillOf(f: FormatRecords, host: FormatHost): string | undefined {
  const d = f.area;
  if (!d || (u16(d, 10) & FILL_INVERTS) === 0) return undefined;
  const prop = gelProperties(f.gel);
  return gelColor(prop?.(PROP_FILL_BACK_COLOR)) ?? host.color(u16(d, 14)) ?? rgbAt(d, 4);
}

// MS-ODRAW §2.4.11 MSOFILLTYPE.
const GEL_PATTERN = 1;
const GEL_TEXTURE = 2;
const GEL_PICTURE = 3;

/** What of a block's fill nothing draws: its pattern as such, or its picture. */
export function undrawnFill(f: FormatRecords): 'evenTone' | 'pictureFill' | undefined {
  const type = gelProperties(f.gel)?.(PROP_FILL_TYPE);
  if (type === GEL_PATTERN) return 'evenTone';
  return type === GEL_TEXTURE || type === GEL_PICTURE ? 'pictureFill' : undefined;
}

// OPT1 is an OfficeArtFOPT: an 8-byte record header whose instance counts its
// properties.
function gelProperties(
  gel: Uint8Array | undefined,
): ((id: number) => number | undefined) | undefined {
  return gel && ((id) => optProperty(gel.subarray(8), u16(gel, 0) >> 4, id));
}

// A colour whose flags byte is anything but 0 or 2 (as Excel writes it) names a
// palette, scheme or system colour, and AreaFormat's palette index stands.
function gelColor(v: number | undefined): string | undefined {
  if (v === undefined || (v >>> 24 !== 0 && v >>> 24 !== 2)) return undefined;
  return hex(v & 0xff, (v >> 8) & 0xff, (v >> 16) & 0xff);
}

// MS-XLS §2.4.160 MarkerFormat: imk, and in grbit fAuto, fNotShowInt, fNotShowBrd.
const MARKER_AUTO = 0x0001;
const MARKER_NO_INTERIOR = 0x0010;
const MARKER_NO_BORDER = 0x0020;
const SYMBOL_OF_IMK: ReadonlyArray<ChartMarkerSymbol> = [
  'none',
  'square',
  'diamond',
  'triangle',
  'x',
  'star',
  'dot',
  'dash',
  'circle',
  'plus',
];
/** The symbols an automatic series takes in turn, as a legend of ours prints them. */
const AUTO_SYMBOL_CYCLE: ReadonlyArray<ChartMarkerSymbol> = [
  'diamond',
  'square',
  'triangle',
  'x',
  'star',
  'circle',
  'plus',
  'dot',
  'dash',
];
/** Those drawn in strokes alone: their default interior is no colour of the series. */
const STROKED: ReadonlySet<ChartMarkerSymbol> = new Set(['x', 'star', 'plus']);
const MARKER_TWIPS = 100;
const MARKER_CONTEXT = 1;

/**
 * A series' marker as its MarkerFormat states it. An automatic one takes the
 * symbol and the colour of the series' place in the plot order, whatever the
 * colour of its line; an Excel that has themes says so in an empty
 * ShapePropsStream, and then paints the symbol MarkerFormat names in the
 * theme's colour.
 *
 * @param f    The formats of the series.
 * @param iss  The series' place in the plot order.
 * @param host The palette and the theme.
 * @returns The marker, `none` for a series without one.
 */
export function markerOf(f: FormatRecords, iss: number, host: FormatHost): ChartMarker {
  const d = f.marker;
  const sizePt = (d ? u32(d, 16) : MARKER_TWIPS) / 20;
  const plain = (symbol: ChartMarkerSymbol, colorHex: string, widthPt: number): ChartMarker => ({
    symbol,
    sizePt,
    ...(STROKED.has(symbol) ? {} : { fillHex: colorHex }),
    line: { colorHex, widthPt },
  });
  if (!d || (u16(d, 10) & MARKER_AUTO) !== 0) {
    return plain(AUTO_SYMBOL_CYCLE[iss % 9]!, autoLineColor(iss, host), 1);
  }
  const symbol = SYMBOL_OF_IMK[u16(d, 8)] ?? 'none';
  if (symbol === 'none') return { symbol };
  const xml = f.streams.has(MARKER_CONTEXT) ? xmlOf(f.streams.get(MARKER_CONTEXT)!) : undefined;
  if (xml) {
    const themed = plain(symbol, themedColor(iss, host), host.theme.lineWidths[0] ?? 0.75);
    if (xml.length === 0) return themed;
    const own = parseShapeProperties(xml, host.theme.resolveColor);
    return {
      ...themed,
      ...(own.fillHex ? { fillHex: own.fillHex } : {}),
      ...withFill(own.fill),
      ...(own.noFill ? { noFill: true } : {}),
      ...(own.line ? { line: own.line.none ? own.line : { ...themed.line, ...own.line } } : {}),
    };
  }
  const grbit = u16(d, 10);
  return {
    symbol,
    sizePt,
    ...((grbit & MARKER_NO_INTERIOR) !== 0
      ? { noFill: true }
      : { fillHex: host.color(u16(d, 14)) ?? rgbAt(d, 4) }),
    line:
      (grbit & MARKER_NO_BORDER) !== 0
        ? { none: true }
        : { colorHex: host.color(u16(d, 12)) ?? rgbAt(d, 0), widthPt: 1 },
  };
}

/**
 * The colour Excel fills the series at `iss` of the plot order with where the
 * file leaves it automatic: the palette's entries 24 to 63, then 8 to 23.
 */
export function autoFillColor(iss: number, host: FormatHost): string {
  const n = iss % 56;
  return host.color(n < 40 ? 24 + n : n - 32) ?? '000000';
}

// …and rules it with: 32 to 62, then 8 to 31.
function autoLineColor(iss: number, host: FormatHost): string {
  const n = iss % 55;
  return host.color(n < 31 ? 32 + n : n - 23) ?? '000000';
}

const themedColor = (iss: number, { theme }: FormatHost): string =>
  theme.accents[iss % theme.accents.length] ?? '000000';

// MS-XLS §2.4.258 ShapePropsStream: dwChecksum, cb, then cb bytes of XML.
const STREAM_XML = 24;

function xmlOf(stream: Uint8Array): Uint8Array | undefined {
  const cb = u32(stream, 20);
  return STREAM_XML + cb <= stream.length
    ? stream.subarray(STREAM_XML, STREAM_XML + cb)
    : undefined;
}

/**
 * The XML that restates a line, empty for an automatic one; `undefined` where
 * there is none, or where the records beside it have changed since it was
 * written (§2.4.258: the checksum over them no longer matches). What a GelFrame
 * adds to the checksum is not worked out, and a stream beside one is trusted.
 */
function streamXml(f: FormatRecords, context: number): Uint8Array | undefined {
  const stream = f.streams.get(context);
  const { line, area } = f;
  if (!stream || !line) return undefined;
  if (!f.gel) {
    // §2.5.173 LinePropertiesForShapePropsStreamChecksum: icv, lns, we + 1,
    // fAuto, rgb; then the interior's rgbFore, rgbBack and fls, where it is not
    // automatic.
    const filled = area && (u16(area, 10) & FILL_AUTO) === 0 ? area.subarray(0, 9) : [];
    const stated = [
      line[10]!,
      line[4]!,
      (line[6]! + 1) & 0xff,
      line[8]! & LINE_AUTO,
      ...line.subarray(0, 4),
      ...filled,
    ];
    if (msoCrc32(stated) !== u32(stream, 16)) return undefined;
  }
  return xmlOf(stream);
}

// MS-OSHARED §2.4.3 — the checksum's cache, each entry kept to its low 16 bits.
const CRC_CACHE: ReadonlyArray<number> = Array.from({ length: 256 }, (_, i) => {
  let v = (i << 24) >>> 0;
  for (let bit = 0; bit < 8; bit++) {
    v = (v & 0x80000000) !== 0 ? ((v << 1) ^ 0xaf) >>> 0 : (v << 1) >>> 0;
  }
  return v & 0xffff;
});

function msoCrc32(bytes: ReadonlyArray<number>): number {
  let crc = 0;
  for (const b of bytes) crc = ((crc << 8) ^ CRC_CACHE[(crc >>> 24) ^ b]!) >>> 0;
  return crc;
}

/** `colorHex` laid over white at `share` of its strength. */
function blended(colorHex: string, share: number): string {
  if (share === 1) return colorHex;
  const n = parseInt(colorHex, 16);
  const over = (c: number): number => Math.round(255 - (255 - c) * share);
  return hex(over((n >> 16) & 0xff), over((n >> 8) & 0xff), over(n & 0xff));
}

/** A LongRGB, as RRGGBB. */
export const rgbAt = (d: Uint8Array, at: number): string => hex(d[at]!, d[at + 1]!, d[at + 2]!);

const hex = (...rgb: ReadonlyArray<number>): string =>
  rgb.map((n) => n.toString(16).padStart(2, '0').toUpperCase()).join('');

const u16 = (d: Uint8Array, at: number): number => (d[at] ?? 0) | ((d[at + 1] ?? 0) << 8);

const u32 = (d: Uint8Array, at: number): number => (u16(d, at) | (u16(d, at + 2) << 16)) >>> 0;
