// BIFF chart reader (XLS-6) — a `.xls` embedded chart is a nested BOF…EOF
// substream of chart records. A BIFF chart references worksheet ranges through
// its AI records, and we read those values straight from the cells — the same
// cached-grid approach the formula engine uses. A series whose AI says its data
// is literal (an xlsx c:numLit saved as BIFF8) has no range: its values stand
// in the chart's own data cache, the SIIndex blocks of Number records after the
// series. We pull the chart type, each series' values, the shared categories
// and the series names, and map them onto the Chart model the renderer draws.

import type { Chart, ChartSeries, ChartType } from '@/core/document-model';
import type { WorksheetCell } from '@/core/spreadsheet-model';
import { optProperty } from '@/core/ole/office-art';

interface Rec {
  readonly type: number;
  readonly data: Uint8Array;
}

interface Range {
  readonly r0: number;
  readonly r1: number;
  readonly c0: number;
  readonly c1: number;
  /** A 3-D reference's index into the workbook's ExternSheet: the sheet it reads. */
  readonly ixti?: number;
}

interface SeriesAcc {
  values?: Range;
  /** The values AI's rt says they are literal: they stand in the data cache. */
  literal?: boolean;
  categories?: Range;
  nameRef?: Range;
  nameText?: string;
}

/** A part of the chart a FRAME or a series format (SS) fills. */
type FillTarget =
  | { readonly kind: 'chart' | 'plot' | 'legend'; readonly depth: number }
  | { readonly kind: 'series'; readonly series: number; readonly depth: number };

/** A fill as AreaFormat and GelFrame state it: none, automatic, or a colour. */
type BiffFill = 'none' | 'auto' | string;

// Chart-type group records (MS-XLS §2.4.*).
const REC_BAR = 0x1017;
const REC_LINE = 0x1018;
const REC_PIE = 0x1019;
const REC_AREA = 0x101a;
const REC_SCATTER = 0x101b;
const REC_SERIES = 0x1003;
const REC_AI = 0x1051;
const REC_SERIESTEXT = 0x100d;
const REC_SIINDEX = 0x1065;
const REC_LEGEND = 0x1015;
const REC_AXIS = 0x101d;
const REC_AXISLINEFORMAT = 0x1021;
// MS-XLS Axis's wType: the value axis (a scatter's upright one), and the
// category axis (a scatter's lying one).
const AXIS_VALUE = 1;
const AXIS_CATEGORY = 0;
// MS-XLS AxisLineFormat's id: the axis's major gridlines.
const LINE_MAJOR_GRIDLINES = 1;
const REC_NUMBER = 0x0203;
const REC_BEGIN = 0x1033;
const REC_END = 0x1034;
const REC_FRAME = 0x1032;
const REC_PLOTAREA = 0x1035;
const REC_DATAFORMAT = 0x1006;
const REC_AREAFORMAT = 0x100a;
const REC_GELFRAME = 0x1066;
const REC_CRTLAYOUT12 = 0x089d;
const REC_CATSERRANGE = 0x1020;
const REC_SHTPROPS = 0x1044;
// MS-XLS §2.4.261 ShtProps's mdBlank: empty cells not plotted, plotted as
// zero, or interpolated (§21.2.2.42's gap, zero and span).
const BLANKS_AS: ReadonlyArray<'gap' | 'span' | undefined> = ['gap', undefined, 'span'];
// MS-ODRAW fillType (0x0180) and fillColor (0x0181), in GelFrame's OPT1.
const PROP_FILL_TYPE = 0x0180;
const PROP_FILL_COLOR = 0x0181;
// MS-XLS §2.4.66 CrtLayout12's autolayouttype: the side a legend docks to.
// "Top right corner" has no side of its own in the model; the right is nearest.
const LEGEND_SIDES: ReadonlyArray<'b' | 'r' | 't' | 'l'> = ['b', 'r', 't', 'r', 'l'];
// MS-XLS AI's rt: the data stands in the chart's cache, not in a range.
const AI_RT_LITERAL = 1;
// MS-XLS SIIndex's numIndex: the cache block that holds the series' values.
const SI_VALUES = 1;

const COLS = 16384;

/**
 * Parse a BIFF chart substream (XLS-6) into a {@link Chart}. The series values
 * are read straight from the host sheet's cells through each series' AI ranges,
 * or, for a series whose values AI says they are literal, from the chart's own
 * data cache.
 *
 * @param records       The chart substream's records (between its BOF…EOF).
 * @param cells         The host sheet's cells (the value source for AI ranges).
 * @param sharedStrings The workbook shared strings (for category / name text).
 * @param color         The workbook's palette: an icv to its colour.
 * @param sheetCells    A 3-D reference's sheet: its ExternSheet index to that
 *                      sheet's cells, or `undefined` where it names none read,
 *                      when the host's cells stand.
 * @returns The chart, or `undefined` when there are no series to plot.
 */
export function parseBiffChart(
  records: ReadonlyArray<Rec>,
  cells: ReadonlyArray<WorksheetCell>,
  sharedStrings: ReadonlyArray<string>,
  color: (icv: number) => string | undefined = () => undefined,
  sheetCells: (ixti: number) => ReadonlyArray<WorksheetCell> | undefined = () => undefined,
): Chart | undefined {
  let type: ChartType = 'unknown';
  let barDir: 'col' | 'bar' | undefined;
  const accs: Array<SeriesAcc> = [];
  let current: SeriesAcc | undefined;
  // The data cache's values block: per series (a Number's col), its points (rw).
  const cached = new Map<number, Array<number>>();
  let cacheBlock: number | undefined;
  // A chart has a legend only where it writes a Legend record, and an axis has
  // gridlines only where an AxisLineFormat of id 1 follows its Axis record: so
  // Excel for Mac writes the BIFF8 it saves from our probes x8f (neither) and
  // x8n (a legend, gridlines on both axes), where we drew a legend and the
  // value axis's gridlines on every chart.
  let hasLegend = false;
  let axis: number | undefined;
  const axes = new Set<number>();
  const gridded = new Set<number>();
  // MS-XLS §2.4.3/§2.4.131 — a FRAME (the chart area, the plot area, the
  // legend) and a series' format (SS) each fill through an AreaFormat and,
  // where Excel writes one, the GelFrame after it. Excel reads AreaFormat's
  // fls, fAuto and palette index, not its rgbFore (product note 23), and its
  // own BIFF8 of x8n states the exact DDEEFF and 7030A0 it prints only in the
  // GelFrame: AreaFormat's palette holds CCFFFF and 666699 for them.
  let depth = 0;
  let target: FillTarget | undefined;
  let previous: number | undefined;
  let legendDepth: number | undefined;
  let legendPos: 'b' | 'r' | 't' | 'l' | undefined;
  let crossBetween: 'between' | 'midCat' | undefined;
  let dispBlanksAs: 'gap' | 'span' | undefined;
  let frameFill: BiffFill | undefined;
  let plotFill: BiffFill | undefined;
  const seriesFills = new Map<number, BiffFill>();
  const fillOf = (fill: BiffFill): void => {
    if (!target) return;
    if (target.kind === 'chart') frameFill = fill;
    else if (target.kind === 'plot') plotFill = fill;
    else if (target.kind === 'series') seriesFills.set(target.series, fill);
  };
  let lastFill: BiffFill | undefined;

  for (const rec of records) {
    const before = previous;
    previous = rec.type;
    switch (rec.type) {
      case REC_BEGIN:
        depth++;
        break;
      case REC_END:
        depth--;
        if (target && depth < target.depth) target = undefined;
        if (legendDepth !== undefined && depth < legendDepth) legendDepth = undefined;
        break;
      case REC_FRAME:
        target = {
          kind: before === REC_PLOTAREA ? 'plot' : legendDepth !== undefined ? 'legend' : 'chart',
          depth: depth + 1,
        };
        lastFill = undefined;
        break;
      case REC_DATAFORMAT: {
        // xi 0xFFFF formats the whole series yi; any other, one of its points.
        target =
          u16(rec.data, 0) === 0xffff
            ? { kind: 'series', series: u16(rec.data, 2), depth: depth + 1 }
            : undefined;
        lastFill = undefined;
        break;
      }
      case REC_AREAFORMAT: {
        if (!target || rec.data.length < 14) break;
        const fls = u16(rec.data, 8);
        const auto = (u16(rec.data, 10) & 0x0001) !== 0;
        lastFill = fls === 0 ? 'none' : auto ? 'auto' : (color(u16(rec.data, 12)) ?? 'auto');
        fillOf(lastFill);
        break;
      }
      case REC_GELFRAME: {
        // OPT1 is an OfficeArtFOPT: an 8-byte record header whose instance
        // counts its properties. Only a solid fill's colour is read here; a
        // colour whose flags byte is anything but 0 or 2 (as Excel writes
        // it) names a palette, scheme or system colour, and the palette index
        // stands. A pattern, gradient or picture keeps AreaFormat's colour.
        if (!target || lastFill === undefined) break;
        if (lastFill === 'none' || lastFill === 'auto' || rec.data.length < 8) break;
        const count = u16(rec.data, 0) >> 4;
        const opt = rec.data.subarray(8);
        if ((optProperty(opt, count, PROP_FILL_TYPE) ?? 0) !== 0) break;
        const v = optProperty(opt, count, PROP_FILL_COLOR);
        if (v === undefined || (v >>> 24 !== 0 && v >>> 24 !== 2)) break;
        fillOf([v & 0xff, (v >> 8) & 0xff, (v >> 16) & 0xff].map(hex2).join(''));
        break;
      }
      case REC_SHTPROPS:
        if (rec.data.length >= 3) dispBlanksAs = BLANKS_AS[rec.data[2]!];
        break;
      case REC_CATSERRANGE:
        // §2.4.39 fBetween: the value axis crosses this axis between its tick
        // marks (1) or on them (0), where its gridlines fall.
        if (axis === AXIS_CATEGORY && rec.data.length >= 8) {
          crossBetween = (u16(rec.data, 6) & 0x0001) !== 0 ? 'between' : 'midCat';
        }
        break;
      case REC_CRTLAYOUT12: {
        // §2.4.66 — inside the legend's own block (LD), the side it docks to.
        if (legendDepth === undefined || depth !== legendDepth || rec.data.length < 18) break;
        legendPos = LEGEND_SIDES[(u16(rec.data, 16) >> 1) & 0x0f];
        break;
      }
      case REC_BAR:
        type = 'bar';
        barDir = (u16(rec.data, 4) & 0x01) !== 0 ? 'bar' : 'col';
        break;
      case REC_LINE:
        type = 'line';
        break;
      case REC_PIE:
        type = 'pie';
        break;
      case REC_AREA:
        type = 'area';
        break;
      case REC_SCATTER:
        type = 'scatter';
        break;
      case REC_SERIES:
        current = {};
        accs.push(current);
        break;
      case REC_AI: {
        if (!current) break;
        const id = rec.data[0] ?? 0;
        if (id === 1 && rec.data[1] === AI_RT_LITERAL) current.literal = true;
        const cce = u16(rec.data, 6);
        const range = parseAreaPtg(rec.data.subarray(8, 8 + cce));
        if (range) {
          if (id === 1)
            current.values = range; // values
          else if (id === 2)
            current.categories = range; // category labels
          else if (id === 0) current.nameRef = range; // series name
        }
        break;
      }
      case REC_SERIESTEXT:
        if (current) current.nameText = parseSeriesText(rec.data);
        break;
      case REC_SIINDEX:
        cacheBlock = u16(rec.data, 0);
        break;
      case REC_LEGEND:
        hasLegend = true;
        legendDepth = depth + 1;
        target = undefined;
        break;
      case REC_AXIS:
        axis = u16(rec.data, 0);
        axes.add(axis);
        break;
      case REC_AXISLINEFORMAT:
        if (axis !== undefined && u16(rec.data, 0) === LINE_MAJOR_GRIDLINES) gridded.add(axis);
        break;
      case REC_NUMBER: {
        if (cacheBlock !== SI_VALUES || rec.data.length < 14) break;
        const point = u16(rec.data, 0);
        const ser = u16(rec.data, 2);
        const n = new DataView(rec.data.buffer, rec.data.byteOffset + 6, 8).getFloat64(0, true);
        const points = cached.get(ser) ?? [];
        points[point] = Number.isFinite(n) ? n : 0;
        cached.set(ser, points);
        break;
      }
    }
  }

  if (accs.length === 0) return undefined;

  // A range reads the sheet its 3-D reference names, as a chart sheet's every
  // range does (12843-1.xls's seventeen read the sheets beside them), and the
  // host sheet otherwise.
  const keyed = new Map<ReadonlyArray<WorksheetCell>, Map<number, WorksheetCell>>();
  const cellsOf = (range: Range): Map<number, WorksheetCell> => {
    const source = (range.ixti !== undefined ? sheetCells(range.ixti) : undefined) ?? cells;
    let byKey = keyed.get(source);
    if (!byKey) {
      byKey = new Map();
      for (const c of source) byKey.set(c.row * COLS + c.column, c);
      keyed.set(source, byKey);
    }
    return byKey;
  };
  const numAt = (range: Range, r: number, c: number): number => {
    const cell = cellsOf(range).get(r * COLS + c);
    if (cell?.type !== 'n') return 0;
    const n = Number(cell.rawValue);
    return Number.isFinite(n) ? n : 0;
  };
  // An empty cell: no value at all, where text or an error still plots as 0.
  const emptyAt = (range: Range, r: number, c: number): boolean =>
    !cellsOf(range).has(r * COLS + c);
  const textAt = (range: Range, r: number, c: number): string => {
    const cell = cellsOf(range).get(r * COLS + c);
    if (!cell) return '';
    if (cell.type === 's') return sharedStrings[Number(cell.rawValue)] ?? '';
    if (cell.type === 'inlineStr') return cell.inlineText ?? '';
    return cell.rawValue;
  };

  let categories: ReadonlyArray<string> = [];
  const series: Array<ChartSeries> = [];
  for (const [i, acc] of accs.entries()) {
    const { values: valueRange, categories: categoryRange, nameRef } = acc;
    const fromCells = valueRange && acc.literal !== true ? rangeCells(valueRange) : undefined;
    const values = fromCells
      ? fromCells.map(([r, c]) => numAt(valueRange!, r, c))
      : Array.from(cached.get(i) ?? [], (n: number | undefined) => n ?? 0);
    const blanks =
      dispBlanksAs && fromCells
        ? fromCells.flatMap(([r, c], k) => (emptyAt(valueRange!, r, c) ? [k] : []))
        : [];
    if (categoryRange && categories.length === 0) {
      categories = rangeCells(categoryRange).map(([r, c]) => textAt(categoryRange, r, c));
    }
    const name = acc.nameText ?? (nameRef ? textAt(nameRef, nameRef.r0, nameRef.c0) : undefined);
    const fill = seriesFills.get(i);
    const colorHex = fill !== undefined && fill !== 'none' && fill !== 'auto' ? fill : undefined;
    series.push({
      values,
      ...(blanks.length > 0 ? { blanks } : {}),
      ...(name ? { name } : {}),
      ...(colorHex ? { colorHex } : {}),
    });
  }
  if (series.every((s) => s.values.length === 0)) return undefined;

  const own = (fill: BiffFill | undefined): string | undefined =>
    fill !== undefined && fill !== 'none' && fill !== 'auto' ? fill : undefined;
  const frameFillHex = own(frameFill);
  const plotFillHex = own(plotFill);
  return {
    type,
    categories,
    series,
    hasLegend,
    ...(dispBlanksAs ? { dispBlanksAs } : {}),
    ...(hasLegend && legendPos ? { legendPos } : {}),
    ...(frameFillHex ? { frameFillHex } : {}),
    ...(plotFillHex ? { plotFillHex } : {}),
    ...(type !== 'scatter' &&
    type !== 'pie' &&
    axes.has(AXIS_CATEGORY) &&
    gridded.has(AXIS_CATEGORY)
      ? { catGridLine: {}, ...(crossBetween ? { crossBetween } : {}) }
      : {}),
    ...(axes.has(AXIS_VALUE) && !gridded.has(AXIS_VALUE) ? { gridLine: { none: true } } : {}),
    ...(type === 'scatter' && axes.has(AXIS_CATEGORY) && !gridded.has(AXIS_CATEGORY)
      ? { xGridLine: { none: true } }
      : {}),
    ...(barDir ? { barDir } : {}),
  };
}

// The (row, col) cells of a range, in vector order (row-major) — a single-column
// or single-row range yields its values in order.
function rangeCells(range: Range): Array<[number, number]> {
  const out: Array<[number, number]> = [];
  for (let r = range.r0; r <= range.r1; r++) {
    for (let c = range.c0; c <= range.c1; c++) out.push([r, c]);
  }
  return out;
}

// Parse an AI formula's ptg into a single range: a PtgArea (0x05) or PtgRef
// (0x04), or their 3-D forms PtgArea3d (0x1B) and PtgRef3d (0x1A), which lead
// with the ixti of the sheet they read. A series name is a PtgRef3d to one cell
// (12843-1.xls's are). Anything else (a name, a multi-token formula) is
// unsupported → undefined.
function parseAreaPtg(rgce: Uint8Array): Range | undefined {
  if (rgce.length < 1) return undefined;
  const base = rgce[0]! & 0x1f;
  const threeD = base === 0x1b || base === 0x1a;
  const area = base === 0x1b || base === 0x05;
  if (!threeD && !area && base !== 0x04) return undefined;
  const off = threeD ? 3 : 1;
  if (off + (area ? 8 : 4) > rgce.length) return undefined;
  const sheet = threeD ? { ixti: u16(rgce, 1) } : {};
  if (!area) {
    const r = u16(rgce, off);
    const c = u16(rgce, off + 2) & 0x3fff;
    return { r0: r, r1: r, c0: c, c1: c, ...sheet };
  }
  return {
    r0: u16(rgce, off),
    r1: u16(rgce, off + 2),
    c0: u16(rgce, off + 4) & 0x3fff,
    c1: u16(rgce, off + 6) & 0x3fff,
    ...sheet,
  };
}

// §2.4.290 SeriesText — an unused u16, then a ShortXLUnicodeString (cch, flags,
// characters).
function parseSeriesText(d: Uint8Array): string {
  if (d.length < 4) return '';
  const cch = d[2]!;
  const high = (d[3]! & 0x01) !== 0;
  let s = '';
  if (high) {
    for (let i = 0; i < cch && 4 + i * 2 + 1 < d.length; i++) {
      s += String.fromCharCode(d[4 + i * 2]! | (d[4 + i * 2 + 1]! << 8));
    }
  } else {
    for (let i = 0; i < cch && 4 + i < d.length; i++) s += String.fromCharCode(d[4 + i]!);
  }
  return s;
}

function hex2(n: number): string {
  return n.toString(16).padStart(2, '0').toUpperCase();
}

function u16(d: Uint8Array, off: number): number {
  return (d[off] ?? 0) | ((d[off + 1] ?? 0) << 8);
}
