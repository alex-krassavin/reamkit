// BIFF8 reader (MS-XLS) — the record stream inside a legacy `.xls`'s `Workbook`
// OLE stream, mapped onto the same SheetDoc the OOXML xlsx reader produces, so
// the entire render pipeline (projection → PDF/SVG/HTML) works on a 1997–2003
// `.xls` for free. A BIFF stream is a flat sequence of `[type:u16][len:u16][data]`
// records grouped into substreams (a globals substream then one per sheet, each
// BOF…EOF). We read the workbook globals (sheet directory, shared-string table,
// date system) and each sheet's cell records into WorksheetCells.
//
// Scope: cell values + structure (sheets, merges, column widths, shared strings)
// AND cell styling — fonts, fills, borders, number formats and alignment, read
// from the FONT/FORMAT/PALETTE/XF records (biff-styles) into the same XlsxStyles
// model the OOXML path uses. Embedded charts/drawings are not read yet.

import type { Chart, ShapeBlock, ShapeFill, ShapeTextBody } from '@/core/document-model';
import type {
  Sheet,
  SheetCellAnchor,
  SheetCellPoint,
  SheetChartRef,
  SheetComment,
  SheetDoc,
  SheetHyperlink,
  SheetImageRef,
} from '@/core/ir/sheet';
import type {
  CfOperator,
  CfRuleCellIs,
  CfRuleColorScale,
  CfRuleDataBar,
  CfRuleIconSet,
  Cfvo,
  CfvoType,
  ColumnStyle,
  ColumnWidth,
  ConditionalFormat,
  DataValidation,
  DataValidationType,
  DefinedName,
  Dxf,
  HeaderFooter,
  MergedRange,
  ParsedWorksheet,
  RowHeight,
  RowStyle,
  SheetPane,
  WorksheetCell,
  XlsxFill,
  XlsxFont,
  XlsxPageMargins,
  XlsxPageSetup,
  XlsxPrintOptions,
} from '@/core/spreadsheet-model';
import type { ArtRect } from '@/core/ole/art-place';
import type { DrawingDefaults, EscherAnchor, EscherShape } from '@/excel/xls/escher';

import type { BiffChartHost } from '@/excel/xls/biff-chart';
import type { TextObject } from '@/excel/xls/shape-words';
import type { ChartSheet } from '@/excel/chart-cells';
import type { Feature, Loss, LossSeverity, ResourceId } from '@/core/ir';
import { FEATURES, ResourceStore, pt } from '@/core/ir';
import { customGeometryOf, directColor, shapeFillOf, shapeLineOf } from '@/core/ole/office-art';
import { legacyGeometry } from '@/core/ole/legacy-shapes';
import { textPathBody, textPathPaint } from '@/word/word-art';
import { columnUnitTwips, resolveCellText } from '@/excel/print-model';
import { parseBiffChart } from '@/excel/xls/biff-chart';
import { parseBiffTheme } from '@/excel/xls/biff-theme';
import { buildBiffPalette, parseBiffStyles } from '@/excel/xls/biff-styles';
import { cellsUnder, makeColWidthPt, makeRowHeightPt } from '@/excel/sheet-drawing';
import {
  FILL_PICTURE,
  FILL_TEXTURE,
  drawingDefaults,
  isWholeDrawing,
  parseBlipStore,
  parseSheetShapes,
} from '@/excel/xls/escher';
import { shapeWords } from '@/excel/xls/shape-words';
import { numberFormatCode } from '@/core/number-format';
import { openCfb } from '@/core/ole/cfb';

// Record type numbers (MS-XLS §2.3).
const REC = {
  BOF: 0x0809,
  EOF: 0x000a,
  BOUNDSHEET8: 0x0085,
  SST: 0x00fc,
  CONTINUE: 0x003c,
  DATEMODE: 0x0022,
  DIMENSIONS: 0x0200,
  NUMBER: 0x0203,
  RK: 0x027e,
  MULRK: 0x00bd,
  LABELSST: 0x00fd,
  LABEL: 0x0204,
  RSTRING: 0x00d6,
  BOOLERR: 0x0205,
  FORMULA: 0x0006,
  STRING: 0x0207,
  BLANK: 0x0201, // §2.4.20 a cell that holds nothing but its format
  MULBLANK: 0x00be, // §2.4.174 a run of them in one row
  MERGECELLS: 0x00e5,
  COLINFO: 0x007d,
  DEFCOLWIDTH: 0x0055, // §2.4.89 the characters a default column holds
  DXGCOL: 0x0099, // §2.4.98 the default column's width, in 256ths of a character
  DEFAULTROWHEIGHT: 0x0225, // §2.4.87 the height of a row that has no record
  ROW: 0x0208, // per-row record — carries the custom row height (XLS-VIEW)
  WINDOW2: 0x023e, // sheet window options — the frozen-pane flag (XLS-VIEW)
  PANE: 0x0041, // pane split / freeze position (XLS-VIEW)
  MSODRAWINGGROUP: 0x00eb, // workbook-globals Escher BLIP store
  MSODRAWING: 0x00ec, // per-sheet Escher shapes
  TXO: 0x01b6, // text object (text-box content)
  HLINK: 0x01b8, // cell/range hyperlink (§2.4.140)
  NAME: 0x0018, // Lbl — workbook defined name (print area/titles, named range) XLS-10
  SUPBOOK: 0x01ae, // §2.4.271 a supporting link (this workbook, an add-in, another)
  EXTERNSHEET: 0x0017, // §2.4.106 the XTIs a 3-D reference's ixti indexes
  CHART: 0x1002, // §2.4.45 a chart's position and size
  // Print model (all sheet-scoped) — XLS-9.
  SETUP: 0x00a1, // page setup (paper/scale/orientation/fit/header+footer margin)
  WSBOOL: 0x0081, // sheet flags — fFitToPage at 0x0100 (NOT 0x0085 = BoundSheet8)
  PRINTGRIDLINES: 0x002b,
  HCENTER: 0x0083,
  VCENTER: 0x0084,
  LEFTMARGIN: 0x0026,
  RIGHTMARGIN: 0x0027,
  TOPMARGIN: 0x0028,
  BOTTOMMARGIN: 0x0029,
  HEADER: 0x0014,
  FOOTER: 0x0015,
  HPAGEBREAK: 0x001b, // horizontal (row) breaks
  VPAGEBREAK: 0x001a, // vertical (column) breaks
  // Cell comments (sheet-scoped) — XLS-11.
  NOTE: 0x001c, // Note — the comment's cell + author + idObj
  OBJ: 0x005d, // Obj — the comment's text-box object (FtCmo ot 0x19)
  // Data validation (sheet-scoped) — XLS-12.
  DV: 0x01be, // one validation rule (DVAL 0x01B2 is the table header, not needed)
  // Conditional formatting (sheet-scoped) — XLS-13.
  CONDFMT: 0x01b0, // CondFmt — the range set + count of CF rules that follow
  CF: 0x01b1, // one CF rule (classic cellIs / expression)
  // Conditional formatting v12 (Excel 2007+ graphical rules) — XLS-CF12.
  CONDFMT12: 0x0879, // CondFmt12 — the range set + count of CF12 rules that follow
  CF12: 0x087a, // one CF12 rule (colour scale / data bar / icon set, …)
} as const;

// §2.4.28 BoundSheet8's dt: a worksheet (or dialog sheet), a chart sheet.
const SHEET_WORKSHEET = 0x00;
const SHEET_CHART = 0x02;
// §2.4.271 SupBook's cch where the link is this workbook itself.
const SUPBOOK_SELF = 0x0401;

// Bombs / corruption guards.
const MAX_SHEETS = 4096;
const MAX_CELLS = 1 << 22;
const MAX_STRINGS = 1 << 21;
const MAX_ROW_HEIGHTS = 1 << 20;
// The XF of a cell without a format of its own: the first after the fifteen of the
// built-in styles.
const DEFAULT_CELL_XF = 15;

interface BiffRecord {
  readonly type: number;
  readonly data: Uint8Array;
}

/**
 * Read a legacy `.xls` (BIFF8) workbook into a {@link SheetDoc} — the same IR
 * tree the OOXML xlsx reader produces. Reads the workbook globals (sheet
 * directory, shared strings, date system, styles, defined names, Escher BLIP
 * store) and each worksheet substream's cells, styling and overlays.
 *
 * @param xls The `.xls` bytes (an OLE2/CFB container holding a `Workbook` stream).
 * @param onLoss Told what of the workbook's drawings does not come through.
 * @returns The parsed spreadsheet IR tree.
 * @throws Error on a non-OLE / non-BIFF8 input or a workbook with no worksheets
 *   (the reader's sniff keeps malformed inputs away); a structurally odd record
 *   is skipped, never fatal.
 */
export function readXlsToSheetDoc(xls: Uint8Array, onLoss?: (loss: Loss) => void): SheetDoc {
  const cfb = openCfb(xls);
  const wb = cfb.readStream('Workbook') ?? cfb.readStream('Book');
  if (!wb) throw new Error('not an .xls: no Workbook/Book stream');
  const view = new DataView(wb.buffer, wb.byteOffset, wb.byteLength);

  const globals = readSubstream(wb, view, 0);
  if (globals.length === 0 || globals[0]!.type !== REC.BOF) {
    throw new Error('.xls: missing workbook globals BOF');
  }
  // BIFF8 BOF carries vers 0x0600; older BIFF (Excel 95 and earlier) stores
  // strings differently and is out of scope.
  if (globals[0]!.data.length >= 2 && readU16(globals[0]!.data, 0) !== 0x0600) {
    throw new Error('.xls: only BIFF8 (Excel 97-2003) is supported — re-save as .xlsx');
  }

  let date1904 = false;
  const boundSheets: Array<ReturnType<typeof parseBoundSheet>> = [];
  let sharedStrings: ReadonlyArray<string> = [];
  const lblRecords: Array<Uint8Array> = []; // defined names (Lbl), resolved after the loop
  // The SupBooks that link this workbook to itself, by their place, and the
  // ExternSheet's XTIs: a 3-D reference's ixti → a SupBook and a sheet tab.
  const selfBooks = new Set<number>();
  let supBooks = 0;
  let xtis: ReadonlyArray<{ readonly book: number; readonly tab: number }> = [];
  for (let i = 0; i < globals.length; i++) {
    const rec = globals[i]!;
    switch (rec.type) {
      case REC.NAME:
        lblRecords.push(rec.data);
        break;
      case REC.SUPBOOK:
        if (rec.data.length >= 4 && readU16(rec.data, 2) === SUPBOOK_SELF) selfBooks.add(supBooks);
        supBooks++;
        break;
      case REC.EXTERNSHEET: {
        const blocks = [rec.data];
        while (i + 1 < globals.length && globals[i + 1]!.type === REC.CONTINUE) {
          blocks.push(globals[++i]!.data);
        }
        xtis = parseExternSheet(concatBytes(blocks));
        break;
      }
      case REC.DATEMODE:
        date1904 = rec.data.length >= 2 && readU16(rec.data, 0) === 1;
        break;
      case REC.BOUNDSHEET8:
        if (boundSheets.length < MAX_SHEETS) boundSheets.push(parseBoundSheet(rec.data));
        break;
      case REC.SST: {
        // The SST + any immediately-following CONTINUE records form one logical
        // byte stream; a single string may straddle the boundaries.
        const blocks = [rec.data];
        while (i + 1 < globals.length && globals[i + 1]!.type === REC.CONTINUE) {
          blocks.push(globals[++i]!.data);
        }
        sharedStrings = readSst(blocks);
        break;
      }
    }
  }

  // Office Drawing (Escher): the workbook-globals MSODrawingGroup holds the image
  // pool (BLIP store); each sheet's MSODrawing references it. Bytes go into one
  // shared resource store (XLS-5).
  const resources = new ResourceStore();
  const drawingGroup = gatherDrawing(globals, REC.MSODRAWINGGROUP);
  const blips = parseBlipStore(drawingGroup);
  // Embedded charts resolved against each sheet's cells, keyed globally (XLS-6).
  const chartData = new Map<string, Chart>();
  // Conditional-format differential formats accumulate workbook-wide; each cfRule's
  // dxfId indexes this shared array (XLS-13). The palette resolves dxf colours the
  // same way the XF styles do.
  const dxfs: Array<Dxf> = [];
  const cfColor = buildBiffPalette(globals);

  // Every worksheet by its tab (its place among the BoundSheet8 records), read
  // before any of their drawings: a chart's 3-D reference reads the sheet its XTI
  // names where that XTI links this workbook, and a chart on the first sheet of
  // our probe x9v plots the second, which read in turn gave it the first's cells.
  const read = new Map<number, ReadSheet>();
  const sheetOf = (ixti: number): ChartSheet | null | undefined => {
    const xti = xtis[ixti];
    if (!xti) return undefined;
    return (selfBooks.has(xti.book) ? read.get(xti.tab)?.grid : undefined) ?? null;
  };
  const baseStyles = parseBiffStyles(globals);
  const chartHost: BiffChartHost = {
    color: cfColor,
    theme: parseBiffTheme(globals),
    numFmts: baseStyles.numFmts,
    fonts: baseStyles.fonts,
    cellText: (cell) => resolveCellText(cell, sharedStrings, baseStyles, date1904),
    cellFormat: (cell) =>
      numberFormatCode(baseStyles.cellXfs[cell.styleIndex ?? 0]?.numFmtId ?? 0, baseStyles.numFmts),
    sheetOf,
    sheetName: (grid) => {
      for (const [tab, sheet] of read) if (sheet.grid === grid) return boundSheets[tab]?.name;
      return undefined;
    },
    date1904,
  };
  const drawings: DrawingContext = {
    blips,
    defaults: {
      prop: drawingDefaults(drawingGroup),
      color: (ref) =>
        ref >>> 24 === COLORREF_PALETTE ? drawingColor(ref & 0xff, cfColor) : directColor(ref),
    },
    resources,
    sharedStrings,
    chartData,
    chartHost,
    fonts: baseStyles.fonts,
    unitTwips: columnUnitTwips(baseStyles),
  };
  const loseOn =
    (name: string): SheetLoss =>
    (severity, feature, detail) =>
      onLoss?.({ severity, feature, detail, where: `sheet "${name}"` });
  const placed: Array<{ readonly tab: number; readonly sheet: Sheet }> = [];
  for (const [tab, bs] of boundSheets.entries()) {
    if (bs.type !== SHEET_WORKSHEET) continue; // macro sheets and modules never print
    if (bs.offset + 4 > wb.length) continue;
    read.set(tab, readSheet(wb, view, bs.offset, dxfs, cfColor, loseOn(bs.name)));
  }
  for (const [tab, sheet] of read) {
    const bs = boundSheets[tab]!;
    const { grid, hyperlinks, comments } = sheet;
    const { images, charts, shapes, shapeOrder } = readDrawings(sheet, drawings, loseOn(bs.name));
    placed.push({
      tab,
      sheet: {
        name: bs.name,
        ...(bs.hidden ? { hidden: true } : {}),
        grid,
        ...(images.length > 0 ? { images } : {}),
        ...(charts.length > 0 ? { charts } : {}),
        ...(shapes.length > 0 ? { shapes, shapeOrder } : {}),
        ...(hyperlinks.length > 0 ? { hyperlinks } : {}),
        ...(comments.length > 0 ? { comments } : {}),
      },
    });
  }
  // Chart sheets, once every worksheet's cells are read: each is a chart and
  // nothing else, and reads its series from the sheets its ranges name.
  for (const [tab, bs] of boundSheets.entries()) {
    if (bs.type !== SHEET_CHART || bs.offset + 4 > wb.length) continue;
    const sheet = readChartSheet(
      wb,
      view,
      bs,
      sharedStrings,
      chartData,
      chartHost,
      loseOn(bs.name),
    );
    if (sheet) placed.push({ tab, sheet });
  }
  placed.sort((a, b) => a.tab - b.tab);
  const sheets = placed.map((p) => p.sheet);
  if (sheets.length === 0) throw new Error('.xls has no worksheets');

  return {
    kind: 'sheet',
    sheets,
    styles: dxfs.length > 0 ? { ...baseStyles, dxfs } : baseStyles,
    sharedStrings,
    definedNames: buildDefinedNames(
      lblRecords,
      boundSheets.map((_, tab) => placed.findIndex((p) => p.tab === tab)),
    ),
    date1904,
    resources,
    ...(chartData.size > 0 ? { chartData } : {}),
  };
}

// Concatenate a record's data with its immediately-following CONTINUE records'
// data — an MSODrawingGroup / MSODrawing Escher stream can be split across them.
function gatherDrawing(recs: ReadonlyArray<BiffRecord>, type: number): Uint8Array {
  const parts: Array<Uint8Array> = [];
  let inside = false;
  for (const rec of recs) {
    if (rec.type === type) {
      parts.push(rec.data);
      inside = true;
    } else if (rec.type === REC.CONTINUE && inside) {
      parts.push(rec.data);
    } else {
      inside = false;
    }
  }
  return concatBytes(parts);
}

/**
 * The pieces of a sheet's drawing, in the order the sheet writes them, each
 * with the record it stands in.
 *
 * Its records part the drawing at every shape that has an object or words of its
 * own (§2.1.7.20.6), and once it is too long for one record Excel goes on with
 * it in CONTINUE records: after another piece of it, and after an Obj, the chart
 * that follows an Obj or a TxO as well. An object's or a text's own CONTINUEs
 * look the same from outside; the drawing's begin with an OfficeArt record.
 * Read without those, our probe grp2 lost 3 of its 11 drawings.
 *
 * @param recs The sheet's records, without the charts nested in them.
 * @returns Each piece's bytes and its record's index.
 */
function* drawingParts(
  recs: ReadonlyArray<BiffRecord>,
): Generator<{ readonly data: Uint8Array; readonly at: number }> {
  let inside: 'drawing' | 'object' | undefined;
  for (let i = 0; i < recs.length; i++) {
    const { type, data } = recs[i]!;
    if (type === REC.MSODRAWING) {
      yield { data, at: i };
      inside = 'drawing';
    } else if (type === REC.OBJ) {
      inside = 'object';
    } else if (type === REC.TXO) {
      i = textObject(recs, i).last;
      inside = 'object';
    } else if (type === REC.CONTINUE && inside !== undefined) {
      if (inside === 'drawing' || startsArtRecord(data)) {
        yield { data, at: i };
        inside = 'drawing';
      }
    } else {
      inside = undefined;
    }
  }
}

// Whether bytes begin with an OfficeArt record's header (§2.2.1 of [MS-ODRAW]):
// its types are F000 to F122.
function startsArtRecord(d: Uint8Array): boolean {
  return d.length >= 8 && readU16(d, 2) >= 0xf000 && readU16(d, 2) <= 0xf122;
}

function concatBytes(parts: ReadonlyArray<Uint8Array>): Uint8Array {
  const total = parts.reduce((n, p) => n + p.length, 0);
  const out = new Uint8Array(total);
  let off = 0;
  for (const p of parts) {
    out.set(p, off);
    off += p.length;
  }
  return out;
}

// Read a BOF…EOF substream starting at a byte offset, returning its records
// (the leading BOF and trailing EOF included). Bounds-checked; stops at EOF or
// the end of the stream.
function readSubstream(wb: Uint8Array, view: DataView, start: number): Array<BiffRecord> {
  const out: Array<BiffRecord> = [];
  let p = start;
  // A worksheet substream can nest a chart substream (its own BOF…EOF), so track
  // BOF/EOF depth and stop only at the matching EOF — not the first nested one.
  let depth = 0;
  while (p + 4 <= wb.length) {
    const type = view.getUint16(p, true);
    const len = view.getUint16(p + 2, true);
    const dataStart = p + 4;
    if (dataStart + len > wb.length) break;
    out.push({ type, data: wb.subarray(dataStart, dataStart + len) });
    p = dataStart + len;
    if (type === REC.BOF) depth++;
    else if (type === REC.EOF && --depth <= 0) break;
    if (out.length > 1_000_000) break; // runaway guard
  }
  return out;
}

/**
 * Split a substream's records into its own and the substreams nested in it
 * (each its BOF … EOF, a worksheet's embedded charts).
 *
 * @param records A substream's records, its BOF and EOF included.
 * @returns `own`, the substream's records without the nested ones, and
 *          `nested`, each nested substream's records with `at`, how many of
 *          `own` come before it.
 */
function splitNested(records: ReadonlyArray<BiffRecord>): {
  own: Array<BiffRecord>;
  nested: Array<{ records: Array<BiffRecord>; at: number }>;
} {
  const own: Array<BiffRecord> = [];
  const nested: Array<{ records: Array<BiffRecord>; at: number }> = [];
  let depth = 0;
  for (const rec of records) {
    if (rec.type === REC.BOF) depth++;
    if (depth >= 2) {
      if (rec.type === REC.BOF && depth === 2) nested.push({ records: [], at: own.length });
      nested.at(-1)?.records.push(rec);
    } else {
      own.push(rec);
    }
    if (rec.type === REC.EOF) depth--;
  }
  return { own, nested };
}

// §2.4.106 ExternSheet — cXTI, then that many XTIs (§2.5.344): the SupBook's
// index, then the first and last sheet tab of the reference's scope.
function parseExternSheet(data: Uint8Array): Array<{ book: number; tab: number }> {
  const count = readU16(data, 0);
  const out: Array<{ book: number; tab: number }> = [];
  for (let i = 0; i < count && 2 + i * 6 + 6 <= data.length; i++) {
    out.push({ book: readU16(data, 2 + i * 6), tab: readU16(data, 2 + i * 6 + 2) });
  }
  return out;
}

/**
 * §2.1.7.20.1 — a chart sheet: a substream of its own that holds one chart, its
 * page setup and its header and footer, and no cells. It prints as an xlsx
 * chart sheet does, the chart filling the page between its margins, on a
 * landscape page unless its Setup states otherwise: Excel for Mac prints our
 * probe x9e so, the .xlsx and the BIFF8 it saves alike, whatever PrintSize or
 * the Chart record's size say (x9e2–x9e6), and portrait only where the Setup
 * says so (x9e5). The Chart record's size is the chart's on a screen.
 *
 * @returns The sheet, or `undefined` where its chart has no series to plot.
 */
function readChartSheet(
  wb: Uint8Array,
  view: DataView,
  bs: { readonly name: string; readonly offset: number; readonly hidden: boolean },
  sharedStrings: ReadonlyArray<string>,
  chartData: Map<string, Chart>,
  chartHost: BiffChartHost,
  lose: SheetLoss,
): Sheet | undefined {
  const records = readSubstream(wb, view, bs.offset);
  const chart = parseBiffChart(records, { cells: [] }, sharedStrings, chartHost);
  if (!chart) {
    lose('dropped', FEATURES.charts, 'a chart sheet without a series that can be read is left out');
    return undefined;
  }
  loseChartDrawings(records, lose);
  const chartPartPath = `xls-chart-${chartData.size}`;
  chartData.set(chartPartPath, chart);
  // §2.4.45 Chart — x, y, dx, dy as FixedPoint (16.16) points.
  const at = records.find((r) => r.type === REC.CHART);
  const size = (off: number, fallback: number): number =>
    at && at.data.length >= 16 && readU32(at.data, off) > 0
      ? readU32(at.data, off) / 65536
      : fallback;
  const print = parsePrintModel(records);
  return {
    name: bs.name,
    ...(bs.hidden ? { hidden: true } : {}),
    grid: {
      cells: [],
      maxRow: -1,
      maxColumn: -1,
      columns: [],
      merges: [],
      rowHeights: [],
      ...print,
      pageSetup: { orientation: 'landscape', ...print.pageSetup },
      chartSheet: true,
    },
    charts: [{ chartPartPath, widthPt: size(8, 360), heightPt: size(12, 240) }],
  };
}

// §2.4.28 BoundSheet8 — lbPlyPos (the sheet substream's BOF offset), the sheet
// type, then a ShortXLUnicodeString name. A sheet whose hsState is not 0 is
// hidden, by its author or by a macro, and is not printed.
function parseBoundSheet(data: Uint8Array): {
  name: string;
  offset: number;
  type: number;
  hidden: boolean;
} {
  const offset = readU32(data, 0);
  const hidden = ((data[4] ?? 0) & 0x03) !== 0; // hsState
  const type = data[5] ?? 0; // dt, the sheet type
  const name = readShortString(data, 6);
  return { name, offset, type, hidden };
}

/** The size of the columns and the rows a sheet says nothing about. */
type SheetDefaults = Partial<
  Pick<
    ParsedWorksheet,
    'defaultRowHeightPt' | 'defaultRowHeightCustom' | 'defaultColWidthChars' | 'baseColWidthChars'
  >
>;

/** A worksheet as {@link readSheet} leaves it: its drawings still in its records. */
interface ReadSheet {
  /** The sheet's own records, and the chart substreams nested in it. */
  readonly records: ReadonlyArray<BiffRecord>;
  readonly nested: ReturnType<typeof splitNested>['nested'];
  readonly grid: ParsedWorksheet;
  readonly hyperlinks: Array<SheetHyperlink>;
  readonly comments: Array<SheetComment>;
}

// A worksheet substream → its grid. Only value-bearing records are read; the
// column/row count come from the actual cells.
function readSheet(
  wb: Uint8Array,
  view: DataView,
  start: number,
  dxfs: Array<Dxf>,
  cfColor: (icv: number) => string | undefined,
  lose: SheetLoss,
): ReadSheet {
  // The sheet's own records, without the chart substreams nested in it: a
  // chart's records describe the chart, and read as the sheet's its SETUP set
  // our probe x8f's sheet at 18 % on tabloid paper and its cached values
  // became cells.
  const { own: records, nested } = splitNested(readSubstream(wb, view, start));
  const cells: Array<WorksheetCell> = [];
  const merges: Array<MergedRange> = [];
  const columns: Array<ColumnWidth> = [];
  const hyperlinks: Array<SheetHyperlink> = [];
  const rowHeights: Array<RowHeight> = [];
  const columnStyles: Array<ColumnStyle> = [];
  const rowStyles: Array<RowStyle> = [];
  let frozen = false; // Window2 freeze flag — Pane x/y are counts only when set.
  let showGrid = true; // Window2 fDspGrid — the window draws the gridlines.
  let rightToLeft = false; // Window2 fRightToLeft — column A at the right.
  let paneSplit: { cols: number; rows: number } | undefined;
  const defaults: { -readonly [K in keyof SheetDefaults]: SheetDefaults[K] } = {};
  let maxRow = -1;
  let maxColumn = -1;
  const add = (cell: WorksheetCell): void => {
    if (cells.length >= MAX_CELLS) return;
    cells.push(cell);
    if (cell.row > maxRow) maxRow = cell.row;
    if (cell.column > maxColumn) maxColumn = cell.column;
  };

  for (let i = 0; i < records.length; i++) {
    const rec = records[i]!;
    const d = rec.data;
    switch (rec.type) {
      case REC.NUMBER:
        add(numCell(readU16(d, 0), readU16(d, 2), readU16(d, 4), String(readF64(d, 6))));
        break;
      case REC.RK:
        add(numCell(readU16(d, 0), readU16(d, 2), readU16(d, 4), String(decodeRk(readU32(d, 6)))));
        break;
      case REC.MULRK: {
        const row = readU16(d, 0);
        const colFirst = readU16(d, 2);
        const count = Math.floor((d.length - 6) / 6);
        for (let k = 0; k < count; k++) {
          const ixfe = readU16(d, 4 + k * 6);
          const rk = readU32(d, 4 + k * 6 + 2);
          add(numCell(row, colFirst + k, ixfe, String(decodeRk(rk))));
        }
        break;
      }
      case REC.BLANK:
        // An empty cell still has its borders and its ground: a form is drawn
        // with little else (15556.xls has 63 of these and 354 runs of them).
        if (d.length >= 6) add(numCell(readU16(d, 0), readU16(d, 2), readU16(d, 4), ''));
        break;
      case REC.MULBLANK: {
        const count = Math.floor((d.length - 6) / 2);
        for (let k = 0; k < count; k++) {
          add(numCell(readU16(d, 0), readU16(d, 2) + k, readU16(d, 4 + k * 2), ''));
        }
        break;
      }
      case REC.LABELSST: {
        const isst = readU32(d, 6);
        add({
          column: readU16(d, 2),
          row: readU16(d, 0),
          type: 's',
          rawValue: String(isst),
          styleIndex: readU16(d, 4),
        });
        break;
      }
      case REC.LABEL:
      case REC.RSTRING:
        add(strCell(readU16(d, 0), readU16(d, 2), readU16(d, 4), readXlString(d, 6)));
        break;
      case REC.BOOLERR: {
        const row = readU16(d, 0);
        const col = readU16(d, 2);
        const styleIndex = readU16(d, 4);
        const val = d[6] ?? 0;
        const isErr = (d[7] ?? 0) !== 0;
        add(
          isErr
            ? { column: col, row, type: 'e', rawValue: errorText(val), styleIndex }
            : { column: col, row, type: 'b', rawValue: val ? '1' : '0', styleIndex },
        );
        break;
      }
      case REC.FORMULA: {
        const cell = formulaCell(d, records[i + 1]);
        if (cell) add(cell);
        break;
      }
      case REC.MERGECELLS: {
        const cmcs = readU16(d, 0);
        for (let k = 0; k < cmcs; k++) {
          const o = 2 + k * 8;
          if (o + 8 > d.length) break;
          merges.push({
            startRow: readU16(d, o),
            endRow: readU16(d, o + 2),
            startColumn: readU16(d, o + 4),
            endColumn: readU16(d, o + 6),
          });
        }
        break;
      }
      case REC.COLINFO: {
        const colFirst = readU16(d, 0);
        const colLast = readU16(d, 2);
        const widthChars = readU16(d, 4) / 256; // §coldx: 1/256 of a character
        const hidden = d.length >= 10 && (readU16(d, 8) & 0x01) !== 0; // fHidden
        // §2.4.53 ixfe — the format of a cell the column has no record for.
        const styleIndex = d.length >= 8 ? readU16(d, 6) : DEFAULT_CELL_XF;
        if (styleIndex !== DEFAULT_CELL_XF && styleIndex !== 0) {
          columnStyles.push({ min: colFirst + 1, max: colLast + 1, styleIndex });
        }
        columns.push({
          min: colFirst + 1,
          max: colLast + 1,
          widthChars,
          ...(hidden ? { hidden } : {}),
        });
        break;
      }
      case REC.DEFCOLWIDTH:
        // §2.4.89 — how many characters a column of the default width holds.
        if (readU16(d, 0) > 0) defaults.baseColWidthChars = readU16(d, 0);
        break;
      case REC.DXGCOL:
        // §2.4.98 — or that width itself, where the author has set one.
        if (readU16(d, 0) > 0) defaults.defaultColWidthChars = readU16(d, 0) / 256;
        break;
      case REC.DEFAULTROWHEIGHT:
        // §2.4.87 — the height of every row without a record, whether the author
        // set it (fUnsynced) or it is the font's. With empty rows hidden (fDyZero)
        // it is the one a row would take when shown again, and is left out.
        if (d.length >= 4 && (readU16(d, 0) & 0x02) === 0 && readU16(d, 2) > 0) {
          defaults.defaultRowHeightPt = readU16(d, 2) / 20;
          if ((readU16(d, 0) & 0x01) !== 0) defaults.defaultRowHeightCustom = true;
        }
        break;
      case REC.ROW: {
        // §2.4.221 Row: miyRw (low 15 bits) is the height in twips; option-flag bit
        // 0x40 (fUnsynced) marks a row whose height was set, not auto-fit, and 0x20
        // (fDyZero) a hidden one, which is not printed. A row of the sheet's
        // default height is not recorded, one its words have made taller is: a
        // drawing below it is anchored past that height.
        if (d.length >= 16 && (readU16(d, 12) & 0x80) !== 0 && rowStyles.length < MAX_ROW_HEIGHTS) {
          // fGhostDirty — the row has a format of its own, for the same cells.
          rowStyles.push({ row: readU16(d, 0), styleIndex: readU16(d, 14) & 0x0fff });
        }
        if (d.length >= 14 && rowHeights.length < MAX_ROW_HEIGHTS) {
          const customHeight = (readU16(d, 12) & 0x40) !== 0;
          const hidden = (readU16(d, 12) & 0x20) !== 0;
          const heightPt = (readU16(d, 6) & 0x7fff) / 20;
          const usual = defaults.defaultRowHeightPt ?? heightPt;
          if (customHeight || hidden || heightPt !== usual) {
            rowHeights.push({
              row: readU16(d, 0),
              heightPt,
              customHeight,
              ...(hidden ? { hidden } : {}),
            });
          }
        }
        break;
      }
      case REC.WINDOW2:
        // §2.4.348 Window2: option-flag bit 0x08 (fFrozen) — the Pane x/y are pane
        // counts (not split positions) only when it is set.
        // Bit 0x02 (fDspGrid) is whether the window draws the gridlines, and
        // 0x40 (fRightToLeft) whether the sheet reads from the right.
        if (d.length >= 2) {
          frozen = (readU16(d, 0) & 0x08) !== 0;
          showGrid = (readU16(d, 0) & 0x02) !== 0;
          rightToLeft = (readU16(d, 0) & 0x40) !== 0;
        }
        break;
      case REC.PANE:
        // §2.4.184 Pane: x = columns, y = rows to the left/above the split.
        if (d.length >= 4) paneSplit = { cols: readU16(d, 0), rows: readU16(d, 2) };
        break;
      case REC.HLINK: {
        const link = parseHlink(d);
        if (link) hyperlinks.push(link);
        break;
      }
    }
  }

  const dataValidations = parseDataValidations(records);
  const conditionalFormats = [
    ...parseConditionalFormats(records, dxfs, cfColor),
    ...parseConditionalFormats12(records, cfColor),
  ];
  loseUnreadRules(records, conditionalFormats, lose);
  // A frozen pane only when Window2 set fFrozen and the Pane split is non-zero.
  const pane: SheetPane | undefined =
    frozen && paneSplit && (paneSplit.rows > 0 || paneSplit.cols > 0)
      ? { frozenRows: paneSplit.rows, frozenCols: paneSplit.cols }
      : undefined;
  const grid: ParsedWorksheet = {
    cells,
    maxRow,
    maxColumn,
    columns,
    merges,
    rowHeights,
    ...(columnStyles.length > 0 ? { columnStyles } : {}),
    ...(rowStyles.length > 0 ? { rowStyles } : {}),
    ...defaults,
    ...parsePrintModel(records),
    ...(dataValidations.length > 0 ? { dataValidations } : {}),
    ...(conditionalFormats.length > 0 ? { conditionalFormats } : {}),
    ...(pane ? { pane } : {}),
    ...(showGrid ? {} : { showGridLines: false }),
    ...(rightToLeft ? { rightToLeft: true } : {}),
  };
  return { records, nested, grid, hyperlinks, comments: parseComments(records) };
}

/** What the drawings of every sheet are read with, and into. */
interface DrawingContext {
  readonly blips: ReadonlyArray<Uint8Array | undefined>;
  readonly defaults: DrawingDefaults;
  readonly resources: ResourceStore;
  readonly sharedStrings: ReadonlyArray<string>;
  readonly chartData: Map<string, Chart>;
  readonly chartHost: BiffChartHost;
  /** The workbook's fonts, as its Font records are numbered. */
  readonly fonts: ReadonlyArray<XlsxFont | undefined>;
  /** The width of a digit of the workbook's Normal font, in twips. */
  readonly unitTwips: number;
}

/** Says what of a sheet does not come through. */
type SheetLoss = (severity: LossSeverity, feature: Feature, detail: string) => void;

// A sheet's drawings: its pictures, its charts and its shapes, from its
// MSODrawing (Escher), which references the workbook's BLIP store.
function readDrawings(
  { records, nested, grid }: ReadSheet,
  {
    blips,
    defaults,
    resources,
    sharedStrings,
    chartData,
    chartHost,
    fonts,
    unitTwips,
  }: DrawingContext,
  lose: SheetLoss,
): {
  images: Array<SheetImageRef>;
  charts: Array<SheetChartRef>;
  shapes: Array<ShapeBlock>;
  shapeOrder: Array<number>;
} {
  const parts = [...drawingParts(records)];
  const drawing = concatBytes(parts.map((p) => p.data));
  if (!isWholeDrawing(drawing)) {
    lose('dropped', FEATURES.shapes, 'the drawing breaks off: what stood after that is not drawn');
  }
  // Drawings are placed on the sheet's OWN grid: a cell anchor means nothing
  // without the column widths and row heights it counts.
  const tracks = sheetTracks(grid, unitTwips);
  const all = parseSheetShapes(drawing, tracks.rectOf, defaults);
  const texts = gatherTextObjects(records);
  const kinds = records.flatMap((r) => (r.type === REC.OBJ ? [objectKind(r.data)] : []));
  // The sheet's texts and its objects follow the shapes that hold them, in the
  // shapes' order, the hidden ones' and the groups' among them.
  const drawn = all
    .map((shape) => ({
      shape,
      words: shape.hasText ? texts.shift() : undefined,
      kind: shape.hasObject ? kinds.shift() : undefined,
    }))
    .filter(({ shape }) => shape.isGroup !== true);

  // Embedded charts: a nested chart substream (BOF dt=0x20 … EOF) is plotted from
  // the sheet's own cells (XLS-6).
  const charts: Array<SheetChartRef> = [];
  const chartHosts = new Set<EscherShape>();
  for (const { records: sub, at: chartAt } of nested) {
    if (readU16(sub[0]!.data, 2) !== 0x0020) continue;
    // The chart's host shape is the container written just before its
    // substream: its anchor places the chart, and its place among the
    // drawing's containers is when Excel paints it. Placed nowhere, x8f's
    // chart was set 360 × 240 pt wherever the flow reached.
    const before = parts.reduce((n, p) => (p.at < chartAt ? n + p.data.length : n), 0);
    const host = drawn.filter((d) => d.shape.offset < before).at(-1)?.shape;
    if (host) chartHosts.add(host);
    if (host?.hidden === true) continue;
    const chart = parseBiffChart(sub, grid, sharedStrings, chartHost);
    if (!chart) {
      lose('dropped', FEATURES.charts, 'a chart without a series that can be read is not drawn');
      continue;
    }
    loseChartDrawings(sub, lose);
    const path = `xls-chart-${chartData.size}`;
    chartData.set(path, chart);
    const box = host?.rect;
    const cells = box && tracks.cellsOf(box, host.anchor);
    charts.push({
      chartPartPath: path,
      widthPt: box ? Math.max(1, box.w) : 360,
      heightPt: box ? Math.max(1, box.h) : 240,
      ...(box ? { xPt: box.x, yPt: box.y, ...(cells ? { anchor: cells } : {}) } : {}),
      ...(host ? { order: host.order } : {}),
    });
  }

  // The pictures and the other shapes. A chart's host draws nothing of its own:
  // the chart stands in it. And a shape that says it is hidden draws nothing at
  // all: a cell's note is one until it is pointed at. A sheet's drawings are
  // painted in the order its MSODrawing writes their containers, whatever their
  // kind: Excel for Mac paints the BIFF8 it saves from our probe x8f shape,
  // picture, shape, picture, chart, as it paints the xlsx, where we painted every
  // picture under every shape.
  const images: Array<SheetImageRef> = [];
  const shapes: Array<ShapeBlock> = [];
  const shapeOrder: Array<number> = [];
  for (const { shape, words, kind } of drawn) {
    if (shape.hidden === true || chartHosts.has(shape)) continue;
    if (!shape.rect && isDrawn(shape)) {
      lose(
        'degraded',
        FEATURES.shapes,
        'a drawing without a place of its own stands in the corner',
      );
    }
    if (shape.blipIndex !== undefined) {
      const bytes = blips[shape.blipIndex - 1];
      if (bytes) images.push(pictureOf(shape, resources.put(bytes)));
      if (bytes && shape.isCropped)
        lose('degraded', FEATURES.images, 'a cropped picture is shown whole');
      if (!bytes)
        lose('dropped', FEATURES.images, 'a picture whose image cannot be read is not drawn');
      continue;
    }
    const control = kind === undefined ? undefined : CONTROL_KINDS.get(kind);
    if (control !== undefined) {
      if (words?.text) lose('degraded', FEATURES.shapes, `${control} is drawn as its words`);
      else lose('dropped', FEATURES.shapes, `${control} is not drawn`);
    }
    if (shape.unreadPath) {
      const instead = isDrawn(shape)
        ? (['degraded', 'drawn as a box'] as const)
        : (['dropped', 'not drawn'] as const);
      lose(instead[0], FEATURES.shapes, `a freeform whose path cannot be read is ${instead[1]}`);
    }
    if (!isDrawn(shape)) continue;
    const picture = shape.fillPicture && blips[shape.fillPicture.blipIndex - 1];
    const isPicture = picture && PICTURE_FILLS.has(shape.fillPicture.type);
    if (shape.fillPicture && !isPicture)
      lose('degraded', FEATURES.shapes, 'a ground with a pattern is drawn in one colour');
    const fill: ShapeFill = isPicture
      ? {
          kind: 'picture',
          imageResource: resources.put(picture),
          ...(shape.fillPicture.type === FILL_TEXTURE ? { tiled: true } : {}),
        }
      : shapeFillOf(shape.paint);
    // A form's control is drawn by Excel: its shape only holds the room of it.
    const paint =
      control === undefined && shape.shapeType !== HOST_CONTROL
        ? { fill, ...(shape.paint.line ? { line: shapeLineOf(shape.paint.line) } : {}) }
        : { fill: { kind: 'none' as const } };
    const text = words?.text ? shapeWords(words, shape.textBox, fonts) : undefined;
    shapes.push(shapeBlockOf(shape, text, paint));
    shapeOrder.push(shape.order);
  }
  return { images, charts, shapes, shapeOrder };
}

// Whether a shape has anything to draw. Type 0 is no preset: a freeform, which is
// what its path draws. Excel for Mac writes every path of our probe cg1 so.
function isDrawn(shape: EscherShape): boolean {
  return (
    shape.shapeType !== 0 ||
    shape.path !== undefined ||
    shape.hasText ||
    shape.blipIndex !== undefined
  );
}

// §2.5.143 FtCmo — the kind of object an Obj record is for, which its first part
// says: the part's type and length, then the object's.
function objectKind(obj: Uint8Array): number | undefined {
  return obj.length >= 6 && readU16(obj, 0) === 0x0015 ? readU16(obj, 4) : undefined;
}

// …the kinds of it that are a form's controls, which a shape only holds the room of.
const CONTROL_KINDS: ReadonlyMap<number, string> = new Map([
  [0x07, 'a button'],
  [0x0b, 'a check box'],
  [0x0c, 'a radio button'],
  [0x0d, 'an edit box'],
  [0x0e, 'a label'],
  [0x10, 'a spin control'],
  [0x11, 'a scroll bar'],
  [0x12, 'a list'],
  [0x13, 'a group box'],
  [0x14, 'a drop-down list'],
]);

// What has been drawn into a chart, by its author's hand, is not read.
function loseChartDrawings(records: ReadonlyArray<BiffRecord>, lose: SheetLoss): void {
  const drawing = concatBytes([...drawingParts(records)].map((p) => p.data));
  const nowhere = { x: 0, y: 0, w: 0, h: 0 };
  const count = parseSheetShapes(drawing, () => nowhere).filter(
    (s) => s.isGroup !== true && s.hidden !== true && isDrawn(s),
  ).length;
  if (count > 0) {
    lose('dropped', FEATURES.shapes, `${count} drawing(s) inside a chart are not drawn`);
  }
}

// HLink flags (the hlink object's hlinkFlags, [MS-OSHARED] §2.3.7.1).
const HLINK_HAS_MONIKER = 0x00000001;
const HLINK_HAS_DISPLAY_NAME = 0x00000010;
const HLINK_HAS_FRAME_NAME = 0x00000080;
const HLINK_MONIKER_AS_STR = 0x00000100;
// URLMoniker CLSID {79EAC9E0-BAF9-11CE-8C82-00AA004BA90B} as on-disk LE bytes.
const URL_MONIKER_CLSID: ReadonlyArray<number> = [
  0xe0, 0xc9, 0xea, 0x79, 0xf9, 0xba, 0xce, 0x11, 0x8c, 0x82, 0x00, 0xaa, 0x00, 0x4b, 0xa9, 0x0b,
];

// An HLink record (§2.4.140) → a resolved cell/range hyperlink, but only for an
// external URL: a Ref8U range, the StdHlink CLSID, then a Hyperlink Object whose
// moniker is a URLMoniker (the common web-link case). In-workbook location links
// and file/UNC monikers carry no URL and are skipped (missing, never wrong).
function parseHlink(d: Uint8Array): SheetHyperlink | undefined {
  if (d.length < 32) return undefined;
  const ref: MergedRange = {
    startRow: readU16(d, 0),
    endRow: readU16(d, 2),
    startColumn: readU16(d, 4),
    endColumn: readU16(d, 6),
  };
  // ref8 (8) + hlinkClsid (16) → the hlink object at offset 24.
  if (readU32(d, 24) !== 2) return undefined; // streamVersion MUST be 2
  const flags = readU32(d, 28);
  let off = 32;
  if (flags & HLINK_HAS_DISPLAY_NAME) off = skipHlinkString(d, off);
  if (flags & HLINK_HAS_FRAME_NAME) off = skipHlinkString(d, off);
  if ((flags & HLINK_HAS_MONIKER) === 0) return undefined; // location-only link
  if (flags & HLINK_MONIKER_AS_STR) {
    // Moniker stored as a string (relative/UNC path) — keep only an absolute URL.
    const s = readHlinkString(d, off);
    return s && isAbsoluteUrl(s.value) ? { ref, url: s.value } : undefined;
  }
  // oleMoniker: a 16-byte CLSID then the moniker data.
  if (off + 16 > d.length || !clsidEquals(d, off, URL_MONIKER_CLSID)) return undefined;
  const url = readUrlMonikerUrl(d, off + 16);
  return url ? { ref, url } : undefined;
}

// A HyperlinkString (§2.3.7.9): a u32 character count (including the terminating
// NUL) then that many UTF-16LE chars. Returns the string (NUL stripped) + offset.
function readHlinkString(d: Uint8Array, off: number): { value: string; next: number } | undefined {
  if (off + 4 > d.length) return undefined;
  const bytes = readU32(d, off) * 2;
  const start = off + 4;
  if (start + bytes > d.length) return undefined;
  return { value: stripNul(decodeUtf16Le(d, start, bytes)), next: start + bytes };
}
function skipHlinkString(d: Uint8Array, off: number): number {
  return readHlinkString(d, off)?.next ?? d.length; // a bad length aborts the walk
}

// A URLMoniker's data (§2.3.7.6): a u32 byte length then a NUL-terminated UTF-16LE
// URL. The NUL bounds the URL, so the optional trailing serial-GUID tail is ignored.
function readUrlMonikerUrl(d: Uint8Array, off: number): string | undefined {
  if (off + 4 > d.length) return undefined;
  let s = '';
  for (let i = off + 4; i + 1 < d.length; i += 2) {
    const c = d[i]! | (d[i + 1]! << 8);
    if (c === 0) break;
    s += String.fromCharCode(c);
  }
  return s.length > 0 ? s : undefined;
}

function decodeUtf16Le(d: Uint8Array, off: number, bytes: number): string {
  let s = '';
  for (let i = 0; i + 1 < bytes; i += 2) {
    s += String.fromCharCode(d[off + i]! | (d[off + i + 1]! << 8));
  }
  return s;
}
function stripNul(s: string): string {
  for (let i = 0; i < s.length; i++) if (s.charCodeAt(i) === 0) return s.slice(0, i);
  return s;
}
function isAbsoluteUrl(s: string): boolean {
  return /^[a-z][a-z0-9+.-]*:\/\//i.test(s);
}
function clsidEquals(d: Uint8Array, off: number, clsid: ReadonlyArray<number>): boolean {
  for (let i = 0; i < 16; i++) if (d[off + i] !== clsid[i]) return false;
  return true;
}

// The sheet's print model (XLS-9): the page-setup, print-option, margin,
// header/footer and manual-page-break records scattered through the worksheet
// substream → the same grid fields the OOXML `.xlsx` path fills, so the existing
// print/pagination model renders a legacy workbook identically. Each record is
// optional; an absent one leaves its field undefined (the projection's defaults).
function parsePrintModel(records: ReadonlyArray<BiffRecord>): {
  pageSetup?: XlsxPageSetup;
  fitToPage?: boolean;
  printOptions?: XlsxPrintOptions;
  pageMargins?: XlsxPageMargins;
  headerFooter?: HeaderFooter;
  rowBreaks?: Array<number>;
  colBreaks?: Array<number>;
} {
  let paperSize: number | undefined;
  let orientation: 'portrait' | 'landscape' | undefined;
  let scale: number | undefined;
  let fitToWidth: number | undefined;
  let fitToHeight: number | undefined;
  let fitToPage: boolean | undefined;
  let gridLines: boolean | undefined;
  let horizontalCentered: boolean | undefined;
  let verticalCentered: boolean | undefined;
  let left: number | undefined;
  let right: number | undefined;
  let top: number | undefined;
  let bottom: number | undefined;
  let headerMargin: number | undefined;
  let footerMargin: number | undefined;
  let oddHeader: string | undefined;
  let oddFooter: string | undefined;
  let rowBreaks: Array<number> | undefined;
  let colBreaks: Array<number> | undefined;

  for (const r of records) {
    const d = r.data;
    switch (r.type) {
      case REC.SETUP: {
        if (d.length < 12) break;
        // grbit: fNoPls 0x04 ⇒ paper/scale/orientation undefined; fNoOrient 0x40 ⇒
        // orientation undefined; fPortrait 0x02 ⇒ portrait, else landscape.
        const grbit = readU16(d, 10);
        if ((grbit & 0x0004) === 0 && (grbit & 0x0040) === 0) {
          orientation = (grbit & 0x0002) !== 0 ? 'portrait' : 'landscape';
        }
        const sc = readU16(d, 2);
        if (sc >= 10 && sc <= 400) scale = sc;
        const ps = readU16(d, 0);
        if ((grbit & 0x0004) === 0 && ps > 0) paperSize = ps;
        fitToWidth = readU16(d, 6);
        fitToHeight = readU16(d, 8);
        if (d.length >= 32) {
          headerMargin = readF64(d, 16); // numHdr (inches)
          footerMargin = readF64(d, 24); // numFtr (inches)
        }
        break;
      }
      case REC.WSBOOL:
        if (d.length >= 2) fitToPage = (readU16(d, 0) & 0x0100) !== 0; // fFitToPage
        break;
      case REC.PRINTGRIDLINES:
        if (d.length >= 2) gridLines = (readU16(d, 0) & 0x0001) !== 0;
        break;
      case REC.HCENTER:
        if (d.length >= 2) horizontalCentered = readU16(d, 0) !== 0;
        break;
      case REC.VCENTER:
        if (d.length >= 2) verticalCentered = readU16(d, 0) !== 0;
        break;
      case REC.LEFTMARGIN:
        if (d.length >= 8) left = readF64(d, 0);
        break;
      case REC.RIGHTMARGIN:
        if (d.length >= 8) right = readF64(d, 0);
        break;
      case REC.TOPMARGIN:
        if (d.length >= 8) top = readF64(d, 0);
        break;
      case REC.BOTTOMMARGIN:
        if (d.length >= 8) bottom = readF64(d, 0);
        break;
      case REC.HEADER: {
        const s = readXlString(d, 0); // empty record ⇒ '' ⇒ no header
        if (s.length > 0) oddHeader = s;
        break;
      }
      case REC.FOOTER: {
        const s = readXlString(d, 0);
        if (s.length > 0) oddFooter = s;
        break;
      }
      case REC.HPAGEBREAK:
        rowBreaks = parseBreaks(d);
        break;
      case REC.VPAGEBREAK:
        colBreaks = parseBreaks(d);
        break;
    }
  }

  const pageSetup: XlsxPageSetup = {
    ...(paperSize !== undefined ? { paperSize } : {}),
    ...(orientation !== undefined ? { orientation } : {}),
    ...(scale !== undefined ? { scale } : {}),
    ...(fitToWidth !== undefined ? { fitToWidth } : {}),
    ...(fitToHeight !== undefined ? { fitToHeight } : {}),
  };
  const printOptions: XlsxPrintOptions = {
    ...(gridLines !== undefined ? { gridLines } : {}),
    ...(horizontalCentered !== undefined ? { horizontalCentered } : {}),
    ...(verticalCentered !== undefined ? { verticalCentered } : {}),
  };
  const pageMargins: XlsxPageMargins | undefined =
    left !== undefined && right !== undefined && top !== undefined && bottom !== undefined
      ? {
          leftInches: left,
          rightInches: right,
          topInches: top,
          bottomInches: bottom,
          ...(headerMargin !== undefined ? { headerInches: headerMargin } : {}),
          ...(footerMargin !== undefined ? { footerInches: footerMargin } : {}),
        }
      : undefined;
  const headerFooter: HeaderFooter = {
    ...(oddHeader !== undefined ? { oddHeader } : {}),
    ...(oddFooter !== undefined ? { oddFooter } : {}),
  };

  return {
    ...(Object.keys(pageSetup).length > 0 ? { pageSetup } : {}),
    ...(fitToPage !== undefined ? { fitToPage } : {}),
    ...(Object.keys(printOptions).length > 0 ? { printOptions } : {}),
    ...(pageMargins ? { pageMargins } : {}),
    ...(Object.keys(headerFooter).length > 0 ? { headerFooter } : {}),
    ...(rowBreaks && rowBreaks.length > 0 ? { rowBreaks } : {}),
    ...(colBreaks && colBreaks.length > 0 ? { colBreaks } : {}),
  };
}

// A page-break record (HPageBreak/VPageBreak): a u16 count then that many 6-byte
// entries whose first u16 is the row (or column) that begins the next page.
function parseBreaks(d: Uint8Array): Array<number> {
  const count = readU16(d, 0);
  const out: Array<number> = [];
  for (let k = 0; k < count && 2 + k * 6 + 2 <= d.length; k++) out.push(readU16(d, 2 + k * 6));
  return out;
}

// === Defined names (Lbl records) — XLS-10 ====================================

// The built-in name ids the reader models — the print-model names that the
// projection resolves (others, e.g. _FilterDatabase, carry no render meaning and
// are skipped). The reserved _xlnm. prefix matches the OOXML reader's names.
const BUILTIN_NAMES: ReadonlyMap<number, string> = new Map([
  [0x06, '_xlnm.Print_Area'],
  [0x07, '_xlnm.Print_Titles'],
]);

// One area extracted from a name's parsed formula, 0-based inclusive.
interface NameArea {
  r0: number;
  r1: number;
  c0: number;
  c1: number;
}

// The workbook's Lbl (defined-name) records → DefinedName[] in the same shape the
// OOXML reader produces, so the projection resolves print areas / titles (and the
// writer round-trips named ranges) identically.
function buildDefinedNames(
  lblRecords: ReadonlyArray<Uint8Array>,
  sheetOfTab: ReadonlyArray<number>,
): Array<DefinedName> {
  // A Lbl's 1-based itab counts every BoundSheet8; localSheetId counts the
  // sheets SheetDoc.sheets holds (worksheets and chart sheets): each tab's
  // place there, or -1 where it holds none.
  const wsIndex = sheetOfTab.map((i) => (i < 0 ? undefined : i));

  const out: Array<DefinedName> = [];
  for (const d of lblRecords) {
    const dn = parseLbl(d, wsIndex);
    if (dn) out.push(dn);
  }
  return out;
}

// One Lbl record (§2.4.150) → a DefinedName, or undefined when it is an unmodelled
// built-in, an unparseable formula, or scoped to a non-worksheet (missing, never
// wrong). Layout: grbit(2) chKey(1) cch(1) cce(2) reserved(2) itab(2) reserved(4)
// then the Name (XLUnicodeStringNoCch: flags(1) + chars) then the rgce formula.
function parseLbl(
  d: Uint8Array,
  wsIndex: ReadonlyArray<number | undefined>,
): DefinedName | undefined {
  if (d.length < 15) return undefined;
  const grbit = readU16(d, 0);
  const builtin = (grbit & 0x0020) !== 0; // fBuiltin
  const cch = d[3]!;
  const cce = readU16(d, 4);
  const itab = readU16(d, 8);
  const nameFlags = d[14]!; // XLUnicodeStringNoCch flags (fHighByte = bit 0)
  const highByte = (nameFlags & 0x01) !== 0;
  const nameBytes = cch * (highByte ? 2 : 1);

  let name: string;
  if (builtin) {
    const id = highByte ? readU16(d, 15) : (d[15] ?? 0xff); // the single built-in id char
    const mapped = BUILTIN_NAMES.get(id);
    if (mapped === undefined) return undefined;
    name = mapped;
  } else {
    name = decodeChars(d, 15, cch, highByte);
    if (name.length === 0) return undefined;
  }

  const rgceOff = 15 + nameBytes;
  const value = formatNameValue(d.subarray(rgceOff, Math.min(d.length, rgceOff + cce)));
  if (value === undefined) return undefined; // unparseable formula → skip

  if (itab > 0) {
    const localSheetId = wsIndex[itab - 1];
    if (localSheetId === undefined) return undefined; // scoped to a non-worksheet
    return { name, value, localSheetId };
  }
  return { name, value };
}

// A name's NameParsedFormula (Rgce) → an A1-style value string (the form the
// OOXML defined-name resolver parses). Walks the ptg stream collecting the cell
// ranges it references; any unrecognized ptg aborts the walk so a name resolves
// to its ranges or to nothing — never to a wrong range.
function formatNameValue(rgce: Uint8Array): string | undefined {
  const areas = extractNameAreas(rgce);
  return areas ? areas.map(formatArea).join(',') : undefined;
}

function extractNameAreas(rgce: Uint8Array): Array<NameArea> | undefined {
  const areas: Array<NameArea> = [];
  let off = 0;
  while (off < rgce.length) {
    const ptg = rgce[off]!;
    const base = ptg & 0x1f;
    // Operand ptgs carry a class in bits 5–6 (ptg ≥ 0x20); operators are < 0x20.
    if (ptg >= 0x20 && base === 0x05) {
      // PtgArea (2-D): an 8-byte RgceArea.
      if (off + 9 > rgce.length) return undefined;
      areas.push(readArea(rgce, off + 1));
      off += 9;
    } else if (ptg >= 0x20 && base === 0x1b) {
      // PtgArea3d: a 2-byte ixti then the 8-byte area.
      if (off + 11 > rgce.length) return undefined;
      areas.push(readArea(rgce, off + 3));
      off += 11;
    } else if (ptg >= 0x20 && base === 0x04) {
      // PtgRef (single cell): a 4-byte RgceLoc.
      if (off + 5 > rgce.length) return undefined;
      areas.push(readCell(rgce, off + 1));
      off += 5;
    } else if (ptg >= 0x20 && base === 0x1a) {
      // PtgRef3d: ixti then the 4-byte loc.
      if (off + 7 > rgce.length) return undefined;
      areas.push(readCell(rgce, off + 3));
      off += 7;
    } else if (ptg >= 0x20 && base === 0x09) {
      off += 3; // PtgMemFunc: ptg + cce; the subexpression follows inline
    } else if (ptg >= 0x20 && base === 0x06) {
      off += 7; // PtgMemArea: ptg + reserved(4) + cce; subexpression inline
    } else if (ptg === 0x10 || ptg === 0x0f || ptg === 0x11 || ptg === 0x15) {
      off += 1; // tUnion (,) / tIsect (space) / tRange (:) / tParen
    } else {
      return undefined; // an unmodelled ptg — abort rather than risk a wrong range
    }
  }
  return areas.length > 0 ? areas : undefined;
}

function readArea(d: Uint8Array, off: number): NameArea {
  return {
    r0: readU16(d, off),
    r1: readU16(d, off + 2),
    c0: readU16(d, off + 4) & 0x3fff,
    c1: readU16(d, off + 6) & 0x3fff,
  };
}
function readCell(d: Uint8Array, off: number): NameArea {
  const r = readU16(d, off);
  const c = readU16(d, off + 2) & 0x3fff;
  return { r0: r, r1: r, c0: c, c1: c };
}

// An area → an A1 token: a whole-row band (full column span) is "r0:r1", a
// whole-column band is "cA:cB", a single cell is "A1", else "A1:B2".
function formatArea(a: NameArea): string {
  const fullWidth = a.c0 === 0 && a.c1 >= 0xff; // repeat-rows band
  const fullHeight = a.r0 === 0 && a.r1 >= 0xffff; // repeat-columns band
  if (fullWidth && !fullHeight) return `${a.r0 + 1}:${a.r1 + 1}`;
  if (fullHeight && !fullWidth) return `${colLetters(a.c0)}:${colLetters(a.c1)}`;
  const tl = `${colLetters(a.c0)}${a.r0 + 1}`;
  return a.r0 === a.r1 && a.c0 === a.c1 ? tl : `${tl}:${colLetters(a.c1)}${a.r1 + 1}`;
}
function colLetters(c: number): string {
  let n = c + 1;
  let s = '';
  while (n > 0) {
    n--;
    s = String.fromCharCode(65 + (n % 26)) + s;
    n = Math.floor(n / 26);
  }
  return s;
}

// === Data validation (DV records) — XLS-12 ===================================

// valType (DV flags bits 0–3) → the validation type; typOperator (bits 20–23) →
// the comparison operator (meaningful only for the value-range types).
const DV_TYPES: ReadonlyArray<DataValidationType> = [
  'none',
  'whole',
  'decimal',
  'list',
  'date',
  'time',
  'textLength',
  'custom',
];
const DV_OPERATORS: ReadonlyArray<string> = [
  'between',
  'notBetween',
  'equal',
  'notEqual',
  'greaterThan',
  'lessThan',
  'greaterThanOrEqual',
  'lessThanOrEqual',
];
const DV_OPERATOR_TYPES = new Set<DataValidationType>([
  'whole',
  'decimal',
  'date',
  'time',
  'textLength',
]);

// The sheet's DV records → DataValidation[] in the same shape the OOXML reader
// builds, so a `list` rule paints the projection's in-cell dropdown affordance.
function parseDataValidations(records: ReadonlyArray<BiffRecord>): Array<DataValidation> {
  const out: Array<DataValidation> = [];
  for (const r of records) {
    if (r.type === REC.DV) {
      const dv = parseDv(r.data);
      if (dv) out.push(dv);
    }
  }
  return out;
}

// One DV record (§2.4.82) → a DataValidation, or undefined when structurally short
// (missing, never wrong). Layout: dwDvFlags(u32), four XLUnicodeStrings
// (promptTitle/errorTitle/prompt/error), two DVParsedFormulas (cce + unused +
// rgce), then a SqRefU (count + Ref8U array).
function parseDv(d: Uint8Array): DataValidation | undefined {
  if (d.length < 4) return undefined;
  const flags = readU32(d, 0);
  const type = DV_TYPES[flags & 0x0f];
  if (type === undefined) return undefined;
  const operator = DV_OPERATORS[(flags >> 20) & 0x0f];

  let off = 4;
  const promptTitle = readXlStringEnd(d, off);
  off = promptTitle.next;
  const errorTitle = readXlStringEnd(d, off);
  off = errorTitle.next;
  const prompt = readXlStringEnd(d, off);
  off = prompt.next;
  const error = readXlStringEnd(d, off);
  off = error.next;

  if (off + 4 > d.length) return undefined;
  const cce1 = readU16(d, off);
  off += 4; // cce1 + unused
  const rgce1 = d.subarray(off, Math.min(d.length, off + cce1));
  off += cce1;
  if (off + 4 > d.length) return undefined;
  const cce2 = readU16(d, off);
  off += 4 + cce2; // skip formula2 (unused for list / most rules)

  if (off + 2 > d.length) return undefined;
  const cref = readU16(d, off);
  off += 2;
  const ranges: Array<MergedRange> = [];
  for (let k = 0; k < cref && off + 8 <= d.length; k++) {
    ranges.push({
      startRow: readU16(d, off),
      endRow: readU16(d, off + 2),
      startColumn: readU16(d, off + 4),
      endColumn: readU16(d, off + 6),
    });
    off += 8;
  }
  if (ranges.length === 0) return undefined;

  const formula1 = type === 'list' ? extractListSource(rgce1) : undefined;
  return {
    type,
    ranges,
    ...(operator !== undefined && DV_OPERATOR_TYPES.has(type) ? { operator } : {}),
    ...((flags & 0x100) !== 0 ? { allowBlank: true } : {}),
    showDropDown: (flags & 0x200) !== 0, // fSuppressCombo (ECMA's inverted sense)
    ...((flags & 0x40000) !== 0 ? { showInputMessage: true } : {}),
    ...((flags & 0x80000) !== 0 ? { showErrorMessage: true } : {}),
    ...(promptTitle.value ? { promptTitle: promptTitle.value } : {}),
    ...(errorTitle.value ? { errorTitle: errorTitle.value } : {}),
    ...(prompt.value ? { prompt: prompt.value } : {}),
    ...(error.value ? { error: error.value } : {}),
    ...(formula1 ? { formula1 } : {}),
  };
}

// A `list` validation's source from rgce1: a PtgStr (0x17) literal "a,b,c", or an
// area reference rendered to A1. Undefined when neither (the dropdown still shows).
function extractListSource(rgce: Uint8Array): string | undefined {
  if (rgce.length >= 3 && rgce[0] === 0x17) {
    const cch = rgce[1]!;
    return `"${decodeChars(rgce, 3, cch, (rgce[2]! & 0x01) !== 0)}"`;
  }
  const areas = extractNameAreas(rgce);
  return areas ? areas.map(formatArea).join(',') : undefined;
}

// An XLUnicodeString that also returns its end offset (readXlString returns only
// the text) — used to walk the DV record's four consecutive strings.
function readXlStringEnd(d: Uint8Array, off: number): { value: string; next: number } {
  if (off + 3 > d.length) return { value: '', next: d.length };
  const cch = readU16(d, off);
  const flags = d[off + 2]!;
  const high = (flags & 0x01) !== 0;
  let p = off + 3;
  if ((flags & 0x08) !== 0) p += 2; // rich-run count
  if ((flags & 0x04) !== 0) p += 4; // phonetic size
  return { value: decodeChars(d, p, cch, high), next: p + cch * (high ? 2 : 1) };
}

// === Conditional formatting (CondFmt + CF) — XLS-13 ==========================

// §2.4.42 CF.ct — a rule that compares the cell's value; the other kind is a formula.
const CF_CELL_IS = 0x01;

// CF.cp (comparison operator) → the model's CfOperator (cellIs only).
const CF_OPERATORS: ReadonlyArray<CfOperator | undefined> = [
  undefined, // 0x00 no comparison
  'between',
  'notBetween',
  'equal',
  'notEqual',
  'greaterThan',
  'lessThan',
  'greaterThanOrEqual',
  'lessThanOrEqual',
];

// DXFN option-flag "block present" bits (POI CFRuleBase): font / align / border /
// pattern / protection, each a fixed size when present.
const DXF_FONT = 0x04000000;
const DXF_ALIGN = 0x08000000;
const DXF_BORDER = 0x10000000;
const DXF_PATTERN = 0x20000000;
const DXF_PROT = 0x40000000;

// A sheet's CondFmt + CF runs → ConditionalFormat[] (classic cellIs rules; the CF12 colorScale/dataBar/iconSet extensions ride a separate record set
// read by parseConditionalFormats12). Each CondFmt (0x1B0) gives the sqref ranges
// and a count of CF (0x1B1) records that follow; each CF appends its dxf to the
// workbook `dxfs` array
// (its index = the rule's dxfId), so the projection resolves the fill exactly as
// the OOXML path does.
function parseConditionalFormats(
  records: ReadonlyArray<BiffRecord>,
  dxfs: Array<Dxf>,
  color: (icv: number) => string | undefined,
): Array<ConditionalFormat> {
  const out: Array<ConditionalFormat> = [];
  for (let i = 0; i < records.length; i++) {
    if (records[i]!.type !== REC.CONDFMT) continue;
    const head = records[i]!.data;
    if (head.length < 14) continue;
    const ccf = readU16(head, 0);
    const cref = readU16(head, 12);
    const ranges: Array<MergedRange> = [];
    for (let k = 0; k < cref && 14 + k * 8 + 8 <= head.length; k++) {
      const o = 14 + k * 8;
      ranges.push({
        startRow: readU16(head, o),
        endRow: readU16(head, o + 2),
        startColumn: readU16(head, o + 4),
        endColumn: readU16(head, o + 6),
      });
    }
    // The next `ccf` records of type CF carry this group's rules.
    const rules: Array<CfRuleCellIs> = [];
    let priority = 1;
    for (let j = i + 1; j <= i + ccf && j < records.length; j++) {
      if (records[j]!.type !== REC.CF) break;
      const rule = parseCfRule(records[j]!.data, dxfs, color, priority++);
      if (rule) rules.push(rule);
    }
    if (ranges.length > 0 && rules.length > 0) out.push({ ranges, rules });
  }
  return out;
}

// What of a sheet's rules is not read: each is a CF or a CF12 record, and what
// they are becomes a rule or is said to be lost.
function loseUnreadRules(
  records: ReadonlyArray<BiffRecord>,
  read: ReadonlyArray<ConditionalFormat>,
  lose: SheetLoss,
): void {
  const held = records.filter((r) => r.type === REC.CF || r.type === REC.CF12).length;
  const unread = held - read.reduce((n, cf) => n + cf.rules.length, 0);
  if (unread > 0) {
    lose(
      'dropped',
      FEATURES.cellFormatting,
      `${unread} conditional format rule(s) are not read: one whose condition or operand is a formula, a top or bottom ten, or a colour of the theme`,
    );
  }
}

// One CF record (§2.4.42) → a cellIs rule. Its dxf (fill/font colour) is appended
// to `dxfs`; the operand formulas are located from the record tail (recLen − cce2
// − cce1) so a miscomputed DXFN size can't corrupt them. A rule whose condition or
// operand is a formula is not read (see loseUnreadRules).
function parseCfRule(
  d: Uint8Array,
  dxfs: Array<Dxf>,
  color: (icv: number) => string | undefined,
  priority: number,
): CfRuleCellIs | undefined {
  if (d.length < 6 || d[0] !== CF_CELL_IS) return undefined;
  const cce1 = readU16(d, 2);
  const cce2 = readU16(d, 4);
  const rgce1Start = d.length - cce2 - cce1;
  if (rgce1Start < 6) return undefined;

  const operator = CF_OPERATORS[d[1]!];
  if (operator === undefined) return undefined;
  const formulas: Array<string> = [];
  const f1 = cfConstant(d.subarray(rgce1Start, d.length - cce2));
  if (f1 === undefined) return undefined;
  formulas.push(f1);
  if (cce2 > 0) {
    const f2 = cfConstant(d.subarray(d.length - cce2));
    if (f2 === undefined) return undefined;
    formulas.push(f2);
  }

  const dxfId = dxfs.length;
  dxfs.push(parseCfDxf(d, rgce1Start, color));
  return { type: 'cellIs', priority, operator, formulas, dxfId };
}

// The CF record's DXFN (offset 6 .. rgce1Start) → a Dxf (fill + font colour). The
// option-flag dword names which fixed-size sub-blocks are present; the colour is
// read only when the block walk lands exactly on rgce1Start (else the DXFN has an
// unmodelled block and the colour is left out — graceful, never wrong).
function parseCfDxf(
  d: Uint8Array,
  rgce1Start: number,
  color: (icv: number) => string | undefined,
): Dxf {
  const dxf: { font?: XlsxFont; fill?: XlsxFill } = {};
  if (rgce1Start < 12) return dxf;
  const options = readU32(d, 6);
  let p = 6 + 6; // past the 6-byte DXFN header (4-byte options + 2-byte word)
  const fontAt = (options & DXF_FONT) !== 0 ? p : -1;
  if (options & DXF_FONT) p += 118; // dxffntd
  if (options & DXF_ALIGN) p += 8; // dxfalc
  if (options & DXF_BORDER) p += 8; // dxfbdr
  const patAt = (options & DXF_PATTERN) !== 0 ? p : -1;
  if (options & DXF_PATTERN) p += 4; // dxfpat
  if (options & DXF_PROT) p += 2; // dxfprot
  if (p !== rgce1Start) return dxf; // an unmodelled DXFN block → leave the colour out

  if (patAt >= 0 && patAt + 4 <= d.length) {
    const pat = readU32(d, patAt);
    const hex = color((pat >> 16) & 0x7f) ?? color((pat >> 23) & 0x7f);
    if (hex) dxf.fill = { patternType: 'solid', fgColorHex: hex }; // fg = the solid colour
  }
  if (fontAt >= 0 && fontAt + 84 <= d.length) {
    const icvFore = readU32(d, fontAt + 80) | 0; // i32; −1 / 32767 / 64 / 65 = auto
    if (icvFore >= 0) {
      const hex = color(icvFore);
      if (hex) dxf.font = { colorHex: hex };
    }
  }
  return dxf;
}

// A CF operand formula (rgce) → a constant's text (PtgInt / PtgNum / PtgStr), or
// undefined for a cell-referencing / unrecognized formula (rendered without text).
function cfConstant(rgce: Uint8Array): string | undefined {
  if (rgce.length < 1) return undefined;
  const ptg = rgce[0]!;
  if (ptg === 0x1e && rgce.length >= 3) return String(readU16(rgce, 1)); // PtgInt
  if (ptg === 0x1f && rgce.length >= 9) return String(readF64(rgce, 1)); // PtgNum
  if (ptg === 0x17 && rgce.length >= 3) {
    return `"${decodeChars(rgce, 3, rgce[1]!, (rgce[2]! & 0x01) !== 0)}"`; // PtgStr
  }
  return undefined;
}

// === Conditional formatting v12 (CondFmt12 + CF12) — XLS-CF12 =================
//
// Excel 2007+ writes its modern, "graphical" conditional formats — colour scales,
// data bars and icon sets, which the classic CF record (cellIs/expression only)
// cannot express — as a future-record block: one CondFmt12 (0x0879) carrying the
// ranges and a rule count, then that many CF12 (0x087A) records. The wire layout is
// MS-XLS §2.4.42/§2.4.43 and Apache POI's CFRule12Record + ColorGradient/DataBar/
// IconMultiState formatting; the substructure offsets were ground-truthed against a
// real Excel-authored sample (POI's ConditionalFormattingSamples.xls — 22 CondFmt12
// / 24 CF12). Only the three graphical types are read here: a CF12 cellIs/expression
// rule is already covered by the classic CF path, and any colour that is theme-
// relative (not a literal sRGB value or a palette index) is left unresolved so the
// rule is skipped rather than rendered with a guessed colour — missing, never wrong.

const FTR_HEADER = 12; // FrtRefHeaderU = rt(2) + grbitFrt(2) + ref8U(8)
const CF12_COLOR_SCALE = 3; // conditionType (MS-XLS §2.4.42 ct)
const CF12_DATA_BAR = 4;
const CF12_ICON_SET = 6;
const CF12_ICON_REVERSED = 0x04; // IconMultiStateFormatting options bit (POI)

// IconSet id (MS-XLS) → the OOXML iconSet name the model + renderer already share.
const CF12_ICON_SETS: ReadonlyArray<string> = [
  '3Arrows',
  '3ArrowsGray',
  '3Flags',
  '3TrafficLights1',
  '3TrafficLights2',
  '3Signs',
  '3Symbols',
  '3Symbols2',
  '4Arrows',
  '4ArrowsGray',
  '4RedToBlack',
  '4Rating',
  '4TrafficLights',
  '5Arrows',
  '5ArrowsGray',
  '5Rating',
  '5Quarters',
];

// CFVO threshold type id (MS-XLS RangeType) → CfvoType; 0 and 6 are unmapped.
const CF12_CFVO_TYPES: ReadonlyArray<CfvoType | undefined> = [
  undefined,
  'num',
  'min',
  'max',
  'percent',
  'percentile',
  undefined,
  'formula',
];

// A moving byte cursor over a record's data — the CF12 substructures are a chain of
// variable-length fields, so an advancing offset reads cleaner than index maths.
interface Cur {
  readonly d: Uint8Array;
  p: number;
}
const u8 = (c: Cur): number => c.d[c.p++] ?? 0;
const u16At = (c: Cur): number => {
  const v = readU16(c.d, c.p);
  c.p += 2;
  return v;
};
const i32At = (c: Cur): number => {
  const v = readU32(c.d, c.p) | 0;
  c.p += 4;
  return v;
};
const f64At = (c: Cur): number => {
  const v = readF64(c.d, c.p);
  c.p += 8;
  return v;
};

// One byte triple → an upper-case 6-hex-digit colour, matching the palette resolver.
function rgbToHex(r: number, g: number, b: number): string {
  return (
    r.toString(16).padStart(2, '0') +
    g.toString(16).padStart(2, '0') +
    b.toString(16).padStart(2, '0')
  ).toUpperCase();
}

// FullColorExt (POI ExtendedColor, 16 bytes): xclrType(4), 4 type-specific bytes
// (palette index / literal R,G,B,A / theme index), numTint(8). Resolves a literal
// sRGB or a palette index; a theme-relative or auto colour returns undefined.
function readExtColor(c: Cur, color: (icv: number) => string | undefined): string | undefined {
  if (c.p + 16 > c.d.length) return undefined;
  const xclrType = i32At(c);
  let hex: string | undefined;
  if (xclrType === 1) {
    hex = color(i32At(c)); // indexed (palette)
  } else if (xclrType === 2) {
    hex = rgbToHex(c.d[c.p] ?? 0, c.d[c.p + 1] ?? 0, c.d[c.p + 2] ?? 0); // literal R,G,B(,A)
    c.p += 4;
  } else {
    c.p += 4; // themed / auto / unset → unresolved
  }
  c.p += 8; // numTint — not applied (a faithful tint needs the resolved base colour)
  return hex;
}

// CFVO / Threshold (POI Threshold): type(1), cce(2), rgce(cce); a literal value(8)
// follows only when there is no formula and the type is not min/max. `trailer` is
// the subclass tail consumed after the base: ColorGradient +8 (position), IconMulti
// +5 (equals + reserved), DataBar 0.
function readCfvo(c: Cur, trailer: number): Cfvo | undefined {
  if (c.p + 3 > c.d.length) return undefined;
  const typeId = u8(c);
  const cce = u16At(c);
  c.p += cce; // the rgce formula — not translated to A1 here
  let val: string | undefined;
  if (cce === 0 && typeId !== 2 && typeId !== 3) val = String(f64At(c));
  c.p += trailer;
  const type = CF12_CFVO_TYPES[typeId];
  if (type === undefined || c.p > c.d.length) return undefined;
  return val !== undefined ? { type, val } : { type };
}

// ColorGradientFormatting: short(2,ignored) reserved(1) numI(1) numG(1) options(1),
// then numI ColorGradientThresholds, then numG × [step(8) + ExtendedColor].
function readColorScale(
  c: Cur,
  priority: number,
  color: (icv: number) => string | undefined,
): CfRuleColorScale | undefined {
  c.p += 3; // 2 ignored + 1 reserved
  const numI = u8(c);
  const numG = u8(c);
  c.p += 1; // options
  if (numI < 2 || numI > 3 || numI !== numG) return undefined;
  const cfvos: Array<Cfvo> = [];
  for (let k = 0; k < numI; k++) {
    const v = readCfvo(c, 8); // ColorGradientThreshold: + position(8)
    if (!v) return undefined;
    cfvos.push(v);
  }
  const colorsHex: Array<string> = [];
  for (let k = 0; k < numG; k++) {
    c.p += 8; // step counter (double)
    const hex = readExtColor(c, color);
    if (!hex) return undefined; // a theme-relative stop → skip the whole scale
    colorsHex.push(hex);
  }
  if (c.p > c.d.length) return undefined;
  return { type: 'colorScale', priority, cfvos, colorsHex };
}

// DataBarFormatting: short(2,ignored) reserved(1) options(1) percentMin(1)
// percentMax(1), ExtendedColor, then the min and max DataBarThresholds.
function readDataBar(
  c: Cur,
  priority: number,
  color: (icv: number) => string | undefined,
): CfRuleDataBar | undefined {
  c.p += 4; // 2 ignored + 1 reserved + 1 options
  const minLength = u8(c); // percentMin
  const maxLength = u8(c); // percentMax
  const colorHex = readExtColor(c, color);
  if (!colorHex) return undefined;
  const lo = readCfvo(c, 0);
  const hi = readCfvo(c, 0);
  if (!lo || !hi) return undefined;
  return { type: 'dataBar', priority, cfvos: [lo, hi], colorHex, minLength, maxLength };
}

// IconMultiStateFormatting: short(2,ignored) reserved(1) num(1) set(1) options(1),
// then num IconMultiStateThresholds. `set` indexes CF12_ICON_SETS; options bit 2
// reverses the glyph order.
function readIconSet(c: Cur, priority: number): CfRuleIconSet | undefined {
  c.p += 3; // 2 ignored + 1 reserved
  const num = u8(c);
  const setId = u8(c);
  const options = u8(c);
  const iconSet = CF12_ICON_SETS[setId];
  if (iconSet === undefined || num < 3 || num > 5) return undefined;
  const cfvos: Array<Cfvo> = [];
  for (let k = 0; k < num; k++) {
    const v = readCfvo(c, 5); // IconMultiStateThreshold: + equals(1) + reserved(4)
    if (!v) return undefined;
    cfvos.push(v);
  }
  const reverse = (options & CF12_ICON_REVERSED) !== 0;
  return { type: 'iconSet', priority, iconSet, cfvos, ...(reverse ? { reverse } : {}) };
}

// One CF12 (0x087A) record → a colour-scale / data-bar / icon-set rule, or undefined
// for the other condition types (left to the classic CF path) or an unresolved
// colour. The header is fully length-prefixed (MS-XLS §2.4.42), so the cursor skips
// each field by its own count and a field we don't model can't desync the parse.
function parseCf12Rule(
  d: Uint8Array,
  color: (icv: number) => string | undefined,
): CfRuleColorScale | CfRuleDataBar | CfRuleIconSet | undefined {
  if (d.length < FTR_HEADER + 16) return undefined;
  const c: Cur = { d, p: FTR_HEADER };
  const ct = u8(c); // conditionType
  c.p += 1; // comparisonOperation
  const cce1 = u16At(c);
  const cce2 = u16At(c);
  const extLen = i32At(c);
  c.p += extLen === 0 ? 2 : extLen; // 2 reserved bytes, or the ext-formatting (DXF) block
  c.p += cce1 + cce2; // formula1 + formula2
  const scaleLen = u16At(c); // formula_scale is length-prefixed (read length, then skip)
  c.p += scaleLen;
  c.p += 1; // ext_opts
  const priority = u16At(c); // the OOXML priority (1 = highest)
  c.p += 2; // template_type — the semantics come from conditionType for these three
  const tplLen = u8(c); // template_params is length-prefixed (read length, then skip)
  c.p += tplLen;
  if (c.p > d.length) return undefined;
  if (ct === CF12_COLOR_SCALE) return readColorScale(c, priority, color);
  if (ct === CF12_DATA_BAR) return readDataBar(c, priority, color);
  if (ct === CF12_ICON_SET) return readIconSet(c, priority);
  return undefined;
}

// CondFmt12 (0x0879) + the CF12 (0x087A) rules that follow → ConditionalFormat[],
// mirroring parseConditionalFormats: the header gives the sqref ranges and rule
// count, then the next `numcf` CF12 records carry the rules (graphical types only).
function parseConditionalFormats12(
  records: ReadonlyArray<BiffRecord>,
  color: (icv: number) => string | undefined,
): Array<ConditionalFormat> {
  const out: Array<ConditionalFormat> = [];
  for (let i = 0; i < records.length; i++) {
    if (records[i]!.type !== REC.CONDFMT12) continue;
    const head = records[i]!.data;
    if (head.length < FTR_HEADER + 14) continue;
    const numcf = readU16(head, FTR_HEADER); // field_1_numcf
    const cref = readU16(head, FTR_HEADER + 12); // CellRangeAddressList count
    const ranges: Array<MergedRange> = [];
    for (let k = 0; k < cref && FTR_HEADER + 14 + k * 8 + 8 <= head.length; k++) {
      const o = FTR_HEADER + 14 + k * 8;
      ranges.push({
        startRow: readU16(head, o),
        endRow: readU16(head, o + 2),
        startColumn: readU16(head, o + 4),
        endColumn: readU16(head, o + 6),
      });
    }
    const rules: Array<CfRuleColorScale | CfRuleDataBar | CfRuleIconSet> = [];
    let seen = 0;
    for (let j = i + 1; j < records.length && seen < numcf; j++) {
      if (records[j]!.type !== REC.CF12) break;
      seen++;
      const rule = parseCf12Rule(records[j]!.data, color);
      if (rule) rules.push(rule);
    }
    if (ranges.length > 0 && rules.length > 0) out.push({ ranges, rules });
  }
  return out;
}

const TXO_RUN = 8; // §2.5.272 TxORuns: a FormatRun and four bytes of nothing

/**
 * §2.4.329 TxO — the words of a text object. The record says how many characters
 * there are and how many bytes of formatting; both follow in CONTINUE records,
 * the characters in as many as they need, each begun by a byte that says how
 * wide its characters are.
 *
 * @param recs The sheet's records.
 * @param at   The TxO's index.
 * @returns The words, and the index of the last record that belongs to them.
 */
function textObject(
  recs: ReadonlyArray<BiffRecord>,
  at: number,
): TextObject & { readonly last: number } {
  const { data } = recs[at]!;
  let left = readU16(data, 10);
  let formats = left > 0 ? readU16(data, 12) : 0;
  const runs: Array<TextObject['runs'][number]> = [];
  let text = '';
  let last = at;
  while (left > 0 && recs[last + 1]?.type === REC.CONTINUE) {
    const { data: d } = recs[last + 1]!;
    if (d.length === 0) break;
    const wide = (d[0]! & 0x01) !== 0;
    const count = Math.min(left, wide ? (d.length - 1) >> 1 : d.length - 1);
    text += decodeChars(d, 1, count, wide);
    left -= count;
    last++;
    if (count === 0) break;
  }
  while (formats > 0 && recs[last + 1]?.type === REC.CONTINUE) {
    const { data: d } = recs[last + 1]!;
    if (startsArtRecord(d)) break;
    // The last entry says only where the text ends (§2.5.271 TxOLastRun).
    for (let i = 0; i + TXO_RUN <= Math.min(formats, d.length); i += TXO_RUN) {
      if (readU16(d, i) < text.length) runs.push({ at: readU16(d, i), font: readU16(d, i + 2) });
    }
    formats -= d.length;
    last++;
    if (d.length === 0) break;
  }
  const flags = readU16(data, 0);
  return {
    text,
    runs,
    across: (flags >> 1) & 7,
    down: (flags >> 4) & 7,
    turn: readU16(data, 2),
    last,
  };
}

// A sheet's text objects, in order.
function gatherTextObjects(recs: ReadonlyArray<BiffRecord>): Array<TextObject> {
  return recs.flatMap((r, i) => (r.type === REC.TXO ? [textObject(recs, i)] : []));
}

// Cell comments (XLS-11): a Note (0x1C) gives the cell + author + idObj; its text
// lives in the Txo of the Obj whose FtCmo id matches idObj (ot 0x19 = comment).
// Join on the shared object id (POI's HSSFComment key), not record adjacency, so
// a non-comment Obj interleaved in the drawing block can't desync the text.
function parseComments(records: ReadonlyArray<BiffRecord>): Array<SheetComment> {
  const textByObj = new Map<number, string>();
  let pendingObjId: number | undefined;
  const notes: Array<{ idObj: number; rw: number; col: number; author: string }> = [];

  for (let i = 0; i < records.length; i++) {
    const r = records[i]!;
    const d = r.data;
    if (r.type === REC.OBJ) {
      // FtCmo: ft 0x15 @0, cb @2, ot @4 (0x19 = comment), id @6.
      pendingObjId =
        d.length >= 8 && readU16(d, 0) === 0x0015 && readU16(d, 4) === 0x0019
          ? readU16(d, 6)
          : undefined;
    } else if (r.type === REC.TXO && pendingObjId !== undefined) {
      textByObj.set(pendingObjId, textObject(records, i).text);
      pendingObjId = undefined;
    } else if (r.type === REC.NOTE && d.length >= 11) {
      const cchAuthor = readU16(d, 8);
      notes.push({
        rw: readU16(d, 0),
        col: readU16(d, 2),
        idObj: readU16(d, 6),
        author: decodeChars(d, 11, cchAuthor, (d[10]! & 0x01) !== 0),
      });
    }
  }

  const out: Array<SheetComment> = [];
  for (const n of notes) {
    const text = textByObj.get(n.idObj) ?? '';
    if (text.length === 0) continue; // no resolvable text → skip (missing, never wrong)
    out.push({
      ref: `${colLetters(n.col)}${n.rw + 1}`,
      ...(n.author.length > 0 ? { author: n.author } : {}),
      text,
      threaded: false,
    });
  }
  return out;
}

// The colours a drawing takes from the workbook's palette (§2.2.2 fSchemeIndex): a
// cell's, and those of the screen, which a palette has not: a window's text and
// ground, and those of the box a note stands in. Excel writes them by name in the
// VML of an .xlsx: "windowText [64]", "window [65]", "infoBackground [80]".
const COLORREF_PALETTE = 0x08;
const SCREEN_COLORS: ReadonlyMap<number, string> = new Map([
  [64, '000000'],
  [65, 'FFFFFF'],
  [67, 'F0F0F0'], // buttonFace
  [80, 'FFFFE1'],
  [81, '000000'],
]);
const drawingColor = (
  icv: number,
  palette: (icv: number) => string | undefined,
): string | undefined => SCREEN_COLORS.get(icv) ?? palette(icv);

const HOST_CONTROL = 201; // msosptHostControl
const PICTURE_FILLS: ReadonlySet<number> = new Set([FILL_TEXTURE, FILL_PICTURE]);

// A shape of the drawing → a ShapeBlock: the geometry of its type, what it is
// painted with, its box, and its text object's words.
function shapeBlockOf(
  s: EscherShape,
  text: ShapeTextBody | undefined,
  paint: Pick<ShapeBlock, 'fill' | 'line'>,
): ShapeBlock {
  const { x, y, w, h } = s.rect ?? UNPLACED;
  const letters =
    s.textPath && textPathBody(s.textPath, textPathPaint(paint.fill, paint.line), pt(w), pt(h));
  return {
    float: {
      wrap: 'none' as const,
      posH: { relativeFrom: 'margin' as const, offsetPt: pt(x) },
      posV: { relativeFrom: 'margin' as const, offsetPt: pt(y) },
    },
    width: pt(w),
    height: pt(h),
    ...(Object.keys(s.transform).length > 0 ? { transform: s.transform } : {}),
    // A type with no geometry of its own is drawn as the box it stands in.
    geometry:
      s.path && !letters
        ? customGeometryOf(s.path)
        : ((letters ? undefined : legacyGeometry(s.shapeType, w, h, s.adjust)) ?? {
            kind: 'preset',
            preset: 'rect',
          }),
    // WordArt is its words, painted as the shape says; there is no box to it.
    ...(letters ? { fill: { kind: 'none' }, text: letters } : paint),
    ...(text && !letters ? { text } : {}),
    paragraphProperties: {},
  };
}

// A picture shape → the image it shows, in its box.
function pictureOf(s: EscherShape, resourceId: ResourceId): SheetImageRef {
  const { x, y, w, h } = s.rect ?? UNPLACED;
  const { rotation60k, flipH, flipV } = s.transform;
  return {
    resourceId,
    widthPt: Math.max(1, w),
    heightPt: Math.max(1, h),
    xPt: x,
    yPt: y,
    ...(rotation60k !== undefined ? { rotation60k } : {}),
    ...(flipH === true ? { flipH } : {}),
    ...(flipV === true ? { flipV } : {}),
    order: s.order,
  };
}

// Where a drawing stands that says of no place on the sheet.
const UNPLACED: ArtRect = { x: 0, y: 0, w: 96, h: 72 };

/** A sheet's columns and rows, as its drawings count them. */
interface SheetTracks {
  /** The rectangle a cell anchor names on the sheet, in points. */
  readonly rectOf: (anchor: EscherAnchor) => ArtRect;
  /** The cells a rectangle reaches from and to: those it is anchored to, or lies on. */
  readonly cellsOf: (rect: ArtRect, anchor?: EscherAnchor) => SheetCellAnchor | undefined;
}

// A drawing's anchor counts CELLS — a column index plus an offset in 1024ths of
// that column's width, a row index plus one in 256ths of that row's height
// (§2.5.193). Measured against a made-up 48pt column, as it was, every shape on a
// sheet of 6pt columns came out eight times too wide, and none of them was placed
// at all: forty of them flowed one below the next and turned a two-page drawing
// into fourteen. And with the row's offset taken for 1024ths too, a drawing stood
// up to three quarters of a row too high.
function sheetTracks(grid: ParsedWorksheet, unitTwips: number): SheetTracks {
  const colPt = makeColWidthPt(grid, unitTwips);
  const rowPt = makeRowHeightPt(grid);
  const before = (track: (i: number) => number): ((index: number) => number) => {
    const sums = [0];
    return (index) => {
      const n = Math.min(Math.max(Math.trunc(index), 0), MAX_ANCHOR_TRACKS);
      while (sums.length <= n) sums.push(sums[sums.length - 1]! + track(sums.length - 1));
      return sums[n]!;
    };
  };
  const beforeCol = before(colPt);
  const beforeRow = before(rowPt);
  const cell = (col: number, dx: number, row: number, dy: number): SheetCellPoint => ({
    col,
    colOffPt: (dx / COL_PARTS) * colPt(col),
    row,
    rowOffPt: (dy / ROW_PARTS) * rowPt(row),
  });
  const ends = (a: EscherAnchor): { from: SheetCellPoint; to: SheetCellPoint } => ({
    from: cell(a.col1, a.dx1, a.row1, a.dy1),
    to: cell(a.col2, a.dx2, a.row2, a.dy2),
  });
  return {
    rectOf: (anchor) => {
      const { from, to } = ends(anchor);
      const x = beforeCol(from.col) + from.colOffPt;
      const y = beforeRow(from.row) + from.rowOffPt;
      return {
        x,
        y,
        w: Math.max(0, beforeCol(to.col) + to.colOffPt - x),
        h: Math.max(0, beforeRow(to.row) + to.rowOffPt - y),
      };
    },
    cellsOf: (rect, anchor) =>
      anchor
        ? ends(anchor)
        : cellsUnder({ xPt: rect.x, yPt: rect.y, widthPt: rect.w, heightPt: rect.h }, colPt, rowPt),
  };
}

// §2.5.193 — the parts an anchor counts a column's width in, and a row's height.
const COL_PARTS = 1024;
const ROW_PARTS = 256;

// A bogus anchor index cannot be allowed to walk a million rows per shape.
const MAX_ANCHOR_TRACKS = 65536;

function numCell(row: number, column: number, style: number, rawValue: string): WorksheetCell {
  return { column, row, type: 'n', rawValue, styleIndex: style };
}

function strCell(row: number, column: number, style: number, text: string): WorksheetCell {
  return { column, row, type: 'inlineStr', rawValue: '', inlineText: text, styleIndex: style };
}

// §2.4.127 FORMULA — the cached result. When the last two bytes are 0xFFFF the
// result is non-numeric: a string (the following STRING record), a boolean, an
// error, or blank; otherwise the 8 bytes are an IEEE double.
function formulaCell(d: Uint8Array, next: BiffRecord | undefined): WorksheetCell | undefined {
  const row = readU16(d, 0);
  const col = readU16(d, 2);
  const style = readU16(d, 4);
  if (d.length >= 14 && readU16(d, 12) === 0xffff) {
    const kind = d[6] ?? 0;
    if (kind === 0) {
      // String result — text lives in the next STRING record.
      const text = next && next.type === REC.STRING ? readXlString(next.data, 0) : '';
      return strCell(row, col, style, text);
    }
    if (kind === 1)
      return { column: col, row, type: 'b', rawValue: d[8] ? '1' : '0', styleIndex: style };
    if (kind === 2) {
      return { column: col, row, type: 'e', rawValue: errorText(d[8] ?? 0), styleIndex: style };
    }
    return undefined; // 3 = blank string → no cell
  }
  return numCell(row, col, style, String(readF64(d, 6)));
}

/**
 * §2.5.198.5 RkNumber — decode a packed 30-bit number: bit 0 means ÷100, bit 1
 * selects integer vs. the 30 high bits of an IEEE double. Exported for unit tests
 * (the int / ×100 / IEEE paths).
 */
export function decodeRk(rk: number): number {
  const div100 = (rk & 0x01) !== 0;
  let value: number;
  if ((rk & 0x02) !== 0) {
    value = rk >> 2; // signed 30-bit integer (arithmetic shift)
  } else {
    // The 30 high bits are the 30 high bits of a 64-bit double, the rest zero.
    const buf = new ArrayBuffer(8);
    const dv = new DataView(buf);
    dv.setUint32(0, 0, true);
    dv.setUint32(4, rk & 0xfffffffc, true);
    value = dv.getFloat64(0, true);
  }
  return div100 ? value / 100 : value;
}

function errorText(code: number): string {
  switch (code) {
    case 0x00:
      return '#NULL!';
    case 0x07:
      return '#DIV/0!';
    case 0x0f:
      return '#VALUE!';
    case 0x17:
      return '#REF!';
    case 0x1d:
      return '#NAME?';
    case 0x24:
      return '#NUM!';
    case 0x2a:
      return '#N/A';
    default:
      return '#VALUE!';
  }
}

// §2.5.293 ShortXLUnicodeString — an 8-bit character count then a flags byte
// (only fHighByte matters) then the characters. Used for sheet names.
function readShortString(d: Uint8Array, off: number): string {
  if (off >= d.length) return '';
  const cch = d[off]!;
  const highByte = (d[off + 1]! & 0x01) !== 0;
  return decodeChars(d, off + 2, cch, highByte);
}

// §2.5.294 XLUnicodeString (rich-extended) within a single record — a 16-bit
// count, a flags byte, optional rich-run count / phonetic size, then characters
// (skipping the rich-run + phonetic tails). Cross-record continuation (very rare
// for LABEL) is not handled here — the SST path owns that.
function readXlString(d: Uint8Array, off: number): string {
  if (off + 3 > d.length) return '';
  const cch = readU16(d, off);
  const flags = d[off + 2]!;
  const highByte = (flags & 0x01) !== 0;
  const rich = (flags & 0x08) !== 0;
  const phonetic = (flags & 0x04) !== 0;
  let p = off + 3;
  if (rich) p += 2;
  if (phonetic) p += 4;
  return decodeChars(d, p, cch, highByte);
}

function decodeChars(d: Uint8Array, off: number, cch: number, highByte: boolean): string {
  let s = '';
  if (highByte) {
    for (let i = 0; i < cch && off + i * 2 + 1 < d.length; i++) {
      s += String.fromCharCode(d[off + i * 2]! | (d[off + i * 2 + 1]! << 8));
    }
  } else {
    for (let i = 0; i < cch && off + i < d.length; i++) s += String.fromCharCode(d[off + i]!);
  }
  return s;
}

/**
 * §2.4.265 SST — read the shared-string table: `cstTotal`/`cstUnique` then
 * `cstUnique` rich strings, via a continuation-aware reader (a string can split
 * across a CONTINUE boundary, and the byte after the boundary is a fresh
 * `fHighByte` flag for the rest). Exported for unit tests of the continuation
 * handling.
 *
 * @param blocks The SST record's data followed by each CONTINUE record's data.
 * @returns The unique shared strings, in index order.
 */
export function readSst(blocks: ReadonlyArray<Uint8Array>): Array<string> {
  const r = new SstReader(blocks);
  r.u32(); // cstTotal (ignored — cstUnique drives the count)
  const cstUnique = Math.min(r.u32(), MAX_STRINGS);
  const out: Array<string> = [];
  for (let i = 0; i < cstUnique && !r.atEnd(); i++) out.push(r.readString());
  return out;
}

/**
 * A cursor over the SST's record blocks. Header/flag reads stay within a block
 * (the spec never splits them); only the character array crosses boundaries, and
 * each crossing re-reads the `fHighByte` flag.
 */
class SstReader {
  private bi = 0;
  private off = 0;
  /** @param blocks The SST record's data followed by each CONTINUE record's data. */
  constructor(private readonly blocks: ReadonlyArray<Uint8Array>) {}

  /** Whether the cursor has consumed every block. */
  atEnd(): boolean {
    this.settle();
    return this.bi >= this.blocks.length;
  }

  /** Advance off the end of exhausted blocks (a "skip" crossing — no flag byte). */
  private settle(): void {
    while (this.bi < this.blocks.length && this.off >= this.blocks[this.bi]!.length) {
      this.bi++;
      this.off = 0;
    }
  }

  /** Read one byte, advancing across exhausted blocks; 0 past the end. */
  byte(): number {
    this.settle();
    if (this.bi >= this.blocks.length) return 0;
    return this.blocks[this.bi]![this.off++]!;
  }
  /** Read a little-endian unsigned 16-bit integer. */
  u16(): number {
    return this.byte() | (this.byte() << 8);
  }
  /** Read a little-endian unsigned 32-bit integer. */
  u32(): number {
    return (this.u16() | (this.u16() << 16)) >>> 0;
  }

  /** Skip `n` bytes (used for the rich-run + phonetic tails, which carry no flags). */
  private skip(n: number): void {
    let left = n;
    while (left > 0) {
      this.settle();
      if (this.bi >= this.blocks.length) return;
      const take = Math.min(left, this.blocks[this.bi]!.length - this.off);
      this.off += take;
      left -= take;
    }
  }

  /**
   * Read one XLUnicodeRichExtendedString: a 16-bit char count, a flags byte, the
   * optional rich-run / phonetic sizes, the (possibly continuation-split)
   * characters, then the skipped rich-run + phonetic tails.
   */
  readString(): string {
    const cch = this.u16();
    const flags = this.byte();
    let highByte = (flags & 0x01) !== 0;
    const rich = (flags & 0x08) !== 0;
    const phonetic = (flags & 0x04) !== 0;
    const cRun = rich ? this.u16() : 0;
    const cbExtRst = phonetic ? this.u32() : 0;
    let s = '';
    for (let i = 0; i < cch; i++) {
      if (this.off >= this.blocks[this.bi]!.length) {
        // Character-array boundary: the continuation starts with a fresh flag.
        this.bi++;
        this.off = 0;
        if (this.bi >= this.blocks.length) break;
        highByte = (this.blocks[this.bi]![this.off++]! & 0x01) !== 0;
      }
      const block = this.blocks[this.bi]!;
      if (highByte) {
        s += String.fromCharCode(block[this.off]! | (block[this.off + 1]! << 8));
        this.off += 2;
      } else {
        s += String.fromCharCode(block[this.off]!);
        this.off += 1;
      }
    }
    this.skip(cRun * 4 + cbExtRst); // rich runs + phonetic block (no flag bytes)
    return s;
  }
}

function readU16(d: Uint8Array, off: number): number {
  return (d[off] ?? 0) | ((d[off + 1] ?? 0) << 8);
}
function readU32(d: Uint8Array, off: number): number {
  return (
    ((d[off] ?? 0) |
      ((d[off + 1] ?? 0) << 8) |
      ((d[off + 2] ?? 0) << 16) |
      ((d[off + 3] ?? 0) << 24)) >>>
    0
  );
}
function readF64(d: Uint8Array, off: number): number {
  if (off + 8 > d.length) return 0;
  return new DataView(d.buffer, d.byteOffset + off, 8).getFloat64(0, true);
}
