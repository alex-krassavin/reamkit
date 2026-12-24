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
  SheetCalculation,
  SheetCellAnchor,
  SheetCellPoint,
  SheetChartRef,
  SheetComment,
  SheetDoc,
  SheetHyperlink,
  SheetImageRef,
  SheetNoteBox,
} from '@/core/ir/sheet';
import type {
  CellFormula,
  ColumnStyle,
  ColumnWidth,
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
  XlsxFont,
  XlsxPageMargins,
  XlsxPageSetup,
  XlsxPrintOptions,
} from '@/core/spreadsheet-model';
import type { ArtRect } from '@/core/ole/art-place';
import type { DrawingDefaults, EscherAnchor, EscherShape } from '@/excel/xls/escher';

import type { BiffChartHost } from '@/excel/xls/biff-chart';
import type { FormulaBook, FormulaCell } from '@/excel/xls/biff-formula';
import type { RuleBook } from '@/excel/xls/biff-rules';
import type { TextObject } from '@/excel/xls/shape-words';
import type { ChartSheet } from '@/excel/chart-cells';
import type { Feature, Loss, LossSeverity, ResourceId } from '@/core/ir';
import type { SharedStrings, TextCutter } from '@/excel/xls/shared-strings';
import { FEATURES, ResourceStore, pt } from '@/core/ir';
import { customGeometryOf, directColor, shapeFillOf, shapeLineOf } from '@/core/ole/office-art';
import { legacyGeometry } from '@/core/ole/legacy-shapes';
import { textPathBody, textPathPaint } from '@/word/word-art';
import { columnUnitTwips, resolveCellText } from '@/excel/print-model';
import {
  readSheetProtection,
  readWorkbookProtection,
  writeProtections,
} from '@/excel/xls/biff-protection';
import { biffFormulaText, columnLetters } from '@/excel/xls/biff-formula';
import { parseBiffChart } from '@/excel/xls/biff-chart';
import { parseSheetRules } from '@/excel/xls/biff-rules';
import { parseBiffTheme } from '@/excel/xls/biff-theme';
import { buildBiffPalette, parseBiffStyles } from '@/excel/xls/biff-styles';
import { readSst, richTexts, textCutter } from '@/excel/xls/shared-strings';
import { cellsUnder, makeColWidthPt, makeRowHeightPt } from '@/excel/sheet-drawing';
import {
  FILL_PICTURE,
  FILL_TEXTURE,
  drawingDefaults,
  isWholeDrawing,
  parseBlipStore,
  parseChartShapes,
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
  OBPROJ: 0x00d3, // §2.4.187 the workbook has a Visual Basic project
  SST: 0x00fc,
  CONTINUE: 0x003c,
  DATEMODE: 0x0022,
  FILEPASS: 0x002f, // a password to open: ciphertext follows
  DIMENSIONS: 0x0200,
  NUMBER: 0x0203,
  RK: 0x027e,
  MULRK: 0x00bd,
  LABELSST: 0x00fd,
  LABEL: 0x0204,
  RSTRING: 0x00d6,
  BOOLERR: 0x0205,
  CALCCOUNT: 0x000c, // §2.4.32 how often circular formulas are gone through
  CALCMODE: 0x000d, // §2.4.35 when the workbook is worked out
  CALCPRECISION: 0x000e, // §2.4.36 with the digits a cell has, or those it shows
  CALCREFMODE: 0x000f, // §2.4.37 whether columns go by letters
  CALCDELTA: 0x0010, // §2.4.33 the change circular formulas end at
  CALCITER: 0x0011, // §2.4.34 whether they are gone through again
  FORMULA: 0x0006,
  ARRAY: 0x0221, // §2.4.4 the formula of an array, after its first cell
  SHRFMLA: 0x04bc, // §2.4.277 the formula many cells share, after their first
  STRING: 0x0207,
  BLANK: 0x0201, // §2.4.20 a cell that holds nothing but its format
  MULBLANK: 0x00be, // §2.4.174 a run of them in one row
  MERGECELLS: 0x00e5,
  COLINFO: 0x007d,
  DEFCOLWIDTH: 0x0055, // §2.4.89 the characters a default column holds
  DXGCOL: 0x0099, // §2.4.98 the default column's width, in 256ths of a character
  DEFAULTROWHEIGHT: 0x0225, // §2.4.87 the height of a row that has no record
  ROW: 0x0208, // per-row record — carries the custom row height (XLS-VIEW)
  WINDOW1: 0x003d, // the workbook's window: which sheet is in front (itabCur)
  WINDOW2: 0x023e, // sheet window options — the frozen-pane flag (XLS-VIEW)
  PANE: 0x0041, // pane split / freeze position (XLS-VIEW)
  MSODRAWINGGROUP: 0x00eb, // workbook-globals Escher BLIP store
  MSODRAWING: 0x00ec, // per-sheet Escher shapes
  TXO: 0x01b6, // text object (text-box content)
  HLINK: 0x01b8, // cell/range hyperlink (§2.4.140)
  AUTOFILTERINFO: 0x009d, // the sheet has an autofilter over this many columns
  FEATURE11: 0x0872, // a table, as Excel 2003 has it
  FEATURE12: 0x0878, // … and one that uses what Excel 2007 added
  NAME: 0x0018, // Lbl — workbook defined name (print area/titles, named range) XLS-10
  SUPBOOK: 0x01ae, // §2.4.271 a supporting link (this workbook, an add-in, another)
  EXTERNNAME: 0x0023, // a name of the supporting link before it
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
} as const;

// §2.4.28 BoundSheet8's dt: a worksheet (or dialog sheet), a chart sheet.
const SHEET_WORKSHEET = 0x00;
const SHEET_MACRO = 0x01;
const SHEET_CHART = 0x02;
const SHEET_VB_MODULE = 0x06;
// §2.4.271 SupBook's cch where the link is this workbook itself.
const SUPBOOK_SELF = 0x0401;
// …and where it is the add-ins, whose names are the functions they add.
const SUPBOOK_ADD_IN = 0x3a01;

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
 * @throws Error on a non-OLE / non-BIFF8 input, a workbook that asks for a password
 *   or one with no worksheets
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

  // [MS-XLS] §2.4.117 — from here on the heads of the records can be read and their
  // data cannot: the kinds of the sheets, their names and cells would be noise.
  if (globals.some((rec) => rec.type === REC.FILEPASS)) {
    throw new Error(
      '.xls: locked with a password, and only an .xlsx can be opened with one — ' +
        're-save it without the password, or as .xlsx',
    );
  }

  let date1904 = false;
  const boundSheets: Array<ReturnType<typeof parseBoundSheet>> = [];
  let shared: SharedStrings = { texts: [], formats: [] };
  const lblRecords: Array<Uint8Array> = []; // defined names (Lbl), resolved after the loop
  // The SupBooks that link this workbook to itself, by their place, and the
  // ExternSheet's XTIs: a 3-D reference's ixti → a SupBook and a sheet tab.
  const selfBooks = new Set<number>();
  // The functions of each SupBook that is the add-ins', by its place.
  const addIns = new Map<number, Array<string>>();
  let supBooks = 0;
  let xtis: ReadonlyArray<{ readonly book: number; readonly tab: number }> = [];
  for (let i = 0; i < globals.length; i++) {
    const rec = globals[i]!;
    switch (rec.type) {
      case REC.NAME:
        lblRecords.push(rec.data);
        break;
      case REC.SUPBOOK:
        if (rec.data.length >= 4) {
          const link = readU16(rec.data, 2);
          if (link === SUPBOOK_SELF) selfBooks.add(supBooks);
          else if (link === SUPBOOK_ADD_IN) addIns.set(supBooks, []);
        }
        supBooks++;
        break;
      case REC.EXTERNNAME:
        // Its flags (2), four bytes of nothing, the name.
        addIns.get(supBooks - 1)?.push(readShortString(rec.data, 6));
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
        shared = readSst(blocks, MAX_STRINGS);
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
  // dxfId indexes this shared array (XLS-13).
  const dxfs: Array<Dxf> = [];
  const paletteColor = buildBiffPalette(globals);
  const theme = parseBiffTheme(globals);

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
  const { texts: sharedStrings } = shared;
  const cutText = textCutter(baseStyles.fonts);
  const sharedStringRuns = richTexts(shared, cutText);
  const names = lblRecords.map(lblName);
  const formulas: FormulaBook = {
    name: (index) => names[index - 1]?.name,
    sheet: (ixti) => {
      const xti = xtis[ixti];
      return xti && selfBooks.has(xti.book) ? boundSheets[xti.tab]?.name : undefined;
    },
    external: (ixti, index) => addIns.get(xtis[ixti]?.book ?? -1)?.[index - 1],
  };
  const rules: RuleBook = {
    color: paletteColor,
    theme: theme.resolveColor,
    numFmts: baseStyles.numFmts,
    formulas,
  };
  const chartHost: BiffChartHost = {
    color: paletteColor,
    theme,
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
        ref >>> 24 === COLORREF_PALETTE ? drawingColor(ref & 0xff, paletteColor) : directColor(ref),
    },
    resources,
    sharedStrings,
    chartData,
    chartHost,
    fonts: baseStyles.fonts,
    cutText,
    unitTwips: columnUnitTwips(baseStyles),
  };
  const loseOn =
    (name: string): SheetLoss =>
    (severity, feature, detail) =>
      onLoss?.({ severity, feature, detail, where: `sheet "${name}"` });
  // What a written workbook lacks of this one, and no page would show.
  const unread = [...writeProtections(globals)];
  const protectionOf = (
    records: ReadonlyArray<BiffRecord>,
  ): Pick<ParsedWorksheet, 'protection' | 'protectedRanges'> => {
    const { usersLeftOut, ...protection } = readSheetProtection(records, globals);
    if (usersLeftOut) unread.push('ranges that some users can edit in a protected sheet');
    for (const { type, data } of records) {
      if (type === REC.OBJ) unread.push(...behindObject(data));
      if (type === REC.TXO && data.length >= 18 && readU16(data, TEXT_FORMULA) > 0) {
        unread.push('the links of shapes to the cells whose text they show');
      }
    }
    return protection;
  };
  const protection = readWorkbookProtection(globals);
  const placed: Array<{ readonly tab: number; readonly sheet: Sheet }> = [];
  for (const [tab, bs] of boundSheets.entries()) {
    if (bs.type !== SHEET_WORKSHEET) continue; // macro sheets and modules never print
    if (bs.offset + 4 > wb.length) continue;
    read.set(tab, readSheet(wb, view, bs.offset, dxfs, rules, loseOn(bs.name)));
  }
  for (const [tab, sheet] of read) {
    const bs = boundSheets[tab]!;
    const { hyperlinks } = sheet;
    const grid = { ...sheet.grid, ...protectionOf(sheet.records) };
    const { images, charts, shapes, shapeOrder, shapeAnchors, comments, hidesSome } = readDrawings(
      sheet,
      drawings,
      loseOn(bs.name),
    );
    if (hidesSome) unread.push('hidden drawings');
    placed.push({
      tab,
      sheet: {
        name: bs.name,
        ...(bs.hidden ? { hidden: true } : {}),
        ...(bs.veryHidden ? { veryHidden: true as const } : {}),
        grid,
        ...(images.length > 0 ? { images } : {}),
        ...(charts.length > 0 ? { charts } : {}),
        ...(shapes.length > 0 ? { shapes, shapeOrder, shapeAnchors } : {}),
        ...(hyperlinks.length > 0 ? { hyperlinks } : {}),
        ...(comments.length > 0 ? { comments } : {}),
      },
    });
  }
  // Chart sheets, once every worksheet's cells are read: each is a chart and
  // nothing else, and reads its series from the sheets its ranges name.
  for (const [tab, bs] of boundSheets.entries()) {
    if (bs.type !== SHEET_CHART || bs.offset + 4 > wb.length) continue;
    const sheet = readChartSheet(wb, view, bs, drawings, loseOn(bs.name), protectionOf);
    if (sheet) placed.push({ tab, sheet });
  }
  placed.sort((a, b) => a.tab - b.tab);
  const sheets = placed.map((p) => p.sheet);
  const window = globals.find(({ type, data }) => type === REC.WINDOW1 && data.length >= 12);
  const activeSheet = placed.findIndex((p) => window && p.tab === readU16(window.data, 10));
  const [first] = read.values();
  const calculation = parseCalculation(globals, first?.records ?? []);
  if (sheets.length === 0) throw new Error('.xls has no worksheets');

  // Excel 4.0's macros are sheets, Excel 5's modules are too, and a later project
  // is named in the globals; names stand for what each of them has.
  const hasMacros =
    boundSheets.some(({ type }) => type === SHEET_MACRO || type === SHEET_VB_MODULE) ||
    globals.some(({ type }) => type === REC.OBPROJ) ||
    lblRecords.some((d) => d.length >= 2 && (readU16(d, 0) & LBL_MACRO) !== 0);
  return {
    kind: 'sheet',
    sheets,
    styles: dxfs.length > 0 ? { ...baseStyles, dxfs } : baseStyles,
    sharedStrings,
    ...(sharedStringRuns ? { sharedStringRuns } : {}),
    definedNames: buildDefinedNames(
      lblRecords,
      boundSheets.map((bs, tab) => ({
        name: bs.name,
        at: placed.findIndex((p) => p.tab === tab),
      })),
      formulas,
    ),
    ...(activeSheet > 0 ? { activeSheet } : {}),
    date1904,
    resources,
    ...(chartData.size > 0 ? { chartData } : {}),
    calculation,
    ...(protection ? { protection } : {}),
    ...(unread.length > 0 ? { unread: [...new Set(unread)] } : {}),
    ...(hasMacros ? { macros: true as const } : {}),
  };
}

// §2.4.32 to §2.4.37 — how the workbook is worked out: each sheet says it, and
// all say the same. No version of a calculation is known: Excel works through
// such a workbook as it opens it.
function parseCalculation(
  globals: ReadonlyArray<BiffRecord>,
  sheet: ReadonlyArray<BiffRecord>,
): SheetCalculation {
  const of = (records: ReadonlyArray<BiffRecord>, type: number): Uint8Array | undefined =>
    records.find((rec) => rec.type === type && rec.data.length >= 2)?.data;
  const word = (type: number): number | undefined => {
    const data = of(sheet, type);
    return data && readU16(data, 0);
  };
  const mode = word(REC.CALCMODE);
  const count = word(REC.CALCCOUNT);
  const delta = of(sheet, REC.CALCDELTA);
  const precision = of(globals, REC.CALCPRECISION);
  return {
    calculated: true,
    ...(mode === 0 ? { mode: 'manual' as const } : {}),
    ...(mode === 2 ? { mode: 'autoNoTable' as const } : {}),
    ...(word(REC.CALCITER) === 1
      ? {
          iterate: {
            ...(count !== undefined ? { count } : {}),
            ...(delta && delta.length >= 8 ? { delta: readF64(delta, 0) } : {}),
          },
        }
      : {}),
    ...(precision && readU16(precision, 0) === 0 ? { asShown: true as const } : {}),
    ...(word(REC.CALCREFMODE) === 0 ? { r1c1: true as const } : {}),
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
  bs: ReturnType<typeof parseBoundSheet>,
  context: DrawingContext,
  lose: SheetLoss,
  protectionOf: (records: ReadonlyArray<BiffRecord>) => Partial<ParsedWorksheet>,
): Sheet | undefined {
  const { sharedStrings, chartData, chartHost } = context;
  const records = readSubstream(wb, view, bs.offset);
  const chart = parseBiffChart(records, { cells: [] }, sharedStrings, chartHost);
  if (!chart) {
    lose('dropped', FEATURES.charts, 'a chart sheet without a series that can be read is left out');
    return undefined;
  }
  // §2.4.45 Chart — x, y, dx, dy as FixedPoint (16.16) points.
  const at = records.find((r) => r.type === REC.CHART);
  const size = (off: number, fallback: number): number =>
    at && at.data.length >= 16 && readU32(at.data, off) > 0
      ? readU32(at.data, off) / 65536
      : fallback;
  const frame = { widthPt: size(8, 360), heightPt: size(12, 240) };
  const chartPartPath = `xls-chart-${chartData.size}`;
  chartData.set(chartPartPath, { ...chart, ...shapesOver(records, frame, context, lose) });
  const print = parsePrintModel(records);
  return {
    name: bs.name,
    ...(bs.hidden ? { hidden: true } : {}),
    ...(bs.veryHidden ? { veryHidden: true as const } : {}),
    grid: {
      cells: [],
      maxRow: -1,
      maxColumn: -1,
      columns: [],
      merges: [],
      rowHeights: [],
      ...print,
      ...protectionOf(records),
      pageSetup: { orientation: 'landscape', ...print.pageSetup },
      chartSheet: true,
    },
    charts: [{ chartPartPath, ...frame }],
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
  veryHidden: boolean;
} {
  const offset = readU32(data, 0);
  const state = (data[4] ?? 0) & 0x03; // hsState
  const type = data[5] ?? 0; // dt, the sheet type
  const name = readShortString(data, 6);
  return { name, offset, type, hidden: state !== 0, veryHidden: state === 2 };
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
  readonly notes: ReadonlyArray<ReadNote>;
}

// A worksheet substream → its grid. Only value-bearing records are read; the
// column/row count come from the actual cells.
function readSheet(
  wb: Uint8Array,
  view: DataView,
  start: number,
  dxfs: Array<Dxf>,
  book: RuleBook,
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
  let showZeros = true; // Window2 fDspZerosRt — a cell of nought shows it.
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

  const cellFormula = sheetFormulas(records, book.formulas);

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
        const formula = cellFormula(d, cell);
        add(formula ? { ...cell, formula } : cell);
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
        // Bit 0x02 (fDspGrid) is whether the window draws the gridlines, 0x10
        // (fDspZerosRt) whether it shows noughts, and 0x40 (fRightToLeft)
        // whether the sheet reads from the right.
        if (d.length >= 2) {
          frozen = (readU16(d, 0) & 0x08) !== 0;
          showGrid = (readU16(d, 0) & 0x02) !== 0;
          showZeros = (readU16(d, 0) & 0x10) !== 0;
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

  loseFilters(records, lose);
  const dataValidations = parseDataValidations(records, book.formulas);
  const { formats: conditionalFormats, unread } = parseSheetRules(records, book, dxfs);
  if (unread.length > 0) {
    lose(
      'dropped',
      FEATURES.cellFormatting,
      `${unread.length} conditional format rule(s) are not read: ${[...new Set(unread)].join('; ')}`,
    );
  }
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
    ...(showZeros ? {} : { showZeros: false }),
    ...(rightToLeft ? { rightToLeft: true } : {}),
  };
  return { records, nested, grid, hyperlinks, notes: parseNotes(records) };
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
  readonly cutText: TextCutter;
  /** The width of a digit of the workbook's Normal font, in twips. */
  readonly unitTwips: number;
}

/** Says what of a sheet does not come through. */
type SheetLoss = (severity: LossSeverity, feature: Feature, detail: string) => void;

// A sheet's drawings: its pictures, its charts and its shapes, from its
// MSODrawing (Escher), which references the workbook's BLIP store.
function readDrawings(
  { records, nested, grid, notes }: ReadSheet,
  context: DrawingContext,
  lose: SheetLoss,
): {
  images: Array<SheetImageRef>;
  charts: Array<SheetChartRef>;
  shapes: Array<ShapeBlock>;
  shapeOrder: Array<number>;
  shapeAnchors: Array<SheetImageRef['anchor']>;
  comments: Array<SheetComment>;
  /** Whether it has drawings that say they are not to be shown. */
  hidesSome: boolean;
} {
  const { blips, defaults, resources, sharedStrings, chartData, chartHost, cutText, unitTwips } =
    context;
  const parts = [...drawingParts(records)];
  const drawing = concatBytes(parts.map((p) => p.data));
  if (!isWholeDrawing(drawing)) {
    lose('dropped', FEATURES.shapes, 'the drawing breaks off: what stood after that is not drawn');
  }
  // Drawings are placed on the sheet's OWN grid: a cell anchor means nothing
  // without the column widths and row heights it counts.
  const tracks = sheetTracks(grid, unitTwips);
  const all = parseSheetShapes(drawing, tracks.rectOf, defaults);
  const drawn = withWords(all, records);

  // The cells that hold a shape: of a group's member those that hold the group.
  const groupAnchors = new Map(
    all.flatMap((s) => (s.isGroup && s.anchor ? [[s.order, s.anchor]] : [])),
  );
  const heldBy = ({ rect, anchor, order }: EscherShape): Pick<SheetImageRef, 'anchor'> => {
    const cells = rect && tracks.cellsOf(rect, anchor ?? groupAnchors.get(Math.floor(order)));
    return cells ? { anchor: cells } : {};
  };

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
    const path = `xls-chart-${chartData.size}`;
    const box = host?.rect;
    chartData.set(path, {
      ...chart,
      ...shapesOver(sub, { widthPt: box?.w ?? 360, heightPt: box?.h ?? 240 }, context, lose),
    });
    charts.push({
      chartPartPath: path,
      widthPt: box ? Math.max(1, box.w) : 360,
      heightPt: box ? Math.max(1, box.h) : 240,
      ...(box ? { xPt: box.x, yPt: box.y } : {}),
      ...(host ? { order: host.order, ...heldBy(host) } : {}),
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
  const shapeAnchors: Array<SheetImageRef['anchor']> = [];
  const noteOf = new Map(notes.map((note) => [note.object, note]));
  let hidesSome = false;
  const boxOf = new Map<ReadNote, Pick<SheetComment, 'shown' | 'hiddenBox' | 'runs'>>();
  for (const { shape, words, object } of drawn) {
    // A note's box is the note's: it prints only where the sheet prints its notes.
    const note = object?.kind === OBJECT_NOTE ? noteOf.get(object.id) : undefined;
    const keepNote = (block?: ShapeBlock): void => {
      if (!note) return;
      const box = noteBoxOf(shape, words, block, tracks.cornerOf(note.row, note.column));
      const runs = words && cutText(words.text, words.runs);
      boxOf.set(note, {
        ...(runs ? { runs } : {}),
        ...(block ? { shown: box } : { hiddenBox: box }),
      });
    };
    if (shape.hidden === true || chartHosts.has(shape)) {
      if (shape.hidden && !note && !CONTROL_KINDS.has(object?.kind ?? 0)) hidesSome = true;
      keepNote();
      continue;
    }
    if (!shape.rect && isDrawn(shape)) {
      lose(
        'degraded',
        FEATURES.shapes,
        'a drawing without a place of its own stands in the corner',
      );
    }
    if (shape.blipIndex !== undefined) {
      const bytes = blips[shape.blipIndex - 1];
      if (bytes) images.push({ ...pictureOf(shape, resources.put(bytes)), ...heldBy(shape) });
      if (!bytes)
        lose('dropped', FEATURES.images, 'a picture whose image cannot be read is not drawn');
      continue;
    }
    const block = paintedShape({ shape, words, object }, context, lose);
    if (!block) continue;
    if (note) {
      keepNote(block);
      continue;
    }
    shapes.push(block);
    shapeOrder.push(shape.order);
    shapeAnchors.push(heldBy(shape).anchor);
  }
  return {
    images,
    charts,
    shapes,
    shapeOrder,
    shapeAnchors,
    hidesSome,
    comments: notes.flatMap((note): Array<SheetComment> => {
      const box = boxOf.get(note);
      // One without words is there only while its box is shown.
      if (note.comment.text === '' && !box?.shown) return [];
      return [{ ...note.comment, ...box }];
    }),
  };
}

/** A shape of a drawing with the words and the object its substream holds for it. */
interface DrawnShape {
  readonly shape: EscherShape;
  readonly words: TextObject | undefined;
  readonly object: ReturnType<typeof objectOf>;
}

// The texts and the objects of a substream follow the shapes that hold them, in the
// shapes' order, the hidden ones' and the groups' among them.
function withWords(
  shapes: ReadonlyArray<EscherShape>,
  records: ReadonlyArray<BiffRecord>,
): Array<DrawnShape> {
  const texts = gatherTextObjects(records);
  const objects = records.flatMap((r) => (r.type === REC.OBJ ? [objectOf(r.data)] : []));
  return shapes
    .map((shape) => ({
      shape,
      words: shape.hasText ? texts.shift() : undefined,
      object: shape.hasObject ? objects.shift() : undefined,
    }))
    .filter(({ shape }) => shape.isGroup !== true);
}

// A shape that is no picture, as it is drawn; undefined for one that draws nothing.
function paintedShape(
  { shape, words, object }: DrawnShape,
  { blips, resources, fonts }: Pick<DrawingContext, 'blips' | 'resources' | 'fonts'>,
  lose: SheetLoss,
): ShapeBlock | undefined {
  const control = object && CONTROL_KINDS.get(object.kind);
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
  if (!isDrawn(shape)) return undefined;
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
  return shapeBlockOf(shape, text, paint);
}

/**
 * What an author drew over a chart, which its substream holds as a sheet's holds its
 * own: 12843-1.xls comments its lines in callouts.
 *
 * @param records The chart's records.
 * @param frame   The size of the chart, in points.
 */
function shapesOver(
  records: ReadonlyArray<BiffRecord>,
  frame: { readonly widthPt: number; readonly heightPt: number },
  context: DrawingContext,
  lose: SheetLoss,
): Pick<Chart, 'shapesOver'> {
  const { blips, defaults, resources } = context;
  const drawing = concatBytes([...drawingParts(records)].map((p) => p.data));
  const { widthPt, heightPt } = frame;
  if (drawing.length === 0 || widthPt <= 0 || heightPt <= 0) return {};
  const over = withWords(parseChartShapes(drawing, frame, defaults), records).flatMap((drawn) => {
    const { shape } = drawn;
    if (shape.hidden === true) return [];
    if (!shape.rect) {
      if (isDrawn(shape))
        lose('dropped', FEATURES.shapes, 'a drawing in a chart that states no place is not drawn');
      return [];
    }
    const picture = shape.blipIndex === undefined ? undefined : blips[shape.blipIndex - 1];
    if (shape.blipIndex !== undefined && !picture) {
      lose('dropped', FEATURES.images, 'a picture whose image cannot be read is not drawn');
      return [];
    }
    const block = picture
      ? pictureShape(shape, resources.put(picture))
      : paintedShape(drawn, context, lose);
    if (!block) return [];
    const { float: _float, ...rest } = block;
    const { x, y, w, h } = shape.rect;
    const share = { x: x / widthPt, y: y / heightPt, width: w / widthPt, height: h / heightPt };
    return [{ shape: rest, ...share }];
  });
  return over.length > 0 ? { shapesOver: over } : {};
}

// A picture over a chart is a box it fills: a chart's shapes are all shapes.
function pictureShape(shape: EscherShape, imageResource: ResourceId): ShapeBlock {
  const crop = shape.crop ? { crop: shape.crop } : {};
  const fill: ShapeFill = { kind: 'picture', imageResource, ...crop };
  return shapeBlockOf({ ...shape, shapeType: 1 }, undefined, { fill });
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

// §2.5.143 FtCmo — the kind of object an Obj record is for and its number, which
// its first part says: the part's type and length, then the object's.
function objectOf(obj: Uint8Array): { kind: number; id: number } | undefined {
  return obj.length >= 8 && readU16(obj, 0) === 0x0015
    ? { kind: readU16(obj, 4), id: readU16(obj, 6) }
    : undefined;
}
const OBJECT_NOTE = 0x19;

// §2.4.181 Obj — an object that a click runs a macro for has an FtMacro, a picture
// that stands for something else an FtPictFmla, and its FtPioGrbit (§2.5.151) says
// what for. An object's parts each begin with their type and length.
const TEXT_FORMULA = 16; // §2.4.329 TxO, the length of its fmla
const OBJECT_PICTURE = 0x08;
const MACRO = 0x0004;
const PICTURE_FLAGS = 0x0008;
const PICTURE_SOURCE = 0x0009;
const FLAG_DDE = 0x02;
const FLAG_CONTROL = 0x10;
const FLAG_CAMERA = 0x80;
function behindObject(obj: Uint8Array): Array<string> {
  const object = objectOf(obj);
  const behind: Array<string> = [];
  let flags = 0;
  for (let at = 0; object && at + 4 <= obj.length; at += 4 + readU16(obj, at + 2)) {
    const type = readU16(obj, at);
    if (type === MACRO) behind.push('the macros its drawings run');
    if (type === PICTURE_FLAGS && at + 6 <= obj.length) flags = readU16(obj, at + 4);
    if (type === PICTURE_SOURCE && object.kind === OBJECT_PICTURE) behind.push(sourceOf(flags));
  }
  return behind;
}

function sourceOf(flags: number): string {
  if (flags & FLAG_CONTROL) return 'ActiveX controls behind their pictures';
  if (flags & FLAG_CAMERA) return 'links of pictures to the cells they show';
  if (flags & FLAG_DDE) return 'links of pictures to other programs';
  return 'the data of its embedded objects';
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
  let cellComments: XlsxPageSetup['cellComments'];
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
        // fNotes 0x20 ⇒ the notes print: fEndNotes 0x200 ⇒ after the sheet, else
        // where the sheet shows them.
        if ((grbit & 0x0020) !== 0) cellComments = (grbit & 0x0200) !== 0 ? 'atEnd' : 'asDisplayed';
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
    ...(cellComments !== undefined ? { cellComments } : {}),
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

/** A sheet of the workbook: its name, and its place among `SheetDoc.sheets` or -1. */
interface NamedSheet {
  readonly name: string;
  readonly at: number;
}

// Lbl's flags: a macro's name, a macro sheet's or a Visual Basic one's, and a
// name of Excel's own, stored as one character.
const LBL_MACRO = 0x000e;
const LBL_BUILTIN = 0x0020;
const LBL_NAME = 14;

// The workbook's Lbl (defined-name) records → DefinedName[] in the same shape the
// OOXML reader produces, so the projection resolves print areas / titles (and the
// writer round-trips named ranges) identically.
function buildDefinedNames(
  lblRecords: ReadonlyArray<Uint8Array>,
  sheets: ReadonlyArray<NamedSheet>,
  formulas: FormulaBook,
): Array<DefinedName> {
  const out: Array<DefinedName> = [];
  for (const d of lblRecords) {
    const dn = parseLbl(d, sheets, formulas);
    if (dn) out.push(dn);
  }
  return out;
}

// A Lbl record's own name and the end of it, or undefined for one of Excel's that
// means nothing here.
function lblName(d: Uint8Array): { readonly name: string; readonly end: number } | undefined {
  if (d.length < LBL_NAME + 1) return undefined;
  const cch = d[3]!;
  const highByte = (d[LBL_NAME]! & 0x01) !== 0;
  const start = LBL_NAME + 1;
  const end = start + cch * (highByte ? 2 : 1);
  const name =
    (readU16(d, 0) & LBL_BUILTIN) !== 0
      ? BUILTIN_NAMES.get(highByte ? readU16(d, start) : (d[start] ?? 0xff))
      : decodeChars(d, start, cch, highByte);
  return name ? { name, end } : undefined;
}

// One Lbl record (§2.4.150) → a DefinedName, or undefined where it is one of
// Excel's own or a macro's, holds a formula this has no words for, or belongs to a
// sheet that is not read. Layout: grbit(2) chKey(1) cch(1) cce(2) reserved(2)
// itab(2) reserved(4) then the Name (XLUnicodeStringNoCch: flags(1) + chars) then
// the rgce formula.
function parseLbl(
  d: Uint8Array,
  sheets: ReadonlyArray<NamedSheet>,
  formulas: FormulaBook,
): DefinedName | undefined {
  const own = lblName(d);
  // `_xlfn.` names are the functions of a later Excel, by which a formula calls them.
  if (!own || (readU16(d, 0) & LBL_MACRO) !== 0 || own.name.startsWith('_xlfn.')) return undefined;
  // The 1-based itab counts every BoundSheet8; localSheetId counts the sheets
  // SheetDoc.sheets holds (worksheets and chart sheets).
  const itab = readU16(d, 8);
  const home = itab > 0 ? sheets[itab - 1] : undefined;
  if (itab > 0 && (home === undefined || home.at < 0)) return undefined;
  const value = biffFormulaText(
    d.subarray(own.end, Math.min(d.length, own.end + readU16(d, 4))),
    // What a sheet prints is on that sheet.
    { ...formulas, sheet: (ixti) => formulas.sheet(ixti) ?? home?.name },
    undefined,
    true,
  );
  if (value === undefined) return undefined;
  return { name: own.name, value, ...(home ? { localSheetId: home.at } : {}) };
}

// What is read of a table and of an autofilter: their cells, and the rows a filter
// hides, which are hidden rows. A table's style (List12) is not drawn.
function loseFilters(records: ReadonlyArray<BiffRecord>, lose: SheetLoss): void {
  const tables = records.filter(({ type }) => type === REC.FEATURE11 || type === REC.FEATURE12);
  if (tables.length > 0) {
    lose(
      'degraded',
      FEATURES.cellFormatting,
      `${tables.length} Excel table(s) are read as cells: the style they are drawn in is not`,
    );
  }
  if (records.some(({ type }) => type === REC.AUTOFILTERINFO)) {
    lose(
      'degraded',
      FEATURES.cellFormatting,
      'an autofilter is read as the rows it hides: its buttons and criteria are not',
    );
  }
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
function parseDataValidations(
  records: ReadonlyArray<BiffRecord>,
  formulas: FormulaBook,
): Array<DataValidation> {
  const out: Array<DataValidation> = [];
  for (const r of records) {
    if (r.type === REC.DV) {
      const dv = parseDv(r.data, formulas);
      if (dv) out.push(dv);
    }
  }
  return out;
}

// One DV record (§2.4.82) → a DataValidation, or undefined when structurally short
// (missing, never wrong). Layout: dwDvFlags(u32), four XLUnicodeStrings
// (promptTitle/errorTitle/prompt/error), two DVParsedFormulas (cce + unused +
// rgce), then a SqRefU (count + Ref8U array).
function parseDv(d: Uint8Array, formulas: FormulaBook): DataValidation | undefined {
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
  off += 4;
  const rgce2 = d.subarray(off, Math.min(d.length, off + cce2));
  off += cce2;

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

  // Relative references are written for the topmost row and the leftmost column of
  // all the cells, as an .xlsx writes them.
  const origin = {
    row: Math.min(...ranges.map((r) => r.startRow)),
    column: Math.min(...ranges.map((r) => r.startColumn)),
  };
  const first = biffFormulaText(rgce1, formulas, origin);
  // A list typed into the dialog has a NUL between its entries (fStrLookup).
  const formula1 = (flags & 0x80) !== 0 ? first?.replaceAll('\0', ',') : first;
  const formula2 = biffFormulaText(rgce2, formulas, origin);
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
    ...(formula2 ? { formula2 } : {}),
  };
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

/** A cell's note: its cell, the number of the object that is its box, and what it says. */
interface ReadNote {
  readonly row: number;
  readonly column: number;
  readonly object: number;
  readonly comment: SheetComment;
}

// Cell comments (XLS-11): a Note (0x1C) gives the cell + author + idObj; its text
// lives in the Txo of the Obj whose FtCmo id matches idObj (ot 0x19 = comment).
// Join on the shared object id (POI's HSSFComment key), not record adjacency, so
// a non-comment Obj interleaved in the drawing block can't desync the text.
function parseNotes(records: ReadonlyArray<BiffRecord>): Array<ReadNote> {
  const textByObj = new Map<number, string>();
  let pendingObjId: number | undefined;
  const notes: Array<{ idObj: number; rw: number; col: number; author: string }> = [];

  for (let i = 0; i < records.length; i++) {
    const r = records[i]!;
    const d = r.data;
    if (r.type === REC.OBJ) {
      // FtCmo: ft 0x15 @0, cb @2, ot @4 (0x19 = comment), id @6.
      pendingObjId = objectOf(d)?.kind === OBJECT_NOTE ? objectOf(d)?.id : undefined;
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

  return notes.map((n) => ({
    row: n.rw,
    column: n.col,
    object: n.idObj,
    comment: {
      ref: `${columnLetters(n.col)}${n.rw + 1}`,
      ...(n.author.length > 0 ? { author: n.author } : {}),
      text: textByObj.get(n.idObj) ?? '',
      threaded: false,
    },
  }));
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

// A note's shape → its box, with what it is drawn as where it is shown.
function noteBoxOf(
  s: EscherShape,
  words: TextObject | undefined,
  drawn: ShapeBlock | undefined,
  corner: { readonly x: number; readonly y: number },
): SheetNoteBox {
  const { x, y, w, h } = s.rect ?? UNPLACED;
  const textAlign = NOTE_ACROSS.get(words?.across ?? 0);
  const textAnchor = NOTE_DOWN.get(words?.down ?? 0);
  return {
    xPt: x,
    yPt: y,
    widthPt: w,
    heightPt: h,
    ...(textAlign ? { textAlign } : {}),
    ...(textAnchor ? { textAnchor } : {}),
    cornerXPt: corner.x,
    cornerYPt: corner.y,
    fillHex: s.paint.fillHex ?? 'FFFFFF',
    lineHex: s.paint.line?.colorHex ?? '000000',
    shadow: s.castsShadow === true,
    ...(drawn ? { drawn } : {}),
  };
}

// §2.4.329 TxO, hAlignment and vAlignment, where a note says other than usual.
const NOTE_ACROSS: ReadonlyMap<number, SheetNoteBox['textAlign']> = new Map([
  [2, 'center'],
  [3, 'right'],
]);
const NOTE_DOWN: ReadonlyMap<number, SheetNoteBox['textAnchor']> = new Map([
  [2, 'ctr'],
  [3, 'b'],
]);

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
    ...(s.crop ? { crop: s.crop } : {}),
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
  /** The upper right corner of a cell, or of the merge that begins there. */
  readonly cornerOf: (row: number, column: number) => { readonly x: number; readonly y: number };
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
  const ends = (a: EscherAnchor): SheetCellAnchor & { readonly to: SheetCellPoint } => ({
    from: cell(a.col1, a.dx1, a.row1, a.dy1),
    to: cell(a.col2, a.dx2, a.row2, a.dy2),
    ...(a.editAs ? { editAs: a.editAs } : {}),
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
    cornerOf: (row, column) => {
      const merge = grid.merges.find((m) => m.startRow === row && m.startColumn === column);
      return { x: beforeCol((merge?.endColumn ?? column) + 1), y: beforeRow(row) };
    },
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

// §2.4.127 — a cell's formula stands in its record, or in one of its own where
// many cells have the same (SHRFMLA) or one fills many (ARRAY): PtgExp names the
// cell it follows. A table of trials (PtgTbl) is spelled out nowhere.
function sheetFormulas(
  records: ReadonlyArray<BiffRecord>,
  book: FormulaBook,
): (formula: Uint8Array, cell: FormulaCell) => CellFormula | undefined {
  const own = new Map<string, { readonly data: Uint8Array; readonly array: boolean }>();
  const key = (row: number, column: number): string => `${row},${column}`;
  let last = '';
  for (const { type, data } of records) {
    if (type === REC.FORMULA && data.length >= 4) last = key(readU16(data, 0), readU16(data, 2));
    else if (type === REC.SHRFMLA && data.length >= 10) own.set(last, { data, array: false });
    else if (type === REC.ARRAY && data.length >= 14) own.set(last, { data, array: true });
  }
  const text = (
    data: Uint8Array,
    lengthAt: number,
    cell: FormulaCell,
  ): { readonly text?: string } => {
    const from = lengthAt + 2;
    const formula = biffFormulaText(
      data.subarray(from, from + readU16(data, lengthAt)),
      book,
      cell,
    );
    return formula === undefined ? {} : { text: formula };
  };
  return (data, cell) => {
    if (data.length < 24) return {};
    if (data[22] !== PTG_EXP || data.length < 27) return text(data, 20, cell);
    const at = key(readU16(data, 23), readU16(data, 25));
    const shared = own.get(at);
    if (!shared) return {};
    if (!shared.array) return text(shared.data, 8, cell);
    // The other cells of an array have the results alone.
    if (at !== key(cell.row, cell.column)) return undefined;
    return {
      ...text(shared.data, 12, cell),
      range: {
        startRow: readU16(shared.data, 0),
        endRow: readU16(shared.data, 2),
        startColumn: shared.data[4] ?? 0,
        endColumn: shared.data[5] ?? 0,
      },
    };
  };
}

/** §2.5.198.58 PtgExp — the formula is in the record that follows the cell it names. */
const PTG_EXP = 0x01;

// §2.4.127 FORMULA — the cached result. When the last two bytes are 0xFFFF the
// result is non-numeric: a string (the following STRING record), a boolean, an
// error, or blank; otherwise the 8 bytes are an IEEE double.
function formulaCell(d: Uint8Array, next: BiffRecord | undefined): WorksheetCell {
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
    // 3 is a text without a character: `=""`. The cell has its format and its formula.
    return { column: col, row, type: 'str', rawValue: '', styleIndex: style };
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
