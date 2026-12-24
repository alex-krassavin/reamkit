// Excel print model + grid→Flow projection (ECMA-376 §18.2/§18.3/§18.8).
//
// Everything that turns a parsed worksheet into Flow body elements lives here:
// page setup (paper size, orientation, margins, scale/fitToPage), print area
// and Print_Titles resolution, gridline policy, manual breaks, and the cell
// grid → Table projection with merge handling and style interpretation.
//
// This is reader-side knowledge: the xlsx reader composes these to build a
// FlowDoc. The PDF converter consumes the FlowDoc and knows nothing about
// worksheets (oop-design §5.1 — this move broke the reader↔converter cycle).

import type {
  Alignment,
  BodyElement,
  Border,
  BorderStyle,
  CellBorders,
  CellCut,
  CellDataBar,
  CellIcon,
  CellNoteFlag,
  CellProperties,
  CellShading,
  CellSparkline,
  PageMargins,
  PageSize,
  ParagraphProperties,
  Run,
  RunProperties,
  SectionProperties,
  SpannedRules,
  Table,
  TableCell,
  TableOverlay,
  TableProperties,
  TableReach,
  TableRow,
  TurnedCellText,
} from '@/core/document-model';
import type {
  CellRange,
  CellType,
  DataValidation,
  DefinedName,
  MergedRange,
  ParsedWorksheet,
  SheetRichRun,
  WorksheetCell,
  XlsxBorder,
  XlsxBorderEdge,
  XlsxBorderStyleName,
  XlsxCellXf,
  XlsxFont,
  XlsxHorizontalAlign,
  XlsxPageMargins,
  XlsxPageSetup,
  XlsxStyles,
} from '@/excel';
import type { ExcelTable, TableStyleElementType } from '@/core/spreadsheet-model';
import type { CellConditionalFormatter, CfOverride } from '@/excel/conditional-format';
import type { SheetHyperlink, SheetSlicer } from '@/core/ir/sheet';
import type { Loss } from '@/core/ir/loss';
import type { Pt } from '@/core/ir';
import type { DrawingBox, SeatedWords, WordsAcross } from '@/excel/column-bands';
import type { FormattedValue, NumberFormatPart } from '@/core/number-format';
import type { Underlined } from '@/excel/underline';
import { piecesOf } from '@/excel/shared-strings-parser';
import { FEATURES } from '@/core/ir/features';
import { eighthPtToPt, halfPtToPt, pt, twipsToPt } from '@/core/ir';
import { firstStrongDirection } from '@/core/bidi';
import { langOfCharset } from '@/core/fonts/scripts';
import {
  applyTextFormat,
  formatNumberParts,
  formatTextParts,
  numberFormatCode,
} from '@/core/number-format';
import {
  applyNumberFormat,
  generalToWidth,
  numberFormatColorHex,
  parseAreaRef,
  parseTitleColumnRange,
  parseTitleRowRange,
} from '@/excel';
import {
  ESTIMATE_SLACK,
  HEADING_COL_TWIPS,
  bandedTables,
  computeColumnBands,
  withHeadingBand,
  wordsFromBeside,
} from '@/excel/column-bands';
import { buildConditionalFormatter, mirroredDataBar } from '@/excel/conditional-format';
import { drawnUnderline, isForAccounts } from '@/excel/underline';
import { withSheetSymbolsRead } from '@/excel/symbol-words';

/**
 * Excel "character width" → twips: the default font's Maximum Digit Width,
 * ~7 px at 96 DPI ≈ 5.25 pt ≈ 105 twips.
 */
export const TWIPS_PER_EXCEL_CHAR = 105;

/** The point size {@link TWIPS_PER_EXCEL_CHAR} was measured at (Excel's default). */
const DEFAULT_FONT_PT = 11;

/**
 * ECMA-376 §18.3.1.13 — a `<col width>` measures characters of text, and the
 * rendered column is that many Maximum Digit Widths PLUS a fixed 5-pixel
 * padding: `px = chars × MDW + 5`. 5 px at 96 DPI = 3.75 pt = 75 twips.
 *
 * Omitting it made every column 75 twips narrow, which compounds: on a sheet of
 * equal 12-character columns the third one landed ~37 pt left of where
 * LibreOffice puts it. That {@link DEFAULT_COL_TWIPS} below is 960 is the proof
 * the padding belongs — 8.43 characters only reaches Excel's documented 64 px
 * default with it (8.43 × 7 + 5 = 64.01 px = 48.01 pt = 960 twips), so the
 * default was derived from the full formula while the explicit path dropped it.
 */
export const COL_PADDING_TWIPS = 75;

/**
 * How far past the content a value-less but PAINTED cell may push the used
 * range. A legend or a colour key sits a handful of columns off the data; a
 * whole-row style reaches column XFD. The distance is what tells them apart.
 */
const PAINT_REACH_COLUMNS = 64;
const PAINT_REACH_ROWS = 512;

/** §18.3.1.73 — how many rows SpreadsheetML defines. */
const SHEET_MAX_ROWS = 1_048_576;

/** One screen pixel at 96 DPI, in twips — the unit Excel's width formula works in. */
const TWIPS_PER_PIXEL = 15;

/**
 * §18.3.1.13 — a `<col width>` in twips.
 *
 * The padding above is the formula for a column at least one character wide.
 * Excel documents a SEPARATE one below that: `px = Trunc(width × MDW + 0.5)`,
 * with no padding at all. It matters because the padding is a constant: on a
 * form drawn over a fine grid — tdf118668.xlsx rules 168 columns of 0.855
 * characters — 3.75pt of padding nearly doubles a 4.5pt column, and the sheet
 * came out 1384pt wide against the reference's 754, so it paginated across two
 * pages where every reader prints one.
 *
 * @param chars     The declared width in characters.
 * @param charTwips The Maximum Digit Width, in twips.
 * @returns The rendered column width in twips.
 */
export function columnTwips(chars: number, charTwips: number): number {
  return columnTwipsOf(chars, charTwips);
}

/**
 * How far the first `count` rows (or columns) of a sheet reach, in twips: each
 * the default unless the sheet gives it a size of its own.
 *
 * @param count        How many tracks, from the first.
 * @param defaultTwips The size of a track the sheet says nothing about.
 * @param sized        The tracks it does size, by 0-based index.
 * @returns Their total.
 */
/**
 * §20.5 — the part of the sheet a printed table shows, for the drawings over
 * it (TableOverlay); empty until the drawings are put in. Nothing on a screen,
 * which draws them over the whole sheet as it is.
 *
 * @param sheetLeftPt Where the table's first column stands on the sheet.
 * @param columns     The widths of the sheet's columns it prints.
 * @param leftPt      Where those begin in the table — past a row-number column.
 * @returns The frame to spread into the table, or nothing.
 */
function sheetFrame(
  sheetLeftPt: number | undefined,
  columns: ReadonlyArray<number>,
  leftPt: number,
): { overlay?: TableOverlay } {
  if (sheetLeftPt === undefined) return {};
  return {
    overlay: {
      sheetLeftPt: pt(sheetLeftPt),
      widthPt: pt(columns.reduce((sum, w) => sum + w, 0)),
      leftPt: pt(leftPt),
      drawings: [],
    },
  };
}

/** The drawings' boxes at the print scale. */
function scaledBoxes(
  boxes: ReadonlyArray<DrawingBox> | undefined,
  scale: number,
): Array<DrawingBox> {
  return (boxes ?? []).map((b) => ({
    xPt: b.xPt * scale,
    yPt: b.yPt * scale,
    widthPt: b.widthPt * scale,
    heightPt: b.heightPt * scale,
  }));
}

function tracksBeforeTwips(
  count: number,
  defaultTwips: number,
  sized: ReadonlyArray<{ readonly index: number; readonly twips: number }>,
): number {
  let total = count * defaultTwips;
  const seen = new Set<number>();
  for (const t of sized) {
    if (t.index >= count || seen.has(t.index)) continue;
    seen.add(t.index);
    total += t.twips - defaultTwips;
  }
  return total;
}

/** How far it is from the start of one column or row to that of another, in twips. */
type TrackSpan = (from: number, to: number) => number;

/**
 * A sheet's columns or rows, to be measured across: {@link tracksBeforeTwips} for
 * many questions about one sheet.
 *
 * @param defaultTwips What one takes that no range sizes.
 * @param sized        The sized ones, the first of a repeated index counting.
 * @returns The measure.
 */
function trackSpans(
  defaultTwips: number,
  sized: ReadonlyArray<{ readonly first: number; readonly last: number; readonly twips: number }>,
): TrackSpan {
  // Each range with what those before it differ from the default by, together.
  const ranges: Array<{ first: number; last: number; twips: number; extra: number }> = [];
  let extra = 0;
  let next = 0;
  for (const { first, last, twips } of [...sized].sort((a, b) => a.first - b.first)) {
    const from = Math.max(first, next);
    if (last < from) continue;
    ranges.push({ first: from, last, twips, extra });
    extra += (last - from + 1) * (twips - defaultTwips);
    next = last + 1;
  }
  const before = (index: number): number => {
    let [low, high] = [0, ranges.length];
    while (low < high) {
      const mid = (low + high) >> 1;
      if (ranges[mid]!.first < index) low = mid + 1;
      else high = mid;
    }
    const at = ranges[low - 1];
    if (!at) return index * defaultTwips;
    const within = Math.min(index, at.last + 1) - at.first;
    return index * defaultTwips + at.extra + within * (at.twips - defaultTwips);
  };
  return (from, to) => before(to) - before(from);
}

/**
 * §18.3.1.81 — the DEFAULT column, in twips: the sheet's `defaultColWidth`
 * where it declares one — a stored width, padding included — and otherwise
 * `baseColWidth` digits and their padding, rounded up to Excel's step of eight
 * pixels. Padding a `baseColWidth` twice once stood in for that rounding: it
 * gives 47668.xlsx's 80px as well, and nothing else.
 *
 * @param worksheet The sheet.
 * @param charTwips The Maximum Digit Width, in twips.
 * @returns The default column width in twips.
 */
export function defaultColumnTwips(worksheet: ParsedWorksheet, charTwips: number): number {
  if (worksheet.defaultColWidthChars !== undefined) {
    return columnTwipsOf(worksheet.defaultColWidthChars, charTwips);
  }
  // `baseColWidth` digits (8 unless the sheet says otherwise) and the 5px of
  // padding — rounded UP to a multiple of eight pixels, which is the step
  // Excel's default column moves in. Calibri's 8 × 7 + 5 = 61px is the
  // famous 64; 47668.xlsx's `baseColWidth="10"` is 75px and Excel's own
  // cached extent beside it says 80; 55745.xlsx's 宋体 11 columns are 72px.
  const base = worksheet.baseColWidthChars ?? DEFAULT_BASE_COL_CHARS;
  const px = (base * charTwips + COL_PADDING_TWIPS) / TWIPS_PER_PIXEL;
  return Math.ceil(px / 8) * 8 * TWIPS_PER_PIXEL;
}

function columnTwipsOf(chars: number, charTwips: number): number {
  const mdwPx = charTwips / TWIPS_PER_PIXEL;
  if (chars >= 1 && mdwPx > 0) {
    // §18.3.1.13's own inverse. The stored `width` ALREADY carries the padding
    // — the forward formula is `Truncate([chars × MDW + 5] / MDW × 256) / 256`,
    // so the 5px is inside the number and adding it again on the way out made
    // every explicitly sized column 5px too wide. Excel's documented default
    // proves it both ways: 8.43 characters in the UI is written `9.140625`, and
    // 9.140625 × 7 is the documented 64px. Padding that gave 69.
    const px = Math.trunc(((256 * chars + Math.trunc(128 / mdwPx)) / 256) * mdwPx);
    return px * TWIPS_PER_PIXEL;
  }
  const px = Math.trunc((chars * charTwips) / TWIPS_PER_PIXEL + 0.5);
  return px * TWIPS_PER_PIXEL;
}

/**
 * Excel insets a cell's text by ~2 px each side (1.5 pt at 96 DPI). The layout
 * engine's default is a word processor's 108 twips (5.4 pt), which is nearly
 * four times as much.
 */
const EXCEL_CELL_INSET_PT = 1.5;

/**
 * How high Excel lets a row be, and so how high one gets that grows with its
 * text. Excel for Mac prints a row of a text of thirty lines 381 to 382 pt high
 * where a line is 14, as it prints a row of 15 pt: 409.5 (probe hgt1).
 */
const EXCEL_TALLEST_ROW_PT = 409.5;

/**
 * Excel's default column width is 8.43 "characters" ≈ 64px ≈ 960 twips. Used for
 * columns without an explicit `<col width="..">`.
 */
export const DEFAULT_COL_TWIPS = 960;

/** §18.3.1.81 `baseColWidth` — the digits a default column holds when the sheet does not say. */
const DEFAULT_BASE_COL_CHARS = 8;

/**
 * The column-width unit in twips: the Maximum Digit Width of the font the
 * document is rendered in (§18.3.1.13), or Excel's own 7 px when the caller has
 * not measured one.
 */
/**
 * The digit advance, as a fraction of the em, of the faces a spreadsheet names
 * for its normal style.
 *
 * Read off each face's `hmtx` for `0`–`9`; the metric-compatible substitutes
 * are listed beside their originals because a file naming one is measured in
 * the other's unit by every reader that has to substitute.
 *
 * Every Latin entry here is measured. A third number, where there is one, is
 * what Excel adds in whole pixels to the digit it measures (see the CJK entry).
 */
const DIGIT_EM: ReadonlyArray<readonly [RegExp, number, number?]> = [
  [/^(calibri|carlito)$/i, 1038 / 2048],
  [/^(arial|helvetica|liberation sans|arimo|arial unicode ms)$/i, 1139 / 2048],
  [/^(times new roman|liberation serif|tinos)$/i, 1024 / 2048],
  [/^(tahoma)$/i, 1118 / 2048],
  [/^(verdana)$/i, 1302 / 2048],
  [/^(courier new|liberation mono|cousine)$/i, 1229 / 2048],
  [/^(dejavu sans)$/i, 1303 / 2048],
  // A CJK face keeps its Latin digits HALF-WIDTH — half the em, where a Latin
  // face's is a little over a half. Unknown, they fell back to Excel's 7px and
  // 12843-1's twelve-point PMingLiU columns came out 14 % narrow.
  //
  // And Excel takes a pixel MORE than that half em, as three of its own files
  // say. 45540_form_Footer.xlsx (宋体 12, a half em of 8px) keeps a check box
  // anchored at column F + 3px with `margin-left:180.75pt` beside it — Excel's
  // absolute answer — and columns A…E come to that 238px only at a digit of
  // 9px; F…G confirm it. 55745.xlsx (宋体 11, 7.33px) puts six default columns
  // at 432px: 72 apiece, 8 × 8 + 5 rounded up to eight pixels — a digit of 8.
  // Japanese Excel's default column is 72px in ＭＳ Ｐゴシック 11 alike
  // (54524.xlsx's `width="9"`). Truncated and one more: 8, 9 and 8. LibreOffice
  // measures 12843-1's twelve-point PMingLiU at 8.92px, the same 9.
  [
    new RegExp(
      '^(' +
        '新細明體|細明體|pmingliu|mingliu|標楷體|dfkai-sb' + // Traditional Chinese
        '|宋体|新宋体|simsun|nsimsun|黑体|simhei|微软雅黑|microsoft yahei' + // Simplified
        '|微軟正黑體|microsoft jhenghei' +
        '|ＭＳ [Ｐ]?明朝|ＭＳ [Ｐ]?ゴシック|ms [p]?mincho|ms [p]?gothic|meiryo|メイリオ|游ゴシック|yu gothic' + // Japanese
        '|굴림체?|gulim(che)?|돋움체?|dotum(che)?|바탕체?|batang(che)?|맑은 고딕|malgun gothic' + // Korean
        ')$',
      'iu',
    ),
    1024 / 2048,
    1,
  ],
];

/** A digit of a face we do not know, as a fraction of the em: about that of Arial and of Tahoma. */
const USUAL_DIGIT_EM = 0.55;

/**
 * How wide a digit of a face is, as a fraction of the em.
 *
 * @param face The face's name, or `undefined` where the file names none.
 * @returns Its digit, or the usual one where we do not know the face.
 */
export function digitEm(face: string | undefined): number {
  const name = face?.trim() ?? '';
  return DIGIT_EM.find(([re]) => re.test(name))?.[1] ?? USUAL_DIGIT_EM;
}

/**
 * The space advance, as a fraction of the em, of the faces a spreadsheet names
 * for its normal style — §18.8.1 measures a cell's indent in them. Read off
 * each face's `hmtx` for U+0020, the metric twins beside their originals; a
 * face not listed takes a quarter em, which is where most spaces sit.
 */
const SPACE_EM: ReadonlyArray<readonly [RegExp, number]> = [
  [/^(calibri|carlito)$/i, 463 / 2048],
  [/^(arial|helvetica|liberation sans|arimo|arial unicode ms)$/i, 569 / 2048],
  [/^(times new roman|liberation serif|tinos)$/i, 512 / 2048],
  [/^(cambria|caladea)$/i, 220 / 1000],
  [/^(tahoma)$/i, 640 / 2048],
  [/^(verdana)$/i, 720 / 2048],
  [/^(dejavu sans)$/i, 651 / 2048],
];

/**
 * One level of §18.8.1's `indent`, in twips: "an increment of 1 represents 3
 * spaces … of the normal style font". It was counted in DIGITS, three of them,
 * which is twice as far — simple-monthly-budget.xlsx indents its "Amount"
 * headings two levels and we set them 31.5pt in where LibreOffice sets them
 * 15pt (it measures 7.49pt a level in Calibri 11, 8.39pt in Arial 10: three
 * spaces of each).
 *
 * @param styles The workbook's styles; the first font is the normal style's.
 * @returns The width of one indent level, in twips.
 */
function indentLevelTwips(styles: XlsxStyles): number {
  const font = styles.fonts[0];
  const size =
    font?.sizePt !== undefined && Number.isFinite(font.sizePt) && font.sizePt > 0
      ? font.sizePt
      : DEFAULT_FONT_PT;
  const name = font?.name?.trim() ?? '';
  const em = SPACE_EM.find(([re]) => re.test(name))?.[1] ?? 0.25;
  return Math.round(3 * em * size * TWIPS_PER_POINT);
}

/**
 * §18.3.1.13 — the Maximum Digit Width, in twips, of the normal style's font.
 *
 * "The number of characters of the maximum digit width of the numbers 0, 1,
 * 2, …, 9 **as rendered in the normal style's font**" — the unit is bound to
 * that face at that size, and Excel takes it in whole screen pixels. This used
 * to test only whether the file NAMED a font and hand every named one Excel's
 * 7px: right for the Calibri 11 and Arial 10 the note below cites, wrong for
 * anything else. 55850.xlsx and 55927.xlsx are Arial ELEVEN, whose digit is
 * 8px, so their columns came out 14% narrow and both files lost the last
 * character of every date. A face we do not know keeps the old 7px rather than
 * a guess.
 *
 * @param name   The normal style's font name.
 * @param sizePt Its size in points; 11 when the file omits one.
 * @returns The Maximum Digit Width in twips.
 */
function maximumDigitTwips(name: string, sizePt: number | undefined): number {
  const size = sizePt !== undefined && Number.isFinite(sizePt) && sizePt > 0 ? sizePt : 11;
  const face = DIGIT_EM.find(([re]) => re.test(name.trim()));
  if (face === undefined) return TWIPS_PER_EXCEL_CHAR;
  const [, em, extraPx = 0] = face;
  // Points to 96-DPI pixels, then down to whole pixels the way Excel's own
  // width formulas do — Calibri 11 is 7.43px and Excel's unit is 7.
  const px = Math.trunc(em * size * (96 / 72)) + extraPx;
  return px > 0 ? px * TWIPS_PER_PIXEL : TWIPS_PER_EXCEL_CHAR;
}

/**
 * §18.3.1.13 — the unit a sheet's columns are measured in: the Maximum Digit
 * Width of the workbook's Normal font, in twips — the font's own where the
 * workbook names it, the face we render with where it names none. A drawing's
 * anchor counts columns in the same unit, or it lands beside the cells it is
 * anchored to: 45540_form_Footer.xlsx sets its form in 宋体 12, whose digit
 * is 8px, and anchored at Excel's 7px its check boxes stood a column off
 * their labels.
 *
 * @param styles       The workbook's styles (its first font is the Normal style's).
 * @param digitWidthPt The render font's digit width, for a workbook that names no font.
 * @returns The unit, in twips.
 */
export function columnUnitTwips(styles: XlsxStyles, digitWidthPt?: number): number {
  const font = styles.fonts[0];
  return font?.name === undefined
    ? digitTwips(digitWidthPt)
    : maximumDigitTwips(font.name, font.sizePt);
}

function digitTwips(digitWidthPt: number | undefined): number {
  if (digitWidthPt === undefined || !Number.isFinite(digitWidthPt) || digitWidthPt <= 0) {
    return TWIPS_PER_EXCEL_CHAR;
  }
  return digitWidthPt * TWIPS_PER_POINT;
}

/**
 * ECMA-376 §18.3.1.81 — the row height Excel uses when a sheet declares no
 * `<sheetFormatPr defaultRowHeight>`: 15pt, the line height of its default
 * theme font (Calibri 11). Independent of whatever font we end up rendering
 * with — the height belongs to the document, not to the typesetter.
 */
const EXCEL_DEFAULT_ROW_HEIGHT_PT = 15;

/**
 * The same height for a workbook whose Normal style names another size —
 * Excel's own table, which is not proportional because the height is a line
 * height and a font's leading is not proportional to its body.
 *
 * A workbook written before Calibri says Arial 10 and no `defaultRowHeight`,
 * and every one of its rows is 12.75pt: tdf100709.xlsx fits twenty of them on
 * the page where our 15pt fitted fourteen and pushed the rest onto a second.
 */
const EXCEL_ROW_HEIGHT_BY_FONT_PT: ReadonlyMap<number, number> = new Map([
  [8, 11],
  [9, 12],
  [10, 12.75],
  [11, 15],
  [12, 15.75],
  [14, 18],
]);

/**
 * The row height a sheet that declares none inherits from the workbook's
 * Normal font. Sizes outside Excel's table scale from its 10pt entry and snap
 * up to the 0.75pt grid row heights are stored on (one pixel at 96 dpi).
 *
 * @param fontPt The Normal style's font size, or undefined if unknown.
 * @returns The default row height in points.
 */
export function defaultRowHeightPtFor(fontPt: number | undefined): number {
  if (fontPt === undefined || !Number.isFinite(fontPt) || fontPt <= 0) {
    return EXCEL_DEFAULT_ROW_HEIGHT_PT;
  }
  const known = EXCEL_ROW_HEIGHT_BY_FONT_PT.get(fontPt);
  if (known !== undefined) return known;
  return Math.ceil((fontPt * 12.75) / 10 / 0.75) * 0.75;
}

/**
 * Excel's default row height is ~15pt = 300 twips. Used (for the `fitToHeight`
 * estimate) for rows without an explicit `<row ht="..">`.
 */
export const DEFAULT_ROW_TWIPS = 300;

// 1 point = 20 twips (Word/Excel unit conversion).
const TWIPS_PER_POINT = 20;

// 1 inch = 1440 twips.
const TWIPS_PER_INCH = 1440;

// ECMA-376 Part 1 §18.3.1.63 — pageSetup paperSize enumeration. Values map
// to twip-precision width × height (portrait). Landscape swaps the pair.
// Only the common sizes; anything else falls back to A4.
const PAPER_SIZES_TWIPS: ReadonlyMap<number, readonly [number, number]> = new Map([
  [1, [12240, 15840]], // Letter 8.5" × 11"
  [3, [15840, 24480]], // Tabloid 11" × 17"
  [5, [12240, 20160]], // Legal 8.5" × 14"
  [8, [16838, 23811]], // A3 297mm × 420mm
  [9, [11906, 16838]], // A4 210mm × 297mm
  [11, [8392, 11906]], // A5 148mm × 210mm
  [70, [5953, 8392]], // A6 105mm × 148mm
]);
// A sheet with no `<pageSetup>` is emitted onto the renderer's own A4 default,
// which is 595 x 842 pt — not ISO A4's 595.276 x 841.89. Measuring the printable
// width against the table's 11906 twips left the layout 6 twips of width the
// page it lands on does not have, and 57362.xlsx banded a column into the first
// page that both references put on the second.
const DEFAULT_PAPER_TWIPS: readonly [number, number] = [11900, 16840];

/**
 * Build the page section (paper size + margins) from a worksheet's `<pageSetup>`
 * / `<pageMargins>`.
 *
 * Margins are always set, to Excel's own defaults when the worksheet declares
 * none (§18.3.1.62) — the renderer's fallback is a word processor's inch, which
 * is not what a spreadsheet prints. The paper size is left unset when the
 * worksheet names none, because there the file genuinely holds no answer: Excel
 * picks by locale and printer, and the renderer's deterministic A4 is as good
 * as anything we could invent.
 */
export function sectionFromWorksheet(worksheet: ParsedWorksheet): SectionProperties {
  const pageSize = pageSizeFromSetup(worksheet.pageSetup);
  return {
    ...(pageSize ? { pageSize } : {}),
    // Always set: a worksheet that omits <pageMargins> still prints with
    // Excel's margins, not a word processor's.
    margins: marginsFromXlsx(worksheet.pageMargins),
    headers: [],
    footers: [],
  };
}

function pageSizeFromSetup(setup: XlsxPageSetup | undefined): PageSize | undefined {
  if (!setup) return undefined;
  const paper =
    setup.paperSize !== undefined
      ? (PAPER_SIZES_TWIPS.get(setup.paperSize) ?? DEFAULT_PAPER_TWIPS)
      : DEFAULT_PAPER_TWIPS;
  const [w, h] = setup.orientation === 'landscape' ? [paper[1], paper[0]] : paper;
  const orientation = setup.orientation === 'landscape' ? 'landscape' : 'portrait';
  // Only emit a PageSize when paperSize or a non-default orientation was set;
  // otherwise let the renderer apply its A4 default.
  if (setup.paperSize === undefined && setup.orientation !== 'landscape') return undefined;
  return { width: twipsToPt(w), height: twipsToPt(h), orientation };
}

/**
 * ECMA-376 §18.3.1.62 — the page margins Excel writes when the user has not
 * touched them, in inches. A worksheet may omit `<pageMargins>` entirely, and
 * falling through to the renderer's default (a word processor's 1 inch) put the
 * grid 0.3 inch — 21.6 pt — right of where Excel and LibreOffice print it, on
 * every such sheet.
 */
const EXCEL_DEFAULT_MARGINS: PageMargins = {
  left: twipsToPt(Math.round(0.7 * TWIPS_PER_INCH)),
  right: twipsToPt(Math.round(0.7 * TWIPS_PER_INCH)),
  top: twipsToPt(Math.round(0.75 * TWIPS_PER_INCH)),
  bottom: twipsToPt(Math.round(0.75 * TWIPS_PER_INCH)),
  header: twipsToPt(Math.round(0.3 * TWIPS_PER_INCH)),
  footer: twipsToPt(Math.round(0.3 * TWIPS_PER_INCH)),
};

function marginsFromXlsx(margins: XlsxPageMargins | undefined): PageMargins {
  if (!margins) return EXCEL_DEFAULT_MARGINS;
  return {
    top: twipsToPt(Math.round(margins.topInches * TWIPS_PER_INCH)),
    right: twipsToPt(Math.round(margins.rightInches * TWIPS_PER_INCH)),
    bottom: twipsToPt(Math.round(margins.bottomInches * TWIPS_PER_INCH)),
    left: twipsToPt(Math.round(margins.leftInches * TWIPS_PER_INCH)),
    ...(margins.headerInches !== undefined
      ? { header: twipsToPt(Math.round(margins.headerInches * TWIPS_PER_INCH)) }
      : {}),
    ...(margins.footerInches !== undefined
      ? { footer: twipsToPt(Math.round(margins.footerInches * TWIPS_PER_INCH)) }
      : {}),
  };
}

const PRINT_AREA_NAME = '_xlnm.Print_Area';
const PRINT_TITLES_NAME = '_xlnm.Print_Titles';

/**
 * ECMA-376 §18.2.5 — resolve the sheet-scoped `_xlnm.Print_Area` defined name
 * (`localSheetId` = the sheet's 0-based index) into a clipping range.
 */
export function resolvePrintArea(
  definedNames: ReadonlyArray<DefinedName>,
  sheetIdx: number,
): CellRange | undefined {
  for (const dn of definedNames) {
    if (dn.name === PRINT_AREA_NAME && dn.localSheetId === sheetIdx) {
      return parseAreaRef(dn.value);
    }
  }
  return undefined;
}

/** ECMA-376 §18.2.5 — `_xlnm.Print_Titles` → the repeated row range (0-indexed). */
export function resolvePrintTitleRows(
  definedNames: ReadonlyArray<DefinedName>,
  sheetIdx: number,
): { readonly startRow: number; readonly endRow: number } | undefined {
  for (const dn of definedNames) {
    if (dn.name === PRINT_TITLES_NAME && dn.localSheetId === sheetIdx) {
      return parseTitleRowRange(dn.value);
    }
  }
  return undefined;
}

/** ECMA-376 §18.2.5 — `_xlnm.Print_Titles` → the repeated columns (0-indexed). */
export function resolvePrintTitleColumns(
  definedNames: ReadonlyArray<DefinedName>,
  sheetIdx: number,
): { readonly startColumn: number; readonly endColumn: number } | undefined {
  const titles = definedNames.find(
    (dn) => dn.name === PRINT_TITLES_NAME && dn.localSheetId === sheetIdx,
  );
  return titles && parseTitleColumnRange(titles.value);
}

// ECMA-376 §18.3.1.63/§18.3.1.65 — print scaling. Excel either honors an
// explicit <pageSetup scale="N"> (percent) or, when <pageSetUpPr fitToPage="1">,
// shrinks the sheet so it fits `fitToWidth` pages across. We model both as a
// single uniform factor applied to fonts + row heights (the renderer's auto-fit
// then packs the now-smaller text without the aggressive wrapping it would do at
// full size). Shrink-only: enlarging interacts poorly with auto-fit and Excel's
// fit-to-page never enlarges. Floor at Excel's 10% minimum.
const MIN_PRINT_SCALE = 0.1;

/**
 * The width one page has for content: the sheet's paper (declared or the A4
 * default) less its left and right margins, in points. The same measure the
 * column bands are packed into — a drawing layer banded on any other width
 * would not line up with the grid beside it.
 */
export function printableWidthPt(worksheet: ParsedWorksheet): number {
  return sheetContentWidthTwips(worksheet) / TWIPS_PER_POINT;
}

/**
 * Whether a sheet paginates ACROSS its columns.
 *
 * Fit-to-ONE-page does not: the whole grid is squeezed onto a single page
 * width, and Excel lets that override even a manual column break. An explicit
 * `<pageSetup scale>` is a different thing entirely — §18.3.1.63 makes it a
 * plain zoom, and Excel paginates AFTER applying it. Treating the two alike
 * left 47737.xlsx (`scale="63"`, still 583pt wide) as one 583pt table on a
 * 487pt page: its last column fell off the paper and its "Heading" with it.
 *
 * @param worksheet The sheet.
 * @param fitWide   `fitToWidth`, or 1 when the sheet is not fit-to-page.
 * @returns True when the grid should be split into column bands.
 */
function bandsAcross(worksheet: ParsedWorksheet, fitWide: number): boolean {
  return !worksheet.fitToPage || fitWide > 1;
}

/**
 * The manual breaks (§18.3.1.74/§18.3.1.14) that still apply on one axis.
 *
 * Fit-to-page and a manual break are two answers to the same question, and
 * Excel takes the scaling one: turn on "fit to N pages" and the breaks drawn
 * into the sheet stop dividing it. Honouring both asks for the impossible —
 * a break costs a page at EVERY scale, so `fitToHeight="1"` beside one of them
 * can never be satisfied, and the fit search would shrink toward its floor
 * chasing a page count it will never reach. sheet-fit-breaks.xlsx says fit on
 * one page and breaks after row 20; the reference prints all forty rows on one
 * page and we printed two.
 *
 * An explicit `0` on the axis means "as many pages as it takes" — nothing is
 * being fitted there, so the breaks on it stand.
 *
 * @param worksheet The sheet, for its `fitToPage` flag and page setup.
 * @param axis      Which axis's breaks are wanted.
 * @returns The break indices to honour; empty when fit-to-page overrides them.
 */
function honouredBreaks(worksheet: ParsedWorksheet, axis: 'rows' | 'cols'): ReadonlyArray<number> {
  const breaks = (axis === 'rows' ? worksheet.rowBreaks : worksheet.colBreaks) ?? [];
  if (!worksheet.fitToPage) return breaks;
  const setup = worksheet.pageSetup;
  // Both default to 1 page when fit-to-page is on — §18.3.1.63 CT_PageSetup.
  const fit = (axis === 'rows' ? setup?.fitToHeight : setup?.fitToWidth) ?? 1;
  return fit >= 1 ? [] : breaks;
}

function sheetContentWidthTwips(worksheet: ParsedWorksheet): number {
  const pageSize = pageSizeFromSetup(worksheet.pageSetup);
  const pageWidthTwips = pageSize ? Math.round(pageSize.width * 20) : DEFAULT_PAPER_TWIPS[0];
  const margins = marginsFromXlsx(worksheet.pageMargins);
  const left = Math.round(margins.left * 20);
  const right = Math.round(margins.right * 20);
  return Math.max(TWIPS_PER_INCH / 2, pageWidthTwips - left - right);
}

/**
 * The printable HEIGHT of one page of this sheet, in points — its paper height
 * less its own top and bottom margins. The vertical twin of
 * {@link printableWidthPt}.
 *
 * @param worksheet The parsed worksheet (paper + margins).
 * @returns The height a page of this sheet has for content, in points.
 */
export function printableHeightPt(worksheet: ParsedWorksheet): number {
  return sheetContentHeightTwips(worksheet) / TWIPS_PER_POINT;
}

function sheetContentHeightTwips(worksheet: ParsedWorksheet): number {
  const pageSize = pageSizeFromSetup(worksheet.pageSetup);
  const pageHeightTwips = pageSize ? Math.round(pageSize.height * 20) : DEFAULT_PAPER_TWIPS[1];
  const margins = marginsFromXlsx(worksheet.pageMargins);
  const top = Math.round(margins.top * 20);
  const bottom = Math.round(margins.bottom * 20);
  return Math.max(TWIPS_PER_INCH / 2, pageHeightTwips - top - bottom);
}

/**
 * The grid as the fit-to-page search sees it: the extents that have to be packed
 * into pages, the breaks that force one, and the band repeated at the top of each
 * continuation page.
 */
interface FitGeometry {
  /** Visible row heights in twips, in order (unscaled). */
  readonly rowTwips: ReadonlyArray<number>;
  /** Indices into `rowTwips` that start a new page (manual `<rowBreaks>`). */
  readonly rowBreaks: ReadonlySet<number>;
  /** Height of the `_xlnm.Print_Titles` rows, repeated on every page after the first. */
  readonly titleTwips: number;
  /** Visible column widths in twips, in order (unscaled). */
  readonly colTwips: ReadonlyArray<number>;
  /** Indices into `colTwips` that start a new band (manual `<colBreaks>`). */
  readonly colBreaks: ReadonlySet<number>;
  /** Width of the `_xlnm.Print_Titles` columns, repeated on every page to the right of the first. */
  readonly titleColTwips?: number;
}

/**
 * How many pages the grid ACTUALLY paginates into at a given scale — the same
 * greedy fill the layout performs, run over one axis.
 *
 * A row does not split, so the closed form `contentHeight × fitToHeight / total`
 * is a lower bound and not an answer: whatever height the last row that will not
 * fit leaves unused is a page's worth of slack the formula never accounts for,
 * and print titles make it worse by consuming their height again on every page.
 */
function pageCountAtScale(
  extents: ReadonlyArray<number>,
  forcedBreaks: ReadonlySet<number>,
  repeatTwips: number,
  limitTwips: number,
  scale: number,
): number {
  let pages = 1;
  let used = 0;
  for (let i = 0; i < extents.length; i++) {
    const extent = extents[i]! * scale;
    if (used > 0 && (forcedBreaks.has(i) || used + extent > limitTwips)) {
      pages++;
      used = repeatTwips * scale;
    }
    used += extent;
  }
  return pages;
}

/**
 * The largest whole percentage at or below `closed` that paginates into at most
 * `maxPages` pages. Whole percentages because that is the unit Excel searches in
 * and stores the answer in (`<pageSetup scale="51">`), so the two agree exactly.
 * Monotone — shrinking never adds a page — so a binary search is enough.
 */
function searchFitScale(
  closed: number,
  maxPages: number,
  pageCount: (scale: number) => number,
): number {
  const floor = Math.round(MIN_PRINT_SCALE * 100);
  let hi = Math.min(100, Math.floor(closed * 100));
  if (hi <= floor) return Math.max(MIN_PRINT_SCALE, closed);
  // The whole percent, not the closed form it was floored from. They differ by
  // under a percent, but the closed form is the scale at which the grid fills
  // the page EXACTLY — sheet-fit-breaks.xlsx works out to 487.0pt of rows in
  // 487.0pt of page — and the layout, which rounds where the arithmetic does
  // not, then spills its last row onto a second page. Excel searches and stores
  // whole percentages; taking the one we just verified leaves the slack that
  // rounding needs.
  if (pageCount(hi / 100) <= maxPages) return hi / 100;
  let lo = floor;
  // Shrink only when shrinking gets there. A manual page break costs a page at
  // every scale, so a sheet with three of them and `fitToHeight="1"` can never
  // satisfy the target — searching for one drove the scale into the floor and
  // rendered AverageTaxRates.xlsx at 1pt. Unreachable ⇒ leave the closed form.
  if (pageCount(lo / 100) > maxPages) return closed;
  while (lo < hi) {
    const mid = Math.ceil((lo + hi) / 2);
    if (pageCount(mid / 100) <= maxPages) lo = mid;
    else hi = mid - 1;
  }
  return lo / 100;
}

function computePrintScale(
  worksheet: ParsedWorksheet,
  totalGridTwips: number,
  contentWidthTwips: number,
  totalGridHeightTwips: number,
  contentHeightTwips: number,
  geometry: FitGeometry,
): number {
  const setup = worksheet.pageSetup;
  let s = 1;
  if (worksheet.fitToPage) {
    // fitToPage overrides any explicit scale. The binding (smaller) of the two
    // fit factors wins. BOTH default to 1 page (§18.3.1.63 CT_PageSetup): a
    // sheet that turns fit-to-page on and names neither is asking to fit on one
    // page each way. Treating an absent fitToHeight as "unconstrained" — the
    // meaning of an explicit `fitToHeight="0"` — left such a sheet at full size
    // and let it flow down: bnc762542.xlsx resolved to no shrink at all where
    // the reference shrinks it to about four fifths.
    const fitW = setup?.fitToWidth ?? 1;
    const fitH = setup?.fitToHeight ?? 1;
    let sW = 1;
    let sH = 1;
    if (fitW >= 1 && totalGridTwips > 0) sW = (contentWidthTwips * fitW) / totalGridTwips;
    if (fitH >= 1 && totalGridHeightTwips > 0) {
      sH = (contentHeightTwips * fitH) / totalGridHeightTwips;
    }
    // The formula divides an area; the printer packs whole rows and whole
    // columns. Where the two disagree the sheet spills onto one more page than
    // it was asked to take, so shrink until it really fits — see
    // {@link pageCountAtScale}. tdf58243.xlsx asks for 2×2 pages: the formula
    // gives 52 %, the print titles it ignores bring that to Excel's stored 51 %,
    // and the row boundaries it also ignores mean only 50 % fits.
    if (fitW >= 1 && geometry.colTwips.length > 0) {
      sW = searchFitScale(sW, fitW, (scale) =>
        pageCountAtScale(
          geometry.colTwips,
          geometry.colBreaks,
          geometry.titleColTwips ?? 0,
          contentWidthTwips,
          scale,
        ),
      );
    }
    if (fitH >= 1 && geometry.rowTwips.length > 0) {
      sH = searchFitScale(sH, fitH, (scale) =>
        pageCountAtScale(
          geometry.rowTwips,
          geometry.rowBreaks,
          geometry.titleTwips,
          contentHeightTwips,
          scale,
        ),
      );
    }
    s = Math.min(sW, sH);
  } else if (setup?.scale !== undefined && setup.scale > 0) {
    s = setup.scale / 100;
  }
  return Math.min(1, Math.max(MIN_PRINT_SCALE, s));
}

// Excel's default cell font is 11pt (22 half-points); scale that when a run
// carries no explicit size so the whole sheet shrinks uniformly.
function scaleRunFont(props: RunProperties, scale: number): RunProperties {
  // Keep the product exact. This used to round onto a half-point grid, which is
  // WordprocessingML's unit (§17.3.2.38 `w:sz` counts half-points) and not
  // SpreadsheetML's — §18.8.22's `sz` is a plain double, and §18.3.1.63's scale
  // is continuous over 10..400. 56274.xlsx is 8pt at 66%: 5.28pt, rounded up to
  // 5.5, which is 4% too large. It is not only cosmetic — the size feeds
  // `textWidthPt`, so wrapping, overflow and fit-to-page all decide on it.
  const base = props.fontSizePt ?? DEFAULT_FONT_PT;
  return { ...props, fontSizePt: pt(Math.max(1, base * scale)) };
}

// The grey Excel and LibreOffice print cell gridlines in — light enough that a
// declared cell border still reads as the heavier line on the page.
const PRINT_GRIDLINE_HEX = 'C0C0C0';

// …and on a screen, the lighter grey of a spreadsheet window's grid, at the
// thinnest line there is: a border the sheet declares must win the edge they
// share, and in a collapsed table the wider line wins.
const SCREEN_GRIDLINE: Border = { style: 'single', width: pt(0.5), colorHex: 'D4D4D4' };

// A synthetic id for a conditional format's own number format, which arrives as
// a code rather than through the workbook's <numFmts> table.
const CF_NUMBER_FORMAT_ID = 1_000_001;

// Per-sheet budget on rendered characters — a DoS guard (see use site).
const MAX_SHEET_TEXT_CHARS = 1_000_000;

interface PrintModelOptions {
  // The sheet as a SCREEN shows it rather than as it prints: one table at full
  // size — no print scale, no column bands, no manual page breaks, no printed
  // headings and no centring on the paper. The caller leaves the print area
  // and the repeated titles out as well. See ProjectSheetOptions.screen.
  readonly screen?: boolean;
  // With `screen`: the sheet as an IMAGE of its used range rather than a
  // window onto it — text overflowing the last used column is cut at that
  // column's edge instead of given columns to run on into, as LibreOffice's
  // whole-sheet export cuts it. A window scrolls; a picture has an edge.
  readonly image?: boolean;
  // Whether a cell's text may run on over its empty neighbours (a span over
  // them). Off for markdown, which has no widths. See ProjectSheetOptions.spill.
  readonly spill?: boolean;
  // …and whether as room beside the cell rather than as that span. See
  // ProjectSheetOptions.textRooms.
  readonly textRooms?: boolean;
  // ECMA-376 §18.2.5 — _xlnm.Print_Area: render only this range (clipped to the
  // used range). Absent ⇒ the whole used range.
  readonly printArea?: CellRange;
  // ECMA-376 §18.3.1.70 — <printOptions gridLines="1">: when false (the Excel/
  // Calc default) NO synthetic cell gridlines are drawn — only borders that come
  // from cell styles. This is the dominant visual difference vs. a print preview.
  readonly gridLines: boolean;
  // ECMA-376 §18.2.5 — _xlnm.Print_Titles repeated row range (absolute, 0-indexed).
  // Rows in this range are flagged isHeader so the renderer repeats them at the
  // top of each continuation page.
  readonly titleRows?: { readonly startRow: number; readonly endRow: number };
  // …and its repeated columns, which every band after them begins with.
  readonly titleColumns?: { readonly startColumn: number; readonly endColumn: number };
  // E-SHEET SC2 tail (TC3) — sheet name → grid, for sparklines whose data range
  // is sheet-qualified (Sheet2!A1:C1), and (W9 tail) an `expression` CF rule that
  // references another sheet or a defined name. Absent ⇒ same-sheet resolution only.
  readonly sheetGrids?: ReadonlyMap<string, ParsedWorksheet>;
  // This sheet's name (so a self-qualified Sheet1!A1 and a sheet-scoped defined
  // name resolve) and the workbook's defined names (W9 expression CF tail).
  readonly sheetName?: string;
  readonly definedNames?: ReadonlyArray<DefinedName>;
  // E-SHEET W3 — cell hyperlinks resolved to external URLs; a covered cell's run
  // takes the URL as its href (PDF /Link + HTML <a>). Absent ⇒ no cell links.
  readonly hyperlinks?: ReadonlyArray<SheetHyperlink>;
  // E-SHEET W6 — per-index rich-text runs for shared strings, parallel to the
  // sharedStrings array; a t="s" cell whose index has runs emits multiple runs
  // with their own formatting. Absent ⇒ every cell is a single run.
  readonly sharedStringRuns?: ReadonlyArray<ReadonlyArray<SheetRichRun> | undefined>;
  // E-SHEET W9 — the injected reference date for conditional-format `timePeriod`
  // windows and TODAY()/NOW() in `expression` rules. Absent ⇒ those no-op.
  readonly now?: Date;
  // Whether LibreOffice's pages are asked for — see ProjectSheetOptions.
  readonly byLibreOffice?: boolean;
  // §18.3.1.13 measures a column in Maximum Digit Widths of the workbook's own
  // default font, so the unit is a property of the FONT — see
  // ProjectSheetOptions.digitWidthPt. Absent ⇒ Excel's own 7 px.
  readonly digitWidthPt?: number;
  // §18.8.28 — the size of the workbook's Normal font, which sets the height of
  // a row the sheet gives none. Absent ⇒ Excel's own Calibri 11.
  readonly defaultFontPt?: number;
  // The print scale this sheet resolved to, reported back to the caller. A
  // drawing is anchored to the grid and shrinks with it, but it is emitted
  // beside the grid rather than inside it — and the factor is only known here,
  // where the grid's own totals are. Recomputing it outside would mean
  // duplicating the used-range logic and, sooner or later, disagreeing with it.
  readonly scaleSink?: { value: number };
  // The left edge of each column band, in points at the print scale, reported
  // back the same way. A drawing anchored in the second band is anchored past
  // the first band's width, and printed at that offset it falls off the page
  // the layout has reached — shape-macro-ext-ref.xlsx lost a whole chart and
  // the macro button beside it that way. One entry per band table emitted; a
  // sheet that does not band reports a single 0.
  readonly bandSink?: { lefts: Array<number> };
  // §18.3.1.70 — how far the printed headings push the grid right (the
  // row-number column) and down (the letters row), reported back so the
  // drawings anchored to the grid can move with it. Zero when the sheet does
  // not print its headings.
  readonly headingSink?: { dxPt: number; dyPt: number };
  // E-SHEET W7 — the cells a window flags as carrying a note, by absolute
  // (row, column) — see CellProperties.noteFlag. Absent on paper.
  readonly noteFlags?: ReadonlyMap<string, CellNoteFlag>;
  // How far the sheet's drawings reach from its origin, in points. A drawing
  // anchored past the last cell still has to be printed, so fit-to-page has to
  // fit IT too — measuring only the range the cells occupy left a sheet whose
  // values sit in a handful of cells and whose callout runs down to row 78 with
  // nothing to shrink (bnc762542.xlsx), where the reference shrinks to about
  // four fifths.
  readonly drawingExtentPt?: { readonly widthPt: number; readonly heightPt: number };
  // Where each of the sheet's printed drawings lies, unscaled, in the sheet's
  // own frame: a band keeps the rows a drawing in it covers, whatever its
  // cells hold, or the drawing would be cut off with them (TableOverlay).
  readonly drawingBoxesPt?: ReadonlyArray<DrawingBox>;
  // Whether the sheet carries charts, pictures or shapes of its own that print.
  // A sheet with no cells at all and such drawings prints from A1 to them.
  readonly ownDrawings?: boolean;
  // Sink for projection losses. The defence-in-depth caps below are correct —
  // a pathological sheet must not exhaust memory — but a cap that fires without
  // saying so is precisely the silent wrongness LossReport exists to prevent.
  // Absent ⇒ the caps still apply, they just go unreported (internal callers
  // that already know); readXlsx always supplies one.
  readonly losses?: Array<Loss>;
}

/**
 * Project one worksheet's grid into Flow body elements — a single {@link Table}
 * (or, when the sheet is wider than the page, several column-banded tables). The
 * full print model lives here: the used-range/print-area window, merge handling,
 * the style cascade (fonts/fills/borders/alignment), print scaling, conditional
 * formatting, sparklines, table/pivot banding, overflow and rotation. Memory- and
 * text-budget-bounded against untrusted input.
 *
 * @param worksheet    The parsed grid + per-sheet geometry.
 * @param sharedStrings The workbook shared-string table (`t="s"` cells index it).
 * @param styles       The workbook style table (cellXfs + fonts/fills/borders).
 * @param date1904     The 1904 date system flag (serial-to-date epoch).
 * @param print        The print-model knobs (print area, gridlines, title rows, …).
 * @returns The body elements (one table block, or banded tables); empty for a
 *   blank or empty-print-area sheet.
 */
export function worksheetToBody(
  worksheet: ParsedWorksheet,
  sharedStrings: ReadonlyArray<string>,
  styles: XlsxStyles,
  date1904: boolean,
  print: PrintModelOptions,
): Array<BodyElement> {
  const body = gridBody(worksheet, sharedStrings, styles, date1904, print);
  if (worksheet.rightToLeft !== true) return body;
  return body.map((el) =>
    el.kind === 'table' ? { ...el, table: mirrorTable(el.table, print.screen === true) } : el,
  );
}

/**
 * A sheet's rows with the columns beside its print area, made once more at the
 * area's own scale for the words that run into it from there (wordsIntoArea).
 */
interface GridBeside {
  readonly scale: number;
  made?: {
    readonly rows: ReadonlyArray<TableRow>;
    /** Each row's number on the sheet, from 1. */
    readonly rowNumbers: ReadonlyArray<number>;
    /** The columns that print, from 0, and how wide each is in twips. */
    readonly columns: ReadonlyArray<number>;
    readonly widths: ReadonlyArray<number>;
    readonly words: ReadonlyMap<TableCell, WordsAcross>;
  };
}

// The grid in the file's own column order, A first — a sheet that reads from
// the right is turned round afterwards (mirrorTable), and only the overflow
// inside has to know (flowAlignment).
function gridBody(
  worksheet: ParsedWorksheet,
  sharedStrings: ReadonlyArray<string>,
  styles: XlsxStyles,
  date1904: boolean,
  print: PrintModelOptions,
  beside?: GridBeside,
): Array<BodyElement> {
  // No cells at all is no grid — unless the sheet's own drawings print, which
  // they do from A1 (see below).
  const drawsFromA1 = print.ownDrawings === true && print.drawingExtentPt !== undefined;
  if ((worksheet.maxRow < 0 || worksheet.maxColumn < 0) && !drawsFromA1) return [];
  const rtl = worksheet.rightToLeft === true;
  // §18.3.1.87 — paper shows no more than the window does; LibreOffice's page
  // asks its own style, which a workbook has no say in.
  const hidesZeros = worksheet.showZeros === false && print.byLibreOffice !== true;

  // A worksheet can declare cells far beyond its real data — e.g. a style
  // applied to whole rows produces tens of thousands of EMPTY styled cells out
  // to column XFD (16384). Materializing a dense maxColumn-wide grid then
  // exhausts memory (CVLKRA-KYC: a 204 KB file blew >512 MB heap from a sheet
  // of 49 194 cells, only 48 of which carried a value). Bound the grid to the
  // "used range": the extent of cells that carry content (a value or inline
  // text) or are spanned by a merge. Empty styled cells outside it are dropped,
  // as LibreOffice/Excel clip to the used range anyway.
  // §18.3.1.13's unit of column width is the Maximum Digit Width of the
  // WORKBOOK's default font. When the file names one — Calibri 11, Arial 10,
  // the two Excel itself defaults to — that width is Excel's documented 7 px,
  // and LibreOffice reproduces it because it substitutes metric-compatible
  // faces (Carlito, Liberation Sans). Only when the file names no font at all
  // does the reader's own default decide, and then the face we render with is
  // the honest answer: tdf122336.xlsx declares `<font/>`, LibreOffice laid its
  // columns out in Caladea, and its 40-character column takes a page to itself
  // where ours took half of one.
  // §18.8.1 — what one level of a cell's indent is, in the normal style's font.
  const indentTwips = indentLevelTwips(styles);
  const charTwipsUnit = columnUnitTwips(styles, print.digitWidthPt);
  // …but only the COLUMNS are measured in it. `charWidthUnits` already returns
  // each character's real width expressed in Excel's own 7px unit, so measuring
  // text with the render font's digit as well applies the same ratio twice —
  // 123.54/105 on tdf122336.xlsx, which is the "sixth" the note above warns
  // about, and it cut "Uitvoeringsdatum" to "Uitvoeringsdatu" inside a column
  // that is 5% WIDER than the reference's and had 7pt to spare.
  const textTwipsUnit = TWIPS_PER_EXCEL_CHAR;

  // §18.3.1.13 `<col style>` / §18.3.1.73 `<row s customFormat>`: the style a
  // cell takes when the file writes no `<c>` for it. A spreadsheet formats
  // whole columns and rows this way — 51710.xlsx paints its column A grey with
  // one `<col style="1"/>`, and 588 of its rows carry no A cell at all, so the
  // band simply stopped where the cells did. The row wins over the column, as
  // §18.3.1.73's `customFormat` is the more specific statement of the two.
  const rowStyleAt = new Map<number, number>();
  for (const r of worksheet.rowStyles ?? []) rowStyleAt.set(r.row, r.styleIndex);
  const columnStyles = worksheet.columnStyles ?? [];
  const defaultStyleAt = (
    row: number,
    col: number,
    cellXfs: ReadonlyArray<XlsxCellXf>,
  ): XlsxCellXf | undefined => {
    const fromRow = rowStyleAt.get(row);
    if (fromRow !== undefined) return cellXfs[fromRow];
    for (const cs of columnStyles) {
      if (col + 1 >= cs.min && col + 1 <= cs.max) return cellXfs[cs.styleIndex];
    }
    return undefined;
  };

  let usedRow = -1;
  let usedCol = -1;
  const contentAt = new Set<string>();
  for (const c of worksheet.cells) {
    if (c.rawValue !== '' || c.inlineText !== undefined) {
      contentAt.add(key(c.row, c.column));
      if (c.row > usedRow) usedRow = c.row;
      if (c.column > usedCol) usedCol = c.column;
    }
  }
  // A merge extends the range only when its ORIGIN holds something. The span
  // has to be covered or the merge is clipped — but a merge follows content, it
  // does not create any, and treating every merge as content lets pure
  // formatting define the sheet. 57893-many-merges.xlsx is 50 000 rows of
  // merges over cells that hold nothing at all: once blank space started
  // paginating honestly, that made 1042 empty pages out of a document
  // LibreOffice prints as one. Empty styled cells are already excluded here for
  // the same reason.
  for (const m of worksheet.merges) {
    if (!contentAt.has(key(m.startRow, m.startColumn))) continue;
    if (m.endRow > usedRow) usedRow = m.endRow;
    if (m.endColumn > usedCol) usedCol = m.endColumn;
  }
  // A sparkline host cell (E-SHEET SC2) is usually empty and just past the data;
  // keep it in the used range so the cell that carries the mini chart survives.
  for (const sp of worksheet.sparklines ?? []) {
    const host = parseAreaRef(sp.sqref);
    if (!host) continue;
    if (host.startRow > usedRow) usedRow = host.startRow;
    if (host.startColumn > usedCol) usedCol = host.startColumn;
  }
  // A sheet whose ONLY cell is paint is still a sheet. The rule below is "paint
  // extends a used range, it never creates one", and it is what keeps a
  // whole-row style from materialising 49 194 empty cells around 48 values. But
  // it also printed 48779.xlsx — one cell, A1, no value, a solid red fill, and
  // `<dimension ref="A1"/>` to say so — as a blank page where both references
  // print the swatch. With no content anywhere there is nothing to run away
  // from: the painted cells ARE the sheet.
  //
  // Excel for Mac prints such a sheet as it prints one with a value: every
  // cell with a fill, white as much as any colour, or a rule, across as many
  // pages as they take. Our probes x9a7 and x9a8 (no value, B3:F80 filled
  // white, the second with a rectangle over it) print two pages down, x9a10
  // and x9a11 (B3:Z20 filled white and yellow) three across, where we printed
  // nothing of the white ones and one page's width of the yellow; x9a9, whose
  // cells hold a bold font and nothing that paints, prints only from A1 to
  // its rectangle. Nor does Excel stop where our reach past a value range
  // does: x9a12 (B3:CV10, 99 columns) prints twelve pages across, x9a13
  // (B3:C700) fourteen down. tdf130959.xlsx fills every cell of B3:Q1003 white
  // under its one picture. Only the grid's own bound below limits them.
  if (usedRow < 0 && usedCol < 0) {
    for (const c of worksheet.cells) {
      if (!cellPaintsSomething(c, styles)) continue;
      if (c.row > usedRow) usedRow = c.row;
      if (c.column > usedCol) usedCol = c.column;
    }
  }
  // A sheet with nothing in a single cell still prints its drawings, on the
  // pages a sheet whose only value sits in A1 prints them on: Excel's PDF of our
  // probe x8g gives three rectangles anchored down to row 71 their two pages,
  // and a picture anchored at column O a blank first page and the two it
  // spans, exactly as it does with a value in A1. Measured with no cells there
  // was no grid to carry them, and every drawing past the first page's edges
  // fell off it: testShapeRotationImport.xlsx turns twelve arrows down to row
  // 71 and we printed the first page's eight. Cells that hold nothing but a
  // format, and paint nothing, make no difference to that (probe x9a9 above):
  // 24 charts over 144 empty cells lost all that lay past the first page.
  if (usedRow < 0 && usedCol < 0 && drawsFromA1) {
    usedRow = 0;
    usedCol = 0;
  }
  // A drawing is printed too, and it is anchored to the grid (§20.5.2.35): a
  // chart whose anchor sits eight columns past the last value still has to be
  // paginated with the sheet. The used range was built from cells alone, so
  // 57362.xlsx measured 2 columns against a 9890-twip page, never banded, and
  // printed its chart 350pt off the right edge — one whole page missing. The
  // reach is the drawing's own right edge, converted to a column; a drawing
  // cannot create a used range any more than a merge or a fill can.
  if (usedRow >= 0 && usedCol >= 0 && print.drawingExtentPt) {
    const wantTwips = Math.round(print.drawingExtentPt.widthPt * TWIPS_PER_POINT);
    const defTwips = defaultColumnTwips(worksheet, charTwipsUnit);
    const widthAt = (abs: number): number => {
      for (const col of worksheet.columns) {
        if (abs < col.min - 1 || abs > col.max - 1) continue;
        return col.hidden ? 0 : columnTwips(col.widthChars, charTwipsUnit);
      }
      return defTwips;
    };
    let acc = 0;
    for (let col = 0; col < 16384 && acc < wantTwips; col++) {
      acc += widthAt(col);
      if (col > usedCol) usedCol = col;
    }
    // …and DOWN as well as across. Excel's print range reaches the bottom of a
    // drawing anchored under the last value: the probe's arrow under row 18
    // printed rows 19 to 24 round it, their gridlines and row numbers with
    // them, where our grid stopped at 18. However far below that is: Excel
    // prints the last of 86 charts beside no value at all (probe ch23, 516
    // rows). What memory cannot hold is clipped, and told of, below.
    // On paper a drawing is cut off where the printed rows end (TableOverlay),
    // so the rows under it are what prints it at all — down to the row its
    // bottom edge stands on, even when it ends exactly on that row's top: Excel
    // prints a page for a chart that runs 6pt past a page break, and one for
    // the half of its frame's line that falls past it when it ends on the break.
    const wantRowTwips = Math.round(print.drawingExtentPt.heightPt * TWIPS_PER_POINT);
    const defRowTwips = Math.round(
      (worksheet.defaultRowHeightPt ?? defaultRowHeightPtFor(print.defaultFontPt)) *
        TWIPS_PER_POINT,
    );
    const heightAt = new Map(
      worksheet.rowHeights.map((h) => [
        h.row,
        h.hidden ? 0 : Math.round(h.heightPt * TWIPS_PER_POINT),
      ]),
    );
    // Rows of no height bring no drawing nearer.
    const stated = worksheet.rowHeights.reduce((last, h) => Math.max(last, h.row + 1), 0);
    const rowEnds = defRowTwips > 0 ? SHEET_MAX_ROWS : stated;
    let down = 0;
    for (let row = 0; row < rowEnds && down <= wantRowTwips; row++) {
      down += heightAt.get(row) ?? defRowTwips;
      if (row > usedRow) usedRow = row;
    }
  }
  // A cell that PAINTS something is on the page with nothing in it. Column H of
  // 50299.xlsx is ten value-less cells carrying a solid fill each, and both
  // references print the swatches; read for content alone the column was never
  // materialised, and the band simply was not there.
  //
  // Painting extends a used range, it never creates one — the rule the merges
  // above already follow, and for the same file: bnc762542.xlsx keeps every
  // value in a styled-empty cell and prints nothing but its callout. And it
  // reaches only so far past the content, because a style applied to whole rows
  // makes empty cells out to column XFD — CVLKRA-KYC.xlsx is 49 194 of them
  // around 48 values, and materialising that grid is what exhausts the heap.
  if (usedRow >= 0 && usedCol >= 0) {
    const colReach = usedCol + PAINT_REACH_COLUMNS;
    const rowReach = usedRow + PAINT_REACH_ROWS;
    for (const c of worksheet.cells) {
      if (c.column > colReach || c.row > rowReach) continue;
      if (c.column <= usedCol && c.row <= usedRow) continue;
      // A rule is paint too. Testing the fill alone dropped the row that
      // CLOSES a block: 54206.xlsx ends each of its tables with a value-less
      // row whose only property is `<top style="thick"/>`, and both references
      // draw that rule. `cellPaintsSomething` is already "a fill or a border".
      if (!cellPaintsSomething(c, styles)) continue;
      if (c.row > usedRow) usedRow = c.row;
      if (c.column > usedCol) usedCol = c.column;
    }
  }
  if (usedRow < 0 || usedCol < 0) {
    // Nothing but empty styled cells — no grid to render. The sheet may still
    // carry drawings, and fit-to-page still has to fit THEM, so resolve the
    // scale before leaving: bnc762542.xlsx keeps every value in a styled-empty
    // cell and prints nothing but its callout.
    if (print.scaleSink) {
      print.scaleSink.value = computePrintScale(
        worksheet,
        Math.round((print.drawingExtentPt?.widthPt ?? 0) * TWIPS_PER_POINT),
        sheetContentWidthTwips(worksheet),
        Math.round((print.drawingExtentPt?.heightPt ?? 0) * TWIPS_PER_POINT),
        sheetContentHeightTwips(worksheet),
        // No grid to paginate — the drawing extent alone decides, so the closed
        // form is the whole answer here.
        { rowTwips: [], rowBreaks: new Set(), titleTwips: 0, colTwips: [], colBreaks: new Set() },
      );
    }
    return [];
  }

  // Overflow does not stop at the used range either. A long string in the last
  // used column keeps running across the empty grid to its right, and Excel and
  // LibreOffice both draw it on one line — there is nothing there to block it.
  // Without columns to run into, the cell keeps its own width and the layout
  // wraps the text inside it: open-as-read-only.xlsx declares `<dimension
  // ref="A1"/>` and its single sentence came out as nine stacked lines.
  const lastUsedCol = usedCol;
  usedCol += overflowColumnsPastUsedRange(
    worksheet,
    usedCol,
    sharedStrings,
    styles,
    date1904,
    charTwipsUnit,
    print.screen === true,
    print.image === true,
    print.textRooms === true,
  );

  // Print area (when defined) overrides the rendered window: Excel prints only
  // the _xlnm.Print_Area range. Clip it to the used range so a print area that
  // over-declares (e.g. to XFD) cannot re-introduce the dense-grid blow-up.
  let rowStart = 0;
  let colStart = 0;
  let rowEnd = usedRow;
  let colEnd = usedCol;
  if (print.printArea) {
    rowStart = Math.max(0, print.printArea.startRow);
    colStart = Math.max(0, print.printArea.startColumn);
    rowEnd = Math.min(usedRow, print.printArea.endRow);
    colEnd = Math.min(usedCol, print.printArea.endColumn);
  }
  if (rowEnd < rowStart || colEnd < colStart) return []; // empty print area

  // Defence-in-depth for untrusted input: even within the used range, cap the
  // materialized grid so a pathological sheet (real values seeded across the
  // 16384×1048576 cell space) cannot exhaust memory.
  //
  // MAX_GRID_CELLS is the one that does the work. Per-dimension caps are not
  // sufficient on their own — their product is what allocates, which is how
  // LibreOffice's too-many-cols-rows.xlsx (2.5 KB, five real cells, declared as
  // A1:XFE16777217) exhausted a 6 GB heap. Amplification needs no zip bomb; a
  // declared extent is enough. Rows give way first: columns carry the record
  // shape, rows are homogeneous repetitions of it.
  //
  // The column limit is SpreadsheetML's own (§18.3.1.13 — column XFD is the
  // last), i.e. no limit of ours at all. It used to be 1024, on the reasoning
  // that a wider PDF table is unreadable — but unreadable is the author's call,
  // not ours, and it silently truncated documents that are simply wide: POI's
  // 53105.xlsx is 2 rows across all 16 384 columns, and we printed 103 pages of
  // it where Excel and LibreOffice print 1639. Rendering it in full costs
  // 339 ms and 69 MB, so the cell budget was carrying the load anyway.
  const MAX_GRID_COLS = 16_384;
  const MAX_GRID_ROWS = 50_000;
  const MAX_GRID_CELLS = 1_000_000;
  const wantRows = rowEnd - rowStart + 1;
  const wantCols = colEnd - colStart + 1;
  let colCount = Math.min(wantCols, MAX_GRID_COLS);
  let rowCount = Math.max(
    1,
    Math.min(wantRows, MAX_GRID_ROWS, Math.floor(MAX_GRID_CELLS / colCount)),
  );
  // A clipped window ends wherever the cap fell, which on an amplified sheet is
  // in the middle of nothing: too-many-cols-rows.xlsx puts its five values at
  // the extremes of A1:XFE16777217, so the surviving 976×1024 window holds one
  // of them and 999 423 blank cells. Blank space still paginates — the sheet
  // projected 2657 near-empty pages — so trim the tail the cap left behind.
  //
  // Only when a cap actually fired. A window that reflects the used range or a
  // declared print area ends where the author said it does, trailing blanks
  // included, and Excel prints those.
  if (rowCount < wantRows) {
    rowCount = Math.max(1, lastContentRow(worksheet, rowStart, rowCount, colStart, colCount) + 1);
  }
  if (colCount < wantCols) {
    colCount = Math.max(
      1,
      lastContentColumn(worksheet, rowStart, rowCount, colStart, colCount) + 1,
    );
  }
  // Name the reason. A sheet can ask for more than SpreadsheetML HAS — a cell
  // at XFE is past column XFD, the last one the format defines, and no reader
  // can put it anywhere the file actually names. That is a different fact from
  // "we stopped early to stay inside memory", and reporting the second when the
  // first is true tells the reader to buy more RAM for a file that is malformed.
  // too-many-cols-rows.xlsx is both at once: A1:XFE16777217 exceeds the format
  // in each direction, and only then does the memory cap bite.
  const reason = (want: number, limit: number, unit: 'row' | 'column', last: string): string =>
    want > limit
      ? `the sheet declares cells past ${unit} ${last}, the last SpreadsheetML defines`
      : 'memory guard';
  if (rowCount < wantRows) {
    print.losses?.push({
      severity: 'dropped',
      feature: FEATURES.tables,
      detail:
        `grid clipped to the first ${rowCount} rows of ${wantRows} in the used range ` +
        `(${reason(rowStart + wantRows, SHEET_MAX_ROWS, 'row', String(SHEET_MAX_ROWS))})`,
      ...(print.sheetName ? { where: `sheet "${print.sheetName}"` } : {}),
    });
  }
  if (colCount < wantCols) {
    print.losses?.push({
      severity: 'dropped',
      feature: FEATURES.tables,
      detail:
        `grid clipped to the first ${colCount} columns of ${wantCols} in the used range ` +
        `(${reason(colStart + wantCols, MAX_GRID_COLS, 'column', 'XFD')})`,
      ...(print.sheetName ? { where: `sheet "${print.sheetName}"` } : {}),
    });
  }
  // Absolute index of the last in-window row/column (for merge clamping).
  const rowWindowEnd = rowStart + rowCount - 1;
  const colWindowEnd = colStart + colCount - 1;
  const isWholeInWindow = (m: MergedRange): boolean =>
    m.endRow <= rowWindowEnd && m.endColumn <= colWindowEnd;
  // Whether what a page's edge cuts is laid out whole and shown on each page as
  // the part of it that stands there (CellCut).
  const cutsBoxes = print.textRooms === true && print.screen !== true;
  // A merge that begins before the window, over a print area's top or left edge,
  // is there from its first cell in the window on: a part of it (see cutOf).
  const wholeMerge = new Map<MergedRange, MergedRange>();
  // One that goes on past where the memory guard stops ends there, words and all.
  const heldRow = rowCount < wantRows ? rowWindowEnd : Infinity;
  const heldColumn = colCount < wantCols ? colWindowEnd : Infinity;
  const held = (m: MergedRange): MergedRange =>
    m.endRow > heldRow || m.endColumn > heldColumn
      ? { ...m, endRow: Math.min(m.endRow, heldRow), endColumn: Math.min(m.endColumn, heldColumn) }
      : m;
  const merges = worksheet.merges.map((range): MergedRange => {
    if (!cutsBoxes) return range;
    const m = held(range);
    if (m.startRow >= rowStart && m.startColumn >= colStart) return m;
    if (m.endRow < rowStart || m.endColumn < colStart) return m;
    const part = {
      ...m,
      startRow: Math.max(m.startRow, rowStart),
      startColumn: Math.max(m.startColumn, colStart),
    };
    wholeMerge.set(part, m);
    return part;
  });

  // Row heights keyed by LOCAL (window-relative) row index.
  //
  // EVERY row gets one. A spreadsheet row has a definite height — §18.3.1.81
  // `<sheetFormatPr defaultRowHeight>`, or Excel's 15pt for its default theme
  // font — and leaving rows without one let the text's own leading decide,
  // which made the row pitch a property of the rendering font rather than of
  // the document. The per-row `ht` overrides below take precedence.
  const defaultRowTwips = Math.round(
    (worksheet.defaultRowHeightPt ?? defaultRowHeightPtFor(print.defaultFontPt)) * TWIPS_PER_POINT,
  );
  const rowHeightMap = new Map<number, { heightTwips: number; heightRule: 'atLeast' | 'exact' }>();
  for (let r = 0; r < rowCount; r++) {
    rowHeightMap.set(r, { heightTwips: defaultRowTwips, heightRule: 'atLeast' });
  }
  for (const h of worksheet.rowHeights) {
    const local = h.row - rowStart;
    if (local < 0 || local >= rowCount) continue;
    const heightTwips = Math.round(h.heightPt * TWIPS_PER_POINT);
    // §18.3.1.73 customHeight="1" — the author fixed this height, and Excel
    // does NOT grow such a row to fit its content; it clips. Growing it is not
    // a harmless safety margin: the extra height moves every row after it and
    // changes where the page breaks. simple-monthly-budget.xlsx pins all 23 of
    // its rows, their sum fits its page with 5pt to spare, and one row carrying
    // a 20pt "62%" grew past its pin and pushed the last row — and the chart
    // anchored beside it — onto a second page the reference does not have.
    // Without the flag the height is advisory and content may still grow it.
    rowHeightMap.set(local, { heightTwips, heightRule: h.customHeight ? 'exact' : 'atLeast' });
  }

  // The rows that state a height of their own, which turned text is set in;
  // any other grows to hold it.
  const statedRows = new Set(worksheet.rowHeights.map((h) => h.row - rowStart));

  // Index cells by LOCAL (row - rowStart, col - colStart).
  const cellMatrix: Array<Array<WorksheetCell | undefined>> = Array.from(
    { length: rowCount },
    () => new Array<WorksheetCell | undefined>(colCount),
  );
  for (const cell of worksheet.cells) {
    const lr = cell.row - rowStart;
    const lc = cell.column - colStart;
    // Drop cells outside the materialized window (print area / trim / cap).
    if (lr >= 0 && lr < rowCount && lc >= 0 && lc < colCount) {
      cellMatrix[lr]![lc] = cell;
    }
  }

  // …with the value and the format of the merge it is a part of.
  if (wholeMerge.size > 0) {
    const partAt = new Map(
      [...wholeMerge].map(([part, m]) => [key(m.startRow, m.startColumn), part]),
    );
    for (const cell of worksheet.cells) {
      const { startRow: row, startColumn: column } = partAt.get(key(cell.row, cell.column)) ?? {};
      if (row === undefined || column === undefined) continue;
      const line = cellMatrix[row - rowStart];
      if (line && column <= colWindowEnd) line[column - colStart] = { ...cell, row, column };
    }
  }

  // Index merges by ABSOLUTE (startRow, startCol) and mark non-origin positions
  // (also absolute). Only merges that intersect the window matter.
  const mergeOrigins = new Map<string, MergedRange>();
  const insideMerge = new Set<string>();
  for (const m of merges) {
    if (m.endRow < rowStart || m.startRow > rowWindowEnd) continue;
    if (m.endColumn < colStart || m.startColumn > colWindowEnd) continue;
    mergeOrigins.set(key(m.startRow, m.startColumn), m);
    // Clamp the expansion to the materialized window so a pathological wide/tall
    // merge can't blow up the insideMerge set on untrusted input.
    const rEnd = Math.min(m.endRow, rowWindowEnd);
    const cEnd = Math.min(m.endColumn, colWindowEnd);
    for (let r = Math.max(m.startRow, rowStart); r <= rEnd; r++) {
      for (let c = Math.max(m.startColumn, colStart); c <= cEnd; c++) {
        if (!(r === m.startRow && c === m.startColumn)) insideMerge.add(key(r, c));
      }
    }
  }

  // Column widths (LOCAL index): prefer <col width="..">; fall back to Excel's
  // default column width (8.43 chars ≈ 960 twips).
  // §18.3.1.81 `<sheetFormatPr defaultColWidth>` overrides Excel's 8.43-char
  // default for every column no `<col>` covers — the horizontal twin of
  // defaultRowHeight, and ignored for the same reason.
  // defaultColWidth wins; failing that Excel derives the default column from
  // baseColWidth by the same characters + 5px formula; failing both, 8.43.
  const defaultColTwips = defaultColumnTwips(worksheet, charTwipsUnit);
  const columnWidths = new Array<number>(colCount).fill(defaultColTwips);
  // §18.3.1.13/§18.3.1.73 `hidden` — Excel and LibreOffice print neither a
  // hidden column nor a hidden row. Rendering them put a hidden currency column
  // and seven hidden rows into AverageTaxRates.xlsx that no other reader shows,
  // and broke the table's structure around them.
  const hiddenCols = new Set<number>();
  for (const col of worksheet.columns) {
    const twips = columnTwips(col.widthChars, charTwipsUnit);
    for (let abs = col.min - 1; abs <= col.max - 1; abs++) {
      const i = abs - colStart;
      if (i < 0 || i >= colCount) continue;
      columnWidths[i] = twips;
      if (col.hidden) hiddenCols.add(i);
    }
  }
  const hiddenRows = new Set<number>();
  for (const h of worksheet.rowHeights) {
    if (h.hidden) hiddenRows.add(h.row - rowStart);
  }
  // The grid the rest of the projection works with: local indices of the
  // columns that actually print, in order.
  const visibleCols: Array<number> = [];
  for (let c = 0; c < colCount; c++) if (!hiddenCols.has(c)) visibleCols.push(c);
  const visibleWidths = visibleCols.map((c) => columnWidths[c]!);

  // Print scaling (fit-to-page / explicit <pageSetup scale>) → uniform shrink of
  // fonts + row heights. `scaled` gates the change so unscaled sheets stay
  // byte-identical (1.0 ⇒ no-op).
  const totalGridTwips = visibleWidths.reduce((sum, w) => sum + w, 0);
  // Total grid height for fitToHeight: sum the rendered rows' heights (custom
  // overrides, else Excel's ~15pt default). Wrapping can grow rows past this, so
  // it's an estimate — but shrinking fonts reduces wrapping toward it.
  let totalGridHeightTwips = 0;
  // The same rows as an ordered list, plus the breaks and the repeated title
  // band, so fit-to-page can paginate them instead of dividing an area.
  const fitRowTwips: Array<number> = [];
  const fitRowBreaks = new Set<number>();
  const manualRowBreaks = new Set(honouredBreaks(worksheet, 'rows'));
  let fitTitleTwips = 0;
  for (let r = 0; r < rowCount; r++) {
    if (hiddenRows.has(r)) continue;
    const twips = rowHeightMap.get(r)?.heightTwips ?? DEFAULT_ROW_TWIPS;
    totalGridHeightTwips += twips;
    const abs = r + rowStart;
    if (manualRowBreaks.has(abs)) fitRowBreaks.add(fitRowTwips.length);
    if (print.titleRows && abs >= print.titleRows.startRow && abs <= print.titleRows.endRow) {
      fitTitleTwips += twips;
    }
    fitRowTwips.push(twips);
  }
  // §18.2.5 — the title columns that print, by their place among the visible ones.
  const titleSpan = visibleCols.flatMap((c, i) =>
    print.titleColumns &&
    c + colStart >= print.titleColumns.startColumn &&
    c + colStart <= print.titleColumns.endColumn
      ? [i]
      : [],
  );
  const titleColumns =
    titleSpan.length > 0 ? { start: titleSpan[0]!, end: titleSpan.at(-1)! } : undefined;
  const manualColBreaks = new Set(honouredBreaks(worksheet, 'cols'));
  const fitColBreaks = new Set<number>();
  visibleCols.forEach((c, i) => {
    if (manualColBreaks.has(c + colStart)) fitColBreaks.add(i);
  });
  // The extent that has to fit is the grid's OR the drawings', whichever
  // reaches further — see PrintContext.drawingExtentPt.
  const drawing = print.drawingExtentPt;
  const printScale =
    print.screen || beside
      ? (beside?.scale ?? 1)
      : computePrintScale(
          worksheet,
          Math.max(totalGridTwips, Math.round((drawing?.widthPt ?? 0) * TWIPS_PER_POINT)),
          sheetContentWidthTwips(worksheet),
          Math.max(totalGridHeightTwips, Math.round((drawing?.heightPt ?? 0) * TWIPS_PER_POINT)),
          sheetContentHeightTwips(worksheet),
          {
            rowTwips: fitRowTwips,
            rowBreaks: fitRowBreaks,
            titleTwips: fitTitleTwips,
            colTwips: visibleWidths,
            colBreaks: fitColBreaks,
            titleColTwips: titleSpan.reduce((sum, i) => sum + visibleWidths[i]!, 0),
          },
        );
  const scaled = printScale < 0.999;
  if (print.scaleSink) print.scaleSink.value = printScale;
  // §20.5 — where the grid stands on its sheet, for the drawings over it
  // (TableOverlay): every row and column before the window counted, a hidden
  // one at nothing, at the print scale. Paper only — a window draws its
  // drawings over the whole sheet as it is.
  let sheetTopTwips = print.screen
    ? undefined
    : tracksBeforeTwips(
        rowStart,
        defaultRowTwips,
        worksheet.rowHeights.map((h) => ({
          index: h.row,
          twips: h.hidden ? 0 : Math.round(h.heightPt * TWIPS_PER_POINT),
        })),
      ) * printScale;
  const sheetLeftPt = print.screen
    ? undefined
    : twipsToPt(
        Math.round(
          tracksBeforeTwips(
            colStart,
            defaultColTwips,
            worksheet.columns.flatMap((col) => {
              const twips = col.hidden ? 0 : columnTwips(col.widthChars, charTwipsUnit);
              const out: Array<{ index: number; twips: number }> = [];
              for (let abs = col.min - 1; abs <= Math.min(col.max - 1, colStart - 1); abs++) {
                out.push({ index: abs, twips });
              }
              return out;
            }),
          ) * printScale,
        ),
      );

  // Manual <rowBreaks>: each brk id is the 0-based row that starts a new page →
  // force a page break before that (absolute) row.
  const breakRows = new Set(print.screen ? [] : honouredBreaks(worksheet, 'rows'));

  // DoS guard: bound the total rendered text per sheet. A crafted file can
  // reference a multi-MB string from thousands of cells (poc-shared-strings:
  // 12 000 cells × one ~1 MB string); shaping/line-breaking that per cell hangs
  // the renderer. Real sheets are far under this budget; once it is exhausted
  // the remaining cells render empty.
  let textBudget = MAX_SHEET_TEXT_CHARS;
  // Reported once, on the cell that first runs the budget dry — every later
  // cell would repeat the same fact.
  let textBudgetReported = false;
  let accountsReported = false;
  // A web page has the browser's own lines, close under the letters.
  const drawsAccounts =
    !print.byLibreOffice && !(print.screen && !print.image) && styles.fonts.some(isForAccounts);

  // Cells sharing a cellXf reuse the SAME properties objects — not equal
  // copies. The style cascade memoizes by object identity, so on grid-shaped
  // sheets the resolved-property population collapses to one per distinct xf
  // instead of one per cell (POI bug62181: ~0.4M cells of a handful of xfs
  // OOMed a 512 MB heap on per-cell copies).
  const runPropsByXf = new Map<XlsxCellXf | undefined, RunProperties>();
  const cellRunProps = (xf: XlsxCellXf | undefined): RunProperties => {
    let props = runPropsByXf.get(xf);
    if (props === undefined) {
      const base = xf ? runPropsFromXf(xf, styles) : {};
      props = scaled ? scaleRunFont(base, printScale) : base;
      runPropsByXf.set(xf, props);
    }
    return props;
  };
  // A cell whose text reads from the right is a `bidi` paragraph: that is the
  // base direction its words are ordered in. In such a paragraph "left" and
  // "right" name the line's start and end (§17.3.1.13), which every target
  // turns back into sides — so the side the cell SHOWS is stored crossed over.
  // One its §18.8.1 `readingOrder` reads from the left says so (`bidi: false`),
  // or the layout would read Hebrew-first text right to left after all.
  const paraPropsByAlignment = new Map<string, ParagraphProperties>();
  const cellParaProps = (
    alignment: Alignment | undefined,
    direction: 'rtl' | 'ltr' | 'context',
  ): ParagraphProperties => {
    const memoKey = `${alignment ?? ''}|${direction}`;
    let props = paraPropsByAlignment.get(memoKey);
    if (props === undefined) {
      const rtlText = direction === 'rtl';
      const stored = rtlText ? crossedOver(alignment) : alignment;
      props = {
        ...(stored ? { alignment: stored } : {}),
        ...(rtlText ? { bidi: true } : direction === 'ltr' ? { bidi: false } : {}),
      };
      paraPropsByAlignment.set(memoKey, props);
    }
    return props;
  };

  // …and so do the lines of accounts and the last lines of the cells in their row, which
  // leave room for them.
  const overAccounts = shared(
    (props: ParagraphProperties): ParagraphProperties => ({
      ...props,
      spacingAfter: pt(ACCOUNTS_ROOM_PT * printScale),
    }),
  );
  const overLine = shared(
    (props: RunProperties): RunProperties => ({
      ...props,
      accountsUnderlinePt: pt(printScale),
    }),
  );

  // §18.3.1.18 conditional formatting (E-SHEET SC1): a per-cell fill/font
  // override evaluated from the sheet's rules. undefined when the sheet has none
  // — the cell loop then takes the byte-identical base-format path.
  const cfFormatter: CellConditionalFormatter | undefined = buildConditionalFormatter(
    worksheet.conditionalFormats,
    styles,
    worksheet.cells,
    // Resolve a cell's string value for the W5 text / duplicate-unique rules and
    // the W9 expression engine's references to text cells.
    (cell) => resolveCellText(cell, sharedStrings, styles, date1904, print.byLibreOffice),
    date1904,
    print.now,
    print.sheetGrids,
    print.sheetName,
    print.definedNames,
    (what) =>
      print.losses?.push({
        severity: 'dropped',
        feature: FEATURES.cellFormatting,
        detail: `a conditional format is not worked out: ${what}`,
        ...(print.sheetName ? { where: `sheet "${print.sheetName}"` } : {}),
      }),
    print.byLibreOffice,
  );

  // Sparklines (E-SHEET SC2): host-cell (absolute key) → resolved value series.
  // Empty when the sheet has no sparklines, so the cell loop stays unchanged.
  const sparklineByCell = buildSparklineLookup(worksheet, print);

  // Excel tables (E-SHEET SC3): cell (absolute key) → banded/header fill + header
  // text colour. Empty when the sheet has no table parts. Applied below the
  // cell's own fill and below conditional formatting.
  const tableFormatByCell = buildTableFormatLookup(worksheet);
  // How the Normal style names its text colour: a cell naming its own the
  // same way takes a table's.
  const normalColorRef = styles.fonts[0]?.colorRef;

  // §18.3.1.33 data-validation `list` cells (E-SHEET SV1): the ranges whose cells
  // should paint an in-cell dropdown affordance. Empty (the dropdown block is
  // then skipped, byte-identical) unless the sheet has a shown list validation.
  const dropdownRanges = listDropdownRanges(worksheet.dataValidations);

  // The column bands the grid will be split into, in LOCAL column indices — a
  // band boundary is a page edge, and overflowing text stops at one. Computed
  // here rather than at the split below because the row loop needs it: text
  // clipped against the whole grid's width, then sliced into a band, is clipped
  // to twice the room it actually gets and wraps anyway (the Infos sheet of
  // tdf171828.xlsx wrapped to three lines inside a one-line row).
  const bandEndOfCol = new Map<number, number>();
  {
    const widthsForBands = scaledColumnWidths(visibleWidths, printScale, scaled);
    const total = widthsForBands.reduce((sum, w) => sum + w, 0);
    const breaks = new Set<number>();
    for (const brk of honouredBreaks(worksheet, 'cols')) {
      const local = brk - colStart;
      if (local > 0 && local < colCount) breaks.add(local);
    }
    const wide = worksheet.fitToPage ? (worksheet.pageSetup?.fitToWidth ?? 1) : 1;
    const width = sheetContentWidthTwips(worksheet);
    // A screen has no bands, and text runs on across the whole row.
    if (
      !print.screen &&
      colCount > 1 &&
      bandsAcross(worksheet, wide) &&
      (total > width || breaks.size > 0)
    ) {
      for (const band of computeColumnBands(widthsForBands, width, breaks, titleColumns)) {
        for (let i = band.start; i <= band.end; i++) {
          bandEndOfCol.set(visibleCols[i] ?? i, visibleCols[band.end] ?? band.end);
        }
      }
    }
  }

  // The columns beside a cell its text may run on over: the ones that hold
  // nothing, whatever they are filled or ruled with, on this page or the next.
  // A merge is a box of its own, empty or not. (Excel's print of our probe
  // run1, which has each of them.) A hidden column is not on the page: it
  // neither stops the text nor gives it any room.
  const isFree = (r: number, col: number): boolean => {
    const at = key(r + rowStart, col + colStart);
    if (insideMerge.has(at) || mergeOrigins.has(at) || sparklineByCell.has(at)) return false;
    return !stopsText(cellMatrix[r]?.[col]);
  };
  const roomBeside = (
    r: number,
    [first, last]: readonly [number, number],
    flow: Alignment,
  ): { before: number; after: number } | undefined => {
    let [before, after] = [0, 0];
    for (let col = first - 1; flow !== 'left' && col >= 0; col--) {
      if (hiddenCols.has(col)) continue;
      if (!isFree(r, col)) break;
      before++;
    }
    for (let col = last + 1; flow !== 'right' && col < colCount; col++) {
      if (hiddenCols.has(col)) continue;
      if (!isFree(r, col)) break;
      after++;
    }
    return before + after > 0 ? { before, after } : undefined;
  };
  // The one cell to the left, on the same page, where nothing stands in it and
  // no rule between.
  const overhangRoom = (r: number, c: number): { before: number; after: number } | undefined => {
    let left = c - 1;
    while (left >= 0 && hiddenCols.has(left)) left--;
    if (left < 0 || bandEndOfCol.get(left) !== bandEndOfCol.get(c)) return undefined;
    if (!isFree(r, left)) return undefined;
    const xf = styles.cellXfs[cellMatrix[r]?.[left]?.styleIndex ?? 0];
    if (xf && bordersFromXf(xf, styles)?.right) return undefined;
    return { before: 1, after: 0 };
  };
  // How many columns of the grid a merged range covers: none past the window's
  // edge, and a hidden one is not on the page.
  const visibleSpan = (merge: MergedRange): number => {
    let span = 0;
    for (let a = merge.startColumn; a <= Math.min(merge.endColumn, colWindowEnd); a++) {
      if (!hiddenCols.has(a - colStart)) span++;
    }
    return span;
  };
  // §18.3.1.55 — a merged range leaves each of its cells its own format, and
  // Excel draws on the range's outline what each cell there states for the side
  // it has on it, and nothing of the first cell's for the others (our probe
  // mrg1): the rules a row of the range draws. `stated` is what a table style or
  // a conditional format says of the whole of it, whatever its cells do.
  const mergeRules = (
    merge: MergedRange,
    r: number,
    origin?: Readonly<Record<'borders' | 'stated', CellBorders | undefined>>,
  ): { borders?: CellBorders; spannedRules?: SpannedRules } => {
    const first = merge.startColumn - colStart;
    const last = Math.min(merge.endColumn, colWindowEnd) - colStart;
    const foot = Math.min(merge.endRow, rowWindowEnd) - rowStart;
    const at = (row: number, c: number): CellBorders | undefined => {
      if (origin && row === r && c === first) return origin.borders;
      const xf = styles.cellXfs[cellMatrix[row]?.[c]?.styleIndex ?? 0];
      return cellMatrix[row]?.[c] && xf && scaleBorders(bordersFromXf(xf, styles), printScale);
    };
    const along = (row: number, side: 'top' | 'bottom'): Array<Border | undefined> => {
      const out: Array<Border | undefined> = [];
      for (let c = first; c <= last; c++) if (!hiddenCols.has(c)) out.push(at(row, c)?.[side]);
      return out;
    };
    const { diagonalUp, diagonalDown } = origin?.borders ?? {};
    const tops = origin && !origin.stated?.top ? along(r, 'top') : [];
    const feet = (origin || r === foot) && !origin?.stated?.bottom ? along(foot, 'bottom') : [];
    const borders = openWhereCut(
      ruled({
        top: origin?.stated?.top ?? tops[0],
        right: origin?.stated?.right ?? at(r, last)?.right,
        bottom: origin?.stated?.bottom ?? feet[0],
        left: at(r, first)?.left,
        diagonalUp,
        diagonalDown,
      }),
      cutOf(merge),
    );
    const cut = cutOf(merge);
    const spannedRules = {
      ...(differ(tops) && !cut?.abovePt ? { top: tops } : {}),
      ...(differ(feet) && !cut?.belowPt ? { bottom: feet } : {}),
    };
    return {
      ...(borders ? { borders } : {}),
      ...(spannedRules.top || spannedRules.bottom ? { spannedRules } : {}),
    };
  };
  // §18.18.40 `centerContinuous` — the last column a cell's text is centred
  // across: the empty cells after it that say the same. Excel (probe run2)
  // sets the text in all of them as in one cell, a number too, and lets it run
  // on out of them where it is wider still.
  const selectionEnd = (r: number, c: number): number => {
    const isAcross = (cell: WorksheetCell | undefined): boolean =>
      styles.cellXfs[cell?.styleIndex ?? 0]?.alignment?.horizontal === 'centerContinuous';
    if (!isAcross(cellMatrix[r]?.[c]) || !cellHasContent(cellMatrix[r]?.[c])) return c;
    let last = c;
    for (let col = c + 1; col < colCount; col++) {
      if (hiddenCols.has(col)) continue;
      if (!isFree(r, col) || !isAcross(cellMatrix[r]?.[col])) break;
      last = col;
    }
    return last;
  };

  // How far a merged cell reaches out of the window, on each side.
  let across: TrackSpan | undefined;
  let down: TrackSpan | undefined;
  const columnsAcross = (): TrackSpan =>
    (across ??= trackSpans(
      defaultColTwips,
      worksheet.columns.map((col) => ({
        first: col.min - 1,
        last: col.max - 1,
        twips: col.hidden ? 0 : columnTwips(col.widthChars, charTwipsUnit),
      })),
    ));
  const cutOf = (part: MergedRange): CellCut | undefined => {
    const m = wholeMerge.get(part) ?? part;
    if (!cutsBoxes || (m === part && isWholeInWindow(m))) return undefined;
    const apart = columnsAcross();
    down ??= trackSpans(
      defaultRowTwips,
      worksheet.rowHeights.map((h) => ({
        first: h.row,
        last: h.row,
        twips: h.hidden ? 0 : Math.round(h.heightPt * TWIPS_PER_POINT),
      })),
    );
    const scaledPt = (twips: number): Pt => twipsToPt(Math.round(twips * printScale));
    const beforePt = scaledPt(apart(m.startColumn, part.startColumn));
    const afterPt = scaledPt(apart(Math.min(m.endColumn, colWindowEnd) + 1, m.endColumn + 1));
    return {
      beforePt,
      afterPt,
      abovePt: scaledPt(down(m.startRow, part.startRow)),
      belowPt: scaledPt(down(Math.min(m.endRow, rowWindowEnd) + 1, m.endRow + 1)),
      ...(beforePt > 0 ? { comesFromBefore: true } : {}),
      ...(afterPt > 0 ? { goesOnAfter: true } : {}),
    };
  };
  // How wide the words of a cell come out that may stand on two pages (see bandedTables).
  const wordsOf = new Map<TableCell, WordsAcross>();
  // How many cells hold more than a page shows of them (SHOWN_LETTERS).
  // A page and an image leave the rest out; an HTML view has the whole text.
  const cutsLetters = cutsBoxes || print.image === true;
  let cutTexts = 0;

  const rows: Array<TableRow> = [];
  // §18.3.1.70 `headings` — the sheet row each emitted row IS, for the printed
  // row-number column. Hidden rows are skipped, so the two do not agree.
  const rowNumbers: Array<number> = [];
  // Where the first print-title row landed in `rows`. Not derivable from the
  // row index afterwards — hidden rows are skipped, so the two do not agree.
  let titleRowIndex = -1;
  // A print area cuts the sheet out of the whole of it: words that run on from a
  // cell beside it stand in it as far as they come (Excel for Mac, our probe
  // lng1), over the area's own first or last cell in the row.
  const wordsIntoArea = (): void => {
    const [first, last] = [visibleCols[0], visibleCols.at(-1)];
    if (first === undefined || last === undefined) return;
    // The cell nearest to the area on each side of a row that stops words.
    const before = new Map<number, WorksheetCell>();
    const after = new Map<number, WorksheetCell>();
    for (const cell of worksheet.cells) {
      const { row, column } = cell;
      if (column >= colStart && column <= colWindowEnd) continue;
      if (row < rowStart || row > rowWindowEnd || !stopsText(cell)) continue;
      const side = column < colStart ? before : after;
      const was = side.get(row)?.column;
      if (was === undefined || (side === before ? column > was : column < was)) side.set(row, cell);
    }
    // The rows and columns of those whose words may come as far as the area.
    const far = { startRow: Infinity, endRow: -1, startColumn: colStart, endColumn: colWindowEnd };
    for (const cell of [...before.values(), ...after.values()]) {
      const { row, column } = cell;
      const isBefore = column < colStart;
      const free = isFree(row - rowStart, isBefore ? first : last);
      if (!free || !isText(cell) || hiddenRows.has(row - rowStart)) continue;
      const letters = resolveCellText(cell, sharedStrings, styles, date1904).slice(
        0,
        SHOWN_LETTERS,
      );
      const unit = charTwips(styles.cellXfs[cell.styleIndex ?? 0], styles, textTwipsUnit);
      const between = isBefore ? [column + 1, colStart] : [colWindowEnd + 1, column];
      const gap = columnsAcross()(between[0]!, between[1]!);
      if (estimateChars(letters) * unit * (1 + ESTIMATE_SLACK) < gap) continue;
      far.startRow = Math.min(far.startRow, row);
      far.endRow = Math.max(far.endRow, row);
      far.startColumn = Math.min(far.startColumn, column);
      far.endColumn = Math.max(far.endColumn, column);
    }
    if (far.endRow < 0) return;
    const { losses: _l, scaleSink: _s, bandSink: _b, headingSink: _h, ...quiet } = print;
    const wide: GridBeside = { scale: printScale };
    gridBody(worksheet, sharedStrings, styles, date1904, { ...quiet, printArea: far }, wide);
    if (!wide.made) return;
    const { columns, widths, words } = wide.made;
    const band = {
      start: columns.indexOf(first + colStart),
      end: columns.indexOf(last + colStart),
    };
    const seats = wordsFromBeside(wide.made.rows, widths, words, band);
    const rowAt = new Map(rowNumbers.map((number, i) => [number, i]));
    for (const [i, { first: atStart, last: atEnd }] of seats.entries()) {
      const at = rowAt.get(wide.made.rowNumbers[i]!);
      const row = at === undefined ? undefined : rows[at];
      if (at === undefined || !row || (!atStart && !atEnd)) continue;
      const cells = [...row.cells];
      const seat = (index: number, seated: SeatedWords | undefined): void => {
        const own = cells[index];
        if (!seated || !own || own.content.length > 0 || own.properties.colSpan) return;
        cells[index] = seated.cell;
        if (seated.words) wordsOf.set(seated.cell, seated.words);
      };
      seat(0, atStart);
      seat(cells.length - 1, atEnd);
      rows[at] = { ...row, cells };
    }
  };
  for (let r = 0; r < rowCount; r++) {
    if (hiddenRows.has(r)) continue;
    const absR = r + rowStart;
    const cells: Array<TableCell> = [];
    // Columns swallowed by a cell overflowing rightwards over them (see the
    // overflow block below). Reset per row; filled left-to-right, so a column
    // is always marked before the loop reaches it.
    const overflowed = new Set<number>();
    // The local column each emitted cell starts at, and the right-aligned cells
    // that want space to their left — both consumed by absorbLeftwards below.
    const cellColumns: Array<number> = [];
    const leftOverflow: Array<LeftOverflow> = [];
    const crossings: Array<{ index: number; overTwips: number; flow: Alignment }> = [];
    // The words of a row with a line of accounts stand so much higher, all of them, and
    // the row is so much taller where it states no height, with a cell of that font empty too.
    const isAccounts =
      drawsAccounts &&
      cellMatrix[r]!.some((ws, c) => {
        const font = ws && styles.fonts[styles.cellXfs[ws.styleIndex ?? 0]?.fontId ?? 0];
        return font && isForAccounts(font) && !hiddenCols.has(c);
      });
    if (isAccounts && !statedRows.has(r)) {
      const heightTwips = defaultRowTwips + ACCOUNTS_ROOM_PT * TWIPS_PER_POINT;
      rowHeightMap.set(r, { heightTwips, heightRule: 'atLeast' });
    }
    for (let c = 0; c < colCount; c++) {
      if (hiddenCols.has(c) || overflowed.has(c)) continue;
      const absC = c + colStart;
      const merge = mergeOrigins.get(key(absR, absC));
      const insideNotOrigin = insideMerge.has(key(absR, absC));
      if (insideNotOrigin && !merge) {
        // Origin sits to our left in the same row OR above in same column.
        // Above-in-same-column case becomes a vMerge=continue cell so the
        // visual column count of this row stays equal to colCount.
        const verticalParent = verticalMergeParent(merges, absR, absC);
        if (verticalParent && absC === verticalParent.startColumn) {
          // A merge is ONE box, and its continuation rows carried no paint at
          // all — so a two-row merge filled one row's worth and its outline had
          // no bottom edge: 50299.xlsx's A2:A3 came out 13.6pt tall where both
          // references draw 27. Excel fills a merged range with the ORIGIN's
          // fill and draws its outline by the cells it runs along (mergeRules).
          const originCell =
            cellMatrix[verticalParent.startRow - rowStart]?.[verticalParent.startColumn - colStart];
          const originXf = originCell ? styles.cellXfs[originCell.styleIndex ?? 0] : undefined;
          cells.push(
            makeVerticalContinuation(
              verticalParent,
              visibleSpan(verticalParent),
              absR,
              rowWindowEnd,
              {
                shading: originXf ? shadingFromXf(originXf, styles) : undefined,
                ...mergeRules(verticalParent, r),
              },
            ),
          );
        }
        // else: this column is spanned horizontally by an earlier cell in
        // this row → omit entirely so gridSpan layout works.
        continue;
      }

      const ws = cellMatrix[r]?.[c];
      // The value in the pieces its format lays it out in — where it leaves a
      // blank a character wide and where it fills the cell (formatNumberParts).
      // A number under a format of its own is formatted once, as its pieces;
      // General is narrowed to its column below and leaves no blanks.
      // (LibreOffice writes General as a custom format of its own, and it is no
      // other: Excel narrows it the same, probe gen1.)
      const statedFmtId = ws ? (styles.cellXfs[ws.styleIndex ?? 0]?.numFmtId ?? 0) : 0;
      const fmtId = numberFormatCode(statedFmtId, styles.numFmts) === undefined ? 0 : statedFmtId;
      // §18.8.1 textRotation — how the cell's text is turned, and how long a
      // line of it the height its rows state holds. Where they state none the
      // row grows to the text, and there is no such length.
      const turn = ws
        ? turnOf(styles.cellXfs[ws.styleIndex ?? 0]?.alignment?.textRotation)
        : undefined;
      const lastCol = print.textRooms && !merge && turn === undefined ? selectionEnd(r, c) : c;
      let [textAcross, boxTwips] = [0, columnWidths[c]!];
      for (let k = c + 1; k <= lastCol; k++) {
        if (hiddenCols.has(k)) continue;
        textAcross++;
        boxTwips += columnWidths[k]!;
      }
      const mergeEndRow = merge ? Math.min(merge.endRow, rowWindowEnd) - rowStart : r;
      const rowIsStated = mergeEndRow > r || statedRows.has(r);
      let turnedTwips: number | undefined;
      if (turn !== undefined && rowIsStated) {
        let heightTwips = 0;
        for (let k = r; k <= mergeEndRow; k++) heightTwips += rowHeightMap.get(k)!.heightTwips;
        const sizePt = styles.fonts[styles.cellXfs[ws!.styleIndex ?? 0]?.fontId ?? 0]?.sizePt ?? 11;
        turnedTwips = turnedLengthTwips(heightTwips, sizePt, turn) * (scaled ? printScale : 1);
      }
      let shown: FormattedValue | undefined =
        ws?.type === 'n' && ws.rawValue.length > 0 && fmtId !== 0
          ? formatNumberParts(ws.rawValue, fmtId, styles.numFmts, date1904, print.byLibreOffice)
          : undefined;
      let text = shown
        ? shown.text
        : ws
          ? resolveCellText(ws, sharedStrings, styles, date1904, print.byLibreOffice)
          : '';
      // A text in several fonts (E-SHEET W6) is one document-model run per <r>,
      // each layering its <rPr> over the cell font; every other stays a single run.
      const richRuns = ws && richRunsOf(ws, sharedStrings, print.sharedStringRuns);
      // Whether a General number is too wide for every way General may write it.
      let generalOverflow = false;
      // General is not a fixed format: a spreadsheet shows as many decimals as
      // the column has room for and ROUNDS to that, and falls back to
      // scientific notation when the integer part alone will not fit. Rendering
      // every stored digit and letting the cell clip it turns
      // 4.3900875881221957 into "4.390087" (Sparklines.xlsx) and 1161014163
      // into "1161014" (escape-unicode.xlsx) — the second reads as a number a
      // thousand times smaller, with nothing to say a digit was cut.
      // …but only for a cell that HOLDS a number. §18.3.1.4 gives `t` the
      // default "n", so `<c r="C49" s="3"/>` — a cell present only to carry a
      // style — arrives here typed numeric with an empty value, and `Number('')`
      // is 0, not NaN. Rounding that emptiness printed a `0` in every styled
      // blank: invalid_ext_data_validation.xlsx grew a whole page holding one.
      if (ws?.type === 'n' && ws.rawValue.length > 0 && fmtId === 0) {
        // (A turned number's room is a height, which is no count of the
        // document's digits: there it counts at the width it is drawn.)
        const numberXf = styles.cellXfs[ws.styleIndex ?? 0];
        const unit =
          turn === undefined
            ? countedDigitTwips(numberXf, styles, charTwipsUnit)
            : drawnDigitTwips(numberXf, styles, textTwipsUnit);
        // Whether a General rendering fits is the DOCUMENT's question, not the
        // page's: §18.3.1.13 defines a column's unit as the width of its font's
        // widest digit, and Excel gives up decimals against that. Measuring in
        // the face we happen to draw with — 18 % wider here — took a digit off
        // every long number on WithChartSheet.xlsx, printing 1563287.13 where
        // Excel and LibreOffice print 1563287.125. Dividing by our own digit
        // puts the estimate back in the document's terms, exactly as
        // `tooWideToShow` does.
        // …and the room is the column's less the 5px its width carries for the
        // cell's padding (§18.3.1.13): Excel's own PDF fits 4, 5, 6, 9 and 11
        // digits in columns 5, 6, 7, 10 and 12 wide, where counting the
        // padding as room kept one digit more than it shows, and clipped
        // -10000000000 at the column's edge where Excel writes -1E+10. A
        // merged cell's room is the whole merge's: measured by its first
        // column alone, tdf118668.xlsx's 7.72 across two columns came out 7.7.
        const digit = charWidthUnits('0');
        if (unit > 0 && digit > 0) {
          let widthTwips = boxTwips;
          if (merge) {
            widthTwips = 0;
            for (let a = merge.startColumn; a <= Math.min(merge.endColumn, colWindowEnd); a++) {
              const i = a - colStart;
              if (i >= 0 && i < colCount && !hiddenCols.has(i)) widthTwips += columnWidths[i]!;
            }
          }
          // …and a turned number's room is along its line: the row's height,
          // where Excel for Mac narrows 123456789 to 1E+08 in 30 pt read
          // upwards and to 1.2E+08 at 45 degrees (probe trC).
          if (turn !== undefined) widthTwips = (turnedTwips ?? Infinity) + COL_PADDING_TWIPS;
          const room = (widthTwips - COL_PADDING_TWIPS) / unit;
          const fits = (candidate: string): boolean => estimateChars(candidate) / digit <= room;
          text = generalToWidth(ws.rawValue, fits);
          generalOverflow = !fits(text);
        }
      }
      // The full (pre-truncation) text feeds conditional-format text/dup rules (W5).
      const cfText = text.length > 0 ? text : undefined;
      if (hidesZeros && ws?.type === 'n' && ws.rawValue !== '' && Number(ws.rawValue) === 0) {
        shown = undefined;
        text = '';
        generalOverflow = false;
      }
      // …and a text cell then SHOWS its string through the format's text
      // section — `_(@_)` pads it, `"["@"]"` brackets it, `;;;` hides it. The
      // conditional-format rules keep `cfText`: they test the value, not its display.
      if (
        ws &&
        (ws.type === 's' || ws.type === 'str' || ws.type === 'inlineStr') &&
        fmtId !== 0 &&
        fmtId !== 49
      ) {
        shown = formatTextParts(text, fmtId, styles.numFmts);
        text = shown.text;
      }
      if (text.length > textBudget) {
        shown = undefined;
        text = text.slice(0, Math.max(0, textBudget));
        if (!textBudgetReported) {
          textBudgetReported = true;
          print.losses?.push({
            severity: 'dropped',
            feature: FEATURES.text,
            detail: `per-sheet text budget of ${MAX_SHEET_TEXT_CHARS} characters exhausted; the remaining cells render empty`,
            ...(print.sheetName ? { where: `sheet "${print.sheetName}"` } : {}),
          });
        }
      }
      textBudget -= text.length;
      // §18.3.1.4: `s` is optional and defaults to 0 — a cell without it is
      // formatted by cellXfs[0], the workbook's Normal style, not by nothing at
      // all. Treating "absent" as "unstyled" gave every such cell the layout's
      // own defaults: simple-monthly-budget.xlsx writes all of its item labels
      // without `s`, so a 9pt slate-blue table came out 11pt black.
      const xf = ws
        ? styles.cellXfs[ws.styleIndex ?? 0]
        : defaultStyleAt(absR, absC, styles.cellXfs);
      let runProps = cellRunProps(xf);
      let ruled = accountsOf(xf && styles.fonts[xf.fontId], richRuns);
      // Whether the text keeps the colour its font names as Normal names it —
      // the one a table style may replace.
      let normalColored =
        (xf ? styles.fonts[xf.fontId] : styles.fonts[0])?.colorRef === normalColorRef;
      // §18.8.31: the section that applied may name a colour — `[Red]-#,##0.00`
      // is how every accounting format marks a negative. It belongs to the
      // format, not to the font, and conditional formatting still overrides it.
      if (ws?.type === 'n' && xf?.numFmtId) {
        const fmtColor = numberFormatColorHex(ws.rawValue, xf.numFmtId, styles.numFmts);
        if (fmtColor !== undefined && fmtColor !== runProps.colorHex) {
          runProps = { ...runProps, colorHex: fmtColor };
          normalColored = false;
        }
      }
      const alignment = alignmentFromXf(xf, ws?.type, text);
      // Which way the text runs ON, in the file's column order (flowAlignment).
      const flow = flowAlignment(alignment, rtl);
      let shading = xf ? shadingFromXf(xf, styles) : undefined;
      // A table's banded/header fill + header text colour sit below the cell's
      // own fill (used only when the cell declares none) and below conditional
      // formatting (E-SHEET SC3).
      const tableFmt = tableFormatByCell.get(key(absR, absC));
      if (!shading && tableFmt?.shading) shading = tableFmt.shading;
      // The style's colour sits under the cell's own: a cell whose font names
      // its colour as Normal does takes the table's — white on a dark header —
      // and any other keeps it. Excel's own PDF tells the two blacks apart: a
      // header in `theme="1"` turns white, one in `rgb="FF000000"`, or in a
      // font with no colour at all, stays black.
      if (tableFmt?.fontColorHex && normalColored) {
        runProps = { ...runProps, colorHex: tableFmt.fontColorHex };
      }
      if (tableFmt?.bold && !runProps.bold) runProps = { ...runProps, bold: true };
      // §18.3.1.63's scale reduces the printed image, rules included: 56274.xlsx
      // prints at 66%, where a `thin` edge is 0.495pt and we stroked the full
      // 0.75 — half again too heavy, and doubled in device pixels.
      let borders = xf ? scaleBorders(bordersFromXf(xf, styles), printScale) : undefined;
      let stated: CellBorders | undefined;
      // …and the table's rules under the cell's own, edge by edge.
      if (tableFmt?.borders) {
        const fromStyle = { ...mapXlsxBorder(tableFmt.borders) };
        // …and under one as heavy that the next cell states for the edge they share.
        const givesWay = (side: 'right' | 'bottom', cell: WorksheetCell | undefined): boolean => {
          const next = cell && styles.cellXfs[cell.styleIndex ?? 0];
          const stated =
            next && bordersFromXf(next, styles)?.[side === 'right' ? 'left' : 'top']?.width;
          return stated !== undefined && stated >= (fromStyle[side]?.width ?? 0);
        };
        if (givesWay('right', cellMatrix[r]?.[c + 1])) delete fromStyle.right;
        if (givesWay('bottom', cellMatrix[r + 1]?.[c])) delete fromStyle.bottom;
        borders = { ...scaleBorders(fromStyle, printScale), ...borders };
      }
      let dataBar: CellDataBar | undefined;
      let icon: CellIcon | undefined;
      const sparkline = sparklineByCell.get(key(absR, absC));

      // Conditional formatting (E-SHEET SC1/SC1b/SC1c): the applicable rules
      // override the cell's fill/font and may add an in-cell data bar. Only number
      // cells carry a comparable value; no formatter ⇒ block skipped (byte-identical).
      if (cfFormatter && ws) {
        // §18.3.1.4 types a value-less cell "n" by default, and `Number('')` is
        // 0 — which is exactly how Excel and Calc compare it: a rule written
        // `cellIs equal 0` colours the empty cells too, and 48539.xlsx paints
        // its whole Pass/Fail column that way. What a blank is NOT is a value
        // that can repeat, so it goes to the formatter flagged.
        const blank = ws.rawValue.length === 0 && ws.inlineText === undefined;
        const cfValue =
          ws.type === 'n' && Number.isFinite(Number(ws.rawValue)) ? Number(ws.rawValue) : undefined;
        const over = cfFormatter(absR, absC, cfValue, cfText, blank);
        if (over) {
          if (over.fillHex) shading = { colorHex: over.fillHex };
          if (over.dataBar) dataBar = over.dataBar;
          // §18.8.9 — a rule may change how the VALUE reads, not just how the
          // cell looks. Every dxf in new_cond_format_test.xlsx is a number
          // format and nothing else, so every one of its rules was a no-op.
          if (over.numberFormat !== undefined && ws.type === 'n' && ws.rawValue.length > 0) {
            shown = formatNumberParts(
              ws.rawValue,
              CF_NUMBER_FORMAT_ID,
              new Map([[CF_NUMBER_FORMAT_ID, over.numberFormat]]),
              date1904,
              print.byLibreOffice,
            );
            text = shown.text;
          }
          // §18.3.1.28 "Show Bar Only": the bar IS the cell's rendering, and
          // the number would sit on top of its own gauge. simple-monthly-budget
          // printed 2336 across the bar the reference draws bare.
          if (over.hideValue) {
            text = '';
            shown = undefined;
          }
          if (over.icon) {
            const lettersPt = runProps.fontSizePt ?? DEFAULT_FONT_PT;
            icon = lettersPt === DEFAULT_FONT_PT ? over.icon : { ...over.icon, lettersPt };
          }
          // §18.8.9 — a rule's edges win over the cell's own, edge by edge; a
          // border-only dxf is a whole rule that does nothing else.
          if (over.border) {
            stated = mapXlsxBorder(over.border);
            borders = { ...borders, ...stated };
          }
          runProps = applyCfOverride(runProps, over);
          if (over.underline !== undefined) ruled = accountsOf(over, undefined);
        }
      }
      const accounts = ruled !== 'some' && drawsAccounts && turn === undefined ? ruled : undefined;
      if (ruled && !accounts && text.length > 0 && !accountsReported) {
        accountsReported = true;
        print.losses?.push({
          severity: 'degraded',
          feature: FEATURES.cellFormatting,
          detail:
            'an underline of accounts is drawn as a plain one: close under the letters and no wider than they are',
          ...(print.sheetName ? { where: `sheet "${print.sheetName}"` } : {}),
        });
      }

      // Columns this cell's text runs over, set by the overflow block below.
      let overflowSpan = 1;
      let paintColumns = 1;
      // The right rule the run takes over from the last cell it absorbs.
      let overflowRightRule: Border | undefined;
      // §18.8.1 wrapText (E-SHEET W6): a wrapped cell keeps its full text — the
      // table cell layout breaks it to the cell width and the row grows (atLeast).
      const wrapText = wrapsText(xf);
      // Of words on one line a page shows the first 1024 letters, as Excel does.
      if (cutsLetters && !wrapText && ws?.type !== 'n' && text.length > SHOWN_LETTERS) {
        text = firstLetters([{ text }])[0]!.text;
        cutTexts++;
      }
      // §18.8.1 textRotation — a cell whose text is turned, at any angle or
      // stacked letter under letter (TurnedCellText).
      const rotated = turn !== undefined && text.length > 0;
      // A shrinkToFit cell keeps its full text too — the layout scales the font to
      // fit rather than clipping (Excel shrinks instead of overflowing).
      const shrinkToFit = xf?.alignment?.shrinkToFit === true && !wrapText && !rotated;
      // Cell overflow (Excel/Calc print model): a non-wrapping cell's text
      // overflows into EMPTY neighbours to the right (left/general alignment) but
      // is CLIPPED where an occupied cell blocks it — Calc renders only the part
      // that fits, dropping the rest. We mirror that for string cells (a wrapText,
      // rotated or shrinkToFit cell is exempt) so the rendered text matches Calc's.
      // A cell its format FILLS (`@*-`) is as wide as its box by definition and
      // runs nowhere: Excel's PDF shows `#` where its text is too long for it.
      // (A text in several fonts is drawn from its runs, not its format's
      // pieces, and so has no fill.)
      const fill = richRuns ? undefined : fillOf(shown);
      // Words alone run on: Excel shows a number that does not fit as a row of
      // `#`, and `fill` (§18.18.40) repeats the text inside its cell.
      const runsOn =
        print.spill !== false &&
        text.length > 0 &&
        !fill &&
        !merge &&
        !wrapText &&
        !rotated &&
        !shrinkToFit &&
        ws !== undefined &&
        isText(ws) &&
        xf?.alignment?.horizontal !== 'fill';
      const textTwips = estimateChars(text) * charTwips(xf, styles, textTwipsUnit);
      const textRoom =
        runsOn && print.textRooms && textTwips > boxTwips * NEARLY_FULL
          ? roomBeside(r, [c, lastCol], flow)
          : undefined;
      // A number that fits by the document's count and is drawn a little wider,
      // in our face, would lose its first character, the minus: it may stand
      // out over an empty neighbour, where no rule is crossed.
      const numberRoom =
        print.textRooms &&
        ws?.type === 'n' &&
        flow === 'right' &&
        !merge &&
        !wrapText &&
        !rotated &&
        !shrinkToFit &&
        !borders?.left &&
        textTwips > boxTwips * NEARLY_FULL
          ? overhangRoom(r, c)
          : undefined;
      if (
        runsOn &&
        !print.textRooms &&
        // A CENTRED cell spills as well — Excel and Calc run it out both ways.
        // Requiring left alignment kept tdf171828.xlsx's centred "unter
        // Berücksichtung der Sondertilgungen" inside its own 73pt column, where
        // it was cut to "unter Berücksic"; every other reader runs it across.
        (flow === 'left' || flow === 'center') &&
        // …but only a cell that OVERRUNS spills. There was no such test here at
        // all, so any left or centred string claimed every empty neighbour to
        // the end of its band — and since overflow is modelled as a colSpan,
        // the cell's fill, its rules and its centring went with them. 54524's
        // "X", 6.9pt of text in a 49.5pt column, painted two. The mirror path
        // for right-aligned cells below has had this predicate all along.
        textTwips > columnWidths[c]!
      ) {
        let cc = c + 1;
        // What blocks Excel's overflow is CONTENT — the text is drawn straight
        // across a filled or bordered neighbour, which keeps everything it
        // holds. We implement overflow as a column span, and a span erases what
        // it covers, so decoration is not free for us: it is safe to span only
        // where nothing would be lost. That is the common case in practice,
        // because a decorated empty neighbour usually belongs to the same band
        // as the cell overflowing into it — tdf171828.xlsx puts its labels in a
        // filled, top-ruled block and we clipped "Kreditsumme" to "Kre".
        // Anywhere the paint actually differs we still stop and clip, which is
        // visibly short but never visibly wrong.
        const neighbourIsFree = (col: number): boolean =>
          !stopsText(cellMatrix[r]?.[col]) &&
          // A cell inside a merge belongs to that merge, empty or not. Spanning
          // over its ORIGIN made the origin's own span disappear and the rest
          // of the merge paint nothing at all — tdf171828.xlsx lost the fill
          // and the thick rule over a whole column of its "mtl. Betrag" row.
          !insideMerge.has(key(absR, col + colStart)) &&
          !mergeOrigins.has(key(absR, col + colStart)) &&
          // Nothing may be lost…
          (!cellPaintsSomething(cellMatrix[r]?.[col], styles) ||
            spanPreservesPaint(cellMatrix[r]?.[col], styles, shading, borders, printScale)) &&
          !sparklineByCell.has(key(absR, col + colStart)) &&
          !(dropdownRanges.length > 0 && rangesCover(dropdownRanges, absR, col + colStart));
        const bandEnd = bandEndOfCol.get(c) ?? colCount - 1;
        // A hidden column is not on the page: it neither blocks the text nor
        // gives it any room, and — crucially — it is not one of the columns a
        // colSpan counts (see below).
        while (cc <= bandEnd && (hiddenCols.has(cc) || neighbourIsFree(cc))) cc++;
        // And one more when the only thing in the way is that cell's own right
        // rule — the closing edge of the band, which the span takes over. See
        // absorbableRightRule.
        if (
          cc <= bandEnd &&
          !stopsText(cellMatrix[r]?.[cc]) &&
          !sparklineByCell.has(key(absR, cc + colStart)) &&
          !(dropdownRanges.length > 0 && rangesCover(dropdownRanges, absR, cc + colStart))
        ) {
          const rule = absorbableRightRule(
            cellMatrix[r]?.[cc],
            styles,
            shading,
            borders,
            printScale,
          );
          if (rule) {
            overflowRightRule = rule;
            cc++;
          }
        }
        // The text is NOT cut here, whatever runs past the box. The cell is
        // marked noWrap (below) and the layout cuts it at the glyph, against
        // the font it draws in; an HTML page clips it in CSS. Cut here, by an
        // estimate, the STRING was lost in every medium that has no box to
        // clip against: Markdown and DOCX printed a column's "Монтаж кровли"
        // as "Монтаж кр", and an estimate in that medium is the value itself.
        //
        // Claim the empty neighbours the text runs over. Without this the cell
        // keeps its single column's width and the layout WRAPS the text inside
        // it — three stacked lines where Excel and LibreOffice draw one. The
        // grid still totals the same width, so nothing else on the row moves.
        if (cc > c + 1) {
          // In VISIBLE columns. A span is consumed against the emitted grid,
          // which skips hidden columns, so counting absolute ones overruns it
          // by however many are hidden inside the run — and an overrunning
          // span swallows the cell past its end. tdf100034.xlsx hides two
          // columns mid-row and lost the value in the one after them
          // ("Social Advocates for Youth", 100.00) on two of its four pages.
          overflowSpan = 0;
          for (let k = c; k < cc; k++) if (!hiddenCols.has(k)) overflowSpan++;
          for (let k = c + 1; k < cc; k++) overflowed.add(k);
          // How much of that run the paint covers. A swallowed neighbour that
          // paints NOTHING must stay bare — that is what paintColumns is for.
          // One that paints the same thing was swallowed on `spanPreservesPaint`'s
          // promise that the span repaints it, and painting only the origin
          // breaks that promise: 56644.xlsx's `LEAVE BLUE COLUMNS BLANK` sits in
          // F with G carrying the same blue of its own, and G came out white.
          paintColumns = 1;
          for (let k = c + 1; k < cc; k++) {
            if (hiddenCols.has(k)) continue;
            if (!cellPaintsSomething(cellMatrix[r]?.[k], styles)) break;
            paintColumns++;
          }
        }
      }
      // A merge is a box like any other and its text is cut at ITS edge — not at
      // its first column's, and not never: 50299.xlsx's
      // `$R[]{A,hideDuplicate=true}` ran out of a 48pt merge and across the three
      // cells beside it, where LibreOffice shows `$R[]{A,hide`. Cut, like every
      // cell's, by the layout at the merge's edge (noWrap below), not here.

      // §18.8.1 shrinkToFit (E-SHEET W6): instead of clipping, scale the font down
      // so the text fits its own column on one line. The grid auto-sizes columns to
      // content, so we shrink against the column's character capacity (the same
      // char model the clip uses) rather than a post-layout width.
      if (shrinkToFit && ws && text.length > 0) {
        // Measured in the font we DRAW with, not the workbook's: what has to fit
        // is the rendered line, and our face is the best part of a fifth wider
        // than Calibri. Scaled by the document's own character model instead,
        // ShrinkToFit.xlsx still overran its column and wrapped onto a second
        // line where every reader keeps it on one.
        // `xf` is non-nullish here (shrinkToFit was derived from xf.alignment).
        const drawnTwips =
          (estimateChars(text) / charWidthUnits('0')) * charTwips(xf, styles, textTwipsUnit);
        const room = boxTwips;
        if (drawnTwips > room) {
          const baseHalfPt = (styles.fonts[xf.fontId]?.sizePt ?? 11) * 2;
          // Floor, never round: a half point up is a line that does not fit.
          const scaledHalfPt = Math.max(2, Math.floor((baseHalfPt * room) / drawnTwips));
          runProps = { ...runProps, fontSizePt: halfPtToPt(scaledHalfPt) };
        }
      }

      // A cell carrying a note, as a window flags it (E-SHEET W7).
      const noteFlag = print.noteFlags?.get(noteKey(absR, absC));
      // A data-validation `list` cell (E-SHEET SV1). The HTML writer paints an
      // affordance for it; the paginated layout deliberately does not — see
      // CellProperties.dropdown.
      const dropdown = dropdownRanges.length > 0 && rangesCover(dropdownRanges, absR, absC);

      // A cell covered by an external hyperlink (E-SHEET W3) → its run takes the URL.
      const href =
        print.hyperlinks && print.hyperlinks.length > 0
          ? hyperlinkUrlAt(print.hyperlinks, absR, absC)
          : undefined;

      const mergeSpan = merge ? visibleSpan(merge) : 0;
      // Whether the cell holds a number its column, or the height it is turned
      // in, has no room for: then it shows as `#` (below).
      const numberTooWide =
        ws?.type === 'n' &&
        (generalOverflow ||
          (fmtId !== 0 &&
            (rotated ? turnedTwips !== undefined : !merge) &&
            tooWideToShow(
              laidOutText(shown, text),
              rotated
                ? drawnDigitTwips(xf, styles, textTwipsUnit)
                : countedDigitTwips(xf, styles, charTwipsUnit),
              rotated ? turnedTwips! : boxTwips,
            )));
      // The line of accounts goes across the cell under a text, and is no wider than a number.
      const isAcross = accounts !== undefined && ws !== undefined && isText(ws) && !fill;
      const cut = merge ? cutOf(merge) : undefined;
      const merged = merge ? mergeRules(merge, r, { borders, stated }) : undefined;
      if (merged) borders = merged.borders;
      const properties: CellProperties = {
        ...(mergeSpan > 1
          ? { colSpan: mergeSpan }
          : overflowSpan > 1
            ? // The span is the room the TEXT runs across; the paint stays in
              // the cell that owns it. A merge is the other case — there the
              // whole range is one cell and the paint covers all of it.
              { colSpan: overflowSpan, paintColumns }
            : {}),
        ...(merge && Math.min(merge.endRow, rowWindowEnd) > merge.startRow
          ? { merge: 'start' as const }
          : {}),
        // …unless the print area cuts the merge, for an output that has no box to
        // cut the words by.
        ...(merge && (cutsBoxes || isWholeInWindow(merge))
          ? { leavesRowHeight: true as const }
          : {}),
        ...(cut ? { cut } : {}),
        ...(shading ? { shading } : {}),
        ...(dataBar ? { dataBar } : {}),
        ...(icon ? { icon } : {}),
        ...(sparkline ? { sparkline } : {}),
        ...(borders || overflowRightRule
          ? { borders: { ...borders, ...(overflowRightRule ? { right: overflowRightRule } : {}) } }
          : {}),
        ...(merged?.spannedRules ? { spannedRules: merged.spannedRules } : {}),
        ...(dropdown ? { dropdown: true } : {}),
        ...(noteFlag ? { noteFlag } : {}),
        // §18.8.1: without wrapText a cell's text is one line, cut at its box.
        // Rotated and shrink-to-fit cells have their own handling; a merged one
        // does not — its box is simply bigger, and letting it wrap stacked
        // 50299.xlsx's `$R[]{A,copyRowHeight=true,rowShift=true}` inside a
        // 48pt-wide merge instead of cutting it.
        // …and a shrinkToFit cell does not wrap either — shrinking is what it
        // does INSTEAD. Left to wrap, its scaled text broke onto a second line.
        ...(!wrapText && !rotated ? { noWrap: true } : {}),
        ...(textRoom || numberRoom ? { textRoom: textRoom ?? numberRoom! } : {}),
        ...(textAcross > 0 ? { textAcross } : {}),
        // §18.8.1 — a number that does not fit its column is shown as a row of
        // `#`, never truncated, because a truncated number is a DIFFERENT
        // number: "4/30/201" reads as a date and is not the one in the cell.
        // column-style-autofilter.xlsx has 3196 such cells.
        //
        // Decided HERE, in Excel's own character unit, and not from the width
        // the text finally renders at. The render font is not the workbook's,
        // and a face a few percent wider would otherwise fill a column with `#`
        // that every other reader shows the value in — trading a value that is
        // slightly wrong for no value at all. A General number has already
        // narrowed as far as General goes (generalToWidth), and when even its
        // narrowest form will not fit it is hashed as well: Excel's own PDF
        // fills a column four characters wide with `#` for 10000000000 and for
        // 1E+21, which we clipped to 10000 and to 1E+2 — a hundred. Text stays
        // text, because a clipped word is still recognisably that word…
        // …unless its format fills the cell: Excel's PDF shows `@*-` over a
        // text longer than its column as a row of `#`, as it does a number.
        // The width is the text's as laid out, each blank as wide as the
        // character it stands for, not the space it reads as.
        // Turned, a number is held against the row's height instead: Excel's
        // PDF turns the `#` with it (probe trD). Stacked, it is cut.
        ...((rotated ? turn !== 'stacked' && turnedTwips !== undefined : !wrapText) &&
        !shrinkToFit &&
        !merge &&
        text.length > 0 &&
        (numberTooWide ||
          (fill !== undefined &&
            !rotated &&
            tooWideToShow(
              laidOutText(shown, text),
              charTwips(xf, styles, textTwipsUnit),
              boxTwips,
            )))
          ? { hashOnOverflow: true }
          : {}),
        ...(ws?.type === 'n' &&
        text.length > 0 &&
        !numberTooWide &&
        (fmtId === 0 || !merge) &&
        !wrapText &&
        !rotated &&
        !shrinkToFit
          ? { wholeNumber: true }
          : {}),
        ...(shown?.hashes === true ? { showHashes: true } : {}),
        ...(isAcross && text.length > 0
          ? {
              accountsRule: {
                double: accounts === 'double',
                depthPt: pt(printScale),
                colorHex: runProps.colorHex ?? '000000',
              },
            }
          : {}),
        // §18.8.1 `<alignment vertical>` — a spreadsheet cell sits at the BOTTOM
        // of its box by default, which any row taller than its text shows. We
        // drew every cell against the top: on a sheet of 28.35pt rows the text
        // floated a line-height above where Excel and LibreOffice put it.
        verticalAlign: verticalAlignOf(xf),
        ...(rotated
          ? {
              turnedText: turnedTextOf(turn, xf, {
                // A number is narrowed and never wrapped (probe trC).
                wraps: wrapText && ws?.type !== 'n' ? (rowIsStated ? 'row' : 'cell') : undefined,
                indentPt: twipsToPt((xf?.alignment?.indent ?? 0) * indentTwips),
                leans: !merge && (shading !== undefined || hasRule(borders)),
              }),
              // The margin a turned line keeps from the row's top and foot, as
              // a level one does from the cell's sides.
              margins: {
                top: pt(EXCEL_CELL_INSET_PT * printScale),
                bottom: pt(EXCEL_CELL_INSET_PT * printScale),
              },
            }
          : {}),
      };

      // §18.8.1 indent (E-SHEET W6): N levels of three spaces each (see
      // indentLevelTwips), on top of the cell padding and from the side the
      // text is aligned to — a right-aligned cell is indented from its right
      // edge, and we pushed it right instead, out past its own column. A
      // centred cell takes none: Excel offers no indent for one.
      const indentLevels = rotated ? 0 : (xf?.alignment?.indent ?? 0);
      const rtlText = textDirection(xf, text) === 'rtl';
      // A filled cell runs from edge to edge whatever its alignment, which
      // instead says where the room the fill cannot use goes (fillAlignment).
      const lineAlignment = properties.turnedText
        ? turnedLineAlignment(properties.turnedText, verticalAlignOf(xf))
        : fill
          ? fillAlignment(xf)
          : alignment;
      const baseParaProps = cellParaProps(
        lineAlignment,
        rtlText ? 'rtl' : xf?.alignment?.readingOrder === 'ltr' ? 'ltr' : 'context',
      );
      const indentPt = twipsToPt(indentLevels * indentTwips);
      // …crossed over with the alignment in a right-to-left paragraph.
      const indentAtRight = (lineAlignment === 'right') !== rtlText;
      const paragraphProps =
        indentLevels > 0 && lineAlignment !== 'center'
          ? {
              ...baseParaProps,
              ...(indentAtRight ? { indentRight: indentPt } : { indentLeft: indentPt }),
            }
          : baseParaProps;
      // How far the cell's font is drawn from the size it states: the print scale, and what shrink-to-fit takes off.
      const drawnShare = richRuns
        ? (runProps.fontSizePt ?? DEFAULT_FONT_PT) /
          ((xf ? runPropsFromXf(xf, styles).fontSizePt : undefined) ?? DEFAULT_FONT_PT)
        : 1;
      // A value whose format leaves blanks or fills the cell is laid out in
      // its pieces, one run each (formatNumberParts).
      const pieces = richRuns ? undefined : laidOutParts(shown);
      const cellRuns: Array<Run> = richRuns
        ? richRuns.map((rr) => ({
            text: rr.text,
            properties: richRunProps(runProps, rr, drawnShare),
            ...(href ? { href } : {}),
          }))
        : pieces
          ? pieces.map((part) => ({
              ...partRun(part),
              properties: runProps,
              ...(href ? { href } : {}),
            }))
          : text.length > 0
            ? [{ text, properties: runProps, ...(href ? { href } : {}) }]
            : [];
      const linedRuns = accounts
        ? withAccountsLine(cellRuns, isAcross ? unlined : overLine)
        : cellRuns;
      const shownRuns = cutsLetters && !wrapText ? firstLetters(linedRuns) : linedRuns;
      const lineProps = (line: ReadonlyArray<Run>, isLast: boolean): ParagraphProperties => {
        const props = isAccounts && isLast ? overAccounts(paragraphProps) : paragraphProps;
        // A line of blanks alone is as tall as the paragraph's mark, which is of the
        // cell's font too: at the default size it made a row of a sheet printed small
        // twice as tall as it is.
        return line.every((run) => run.text.trim() === '')
          ? { ...props, runProperties: line.at(-1)?.properties ?? runProps }
          : props;
      };
      // A cell is a single paragraph of its runs, or one for each hard break.
      // An EMPTY cell contributes no content at all — not an empty paragraph.
      // A paragraph with no runs still lays out a line box the height of its
      // font, which puts a ~13pt floor under every row and makes a declared
      // 12.75pt row impossible. In a spreadsheet an empty cell draws nothing and
      // the row's own height governs; fills, borders and the cell marks are cell
      // PROPERTIES and paint without it.
      // A hard line break inside a cell (§18.4.12 — a literal LF, however the
      // producer spelled it) is a break, not a character: it is the only way a
      // wrapping cell holds two lines. Drawn as text it came out as a
      // missing-glyph box mid-word. A cell that does not wrap shows one line in
      // Excel, so there the break reads as a space.
      const content: Array<BodyElement> =
        shownRuns.length === 0
          ? []
          : splitCellLines(shownRuns, wrapText)
              .map(withSheetSymbolsRead)
              .map((runs, i, all) => ({
                kind: 'paragraph' as const,
                paragraph: {
                  properties: lineProps(runs, i === all.length - 1),
                  runs,
                },
              }));
      // A right-aligned cell overflows the other way — leftwards — and the
      // widest label in a form column is routinely wider than the column it
      // sits in. Without it the text is drawn from the cell's own left edge and
      // runs over whatever is to the right: tdf171828.xlsx has "Tilgungsart"
      // lying across the value beside it. Recorded here and resolved after the
      // row is built, because the free space is to the LEFT of a cell the loop
      // has already emitted.
      if (runsOn && !print.textRooms && c > 0 && flow === 'right' && textTwips > columnWidths[c]!) {
        leftOverflow.push({
          index: cells.length,
          column: c,
          needTwips: textTwips - columnWidths[c]!,
          shading,
          borders,
        });
      }
      // An HTML page has no lines to go by, only what the words should take, in
      // the document's own terms (see tooWideToShow).
      if ((textRoom || textAcross > 0) && print.screen && !print.image) {
        crossings.push({
          index: cells.length,
          overTwips: textTwips / charWidthUnits('0') - boxTwips,
          flow,
        });
      }
      cellColumns.push(c);
      const cell: TableCell = { properties, content };
      if (cutsBoxes && !rotated && (mergeSpan > 1 || textRoom || textAcross > 0)) {
        wordsOf.set(cell, { widthTwips: textTwips * printScale, flow });
      }
      cells.push(cell);
    }
    for (const at of crossings) {
      const { overTwips } = at;
      const before = at.flow === 'left' ? 0 : at.flow === 'center' ? overTwips / 2 : overTwips;
      dropCrossedRules(cells, at.index, before, overTwips - before, (i) => {
        return columnWidths[cellColumns[i]!]!;
      });
    }
    absorbLeftwards(cells, cellColumns, leftOverflow, styles, printScale, (col) => {
      const at = key(absR, col + colStart);
      if (insideMerge.has(at) || mergeOrigins.has(at)) return undefined;
      if (sparklineByCell.has(key(absR, col + colStart))) return undefined;
      if (dropdownRanges.length > 0 && rangesCover(dropdownRanges, absR, col + colStart)) {
        return undefined;
      }
      if (stopsText(cellMatrix[r]?.[col])) return undefined;
      return { cell: cellMatrix[r]?.[col], widthTwips: columnWidths[col]! };
    });
    const baseRowProps = rowHeightMap.get(r);
    const rowHeightTwips =
      scaled && baseRowProps !== undefined
        ? Math.max(1, Math.round(baseRowProps.heightTwips * printScale))
        : baseRowProps?.heightTwips;
    const isTitleRow =
      print.titleRows !== undefined &&
      absR >= print.titleRows.startRow &&
      absR <= print.titleRows.endRow;
    const rowProps = {
      // §17.4.6 `w:cantSplit` — a SHEET row is never broken across pages: what
      // will not fit moves whole to the next, which is what Excel and
      // LibreOffice both print. A word-processing table splits by default, and
      // the two share this layout.
      cantSplit: true,
      ...(rowHeightTwips !== undefined
        ? {
            height: twipsToPt(rowHeightTwips),
            heightRule: baseRowProps?.heightRule ?? ('atLeast' as const),
          }
        : {}),
      ...(isTitleRow ? { isHeader: true } : {}),
      ...(breakRows.has(absR) ? { pageBreakBefore: true } : {}),
    };
    if (isTitleRow && titleRowIndex < 0) titleRowIndex = rows.length;
    rowNumbers.push(absR + 1);
    if (sheetTopTwips === undefined) rows.push({ properties: rowProps, cells });
    else {
      rows.push({ properties: { ...rowProps, sheetTopPt: twipsToPt(sheetTopTwips) }, cells });
      sheetTopTwips += rowHeightTwips ?? defaultRowTwips;
    }
  }

  if (beside) {
    const widths = scaledColumnWidths(visibleWidths, printScale, scaled);
    const columns = visibleCols.map((c) => c + colStart);
    beside.made = { rows, rowNumbers, columns, widths, words: wordsOf };
    return [];
  }
  if (cutsBoxes && print.printArea) wordsIntoArea();

  // Gridlines: Excel/Calc do NOT print cell gridlines unless <printOptions
  // gridLines="1"> is set. Default ⇒ no synthetic full grid; only borders that
  // come from cell styles are drawn. With gridLines on, lay a thin grid like a
  // print preview with "Gridlines" enabled.
  // A printed gridline is a light-grey hairline, not a rule. Left colourless it
  // painted BLACK at half a point, which is heavier than the cell borders the
  // sheet actually declares — on tdf100034.xlsx the thin bottom rules under its
  // total rows read as black against LibreOffice's grey grid and were swamped
  // by ours, five times the ink of the reference's gridline.
  const thin: Border = {
    style: 'single',
    width: eighthPtToPt(2),
    colorHex: PRINT_GRIDLINE_HEX,
  };
  if (cutTexts > 0) {
    print.losses?.push({
      severity: 'dropped',
      feature: FEATURES.tables,
      detail:
        `of the text of ${cutTexts} cell(s) that does not wrap the first ${SHOWN_LETTERS} letters ` +
        'are shown, as Excel shows them',
      ...(print.sheetName ? { where: `sheet "${print.sheetName}"` } : {}),
    });
  }
  // <printOptions horizontalCentered="1"> centers the sheet within the print
  // margins.
  const centered = !print.screen && worksheet.printOptions?.horizontalCentered === true;
  const tableProperties: TableProperties = {
    // A spreadsheet cell insets its text by about 2 px (1.5 pt at 96 DPI), not
    // by a word processor's 108 twips / 5.4 pt. The wider inset shifted every
    // left-aligned value right and every right-aligned one left, and it eats
    // into a column whose width the author fixed — Excel does not reflow a
    // narrow column to make room for padding.
    // Vertically there is no inset at all: in a spreadsheet the row height IS
    // the cell box, which is the whole point of a declared `ht`. Leaving the
    // word-processor default of 5.4pt top AND bottom put a 10.8pt floor under
    // every row, so a 12.75pt row could not render at 12.75pt and a sheet of
    // 173 empty rows needed three pages where one was asked for.
    defaultCellMargins: {
      // §18.3.1.63's scale reduces the printed IMAGE, and the inset lives
      // inside it. 56274.xlsx prints at 66%, where 1.5pt should be 0.99 — we
      // charged the full 1.5 twice per cell and took 3pt of text room from
      // every 57.9pt column instead of 1.98.
      left: pt(EXCEL_CELL_INSET_PT * printScale),
      right: pt(EXCEL_CELL_INSET_PT * printScale),
      top: pt(0),
      bottom: pt(0),
    },
    // §17.4.20 tblLayout — the layout engine's default is auto-fit, where the
    // grid is only a hint and column widths are derived from cell content. That
    // is right for WordprocessingML and wrong here: `<col width="..">` is what
    // the author set and what Excel and LibreOffice print. Auto-fitting it made
    // every column after the first land somewhere else — up to 80pt off the
    // reference render on a four-column sheet whose columns were all declared
    // the same width.
    layout: 'fixed',
    tallestRow: pt(EXCEL_TALLEST_ROW_PT * printScale),
    ...(print.gridLines && print.screen ? { gridlines: SCREEN_GRIDLINE } : {}),
    ...(print.gridLines && !print.screen
      ? {
          borders: {
            top: thin,
            bottom: thin,
            left: thin,
            right: thin,
            insideH: thin,
            insideV: thin,
          },
        }
      : {}),
    ...(centered ? { alignment: 'center' as const } : {}),
  };

  // E-SHEET SE1 — when an unscaled sheet is wider than the printable page (or
  // carries a manual column break), paginate across columns into bands instead of
  // squeezing it onto one page width. A fit-to-ONE-page sheet keeps the uniform
  // shrink path (fit-to-page overrides manual breaks in Excel). But fitToWidth=N>1
  // means "fit into N pages across" (SE-T): scale the columns, then band the
  // SCALED widths across those N (or fewer) pages.
  const contentWidthTwips = sheetContentWidthTwips(worksheet);
  // §18.3.1.70 — the printed row and column headings, when the sheet asks for
  // them: a row-number column in front of the grid and a letters row over it,
  // as tall as the sheet's own rows at the print scale. Where they go in, the
  // drawings anchored to the grid have to move with it (headingSink).
  // The scale takes the headings down with the sheet — the numbers' column,
  // their type and their boxes: left at full size, the numbers stood 11pt
  // tall in rows a fit-to-width sheet had brought down to 3pt, and every row
  // grew to hold them.
  const headingColTwips = scaled
    ? Math.max(1, Math.round(HEADING_COL_TWIPS * printScale))
    : HEADING_COL_TWIPS;
  const headings =
    !print.screen && worksheet.printOptions?.headings
      ? {
          dxPt: twipsToPt(headingColTwips),
          dyPt:
            (worksheet.defaultRowHeightPt ?? defaultRowHeightPtFor(print.defaultFontPt)) *
            printScale,
          band: {
            colTwips: headingColTwips,
            ...(scaled
              ? {
                  fontPt: (print.defaultFontPt ?? DEFAULT_FONT_PT) * printScale,
                  lineWidthPt: 0.5 * printScale,
                }
              : {}),
          },
        }
      : undefined;
  const reportHeadings = (): void => {
    if (!headings || !print.headingSink) return;
    print.headingSink.dxPt = headings.dxPt;
    print.headingSink.dyPt = headings.dyPt;
  };
  const colBreaksLocal = new Set<number>();
  for (const brk of honouredBreaks(worksheet, 'cols')) {
    const local = brk - colStart;
    if (local > 0 && local < colCount) colBreaksLocal.add(local);
  }
  const fitWide = worksheet.fitToPage ? (worksheet.pageSetup?.fitToWidth ?? 1) : 1;
  // Round DOWN so the scaled columns pack into the intended page count (rounding
  // up can spill the last column of a band onto an extra page).
  const bandWidths = scaledColumnWidths(visibleWidths, printScale, scaled);
  const bandTotal = bandWidths.reduce((sum, w) => sum + w, 0);
  // The columns past the used range, but for those a drawing lies over.
  const drawnTwips = (print.drawingExtentPt?.widthPt ?? 0) * TWIPS_PER_POINT * printScale;
  let spareColumns = 0;
  for (let i = visibleCols.length - 1, left = bandTotal; cutsBoxes && i >= 0; i--) {
    left -= bandWidths[i]!;
    if (visibleCols[i]! + colStart <= lastUsedCol || left < drawnTwips) break;
    spareColumns++;
  }
  if (
    !print.screen &&
    colCount > 1 &&
    bandsAcross(worksheet, fitWide) &&
    (bandTotal > contentWidthTwips || colBreaksLocal.size > 0)
  ) {
    const bands = computeColumnBands(bandWidths, contentWidthTwips, colBreaksLocal, titleColumns);
    if (bands.length > 1) {
      if (print.bandSink) {
        print.bandSink.lefts = bands.map((band) =>
          twipsToPt(bandWidths.slice(0, band.start).reduce((sum, w) => sum + w, 0)),
        );
      }
      const banded = bandedTables(
        rows,
        bandWidths,
        bands,
        tableProperties,
        titleRowIndex,
        Math.round(drawnTwips),
        headings
          ? {
              columns: visibleCols.map((c) => c + colStart),
              rowNumbers,
              band: { ...headings.band, lettersPt: headings.dyPt },
            }
          : undefined,
        sheetLeftPt !== undefined
          ? { sheetLeftPt, drawings: scaledBoxes(print.drawingBoxesPt, printScale) }
          : undefined,
        cutsBoxes ? wordsOf : undefined,
        spareColumns,
      );
      reportHeadings();
      return banded;
    }
  }

  // A frozen pane becomes a sticky-pane hint for the HTML writer (E-SHEET SE3).
  // Only on the single-table path — sticky across column bands is meaningless.
  const frozen =
    worksheet.pane && (worksheet.pane.frozenRows > 0 || worksheet.pane.frozenCols > 0)
      ? { rows: worksheet.pane.frozenRows, cols: worksheet.pane.frozenCols }
      : undefined;
  // §18.2.5 `_xlnm.Print_Titles` repeats its rows at the top of every page,
  // wherever they sit. The layout repeats only the leading header rows of a
  // table — a mid-table header is not a repeating title in Word, where the flag
  // comes from — so a title row with content above it (tdf171828.xlsx puts its
  // column headings in row 17, under a form block) never repeated. Cutting the
  // sheet in two at that row makes it leading, and two abutting tables of the
  // same grid lay out exactly as one.
  const reach: TableReach | undefined = spareColumns > 0 ? { spareColumns } : undefined;
  if (titleRowIndex > 0 && titleRowIndex < rows.length) {
    const titleStart = titleRowIndex;
    const reached = reach ? { ...tableProperties, reach } : tableProperties;
    const goingOn = reach
      ? { ...tableProperties, reach: { ...reach, goesOn: true as const } }
      : tableProperties;
    const grid = bandWidths.map((w) => twipsToPt(w));
    const overlay = sheetFrame(sheetLeftPt, grid, 0);
    return [
      {
        kind: 'table',
        table: { properties: goingOn, grid, rows: rows.slice(0, titleStart), ...overlay },
      },
      {
        kind: 'table',
        table: { properties: reached, grid, rows: rows.slice(titleStart), ...overlay },
      },
    ];
  }

  // §18.3.1.70 — the printed row and column headings, when the sheet asks for
  // them. NumberFormatTests.xlsx does, and both references print the letters
  // across the top and the numbers down the side.
  const headed = headings
    ? withHeadingBand(
        rows,
        bandWidths,
        visibleCols.map((c) => c + colStart),
        rowNumbers,
        {
          ...headings.band,
          lettersPt: headings.dyPt,
        },
      )
    : undefined;
  if (headed) reportHeadings();
  const table: Table = {
    properties: {
      ...tableProperties,
      ...(frozen ? { frozen } : {}),
      ...(reach ? { reach } : {}),
    },
    // The print scale shrinks the whole sheet, columns included — `bandWidths`
    // above already scales them for the banded path, and the single-table path
    // has to agree. It emitted full-width columns for a scaled sheet, which was
    // invisible while the layout auto-fitted the grid away and became a clipped
    // page the moment the grid started to count: 49156.xlsx declares
    // `scale="47"`, so its 1100pt of columns has to come down to ~517pt.
    grid: (headed?.widths ?? bandWidths).map((w: number) => twipsToPt(w)),
    rows: headed?.rows ?? rows,
    ...sheetFrame(
      sheetLeftPt,
      bandWidths.map((w) => twipsToPt(w)),
      headed ? twipsToPt(headingColTwips) : 0,
    ),
  };

  return [{ kind: 'table', table }];
}

/** A cell's rules without those at the sides where the window cuts it: it goes on there. */
function openWhereCut(
  borders: CellBorders | undefined,
  cut: CellCut | undefined,
): CellBorders | undefined {
  if (!borders || !cut) return borders;
  const none: Border = { style: 'none' };
  return {
    ...borders,
    ...(cut.beforePt > 0 ? { left: none } : {}),
    ...(cut.afterPt > 0 ? { right: none } : {}),
    ...((cut.abovePt ?? 0) > 0 ? { top: none } : {}),
    ...((cut.belowPt ?? 0) > 0 ? { bottom: none } : {}),
  };
}

/** A cell's rules, those there are, or nothing where there are none. */
function ruled(sides: {
  readonly [K in keyof CellBorders]: CellBorders[K] | undefined;
}): CellBorders | undefined {
  const there = Object.entries(sides).filter(([, rule]) => rule !== undefined);
  return there.length > 0 ? Object.fromEntries(there) : undefined;
}

/** Whether the rules along a side of a merged cell are not all the same. */
function differ(rules: ReadonlyArray<Border | undefined>): boolean {
  return rules.some((rule) => !sameBorder(rule, rules[0]));
}

function verticalMergeParent(
  merges: ReadonlyArray<MergedRange>,
  row: number,
  column: number,
): MergedRange | undefined {
  for (const m of merges) {
    if (
      column >= m.startColumn &&
      column <= m.endColumn &&
      row > m.startRow &&
      row <= m.endRow &&
      m.endRow > m.startRow
    ) {
      return m;
    }
  }
  return undefined;
}

function makeVerticalContinuation(
  merge: MergedRange,
  span: number,
  absR: number,
  rowWindowEnd: number,
  paint: {
    readonly shading: CellShading | undefined;
    readonly borders?: CellBorders;
    readonly spannedRules?: SpannedRules;
  },
): TableCell {
  const lastVisibleRow = Math.min(merge.endRow, rowWindowEnd);
  return {
    properties: {
      merge: absR < lastVisibleRow ? ('middle' as const) : ('end' as const),
      ...(span > 1 ? { colSpan: span } : {}),
      ...(paint.shading ? { shading: paint.shading } : {}),
      ...(paint.borders ? { borders: paint.borders } : {}),
      ...(paint.spannedRules ? { spannedRules: paint.spannedRules } : {}),
    },
    content: [
      {
        kind: 'paragraph',
        paragraph: { properties: {}, runs: [] },
      },
    ],
  };
}

/**
 * Resolve a cell's displayed text from its RAW stored value: shared-string and
 * inline-string lookup, boolean → `TRUE`/`FALSE`, and the number-format pass
 * (§18.8) for numeric cells. Error/string/date cells pass through verbatim.
 *
 * @param cell         The parsed cell.
 * @param sharedStrings The shared-string table for `t="s"` cells.
 * @param styles       The style table (for the cell's number format).
 * @param date1904     The 1904 date system flag.
 * @param byCalendar   Whether the days before March 1900 are LibreOffice's (see `applyNumberFormat`).
 * @returns The resolved display string.
 */
export function resolveCellText(
  cell: WorksheetCell,
  sharedStrings: ReadonlyArray<string>,
  styles: XlsxStyles,
  date1904: boolean,
  byCalendar = false,
): string {
  if (cell.type === 'inlineStr') return cell.inlineText ?? '';
  if (cell.type === 's') {
    // (One without a value holds nothing, and not the first string.)
    const idx = cell.rawValue === '' ? Number.NaN : Number(cell.rawValue);
    if (Number.isInteger(idx) && idx >= 0 && idx < sharedStrings.length) {
      return sharedStrings[idx]!;
    }
    return '';
  }
  if (cell.type === 'b') return cell.rawValue === '1' ? 'TRUE' : 'FALSE';
  if (cell.type === 'str' || cell.type === 'e' || cell.type === 'd') return cell.rawValue;

  // numeric cell — apply numFmt if any
  const xf = styles.cellXfs[cell.styleIndex ?? 0];
  const numFmtId = xf?.numFmtId ?? 0;
  return applyNumberFormat(cell.rawValue, numFmtId, styles.numFmts, date1904, byCalendar);
}

function runPropsFromXf(xf: XlsxCellXf, styles: XlsxStyles): RunProperties {
  // Font 0 is the workbook's Normal style, and it is a font like any other —
  // skipping it on the reasoning that "the default needs no properties" only
  // holds if the layout's default happens to match. It usually does not: a
  // workbook written against Arial declares `<sz val="10"/>`, and every cell
  // that inherits it rendered at the layout's 11pt. Ten percent oversize is not
  // a rounding difference — it inflates every row it appears in, so the drift
  // accumulates down the page (45540_classic_Header.xlsx ends ~18pt low) and,
  // because a column's width is quoted in that font's digits, spreads the
  // columns rightwards too.
  const font: XlsxFont | undefined = styles.fonts[xf.fontId];
  return font ? runPropsOfFont(font) : {};
}

/**
 * What a run set in a workbook's font has: its face, its size, its weight, its
 * colour and what else the font states.
 *
 * @param font The font record.
 * @returns The run's properties.
 */
export function runPropsOfFont(font: XlsxFont): RunProperties {
  const props: { -readonly [K in keyof RunProperties]: RunProperties[K] } = {};
  if (font.bold) props.bold = true;
  if (font.italic) props.italic = true;
  const line = drawnUnderline(font);
  if (line) props.underline = line;
  if (font.strike) props.strike = true;
  if (font.vertAlign) props.verticalAlign = font.vertAlign;
  if (font.sizePt !== undefined) props.fontSizePt = halfPtToPt(Math.round(font.sizePt * 2));
  if (font.colorHex) props.colorHex = font.colorHex;
  // §18.8.29 `<name>` — the typeface itself, which the model carried for every
  // other property of the font and not for this one. A workbook says Calibri
  // and the substitute chooser, which reads the model, saw a document that
  // named no font at all and set the whole book in the default sans.
  if (font.name) props.fontFamily = { ascii: font.name };
  const eastAsianLang = langOfCharset(font.charset);
  if (eastAsianLang !== undefined) props.eastAsianLang = eastAsianLang;
  return props;
}

// How much of a row the lines of accounts take under the letters, one or two of them, at
// 10 pt and at 20 (our probe s15, Excel for Mac). All words of the row are on one baseline.
const ACCOUNTS_ROOM_PT = 3;

/**
 * The line of accounts (§18.18.82) a cell's font has under its words, or under each part
 * of them.
 *
 * @param font The cell's font.
 * @param runs Its text's runs, where it has some of their own.
 * @returns Which, `'some'` where it is under a part of them alone, or nothing.
 */
function accountsOf(
  font: Underlined | undefined,
  runs: ReadonlyArray<SheetRichRun> | undefined,
): 'single' | 'double' | 'some' | undefined {
  // A run that states no font is in the cell's.
  const fonts = runs?.map((run) => (run.bold === undefined ? font : run)) ?? [font];
  const lines = fonts.map((f) => (f && isForAccounts(f) ? drawnUnderline(f) : undefined));
  const [first] = lines;
  if (lines.every((line) => line === first))
    return first === 'double' ? 'double' : first && 'single';
  return lines.some((line) => line !== undefined) ? 'some' : undefined;
}

/**
 * A cell's runs with the line of accounts under them, but for the blanks a number's
 * format leaves at its ends, or without a line, where the cell has it.
 *
 * @param runs  The runs.
 * @param lined What becomes of the properties of those it is under.
 * @returns The runs.
 */
function withAccountsLine(
  runs: ReadonlyArray<Run>,
  lined: (properties: RunProperties) => RunProperties,
): Array<Run> {
  const isBlank = (run: Run): boolean => run.blankWidthOf !== undefined;
  const first = runs.findIndex((run) => !isBlank(run));
  const last = runs.map(isBlank).lastIndexOf(false);
  return runs.map((run, i) => ({
    ...run,
    properties: (i >= first && i <= last ? lined : unlined)(run.properties),
  }));
}

/**
 * A change of properties that gives one object for one, whatever number of cells ask for it:
 * the style cascade remembers by the object, and a copy for each cell is resolved for each.
 *
 * @param change What the properties become.
 * @returns The same, made once for each object.
 */
function shared<T extends object>(change: (properties: T) => T): (properties: T) => T {
  const made = new WeakMap<T, T>();
  return (properties) => {
    const known = made.get(properties);
    if (known) return known;
    const changed = change(properties);
    made.set(properties, changed);
    return changed;
  };
}

/** Without a line under the letters. */
const unlined = shared(
  ({ underline: _, ...properties }: RunProperties): RunProperties => properties,
);

/**
 * §18.8.1 `textRotation` as an angle: 1 to 90 is so many degrees
 * counter-clockwise, 91 to 180 so many past 90 clockwise, 255 stacked.
 *
 * @param rotation The stated value.
 * @returns The turn (TurnedCellText.turn), or undefined where there is none.
 */
function turnOf(rotation: number | undefined): TurnedCellText['turn'] | undefined {
  if (rotation === 255) return 'stacked';
  if (rotation === undefined || !(rotation >= 1 && rotation <= 180)) return undefined;
  return rotation <= 90 ? rotation : 90 - rotation;
}

/**
 * How long a line of turned text a row's height holds, as Excel for Mac counts
 * it when it narrows a General number or shows `#` for another: at a quarter
 * turn the height less a column's 5 px of padding, at a slant as far as the
 * line's own height leaves it (probes trC and trD: five and seven `#` of Arial
 * 10 in a row of 30 pt at 90 and at 45 degrees, in a PDF that sets its rows a
 * third taller against its fonts than they are). Stacked text is narrowed as a
 * quarter turn's and then cut.
 */
function turnedLengthTwips(
  heightTwips: number,
  sizePt: number,
  turn: TurnedCellText['turn'],
): number {
  if (turn === 'stacked' || Math.abs(turn) === 90) return heightTwips - COL_PADDING_TWIPS;
  const rad = (Math.abs(turn) * Math.PI) / 180;
  const lineTwips = sizePt * 1.2 * TWIPS_PER_POINT;
  return Math.max(1, (heightTwips - lineTwips * Math.cos(rad)) / Math.sin(rad));
}

/**
 * A cell's turned text (TurnedCellText). `general` goes by the angle alone, for
 * a number as for a word: against the right where the text reads straight up or
 * slants down, against the left where it reads straight down or slants up, in
 * the middle where it is stacked (Excel for Mac, probes trA and trB).
 */
function turnedTextOf(
  turn: TurnedCellText['turn'],
  xf: XlsxCellXf | undefined,
  own: { wraps: TurnedCellText['wraps'] | undefined; indentPt: Pt; leans: boolean },
): TurnedCellText {
  const stated = xf?.alignment?.horizontal;
  const across =
    stated === undefined
      ? turn === 'stacked'
        ? 'center'
        : turn === 90 || (turn < 0 && turn > -90)
          ? 'right'
          : 'left'
      : stated === 'right'
        ? 'right'
        : stated === 'center' || stated === 'centerContinuous' || stated === 'distributed'
          ? 'center'
          : 'left';
  const slants = turn !== 'stacked' && Math.abs(turn) < 90;
  return {
    turn,
    across,
    ...(own.indentPt > 0 && across !== 'center' ? { indent: own.indentPt } : {}),
    // A slant in a row that states no height is set on one line: Excel leaves
    // such a row a line high and lays a line of each letter across it.
    ...(own.wraps && !(slants && own.wraps === 'cell') ? { wraps: own.wraps } : {}),
    ...(own.leans && slants ? { leans: true as const } : {}),
  };
}

/**
 * How the paragraphs of turned text are aligned along their own lines: at a
 * quarter turn and in a stack by the cell's vertical alignment, whose sides are
 * the lines' ends, otherwise by the horizontal one.
 */
function turnedLineAlignment(
  text: TurnedCellText,
  vertical: 'top' | 'center' | 'bottom',
): Alignment {
  if (text.turn !== 'stacked' && Math.abs(text.turn) !== 90) return text.across;
  if (vertical === 'center') return 'center';
  return (vertical === 'top') === (text.turn !== 90) ? 'left' : 'right';
}

/** Whether a cell has a rule on any of its four sides. */
function hasRule(borders: CellBorders | undefined): boolean {
  return [borders?.top, borders?.right, borders?.bottom, borders?.left].some(
    (b) => b !== undefined && b.style !== 'none',
  );
}

/** The pieces of a cell's text, where they have fonts of their own. */
function richRunsOf(
  { type, rawValue, inlineText, inlineRuns }: WorksheetCell,
  texts: ReadonlyArray<string>,
  runs: PrintModelOptions['sharedStringRuns'],
): ReadonlyArray<SheetRichRun> | undefined {
  if (type === 'inlineStr') return piecesOf(inlineText, inlineRuns);
  // (One without a value holds nothing, and not the first string.)
  if (type !== 's' || rawValue === '') return undefined;
  return piecesOf(texts[Number(rawValue)], runs?.[Number(rawValue)]);
}

// Layer a rich-text run's own <rPr> over the cell's base font (E-SHEET W6). The
// run properties from the shared string win for what they set — face, bold/italic/
// underline, colour, size and super/subscript — inheriting the rest from the cell.
// The size it states is drawn at `share`, as the cell's own is.
function richRunProps(base: RunProperties, rr: SheetRichRun, share: number): RunProperties {
  const out: { -readonly [K in keyof RunProperties]: RunProperties[K] } = { ...base };
  // A run's <rPr> is the whole font, not a set of additions: a run that omits
  // <b> inside a bold cell is NOT bold. Treated as "bold if set, inherit
  // otherwise", tdf171828.xlsx printed "ohne Sondertilgung" all bold where the
  // file bolds only "ohne".
  if (rr.bold !== undefined) out.bold = rr.bold;
  if (rr.italic !== undefined) out.italic = rr.italic;
  // `<u>` is stated or it is not, and a run with no `<rPr>` states nothing at all.
  const line = drawnUnderline(rr);
  if (line) out.underline = line;
  else if (rr.bold !== undefined) delete out.underline;
  if (rr.strike !== undefined) out.strike = rr.strike;
  if (rr.colorHex) out.colorHex = rr.colorHex;
  if (rr.sizePt !== undefined) {
    const sizePt = halfPtToPt(Math.round(rr.sizePt * 2));
    out.fontSizePt = share === 1 ? sizePt : pt(Math.max(1, sizePt * share));
  }
  if (rr.fontName) out.fontFamily = { ascii: rr.fontName };
  if (rr.vertAlign) out.verticalAlign = rr.vertAlign;
  else if (rr.bold !== undefined) delete out.verticalAlign;
  // A run that names no character set keeps the cell's: LibreOffice writes a
  // run's `<rPr>` without one, and the cell's font is still the better word.
  if (rr.charset !== undefined) {
    const eastAsianLang = langOfCharset(rr.charset);
    if (eastAsianLang !== undefined) out.eastAsianLang = eastAsianLang;
    else delete out.eastAsianLang;
  }
  return out;
}

// A conditional-format override applied over the base run props (CF wins for
// the properties it sets — font colour, bold, italic). Size is left untouched.
function applyCfOverride(base: RunProperties, o: CfOverride): RunProperties {
  const { underline, ...rest } = base;
  const line = o.underline === undefined ? underline : drawnUnderline(o);
  return {
    ...rest,
    ...(line !== undefined ? { underline: line } : {}),
    ...(o.fontColorHex ? { colorHex: o.fontColorHex } : {}),
    ...(o.bold !== undefined ? { bold: o.bold } : {}),
    ...(o.italic !== undefined ? { italic: o.italic } : {}),
    ...(o.strike !== undefined ? { strike: o.strike } : {}),
  };
}

/**
 * ECMA-376 §18.8.1 — a cell's horizontal alignment, falling back to `general`.
 *
 * "General" is not "left": it is decided by the VALUE. Numbers, dates and times
 * go right, booleans and errors centre, text goes left. Treating an absent
 * `<alignment>` as no alignment at all left every number hugging the left edge
 * of its column, tens of points from where Excel and LibreOffice put it — on
 * the sheets where it matters most, since a column of figures is the common
 * case.
 */
function alignmentFromXf(
  xf: XlsxCellXf | undefined,
  type: CellType | undefined,
  text = '',
): Alignment {
  const explicit = xf?.alignment ? mapAlignment(xf.alignment.horizontal) : undefined;
  if (explicit) return explicit;
  return generalAlignment(type, firstStrongDirection(text) ?? 'ltr');
}

/**
 * §18.8.1 General: numbers to the right, logical values centred, and text to
 * the side it STARTS from — the left for a word that reads from the left, the
 * right for one that reads from the right. Excel sets "שלום" against the right
 * edge of a General cell on any sheet, and the sheet's own direction does not
 * enter into it: the numbers on a right-to-left sheet still sit at the right.
 * Nor does the cell's `readingOrder`: Excel sets "שלום abc" read left to right
 * at the right too, and "abc שלום" read right to left at the left (probe rd1).
 */
function generalAlignment(type: CellType | undefined, direction: 'ltr' | 'rtl'): Alignment {
  switch (type) {
    case 'n':
    case 'd':
      return 'right';
    case 'b':
    case 'e':
      return 'center';
    default:
      // 's' | 'str' | 'inlineStr' | an empty cell.
      return direction === 'rtl' ? 'right' : 'left';
  }
}

/**
 * The direction a cell's text reads in: its own §18.8.1 `readingOrder`, or
 * else "context" — that of its first strong character.
 */
function textDirection(xf: XlsxCellXf | undefined, text: string): 'ltr' | 'rtl' {
  return xf?.alignment?.readingOrder ?? firstStrongDirection(text) ?? 'ltr';
}

/**
 * The side a cell's text runs ON to, in the file's own column order. The grid
 * is built A first whatever the sheet's direction and turned round at the end
 * (mirrorTable), so on a sheet that reads from the right a cell set against
 * its right edge is one whose text runs FORWARD — into B, which stands to the
 * left of A — and the overflow has to reason about the mirror of what the
 * cell shows.
 */
function flowAlignment(alignment: Alignment, rtl: boolean): Alignment {
  return rtl ? crossedOver(alignment) : alignment;
}

/** Left for right and right for left; every other alignment is its own mirror. */
function crossedOver<T extends Alignment | undefined>(alignment: T): T {
  return (alignment === 'left' ? 'right' : alignment === 'right' ? 'left' : alignment) as T;
}

function mapAlignment(h: XlsxHorizontalAlign | undefined): Alignment | undefined {
  if (!h) return undefined;
  if (h === 'left') return 'left';
  if (h === 'right') return 'right';
  if (h === 'center' || h === 'centerContinuous') return 'center';
  if (h === 'justify') return 'both';
  if (h === 'distributed') return 'distribute';
  return undefined;
}

// Approximate fg coverage (0..1) of each non-solid §18.18.55 ST_PatternType, used
// to blend the pattern foreground over its background into one representative
// solid (E-SHEET W6). Excel renders these as repeating dot/line patterns; the
// print model has no tiling, so a density-weighted blend is the faithful summary.
const PATTERN_DENSITY: Readonly<Record<string, number>> = {
  darkGray: 0.75,
  mediumGray: 0.5,
  lightGray: 0.25,
  gray125: 0.125,
  gray0625: 0.0625,
  darkHorizontal: 0.5,
  darkVertical: 0.5,
  darkDown: 0.5,
  darkUp: 0.5,
  darkGrid: 0.62,
  darkTrellis: 0.75,
  lightHorizontal: 0.25,
  lightVertical: 0.25,
  lightDown: 0.25,
  lightUp: 0.25,
  lightGrid: 0.37,
  lightTrellis: 0.5,
};

function shadingFromXf(xf: XlsxCellXf, styles: XlsxStyles): CellShading | undefined {
  // Apply the fill when applyFill is explicitly true OR fillId > 1 (Excel
  // reserves fillId 0=none, 1=gray125 system fills — any user fill starts at 2).
  if (xf.applyFill === false) return undefined;
  if (xf.fillId === 0 || xf.fillId === 1) {
    if (!xf.applyFill) return undefined;
  }
  const fill = styles.fills[xf.fillId];
  if (!fill) return undefined;
  const pattern = fill.patternType;
  if (!pattern || pattern === 'none') return undefined;
  if (pattern === 'solid') return fill.fgColorHex ? { colorHex: fill.fgColorHex } : undefined;
  // §18.8.20 a non-solid patternFill (E-SHEET W6) → a solid blend of fg over bg.
  // A gradientFill (no patternType) is summarised by the reader into fgColorHex.
  //
  // §18.8.19 — the colours are OPTIONAL, and a pattern that states neither is
  // the Automatic pair: black on white. FillWithoutColor.xlsx is named for
  // exactly that — four tables whose corner cell is a `lightUp` with no colour
  // at all, which every reader draws as the quarter-strength grey the density
  // gives and we left white.
  const density = PATTERN_DENSITY[pattern];
  if (density === undefined) return undefined;
  const blended = blendHex(fill.fgColorHex ?? '000000', fill.bgColorHex ?? 'FFFFFF', density);
  return blended ? { colorHex: blended } : undefined;
}

// Blend two 6-hex colours: `fraction` of `fg` over `(1 - fraction)` of `bg`.
function blendHex(fg: string, bg: string, fraction: number): string | undefined {
  const a = hexToRgb(fg);
  const b = hexToRgb(bg);
  if (!a || !b) return undefined;
  const mix = (x: number, y: number): string =>
    Math.max(0, Math.min(255, Math.round(x * fraction + y * (1 - fraction))))
      .toString(16)
      .padStart(2, '0')
      .toUpperCase();
  return `${mix(a[0], b[0])}${mix(a[1], b[1])}${mix(a[2], b[2])}`;
}

function hexToRgb(hex: string): readonly [number, number, number] | undefined {
  const h = hex.length === 8 ? hex.slice(2) : hex;
  if (!/^[0-9A-Fa-f]{6}$/.test(h)) return undefined;
  return [parseInt(h.slice(0, 2), 16), parseInt(h.slice(2, 4), 16), parseInt(h.slice(4, 6), 16)];
}

function bordersFromXf(xf: XlsxCellXf, styles: XlsxStyles): CellBorders | undefined {
  if (xf.applyBorder === false) return undefined;
  if (xf.borderId === 0 && !xf.applyBorder) return undefined;
  const border: XlsxBorder | undefined = styles.borders[xf.borderId];
  if (!border) return undefined;
  const out: { -readonly [K in keyof CellBorders]: CellBorders[K] } = {};
  const top = mapBorderEdge(border.top);
  const right = mapBorderEdge(border.right);
  const bottom = mapBorderEdge(border.bottom);
  const left = mapBorderEdge(border.left);
  if (top) out.top = top;
  if (right) out.right = right;
  if (bottom) out.bottom = bottom;
  if (left) out.left = left;
  // §18.8.4 diagonal strokes (E-SHEET W6): the same edge style drives one or both
  // diagonals, selected by diagonalUp / diagonalDown.
  const diagonal = border.diagonal ? mapBorderEdge(border.diagonal) : undefined;
  if (diagonal) {
    if (border.diagonalDown) out.diagonalDown = diagonal;
    if (border.diagonalUp) out.diagonalUp = diagonal;
  }
  return Object.keys(out).length > 0 ? out : undefined;
}

/** An {@link XlsxBorder}'s four edges as {@link CellBorders} — a dxf's, or a cell's. */
function mapXlsxBorder(border: XlsxBorder): { -readonly [K in keyof CellBorders]: CellBorders[K] } {
  const out: { -readonly [K in keyof CellBorders]: CellBorders[K] } = {};
  const top = mapBorderEdge(border.top);
  const right = mapBorderEdge(border.right);
  const bottom = mapBorderEdge(border.bottom);
  const left = mapBorderEdge(border.left);
  if (top) out.top = top;
  if (right) out.right = right;
  if (bottom) out.bottom = bottom;
  if (left) out.left = left;
  return out;
}

/** Every edge of a cell's box, at the print scale. */
function scaleBorders(borders: CellBorders | undefined, scale: number): CellBorders | undefined {
  if (!borders || scale >= 0.999) return borders;
  const edge = (b: Border | undefined): Border | undefined =>
    b === undefined || b.width === undefined ? b : { ...b, width: pt(b.width * scale) };
  const out: { -readonly [K in keyof CellBorders]: CellBorders[K] } = {};
  for (const side of ['top', 'right', 'bottom', 'left', 'insideH', 'insideV'] as const) {
    const e = edge(borders[side]);
    if (e) out[side] = e;
  }
  if (borders.diagonalUp !== undefined) out.diagonalUp = borders.diagonalUp;
  if (borders.diagonalDown !== undefined) out.diagonalDown = borders.diagonalDown;
  return out;
}

function mapBorderEdge(edge: XlsxBorderEdge | undefined): Border | undefined {
  if (!edge || !edge.style || edge.style === 'none') return undefined;
  const { style, sizeEighthPt } = mapBorderStyle(edge.style);
  return {
    style,
    width: eighthPtToPt(sizeEighthPt),
    ...(edge.colorHex ? { colorHex: edge.colorHex } : {}),
  };
}

// §18.18.3 ST_BorderStyle names a SCREEN weight: hair is a hairline, thin one
// pixel, medium two, thick three — 0.75 / 1.5 / 2.25 pt at 96 DPI. These were
// mapped onto WordprocessingML's eighth-point scale instead, where the same
// names mean 0.5 / 1 / 1.5 pt, so every rule on a spreadsheet came out a third
// too light: 52348.xlsx strokes its red medium frame at 1pt where Excel draws
// 1.5 and LibreOffice 1.75.
function mapBorderStyle(style: XlsxBorderStyleName): { style: BorderStyle; sizeEighthPt: number } {
  switch (style) {
    case 'hair':
      return { style: 'single', sizeEighthPt: 3 };
    case 'thin':
      return { style: 'single', sizeEighthPt: 6 };
    case 'medium':
      return { style: 'single', sizeEighthPt: 12 };
    // …and a medium PATTERN is still a pattern. Mapped to a plain rule these
    // four came out solid: 59264.xlsx is a sampler of every border style, and
    // both references draw its MEDIUM_DASHED, MEDIUM_DASH_DOT,
    // MEDIUM_DASH_DOT_DOT and SLANTED_DASH_DOT cells dashed.
    case 'mediumDashed':
      return { style: 'dashed', sizeEighthPt: 12 };
    case 'mediumDashDot':
    case 'slantDashDot':
      return { style: 'dashDot', sizeEighthPt: 12 };
    case 'mediumDashDotDot':
      return { style: 'dashDotDot', sizeEighthPt: 12 };
    case 'thick':
      return { style: 'thick', sizeEighthPt: 18 };
    // A thin `dashed` rule is the SHORT-gap pattern; only `mediumDashed` above
    // strokes the long one. Both references draw them at 3/1 and 8/2.5.
    case 'dashed':
      return { style: 'dashSmallGap', sizeEighthPt: 6 };
    case 'dashDot':
      return { style: 'dashDot', sizeEighthPt: 6 };
    case 'dashDotDot':
      return { style: 'dashDotDot', sizeEighthPt: 6 };
    case 'dotted':
      return { style: 'dotted', sizeEighthPt: 6 };
    // A double rule is three screen pixels across — a line, a gap and a line —
    // not one. Given a thin rule's 0.75pt it had no room for the gap and drew
    // as a single hairline (59264.xlsx).
    case 'double':
      return { style: 'double', sizeEighthPt: 18 };
    default:
      return { style: 'single', sizeEighthPt: 6 };
  }
}

function key(row: number, col: number): string {
  return `${row},${col}`;
}

/** The key {@link PrintModelOptions.noteFlags} is looked up by: absolute row and column. */
export function noteKey(row: number, col: number): string {
  return key(row, col);
}

// §18.3.1.33 — the ranges of `list` data validations that should show an in-cell
// dropdown. ECMA's showDropDown is INVERTED ("1" HIDES the dropdown), so a list
// validation contributes its ranges unless the flag is set (E-SHEET SV1).
function listDropdownRanges(
  dvs: ReadonlyArray<DataValidation> | undefined,
): ReadonlyArray<MergedRange> {
  if (!dvs || dvs.length === 0) return [];
  const out: Array<MergedRange> = [];
  for (const dv of dvs) {
    if (dv.type !== 'list' || dv.showDropDown) continue;
    out.push(...dv.ranges);
  }
  return out;
}

function rangesCover(ranges: ReadonlyArray<MergedRange>, row: number, col: number): boolean {
  for (const r of ranges) {
    if (row >= r.startRow && row <= r.endRow && col >= r.startColumn && col <= r.endColumn) {
      return true;
    }
  }
  return false;
}

// §18.3.1.47 — the URL of the first hyperlink whose range covers the cell (W3).
function hyperlinkUrlAt(
  links: ReadonlyArray<SheetHyperlink>,
  row: number,
  col: number,
): string | undefined {
  for (const l of links) {
    const r = l.ref;
    if (row >= r.startRow && row <= r.endRow && col >= r.startColumn && col <= r.endColumn) {
      return l.url;
    }
  }
  return undefined;
}

// E-SHEET SC2 — resolve the sheet's sparklines to a host-cell → value-series map.
// The data range is resolved on THIS sheet (parseAreaRef drops any sheet
// qualifier); cross-sheet series are a documented v1 limitation. Empty map when
// the sheet has no sparklines, so the cell loop is untouched for everyone else.
function buildSparklineLookup(
  worksheet: ParsedWorksheet,
  print: PrintModelOptions,
): Map<string, CellSparkline> {
  const out = new Map<string, CellSparkline>();
  for (const sp of worksheet.sparklines ?? []) {
    const host = parseAreaRef(sp.sqref);
    const area = parseAreaRef(sp.dataRange);
    if (!host || !area) continue;
    const grid = resolveSeriesGrid(sp.dataRange, worksheet, print.sheetGrids);
    const values = collectSeriesValues(grid.cells, area, print);
    if (values.length === 0 || values.every((v) => v === null)) continue;
    out.set(key(host.startRow, host.startColumn), {
      kind: sp.kind,
      values,
      ...(sp.colorHex ? { colorHex: sp.colorHex } : {}),
    });
  }
  return out;
}

// A sheet-qualified data range (Sheet2!A1:C1, or 'My Sheet'!…) resolves against
// the named sheet's grid; an unqualified range (or an unknown sheet) stays on
// the current sheet (E-SHEET SC2 tail TC3).
function resolveSeriesGrid(
  dataRange: string,
  current: ParsedWorksheet,
  sheetGrids: ReadonlyMap<string, ParsedWorksheet> | undefined,
): ParsedWorksheet {
  if (!sheetGrids) return current;
  const firstToken = dataRange.split(',')[0] ?? dataRange;
  const bang = firstToken.lastIndexOf('!');
  if (bang < 0) return current;
  let name = firstToken.slice(0, bang).trim();
  if (name.startsWith("'") && name.endsWith("'")) name = name.slice(1, -1).replace(/''/g, "'");
  return sheetGrids.get(name) ?? current;
}

// The numeric series inside an area, in reading order (row-major). Blanks and
// non-numeric cells are kept as gaps (null) so x-positions stay aligned. A range
// far larger than any real sparkline (e.g. a whole column) falls back to the
// compact populated series rather than enumerating millions of gaps.
const MAX_SPARKLINE_POINTS = 1000;

function collectSeriesValues(
  cells: ReadonlyArray<WorksheetCell>,
  area: CellRange,
  print: PrintModelOptions,
): Array<number | null> {
  const byKey = new Map<string, number>();
  for (const c of cells) {
    if (c.row < area.startRow || c.row > area.endRow) continue;
    if (c.column < area.startColumn || c.column > area.endColumn) continue;
    if (c.type !== 'n' || c.rawValue === '') continue;
    const v = Number(c.rawValue);
    if (Number.isFinite(v)) byKey.set(key(c.row, c.column), v);
  }
  const cellCount = (area.endRow - area.startRow + 1) * (area.endColumn - area.startColumn + 1);
  if (cellCount > MAX_SPARKLINE_POINTS) {
    // The populated values all survive; what is lost are the blank gaps that
    // held the x-positions apart, so the plotted spacing no longer matches.
    print.losses?.push({
      severity: 'degraded',
      feature: FEATURES.charts,
      detail: `sparkline range spans ${cellCount} cells (over ${MAX_SPARKLINE_POINTS}); plotted as the compact populated series, so blank gaps no longer hold their x-positions`,
      ...(print.sheetName ? { where: `sheet "${print.sheetName}"` } : {}),
    });
    const pts = [...byKey.entries()].map(([k, v]) => {
      const [r, col] = k.split(',').map(Number) as [number, number];
      return { r, col, v };
    });
    pts.sort((a, b) => a.r - b.r || a.col - b.col);
    return pts.map((p) => p.v);
  }
  const out: Array<number | null> = [];
  for (let r = area.startRow; r <= area.endRow; r++) {
    for (let col = area.startColumn; col <= area.endColumn; col++) {
      out.push(byKey.get(key(r, col)) ?? null);
    }
  }
  return out;
}

// E-SHEET SC3 — a table cell's resolved fill + (for header cells) font colour.
interface TableCellFormat {
  readonly shading?: CellShading;
  readonly fontColorHex?: string;
  /** §18.8.40 — the table style sets the cell's text bold (a header, a total). */
  readonly bold?: boolean;
  /** §18.8.40 — the edges the table style rules round the cell. */
  readonly borders?: XlsxBorder;
}

/** §18.8.41 — the order a table style's regions apply in: a later one wins. */
const TABLE_STYLE_ORDER: ReadonlyArray<TableStyleElementType> = [
  'wholeTable',
  'firstColumnStripe',
  'secondColumnStripe',
  'firstRowStripe',
  'secondRowStripe',
  'lastColumn',
  'firstColumn',
  'headerRow',
  'totalRow',
  'firstHeaderCell',
  'lastHeaderCell',
  'firstTotalCell',
  'lastTotalCell',
];

/** A rectangle of a table a style region covers, rows and columns inclusive. */
interface TableRegion {
  readonly top: number;
  readonly bottom: number;
  readonly left: number;
  readonly right: number;
}

/**
 * §18.8.40 — what a table's style makes of each of its cells. Each region
 * the style formats is laid over the table in the order §18.8.41 gives —
 * the whole table, its column and row stripes, its last and first columns,
 * its header and total rows, their corner cells — and a later region's fill,
 * weight, colour and edges win over an earlier one's. A region's `left`,
 * `right`, `top` and `bottom` rule its own outer edges, its `vertical` and
 * `horizontal` the lines between its cells. Stripes run through the data rows
 * only, in bands of their own size, the first band at the first data row;
 * the first and last columns, and the stripes, only where the table turns them
 * on.
 *
 * @param t   The table, its style resolved.
 * @param out Where each cell's format goes, by absolute key.
 */
function styledTableFormats(t: ExcelTable, out: Map<string, TableCellFormat>): void {
  const style = t.style;
  if (!style) return;
  const { startRow: r0, endRow: r1, startColumn: c0, endColumn: c1 } = t.ref;
  const dataTop = r0 + t.headerRowCount;
  const dataBottom = r1 - (t.totalsRowCount ?? 0);
  const bands = (
    from: number,
    to: number,
    first: number,
    second: number,
    which: 0 | 1,
  ): Array<[number, number]> => {
    const spans: Array<[number, number]> = [];
    let at = from;
    for (let i = 0; at <= to; i++) {
      const size = i % 2 === 0 ? first : second;
      if (i % 2 === which) spans.push([at, Math.min(to, at + size - 1)]);
      at += size;
    }
    return spans;
  };
  const rowSize = [style.firstRowStripe?.size ?? 1, style.secondRowStripe?.size ?? 1] as const;
  const colSize = [
    style.firstColumnStripe?.size ?? 1,
    style.secondColumnStripe?.size ?? 1,
  ] as const;
  const regionsOf = (type: TableStyleElementType): Array<TableRegion> => {
    const whole = { top: r0, bottom: r1, left: c0, right: c1 };
    switch (type) {
      case 'wholeTable':
        return [whole];
      case 'firstRowStripe':
      case 'secondRowStripe':
        return t.showRowStripes && dataBottom >= dataTop
          ? bands(
              dataTop,
              dataBottom,
              rowSize[0],
              rowSize[1],
              type === 'firstRowStripe' ? 0 : 1,
            ).map(([top, bottom]) => ({ top, bottom, left: c0, right: c1 }))
          : [];
      case 'firstColumnStripe':
      case 'secondColumnStripe':
        return t.showColumnStripes && dataBottom >= dataTop
          ? bands(c0, c1, colSize[0], colSize[1], type === 'firstColumnStripe' ? 0 : 1).map(
              ([left, right]) => ({ top: dataTop, bottom: dataBottom, left, right }),
            )
          : [];
      case 'lastColumn':
        return t.showLastColumn ? [{ ...whole, left: c1 }] : [];
      case 'firstColumn':
        return t.showFirstColumn ? [{ ...whole, right: c0 }] : [];
      case 'headerRow':
        return t.headerRowCount > 0 ? [{ ...whole, bottom: dataTop - 1 }] : [];
      case 'totalRow':
        return dataBottom < r1 ? [{ ...whole, top: dataBottom + 1 }] : [];
      case 'firstHeaderCell':
        return t.headerRowCount > 0 && t.showFirstColumn
          ? [{ top: r0, bottom: dataTop - 1, left: c0, right: c0 }]
          : [];
      case 'lastHeaderCell':
        return t.headerRowCount > 0 && t.showLastColumn
          ? [{ top: r0, bottom: dataTop - 1, left: c1, right: c1 }]
          : [];
      case 'firstTotalCell':
        return dataBottom < r1 && t.showFirstColumn
          ? [{ top: dataBottom + 1, bottom: r1, left: c0, right: c0 }]
          : [];
      case 'lastTotalCell':
        return dataBottom < r1 && t.showLastColumn
          ? [{ top: dataBottom + 1, bottom: r1, left: c1, right: c1 }]
          : [];
    }
  };
  for (const type of TABLE_STYLE_ORDER) {
    const dxf = style[type]?.dxf;
    if (!dxf) continue;
    // A dxf states a solid fill's colour as its background; `none` is no fill.
    const fill =
      dxf.fill?.patternType === 'none' ? undefined : (dxf.fill?.bgColorHex ?? dxf.fill?.fgColorHex);
    const b = dxf.border;
    for (const region of regionsOf(type)) {
      for (let r = region.top; r <= region.bottom; r++) {
        for (let c = region.left; c <= region.right; c++) {
          const k = key(r, c);
          const was = out.get(k);
          const edges: { -readonly [K in keyof XlsxBorder]: XlsxBorder[K] } = { ...was?.borders };
          const top = r === region.top ? b?.top : b?.horizontal;
          const bottom = r === region.bottom ? b?.bottom : b?.horizontal;
          const left = c === region.left ? b?.left : b?.vertical;
          const right = c === region.right ? b?.right : b?.vertical;
          if (top) edges.top = top;
          if (bottom) edges.bottom = bottom;
          if (left) edges.left = left;
          if (right) edges.right = right;
          out.set(k, {
            ...was,
            ...(fill !== undefined ? { shading: { colorHex: fill } } : {}),
            ...(dxf.font?.colorHex !== undefined ? { fontColorHex: dxf.font.colorHex } : {}),
            ...(dxf.font?.bold !== undefined ? { bold: dxf.font.bold } : {}),
            ...(Object.keys(edges).length > 0 ? { borders: edges } : {}),
          });
        }
      }
    }
  }
}

// A pivot rowItem @t that marks a total row — 'grand' (grand total) or any
// subtotal-function name; absent / 'data' / 'blank' are ordinary data rows.
function isPivotTotal(t: string | undefined): boolean {
  return t !== undefined && t !== 'data' && t !== 'blank';
}

// Cell (absolute key) → table/pivot format for header rows and banded data rows.
// The header rows take the header fill + text colour (white on a Medium/Dark
// accent); with showRowStripes, the 2nd/4th/… data row takes the band colour
// (band1 stays unfilled, like Excel). Excel tables count headers as
// headerRowCount; pivots as firstDataRow (the offset to the first data row).
// Bounded by real table/pivot sizes (E-SHEET SC3, E-PIVOT PV2).
function buildTableFormatLookup(worksheet: ParsedWorksheet): Map<string, TableCellFormat> {
  const out = new Map<string, TableCellFormat>();
  const band = (
    ref: MergedRange,
    headerRows: number,
    style: {
      headerHex?: string;
      bandHex?: string;
      headerTextHex?: string;
      showRowStripes: boolean;
    },
    // A pivot total/subtotal data row (by 0-based offset): emphasised like the
    // header rather than striped (E-PIVOT PV3). Tables pass none.
    isTotalRow?: (dataOffset: number) => boolean,
  ): void => {
    const firstDataRow = ref.startRow + headerRows;
    for (let r = ref.startRow; r <= ref.endRow; r++) {
      let colorHex: string | undefined;
      let fontColorHex: string | undefined;
      if (r < firstDataRow) {
        colorHex = style.headerHex;
        fontColorHex = style.headerTextHex;
      } else if (isTotalRow?.(r - firstDataRow)) {
        colorHex = style.headerHex;
        fontColorHex = style.headerTextHex;
      } else if (style.showRowStripes && style.bandHex) {
        colorHex = (r - firstDataRow) % 2 === 1 ? style.bandHex : undefined;
      }
      if (!colorHex && !fontColorHex) continue;
      const fmt: TableCellFormat = {
        ...(colorHex ? { shading: { colorHex } } : {}),
        ...(fontColorHex ? { fontColorHex } : {}),
      };
      for (let c = ref.startColumn; c <= ref.endColumn; c++) out.set(key(r, c), fmt);
    }
  };
  // A table whose style is known takes it region by region; one that names a
  // style neither Excel nor the workbook defines is left as before.
  for (const t of worksheet.tables ?? []) {
    if (t.style) styledTableFormats(t, out);
    else band(t.ref, t.headerRowCount, t);
  }
  for (const p of worksheet.pivotTables ?? [])
    band(p.ref, p.firstDataRow, p, (off) => isPivotTotal(p.rowItemTypes?.[off]));
  // Overlay grand-total / subtotal COLUMNS with the header emphasis (E-PIVOT
  // PV4), overriding whatever the row pass banded in that column.
  for (const p of worksheet.pivotTables ?? []) {
    if (!p.colItemTypes || p.headerHex === undefined) continue;
    const firstDataRow = p.ref.startRow + p.firstDataRow;
    const firstDataCol = p.ref.startColumn + p.firstDataCol;
    const totalFmt: TableCellFormat = {
      shading: { colorHex: p.headerHex },
      ...(p.headerTextHex ? { fontColorHex: p.headerTextHex } : {}),
    };
    for (let i = 0; i < p.colItemTypes.length; i++) {
      if (!isPivotTotal(p.colItemTypes[i])) continue;
      const c = firstDataCol + i;
      if (c > p.ref.endColumn) continue;
      for (let r = firstDataRow; r <= p.ref.endRow; r++) out.set(key(r, c), totalFmt);
    }
  }
  return out;
}

/**
 * Whether a cell's text wraps: where it says so (§18.8.1 `wrapText`), and where
 * it is justified or distributed, which Excel sets in lines whatever it says
 * (probe run1, rows 109 and 111).
 */
function wrapsText(xf: XlsxCellXf | undefined): boolean {
  const { wrapText, horizontal } = xf?.alignment ?? {};
  return wrapText === true || horizontal === 'justify' || horizontal === 'distributed';
}

/** Whether the cell holds text, which runs on where its cell is too narrow. */
function isText(cell: WorksheetCell): boolean {
  return cell.type === 's' || cell.type === 'str' || cell.type === 'inlineStr';
}

/**
 * Whether text running on over this cell stops at it. Any text does stop it, an
 * empty one with it: a formula that gives `""` shows nothing, and Excel cuts
 * the words beside it there (probe run1, rows 81 to 85).
 */
function stopsText(cell: WorksheetCell | undefined): boolean {
  return cell !== undefined && (cellHasContent(cell) || isText(cell));
}

// A cell "has content" (blocks overflow / counts toward the used range) when it
// carries a value or inline text — empty styled cells do not.
function cellHasContent(cell: WorksheetCell | undefined): boolean {
  return !!cell && (cell.rawValue !== '' || cell.inlineText !== undefined);
}

/**
 * The window-local index of the last row inside `[rowStart, rowStart+rowCount)`
 * that carries anything — a value, or a merge reaching into the window. `-1`
 * when the window is entirely blank.
 */
function lastContentRow(
  worksheet: ParsedWorksheet,
  rowStart: number,
  rowCount: number,
  colStart: number,
  colCount: number,
): number {
  const rowEnd = rowStart + rowCount - 1;
  const colEnd = colStart + colCount - 1;
  let last = -1;
  for (const c of worksheet.cells) {
    if (!cellHasContent(c)) continue;
    if (c.row < rowStart || c.row > rowEnd || c.column < colStart || c.column > colEnd) continue;
    if (c.row - rowStart > last) last = c.row - rowStart;
  }
  for (const m of worksheet.merges) {
    if (m.startColumn > colEnd || m.endColumn < colStart) continue;
    const reach = Math.min(m.endRow, rowEnd) - rowStart;
    if (reach > last) last = reach;
  }
  return last;
}

/** The column twin of {@link lastContentRow}. */
function lastContentColumn(
  worksheet: ParsedWorksheet,
  rowStart: number,
  rowCount: number,
  colStart: number,
  colCount: number,
): number {
  const rowEnd = rowStart + rowCount - 1;
  const colEnd = colStart + colCount - 1;
  let last = -1;
  for (const c of worksheet.cells) {
    if (!cellHasContent(c)) continue;
    if (c.row < rowStart || c.row > rowEnd || c.column < colStart || c.column > colEnd) continue;
    if (c.column - colStart > last) last = c.column - colStart;
  }
  for (const m of worksheet.merges) {
    if (m.startRow > rowEnd || m.endRow < rowStart) continue;
    const reach = Math.min(m.endColumn, colEnd) - colStart;
    if (reach > last) last = reach;
  }
  return last;
}

/**
 * Whether an EMPTY cell still draws something of its own — a fill or a border.
 *
 * Such a cell cannot be swallowed by a neighbour's overflowing text: the span
 * that gives the text its width would take the paint with it.
 */
export function cellPaintsSomething(cell: WorksheetCell | undefined, styles: XlsxStyles): boolean {
  if (!cell || cell.styleIndex === undefined) return false;
  const xf = styles.cellXfs[cell.styleIndex];
  if (!xf) return false;
  return shadingFromXf(xf, styles) !== undefined || bordersFromXf(xf, styles) !== undefined;
}

/**
 * How many empty columns past the used range the last column's text needs to
 * run into: on paper as on a `screen` all of them, up to the column cap. Excel
 * prints as many more pages as the text goes over (probe run2: 39 words in E3
 * on four pages, and 13 words centred in the first page's last column on two).
 * On paper they are more than it is thought to need, and the layout takes away
 * those its words do not reach ({@link TableReach}). A sheet fitted to its pages
 * and a table that is not paper give it the width of one page; an `image` of
 * the sheet none, its edge being the used range's.
 *
 * Only the last used column can want them — anywhere else the grid already has
 * neighbours. Zero for the overwhelming majority of sheets, which keeps their
 * projection exactly as it was.
 */
function overflowColumnsPastUsedRange(
  worksheet: ParsedWorksheet,
  usedCol: number,
  sharedStrings: ReadonlyArray<string>,
  styles: XlsxStyles,
  date1904: boolean,
  charTwipsUnit: number,
  screen: boolean,
  image: boolean,
  rooms: boolean,
): number {
  if (image) return 0;
  const defaultTwips = defaultColumnTwips(worksheet, charTwipsUnit);
  // The columns past the used range are not necessarily default-width: a `<col>`
  // range routinely covers far more columns than hold anything. Sizing the
  // budget by the default instead of by what the column will actually be made
  // the grid wider than the page, and a grid wider than the page is split into
  // bands — one extra, blank page for a document LibreOffice prints as one.
  const widthOf = (abs: number): number => {
    for (const col of worksheet.columns) {
      if (abs < col.min - 1 || abs > col.max - 1) continue;
      return col.hidden ? 0 : columnTwips(col.widthChars, charTwipsUnit);
    }
    return defaultTwips;
  };

  // The last cell of each row is the one that can overflow freely: nothing to
  // its right blocks it, so its text runs on until the page edge. Any earlier
  // cell is stopped by the next occupied one and clips inside the grid.
  const lastOfRow = new Map<number, WorksheetCell>();
  for (const cell of worksheet.cells) {
    if (!cellHasContent(cell)) continue;
    const prev = lastOfRow.get(cell.row);
    if (!prev || cell.column > prev.column) lastOfRow.set(cell.row, cell);
  }

  // The empty cells a text before them may be centred across, by row.
  const acrossAt = new Map<number, Set<number>>();
  for (const cell of rooms ? worksheet.cells : []) {
    const { horizontal } = styles.cellXfs[cell.styleIndex ?? 0]?.alignment ?? {};
    if (horizontal !== 'centerContinuous' || stopsText(cell)) continue;
    const columns = acrossAt.get(cell.row) ?? new Set();
    acrossAt.set(cell.row, columns.add(cell.column));
  }

  const goesOn = screen || (rooms && !worksheet.fitToPage);
  // Drawings stand on a sheet that reads from the right by the width of its
  // grid, and in the middle of the page they would move with a guess.
  const { horizontalCentered } = worksheet.printOptions ?? {};
  const isMirroredMid = worksheet.rightToLeft === true && horizontalCentered === true;
  const slack = goesOn && !screen && !isMirroredMid ? 1 + ESTIMATE_SLACK : 1;

  let needTwips = 0;
  for (const cell of lastOfRow.values()) {
    const xf = styles.cellXfs[cell.styleIndex ?? 0];
    const align = xf?.alignment;
    let room = 0;
    for (let abs = cell.column; abs <= usedCol; abs++) room += widthOf(abs);
    // Its own column, or all the ones it is centred across (selectionEnd): in
    // the middle of those it stands, so they are there to the last.
    let own = widthOf(cell.column);
    for (let col = cell.column + 1; acrossAt.get(cell.row)?.has(col); col++) own += widthOf(col);
    if (acrossAt.get(cell.row)?.has(cell.column + 1) && align?.horizontal === 'centerContinuous') {
      needTwips = Math.max(needTwips, own - room);
    } else own = widthOf(cell.column);
    if (!isText(cell)) continue;
    if (wrapsText(xf) || align?.shrinkToFit || align?.textRotation) continue;
    const text = applyTextFormat(
      resolveCellText(cell, sharedStrings, styles, date1904),
      xf?.numFmtId ?? 0,
      styles.numFmts,
    );
    const side = alignmentFromXf(xf, cell.type, text);
    const flow = flowAlignment(side, worksheet.rightToLeft === true);
    if (flow !== 'left' && !(rooms && flow === 'center')) continue;
    // Text is measured in Excel's own unit — see textTwipsUnit at the top of
    // worksheetToBody; charWidthUnits has already scaled into it.
    const textTwips = slack * estimateChars(text) * charTwips(xf, styles, TWIPS_PER_EXCEL_CHAR);
    // Centred, it runs half as far out on this side as it is too wide.
    needTwips = Math.max(
      needTwips,
      flow === 'center' ? (textTwips - own) / 2 - (room - own) : textTwips - room,
    );
  }
  if (needTwips <= 0) return 0;

  let gridTwips = 0;
  for (let abs = 0; abs <= usedCol; abs++) gridTwips += widthOf(abs);
  // A window has no right edge for the text to stop at, and paper goes on on
  // the next page; the cap below holds.
  const limit = goesOn ? Infinity : sheetContentWidthTwips(worksheet);

  // Bounded independently of the width budget: a run of `<col width="0.01">`
  // would otherwise take thousands of iterations to fill one page. No page can
  // show 256 columns of text, so this never binds on a real sheet.
  const MAX_OVERFLOW_COLS = 256;
  let extra = 0;
  while (needTwips > 0 && extra < MAX_OVERFLOW_COLS) {
    const w = widthOf(usedCol + extra + 1);
    if (w <= 0 || gridTwips + w > limit) break;
    gridTwips += w;
    needTwips -= w;
    extra++;
  }
  return extra;
}

/** Column widths as the bands see them: shrunk by the print scale, floor-rounded. */
function scaledColumnWidths(
  widths: ReadonlyArray<number>,
  printScale: number,
  scaled: boolean,
): Array<number> {
  return scaled ? widths.map((w) => Math.max(1, Math.floor(w * printScale))) : [...widths];
}

/**
 * How many letters of a cell's text that does not wrap Excel shows and prints:
 * of 1025 the last is missing, of 6000 all after these, a formula's text the
 * same; one that wraps goes on (Excel for Mac, our probe lng1).
 */
const SHOWN_LETTERS = 1024;

/** The runs of a text on one line, up to the last letter shown ({@link SHOWN_LETTERS}). */
function firstLetters<T extends { readonly text: string }>(runs: ReadonlyArray<T>): Array<T> {
  const out: Array<T> = [];
  let left = SHOWN_LETTERS;
  for (const run of runs) {
    if (left <= 0) break;
    // Never half of a letter that takes two units.
    const end = /[\uD800-\uDBFF]/.test(run.text.charAt(left - 1)) ? left - 1 : left;
    out.push(run.text.length > left ? { ...run, text: run.text.slice(0, end) } : run);
    left -= run.text.length;
  }
  return out;
}

/**
 * Break a cell's runs at the hard line breaks inside them, or — for a cell that
 * does not wrap, and so shows one line — drop those breaks.
 *
 * Dropped, not turned into a space. A line feed is a control character with no
 * width of its own: switch wrapping off in Excel and the two lines run
 * together, which is the complaint behind every "my Alt+Enter disappeared"
 * question. preserve_space.xlsx holds a bold "123", a break and a plain "456",
 * and the reference prints "123456" where we printed "123 456" — a space the
 * document does not contain.
 */
function splitCellLines(runs: ReadonlyArray<Run>, wrapText: boolean): Array<Array<Run>> {
  if (!runs.some((r) => /[\r\n]/.test(r.text))) return [[...runs]];
  if (!wrapText) return [runs.map((r) => ({ ...r, text: r.text.replace(/[\r\n]+/g, '') }))];
  const lines: Array<Array<Run>> = [[]];
  for (const run of runs) {
    const parts = run.text.split(/\r\n|\r|\n/);
    for (let i = 0; i < parts.length; i++) {
      if (i > 0) lines.push([]);
      const text = parts[i]!;
      if (text.length > 0 || run.fillChar !== undefined) {
        lines[lines.length - 1]!.push({ ...run, text });
      }
    }
  }
  // Interior and trailing blanks are kept — "a\n\nb" is three lines in Excel
  // and the middle one is empty. Only a cell that is nothing BUT breaks
  // collapses to no content at all, the same as an empty cell.
  return lines.some((l) => l.length > 0) ? lines : [];
}

/**
 * The parts of a value that has to be laid out in pieces — one whose format
 * leaves a blank somewhere or fills the cell — or undefined for a value that
 * is its text and nothing more.
 */
function laidOutParts(
  shown: FormattedValue | undefined,
): ReadonlyArray<NumberFormatPart> | undefined {
  if (shown === undefined || !shown.parts.some((p) => p.kind !== 'text')) return undefined;
  return shown.parts;
}

/** The `*x` a value's format fills its cell with, if it has one. */
function fillOf(shown: FormattedValue | undefined): string | undefined {
  const part = shown?.parts.find((p) => p.kind === 'fill');
  return part?.kind === 'fill' ? part.char : undefined;
}

/**
 * The text a value takes the room of, for estimating its width: each blank as
 * the character whose width it keeps — a `?` is a digit wide, not a space —
 * and the fill as nothing, since it takes only the room that is left.
 */
function laidOutText(shown: FormattedValue | undefined, text: string): string {
  if (shown === undefined) return text;
  let out = '';
  for (const p of shown.parts)
    out += p.kind === 'text' ? p.text : p.kind === 'blank' ? p.widthOf : '';
  return out;
}

/** A part of a formatted value as the run that carries it (Run.blankWidthOf, Run.fillChar). */
function partRun(part: NumberFormatPart): Pick<Run, 'text' | 'blankWidthOf' | 'fillChar'> {
  if (part.kind === 'blank') return { text: part.text, blankWidthOf: part.widthOf };
  if (part.kind === 'fill') return { text: '', fillChar: part.char };
  return { text: part.text };
}

/**
 * Where a filled cell's line puts the room its fill cannot use — less than one
 * fill character, since the fill repeats only whole ones. The text after the
 * `*` keeps to the right edge whatever the alignment says; the text before it
 * and the fill go to the left in a General or left-aligned cell, the room left
 * over between them and the rest; to the right in a right-aligned one, the
 * room left over in front; and halve it in a centred one. Excel's own PDF of
 * `*W0` at 5 (2026-11-20), nine W in a cell with room for 9⅓: General and left
 * read "WWWWWWWWW  5", centre " WWWWWWWWW 5", right "  WWWWWWWWW5" — where a
 * General NUMBER is otherwise set against the right.
 */
function fillAlignment(xf: XlsxCellXf | undefined): Alignment {
  const h = xf?.alignment?.horizontal;
  if (h === 'right') return 'right';
  if (h === 'center' || h === 'centerContinuous') return 'center';
  return 'left';
}

/** §18.8.1 `<alignment vertical>`, defaulting to Excel's bottom. */
function verticalAlignOf(xf: XlsxCellXf | undefined): 'top' | 'center' | 'bottom' {
  const v = xf?.alignment?.vertical;
  if (v === 'top') return 'top';
  if (v === 'center') return 'center';
  // `justify` and `distributed` spread the lines; with no such layout mode the
  // closest honest reading is the box's natural top.
  if (v === 'justify' || v === 'distributed') return 'top';
  return 'bottom';
}

/**
 * The width of one character of a cell's own font, in twips.
 *
 * {@link TWIPS_PER_EXCEL_CHAR} is the Maximum Digit Width of the DEFAULT 11pt
 * font, and column widths are measured in exactly those units — but the text
 * inside a cell is not necessarily written in it. Measuring a 7pt annotation by
 * the 11pt yardstick makes it read as half again as wide as it is, and the
 * overflow clip then cuts it in the middle of a word: tdf171828.xlsx lost the
 * "eff. Zins =" half of a label that fits its band perfectly well.
 */
function charTwips(xf: XlsxCellXf | undefined, styles: XlsxStyles, unit: number): number {
  const sizePt = (xf ? styles.fonts[xf.fontId]?.sizePt : undefined) ?? DEFAULT_FONT_PT;
  if (!Number.isFinite(sizePt) || sizePt <= 0) return unit;
  return (unit * sizePt) / DEFAULT_FONT_PT;
}

/**
 * How wide Excel counts a digit of a cell's font when it decides how much of a
 * number the cell shows, in twips: the font's own digit in whole pixels, as it
 * measures the column in the digit of the workbook's font.
 *
 * Measured in Excel for Mac (probe gen1), where a pixel is a point: over 13
 * widths of column, Calibri 8, Arial 8 and Tahoma 8 show the same digits of a
 * number (4 px), Times New Roman 10 fewer (5), Calibri 11, Arial 10 and 11,
 * Times New Roman 12, Courier New 10 and Verdana 10 all the same (6), then
 * Calibri 14 (7), Arial 14 (8) and Calibri 20 (10). Counted by its size alone,
 * -109.66796875 in Arial 10 kept two digits more than its column holds in
 * FormulaEvalTestData_Copy.xlsx, and lost its sign over the cell before it.
 *
 * @param xf         The cell's style.
 * @param styles     The workbook's styles.
 * @param columnUnit The unit the sheet's columns are measured in.
 * @returns The width; a face whose digit we do not know has its size's share of
 *          Excel's usual seven pixels.
 */
function countedDigitTwips(
  xf: XlsxCellXf | undefined,
  styles: XlsxStyles,
  columnUnit: number,
): number {
  const [normal] = styles.fonts;
  const font = (xf ? styles.fonts[xf.fontId] : undefined) ?? normal;
  if (font?.name === normal?.name && font?.sizePt === normal?.sizePt) return columnUnit;
  const face = DIGIT_EM.find(([re]) => re.test(font?.name?.trim() ?? ''));
  const sizePt = font?.sizePt ?? DEFAULT_FONT_PT;
  if (!face || !(sizePt > 0)) return charTwips(xf, styles, TWIPS_PER_EXCEL_CHAR);
  const [, em, extraPx = 0] = face;
  const px = Math.round((em * sizePt * TWIPS_PER_POINT) / TWIPS_PER_PIXEL) + extraPx;
  return Math.max(1, px) * TWIPS_PER_PIXEL;
}

/**
 * How wide a digit of a cell's font is drawn, in twips: its face's own advance
 * (DIGIT_EM) where we know it, or else the one {@link charWidthUnits} measures.
 *
 * @param xf     The cell's style.
 * @param styles The workbook's styles.
 * @param unit   The column-width unit text is measured in.
 * @returns The width.
 */
function drawnDigitTwips(xf: XlsxCellXf | undefined, styles: XlsxStyles, unit: number): number {
  const perChar = charTwips(xf, styles, unit);
  const name = (xf ? styles.fonts[xf.fontId]?.name : undefined)?.trim() ?? '';
  const em = DIGIT_EM.find(([re]) => re.test(name))?.[1];
  return em === undefined
    ? perChar * charWidthUnits('0')
    : (perChar / unit) * DEFAULT_FONT_PT * TWIPS_PER_POINT * em;
}

// How wide a character renders, in the column-width unit — Excel's Maximum
// Digit Width of 7 px, which is what TWIPS_PER_EXCEL_CHAR measures.
//
// Two corrections are folded into these numbers, and both matter. Text is
// proportional, so a run of spaces or of narrow letters is nowhere near as wide
// as the same count of digits — counting every character as one made a padded
// label read half again as wide as it is, and the overflow clip cut it mid-word.
// And the font that renders is not the font the column was measured against:
// Roboto's digit is 6.18 pt at 11 pt against Excel's 5.25 pt, so even an exact
// per-character model in the source font's own units would under-measure the
// page by a sixth. The factors below are measured off Roboto (Arial and
// Helvetica sit within a few percent of it) and already scaled into Excel units.
const NARROW_CHARS = new Set(' .,:;\'"!|il');
const SEMI_NARROW_CHARS = new Set('ftr()[]{}-/\\');
const WIDE_CHARS = new Set('MWmw@%');

// UAX #11 East Asian Wide and Fullwidth: a CJK ideograph, kana, Hangul syllable
// or fullwidth form is ONE EM, and an em is two Maximum Digit Widths. Falling
// through to the Latin default charged them 1.18 units apiece, so 51519.xlsx's
// 201-character report was cut at 73 characters where LibreOffice cuts at 47
// and Excel at about 40 — we were the only one of the three showing nearly
// twice what the column holds.
function isFullWidth(code: number): boolean {
  return (
    (code >= 0x1100 && code <= 0x115f) || // Hangul Jamo
    (code >= 0x2e80 && code <= 0x303e) || // CJK radicals … punctuation
    (code >= 0x3041 && code <= 0x33ff) || // kana, Hangul compat, CJK compat
    (code >= 0x3400 && code <= 0x4dbf) || // CJK Ext A
    (code >= 0x4e00 && code <= 0x9fff) || // CJK Unified
    (code >= 0xa000 && code <= 0xa4cf) || // Yi
    (code >= 0xa960 && code <= 0xa97f) || // Hangul Jamo Ext A
    (code >= 0xac00 && code <= 0xd7a3) || // Hangul syllables
    (code >= 0xf900 && code <= 0xfaff) || // CJK compatibility ideographs
    (code >= 0xfe10 && code <= 0xfe6f) || // vertical forms, CJK compat forms
    (code >= 0xff00 && code <= 0xff60) || // fullwidth forms
    (code >= 0xffe0 && code <= 0xffe6) || // fullwidth signs
    (code >= 0x20000 && code <= 0x3fffd) // CJK Ext B … supplementary planes
  );
}

function charWidthUnits(ch: string): number {
  if (NARROW_CHARS.has(ch)) return 0.53;
  if (SEMI_NARROW_CHARS.has(ch)) return 0.71;
  if (WIDE_CHARS.has(ch)) return 1.77;
  if (ch >= 'a' && ch <= 'z') return 1.12;
  if (ch >= 'A' && ch <= 'Z') return 1.36;
  const code = ch.codePointAt(0);
  if (code !== undefined && isFullWidth(code)) return 2;
  return 1.18;
}

/**
 * Whether a number is too wide for its column to show it at all — the test
 * behind {@link CellProperties.hashOnOverflow}.
 *
 * Two corrections separate this from the clipping estimate, and both are about
 * how destructive the answer is. Filling a cell with `#` erases the value, so
 * the test has to be sure.
 *
 * `charWidthUnits` measures in the font we DRAW in, expressed in Excel's unit —
 * right for deciding what fits on the page, wrong for deciding what the
 * document itself considers too wide, since §18.3.1.13 defines that unit AS the
 * digit's width. Dividing by our own digit puts the text back in the document's
 * terms: a face 18 % wider than the workbook's would otherwise hash a column of
 * dates that every other reader shows (forum-mso-de-104083.xlsx).
 *
 * And then a tenth of headroom, because the estimate is an estimate. A value
 * that overruns by one percent is a value we should draw and let the cell clip;
 * only one that plainly cannot fit earns the hashes.
 */
function tooWideToShow(text: string, perCharTwips: number, columnTwips: number): boolean {
  const digit = charWidthUnits('0');
  if (!(digit > 0) || !(perCharTwips > 0)) return false;
  return (estimateChars(text) / digit) * perCharTwips > columnTwips * 1.1;
}

/**
 * How much of its column a text takes, by our estimate, before it is given room
 * beside it. The layout measures it and uses the room only where it is needed.
 */
const NEARLY_FULL = 0.9;

/**
 * Takes the rules off the edges a cell's text crosses, on both sides of each:
 * Excel draws none where the words of a cell run on into the next, nor between
 * the cells a text is centred across.
 *
 * @param cells       The row's cells, changed in place.
 * @param index       The cell whose text runs on.
 * @param beforeTwips How far it runs out to the left.
 * @param afterTwips  …and to the right.
 * @param widthOf     The width of the cell at an index.
 */
function dropCrossedRules(
  cells: Array<TableCell>,
  index: number,
  beforeTwips: number,
  afterTwips: number,
  widthOf: (index: number) => number,
): void {
  const { textRoom: room, textAcross: across = 0 } = cells[index]!.properties;
  const bare = (at: number, side: 'left' | 'right'): void => {
    const cell = cells[at]!;
    const { properties } = cell;
    cells[at] = {
      ...cell,
      properties: {
        ...properties,
        borders: { ...properties.borders, [side]: { style: 'none' } },
      },
    };
  };
  let over = afterTwips;
  for (let k = 0; k < across || (k < across + (room?.after ?? 0) && over > 0); k++) {
    bare(index + k, 'right');
    bare(index + k + 1, 'left');
    if (k >= across) over -= widthOf(index + k + 1);
  }
  over = beforeTwips;
  for (let k = 0; k < (room?.before ?? 0) && over > 0; k++) {
    bare(index - k, 'left');
    bare(index - k - 1, 'right');
    over -= widthOf(index - k - 1);
  }
}

/** Width of `text` in column-width units, estimated character by character. */
function estimateChars(text: string): number {
  let n = 0;
  for (const ch of text) n += charWidthUnits(ch);
  return n;
}

/** A right-aligned cell that needs room to its left, recorded as its row is built. */
interface LeftOverflow {
  /** Index of the cell in the row's `cells` array. */
  readonly index: number;
  /** Its local column. */
  readonly column: number;
  /** How much wider than its own column the text is. */
  readonly needTwips: number;
  readonly shading: CellShading | undefined;
  readonly borders: CellBorders | undefined;
}

/** What a candidate column offers a leftward overflow, or undefined if it is not free. */
type LeftNeighbour = (
  column: number,
) => { cell: WorksheetCell | undefined; widthTwips: number } | undefined;

/**
 * Widen each right-aligned cell that overflows leftwards over the free columns
 * before it, deleting the cells those columns produced.
 *
 * The mirror of the rightward overflow the row loop does inline, but it cannot
 * be done inline: the space a right-aligned cell needs lies behind it, in cells
 * already emitted. Same freeness rule as rightwards — nothing in the column,
 * and nothing painted there that the span would erase.
 */
function absorbLeftwards(
  cells: Array<TableCell>,
  cellColumns: Array<number>,
  candidates: ReadonlyArray<LeftOverflow>,
  styles: XlsxStyles,
  printScale: number,
  neighbourAt: LeftNeighbour,
): void {
  // Right to left: absorbing shifts every later index, and a candidate never
  // reaches past one to its left (that one's own cell blocks it).
  for (let k = candidates.length - 1; k >= 0; k--) {
    const cand = candidates[k]!;
    let need = cand.needTwips;
    let first = cand.index;
    while (first > 0 && need > 0) {
      const prev = first - 1;
      const col = cellColumns[prev]!;
      // Only a single-column cell can be absorbed whole; a spanning one is
      // already carrying somebody's text.
      if ((cells[prev]!.properties.colSpan ?? 1) !== 1) break;
      if (cellColumns[first]! !== col + 1) break;
      const free = neighbourAt(col);
      if (!free) break;
      if (!spanPreservesPaint(free.cell, styles, cand.shading, cand.borders, printScale)) break;
      need -= free.widthTwips;
      first = prev;
    }
    if (first === cand.index) continue;
    const span = cand.index - first + 1;
    const cell = cells[cand.index]!;
    cells.splice(first, span, {
      ...cell,
      properties: { ...cell.properties, colSpan: (cell.properties.colSpan ?? 1) + span - 1 },
    });
    cellColumns.splice(first, span, cellColumns[first]!);
  }
}

/**
 * §18.3.1.87 `rightToLeft` — the table turned round, the way Excel draws a
 * sheet that reads from the right: column A last in every row and so at the
 * right edge, and each cell's left and right borders crossed over with it
 * (its diagonals too). What a cell shows is untouched — its text keeps the
 * side its alignment names, and its overflow already runs the right way (see
 * flowAlignment). On paper the sheet stands against the right margin, as
 * Excel prints it, unless it asks to be centred.
 *
 * @param table  The grid as built, column A first.
 * @param screen Whether it is drawn for a window, which has no margin to meet.
 */
function mirrorTable(table: Table, screen: boolean): Table {
  const { frozen, ...properties } = table.properties;
  return {
    ...table,
    properties: {
      ...properties,
      // The pane's frozen columns are the first ones, and they are on the
      // right now — a pinned edge the window would show on the wrong side.
      ...(frozen && frozen.rows > 0 ? { frozen: { rows: frozen.rows, cols: 0 } } : {}),
      ...(properties.reach ? { reach: { ...properties.reach, atStart: true as const } } : {}),
      ...(!screen && properties.alignment !== 'center' ? { alignment: 'right' as const } : {}),
    },
    grid: [...table.grid].reverse(),
    rows: table.rows.map((row) => ({
      ...row,
      cells: acrossFromTheLeft([...row.cells].reverse().map(mirrorCell)),
    })),
    // The sheet's columns stand the other way round, and a printed row-number
    // column with them, at the right.
    ...(table.overlay
      ? {
          overlay: {
            ...table.overlay,
            leftPt: pt(
              table.grid.reduce((sum, w) => sum + w, 0) -
                table.overlay.leftPt -
                table.overlay.widthPt,
            ),
            ...(table.overlay.titles
              ? {
                  titles: {
                    ...table.overlay.titles,
                    leftPt: pt(
                      table.grid.reduce((sum, w) => sum + w, 0) -
                        table.overlay.titles.leftPt -
                        table.overlay.titles.widthPt,
                    ),
                  },
                }
              : {}),
            mirrored: true,
          },
        }
      : {}),
  };
}

/**
 * Hands a text centred across several cells to the first of them, as
 * {@link CellProperties.textAcross} counts from there on: turned round, the cell
 * it stands in is their last. Each cell keeps its own ground and rules.
 */
function acrossFromTheLeft(cells: Array<TableCell>): Array<TableCell> {
  const painted = ({ properties: { borders, shading } }: TableCell): CellProperties => ({
    ...(borders ? { borders } : {}),
    ...(shading ? { shading } : {}),
  });
  const paintedAs = (cell: TableCell, place: TableCell): TableCell => {
    const { borders: _borders, shading: _shading, ...own } = cell.properties;
    return { ...cell, properties: { ...own, ...painted(place) } };
  };
  cells.forEach((cell, last) => {
    const across = cell.properties.textAcross ?? 0;
    const first = cells[last - across];
    if (across === 0 || !first) return;
    cells[last - across] = paintedAs(cell, first);
    cells[last] = paintedAs(first, cell);
  });
  return cells;
}

function mirrorCell(cell: TableCell): TableCell {
  const p = cell.properties;
  const span = p.colSpan ?? 1;
  // An overflow span paints only the column its text came from, which is now
  // the span's last one.
  const paintAtEnd = p.paintColumns !== undefined && p.paintColumns < span;
  const isEitherWay = !p.borders && !p.spannedRules && !p.dataBar && !p.noteFlag;
  if (isEitherWay && !p.textRoom && !p.cut && !paintAtEnd) return cell;
  return {
    ...cell,
    properties: {
      ...p,
      ...(p.borders ? { borders: mirrorBorders(p.borders) } : {}),
      ...(p.spannedRules ? { spannedRules: mirrorSpanned(p.spannedRules) } : {}),
      ...(p.dataBar ? { dataBar: mirrorDataBar(p.dataBar) } : {}),
      // A note's flag sits in the corner the cell ENDS at — its left one here.
      ...(p.noteFlag ? { noteFlag: { ...p.noteFlag, atLeft: !p.noteFlag.atLeft } } : {}),
      ...(paintAtEnd ? { paintAtEnd: true } : {}),
      ...(p.textRoom ? { textRoom: { before: p.textRoom.after, after: p.textRoom.before } } : {}),
      ...(p.cut ? { cut: mirrorCut(p.cut) } : {}),
    },
  };
}

function mirrorCut(cut: CellCut): CellCut {
  const { beforePt, afterPt, comesFromBefore, goesOnAfter, ...rest } = cut;
  return {
    ...rest,
    beforePt: afterPt,
    afterPt: beforePt,
    ...(goesOnAfter ? { comesFromBefore: true } : {}),
    ...(comesFromBefore ? { goesOnAfter: true } : {}),
  };
}

function mirrorSpanned({ top, bottom }: SpannedRules): SpannedRules {
  return {
    ...(top ? { top: [...top].reverse() } : {}),
    ...(bottom ? { bottom: [...bottom].reverse() } : {}),
  };
}

function mirrorBorders(b: CellBorders): CellBorders {
  const { left, right, diagonalUp, diagonalDown, ...rest } = b;
  return {
    ...rest,
    ...(right ? { left: right } : {}),
    ...(left ? { right: left } : {}),
    ...(diagonalUp ? { diagonalDown: diagonalUp } : {}),
    ...(diagonalDown ? { diagonalUp: diagonalDown } : {}),
  };
}

// A data bar grows from the cell's start, which is its right edge here — and
// so it fades the other way.
function mirrorDataBar(bar: CellDataBar): CellDataBar {
  return bar.keepsSide ? bar : mirroredDataBar(bar);
}

/**
 * Whether spanning a cell's overflowing text across `neighbour` would leave the
 * page looking the same as drawing over it would.
 *
 * A span paints the ORIGIN's fill and the ORIGIN's outer borders across the
 * whole run, so it is lossless exactly when the neighbour's fill already
 * matches, the neighbour carries no vertical rule of its own to erase, and its
 * horizontal edges are the ones the origin will redraw anyway, both drawn at
 * the scale the sheet prints at (the origin's come scaled). A block of empty
 * cells continuing a filled, top-ruled band — which is what a decorated
 * neighbour almost always is — passes; a differently filled or boxed cell does
 * not, and the text is clipped short of it instead.
 */
function spanPreservesPaint(
  neighbour: WorksheetCell | undefined,
  styles: XlsxStyles,
  shading: CellShading | undefined,
  borders: CellBorders | undefined,
  printScale: number,
): boolean {
  if (!neighbour || neighbour.styleIndex === undefined) return true;
  const xf = styles.cellXfs[neighbour.styleIndex];
  if (!xf) return true;
  if (shadingFromXf(xf, styles)?.colorHex !== shading?.colorHex) return false;
  const nb = scaleBorders(bordersFromXf(xf, styles), printScale);
  if (!nb) return true;
  if (nb.left || nb.right || nb.insideV || nb.diagonalUp || nb.diagonalDown) return false;
  return sameBorder(nb.top, borders?.top) && sameBorder(nb.bottom, borders?.bottom);
}

function sameBorder(a: Border | undefined, b: Border | undefined): boolean {
  if (a === undefined || b === undefined) return a === b;
  return a.style === b.style && a.width === b.width && a.colorHex === b.colorHex;
}

/**
 * The right rule a neighbour carries when that rule is the ONLY thing standing
 * between it and the overflowing text — in which case the span can simply adopt
 * it as its own right border and nothing is lost.
 *
 * {@link spanPreservesPaint} refuses any vertical rule, which is right for a
 * rule INSIDE the run (a span erases it) but wrong for the one that closes it:
 * the last cell's right edge is the boundary of the band the origin sits in,
 * and the span's own right border lands in exactly the same place. Refusing it
 * cut five labels short on every page of tdf171828.xlsx — "ohne Sondertilgung"
 * as "ohne Sondertil" — where the reference runs each of them to that very
 * edge.
 */
function absorbableRightRule(
  neighbour: WorksheetCell | undefined,
  styles: XlsxStyles,
  shading: CellShading | undefined,
  borders: CellBorders | undefined,
  printScale: number,
): Border | undefined {
  if (!neighbour || neighbour.styleIndex === undefined) return undefined;
  const xf = styles.cellXfs[neighbour.styleIndex];
  if (!xf) return undefined;
  if (shadingFromXf(xf, styles)?.colorHex !== shading?.colorHex) return undefined;
  const nb = scaleBorders(bordersFromXf(xf, styles), printScale);
  if (!nb?.right) return undefined;
  if (nb.left || nb.insideV || nb.diagonalUp || nb.diagonalDown) return undefined;
  if (!sameBorder(nb.top, borders?.top) || !sameBorder(nb.bottom, borders?.bottom)) {
    return undefined;
  }
  return nb.right;
}

// E-SHEET SV2 — a slicer panel projected as a styled mini-table emitted after the
// grid (like chart frames). A caption header spans the button columns; each item
// is a button cell — the slicer accent fill + white text when selected, a light
// band when not. The thin box + inside rules read as the slicer's button grid.
const SLICER_WIDTH_PT = 108; // ≈ 1.5in, Excel's default slicer width
const SLICER_ROW_PT = 16;
const SLICER_UNSELECTED_HEX = 'F2F2F2';

/**
 * Project a slicer panel (E-SHEET SV2) into a styled mini-{@link Table} emitted
 * after the grid: a caption header spanning the button columns, then one button
 * cell per item — the slicer accent fill + white text when selected, a light
 * band when not; the last row padded so every row keeps the column count.
 */
export function slicerTable(slicer: SheetSlicer): Table {
  const cols = Math.max(1, slicer.columnCount);
  const colWidthPt = SLICER_WIDTH_PT / cols;
  // A printed gridline is a light-grey hairline, not a rule. Left colourless it
  // painted BLACK at half a point, which is heavier than the cell borders the
  // sheet actually declares — on tdf100034.xlsx the thin bottom rules under its
  // total rows read as black against LibreOffice's grey grid and were swamped
  // by ours, five times the ink of the reference's gridline.
  const thin: Border = {
    style: 'single',
    width: eighthPtToPt(2),
    colorHex: PRINT_GRIDLINE_HEX,
  };
  const rowProps = { height: pt(SLICER_ROW_PT), heightRule: 'atLeast' as const, cantSplit: true };
  const rows: Array<TableRow> = [];

  // Caption header spanning all columns.
  rows.push({
    properties: rowProps,
    cells: [
      {
        properties: {
          ...(cols > 1 ? { colSpan: cols } : {}),
          ...(slicer.headerHex ? { shading: { colorHex: slicer.headerHex } } : {}),
        },
        content: [
          slicerParagraph(slicer.caption, {
            bold: true,
            ...(slicer.headerTextHex ? { colorHex: slicer.headerTextHex } : {}),
          }),
        ],
      },
    ],
  });

  // Button rows: items chunked across `cols` columns; the last row is padded with
  // empty cells so every row keeps the column count.
  for (let i = 0; i < slicer.items.length; i += cols) {
    const cells: Array<TableCell> = [];
    for (let c = 0; c < cols; c++) {
      const item = slicer.items[i + c];
      if (!item) {
        cells.push({ properties: {}, content: [slicerParagraph('', {})] });
        continue;
      }
      const fill = item.selected ? slicer.selectedHex : SLICER_UNSELECTED_HEX;
      const textHex = item.selected ? slicer.selectedTextHex : undefined;
      cells.push({
        properties: fill ? { shading: { colorHex: fill } } : {},
        content: [slicerParagraph(item.label, textHex ? { colorHex: textHex } : {})],
      });
    }
    rows.push({ properties: rowProps, cells });
  }

  return {
    properties: {
      borders: { top: thin, bottom: thin, left: thin, right: thin, insideH: thin, insideV: thin },
    },
    grid: Array.from({ length: cols }, () => pt(colWidthPt)),
    rows,
  };
}

function slicerParagraph(text: string, runProps: RunProperties): BodyElement {
  return {
    kind: 'paragraph',
    paragraph: {
      properties: {},
      runs: text.length > 0 ? [{ text, properties: runProps }] : [],
    },
  };
}
