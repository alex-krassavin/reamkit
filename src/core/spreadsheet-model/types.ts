// SpreadsheetML model (ECMA-376 Part 1 §18) — the format-neutral data shapes a
// worksheet and the workbook style table reduce to, the spreadsheet sibling of
// document-model. The xlsx parsers (src/excel) PRODUCE these; SheetDoc
// (core/ir/sheet) composes them; the print model projects them to a FlowDoc.
// Cells keep their RAW stored value + a style index — resolution (shared
// strings, number formats, the cascade) stays in the projection.

import type { SheetCellAnchor } from '@/core/ir/sheet';

/** ECMA-376 §18.3.1.4 — `<c t="...">` cell value type. */
export type CellType = 'n' | 's' | 'str' | 'b' | 'd' | 'e' | 'inlineStr';

/**
 * §18.3.1.40 `<f>` — the formula of a cell, whose value is its result. With
 * neither `text` nor `shared` the cell has one that is not spelled out: a data
 * table's, or one of an `.xls` whose tokens the reader has no words for.
 */
export interface CellFormula {
  /** The formula as the file has it, without the `=`. */
  readonly text?: string;
  /**
   * `t="shared"`, `si` — the number of a formula many cells share. The first of
   * them has its text, and the others move its references as far as they are away.
   */
  readonly shared?: number;
  /** The cells the results of an array formula fill, or those that share this one. */
  readonly range?: MergedRange;
  /**
   * An array formula whose results take as many cells as they need, as those of
   * Excel 365 do; it is not entered as an array (`cm`, [MS-XLSX] §2.6.217).
   */
  readonly spills?: true;
}

/** §18.3.1.4 `<c>` — one parsed cell: its position, type, raw value and style index. */
export interface WorksheetCell {
  readonly column: number;
  readonly row: number;
  readonly type: CellType;
  /** Raw stored value; renderer/converter looks up shared strings + formats. */
  readonly rawValue: string;
  /** For `inlineStr` the stored text lives in `<is><t>` rather than `<v>`. */
  readonly inlineText?: string;
  /** §18.4.4 `<is><r>` — its pieces, where they have fonts of their own; `inlineText` in all. */
  readonly inlineRuns?: ReadonlyArray<SheetRichRun>;
  /** Index into the workbook's `cellXfs` (`xl/styles.xml`). 0 means default style. */
  readonly styleIndex?: number;
  /**
   * §18.3.1.4 `vm` — 1-based index into `xl/metadata.xml`'s `<valueMetadata>`.
   * A cell whose value is a rich value stores a legacy error in `<v>` for
   * readers that predate the feature, and points here for the real one.
   */
  readonly valueMetadataIndex?: number;
  /**
   * A formula (`<f>`) the file states no value of: Excel works it out as it opens
   * the workbook, and until then no one knows what the cell holds.
   */
  readonly uncalculated?: true;
  /** The formula that `rawValue` is the result of. */
  readonly formula?: CellFormula;
}

/** §18.3.1.13 `<col>` — a width (in character units) for the column span `min..max`. */
export interface ColumnWidth {
  readonly min: number; // 1-indexed in OOXML, kept as-is here
  readonly max: number;
  readonly widthChars: number;
  /** §18.3.1.13 `hidden` — Excel and LibreOffice print neither the column nor its cells. */
  readonly hidden?: boolean;
}

/**
 * §18.3.1.13 `<col style>` / §18.3.1.73 `<row s customFormat>` — the style a
 * cell takes when the file gives it none of its own.
 *
 * A spreadsheet formats whole columns and whole rows without writing a `<c>`
 * for each one: 51710.xlsx paints its column A grey with a single `<col
 * min="1" max="1" style="1"/>`, and 588 of its rows carry no A cell at all.
 * The band is on the page in Excel and in LibreOffice, so the default has to
 * reach the paint even where there is nothing to paint it on.
 */
export interface ColumnStyle {
  readonly min: number; // 1-indexed, as OOXML writes it
  readonly max: number;
  readonly styleIndex: number;
}

/** §18.3.1.73 — the style a row hands to its unwritten cells. */
export interface RowStyle {
  readonly row: number; // 0-indexed
  readonly styleIndex: number;
}

/** §18.3.1.55 `<mergeCell>` — a merged cell rectangle (0-indexed, inclusive bounds). */
export interface MergedRange {
  readonly startColumn: number;
  readonly startRow: number;
  readonly endColumn: number;
  readonly endRow: number;
}

/**
 * ECMA-376 Part 1 §18.3.1.73 — `<row ht="...">`. The `ht` attribute is measured
 * in points (not twips); `customHeight="1"` means the user pinned the height
 * explicitly. Without `customHeight`, the height is content-driven.
 */
export interface RowHeight {
  readonly row: number; // 0-indexed
  readonly heightPt: number;
  readonly customHeight: boolean;
  /** §18.3.1.73 `hidden` — the row is not printed at all. */
  readonly hidden?: boolean;
}

/**
 * ECMA-376 Part 1 §18.3.1.73 `<row outlineLevel collapsed>` — a row in a group that a
 * window can fold away, or the one that sums a folded group up.
 */
export interface RowOutline {
  readonly row: number; // 0-indexed
  /** How many groups it is in, one inside another: 0 to 7. */
  readonly level: number;
  /** The group next to it is folded. */
  readonly collapsed?: true;
}

/** §18.3.1.13 `<col outlineLevel collapsed>` — the same of columns. */
export interface ColumnOutline {
  readonly min: number; // 1-indexed, as OOXML writes it
  readonly max: number;
  readonly level: number;
  readonly collapsed?: true;
}

/** ECMA-376 Part 1 §18.3.1.62 — `<pageMargins>`. All attributes are in inches. */
export interface XlsxPageMargins {
  readonly leftInches: number;
  readonly rightInches: number;
  readonly topInches: number;
  readonly bottomInches: number;
  readonly headerInches?: number;
  readonly footerInches?: number;
}

/**
 * ECMA-376 Part 1 §18.3.1.63 — `<pageSetup>`. `paperSize` is a numeric id from
 * the printer paper size enumeration (1=Letter, 9=A4, ...). `orientation`
 * values: `'default'` (effectively portrait), `'portrait'`, `'landscape'`.
 * `fitToWidth`/`fitToHeight` only take effect when `<pageSetUpPr fitToPage="1">`.
 */
export interface XlsxPageSetup {
  readonly paperSize?: number;
  readonly orientation?: 'portrait' | 'landscape' | 'default';
  /** Print scaling percentage (10..400); default 100. */
  readonly scale?: number;
  /** Number of pages wide to fit to (0 ⇒ use `scale`); default 1. */
  readonly fitToWidth?: number;
  /** Number of pages tall to fit to; default 1. */
  readonly fitToHeight?: number;
  /**
   * `r:id` of the sheet's `printerSettings` part. When `paperSize` is absent the
   * paper is whatever that part's DEVMODE says, which is how Excel records the
   * choice made in the print dialog rather than in the sheet.
   */
  readonly printerSettingsRelId?: string;
  /**
   * §18.3.1.63 `cellComments` — where the sheet's notes are printed:
   * `none` (the default) prints none of them, `asDisplayed` prints them where
   * they float, `atEnd` gathers them after the grid.
   */
  readonly cellComments?: 'none' | 'asDisplayed' | 'atEnd';
}

/**
 * ECMA-376 Part 1 §18.3.1.70 — `<printOptions>`. Controls what is rendered when
 * the sheet is printed. `gridLines` defaults to false (Excel/Calc do NOT print
 * cell gridlines unless explicitly enabled), so a faithful print model draws
 * only the borders that come from cell styles.
 */
export interface XlsxPrintOptions {
  readonly gridLines?: boolean;
  /**
   * §18.3.1.70 `headings` — print the column letters across the top and the row
   * numbers down the left, the way the sheet looks on screen. Off by default.
   */
  readonly headings?: boolean;
  readonly horizontalCentered?: boolean;
  readonly verticalCentered?: boolean;
}

/**
 * §18.3.1.99 `<worksheet>` — one parsed worksheet: the cell grid plus its
 * per-sheet geometry and overlays. The pure-XML parser fills the raw fields; the
 * reader fills the resolved ones (`tables`, `pivotTables`, …).
 */
export interface ParsedWorksheet {
  readonly cells: ReadonlyArray<WorksheetCell>;
  readonly maxRow: number;
  readonly maxColumn: number;
  readonly columns: ReadonlyArray<ColumnWidth>;
  readonly merges: ReadonlyArray<MergedRange>;
  readonly rowHeights: ReadonlyArray<RowHeight>;
  /** What the sheet is protected against. */
  readonly protection?: SheetProtection;
  /** What of it can be edited all the same. */
  readonly protectedRanges?: ReadonlyArray<ProtectedRange>;
  /** §18.3.1.13 `<col style>` — the default style of a whole column span. */
  readonly columnStyles?: ReadonlyArray<ColumnStyle>;
  /** §18.3.1.73 `<row s customFormat="1">` — the default style of a whole row. */
  readonly rowStyles?: ReadonlyArray<RowStyle>;
  /**
   * ECMA-376 §18.3.1.81 `<sheetFormatPr defaultRowHeight>` — the height, in
   * points, of every row that carries no `ht` of its own. A row in a
   * spreadsheet always has a definite height; it is not decided by whatever
   * leading the text happens to want. Absent ⇒ Excel's 15pt (its default theme
   * font, Calibri 11).
   */
  readonly defaultRowHeightPt?: number;
  /** §18.3.1.81 `<sheetFormatPr customHeight>` — that height was set by hand, or is not the default font's own. */
  readonly defaultRowHeightCustom?: true;
  /**
   * §18.3.1.81 `<sheetFormatPr defaultColWidth>` — the width, in characters, of
   * every column no `<col>` covers. Absent ⇒ derived from
   * {@link ParsedWorksheet.baseColWidthChars}, else Excel's 8.43.
   */
  readonly defaultColWidthChars?: number;
  /**
   * §18.3.1.81 `<sheetFormatPr baseColWidth>` — the character width the default
   * column is computed FROM when `defaultColWidth` is absent. Excel's own
   * default is 8; a sheet that says 10 wants every unlisted column that much
   * wider, and ignoring it makes the whole grid narrow.
   */
  readonly baseColWidthChars?: number;
  readonly pageMargins?: XlsxPageMargins;
  readonly pageSetup?: XlsxPageSetup;
  /**
   * ECMA-376 §18.3.1.65 — `<sheetPr><pageSetUpPr fitToPage="1"/>`. When set, the
   * pageSetup `fitToWidth`/`fitToHeight` (not `scale`) drive print scaling.
   */
  readonly fitToPage?: boolean;
  readonly printOptions?: XlsxPrintOptions;
  /**
   * ECMA-376 §18.3.1.74/§18.3.1.14 — manual `<rowBreaks>`/`<colBreaks>`. Each
   * stored value is the `<brk id="...">` following the break (kept verbatim).
   */
  readonly rowBreaks?: ReadonlyArray<number>;
  readonly colBreaks?: ReadonlyArray<number>;
  /** §18.3.1.36 `<drawing r:id>` — the sheet's drawing part (charts/shapes). */
  readonly drawingRelId?: string;
  /**
   * §18.3.1.99 — the sheet is a `<chartsheet>`: nothing but a chart, which
   * prints filling the page, and on a landscape one unless the sheet says
   * otherwise.
   */
  readonly chartSheet?: boolean;
  /**
   * §18.3.1.36 `<legacyDrawing r:id>` — the relationship to the sheet's VML
   * drawing part. A form control put on the sheet by Excel's Forms toolbar is
   * declared there and nowhere else.
   */
  readonly legacyDrawingRelId?: string;
  /** §18.3.1.18 `<conditionalFormatting>` — value-driven cell formats (E-SHEET SC1). */
  readonly conditionalFormats?: ReadonlyArray<ConditionalFormat>;
  /**
   * §18.3.1.32 `<dataValidations>` — per-range input constraints (E-SHEET SV1). A
   * `list` validation paints an in-cell dropdown affordance; all types round-trip.
   */
  readonly dataValidations?: ReadonlyArray<DataValidation>;
  /**
   * [MS-XLSX] §2.6.9 `<x14:dataValidations>` — the constraints Office 2010 keeps
   * apart, in the worksheet's `<extLst>`: those whose formulas read another sheet.
   */
  readonly extendedValidations?: ReadonlyArray<DataValidation>;
  /**
   * §18.3.1.47 `<hyperlinks>` — raw cell hyperlinks (E-SHEET W3). The reader
   * resolves each `relId` to an external URL; render-only (not written back).
   */
  readonly hyperlinks?: ReadonlyArray<HyperlinkRef>;
  /**
   * §18.3.1.46 `<headerFooter>` — sheet header/footer format strings (E-SHEET W4).
   * The projection expands the `&`-codes into header/footer bands; render-only.
   */
  readonly headerFooter?: HeaderFooter;
  /**
   * Form controls declared on the sheet (E-SHEET W8) — raw `{name, relId}`; the
   * reader resolves each `relId` to its ctrlProp (type + state). Render-only.
   */
  readonly formControls?: ReadonlyArray<FormControlRef>;
  /**
   * §18.3.* `<oleObjects>` — embedded OLE / ActiveX controls (E-SHEET W10); the
   * reader resolves each `relId` to its activeX part (type + visible state from
   * the property bag). Render-only.
   */
  readonly oleObjects?: ReadonlyArray<OleObjectRef>;
  /** x14 extension `<sparklineGroups>` in `extLst` — per-cell mini charts (E-SHEET SC2). */
  readonly sparklines?: ReadonlyArray<ParsedSparkline>;
  /**
   * §18.3.1.95 `<tableParts>` — relationship ids of the sheet's table parts. The
   * pure-XML parser only lists the ids; the reader resolves them (E-SHEET SC3).
   */
  readonly tablePartRelIds?: ReadonlyArray<string>;
  /** Resolved table parts (banded styles, header rows) — filled by the reader. */
  readonly tables?: ReadonlyArray<ExcelTable>;
  /**
   * Resolved pivot tables (E-PIVOT) — discovered via the sheet's `pivotTable`
   * relationships (no element in the sheet XML), resolved by the reader.
   */
  readonly pivotTables?: ReadonlyArray<PivotTable>;
  /**
   * ECMA-376 §18.3.1.66 `<sheetView><pane state="frozen">` — frozen rows/columns.
   * A VIEW setting with NO effect on print/PDF (printed repeats are
   * Print_Titles); carried for round-trip fidelity and HTML sticky panes
   * (E-SHEET SE2/SE3).
   */
  readonly pane?: SheetPane;
  /**
   * ECMA-376 §18.3.1.87 `<sheetView showGridLines>` — whether the sheet's
   * window draws the cell gridlines. A VIEW setting, like the pane: what
   * prints is `<printOptions gridLines>`. Carried for a screen projection and
   * the round trip; absent ⇒ shown, the default.
   */
  readonly showGridLines?: boolean;
  /**
   * §18.3.1.87 `<sheetView showZeros>` — whether a cell whose value is nought shows it, in the
   * sheet's window and in Excel on paper; absent ⇒ shown, the default.
   */
  readonly showZeros?: boolean;
  /**
   * ECMA-376 §18.3.1.87 `<sheetView rightToLeft>` — the sheet reads from the
   * right: column A stands at the right edge and the columns run leftward,
   * and each cell's left and right borders cross over with it. What a cell's
   * text does is unchanged — it keeps the side its alignment names. Unlike
   * the pane and the gridlines this one prints: Excel puts the sheet on the
   * paper the way the window shows it. Absent ⇒ left to right.
   */
  readonly rightToLeft?: boolean;
  /** §18.3.1.87 `<sheetView zoomScale>` in percent, for a window that shows the sheet at another size than its own. */
  readonly zoomPercent?: number;
  /** §18.3.1.93 `<tabColor>` — the colour of the sheet's tab, 6-hex. */
  readonly tabColor?: string;
  /** The rows that stand in groups, in their order. */
  readonly rowOutlines?: ReadonlyArray<RowOutline>;
  /** The columns that do. */
  readonly columnOutlines?: ReadonlyArray<ColumnOutline>;
  /** §18.3.1.61 `<outlinePr summaryBelow="0">` — what sums a group of rows up stands above it. */
  readonly summaryAbove?: true;
  /** `<outlinePr summaryRight="0">` — what sums a group of columns up stands to its left. */
  readonly summaryLeft?: true;
}

/**
 * A frozen pane: the count of leading rows / columns frozen in the worksheet
 * view. Derived from `<pane ySplit="rows" xSplit="cols" state="frozen">` — a
 * plain "split" pane (a resizable divider, no freeze) is not captured.
 */
export interface SheetPane {
  readonly frozenRows: number;
  readonly frozenCols: number;
}

/**
 * §18.18.77 ST_TableStyleType — the regions of a table a table style formats,
 * in the order they apply (§18.8.41): a later region's format wins where both
 * say something.
 */
export type TableStyleElementType =
  | 'wholeTable'
  | 'firstColumnStripe'
  | 'secondColumnStripe'
  | 'firstRowStripe'
  | 'secondRowStripe'
  | 'lastColumn'
  | 'firstColumn'
  | 'headerRow'
  | 'totalRow'
  | 'firstHeaderCell'
  | 'lastHeaderCell'
  | 'firstTotalCell'
  | 'lastTotalCell';

/** §18.8.40 — one region's format in a table style: its dxf, and a stripe's band size. */
export interface TableStyleRegion {
  readonly dxf: Dxf;
  /** §18.8.41 `size` — rows (or columns) in one band of a stripe; default 1. */
  readonly size?: number;
}

/** §18.8.40 — a table style, region by region, its colours resolved. */
export type TableStyleFormat = Partial<Record<TableStyleElementType, TableStyleRegion>>;

/** §18.8.40 `<tableStyle>` — a style a workbook defines itself: each region's dxf. */
export interface XlsxTableStyle {
  readonly elements: ReadonlyArray<{
    readonly type: TableStyleElementType;
    readonly dxfId: number;
    readonly size?: number;
  }>;
}

/**
 * ECMA-376 §18.5.1.2 `<table>` — a structured table over a cell range with a
 * banded style. The raw parse carries the range, header rows and style flags;
 * the reader resolves the named style to header / band fill colours against the
 * workbook theme (E-SHEET SC3).
 */
export interface ExcelTable {
  readonly ref: MergedRange;
  readonly name?: string;
  readonly styleName?: string;
  readonly headerRowCount: number;
  /** §18.5.1.2 `totalsRowCount` — the totals rows at the foot of the table (default 0). */
  readonly totalsRowCount?: number;
  /**
   * §18.5.1.3 `<tableColumn name>` — the columns' names, left to right: what a
   * structured reference (`tblIncome[Amount]`) names a column by.
   */
  readonly columns?: ReadonlyArray<string>;
  readonly showRowStripes: boolean;
  readonly showColumnStripes: boolean;
  readonly showFirstColumn: boolean;
  readonly showLastColumn: boolean;
  readonly autoFilter: boolean;
  /**
   * Resolved fills + header text colour (6-hex) — the reader derives these from
   * the named style + workbook theme (E-SHEET SC3).
   */
  readonly headerHex?: string;
  readonly bandHex?: string;
  readonly headerTextHex?: string;
  /**
   * §18.8.40 — the style the table names, region by region: one Excel builds
   * in (TableStyleMedium2) or one the workbook defines, its colours resolved
   * against the workbook's theme.
   */
  readonly style?: TableStyleFormat;
}

/**
 * ECMA-376 §18.10.1.73 `<pivotTableDefinition>` — a pivot table. Its OUTPUT
 * cells are already cached in the worksheet, so they render as a normal grid;
 * this carries the pivot's location and named style so the reader can band the
 * region in the pivot's own palette (E-PIVOT). The structural model (row/column
 * fields, subtotals, collapse state) is later work — only location + style here.
 */
export interface PivotTable {
  readonly ref: MergedRange; // <location ref>
  readonly name?: string;
  readonly styleName?: string; // <pivotTableStyleInfo name>, e.g. PivotStyleDark1
  readonly firstHeaderRow: number; // header rows from the range top (default 1)
  readonly firstDataRow: number; // first data row, offset from the range top
  readonly firstDataCol: number; // first data column, offset from the range left
  readonly showRowStripes: boolean;
  readonly showColStripes: boolean;
  /**
   * §18.10.1.74 `<rowItems>`/`<colItems>` item type per data row / column (in
   * order): `'grand'` (grand total), a subtotal-function name (subtotal), or
   * undefined (a plain data line). The i-th entry maps to data row/column
   * `firstDataRow/Col + i` (E-PIVOT PV3/PV4).
   */
  readonly rowItemTypes?: ReadonlyArray<string | undefined>;
  readonly colItemTypes?: ReadonlyArray<string | undefined>;
  /**
   * Resolved fills + header text colour (6-hex) — derived from the named pivot
   * style + workbook theme by the reader (E-PIVOT PV2).
   */
  readonly headerHex?: string;
  readonly bandHex?: string;
  readonly headerTextHex?: string;
}

/** The sparkline group type (ECMA-376 Part 4, x14): line / column / win-loss. */
export type SparklineKind = 'line' | 'column' | 'winLoss';

/**
 * ECMA-376 Part 4 (x14 extension) — a sparkline: a mini chart drawn inside a
 * single host cell (`sqref`) from a data range (`dataRange`, an A1 area possibly
 * sheet-qualified). The group's `kind` maps to line / column / win-loss.
 */
export interface ParsedSparkline {
  readonly kind: SparklineKind;
  readonly dataRange: string;
  readonly sqref: string;
  readonly colorHex?: string;
}

// ECMA-376 Part 1 §18.8 — the workbook style table (xl/styles.xml). Cells
// reference a cellXf by index; fonts/fills/borders/numFmts are looked up from
// it when the cell's properties are resolved.

/** §18.18.82 ST_UnderlineValues, but for none and for the plain line under the letters. */
export type SheetUnderlineStyle = 'double' | 'singleAccounting' | 'doubleAccounting';

/** §18.8.22 `<font>` — one font record in the workbook style table. */
export interface XlsxFont {
  readonly sizePt?: number;
  readonly bold?: boolean;
  readonly italic?: boolean;
  readonly underline?: boolean;
  /** Which line it is, where `underline` is not the plain one. */
  readonly underlineStyle?: SheetUnderlineStyle;
  /** §18.8.37 `<strike/>` — the font is struck through. */
  readonly strike?: boolean;
  /** §18.4.14 `<vertAlign>` — the font's letters are small, above the line or below it. */
  readonly vertAlign?: 'superscript' | 'subscript';
  readonly colorHex?: string;
  /**
   * §18.8.3 — how the `<color>` names the colour, not what it comes to:
   * `theme:1:0`, `rgb:FF000000`, `indexed:8`, `auto`; undefined for a font with
   * no `<color>`. Excel lets a table style colour a cell's text only where the
   * cell names its colour as the Normal style does — `theme="1"` black takes
   * the style's white, `rgb="FF000000"` black keeps its own.
   */
  readonly colorRef?: string;
  readonly name?: string;
  /**
   * §18.8.35 `<scheme>` — the theme font this font stands for, whatever its
   * `name` says. Excel draws such a font in the theme's: a workbook without a
   * theme part writes Calibri this way and is set in Office 2023's Aptos Narrow.
   */
  readonly scheme?: 'major' | 'minor';
  /**
   * §18.4.1 `<charset>` — the Windows character set the font is for: 128
   * Shift-JIS, 129 Hangul, 134 GB 2312, 136 Big5. A workbook states no
   * language anywhere else, and this is what says which drawing of an
   * ideograph its cells are in (see `langOfCharset`).
   */
  readonly charset?: number;
  /** §18.8.18 `<family>` — the kind of face: 1 with serifs, 2 without, 3 of one width. */
  readonly family?: number;
}

/** §18.8.20 `<fill>` — one fill record: pattern type plus foreground/background colours. */
export interface XlsxFill {
  readonly patternType?: string;
  readonly fgColorHex?: string;
  readonly bgColorHex?: string;
}

/** §18.18.3 ST_BorderStyle — a cell border-edge line style. */
export type XlsxBorderStyleName =
  | 'none'
  | 'thin'
  | 'medium'
  | 'thick'
  | 'hair'
  | 'dashed'
  | 'dotted'
  | 'double'
  | 'mediumDashed'
  | 'dashDot'
  | 'mediumDashDot'
  | 'dashDotDot'
  | 'mediumDashDotDot'
  | 'slantDashDot';

/** One border edge: its {@link XlsxBorderStyleName} and colour. */
export interface XlsxBorderEdge {
  readonly style?: XlsxBorderStyleName;
  readonly colorHex?: string;
}

/** §18.8.4 `<border>` — a cell's four edges plus the diagonal stroke. */
export interface XlsxBorder {
  readonly top?: XlsxBorderEdge;
  readonly right?: XlsxBorderEdge;
  readonly bottom?: XlsxBorderEdge;
  readonly left?: XlsxBorderEdge;
  /**
   * §18.8.4 `<diagonal>` — the diagonal stroke; `@diagonalUp` (bottom-left →
   * top-right) and/or `@diagonalDown` (top-left → bottom-right) select which
   * corners it spans (W6).
   */
  readonly diagonal?: XlsxBorderEdge;
  readonly diagonalUp?: boolean;
  readonly diagonalDown?: boolean;
  /**
   * §18.8.4 `<vertical>`/`<horizontal>` — the lines BETWEEN the cells of a range
   * a differential format covers: a table style's rules between its columns
   * and between its rows. A cell's own border has no use for them.
   */
  readonly vertical?: XlsxBorderEdge;
  readonly horizontal?: XlsxBorderEdge;
}

/** §18.18.40 ST_HorizontalAlignment — `<alignment horizontal>`. */
export type XlsxHorizontalAlign =
  | 'left'
  | 'center'
  | 'right'
  | 'fill'
  | 'justify'
  | 'centerContinuous'
  | 'distributed';

/** §18.18.88 ST_VerticalAlignment — `<alignment vertical>`. */
export type XlsxVerticalAlign = 'top' | 'center' | 'bottom' | 'justify' | 'distributed';

/** §18.8.1 `<alignment>` — a cell's text alignment, wrapping, indent and rotation. */
export interface XlsxCellAlignment {
  readonly horizontal?: XlsxHorizontalAlign;
  readonly vertical?: XlsxVerticalAlign;
  readonly wrapText?: boolean;
  /** §18.8.1 — left indent in "indent levels" (each ≈ 3 character widths) (W6). */
  readonly indent?: number;
  /**
   * §18.8.1 `textRotation` — degrees counter-clockwise (0–90), 91–180 clockwise
   * as (value − 90), and 255 = stacked vertical text (W6).
   */
  readonly textRotation?: number;
  /** §18.8.1 `shrinkToFit` — scale the text down so it fits the cell on one line (W6). */
  readonly shrinkToFit?: boolean;
  /**
   * §18.8.1 `readingOrder` — `1` left to right, `2` right to left. Absent (or
   * `0`) is "context": the direction of the text's first strong character,
   * which is also what a General cell aligns its text by.
   */
  readonly readingOrder?: 'ltr' | 'rtl';
}

/**
 * §18.8.45 `<xf>` — one cell format record: indices into the font/fill/border/
 * numFmt tables, the `apply*` flags, and direct alignment.
 */
export interface XlsxCellXf {
  readonly numFmtId: number;
  readonly fontId: number;
  readonly fillId: number;
  readonly borderId: number;
  readonly applyNumberFormat?: boolean;
  readonly applyFont?: boolean;
  readonly applyFill?: boolean;
  readonly applyBorder?: boolean;
  readonly applyAlignment?: boolean;
  readonly alignment?: XlsxCellAlignment;
  readonly applyProtection?: boolean;
  /**
   * §18.8.33 — what a protected sheet does with the cell where that is not the usual,
   * which is to lock it and to show its formula.
   */
  readonly protection?: { readonly locked?: false; readonly hidden?: true };
  /** Which of {@link XlsxStyles.cellStyles} the cell is in; absent for Normal. */
  readonly cellStyle?: number;
}

/**
 * §18.8.7 `<cellStyle>` — a style of cells that has a name, and the format it stands for.
 * A cell in it has a whole format of its own beside, which is what it looks like.
 */
export interface XlsxCellStyle {
  readonly name: string;
  /** §18.8.9 — the format; an `apply…` of false names a part the style leaves alone. */
  readonly xf: XlsxCellXf;
  /** Which of Excel's own it is: 0 is Normal, 3 Comma. */
  readonly builtinId?: number;
  /** The depth of an outline's row or column (built-in 1 and 2), from 0. */
  readonly outlineLevel?: number;
  /** Excel does not list it. */
  readonly hidden?: true;
  /** One of Excel's own that somebody changed. */
  readonly customBuiltin?: true;
}

/**
 * What the password that takes a protection away is checked against, as the file has it.
 * The password itself is in no file, and nothing here works it out.
 */
export interface PasswordHash {
  /** The sixteen bits of Excel 2010 and before, in hexadecimal digits. */
  readonly verifier?: string;
  /** …and the characters the password was in when a workbook's was made. */
  readonly characterSet?: string;
  /** …and of Excel 2013 on: the name of the hash, the hash, its salt, how often it ran. */
  readonly algorithm?: string;
  readonly hash?: string;
  readonly salt?: string;
  readonly spinCount?: number;
}

/** What a protected sheet can still allow its readers to do. */
export type SheetAction =
  | 'selectLockedCells'
  | 'selectUnlockedCells'
  | 'formatCells'
  | 'formatColumns'
  | 'formatRows'
  | 'insertColumns'
  | 'insertRows'
  | 'insertHyperlinks'
  | 'deleteColumns'
  | 'deleteRows'
  | 'sort'
  | 'autoFilter'
  | 'pivotTables';

/** §18.3.1.85 `<sheetProtection>` — what a sheet is protected against. */
export interface SheetProtection {
  /** Whether it is protected now; one that is not can still say what it would allow. */
  readonly on: boolean;
  /** Whether its pictures, shapes and charts are locked with it. */
  readonly objects: boolean;
  /** …and its scenarios. */
  readonly scenarios: boolean;
  /** What it allows all the same. */
  readonly allows: ReadonlyArray<SheetAction>;
  readonly password?: PasswordHash;
}

/** §18.3.1.71 `<protectedRange>` — cells of a protected sheet that can be edited. */
export interface ProtectedRange {
  readonly name: string;
  /** Where they are (`A1:B2`). */
  readonly places: ReadonlyArray<string>;
  /** The password that opens them; without it anybody can edit them. */
  readonly password?: PasswordHash;
  /** Who can without the password, as the system describes them (`securityDescriptor`). */
  readonly users?: ReadonlyArray<string>;
}

/** §18.2.29 `<workbookProtection>` — what a workbook is protected against. */
export interface WorkbookProtection {
  /** Its sheets cannot be added, moved, renamed, hidden or taken away. */
  readonly structure: boolean;
  /** Its windows cannot be moved. */
  readonly windows: boolean;
  readonly password?: PasswordHash;
}

/**
 * ECMA-376 Part 1 §18.8 — the workbook style table (`xl/styles.xml`): the
 * number-format, font, fill, border and cell-format tables a cell's
 * `styleIndex` resolves against, plus the differential formats.
 */
export interface XlsxStyles {
  readonly numFmts: ReadonlyMap<number, string>;
  readonly fonts: ReadonlyArray<XlsxFont>;
  readonly fills: ReadonlyArray<XlsxFill>;
  readonly borders: ReadonlyArray<XlsxBorder>;
  readonly cellXfs: ReadonlyArray<XlsxCellXf>;
  /** §18.8.8 `<cellStyles>` — the styles that have names, Normal among them. */
  readonly cellStyles?: ReadonlyArray<XlsxCellStyle>;
  /**
   * §18.8.10 `<dxfs>` — differential formats referenced by conditional-format
   * rules (E-SHEET SC1); only the properties a dxf sets override the base.
   */
  readonly dxfs?: ReadonlyArray<Dxf>;
  /**
   * §18.8.42 `<tableStyles>` — the table styles the workbook defines itself,
   * by name; their regions point into {@link XlsxStyles.dxfs}.
   */
  readonly tableStyles?: ReadonlyMap<string, XlsxTableStyle>;
  /**
   * §18.8.27 `<indexedColors>` — the colours that go by numbers, 6-hex, where the
   * workbook has its own in place of Excel's.
   */
  readonly palette?: ReadonlyArray<string>;
}

/** §18.8.14 `<dxf>` — a differential (override) format a `cfRule` applies on match. */
export interface Dxf {
  readonly font?: XlsxFont;
  readonly fill?: XlsxFill;
  /**
   * §18.8.9 `<border>` inside a dxf — a rule may format a cell with nothing but
   * an edge, and half the differential formats in a real workbook do exactly
   * that (a rule under every year boundary, a box around a total).
   */
  readonly border?: XlsxBorder;
  /**
   * §18.8.9 `<numFmt formatCode>` — a rule may change how the VALUE reads, not
   * just how the cell looks: two decimals where a threshold is crossed. Every
   * dxf in new_cond_format_test.xlsx is one of these and nothing else.
   */
  readonly numberFormat?: string;
}

/**
 * ECMA-376 Part 1 §18.2.5 — `<definedName>`. A workbook-scoped (or sheet-scoped,
 * via `localSheetId`) named range. Print areas and print titles ride these under
 * the reserved names `_xlnm.Print_Area` / `_xlnm.Print_Titles`.
 */
export interface DefinedName {
  readonly name: string;
  readonly localSheetId?: number;
  readonly value: string;
  /** §18.2.5 `hidden` — kept out of Excel's list of names, as the range of a filter is. */
  readonly hidden?: true;
  /** §18.2.5 `comment` — what its author says of it, which Excel's list of names shows. */
  readonly comment?: string;
}

// ECMA-376 Part 1 §18.3.1 — conditional formatting (E-SHEET SC1). A
// <conditionalFormatting sqref="…"> owns one or more <cfRule>s evaluated per
// cell in its range(s); the highest-priority matching rule wins.

/** §18.18.15 ST_CfvoType — comparison operator for a `cellIs` rule. */
export type CfOperator =
  | 'lessThan'
  | 'lessThanOrEqual'
  | 'equal'
  | 'notEqual'
  | 'greaterThanOrEqual'
  | 'greaterThan'
  | 'between'
  | 'notBetween';

/** What the rules that a cell matches or does not have in common: what a match does (§18.3.1.10). */
export interface CfRuleWithFormat {
  readonly priority: number;
  /**
   * The format a match takes, by its number in the workbook's table. A rule may
   * have none, here or in {@link dxf}: with {@link stopIfTrue} it keeps the
   * rules after it from a cell and leaves the cell as it is.
   */
  readonly dxfId?: number;
  /**
   * The format itself, when the rule carries it instead of pointing at the
   * workbook's table, as the 2009 extension does (`<x14:cfRule><x14:dxf>`).
   * Takes precedence when present.
   */
  readonly dxf?: Dxf;
  /** A cell that matches is not asked about the rules after this one. LibreOffice asks them all. */
  readonly stopIfTrue?: true;
}

/**
 * §18.3.1.10 `<cfRule type="cellIs">` — compares each cell to one constant (or
 * two, for between/notBetween); a match applies the differential format `dxfId`.
 */
export interface CfRuleCellIs extends CfRuleWithFormat {
  readonly type: 'cellIs';
  readonly operator: CfOperator;
  readonly formulas: ReadonlyArray<string>;
}

/**
 * §18.3.1.11 ST_CfvoType — how a `<cfvo>` stop's threshold is derived.
 * `min`/`max` take the range's extent; `num`/`formula` a literal;
 * `percent`/`percentile` position within the value distribution. The `autoMin`
 * and `autoMax` of a data bar are Office 2010's ([MS-XLSX] ST_CfvoType): the
 * extent again, but never short of zero, so a bar starts at zero where all the
 * values are above it.
 */
export type CfvoType =
  | 'num'
  | 'percent'
  | 'max'
  | 'min'
  | 'percentile'
  | 'formula'
  | 'autoMin'
  | 'autoMax';

/**
 * §18.3.1.11 `<cfvo>` — one stop of a colorScale (or dataBar/iconSet). `val`
 * carries the number/percent/formula text; absent for `min`/`max`.
 */
export interface Cfvo {
  readonly type: CfvoType;
  readonly val?: string;
  /**
   * §18.3.1.11 `gte` — false where a value that EQUALS the threshold of an icon
   * does not reach it yet. Icon sets alone have it.
   */
  readonly gte?: false;
}

/**
 * §18.3.1.16 `<cfRule type="colorScale">` — a 2- or 3-stop gradient. Each cfvo
 * pairs with a colour; a cell's value, positioned between the bracketing stops,
 * interpolates (in RGB) to a solid fill. Unlike `cellIs` it needs the range's
 * value extent, so it resolves against every covered cell, not one constant.
 */
export interface CfRuleColorScale {
  readonly type: 'colorScale';
  readonly priority: number;
  readonly cfvos: ReadonlyArray<Cfvo>;
  readonly colorsHex: ReadonlyArray<string>;
}

/**
 * §18.3.1.28 `<cfRule type="dataBar">` — an in-cell bar whose length encodes the
 * cell value within the range's extent. Two cfvo stops (lower/upper) bound the
 * scale; `colorHex` fills the bar. `minLength`/`maxLength` clamp the bar as a
 * percent (0..100) of the cell width (ECMA defaults 10/90; we default 0/100 —
 * modern solid bars span the full cell).
 */
export interface CfRuleDataBar {
  readonly type: 'dataBar';
  readonly priority: number;
  readonly cfvos: ReadonlyArray<Cfvo>;
  readonly colorHex: string;
  readonly minLength?: number;
  readonly maxLength?: number;
  /**
   * §18.3.1.28 `showValue` — false means the cell shows the BAR ONLY, with its
   * number hidden. Excel's "Show Bar Only" checkbox; a dashboard uses it so the
   * figure does not sit on top of its own gauge.
   */
  readonly showValue?: boolean;
  /**
   * The 2009 extension's `<x14:dataBar gradient>` — false paints the bar in
   * one solid colour, where Excel's default fades it from the axis.
   */
  readonly gradient?: boolean;
  /**
   * Where the bars of Office 2010 begin ([MS-XLSX] ST_DataBarAxisPosition):
   * `automatic` puts the axis at zero, between the bars below it and the bars
   * above, and `middle` in the middle of the cell. Absent there is none, as in
   * Office 2007: every bar begins at the start of the cell.
   */
  readonly axis?: 'automatic' | 'middle';
  /** The line drawn at the axis; absent is black. */
  readonly axisColorHex?: string;
  /** The bars of values below zero; absent they are of the bar's own colour. */
  readonly negativeColorHex?: string;
  /** The line round a bar; absent there is none. */
  readonly borderColorHex?: string;
  /** The line round the bar of a value below zero; absent it is {@link borderColorHex}. */
  readonly negativeBorderColorHex?: string;
  /**
   * The side the bars begin at, where the rule states one ([MS-XLSX]
   * ST_DataBarDirection); absent it is the side the sheet begins at.
   */
  readonly direction?: 'leftToRight' | 'rightToLeft';
}

/** An icon a rule picks by itself: the set it is of, and which of its icons, the lowest first. */
export interface CfIcon {
  readonly iconSet: string;
  readonly iconId: number;
}

/**
 * §18.3.1.49 `<cfRule type="iconSet">` — picks one glyph per cell from a named
 * icon family (3/4/5 icons) by the value's bucket among the cfvo thresholds.
 * `reverse` flips the icon order (highest value → first icon).
 */
export interface CfRuleIconSet {
  readonly type: 'iconSet';
  readonly priority: number;
  readonly iconSet: string;
  readonly cfvos: ReadonlyArray<Cfvo>;
  readonly reverse?: boolean;
  /**
   * The icons picked one by one out of several sets (Office 2010, `custom`), one
   * for each threshold, the lowest first; `NoIcons` leaves a value without one.
   */
  readonly icons?: ReadonlyArray<CfIcon>;
  /**
   * §18.3.1.49 `showValue` — false means the cell shows its ICON ONLY, as a
   * status column of ticks and crosses does: the figure is what the icon
   * already says.
   */
  readonly showValue?: boolean;
}

/**
 * §18.3.1.10 `<cfRule type="top10">` — the top (or `bottom`) N values of the
 * range take the differential format. `rank` is N; with `percent` it is a
 * percentage of the range's cell count. Resolves against the range's value
 * extent, like a scale.
 */
export interface CfRuleTop10 extends CfRuleWithFormat {
  readonly type: 'top10';
  readonly rank: number;
  readonly percent: boolean;
  readonly bottom: boolean;
}

/**
 * §18.3.1.10 `<cfRule type="aboveAverage">` — cells above (default) or below the
 * range mean take the format. `equalAverage` makes the comparison inclusive;
 * `stdDev`, when set, shifts the threshold by N population standard deviations.
 */
export interface CfRuleAboveAverage extends CfRuleWithFormat {
  readonly type: 'aboveAverage';
  readonly aboveAverage: boolean;
  readonly equalAverage: boolean;
  readonly stdDev?: number;
}

/**
 * §18.3.1.10 `<cfRule type="duplicateValues" | "uniqueValues">` — cells whose
 * value repeats within the range (duplicate) or occurs exactly once (unique)
 * take the format. Compares numbers by value and strings case-insensitively,
 * like Excel.
 */
export interface CfRuleDupUnique extends CfRuleWithFormat {
  readonly type: 'duplicateValues' | 'uniqueValues';
}

/**
 * §18.3.1.10 `<cfRule type="containsText" | "notContainsText" | "beginsWith" |
 * "endsWith">` — a case-insensitive substring test against the cell's text.
 * `text` is the needle; `formula` carries Excel's generated SEARCH/LEFT/RIGHT
 * expression verbatim for faithful write-back (it is matched directly, not run).
 */
export interface CfRuleText extends CfRuleWithFormat {
  readonly type: 'containsText' | 'notContainsText' | 'beginsWith' | 'endsWith';
  readonly text: string;
  readonly formula?: string;
}

/**
 * §18.3.1.10 `<cfRule type="expression">` — an arbitrary formula evaluated per
 * cell in the range; a TRUE (or non-zero) result applies the dxf. Ream evaluates
 * it against the grid's cached values with a small deterministic formula engine
 * (E-SHEET W9); the `formula` is kept verbatim for faithful write-back. A
 * formula the engine cannot model simply does not apply (graceful loss, never
 * misrender).
 */
export interface CfRuleExpression extends CfRuleWithFormat {
  readonly type: 'expression';
  readonly formula: string;
}

/** §18.18.82 ST_TimePeriod — the clock-relative window a `timePeriod` rule tests. */
export type TimePeriodKind =
  | 'today'
  | 'yesterday'
  | 'tomorrow'
  | 'last7Days'
  | 'thisWeek'
  | 'lastWeek'
  | 'nextWeek'
  | 'thisMonth'
  | 'lastMonth'
  | 'nextMonth';

/**
 * §18.3.1.10 `<cfRule type="timePeriod">` — cells whose date falls in a window
 * relative to "today" take the dxf. The window is computed from an injected
 * reference date (`options.now`) — Ream never reads the wall clock — so the rule
 * is a no-op (deterministic) when no date is supplied. Excel also emits a helper
 * `<formula>`; it is preserved verbatim for write-back but the window drives the
 * match.
 */
export interface CfRuleTimePeriod extends CfRuleWithFormat {
  readonly type: 'timePeriod';
  readonly timePeriod: TimePeriodKind;
  readonly formula?: string;
}

/** One conditional-format rule (`<cfRule>`): the union over the supported `type`s. */
export type CfRule =
  | CfRuleCellIs
  | CfRuleColorScale
  | CfRuleDataBar
  | CfRuleIconSet
  | CfRuleTop10
  | CfRuleAboveAverage
  | CfRuleDupUnique
  | CfRuleText
  | CfRuleExpression
  | CfRuleTimePeriod;

/** §18.3.1.18 `<conditionalFormatting sqref="A1:A10 C1:C5">` — rules over ranges. */
export interface ConditionalFormat {
  readonly ranges: ReadonlyArray<MergedRange>;
  readonly rules: ReadonlyArray<CfRule>;
}

/**
 * §18.3.1.47 `<hyperlink ref r:id location display tooltip>` — a cell (or range)
 * hyperlink (E-SHEET W3). `relId` resolves to an external URL through the
 * worksheet relationships; `location` is an in-workbook target (`Sheet!cell`).
 * The raw form rides on the grid; the reader resolves it to a `SheetHyperlink`.
 */
export interface HyperlinkRef {
  readonly ref: string;
  readonly relId?: string;
  readonly location?: string;
  readonly display?: string;
  readonly tooltip?: string;
}

/**
 * §18.3.1.46 `<headerFooter>` — the sheet's print header/footer format strings
 * (E-SHEET W4). Each carries Excel's `&`-code mini-language (`&L`/`&C`/`&R`
 * regions, `&P`/`&N`/`&D`/`&F`/`&A` field codes, `&B`/`&I` formatting). v1 reads
 * the odd (= default) header and footer; even/first variants are a later
 * refinement.
 */
export interface HeaderFooter {
  readonly oddHeader?: string;
  readonly oddFooter?: string;
}

/**
 * §18.3.1.* form control (E-SHEET W8) — a checkbox / option button / spinner /
 * button etc. declared in the worksheet (legacy `<controls>` or the x14
 * `extLst`). `relId` resolves to the control's ctrlProp part (type + state);
 * `name` is its display name. Raw form (the reader resolves `relId`);
 * render-only.
 */
export interface FormControlRef {
  readonly name?: string;
  readonly relId: string;
  /**
   * §18.3.1.19 `@shapeId` — the id of this control's shape in the sheet's legacy
   * VML drawing. It is what tells an ActiveX control's VML shape apart from a
   * Forms-toolbar control that has no `<control>` entry at all.
   */
  readonly shapeId?: string;
  /**
   * §18.3.1.20 `<controlPr print>` — Excel's "Print object" checkbox. It
   * defaults to true, and a control that clears it is on screen only: neither
   * Excel nor Calc puts it on the page.
   */
  readonly print?: boolean;
}

/**
 * §18.3.1.59 `<oleObjects><oleObject progId r:id shapeId>` — an embedded file or
 * an ActiveX control (E-SHEET W10). `progId` (e.g. `Forms.CheckBox.1`) names the
 * class; `relId` resolves to a control's `xl/activeX/activeXN.xml` part (the
 * persisted property bag) or to the file's own bytes, and a linked object has
 * none; `shapeId` names the legacy shape that has its box and its preview.
 * Since Excel 2010 the sheet says both itself (§18.3.1.56 `objectPr`): `anchor`,
 * the cells it stands on, and `previewRelId`, its picture; and `print`, false for
 * an object that stays on the screen. Raw form (the reader resolves all of it);
 * render-only.
 */
export interface OleObjectRef {
  readonly progId?: string;
  readonly relId?: string;
  readonly shapeId?: string;
  readonly anchor?: SheetCellAnchor;
  readonly previewRelId?: string;
  readonly print?: boolean;
}

/**
 * §18.4.4 `<r>` — one formatting run inside a rich-text shared string (E-SHEET
 * W6). A `<si>` with multiple `<r><rPr>…</rPr><t>…</t></r>` runs carries per-run
 * formatting from `<rPr>` (its own font properties, not a cellXf index). The
 * projection emits these as separate document-model runs so a single cell can
 * mix bold / colour / size.
 */
export interface SheetRichRun {
  readonly text: string;
  readonly bold?: boolean;
  readonly italic?: boolean;
  readonly underline?: boolean;
  /** Which line it is, where `underline` is not the plain one. */
  readonly underlineStyle?: SheetUnderlineStyle;
  /**
   * §18.8.37 `<strike/>` on the run — struck-through text inside a cell that is
   * otherwise not. 58315.xlsx crosses out the middle of "320-338 350", which is
   * the whole point of the cell.
   */
  readonly strike?: boolean;
  readonly colorHex?: string;
  readonly sizePt?: number;
  /** §18.4.2 `<vertAlign>` — superscript / subscript within the cell text. */
  readonly vertAlign?: 'superscript' | 'subscript';
  /** §18.4.5 `<rFont>` — the run's typeface, where the producer names one. */
  readonly fontName?: string;
  /** §18.4.1 `<charset>` — the character set the run's font is for (see {@link XlsxFont.charset}). */
  readonly charset?: number;
  /** How its `<color>` names the colour (see {@link XlsxFont.colorRef}). */
  readonly colorRef?: string;
  /** §18.8.35 `<scheme>` — the theme font this one stands for (see {@link XlsxFont.scheme}). */
  readonly scheme?: 'major' | 'minor';
  /** §18.8.18 `<family>` (see {@link XlsxFont.family}). */
  readonly family?: number;
}

/**
 * §18.18.18 ST_DataValidationType — the constraint a `<dataValidation>`
 * enforces. Only `list` has a visual signature (the in-cell dropdown); the rest
 * carry through for round-trip fidelity and for surfacing the input/error
 * prompts.
 */
export type DataValidationType =
  | 'none'
  | 'whole'
  | 'decimal'
  | 'list'
  | 'date'
  | 'time'
  | 'textLength'
  | 'custom';

/**
 * §18.3.1.33 `<dataValidation>` — an input constraint over one or more ranges
 * (`sqref`) (E-SHEET SV1). The visually-meaningful part is `type` (a `list` cell
 * shows a dropdown); the formulas + prompts ride through so the validation
 * survives a read→write round-trip. `showDropDown` keeps ECMA's INVERTED sense:
 * the attribute is "1" to HIDE the in-cell dropdown, so a list validation shows
 * one when the flag is absent/false.
 */
export interface DataValidation {
  readonly type: DataValidationType;
  readonly ranges: ReadonlyArray<MergedRange>;
  readonly operator?: string;
  readonly allowBlank?: boolean;
  readonly showDropDown?: boolean;
  readonly showInputMessage?: boolean;
  readonly showErrorMessage?: boolean;
  readonly errorStyle?: string;
  readonly formula1?: string;
  readonly formula2?: string;
  readonly promptTitle?: string;
  readonly prompt?: string;
  readonly errorTitle?: string;
  readonly error?: string;
}
