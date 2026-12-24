// SheetDoc — the SpreadsheetML IR tree (E-SHEET), the spreadsheet sibling of
// FlowDoc. A workbook of grid sheets plus its workbook-scoped companions: the
// style table, the shared-string table, defined names, the date system, parsed
// charts, binary resources and metadata.
//
// Cells keep their RAW stored value + a style index — resolution (shared
// strings, number formats, the style cascade, the print model) happens at the
// projection boundary (SheetDoc → FlowDoc today, a dedicated grid layout
// later), never in the tree. Like FlowDoc, caller-supplied conversion options
// (fonts, PDF/A profile, …) are NOT part of it — they parameterize transforms.

import type { Chart, DocumentInfo, ImageCrop, LinkTarget, ShapeBlock } from '@/core/document-model';
import type {
  DefinedName,
  MergedRange,
  ParsedWorksheet,
  SheetRichRun,
  WorkbookProtection,
  XlsxStyles,
} from '@/core/spreadsheet-model';
import type { ResourceId, ResourceStore } from '@/core/ir/resources';

/** `xdr:from` / `xdr:to` — a point on a sheet: a cell, 0-based, and how far into it. */
export interface SheetCellPoint {
  readonly col: number;
  readonly colOffPt: number;
  readonly row: number;
  readonly rowOffPt: number;
}

/**
 * The cells a drawing is held by. With `to` its far corner moves with the grid
 * as well (`xdr:twoCellAnchor`); without, it starts in a cell and keeps its size
 * (`xdr:oneCellAnchor`).
 */
export interface SheetCellAnchor {
  readonly from: SheetCellPoint;
  readonly to?: SheetCellPoint;
  /** `twoCellAnchor@editAs` — what of it moves when the cells under it do; Excel's default is `twoCell`. */
  readonly editAs?: 'twoCell' | 'oneCell' | 'absolute';
}

/**
 * §20.5 SpreadsheetDrawingML — a chart frame anchored over a sheet's grid,
 * already sized from its two-cell anchor. `chartPartPath` keys into
 * {@link SheetDoc.chartData} for the resolved chart.
 */
export interface SheetChartRef {
  readonly chartPartPath: string;
  readonly widthPt: number;
  readonly heightPt: number;
  /** Where the anchor puts it, in points from the grid's top-left. */
  readonly xPt?: number;
  readonly yPt?: number;
  /**
   * What it was anchored to: the cells it names, or `'absolute'` for a frame set
   * in points from the sheet's corner (`xdr:absoluteAnchor`). A written .xlsx
   * keeps the cells, whatever the place and size above say. Leave this out to
   * place the frame by those: it is anchored to the cells under them.
   */
  readonly anchor?: SheetCellAnchor | 'absolute';
  /**
   * §20.5.2.3 `fPrintsWithSheet="0"` — on the sheet, not on its paper: a
   * window shows it, a print leaves it out.
   */
  readonly screenOnly?: true;
  /**
   * §20.5.2.35 — its anchor's place among the sheet drawing's anchors. Excel
   * paints a drawing's charts, pictures and shapes in that order, whatever
   * their kind and whatever row they are anchored at.
   */
  readonly order?: number;
  /** §20.1.2.2.8 `cNvPr@descr` — what it shows, in words. */
  readonly altText?: string;
  /** Where a click on it leads (see {@link SheetImageRef.link}). */
  readonly link?: LinkTarget;
}

/**
 * §20.5.2.1 xdr:pic — a picture anchored over a sheet's grid, sized from its
 * anchor; or the preview of an embedded object (§18.3.1.59 `oleObject`), which the
 * file keeps as one. The bytes live in {@link SheetDoc.resources}; `resourceId` keys into
 * it. The projection emits an ImageBlock per picture after the grid.
 */
export interface SheetImageRef {
  readonly resourceId: ResourceId;
  readonly widthPt: number;
  readonly heightPt: number;
  /** Where the anchor puts it, in points from the grid's top-left. */
  readonly xPt?: number;
  readonly yPt?: number;
  /**
   * §20.5.2.3 `fPrintsWithSheet="0"` — on the sheet, not on its paper: a
   * window shows it, a print leaves it out.
   */
  readonly screenOnly?: true;
  /** §20.1.7.6 `a:xfrm @rot` — the picture's turn about its centre (1/60000°, clockwise). */
  readonly rotation60k?: number;
  /** §20.1.7.6 `a:xfrm @flipH/@flipV` — the picture drawn mirrored. */
  readonly flipH?: true;
  readonly flipV?: true;
  /** The part of the picture its frame shows. */
  readonly crop?: ImageCrop;
  /** What is painted behind it and ruled round it: the preview of an embedded object. */
  readonly fillHex?: string;
  readonly outline?: { readonly colorHex: string; readonly widthPt: number };
  /** What it was anchored to, which a written .xlsx keeps (see {@link SheetChartRef.anchor}). */
  readonly anchor?: SheetCellAnchor | 'absolute';
  /** §20.1.2.2.8 `cNvPr@descr` — what it shows, in words. */
  readonly altText?: string;
  /**
   * §21.1.2.3.5 `a:hlinkClick` — where a click on it leads: an address, or as
   * `anchor` a place in the workbook (`Sheet2!A1`).
   */
  readonly link?: LinkTarget;
  /** Its anchor's place among the sheet drawing's anchors (see {@link SheetChartRef.order}). */
  readonly order?: number;
}

/** One item (label + selection state) in a {@link SheetSlicer}. */
export interface SheetSlicerItem {
  /** The item's display label. */
  readonly label: string;
  /** Whether the item is currently selected (filtered in). */
  readonly selected: boolean;
}

/**
 * A slicer panel (xl/slicers + xl/slicerCaches, E-SHEET SV2) resolved against
 * its source so the projection can render it as a captioned button box after the
 * grid. Items + selection resolve for native-table slicers; an OLAP/pivot slicer
 * the cache cannot resolve inline degrades to a caption-only box.
 */
export interface SheetSlicer {
  readonly caption: string;
  readonly columnCount: number;
  readonly items: ReadonlyArray<SheetSlicerItem>;
  /**
   * Resolved fills + header text colour from the slicer style name + workbook
   * theme (the same accent heuristic as tables/pivots). Absent ⇒ a plain box.
   */
  readonly headerHex?: string;
  readonly selectedHex?: string;
  readonly headerTextHex?: string;
  readonly selectedTextHex?: string;
}

/**
 * §18.3.1.47 — a cell (or range) hyperlink resolved to an external URL (E-SHEET
 * W3). The projection stamps `run.href` on every cell the range covers.
 */
export interface SheetHyperlink {
  readonly ref: MergedRange;
  readonly url: string;
}

/**
 * A cell comment / note (E-SHEET W7): an A1 anchor, the resolved author display
 * name, the text body, and whether it came from the modern threaded comments
 * part (a conversation) or the legacy note part.
 */
export interface SheetComment {
  readonly ref: string;
  readonly author?: string;
  readonly text: string;
  /** The note as written, run by run with each run's own font — the bold "Author:" line included. */
  readonly runs?: ReadonlyArray<SheetRichRun>;
  readonly threaded: boolean;
  /**
   * The note's box, when its legacy VML shape SHOWS it (`<x:Visible/>`):
   * Excel draws a shown note on the sheet beside its cell, with a line to the
   * cell's corner, and prints it there when `<pageSetup cellComments>` is
   * `asDisplayed`. Absent ⇒ the note is only flagged in its cell.
   */
  readonly shown?: SheetNoteBox;
  /**
   * The box of a note that is not shown: it comes up under a pointer over the
   * cell. No page has it; a workbook that is written keeps its place and size.
   */
  readonly hiddenBox?: SheetNoteBox;
}

/**
 * Where a shown note stands and how it is painted. Distances are in points
 * from the sheet's top-left corner, measured in the file's own column order —
 * a sheet that reads from the right mirrors them with everything else.
 */
export interface SheetNoteBox {
  readonly xPt: number;
  readonly yPt: number;
  readonly widthPt: number;
  readonly heightPt: number;
  /** The top-right corner of the cell (or merge) the note belongs to — its line ends there. */
  readonly cornerXPt: number;
  readonly cornerYPt: number;
  readonly fillHex: string;
  readonly lineHex: string;
  readonly shadow: boolean;
  /** The side the note's text is set to; absent ⇒ its start. */
  readonly textAlign?: 'left' | 'center' | 'right';
  /** Where the note's text stands from top to foot; absent ⇒ at the top. */
  readonly textAnchor?: 'ctr' | 'b';
  /**
   * The box as an .xls's drawing says it, with its words and their margins, but
   * without its shadow; absent ⇒ it is made from the fields here and the note's text.
   */
  readonly drawn?: ShapeBlock;
}

/**
 * A form control resolved against its ctrlProp part (E-SHEET W8): the display
 * name, the `objectType` (CheckBox / Radio / Spin / …) and the bit of state the
 * listing shows — `checked` for check/option buttons, `value` for
 * spin/scroll/list controls. Render-only.
 */
export interface SheetFormControl {
  /**
   * §18.3.1.19 `<control name>` — the shape's NAME, an identifier like
   * "CheckBox28". Excel shows it in the name box, never on the page; it is what
   * the after-the-grid listing calls a control that has no geometry.
   */
  readonly name?: string;
  /**
   * The visible label, from the control's legacy VML `<v:textbox>`. A control
   * drawn in place draws THIS beside its widget — never {@link name}, which is
   * an internal id: 45540_form_Header.xlsx has forty captionless check boxes
   * and printing their names put "CheckBox28" across the form's own text.
   */
  readonly caption?: string;
  readonly objectType?: string;
  readonly checked?: boolean;
  readonly value?: number;
  /** Where the control sits on the sheet, in points from the grid's origin. */
  readonly box?: SheetControlBox;
  /** The caption's declared size, when the shape names one. */
  readonly fontSizePt?: number;
}

/**
 * A control's rectangle on the sheet, in points from the grid's top-left — read
 * from its legacy VML shape, the only part that says where a control goes.
 * Absent when the drawing carries no geometry, in which case the control is
 * listed after the grid rather than drawn in place.
 */
export interface SheetControlBox {
  readonly xPt: number;
  readonly yPt: number;
  readonly widthPt: number;
  readonly heightPt: number;
}

/**
 * An ActiveX control resolved against its activeX part (E-SHEET W10): the control
 * class (`type`, from the `<oleObject progId>` or, for a §18.3.1.19 `<control>`,
 * its class id) plus the visible state persisted in the property bag —
 * `caption`, `value` (checked/text/number, as a string) and OptionButton
 * `groupName`. Render-only.
 */
export interface SheetActiveXControl {
  readonly type: string;
  /** Where the control sits on the sheet — from the VML shape sharing its `shapeId`. */
  readonly box?: SheetControlBox;
  /** §18.3.1.19 `<control name>` — the control's identifier, when it came that way. */
  readonly name?: string;
  readonly caption?: string;
  readonly value?: string;
  readonly groupName?: string;
}

/** One worksheet: the parsed grid plus its resolved, anchor-ordered overlays. */
export interface Sheet {
  /** The sheet (tab) name. */
  readonly name: string;
  /**
   * §18.2.19 `<sheet @state>` — the tab is `hidden` or `veryHidden`. Carried
   * because a consumer that shows the workbook (the HTML writer) may still want
   * it; the paginated projection skips it, as Excel and LibreOffice do.
   */
  readonly hidden?: boolean;
  /** …`veryHidden`, which Excel does not list among the sheets it can show again. */
  readonly veryHidden?: true;
  /**
   * The grid + per-sheet geometry exactly as parsed: cells, columns, rows,
   * merges, dimensions, pageSetup/printOptions, manual breaks, drawingRelId.
   */
  readonly grid: ParsedWorksheet;
  /** Chart frames on this sheet, in drawing order (resolved data in {@link SheetDoc.chartData}). */
  readonly charts?: ReadonlyArray<SheetChartRef>;
  /** Picture frames on this sheet, in drawing order (bytes in {@link SheetDoc.resources}). */
  readonly images?: ReadonlyArray<SheetImageRef>;
  /** Drawing shapes on this sheet (E-SHEET W2), fully resolved, in drawing order. */
  readonly shapes?: ReadonlyArray<ShapeBlock>;
  /**
   * For each of {@link shapes}, its anchor's place among the sheet drawing's
   * anchors (see {@link SheetChartRef.order}).
   */
  readonly shapeOrder?: ReadonlyArray<number>;
  /**
   * The indexes into {@link shapes} of those that do not print with the sheet
   * (§20.5.2.3 `fPrintsWithSheet="0"`): a window shows them, paper does not.
   */
  readonly screenOnlyShapes?: ReadonlySet<number>;
  /** What each of {@link shapes} was anchored to (see {@link SheetChartRef.anchor}). */
  readonly shapeAnchors?: ReadonlyArray<SheetCellAnchor | 'absolute' | undefined>;
  /**
   * Cell hyperlinks resolved to external URLs (E-SHEET W3); the projection sets
   * `run.href` on covered cells. In-workbook (location-only) links are not carried.
   */
  readonly hyperlinks?: ReadonlyArray<SheetHyperlink>;
  /** Slicer panels on this sheet (E-SHEET SV2), rendered after the grid + charts. */
  readonly slicers?: ReadonlyArray<SheetSlicer>;
  /**
   * Cell comments / notes (E-SHEET W7), legacy and threaded. The projection
   * lists them in a "Comments" section after the grid (mirroring Excel's "print
   * comments at end of sheet"); render-only.
   */
  readonly comments?: ReadonlyArray<SheetComment>;
  /**
   * Form controls on this sheet (E-SHEET W8), resolved to type + state. Listed
   * in a "Form controls" section after the grid; render-only.
   */
  readonly formControls?: ReadonlyArray<SheetFormControl>;
  /**
   * ActiveX controls on this sheet (E-SHEET W10), resolved to type + visible
   * state. Listed in an "ActiveX controls" section after the grid; render-only.
   */
  readonly activeXControls?: ReadonlyArray<SheetActiveXControl>;
}

/** §18.2.2 `<calcPr>` — how a workbook is worked out, and who did it last. */
export interface SheetCalculation {
  /** `calcId`: the version of Excel's calculation that left the results. */
  readonly version?: number;
  /**
   * Its cells have results though no version is named: the file is an .xls, or
   * LibreOffice's, which states every setting there is and stores what it worked out.
   */
  readonly calculated?: true;
  /** `fullCalcOnLoad`: every formula is to be worked out when it is opened. */
  readonly onLoad?: true;
  /** Worked out when its user says so, or all of it but the data tables. */
  readonly mode?: 'manual' | 'autoNoTable';
  /** Formulas that come round to themselves are gone through again and again. */
  readonly iterate?: { readonly count?: number; readonly delta?: number };
  /** `fullPrecision="0"`: with the digits a cell shows, not those it has. */
  readonly asShown?: true;
  /** `refMode="R1C1"`: columns go by numbers in what its user sees and types. */
  readonly r1c1?: true;
}

/**
 * §18.14 — another workbook the formulas of this one read, `[1]` in their text
 * being the first: where it is, its sheets and names, and what its cells held.
 */
export interface SheetExternalBook {
  /** The part's XML, as it was stored. */
  readonly xml: Uint8Array;
  /** Where it points: a file, by the id its XML names it by. */
  readonly targets: ReadonlyArray<{
    readonly id: string;
    readonly type: string;
    readonly target: string;
  }>;
}

/** The two faces of a workbook's theme. */
export interface SheetThemeFaces {
  /** §20.1.4.1.24 `a:majorFont` — of its headings. */
  readonly heading: string;
  /** §20.1.4.1.25 `a:minorFont` — of its body. */
  readonly body: string;
}

/** A workbook's theme as its file holds it. */
export interface SheetTheme {
  /** The theme part's XML, as it was stored. */
  readonly xml: Uint8Array;
  /**
   * The pictures its fills name, by the relationship that names them: theme
   * backgrounds of Office 2007 have some.
   */
  readonly pictures?: ReadonlyMap<string, ResourceId>;
  /** §18.2.28 `defaultThemeVersion` — which of Office's own themes the workbook began with. */
  readonly version?: number;
}

/**
 * The SpreadsheetML IR tree (E-SHEET): a workbook of grid {@link Sheet}s plus
 * its workbook-scoped companions — the style table, shared-string table, defined
 * names, date system, parsed charts, binary resources and metadata. Cells keep
 * their RAW stored value + a style index; resolution (shared strings, number
 * formats, the style cascade, the print model) happens at the projection
 * boundary, never in the tree.
 */
export interface SheetDoc {
  /** Discriminant for {@link SourceDoc} (projected to a FlowDoc for rendering). */
  readonly kind: 'sheet';
  /** The workbook's worksheets, in tab order. */
  readonly sheets: ReadonlyArray<Sheet>;
  /** §18.8 workbook style table (cellXfs + fonts/fills/borders/numFmts). */
  readonly styles: XlsxStyles;
  /** §18.4 shared string table; a cell with type 's' indexes into it. */
  readonly sharedStrings: ReadonlyArray<string>;
  /**
   * §18.4.4 per-index rich-text runs (E-SHEET W6), parallel to sharedStrings —
   * `[i]` is defined only when shared string i carries per-run formatting.
   */
  readonly sharedStringRuns?: ReadonlyArray<ReadonlyArray<SheetRichRun> | undefined>;
  /** §18.2.5 workbook defined names (print areas/titles, named ranges). */
  readonly definedNames: ReadonlyArray<DefinedName>;
  /** §18.2.30 `activeTab` — which of the sheets is in front when the workbook opens, if not the first. */
  readonly activeSheet?: number;
  /** §18.2.28 1904 date system (serial-to-date epoch). */
  readonly date1904: boolean;
  /** Parsed charts keyed by part path (SheetChartRef.chartPartPath). */
  readonly chartData?: ReadonlyMap<string, Chart>;
  /** Content-addressed binary resources (sheet images). */
  readonly resources: ResourceStore;
  /** Document metadata from docProps/core.xml. */
  readonly info?: DocumentInfo;
  /**
   * §20.1.6.2 the workbook theme's colour scheme, slot name → 6-hex. Cell
   * colours are resolved against it at parse time; a header/footer's `&K` theme
   * reference is resolved at projection time, which is why the palette travels.
   */
  readonly themePalette?: ReadonlyMap<string, string>;
  /** §20.1.4.1.18 — the faces of the workbook's theme, which a header may ask for by `+` and `-`. */
  readonly themeFaces?: SheetThemeFaces;
  /**
   * §20.1.6.9 — the theme itself, for a workbook written from this tree. Its
   * fonts, the widths of its lines and its fills are read where they are
   * needed; what is in the file stays the one place that has them all.
   */
  readonly theme?: SheetTheme;
  readonly calculation?: SheetCalculation;
  /** What the workbook is protected against. */
  readonly protection?: WorkbookProtection;
  /**
   * What the file has that this tree has not, in words: a workbook that is written
   * from it says that it lacks them.
   */
  readonly unread?: ReadonlyArray<string>;
  /**
   * The `.xlsx` it was read from, for one that is written from the tree: a file holds
   * more than a page needs of it. What the tree has as well is written from here only
   * where the tree still says the same.
   */
  readonly source?: Uint8Array;
  /** The other workbooks its formulas read, in the order their numbers have. */
  readonly externalBooks?: ReadonlyArray<SheetExternalBook>;
  /**
   * The file has macros: a Visual Basic project, a macro sheet of Excel 4.0, or names
   * for either. None is read, and none is written.
   */
  readonly macros?: true;
  /**
   * §18.3.1.59 — how many embedded objects (`<oleObject progId="Package">` and the
   * like) the workbook keeps no preview of. The others are among a sheet's
   * `images`; the projection reports these.
   */
  readonly embeddedObjects?: number;
  /**
   * §20.5.2.x — how many anchored pictures nothing can draw: neither a raster
   * nor a metafile (EMF / WMF) that can be played, a PICT among them. They keep
   * their anchor and their box. The projection reports them.
   */
  readonly metafilePictures?: number;
}
