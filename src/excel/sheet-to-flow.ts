// SheetDoc → FlowDoc projection (E-SHEET SA2). The print model turns each grid
// sheet into flow blocks (a table + chart frames); sheets after the first start
// on a new page. This is the SAME projection the xlsx reader used to inline —
// relocated behind the SheetDoc boundary, byte-for-byte unchanged — so the
// render path (PDF/SVG/HTML) is identical. A dedicated grid layout would be a
// separate SheetDoc consumer; for now FlowDoc is the one projection.

import type {
  BodyElement,
  CellNoteFlag,
  FloatAnchor,
  HeaderFooterReference,
  Run,
  RunProperties,
  Section,
  SectionProperties,
  ShapeBlock,
} from '@/core/document-model';
import type { ParsedWorksheet, SheetRichRun, XlsxFont, XlsxStyles } from '@/core/spreadsheet-model';
import type { Pt } from '@/core/ir';
import type { FlowDoc } from '@/core/ir/flow';
import type { Loss } from '@/core/ir/loss';
import type {
  Sheet,
  SheetActiveXControl,
  SheetComment,
  SheetControlBox,
  SheetDoc,
  SheetFormControl,
  SheetNoteBox,
} from '@/core/ir/sheet';
import type { DrawingBox } from '@/excel/column-bands';
import type { HeaderFooterContext, HeaderGap } from '@/excel/header-footer';

import { langOfCharset } from '@/core/fonts/scripts';
import { scaledChart, scaledShape } from '@/core/document-model/scaled-shape';
import { quarterTurns } from '@/core/drawingml/shape-render';
import { chartLosses } from '@/core/drawingml/chart-losses';
import { shapeLosses } from '@/core/drawingml/shape-losses';
import { pt } from '@/core/ir';
import { EMPTY_STYLE_SHEET, resolveBodyStyles } from '@/core/style-cascade';
import { buildHeaderFooterContent, headerGapLosses } from '@/excel/header-footer';
import {
  cellPaintsSomething,
  defaultRowHeightPtFor,
  noteKey,
  printableHeightPt,
  printableWidthPt,
  resolvePrintArea,
  resolvePrintTitleColumns,
  resolvePrintTitleRows,
  runPropsOfFont,
  sectionFromWorksheet,
  slicerTable,
  worksheetToBody,
} from '@/excel/print-model';
import { parseCellRef } from '@/excel/cell-reference';
import { nameOnPage } from '@/excel/drawing-name';
import { automaticMargins } from '@/excel/text-margins';
import { drawnUnderline } from '@/excel/underline';
import { withSheetSymbolsRead } from '@/excel/symbol-words';

// Synthetic relationship ids keying each sheet's header/footer band content in
// FlowDoc.headersFooters (E-SHEET W4). The sheet's index is appended — the map
// is document-level, and one fixed id meant the last sheet's bands overwrote
// every earlier sheet's.
const HEADER_REL = '_xlsxHeaderDefault';
const FOOTER_REL = '_xlsxFooterDefault';

// A page break with nothing on it. An empty paragraph is a blank LINE in a
// word-processing document (§17.3.1) and the layout gives it one, but here the
// paragraph is only a device to start a page: the sheet below it must begin at
// the top margin, not a line down. §17.3.1.33 has the words for that — a line
// of exactly zero height.
const PAGE_BREAK_PARAGRAPH = {
  properties: { pageBreakBefore: true, spacingLine: pt(0), spacingLineRule: 'exact' as const },
  runs: [],
};

// …and the same line of no height without the break: what carries the first
// sheet's outline entry, where no page has to be started.
const NO_HEIGHT_PARAGRAPH = { spacingLine: pt(0), spacingLineRule: 'exact' as const };

/**
 * Projection knobs (E-SHEET W9).
 */
export interface ProjectSheetOptions {
  /**
   * The injected reference date that drives conditional-format `timePeriod`
   * windows and `TODAY()`/`NOW()` in `expression` rules. Omitted ⇒ those
   * clock-relative constructs no-op, so the projection stays deterministic and
   * byte-identical to before.
   */
  readonly now?: Date;
  /**
   * Whether the pages are to be LibreOffice's (`layoutProfile: 'libreoffice'`),
   * which reads some of a sheet otherwise: of the conditional formats that hold
   * for a cell it takes the first alone, and knows none that stops the others.
   */
  readonly byLibreOffice?: boolean;
  /**
   * Sink the projection writes its {@link Loss} entries into — the print
   * model's defence-in-depth caps (grid size, per-sheet text budget, sparkline
   * range) fire on pathological input, and a cap that fires without saying so
   * is a silent wrongness. {@link readXlsx} always supplies one and returns it
   * as the read result's loss report; omitted ⇒ the caps still apply but go
   * unreported.
   */
  readonly losses?: Array<Loss>;
  /**
   * Width of a digit in the font the document will actually be rendered in, at
   * the workbook's default size, in points.
   *
   * §18.3.1.13 measures a column in Maximum Digit Widths of the workbook's own
   * default font — the unit is a property of the font, not a constant. Laying
   * columns out in one font's digit and then drawing the text in another makes
   * every column the wrong width for its contents: with Calibri's 5.25 pt
   * assumed and Roboto's 6.18 pt drawn, a column holds a sixth less than the
   * file says, and the text that does not fit is clipped away.
   *
   * Omitted ⇒ Excel's own 7 px, which is right only if the render font matches
   * the workbook's.
   */
  readonly digitWidthPt?: number;
  /**
   * §18.3.1.34 `&F` — the workbook's file name, for a header or footer that
   * prints it. The reader takes bytes and cannot know it, so the caller
   * supplies it; absent, the code is dropped exactly as before.
   */
  readonly fileName?: string;
  /**
   * Open each printed sheet with a heading carrying its NAME.
   *
   * Off by default, and deliberately: a printed page shows no tab name — Excel
   * and Calc both emit it nowhere — so the paginated targets must not see one.
   * A flowed target has no pages to tell one sheet from the next by, and a
   * workbook rendered without them is a pile of tables with nothing to say
   * which is which; markdown asks for this, and gets `# Sheet1`.
   */
  readonly sheetHeadings?: boolean;
  /**
   * Open each printed sheet with an entry in the PDF's document outline
   * (ISO 32000-1 §12.3.3) under the sheet's NAME, jumping to its first page —
   * the outline LibreOffice exports for a workbook. The entry rides a paragraph
   * that takes no room (the one that breaks the page, or one of its own before
   * the first sheet), so the page shows nothing new. For the PDF target only:
   * a medium that writes paragraphs out would print the first one.
   */
  readonly outlineEntries?: boolean;
  /**
   * Project for a SCREEN rather than for paper: each sheet as Excel shows it in
   * its window, not as it prints. One table a sheet with all of its columns —
   * no column bands, no print scale, no print area or repeated titles, no page
   * breaks — its drawings where they are anchored, every visible tab including
   * an empty one, and each sheet a section that names its tab
   * ({@link Section.sheet}). Headers and footers are print furniture and are
   * left out. A flowed target that shows the workbook, HTML, asks for this.
   */
  readonly screen?: boolean;
  /**
   * With {@link screen}: each sheet on a page of its own with room for all of
   * it — no paper and no margins but a sliver — for a target that draws a
   * sheet as an image of itself and then cuts the page down to what was drawn
   * on it (`fitPagesToContent`). The SVG target asks for this.
   */
  readonly wholeSheetPages?: boolean;
  /**
   * Let a cell's text run on over its empty neighbours, as a printed or shown
   * sheet does — modelled as a span from the cell over them. On by default.
   * Off for a medium that keeps cells and not widths: markdown has no column
   * for text to run on into, and a spill to the LEFT moved a right-aligned
   * label into the column before its own.
   */
  readonly spill?: boolean;
  /**
   * How a cell's text runs on over its empty neighbours: as room beside a cell
   * that stays as wide as it is ({@link CellProperties.textRoom}), as Excel
   * draws it, or, without this, as a span over the neighbours that paint
   * nothing of their own. A medium that draws the sheet, a page or a window,
   * asks for the room, and {@link screen} implies it. One whose tables hold a
   * cell's text inside the cell, a Word document, needs the span.
   */
  readonly textRooms?: boolean;
}

/**
 * A page with room for any sheet, and the sliver of margin a sheet drawn as an
 * image keeps round itself, so that the rules on its outer edges are not cut
 * in half.
 */
const WHOLE_SHEET_PAGE_PT = 1_000_000;
const WHOLE_SHEET_MARGIN_PT = 2;
const WHOLE_SHEET_SECTION: SectionProperties = {
  pageSize: { width: pt(WHOLE_SHEET_PAGE_PT), height: pt(WHOLE_SHEET_PAGE_PT) },
  margins: {
    top: pt(WHOLE_SHEET_MARGIN_PT),
    right: pt(WHOLE_SHEET_MARGIN_PT),
    bottom: pt(WHOLE_SHEET_MARGIN_PT),
    left: pt(WHOLE_SHEET_MARGIN_PT),
    header: pt(0),
    footer: pt(0),
  },
  headers: [],
  footers: [],
};

/**
 * Project a {@link SheetDoc} into a {@link FlowDoc} (E-SHEET SA2): each grid sheet
 * becomes flow blocks (a table + chart/picture/shape/slicer frames, then comment
 * / control listings), with sheets after the first starting on a new page. Each
 * sheet gets its own section — its page geometry and its own header/footer.
 *
 * @param sheet   The SpreadsheetML IR tree.
 * @param options Projection knobs (the W9 reference date).
 * @returns The format-neutral flow document the render path consumes.
 */
export function projectSheetDoc(sheet: SheetDoc, options: ProjectSheetOptions = {}): FlowDoc {
  const body: Array<BodyElement> = [];
  // ONE SECTION PER SHEET. A workbook's sheets set their paper independently —
  // tdf171828_fail_to_import_file.xlsx is A4 landscape, then Letter portrait,
  // then A4 landscape again — and reprinting them all on the first sheet's
  // paper is not an approximation, it is the wrong page. The layout has taken
  // `sections` (each with the body index it runs to) since docx needed it; the
  // spreadsheet projection simply never used them.
  // Each sheet's geometry, in order; the body index each sheet ends at is
  // recorded alongside once its blocks are in.
  const sheetSections: Array<SectionProperties> = [];
  const sheetEnds: Array<number> = [];
  const sheetNames: Array<string> = [];
  const screen = options.screen === true;
  // Kept for FlowDoc.section, the single-section field the render path falls
  // back to and which other consumers still read.
  let firstSheetSection: SectionProperties | undefined;
  // Every sheet's expanded header/footer band content (E-SHEET W4), keyed for
  // FlowDoc.headersFooters; the renderer paints it in the page margins.
  const headersFooters = new Map<string, ReadonlyArray<BodyElement>>();
  const headerGaps = new Map<HeaderGap, Set<string>>();

  // Sheet name → grid, so a sparkline whose data range is sheet-qualified
  // (Sheet2!A1:C1) resolves against the right sheet (E-SHEET SC2 tail TC3).
  const sheetGrids = new Map(sheet.sheets.map((s) => [s.name, s.grid]));

  // Sheets actually printed so far — not the loop index, which has to keep
  // counting hidden sheets because `localSheetId` on a defined name does.
  let printed = 0;
  // How many sheets are still candidates to print, so the guard above can tell
  // "this one is empty" from "every one of them is".
  let printableSheets = sheet.sheets.filter((s) => !s.hidden).length;
  // Does anything in this workbook print at all? When nothing does, ONE sheet
  // still prints its page (see the guard below) — and the one worth printing is
  // whichever carries a header or footer, since that is the only thing such a
  // workbook can put on paper. npe.xlsx keeps its footer on the second of two
  // empty tabs, and printing the first gave a page with nothing on it where
  // LibreOffice prints the footer.
  const visible = sheet.sheets.filter((s) => !s.hidden);
  const anyPrints = visible.some((s) => sheetPrintsAnything(s, sheet.styles));
  const fallbackSheet = anyPrints
    ? undefined
    : (visible.find((s) => hasHeaderOrFooter(s)) ?? visible[0]);
  for (let sheetIdx = 0; sheetIdx < sheet.sheets.length; sheetIdx++) {
    const ws = sheet.sheets[sheetIdx]!;
    // §18.2.19: a hidden tab is not printed. Excel and LibreOffice both leave it
    // out entirely — tdf171828.xlsx hides its lookup table, and printing it added
    // two pages of working data to the end of the document.
    if (ws.hidden) continue;
    // …and neither is a sheet with nothing on it. tdf115159.xlsx carries two
    // untouched tabs beside its data, and printing them added a blank page the
    // reference does not produce. A workbook of nothing but empty sheets is
    // still a document, though, and the one it prints is the one carrying a
    // header or footer (see `fallbackSheet`). HeaderFooterComplexFormats.xlsx
    // is three empty tabs whose FIRST has both, and keeping the LAST one
    // standing printed the blank third: a page with nothing on it where
    // LibreOffice prints two lines of formatted text.
    // A screen shows every tab there is, an empty one too.
    if (!screen && !sheetPrintsAnything(ws, sheet.styles) && ws !== fallbackSheet) {
      printableSheets--;
      continue;
    }

    // The grid is projected FIRST, before the section is built: the header band
    // has to be laid out at the sheet's print scale, and the scale only falls
    // out of the projection. Its blocks are pushed below, in their old place.
    const scaleSink = { value: 1 };
    const bandSink = { lefts: [0] };
    const headingSink = { dxPt: 0, dyPt: 0 };
    // §18.7 — a note its VML shape SHOWS is on the sheet, over everything
    // else: a window draws it there, and so does paper when the sheet prints
    // its notes `asDisplayed`.
    const notesShown = screen || ws.grid.pageSetup?.cellComments === 'asDisplayed';
    const drawingExtentPt = drawingReachPt(ws, notesShown, screen);
    // W8/W10: a control that knows where it belongs is DRAWN there, as the
    // widget it is — the ones with no geometry in the file are listed after the
    // grid instead (formControlBlocks / activeXBlocks below).
    const controlBlocks = controlShapeBlocks(ws.formControls, ws.activeXControls);
    const noteBlocks = notesShown
      ? (ws.comments ?? []).flatMap((comment) =>
          noteShapes(comment, ws.grid.rightToLeft === true, options.byLibreOffice === true),
        )
      : [];
    // A print area and the titles repeated on every page are what PRINTS; the
    // window shows the whole sheet, once.
    const printArea = screen ? undefined : resolvePrintArea(sheet.definedNames, sheetIdx);
    const titleRows = screen ? undefined : resolvePrintTitleRows(sheet.definedNames, sheetIdx);
    const titleColumns = screen
      ? undefined
      : resolvePrintTitleColumns(sheet.definedNames, sheetIdx);
    const gridBody = worksheetToBody(ws.grid, sheet.sharedStrings, sheet.styles, sheet.date1904, {
      ...(screen ? { screen } : {}),
      ...(options.spill === false ? { spill: false } : {}),
      ...((options.textRooms ?? screen) ? { textRooms: true } : {}),
      ...(screen && options.wholeSheetPages === true ? { image: true } : {}),
      ...(printArea ? { printArea } : {}),
      ...(titleRows ? { titleRows } : {}),
      ...(titleColumns ? { titleColumns } : {}),
      // The grid a window draws is the view's; the one paper gets is the print
      // options'.
      gridLines: screen
        ? ws.grid.showGridLines !== false
        : ws.grid.printOptions?.gridLines === true,
      sheetGrids,
      sheetName: ws.name,
      definedNames: sheet.definedNames,
      ...(ws.hyperlinks ? { hyperlinks: ws.hyperlinks } : {}),
      ...(sheet.sharedStringRuns ? { sharedStringRuns: sheet.sharedStringRuns } : {}),
      ...(options.now ? { now: options.now } : {}),
      ...(options.byLibreOffice ? { byLibreOffice: true } : {}),
      ...(options.digitWidthPt !== undefined ? { digitWidthPt: options.digitWidthPt } : {}),
      // §18.8.28 — the Normal style's size, which sets the height of a row the
      // sheet gives none. A workbook property, so it is read here rather than
      // asked of the caller.
      ...(sheet.styles.fonts[0]?.sizePt !== undefined
        ? { defaultFontPt: sheet.styles.fonts[0].sizePt }
        : {}),
      ...(options.losses ? { losses: options.losses } : {}),
      ...(screen && ws.comments && ws.comments.length > 0
        ? { noteFlags: noteFlagsOf(ws.comments) }
        : {}),
      scaleSink,
      bandSink,
      headingSink,
      ...(drawingExtentPt ? { drawingExtentPt } : {}),
      ...(screen ? {} : { drawingBoxesPt: drawingBoxes(ws, [...controlBlocks, ...noteBlocks]) }),
      // A chart sheet's chart fills its one page, whatever grid lies under it.
      ...(!screen && ws.grid.chartSheet !== true && printsOwnDrawings(ws)
        ? { ownDrawings: true }
        : {}),
    });

    // Each sheet's header/footer band and page geometry are its own — and a
    // screen has no page for a header or footer to be printed on.
    const sheetSection = screen
      ? options.wholeSheetPages === true
        ? WHOLE_SHEET_SECTION
        : sectionFromWorksheet(ws.grid)
      : withHeaderFooter(
          sectionFromWorksheet(ws.grid),
          ws,
          headersFooters,
          printed,
          {
            scale: scaleSink.value,
            normalFont: sheet.styles.fonts[0],
            fileName: options.fileName,
            themePalette: sheet.themePalette,
            themeFaces: options.byLibreOffice ? undefined : sheet.themeFaces,
            byLibreOffice: options.byLibreOffice,
            now: options.now,
            onGap: (gap) => {
              const sheets = headerGaps.get(gap) ?? new Set();
              headerGaps.set(gap, sheets.add(ws.name));
            },
          },
          options.textRooms === true,
        );
    if (printed === 0) firstSheetSection = sheetSection;
    sheetSections.push(sheetSection);
    sheetNames.push(ws.name);

    // Each sheet after the first starts on its own PDF page. We do NOT print the
    // sheet name (Calc/Excel `--convert-to pdf` emit it nowhere), so the page
    // break is an empty page-break-only paragraph — unless the caller asked for
    // the names, in which case the heading is the paragraph and carries the
    // break itself, and there is no empty one to keep beside it.
    // A screen has no pages to break: its sheets are sections, which name
    // themselves.
    if (options.sheetHeadings === true) {
      body.push({
        kind: 'paragraph',
        paragraph: {
          properties: {
            outlineLevel: 0,
            ...(printed > 0 && !screen ? { pageBreakBefore: true } : {}),
          },
          runs: [{ text: ws.name, properties: {} }],
        },
      });
    } else if (options.outlineEntries === true && !screen) {
      // The same paragraph of no height, carrying the sheet's outline entry —
      // and before the first sheet too, which no break opens.
      body.push({
        kind: 'paragraph',
        paragraph: {
          properties: printed > 0 ? PAGE_BREAK_PARAGRAPH.properties : NO_HEIGHT_PARAGRAPH,
          runs: [],
          outlineEntries: [{ title: ws.name, level: 1 }],
        },
      });
    } else if (printed > 0 && !screen) {
      body.push({ kind: 'paragraph', paragraph: PAGE_BREAK_PARAGRAPH });
    }

    // The sheet's drawings, collected rather than pushed. On paper they go
    // down the pages with the grid, each table carrying the ones over the
    // columns it prints (intoOverlays below): a float placed in the body lands
    // on whatever page the layout has reached when it meets it, and a chart
    // anchored under the first page's rows was cut off at that page's foot.
    // A window, and a sheet with no grid, keep them in the body ahead of the
    // grid — out-of-flow floats, which take no room — and a drawing anchored
    // in a later column band goes in beside that band's table.
    const drawings: Array<BodyElement> = [];
    // The drawing part's own objects, each with its anchor's place in it.
    const ownDrawings: Array<{
      readonly order: number | undefined;
      readonly drawing: BodyElement;
    }> = [];

    // §20.5: the sheet's chart frames render as blocks after its grid
    // (resolved chart data lives in sheet.chartData). Paper leaves out what
    // the sheet keeps for the window (§20.5.2.3).
    // §18.3.1.99 — a chart sheet's chart prints filling the page between its
    // margins, whatever size the window last gave it.
    const pageFilling = ws.grid.chartSheet === true && !screen;
    for (const ref of ws.charts ?? []) {
      if (ref.screenOnly && !screen) continue;
      const chart = sheet.chartData?.get(ref.chartPartPath);
      if (chart) options.losses?.push(...chartLosses(chart, `sheet "${ws.name}"`));
      ownDrawings.push({
        order: ref.order,
        drawing: {
          kind: 'chart',
          chart: pageFilling
            ? {
                ...anchorFloat(0, 0, 1),
                ...nameOnPage(ref),
                chartRelId: ref.chartPartPath,
                width: pt(printableWidthPt(ws.grid)),
                height: pt(printableHeightPt(ws.grid)),
                paragraphProperties: {},
              }
            : {
                ...anchorFloat(ref.xPt, ref.yPt, scaleSink.value),
                ...scaledChart(
                  {
                    ...nameOnPage(ref),
                    chartRelId: ref.chartPartPath,
                    width: pt(ref.widthPt),
                    height: pt(ref.heightPt),
                    paragraphProperties: {},
                  },
                  scaleSink.value,
                ),
              },
        },
      });
    }

    // W1: anchored pictures render as image blocks after the grid (anchor-ordered;
    // bytes live in sheet.resources). Like charts, placement collapses to inline.
    for (const img of ws.images ?? []) {
      if (img.screenOnly && !screen) continue;
      const scale = scaleSink.value;
      const frame = {
        ...anchorFloat(img.xPt, img.yPt, scale),
        width: pt(img.widthPt * scale),
        height: pt(img.heightPt * scale),
      };
      // An embedded object lies on a ground of its own, and hides the cells.
      if (img.fillHex) {
        ownDrawings.push({
          order: img.order,
          drawing: {
            kind: 'shape',
            shape: {
              ...frame,
              geometry: { kind: 'preset', preset: 'rect' },
              fill: { kind: 'solid', colorHex: img.fillHex },
              paragraphProperties: {},
            },
          },
        });
      }
      ownDrawings.push({
        order: img.order,
        drawing: {
          kind: 'image',
          image: {
            ...frame,
            resource: img.resourceId,
            ...(img.outline
              ? {
                  outline: {
                    colorHex: img.outline.colorHex,
                    widthPt: pt(img.outline.widthPt * scale),
                  },
                }
              : {}),
            ...(img.rotation60k !== undefined ? { rotation60k: img.rotation60k } : {}),
            ...(img.flipH ? { flipH: true } : {}),
            ...(img.flipV ? { flipV: true } : {}),
            ...(img.crop ? { crop: img.crop } : {}),
            ...nameOnPage(img),
            paragraphProperties: {},
          },
        },
      });
    }

    // W2: anchored shapes render as floating shape blocks over the grid, at the
    // point their `twoCellAnchor` names — scaled with the sheet, since that is
    // what the anchor's tracks were measured in.
    for (const [i, placed] of (ws.shapes ?? []).entries()) {
      if (!screen && ws.screenOnlyShapes?.has(i)) continue;
      const { link: _link, ...shown } = placed;
      const shape = { ...shown, ...nameOnPage(placed) };
      ownDrawings.push({
        order: ws.shapeOrder?.[i],
        drawing: { kind: 'shape', shape: screen ? shape : scaleShape(shape, scaleSink.value) },
      });
    }

    // §20.5.2.35 — a drawing's objects are painted in the order the drawing
    // writes them, each over those before it, whatever their kind and whatever
    // row they are anchored at (Excel's PDF of our probe x8f). Painted kind by
    // kind, a picture laid over a shape came out under it.
    const inOrder = ownDrawings.every((p) => p.order !== undefined)
      ? [...ownDrawings].sort((a, b) => a.order! - b.order!)
      : ownDrawings;
    for (const p of inOrder) drawings.push(p.drawing);

    // A sheet whose drawings run wider than the page paginates ACROSS them, the
    // way a wide grid paginates across its columns ("down, then over"). With no
    // grid there are no column bands to follow, so the drawings are banded on
    // their own: tdf111980_radioButtons.xlsx has no cells at all and eleven
    // controls spread over 650pt of an A4 page, and everything past the right
    // margin simply fell off the one page we printed.
    // …and DOWN as well as across. singlecontrol.xlsx anchors its one checkbox
    // 7331pt below the sheet's top — nine pages past the only page its (empty)
    // grid produces — and every trace of it fell off the document. Down first,
    // then over, the way Excel paginates; a sheet whose drawings all fit one
    // page deep bands exactly as before.
    // …none of which a screen does: it has no pages to band onto.
    const drawingBands =
      gridBody.length === 0 && !screen
        ? bandDrawings(controlBlocks, printableHeightPt(ws.grid), scaleSink.value, DOWN).flatMap(
            (row) => bandDrawings(row, printableWidthPt(ws.grid), scaleSink.value),
          )
        : [controlBlocks];
    for (let band = 0; band < drawingBands.length; band++) {
      if (band > 0) {
        drawings.push({ kind: 'paragraph', paragraph: PAGE_BREAK_PARAGRAPH });
      }
      for (const shape of drawingBands[band]!) {
        drawings.push({
          kind: 'shape',
          shape: screen ? shape : scaleShape(shape, scaleSink.value),
        });
      }
    }

    for (const shape of noteBlocks) {
      drawings.push({ kind: 'shape', shape: screen ? shape : scaleShape(shape, scaleSink.value) });
    }
    // …and the page has to paint them so: left to the page's passes, every
    // picture went down before any shape, and a picture written over a shape
    // still lay under it.
    stackInOrder(drawings);

    // On paper the drawings go down the pages with the grid: each table takes
    // the ones over the columns it prints (TableOverlay), and every page shows
    // the part over its own rows, cut off where they end. A drawing over none
    // of the grid's columns lies outside what prints — unless no print area
    // says so, when only a sheet with no grid to carry it is left, and it
    // stands at its anchor as before.
    const { grid, loose } = screen
      ? { grid: gridBody, loose: drawings }
      : intoOverlays(gridBody, drawings, printArea !== undefined);
    // `<printOptions horizontalCentered/verticalCentered>` centres what is
    // printed; a table carries its own drawings with it, and a loose shape is
    // moved by itself.
    const centred = screen
      ? loose
      : loose.map((el) =>
          el.kind === 'shape'
            ? {
                ...el,
                shape: centreShape(el.shape, ws.grid, drawingExtentPt, scaleSink.value),
              }
            : el,
        );
    // A grid printed with its headings stands that much right and down of
    // where the anchors were measured from, and its drawings with it.
    const placed = withDrawingsByBand(centred, grid, bandSink.lefts).map((el) =>
      headingSink.dxPt > 0 || headingSink.dyPt > 0
        ? nudgeFloat(el, headingSink.dxPt, headingSink.dyPt)
        : el,
    );
    body.push(
      ...(ws.grid.rightToLeft === true
        ? mirrorDrawings(
            placed,
            screen ? undefined : printableWidthPt(ws.grid),
            (drawingExtentPt?.widthPt ?? 0) * scaleSink.value,
          )
        : placed),
    );
    // §SV2: slicer panels render as styled button boxes after the grid + charts.
    for (const slicer of ws.slicers ?? []) {
      body.push({ kind: 'table', table: slicerTable(slicer) });
    }

    // W7: cell comments / notes are listed on a page of their own after the
    // sheet — but only when the sheet asks for it. §18.3.1.63 `cellComments`
    // defaults to `none`, which is the print dialog's own default: a note is an
    // editing annotation, and neither Excel nor LibreOffice puts one on paper
    // unless told to.
    //
    // This started out the other way, on the reasoning that dropping content
    // the document carries is worse than showing a note nobody asked for. Two
    // corpus documents settled it — tdf171828.xlsx says `none` outright and
    // NamedSheetViews.xlsx says nothing at all, and neither reference prints a
    // word of either. A default the format states and both readers honour is
    // not an unstated one. The omission is reported rather than silent.
    //
    // `asDisplayed` prints the notes the sheet shows, where it shows them (see
    // noteShapes above) and nothing for the rest; `atEnd` is this listing. A
    // window shows its notes in place and never lists them.
    const listComments = !screen && ws.grid.pageSetup?.cellComments === 'atEnd';
    if (ws.comments && ws.comments.length > 0) {
      if (!listComments && !notesShown)
        options.losses?.push({
          severity: 'dropped',
          feature: 'comments',
          detail:
            `${ws.comments.length} cell note(s) not printed — ` +
            `<pageSetup cellComments> is "${ws.grid.pageSetup?.cellComments ?? 'none'}"`,
          where: `sheet "${ws.name}"`,
        });
      else if (!listComments) {
        const hidden = ws.comments.filter((c) => c.shown === undefined).length;
        if (hidden > 0)
          options.losses?.push({
            severity: 'dropped',
            feature: 'comments',
            detail: screen
              ? `${hidden} cell note(s) not shown — a hidden note shows only while its cell is pointed at`
              : `${hidden} cell note(s) not printed — "asDisplayed" prints the notes the sheet shows`,
            where: `sheet "${ws.name}"`,
          });
      }
    }

    // W8: form controls are listed in a "Form controls" section after the grid,
    // each with a type-appropriate affordance and its state.
    if (ws.formControls && ws.formControls.length > 0) {
      body.push(...formControlBlocks(ws.formControls));
    }

    // W10: ActiveX controls in an "ActiveX controls" section, same as form
    // controls (type-appropriate affordance + the property bag's visible state).
    if (ws.activeXControls && ws.activeXControls.length > 0) {
      body.push(...activeXBlocks(ws.activeXControls));
    }
    if (listComments && ws.comments && ws.comments.length > 0) {
      body.push(
        ...commentBlocks(ws.comments, sheet.styles.fonts[0], options.byLibreOffice === true),
      );
    }
    sheetEnds.push(body.length);
    printed++;
  }

  // Section i covers body[sections[i-1].endIndex .. sections[i].endIndex). A
  // single-sheet workbook keeps `sections` empty so the render path stays on
  // the FlowDoc.section fallback it has always used, byte for byte.
  // §18.3.1.59 — what an embedded file shows is the picture its program left of
  // it. One the workbook keeps no such picture of draws as nothing.
  if (sheet.embeddedObjects) {
    options.losses?.push({
      severity: 'dropped',
      feature: 'shapes',
      detail: `${String(sheet.embeddedObjects)} embedded object(s) not rendered — the workbook has no picture of them`,
    });
  }
  // …and a picture we know no way to draw leaves its frame empty.
  if (sheet.metafilePictures) {
    options.losses?.push({
      severity: 'dropped',
      feature: 'images',
      detail: `${String(sheet.metafilePictures)} picture(s) not rendered — neither a raster image nor a metafile (EMF, WMF) that can be played; the anchor keeps its space`,
    });
  }
  // On a screen every sheet is a section, one alone included: the section is
  // what names it.
  const sections: Array<Section> =
    sheetSections.length > 1 || screen
      ? sheetSections.map((properties, i) => ({
          properties,
          endIndex: sheetEnds[i]!,
          ...(screen ? { sheet: { name: sheetNames[i]! } } : {}),
        }))
      : [];

  const flow: FlowDoc = {
    kind: 'flow',
    // Same stage-6 contract as docx: the body carries resolved properties. Grid
    // cells are built with direct props only, so resolving over the empty sheet
    // just materializes the defaults.
    body: resolveBodyStyles(body, EMPTY_STYLE_SHEET),
    sections,
    ...(firstSheetSection ? { section: firstSheetSection } : {}),
    styles: EMPTY_STYLE_SHEET,
    resources: sheet.resources,
    ...(sheet.chartData && sheet.chartData.size > 0 ? { charts: sheet.chartData } : {}),
    ...(headersFooters.size > 0 ? { headersFooters } : {}),
    ...(sheet.info ? { info: sheet.info } : {}),
    // A sheet's drawings float over its cells and hide what they cover.
    floatsOverText: true,
    // …and the text of its shapes stands on Excel's lines.
    typesetBy: 'excel',
  };
  options.losses?.push(...headerGapLosses(headerGaps), ...shapeLosses(flow));
  return flow;
}

/**
 * E-SHEET W7 — what a window flags: each cell that carries a note or a
 * comment, with what hovering over it shows. A cell with a threaded comment is
 * flagged as one, and reads as its conversation — Excel writes a legacy
 * placeholder note beside every thread ("[Threaded comment] Your version of
 * Excel allows you to read…"), which is no part of what anyone wrote.
 *
 * @param comments The sheet's legacy notes and threaded comments.
 * @returns The flags by absolute cell (print-model `noteKey`).
 */
function noteFlagsOf(comments: ReadonlyArray<SheetComment>): Map<string, CellNoteFlag> {
  const byCell = new Map<string, { notes: Array<string>; thread: Array<string> }>();
  for (const c of comments) {
    let cell: { row: number; column: number };
    try {
      cell = parseCellRef(c.ref);
    } catch {
      continue;
    }
    const k = noteKey(cell.row, cell.column);
    const entry = byCell.get(k) ?? { notes: [], thread: [] };
    (c.threaded ? entry.thread : entry.notes).push(c.author ? `${c.author}: ${c.text}` : c.text);
    byCell.set(k, entry);
  }
  const out = new Map<string, CellNoteFlag>();
  for (const [k, { notes, thread }] of byCell) {
    out.set(
      k,
      thread.length > 0
        ? { kind: 'thread', text: thread.join('\n') }
        : { kind: 'note', text: notes.join('\n') },
    );
  }
  return out;
}

// The hard shadow of a note falls VML's own default distance down and to the right.
const NOTE_SHADOW_PT = 2;
const NOTE_LINE_PT = 0.75;
// How far past the cell's corner its line ends, and under the box's top it begins.
const NOTE_LINE_FROM_CORNER_PT = 2;
const NOTE_LINE_FROM_TOP_PT = 4;
// What a note's runs fall back to: the face and size Excel writes its notes in.
const NOTE_FACE = 'Tahoma';
const NOTE_SIZE_PT = 9;

/**
 * A shown note as Excel draws it: a pale box at the place its VML anchor
 * names, holding the note's text run by run (the bold "Author:" line first),
 * with a hard shadow down and to the right — and a thin line from the box to
 * its cell's top-right corner, ending there in a small arrowhead. It shows the
 * lines it has room for and the first always, as Excel does (probe old1).
 *
 * Built in the file's column order like every other drawing. On a sheet that
 * reads from the right mirrorDrawings moves both, and the line, which has a
 * direction the box has not, is turned round here so it still meets the
 * cell's corner — the corner, too, is mirrored.
 *
 * @param comment The note, with the box its shape shows, if it shows one.
 * @param rtl     Whether the sheet reads from the right.
 * @returns The line then the box (the box over the line), or nothing.
 */
function noteShapes(
  comment: SheetComment,
  rtl: boolean,
  byLibreOffice: boolean,
): Array<ShapeBlock> {
  const box = comment.shown;
  if (!box) return [];
  const frame: ShapeBlock = {
    ...(box.drawn ?? noteFrame(comment, box)),
    ...(box.shadow
      ? {
          shadow: {
            dxPt: NOTE_SHADOW_PT,
            dyPt: NOTE_SHADOW_PT,
            blurPt: 0,
            colorHex: '000000',
            alpha: 1,
          },
        }
      : {}),
  };
  // Excel ends the line a little past the corner, and has it leave a box beside the
  // cell near its top (probe w6); one over or under the cell is left at the nearest
  // point, as every box is under LibreOffice's profile, whose line ends at the corner.
  // A corner the box covers needs none.
  const past = byLibreOffice ? 0 : NOTE_LINE_FROM_CORNER_PT;
  const cx = box.cornerXPt + past;
  const cy = box.cornerYPt + past;
  const sx = Math.min(Math.max(cx, box.xPt), box.xPt + box.widthPt);
  const sy =
    sx === cx || byLibreOffice
      ? Math.min(Math.max(cy, box.yPt), box.yPt + box.heightPt)
      : box.yPt + Math.min(NOTE_LINE_FROM_TOP_PT, box.heightPt / 2);
  if (sx === cx && sy === cy) return [frame];
  // A preset line runs from its frame's top-left to its bottom-right; the
  // flips make it run from the box to the corner instead.
  const flipH = sx > cx !== rtl;
  const flipV = sy > cy;
  const line: ShapeBlock = {
    ...anchorFloat(Math.min(sx, cx), Math.min(sy, cy), 1),
    width: pt(Math.abs(cx - sx)),
    height: pt(Math.abs(cy - sy)),
    geometry: { kind: 'preset', preset: 'line' },
    fill: { kind: 'none' },
    line: {
      width: pt(NOTE_LINE_PT),
      colorHex: box.lineHex,
      tailEnd: { type: 'triangle', width: 'sm', length: 'sm' },
    },
    ...(flipH || flipV
      ? { transform: { ...(flipH ? { flipH: true } : {}), ...(flipV ? { flipV: true } : {}) } }
      : {}),
    paragraphProperties: {},
  };
  return [line, frame];
}

// A note's box as its VML shape says it, with the note's own words.
function noteFrame(comment: SheetComment, box: SheetNoteBox): ShapeBlock {
  const runs: ReadonlyArray<SheetRichRun> = comment.runs ?? [
    { text: comment.author ? `${comment.author}:\n${comment.text}` : comment.text },
  ];
  return {
    ...anchorFloat(box.xPt, box.yPt, 1),
    width: pt(box.widthPt),
    height: pt(box.heightPt),
    geometry: { kind: 'preset', preset: 'rect' },
    fill: { kind: 'solid', colorHex: box.fillHex },
    line: { width: pt(NOTE_LINE_PT), colorHex: box.lineHex },
    text: {
      content: noteParagraphs(runs, box.textAlign),
      ...automaticMargins({
        face: runs[0]?.fontName ?? NOTE_FACE,
        sizePt: runs[0]?.sizePt ?? NOTE_SIZE_PT,
        left: box.textAlign !== 'right',
        right: box.textAlign === 'center' || box.textAlign === 'right',
        top: box.textAnchor !== 'b',
        bottom: box.textAnchor !== undefined,
      }),
      anchor: box.textAnchor ?? 't',
      overflowClip: { vertical: true, isExcelsOwn: true },
    },
    paragraphProperties: {},
  };
}

// A note's text, one paragraph per line: its runs carry their own fonts, and
// a line break inside a run starts the next paragraph. A break the text ends
// with draws nothing.
function noteParagraphs(
  runs: ReadonlyArray<SheetRichRun>,
  align: 'left' | 'center' | 'right' | undefined,
): Array<BodyElement> {
  const lines: Array<Array<Run>> = [[]];
  for (const r of runs) {
    r.text.split(/\r\n|\r|\n/).forEach((part, i) => {
      if (i > 0) lines.push([]);
      if (part.length > 0)
        lines[lines.length - 1]!.push({ text: part, properties: noteRunProps(r) });
    });
  }
  while (lines.length > 1 && lines[lines.length - 1]!.length === 0) lines.pop();
  return lines.map((line) => ({
    kind: 'paragraph' as const,
    paragraph: { properties: align ? { alignment: align } : {}, runs: withSheetSymbolsRead(line) },
  }));
}

function noteRunProps(r: SheetRichRun): RunProperties {
  const face = r.fontName ?? NOTE_FACE;
  const eastAsianLang = langOfCharset(r.charset);
  const line = drawnUnderline(r);
  return {
    ...(eastAsianLang !== undefined ? { eastAsianLang } : {}),
    fontFamily: { ascii: face, hAnsi: face, cs: face },
    fontSizePt: pt(r.sizePt ?? NOTE_SIZE_PT),
    colorHex: r.colorHex ?? '000000',
    ...(r.bold ? { bold: true } : {}),
    ...(r.italic ? { italic: true } : {}),
    ...(line ? { underline: line } : {}),
    ...(r.strike ? { strike: true } : {}),
    ...(r.vertAlign ? { verticalAlign: r.vertAlign } : {}),
  };
}

/** What Excel puts before the cell of a note and before its words. */
const NOTE_LABELS = { cell: 'Cell:', text: 'Comment:' } as const;
/** How wide the longer of the two is, in sizes of the font: in Calibri as measured, and room for wider faces. */
const LABEL_EMS = { calibri: 4.285, other: 5.4 } as const;
const AFTER_LABEL_PT = 3;
/** Where LibreOffice has the words of a note, after the reference of its cell. */
const LIBREOFFICE_WORDS_PT = 47.5;

/**
 * The notes of a sheet that prints them at its end (§18.3.1.63 `atEnd`), as Excel sets
 * them: on a page of their own, in the workbook's Normal font, row by row, each with the
 * cell it is of and under it its words, an empty line between two. The labels end at one
 * edge, and what they are of begins after it, each of its lines. Excel names no author
 * but in the words themselves; a conversation's do not, so there the author comes before
 * them. LibreOffice puts the cell beside the words and has no labels.
 */
function commentBlocks(
  comments: ReadonlyArray<SheetComment>,
  font: XlsxFont | undefined,
  byLibreOffice: boolean,
): Array<BodyElement> {
  const properties = font ? runPropsOfFont(font) : {};
  const sizePt = font?.sizePt ?? 11;
  const isCalibri = font?.name === undefined || /^(?:calibri|carlito)$/i.test(font.name);
  const edgePt = LABEL_EMS[isCalibri ? 'calibri' : 'other'] * sizePt;
  const wordsPt = byLibreOffice ? LIBREOFFICE_WORDS_PT : edgePt + AFTER_LABEL_PT;
  const line = {
    spacingLine: pt(defaultRowHeightPtFor(font?.sizePt)),
    spacingLineRule: 'exact',
    indentLeft: pt(wordsPt),
  } as const;
  const labelled = (label: string, words: string, startsPage: boolean): BodyElement => ({
    kind: 'paragraph',
    paragraph: {
      properties: {
        ...line,
        indentFirstLine: pt(-wordsPt),
        tabs: [
          ...(byLibreOffice ? [] : [{ positionPt: pt(edgePt), alignment: 'right' as const }]),
          { positionPt: pt(wordsPt), alignment: 'left' },
        ],
        ...(startsPage ? { pageBreakBefore: true } : {}),
      },
      runs: [{ text: `${byLibreOffice ? '' : '\t'}${label}\t${words}`, properties }],
    },
  });
  const unlabelled = (words: string): BodyElement => ({
    kind: 'paragraph',
    paragraph: { properties: line, runs: words ? [{ text: words, properties }] : [] },
  });
  const placed = comments.map((comment) => ({ comment, at: parseCellRef(comment.ref) }));
  placed.sort((a, b) => a.at.row - b.at.row || a.at.column - b.at.column);
  return placed.flatMap(({ comment: { ref, author, text, threaded } }, i) => {
    const said = threaded && author ? `${author}: ${text}` : text;
    const [first = '', ...rest] = said.replace(/\s+$/, '').split(/\r\n|\r|\n/);
    return [
      ...(i > 0 ? [unlabelled('')] : []),
      ...(byLibreOffice
        ? [labelled(`${ref}:`, first, i === 0)]
        : [labelled(NOTE_LABELS.cell, ref, i === 0), labelled(NOTE_LABELS.text, first, false)]),
      ...rest.map(unlabelled),
    ];
  });
}

// Excel's Forms widgets, in points, measured off the reference render: the
// option button's disc, the gutter its caption clears, and the grey the group
// box is framed in.
const RADIO_DIAMETER_PT = 8.4;
const RADIO_RING_PT = 0.6;
const RADIO_DOT_INSET_PT = 1.2;
const CHECKBOX_SIDE_PT = 8.4;
const CAPTION_GUTTER_PT = 11.5;
const CONTROL_LINE_PT = 0.75;
const GROUP_BOX_GREY = '808080';
// A Forms control's shape names its own size (`<font size>`); an ActiveX one
// keeps its font in the .bin we do not read, so it takes the 10pt its class
// defaults to — which is what the reference draws these five in.
const DEFAULT_FORM_CONTROL_PT = 8;
const DEFAULT_ACTIVEX_CONTROL_PT = 10;

/** The kinds of widget we draw; everything else falls back to a plain frame. */
type ControlGlyph = 'radio' | 'checkbox' | 'group' | 'button' | 'label' | 'frame';

function formControlGlyph(objectType: string | undefined): ControlGlyph {
  switch ((objectType ?? '').toLowerCase()) {
    case 'radio':
      return 'radio';
    case 'checkbox':
      return 'checkbox';
    case 'gbox':
      return 'group';
    case 'button':
    case 'buttons':
      return 'button';
    case 'label':
      return 'label';
    default:
      return 'frame';
  }
}

function activeXGlyph(type: string): ControlGlyph {
  switch (type) {
    case 'option':
      return 'radio';
    case 'checkbox':
      return 'checkbox';
    case 'button':
    case 'toggle':
      return 'button';
    case 'label':
      return 'label';
    default:
      return 'frame';
  }
}

/** A floating shape at `box`, sized and positioned in sheet points. */
function controlShape(
  box: SheetControlBox,
  dx: number,
  dy: number,
  widthPt: number,
  heightPt: number,
  rest: Omit<ShapeBlock, 'float' | 'width' | 'height' | 'paragraphProperties'>,
): ShapeBlock {
  return {
    float: {
      wrap: 'none',
      posH: { relativeFrom: 'margin', offsetPt: pt(box.xPt + dx) },
      posV: { relativeFrom: 'margin', offsetPt: pt(box.yPt + dy) },
    },
    width: pt(widthPt),
    height: pt(heightPt),
    ...rest,
    paragraphProperties: {},
  };
}

/**
 * A control drawn where the document puts it (E-SHEET W8/W10), as the widget it
 * is: an option button's ring and dot, a check box, a group box's frame, a
 * push button's outline — each with its caption beside or inside it.
 *
 * Listing the captions after the grid instead was a stand-in for having no
 * geometry to place them with. It read as a paragraph of ASCII where
 * tdf111980_radioButtons.xlsx has eleven widgets spread across the sheet, the
 * furthest of them 18cm from where we drew it.
 */
function controlShapes(
  box: SheetControlBox,
  glyph: ControlGlyph,
  caption: string | undefined,
  checked: boolean,
  fontSizePt: number,
): Array<ShapeBlock> {
  const out: Array<ShapeBlock> = [];
  const noFill = { kind: 'none' as const };
  const rect = { kind: 'preset' as const, preset: 'rect' };
  const ellipse = { kind: 'preset' as const, preset: 'ellipse' };
  const grey = { colorHex: GROUP_BOX_GREY, width: pt(CONTROL_LINE_PT) };
  const black = { colorHex: '000000', width: pt(CONTROL_LINE_PT) };

  if (glyph === 'radio' || glyph === 'checkbox') {
    const side = glyph === 'radio' ? RADIO_DIAMETER_PT : CHECKBOX_SIDE_PT;
    const top = Math.max(0, (box.heightPt - side) / 2);
    out.push(
      controlShape(box, 0, top, side, side, {
        geometry: glyph === 'radio' ? ellipse : rect,
        fill: { kind: 'solid', colorHex: 'FFFFFF' },
        line: { colorHex: '000000', width: pt(RADIO_RING_PT) },
      }),
    );
    if (checked) {
      const mark = side - 2 * RADIO_DOT_INSET_PT;
      if (glyph === 'radio') {
        out.push(
          controlShape(box, RADIO_DOT_INSET_PT, top + RADIO_DOT_INSET_PT, mark, mark, {
            geometry: ellipse,
            fill: { kind: 'solid', colorHex: '000000' },
          }),
        );
      } else {
        // A ticked check box is a CROSS in the box, in both Excel and Calc.
        // Filling the square the way a radio fills its ring reads as a colour
        // swatch: the difference between checked and unchecked is then the
        // amount of black, not a mark, and singlecontrol.xlsx's one control
        // came out a solid blob where the reference draws ☒.
        for (const flipV of [false, true]) {
          out.push(
            controlShape(box, RADIO_DOT_INSET_PT, top + RADIO_DOT_INSET_PT, mark, mark, {
              geometry: { kind: 'preset', preset: 'line' },
              fill: noFill,
              line: { colorHex: '000000', width: pt(RADIO_RING_PT) },
              ...(flipV ? { transform: { flipV: true } } : {}),
            }),
          );
        }
      }
    }
  } else if (glyph !== 'label') {
    // A group box frames its contents in grey; a button and any control we have
    // no widget for get a plain outline at their own box.
    out.push(
      controlShape(box, 0, 0, box.widthPt, box.heightPt, {
        geometry: rect,
        fill: noFill,
        line: glyph === 'group' ? grey : black,
      }),
    );
  }

  if (caption !== undefined && caption.length > 0) {
    // Beside the glyph for a labelled control, inside the frame for a group box
    // (Excel breaks the top border around it, which needs a clip we do not have)
    // and across the whole box for a button.
    const inset = glyph === 'radio' || glyph === 'checkbox' ? CAPTION_GUTTER_PT : 3;
    const runs = [{ text: caption, properties: { fontSizePt: pt(fontSizePt) } }];
    out.push(
      controlShape(box, 0, 0, box.widthPt, box.heightPt, {
        geometry: rect,
        fill: noFill,
        text: {
          content: [
            {
              kind: 'paragraph',
              paragraph: {
                properties: glyph === 'button' ? { alignment: 'center' as const } : {},
                runs,
              },
            },
          ],
          insetLeft: pt(inset),
          insetTop: pt(1),
          insetRight: pt(1),
          insetBottom: pt(1),
          anchor: glyph === 'group' ? ('t' as const) : ('ctr' as const),
        },
      }),
    );
  }
  return out;
}

/**
 * Split floating drawings into page-wide bands, left to right — the "down, then
 * over" order a wide sheet prints in (§18.3.1.63 `pageOrder`), applied to the
 * drawing layer when there is no grid whose column bands it could follow.
 *
 * Each band is shifted back to the page's left margin, so band 2 starts where
 * the printable width ran out. A drawing straddling the boundary belongs to the
 * band its left edge is in, which is where the reference draws it too — the
 * part past the edge is clipped on that page and continues on the next.
 */
/**
 * Whether a sheet has anything to put on a page.
 *
 * A cell that carries a value or inline text, any drawing, control or slicer,
 * or a printed note. A tab nobody touched has none of those, and Excel and
 * LibreOffice both leave it out of the print — a header or footer does not
 * rescue it.
 *
 * @param ws The sheet.
 * @returns True when the sheet would print something.
 */
/**
 * Whether a sheet carries a header or footer with anything in it.
 *
 * @param ws The sheet.
 * @returns True when either band has a non-empty format string.
 */
function hasHeaderOrFooter(ws: Sheet): boolean {
  const hf = ws.grid.headerFooter;
  return Boolean(hf && ((hf.oddHeader?.length ?? 0) > 0 || (hf.oddFooter?.length ?? 0) > 0));
}

function sheetPrintsAnything(ws: Sheet, styles: XlsxStyles): boolean {
  if (ws.grid.cells.some((c) => c.rawValue !== '' || c.inlineText !== undefined)) return true;
  // A cell that paints is on the page with nothing in it, and a sheet of them
  // is a sheet: 48779.xlsx is one workbook of three tabs whose whole content is
  // A1 filled red, and judged on values alone all three read as empty — the
  // last one standing printed, and it was one of the blank two. A white fill
  // paints as much as a red one: Excel for Mac prints our probe x9a7, blank
  // cells filled white and nothing else, on two pages.
  if (ws.grid.cells.some((c) => cellPaintsSomething(c, styles))) return true;
  if ((ws.charts?.length ?? 0) > 0) return true;
  if ((ws.images?.length ?? 0) > 0) return true;
  if ((ws.shapes?.length ?? 0) > 0) return true;
  if ((ws.slicers?.length ?? 0) > 0) return true;
  if ((ws.comments?.length ?? 0) > 0) return true;
  if ((ws.formControls?.length ?? 0) > 0) return true;
  if ((ws.activeXControls?.length ?? 0) > 0) return true;
  // A header or footer is NOT content. I let one count when this rule went in;
  // 47737.xlsx has a sheet whose every cell is valueless and whose only text is
  // `<oddHeader>Agency Footnotes</oddHeader>`, and Excel refuses to print it at
  // all ("We didn't find anything to print"). LibreOffice agrees. The guard at
  // the call site still keeps a workbook of nothing but empty sheets from
  // printing zero pages.
  return false;
}

/**
 * Put each drawing beside the column band it is anchored in.
 *
 * A wide sheet's grid prints as one table per band, each on its own page, and a
 * float lands on whatever page the layout has reached when it meets the block.
 * Emitted ahead of the whole grid, a drawing anchored in the second band was
 * printed on the FIRST page at an offset a page and a half wide — off the paper
 * entirely. shape-macro-ext-ref.xlsx anchors its chart and its macro button at
 * x=838pt and x=891pt of a 480pt page and lost both.
 *
 * Each drawing goes in front of its band's table with its horizontal anchor
 * measured from that band's left edge instead of the sheet's.
 *
 * @param drawings The sheet's floats, in the order they were projected.
 * @param gridBody The grid's body elements — one table per band.
 * @param lefts    Each band's left edge in points (from the projection's sink).
 * @returns The two merged; drawings first when the sheet does not band.
 */
function withDrawingsByBand(
  drawings: ReadonlyArray<BodyElement>,
  gridBody: ReadonlyArray<BodyElement>,
  lefts: ReadonlyArray<number>,
): Array<BodyElement> {
  const tables = gridBody.filter((el) => el.kind === 'table').length;
  // One band, or a grid whose tables and bands do not line up: nothing to
  // distribute against, so keep the order the sheet had before bands existed.
  if (drawings.length === 0 || lefts.length < 2 || tables !== lefts.length) {
    return [...drawings, ...gridBody];
  }
  const bandOf = (x: number): number => {
    let band = 0;
    while (band + 1 < lefts.length && x >= lefts[band + 1]!) band++;
    return band;
  };
  const byBand: Array<Array<BodyElement>> = lefts.map(() => []);
  for (const el of drawings) {
    const span = floatSpanPt(el);
    if (span === undefined) {
      byBand[0]!.push(el);
      continue;
    }
    const x = span.left;
    // A drawing WIDER than its band runs on into the next ones, and each page
    // shows the slice that falls on it — the same picture, re-anchored to that
    // band's left edge and clipped by the paper. Emitted once, picture.xlsx's
    // coin ended at the first page's edge and the two pages after it, which
    // every reader fills with the rest of it, came out blank.
    const start = bandOf(x);
    const right = span.right;
    for (let band = start; band < lefts.length; band++) {
      if (band > start && right <= lefts[band]!) break;
      byBand[band]!.push(shiftFloatLeft(el, lefts[band]!));
    }
  }
  // AFTER the band's table, not before it: a band table breaks to its own page
  // on its FIRST ROW, so a float emitted ahead of it is still on the page
  // before. The layout is on band k's page from the moment table k starts until
  // table k+1 breaks, and the end of table k is inside that window.
  const out: Array<BodyElement> = [];
  let seen = 0;
  for (const el of gridBody) {
    out.push(el);
    if (el.kind === 'table') out.push(...byBand[seen++]!);
  }
  return out;
}

/**
 * §20.5 — each printed table of a sheet takes the drawings over the columns it
 * prints, into its overlay (TableOverlay): the layout then shows every page
 * the part of them over its own rows. A table none of them lies over keeps no
 * overlay.
 *
 * @param grid       The sheet's grid, its tables framed by the print model.
 * @param drawings   The sheet's drawings at the print scale, in the sheet's frame.
 * @param printArea  Whether a print area bounds what prints.
 * @returns The grid with the drawings in it, and those over none of its
 *   columns that still print — none, when a print area leaves them out.
 */
function intoOverlays(
  grid: ReadonlyArray<BodyElement>,
  drawings: ReadonlyArray<BodyElement>,
  printArea: boolean,
): { grid: Array<BodyElement>; loose: Array<BodyElement> } {
  if (!grid.some((el) => el.kind === 'table' && el.table.overlay)) {
    return { grid: [...grid], loose: [...drawings] };
  }
  const taken = new Set<BodyElement>();
  const framed = grid.map((el): BodyElement => {
    if (el.kind !== 'table' || !el.table.overlay) return el;
    const o = el.table.overlay;
    const over = drawings.filter((d) => {
      const span = floatSpanPt(d);
      return (
        span !== undefined &&
        [o, ...(o.titles ? [o.titles] : [])].some(
          (seen) => span.left < seen.sheetLeftPt + seen.widthPt && span.right > seen.sheetLeftPt,
        )
      );
    });
    for (const d of over) taken.add(d);
    if (over.length === 0) {
      const { overlay: _none, ...table } = el.table;
      return { kind: 'table', table };
    }
    return { kind: 'table', table: { ...el.table, overlay: { ...o, drawings: over } } };
  });
  return {
    grid: framed,
    loose: drawings.filter((d) => !taken.has(d) && (!printArea || floatLeftPt(d) === undefined)),
  };
}

/**
 * Whether a sheet prints charts, pictures or shapes of its own drawing part.
 *
 * @param ws The sheet.
 */
function printsOwnDrawings(ws: Sheet): boolean {
  return (
    (ws.charts ?? []).some((c) => !c.screenOnly) ||
    (ws.images ?? []).some((p) => !p.screenOnly) ||
    (ws.shapes ?? []).some((_, i) => !ws.screenOnlyShapes?.has(i))
  );
}

/**
 * Where each of the sheet's printed drawings lies, unscaled, in the sheet's
 * own frame — what a band keeps its rows under (PrintModelOptions
 * .drawingBoxesPt).
 *
 * @param ws     The sheet.
 * @param shapes The controls and shown notes drawn as shapes, besides its own.
 * @returns The boxes.
 */
function drawingBoxes(ws: Sheet, shapes: ReadonlyArray<ShapeBlock>): Array<DrawingBox> {
  const boxes: Array<DrawingBox> = [];
  const add = (xPt: number | undefined, yPt: number | undefined, w: number, h: number): void => {
    if (xPt !== undefined && yPt !== undefined) boxes.push({ xPt, yPt, widthPt: w, heightPt: h });
  };
  for (const c of ws.charts ?? []) if (!c.screenOnly) add(c.xPt, c.yPt, c.widthPt, c.heightPt);
  for (const p of ws.images ?? []) {
    if (p.screenOnly) continue;
    const box = anchorBox(p.xPt, p.yPt, p.widthPt, p.heightPt, p.rotation60k);
    add(box.xPt, box.yPt, box.widthPt, box.heightPt);
  }
  for (const [i, shape] of [...(ws.shapes ?? []), ...shapes].entries()) {
    if (i < (ws.shapes ?? []).length && ws.screenOnlyShapes?.has(i)) continue;
    const box = shapeAnchorBox(shape);
    add(box.xPt, box.yPt, box.widthPt, box.heightPt);
  }
  return boxes;
}

/**
 * Where a drawing stands on the grid: its frame turned by the quarter its
 * rotation rounds to, about the frame's centre — the box its anchor gives
 * (§20.5.2.33), and the one Excel's print range reaches. Our probe x8i turns a
 * 20pt by 600pt frame in column G a quarter, its anchor running from column A
 * 600pt across, and Excel prints the two pages that box spans. Measured by
 * their unturned frames, tdf106197_import_upright's turned box and
 * tdf135828_Shape_Rect's arrow fell short of the columns they lie across, and
 * a printed band cut them off there.
 */
function anchorBox(
  xPt: number | undefined,
  yPt: number | undefined,
  widthPt: number,
  heightPt: number,
  rotation60k: number | undefined,
): { xPt: number | undefined; yPt: number | undefined; widthPt: number; heightPt: number } {
  if (rotation60k === undefined || quarterTurns(rotation60k) % 2 === 0) {
    return { xPt, yPt, widthPt, heightPt };
  }
  const half = (widthPt - heightPt) / 2;
  return {
    xPt: xPt === undefined ? undefined : xPt + half,
    yPt: yPt === undefined ? undefined : yPt - half,
    widthPt: heightPt,
    heightPt: widthPt,
  };
}

function shapeAnchorBox(shape: ShapeBlock): {
  xPt: number | undefined;
  yPt: number | undefined;
  widthPt: number;
  heightPt: number;
} {
  return anchorBox(
    shape.float?.posH?.offsetPt,
    shape.float?.posV?.offsetPt,
    shape.width,
    shape.height,
    shape.transform?.rotation60k,
  );
}

/**
 * §18.3.1.87 `rightToLeft` — a drawing on a sheet that reads from the right is
 * anchored to the same cells, and they stand mirrored: it keeps its size and
 * its own orientation (Excel does not turn a right arrow round) but its place
 * is counted from the grid's right edge. Each float is measured against the
 * table it was placed beside — a band's own when the sheet bands, the first
 * one for the floats that go in ahead of the grid — and on paper that table
 * stands against the right margin (mirrorTable), or in the middle when the
 * sheet asks to be centred.
 *
 * @param elements       The sheet's grid and floats, as withDrawingsByBand placed them.
 * @param contentWidthPt The width between the margins, or undefined for a screen.
 * @param extentWidthPt  How far the drawings reach, for a sheet with no table.
 */
function mirrorDrawings(
  elements: ReadonlyArray<BodyElement>,
  contentWidthPt: number | undefined,
  extentWidthPt: number,
): Array<BodyElement> {
  let table = elements.find((el) => el.kind === 'table')?.table;
  const out: Array<BodyElement> = [];
  for (const el of elements) {
    if (el.kind === 'table') table = el.table;
    const x = floatLeftPt(el);
    const w = floatWidthPt(el);
    if (el.kind === 'table' || x === undefined || w === undefined) {
      out.push(el);
      continue;
    }
    const gridWidth = table ? table.grid.reduce((sum, c) => sum + c, 0) : extentWidthPt;
    const left =
      contentWidthPt === undefined
        ? 0
        : table?.properties.alignment === 'center'
          ? (contentWidthPt - gridWidth) / 2
          : contentWidthPt - gridWidth;
    out.push(shiftFloatLeft(el, x - (left + gridWidth - x - w)));
  }
  return out;
}

/** A float's horizontal anchor, for the block kinds a sheet anchors. */
function floatLeftPt(el: BodyElement): number | undefined {
  const float =
    el.kind === 'chart'
      ? el.chart.float
      : el.kind === 'image'
        ? el.image.float
        : el.kind === 'shape'
          ? el.shape.float
          : undefined;
  return float?.posH?.offsetPt;
}

/** A float's own width, for the block kinds a sheet anchors. */
function floatWidthPt(el: BodyElement): number | undefined {
  if (el.kind === 'chart') return el.chart.width;
  if (el.kind === 'image') return el.image.width;
  if (el.kind === 'shape') return el.shape.width;
  return undefined;
}

/**
 * How far across a float shows: its anchor box (anchorBox) and, for a drawing
 * turned off the quarter its anchor rounds to, the corners its turn swings out
 * past that box. A turned float belongs to every band either reaches into —
 * measured by its unturned frame, the bar our probe x8i turns a quarter across
 * two pages was on the first page only, and Excel prints the rest of it on the
 * second.
 */
function floatSpanPt(el: BodyElement): { left: number; right: number } | undefined {
  const x = floatLeftPt(el);
  if (x === undefined) return undefined;
  const w = floatWidthPt(el) ?? 0;
  const turn = floatTurn(el);
  if (turn === undefined || turn % 21600000 === 0) return { left: x, right: x + w };
  const h = floatHeightPt(el);
  const anchored = anchorBox(x, 0, w, h, turn);
  const left = anchored.xPt ?? x;
  const theta = (turn / 60000) * (Math.PI / 180);
  const swing = (w * Math.abs(Math.cos(theta)) + h * Math.abs(Math.sin(theta))) / 2;
  const centre = x + w / 2;
  return {
    left: Math.min(left, centre - swing),
    right: Math.max(left + anchored.widthPt, centre + swing),
  };
}

/** A float's own height, for the block kinds a sheet anchors. */
function floatHeightPt(el: BodyElement): number {
  if (el.kind === 'chart') return el.chart.height;
  if (el.kind === 'image') return el.image.height;
  if (el.kind === 'shape') return el.shape.height;
  return 0;
}

/** A float's own rotation, for the block kinds a sheet turns. */
function floatTurn(el: BodyElement): number | undefined {
  if (el.kind === 'image') return el.image.rotation60k;
  if (el.kind === 'shape') return el.shape.transform?.rotation60k;
  return undefined;
}

/** The same block with its anchor moved `dx` right and `dy` down. */
function nudgeFloat(el: BodyElement, dx: number, dy: number): BodyElement {
  const moved = <T extends { float?: FloatAnchor }>(block: T): T => {
    const f = block.float;
    if (!f) return block;
    return {
      ...block,
      float: {
        ...f,
        ...(f.posH ? { posH: { ...f.posH, offsetPt: pt((f.posH.offsetPt ?? 0) + dx) } } : {}),
        ...(f.posV ? { posV: { ...f.posV, offsetPt: pt((f.posV.offsetPt ?? 0) + dy) } } : {}),
      },
    };
  };
  if (el.kind === 'chart') return { ...el, chart: moved(el.chart) };
  if (el.kind === 'image') return { ...el, image: moved(el.image) };
  if (el.kind === 'shape') return { ...el, shape: moved(el.shape) };
  return el;
}

/** The same block with its horizontal anchor measured from `by` points later. */
function shiftFloatLeft(el: BodyElement, by: number): BodyElement {
  if (by === 0) return el;
  const moved = <T extends { float?: FloatAnchor }>(block: T): T => ({
    ...block,
    float: {
      ...block.float!,
      posH: { ...block.float!.posH!, offsetPt: pt((block.float!.posH!.offsetPt ?? 0) - by) },
    },
  });
  if (el.kind === 'chart') return { ...el, chart: moved(el.chart) };
  if (el.kind === 'image') return { ...el, image: moved(el.image) };
  if (el.kind === 'shape') return { ...el, shape: moved(el.shape) };
  return el;
}

interface BandAxis {
  /** The shape's anchor along this axis, as the float stores it (unscaled). */
  readonly anchorOf: (s: ShapeBlock) => number | undefined;
  /** How far the shape reaches along this axis, in points. */
  readonly sizeOf: (s: ShapeBlock) => number;
  /** The same float with its anchor moved back by `by` (unscaled). */
  readonly shifted: (s: ShapeBlock, by: number) => ShapeBlock;
}

const ACROSS: BandAxis = {
  anchorOf: (s) => s.float?.posH?.offsetPt,
  sizeOf: (s) => s.width,
  shifted: (s, by) => ({
    ...s,
    float: {
      ...s.float!,
      posH: { ...s.float!.posH!, offsetPt: pt((s.float!.posH!.offsetPt ?? 0) - by) },
    },
  }),
};

const DOWN: BandAxis = {
  anchorOf: (s) => s.float?.posV?.offsetPt,
  sizeOf: (s) => s.height,
  shifted: (s, by) => ({
    ...s,
    float: {
      ...s.float!,
      posV: { ...s.float!.posV!, offsetPt: pt((s.float!.posV!.offsetPt ?? 0) - by) },
    },
  }),
};

function bandDrawings(
  shapes: ReadonlyArray<ShapeBlock>,
  printable: number,
  scale: number,
  axis: BandAxis = ACROSS,
): Array<Array<ShapeBlock>> {
  if (shapes.length === 0 || !(printable > 0)) return [shapes as Array<ShapeBlock>];
  const rightOf = (s: ShapeBlock): number => (axis.anchorOf(s) ?? 0) * scale + axis.sizeOf(s);
  const extent = Math.max(0, ...shapes.map(rightOf));
  const bandCount = Math.ceil(extent / printable);
  if (bandCount <= 1) return [shapes as Array<ShapeBlock>];
  const bands: Array<Array<ShapeBlock>> = Array.from({ length: bandCount }, () => []);
  for (const shape of shapes) {
    const anchor = axis.anchorOf(shape);
    const left = (anchor ?? 0) * scale;
    const right = left + axis.sizeOf(shape);
    const first = Math.max(0, Math.min(bandCount - 1, Math.floor(left / printable)));
    // EVERY band the drawing reaches into, not just the one it starts in. A
    // group box 209pt wide anchored 46pt before the boundary is on both pages —
    // clipped at the edge of the first and continuing from the edge of the
    // second, which is exactly what the reference draws. Assigned to one band
    // only, its far half and every caption inside it fell off the document.
    const last = Math.max(first, Math.min(bandCount - 1, Math.ceil(right / printable) - 1));
    for (let band = first; band <= last; band++) {
      if (!shape.float || anchor === undefined) {
        bands[band]!.push(shape);
        continue;
      }
      // A continuation carries the drawing's FRAME and not its text. The label
      // is anchored at the drawing's left edge, which is back in the band the
      // drawing started in — it was printed there, and printing it again puts
      // the same caption on two pages. The reference clips the drawing at the
      // band boundary instead, which needs a clip rectangle the page model does
      // not have; dropping the repeat is the part of that we can honour.
      const { text: _text, ...frame } = shape;
      // …and a continuation with neither text, outline nor fill draws nothing
      // at all: the caption's own box is invisible once its text stays behind.
      if (band !== first && !frame.line && frame.fill.kind === 'none') continue;
      bands[band]!.push(axis.shifted(band === first ? shape : frame, (band * printable) / scale));
    }
  }
  return bands.filter((b) => b.length > 0);
}

/**
 * §20.5.2.35 — a sheet's drawings paint one over another in the order given,
 * each as one thing, whatever kind it is: give each floating chart, picture and
 * shape its place as the float's z-order, which the page paints by.
 *
 * @param drawings The sheet's drawings, in the order they paint; stamped in place.
 */
function stackInOrder(drawings: Array<BodyElement>): void {
  drawings.forEach((el, zOrder) => {
    if (el.kind === 'chart' && el.chart.float) {
      drawings[zOrder] = { ...el, chart: { ...el.chart, float: { ...el.chart.float, zOrder } } };
    } else if (el.kind === 'image' && el.image.float) {
      drawings[zOrder] = { ...el, image: { ...el.image, float: { ...el.image.float, zOrder } } };
    } else if (el.kind === 'shape' && el.shape.float) {
      drawings[zOrder] = { ...el, shape: { ...el.shape, float: { ...el.shape.float, zOrder } } };
    }
  });
}

/**
 * §20.5.2.35 — the float a drawing's anchor asks for: pinned at the point the
 * anchor names, measured from the page margin, wrapping nothing.
 *
 * A chart or a picture placed in the FLOW instead lands at the left margin,
 * below every block before it, and on whatever page that turns out to be:
 * simple-monthly-budget.xlsx anchors its chart beside the summary on page one
 * and we printed it alone on page two, a third of the way in from the left.
 * Shapes have floated at their anchors since W2; these two never did.
 *
 * No anchor (an `absoluteAnchor`, or a reader that gave none) ⇒ no float, and
 * the block keeps the flow placement it has always had.
 */
function anchorFloat(
  xPt: number | undefined,
  yPt: number | undefined,
  scale: number,
): { float?: FloatAnchor } {
  if (xPt === undefined || yPt === undefined) return {};
  return {
    float: {
      wrap: 'none',
      posH: { relativeFrom: 'margin', offsetPt: pt(xPt * scale) },
      posV: { relativeFrom: 'margin', offsetPt: pt(yPt * scale) },
    },
  };
}

/** Every control that carries geometry, as the shapes that draw it. */
function controlShapeBlocks(
  formControls: ReadonlyArray<SheetFormControl> | undefined,
  activeXControls: ReadonlyArray<SheetActiveXControl> | undefined,
): Array<ShapeBlock> {
  const out: Array<ShapeBlock> = [];
  for (const c of formControls ?? []) {
    if (!c.box) continue;
    out.push(
      ...controlShapes(
        c.box,
        formControlGlyph(c.objectType),
        // Its CAPTION, never its name: the name is an internal id, and drawing
        // it put "CheckBox28" over the form's own text forty times
        // (45540_form_Header.xlsx).
        c.caption,
        c.checked === true,
        c.fontSizePt ?? DEFAULT_FORM_CONTROL_PT,
      ),
    );
  }
  for (const c of activeXControls ?? []) {
    if (!c.box) continue;
    const on = c.value === '1' || c.value?.toLowerCase() === 'true';
    out.push(
      ...controlShapes(
        c.box,
        activeXGlyph(c.type),
        // Its Caption property, and nothing else. `<control name>` is the
        // shape's identifier — Excel shows it in the name box, never on the
        // page — and falling back to it printed "CheckBox28" over the form's own
        // text forty times (45540_form_Header.xlsx, whose boxes have no
        // caption at all).
        c.caption,
        on,
        DEFAULT_ACTIVEX_CONTROL_PT,
      ),
    );
  }
  return out;
}

// Form controls (W8) as a "Form controls" section after the grid: a bold heading
// then one line per control with a type-appropriate ASCII affordance and state —
// a checkbox/option button shows its checked state, a spin/scroll its value.
// Only for controls whose drawing carries no geometry; one that knows where it
// belongs is drawn there instead (see {@link controlShapes}).
function formControlBlocks(controls: ReadonlyArray<SheetFormControl>): Array<BodyElement> {
  const listed = controls.filter((c) => c.box === undefined);
  if (listed.length === 0) return [];
  const out: Array<BodyElement> = [
    {
      kind: 'paragraph',
      paragraph: { properties: {}, runs: [{ text: 'Form controls', properties: { bold: true } }] },
    },
  ];
  for (const c of listed) {
    out.push({
      kind: 'paragraph',
      paragraph: { properties: {}, runs: [{ text: formControlLabel(c), properties: {} }] },
    });
  }
  return out;
}

function formControlLabel(c: SheetFormControl): string {
  const name = c.name ?? c.objectType ?? 'Control';
  switch ((c.objectType ?? '').toLowerCase()) {
    case 'checkbox':
      return `${c.checked ? '[x]' : '[ ]'} ${name}`;
    case 'radio':
      return `${c.checked ? '(o)' : '( )'} ${name}`;
    case 'buttons':
      return `[ ${name} ]`;
    case 'spin':
    case 'scroll':
      return c.value !== undefined ? `${name} (value ${c.value})` : name;
    case 'drop':
    case 'list':
      return `${name} (list)`;
    default:
      return c.objectType ? `${name} (${c.objectType})` : name;
  }
}

// ActiveX controls (W10) as an "ActiveX controls" section after the grid — one
// line per control with a type-appropriate ASCII affordance and the visible
// state read from its property bag.
function activeXBlocks(controls: ReadonlyArray<SheetActiveXControl>): Array<BodyElement> {
  const listed = controls.filter((c) => c.box === undefined);
  if (listed.length === 0) return [];
  const out: Array<BodyElement> = [
    {
      kind: 'paragraph',
      paragraph: {
        properties: {},
        runs: [{ text: 'ActiveX controls', properties: { bold: true } }],
      },
    },
  ];
  for (const c of listed) {
    out.push({
      kind: 'paragraph',
      paragraph: { properties: {}, runs: [{ text: activeXLabel(c), properties: {} }] },
    });
  }
  return out;
}

function activeXLabel(c: SheetActiveXControl): string {
  const label = c.caption && c.caption.length > 0 ? c.caption : c.type;
  const on = c.value === '1' || c.value?.toLowerCase() === 'true';
  switch (c.type) {
    case 'checkbox':
      return `${on ? '[x]' : '[ ]'} ${label}`;
    case 'option':
      return `${on ? '(o)' : '( )'} ${label}`;
    case 'button':
    case 'toggle':
      return `[ ${label} ]`;
    case 'textbox':
      return `[ ${c.value ?? c.caption ?? ''} ]`;
    case 'combo':
    case 'list':
      return `${label} (list)`;
    case 'spin':
    case 'scroll':
      return c.value !== undefined ? `${label} (value ${c.value})` : label;
    case 'label':
      return c.caption ?? 'Label';
    default:
      return label;
  }
}

// Expand the first sheet's <headerFooter> into header/footer bands and attach them
// to its section (creating a minimal section when the sheet has no custom page
// geometry). The section is returned unchanged when there is no header/footer.
/**
 * How far the sheet's drawings reach from its origin, or undefined when it has
 * none. Fit-to-page has to fit them as well as the cells: a drawing anchored
 * past the last value is still printed, and on a sheet whose values sit in a
 * handful of cells it is the drawing that decides the page.
 */
function drawingReachPt(
  ws: Sheet,
  notesShown: boolean,
  screen: boolean,
): { widthPt: number; heightPt: number } | undefined {
  let widthPt = 0;
  let heightPt = 0;
  // What does not print reaches nothing on paper (§20.5.2.3).
  for (const [i, shape] of (ws.shapes ?? []).entries()) {
    if (!screen && ws.screenOnlyShapes?.has(i)) continue;
    const box = shapeAnchorBox(shape);
    widthPt = Math.max(widthPt, (box.xPt ?? 0) + box.widthPt);
    heightPt = Math.max(heightPt, (box.yPt ?? 0) + box.heightPt);
  }
  // Charts and pictures are printed too, and only the SHAPES were measured —
  // so a sheet whose only drawing is a chart reported no extent at all, and
  // 57362.xlsx's chart hung 350pt off the right edge of a page the grid alone
  // said needed no splitting.
  for (const c of ws.charts ?? []) {
    if (c.screenOnly && !screen) continue;
    widthPt = Math.max(widthPt, (c.xPt ?? 0) + c.widthPt);
    heightPt = Math.max(heightPt, (c.yPt ?? 0) + c.heightPt);
  }
  for (const p of ws.images ?? []) {
    if (p.screenOnly && !screen) continue;
    const box = anchorBox(p.xPt, p.yPt, p.widthPt, p.heightPt, p.rotation60k);
    widthPt = Math.max(widthPt, (box.xPt ?? 0) + box.widthPt);
    heightPt = Math.max(heightPt, (box.yPt ?? 0) + box.heightPt);
  }
  // …and so is a note the sheet shows, where it is drawn — the shadow it
  // casts included. Past the last used column, a note no grid reached out to
  // fell off the image, and on a sheet that reads from the right off its edge.
  for (const c of notesShown ? (ws.comments ?? []) : []) {
    if (!c.shown) continue;
    widthPt = Math.max(widthPt, c.shown.xPt + c.shown.widthPt + NOTE_SHADOW_PT);
    heightPt = Math.max(heightPt, c.shown.yPt + c.shown.heightPt + NOTE_SHADOW_PT);
  }
  return widthPt > 0 || heightPt > 0 ? { widthPt, heightPt } : undefined;
}

/**
 * `<printOptions horizontalCentered/verticalCentered>` centres what is PRINTED,
 * and a drawing is printed. We centred the table only, which leaves a drawing
 * at its raw offset — and on a sheet whose cells are all empty there is no
 * table to centre at all: bnc762542.xlsx asks for both axes and its callout sat
 * some 280pt left of where the reference puts it, matching the file's own
 * numbers exactly but ignoring the request that moves them.
 */
function centreShape(
  shape: ShapeBlock,
  worksheet: ParsedWorksheet,
  extent: { widthPt: number; heightPt: number } | undefined,
  scale: number,
): ShapeBlock {
  const options = worksheet.printOptions;
  if (!extent || (!options?.horizontalCentered && !options?.verticalCentered)) return shape;
  const section = sectionFromWorksheet(worksheet);
  const size = section.pageSize;
  const margins = section.margins;
  if (!size || !margins) return shape;
  // A sheet that reads from the right is centred against its table instead,
  // where its drawings are mirrored (mirrorDrawings).
  const dx =
    options.horizontalCentered && worksheet.rightToLeft !== true
      ? (size.width - margins.left - margins.right - extent.widthPt * scale) / 2
      : 0;
  const dy = options.verticalCentered
    ? (size.height - margins.top - margins.bottom - extent.heightPt * scale) / 2
    : 0;
  if (dx <= 0 && dy <= 0) return shape;
  const posH = shape.float?.posH;
  const posV = shape.float?.posV;
  if (!shape.float) return shape;
  return {
    ...shape,
    float: {
      ...shape.float,
      ...(posH && dx > 0 ? { posH: { ...posH, offsetPt: pt((posH.offsetPt ?? 0) + dx) } } : {}),
      ...(posV && dy > 0 ? { posV: { ...posV, offsetPt: pt((posV.offsetPt ?? 0) + dy) } } : {}),
    },
  };
}

/**
 * A drawing at the sheet's print scale: its box and the point it floats at
 * shrink together, exactly as the grid beneath them does. Returns the shape
 * untouched at 1.0 so an unscaled sheet stays byte-identical.
 */
function scaleShape(shape: ShapeBlock, scale: number): ShapeBlock {
  if (!(scale > 0) || scale >= 0.999) return shape;
  const offset = (o: { readonly offsetPt?: Pt } | undefined): number | undefined =>
    o?.offsetPt === undefined ? undefined : o.offsetPt * scale;
  const posH = shape.float?.posH;
  const posV = shape.float?.posV;
  return {
    ...scaledShape(shape, scale),
    ...(shape.float
      ? {
          float: {
            ...shape.float,
            ...(posH ? { posH: { ...posH, ...withOffset(offset(posH)) } } : {}),
            ...(posV ? { posV: { ...posV, ...withOffset(offset(posV)) } } : {}),
          },
        }
      : {}),
  };
}

function withOffset(value: number | undefined): { offsetPt?: Pt } {
  return value === undefined ? {} : { offsetPt: pt(value) };
}

/**
 * The sheet's header/footer bands, registered under ids of this sheet's own.
 *
 * The map is document-level and the ids used to be fixed, so a second sheet
 * overwrote the first's bands and every section pointed at the last one — in
 * practice only the first sheet's header survived, because only its section
 * carried the references. formats.xlsx puts the sheet name and page number on
 * all five of its pages and we printed them on one.
 */
function withHeaderFooter(
  section: SectionProperties,
  ws: SheetDoc['sheets'][number],
  headersFooters: Map<string, ReadonlyArray<BodyElement>>,
  sheetIdx: number,
  context: HeaderFooterContext,
  ofPages: boolean,
): SectionProperties {
  const headerRel = `${HEADER_REL}${sheetIdx}`;
  const footerRel = `${FOOTER_REL}${sheetIdx}`;
  const hf = ws.grid.headerFooter;
  if (!hf || (!hf.oddHeader && !hf.oddFooter)) return section;
  const headers: Array<HeaderFooterReference> = [];
  const footers: Array<HeaderFooterReference> = [];
  if (hf.oddHeader) {
    const content = buildHeaderFooterContent(hf.oddHeader, ws.name, {
      ...context,
      ...(ofPages ? { ofPage: 'header' } : {}),
    });
    if (content.length > 0) {
      headersFooters.set(headerRel, resolveBodyStyles(content, EMPTY_STYLE_SHEET));
      headers.push({ type: 'default', relationshipId: headerRel });
    }
  }
  if (hf.oddFooter) {
    const content = buildHeaderFooterContent(hf.oddFooter, ws.name, {
      ...context,
      ...(ofPages ? { ofPage: 'footer' } : {}),
    });
    if (content.length > 0) {
      headersFooters.set(footerRel, resolveBodyStyles(content, EMPTY_STYLE_SHEET));
      footers.push({ type: 'default', relationshipId: footerRel });
    }
  }
  if (headers.length === 0 && footers.length === 0) return section;
  return { ...section, headers, footers };
}
