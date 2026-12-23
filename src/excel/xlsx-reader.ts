// XLSX reader (ir-design §7 + E-SHEET): bytes → SheetDoc → FlowDoc. The reader
// builds the SpreadsheetML IR node (readXlsxToSheetDoc) — a workbook of grid
// sheets with its style table, shared strings, defined names and resolved
// charts — and the print model projects it to flow blocks (projectSheetDoc).
// Document-derived state only; caller conversion options stay with the
// converter/facade.

import type { WorkbookColors } from '@/excel/styles-parser';
import type { Chart, DocumentInfo } from '@/core/document-model';
import type { CoreProperties, Relationship } from '@/core/opc';
import type { ChartTextDefaults } from '@/core/drawingml/chart-text';
import type { ThemeFonts } from '@/core/drawingml/theme-parser';
import type { PoNode } from '@/core/po-helpers';
import type { DocumentReader, ReadResult } from '@/core/ir/adapters';
import type { FlowDoc } from '@/core/ir/flow';
import type { Loss } from '@/core/ir/loss';
import type { ResourceId } from '@/core/ir';
import type {
  Sheet,
  SheetActiveXControl,
  SheetChartRef,
  SheetComment,
  SheetDoc,
  SheetExternalBook,
  SheetFormControl,
  SheetHyperlink,
  SheetImageRef,
  SheetNoteBox,
  SheetSlicer,
  SheetSlicerItem,
  SheetTheme,
} from '@/core/ir/sheet';
import type {
  ExcelTable,
  MergedRange,
  ParsedWorksheet,
  PivotTable,
  WorksheetCell,
  XlsxStyles,
} from '@/core/spreadsheet-model';
import type { TableFilterColumn } from '@/excel/table-parser';
import type { VmlAnchor, VmlNote, VmlPicture, VmlShapeBox } from '@/excel/vml-drawing';
import type { SlicerCacheDef, SlicerDef } from '@/excel/slicer-parser';

import type { SheetShape } from '@/excel/sheet-shape-parser';
import type { ProjectSheetOptions } from '@/excel/sheet-to-flow';
import type { ChartHost } from '@/core/drawingml/chart-parser';
import type { BulletPictures } from '@/core/drawingml/picture-bullet';
import type { TellUndrawn } from '@/core/drawingml/shape-losses';
import { FEATURES, ResourceStore } from '@/core/ir';
import { detectImageFormat } from '@/core/images';
import { metafileOf } from '@/core/metafile/read';
import { OpcPackage, isOoxmlRel, parseCoreProperties } from '@/core/opc';
import {
  EMPTY_XLSX_STYLES,
  parseAreaRef,
  parseSharedStrings,
  parseWorkbook,
  parseWorksheet,
  parseXlsxStyles,
} from '@/excel';
import { bytesInclude, packageHasPart } from '@/core/bytes';
import { chartCellSource, workbookPrinter } from '@/excel/chart-cells';
import { parseChartShapes } from '@/excel/chart-shape-parser';
import { DEFAULT_WORKBOOK_COLORS } from '@/excel/styles-parser';
import { langOfCharset } from '@/core/fonts/scripts';
import { OLD_THEME_RULE_GREY, isOfOffice2007 } from '@/core/drawingml/chart-parser';
import { noDiagramOverrideLoss } from '@/pptx/slide-parser';
import { tellOnce } from '@/core/drawingml/shape-losses';
import { unreadChartLoss } from '@/core/drawingml/chart-losses';
import { parseChartPart } from '@/core/drawingml/chart-part';
import { bulletPictures } from '@/core/drawingml/picture-bullet';
import { OFFICE_2023_THEME_PALETTE, makeColorResolver } from '@/core/drawingml/colors';
import {
  parseTheme,
  parseThemeEffectStyles,
  parseThemeFillStyles,
  parseThemeFonts,
  parseThemeLineWidths,
} from '@/core/drawingml/theme-parser';
import {
  anchorBox,
  legacyShapePlaces,
  makeColWidthPt,
  makeRowHeightPt,
  parseSheetDrawing,
} from '@/excel/sheet-drawing';
import { parseCellRef } from '@/excel/cell-reference';
import { parseTablePartFull } from '@/excel/table-parser';
import { parsePivotTablePart } from '@/excel/pivot-table-parser';
import { parseSlicerCachePart, parseSlicerPart } from '@/excel/slicer-parser';
import { parseLegacyComments, parsePersons, parseThreadedComments } from '@/excel/comments-parser';
import { parseFormControlProps } from '@/excel/form-control-parser';
import { parseVmlDrawing } from '@/excel/vml-drawing';
import { parsePrinterSettings } from '@/excel/printer-settings';
import { parseRichValueText } from '@/excel/rich-value';
import {
  activeXBinRelId,
  activeXType,
  activeXTypeFromPart,
  parseActiveX,
  parseActiveXBin,
} from '@/excel/activex-parser';
import { leftOfDrawing } from '@/excel/drawing-leftovers';
import {
  parseDiagramFrames,
  parseDiagramShapes,
  parseSheetShapes,
} from '@/excel/sheet-shape-parser';

import { projectSheetDoc } from '@/excel/sheet-to-flow';
import { calculateOnOpening, isUndated } from '@/excel/calculate-on-opening';
import { columnUnitTwips, resolveCellText } from '@/excel/print-model';
import { resolveTableStyleFormat } from '@/excel/table-style';
import { INDEXED_COLORS } from '@/core/indexed-colors';

const WORKBOOK_PART = 'xl/workbook.xml';
const SHARED_STRINGS_PART = 'xl/sharedStrings.xml';
const STYLES_PART = 'xl/styles.xml';
const CORE_PROPS_PART = 'docProps/core.xml';
const METADATA_PART = 'xl/metadata.xml';
const RICH_VALUE_STRUCTURE_PART = 'xl/richData/rdrichvaluestructure.xml';
const RICH_VALUE_PART = 'xl/richData/rdrichvalue.xml';
// MS relationship type tails for slicer parts (E-SHEET SV2). The worksheet
// references its slicer parts; the workbook references the slicer caches.
const SLICER_REL_TAIL = '/slicer';
const SLICER_CACHE_REL_TAIL = '/slicerCache';
// Threaded comments + their person directory live in the MS 2017 namespace, so
// they match by relationship-type tail rather than the OOXML transitional helper.
const THREADED_COMMENTS_REL_TAIL = '/threadedComment';
const PERSON_REL_TAIL = '/person';
// A slicer over a huge column is bounded so a crafted file cannot blow up the box.
const MAX_SLICER_ITEMS = 256;

// §18.3.1.19 <control> resolves to either a ctrlProps part (a form control) or
// an activeX#.xml one; the target path is what tells them apart.
const ACTIVEX_PART = /^xl\/activeX\//i;

// A table's location, header depth and value filters — indexed by the table's
// numeric id so a slicer's <tableSlicerCache> can resolve its column's values
// (E-SHEET SV2). Reader-internal; not part of the persisted grid model.
interface TableLoc {
  readonly cells: ReadonlyArray<WorksheetCell>;
  readonly ref: MergedRange;
  readonly headerRows: number;
  readonly filters: ReadonlyArray<TableFilterColumn>;
}

/**
 * Read a `.xlsx` and project it to a {@link FlowDoc} in one step:
 * {@link readXlsxToSheetDoc} then {@link projectSheetDoc}.
 *
 * Parsing itself is lossless — SpreadsheetML maps cleanly onto the sheet IR.
 * The losses come from the projection: the print model's defence-in-depth caps
 * (grid size, per-sheet text budget, sparkline range) clip pathological sheets,
 * and each clip is reported rather than applied in silence.
 *
 * @param xlsx    The `.xlsx` (OPC ZIP) bytes.
 * @param options Projection knobs (the W9 reference date).
 * @returns The flow document plus whatever the projection had to clip.
 */
export function readXlsx(xlsx: Uint8Array, options: ProjectSheetOptions = {}): ReadResult<FlowDoc> {
  // The reader owns the sink so the report cannot be split across callers.
  const losses: Array<Loss> = [];
  const sheets = readXlsxToSheetDoc(xlsx, losses, options.now);
  const doc = projectSheetDoc(sheets, { ...options, losses });
  return { doc, losses };
}

/**
 * Read a `.xlsx` into the {@link SheetDoc} SpreadsheetML IR node. Everything that
 * needs the OPC package — workbook/worksheet/styles/shared-string parsing, chart
 * and drawing resolution, tables, pivots, slicers, hyperlinks, comments and
 * controls — happens here; the SheetDoc → FlowDoc projection (sheet-to-flow) is
 * then a pure transform.
 *
 * @param xlsx   The `.xlsx` (OPC ZIP) bytes.
 * @param losses Collects what the workbook holds and the tree has no place for.
 * @param now    The day `TODAY()` is in a workbook whose formulas have no results yet.
 * @returns The parsed spreadsheet IR tree.
 * @throws Error when `xl/workbook.xml` is missing or the workbook has no sheets.
 */
export function readXlsxToSheetDoc(
  xlsx: Uint8Array,
  losses: Array<Loss> = [],
  now?: Date,
): SheetDoc {
  const pkg = OpcPackage.open(xlsx);
  const workbookData = pkg.getPart(WORKBOOK_PART);
  if (!workbookData) throw new Error('Not a valid xlsx: missing xl/workbook.xml');
  const workbook = parseWorkbook(workbookData);
  const { sheets, date1904, definedNames, office2007, themeVersion } = workbook;
  const { calculation, externalBooks } = workbook;
  if (sheets.length === 0) throw new Error('xlsx has no sheets');

  const workbookRels = pkg.getPartRelationships(WORKBOOK_PART);
  // §18.8.3 `<color theme="N">` resolves against the workbook theme, and Excel
  // writes it for anything picked from the standard palette. Without the theme
  // those colours parse to nothing at all: tdf171828.xlsx styles its whole
  // header block `theme="2" tint="-0.5"` and every one of those fills came out
  // unpainted. Same palette the charts and table styles already resolve against.
  const themePalette = buildThemePalette(pkg, workbookRels);
  // …and the theme as it is, for a workbook written from this one.
  const resources = new ResourceStore();
  const theme = storedTheme(pkg, workbookRels, resources, themeVersion);

  // A cell can store a legacy error and point at the real value in the rich-value
  // table (§18.3.1.4 `vm`). Workbook-scoped: resolved once, applied per sheet.
  const richValueText = parseRichValueText(
    pkg.getPart(METADATA_PART),
    pkg.getPart(RICH_VALUE_STRUCTURE_PART),
    pkg.getPart(RICH_VALUE_PART),
  );

  const stylesData = pkg.getPart(STYLES_PART);
  const styles = stylesData ? parseXlsxStyles(stylesData, themePalette) : EMPTY_XLSX_STYLES;
  // What a colour outside the style table can point at: a run's of a text, a note's.
  const colors: WorkbookColors = {
    theme: themePalette,
    indexed: styles.palette ?? DEFAULT_WORKBOOK_COLORS.indexed,
  };
  const sharedStringsData = pkg.getPart(SHARED_STRINGS_PART);
  // texts feed every consumer (round-trip, value resolution); runs (W6) carry
  // per-run rich formatting for the strings that have it.
  const { texts: sharedStrings, runs: sharedStringRuns } = sharedStringsData
    ? parseSharedStrings(sharedStringsData, colors)
    : { texts: [] as ReadonlyArray<string>, runs: [] as ReadonlyArray<undefined> };
  // §18.3.1.13 — what a drawing's anchor counts its columns in: the grid's own
  // unit, so that it lands on the cells the grid draws (columnUnitTwips).
  const colUnit = columnUnitTwips(styles);
  // Threaded-comment authors (E-SHEET W7): xl/persons/person.xml maps person ids
  // to display names. Workbook-scoped, resolved once and shared across sheets.
  const persons = new Map<string, string>();
  for (const rel of workbookRels) {
    if (!rel.type.endsWith(PERSON_REL_TAIL)) continue;
    const part = pkg.resolveRelatedPart(WORKBOOK_PART, rel);
    if (part) for (const [id, name] of parsePersons(part.data)) persons.set(id, name);
  }
  // Charts keyed by their part path (globally unique across sheets); the
  // theme-backed resolver mirrors the docx reader's so schemeClr references in
  // charts resolve to the workbook's actual accents.
  const chartData = new Map<string, Chart>();
  const palette = buildThemePalette(pkg, workbookRels);
  const resolveColor = makeColorResolver(palette);
  // §20.1.4.2.19 `<a:lnRef idx>` indexes the theme's line styles for its width.
  const themeLineWidths = buildThemeLineWidths(pkg, workbookRels);
  // §18.4.1 — the Normal font's character set says the book's language.
  const bookLang = langOfCharset(styles.fonts[0]?.charset);
  const chartHost: ChartHost = {
    themeLineWidths: themeLineWidths.length > 0 ? themeLineWidths : OFFICE_2023_LINE_WIDTHS,
    ...(bookLang !== undefined ? { eastAsianLang: bookLang } : {}),
    // A book that says nothing of it is 2007's by its application's version (our probe ch12).
    office2007: office2007 || isOfOffice2007(pkg),
    isWorkbook: true,
    ...(themeVersion !== undefined && themeVersion <= OFFICE_2010_THEME_VERSION
      ? { autoRuleGrey: OLD_THEME_RULE_GREY }
      : {}),
  };
  const themeFillStyles = buildThemeFillStyles(pkg, workbookRels);
  const themeEffectStyles = buildThemeEffectStyles(pkg, workbookRels);
  // §21.2.2.216 — the text a chart leaves unsaid, as Excel sets it (chart-text):
  // in the theme's minor font, never the Normal style's. A workbook without a
  // theme part has Calibri when its Normal font is a plain Calibri, and Office
  // 2023's Aptos Narrow when it is anything else — a Calibri marked as the
  // theme's minor font (`<scheme val="minor"/>`) included, which Excel sets in
  // Aptos Narrow in the cells as well.
  const themeFonts = buildThemeFonts(pkg, workbookRels);
  const normalFont = styles.fonts[0];
  const chartText: ChartTextDefaults = themeFonts
    ? { themeFonts, ...(themeFonts.minor.latin ? { family: themeFonts.minor.latin } : {}) }
    : {
        family:
          normalFont?.name?.trim().toLowerCase() === 'calibri' && normalFont.scheme === undefined
            ? 'Calibri'
            : 'Aptos Narrow',
      };
  const sheetsOut: Array<Sheet> = [];
  // Embedded files (`<oleObject progId="Package">` and friends) that no page can
  // show: counted here and reported once, rather than dropped in silence.
  let embeddedObjects = 0;
  // §20.5.2.x pictures whose bytes are neither a raster nor a metafile we can
  // play: a PICT, a broken EMF. They anchor and reserve their space, and then draw
  // nothing; counted here and reported once, rather than dropped in silence.
  let metafilePictures = 0;
  // What the drawings say that the tree has no place for (leftOfDrawing).
  const unwritten = new Set<string>();
  // §SV2 slicer-resolution state: tables indexed by id (a slicer's
  // tableSlicerCache may reference a table on another sheet) and the slicer parts
  // found per OUTPUT sheet — both consumed after the loop, once all tables index.
  const tableIndex = new Map<number, TableLoc>();
  const pendingSlicers: Array<{ outIdx: number; defs: ReadonlyArray<SlicerDef> }> = [];
  let activeSheet = 0;
  for (let sheetIdx = 0; sheetIdx < sheets.length; sheetIdx++) {
    const sheet = sheets[sheetIdx]!;
    const sheetRel = workbookRels.find((r) => r.id === sheet.relationshipId);
    if (!sheetRel) continue;
    const resolved = pkg.resolveRelatedPart(WORKBOOK_PART, sheetRel);
    if (!resolved) continue;
    let worksheet = parseWorksheet(resolved.data, themePalette);
    worksheet = withPrinterPageSetup(
      worksheet,
      pkg,
      resolved.path,
      pkg.getPartRelationships(resolved.path),
    );
    // §18.3.1.99 — a chart sheet is printed landscape unless it, or the
    // printer settings it keeps, say otherwise: 47813.xlsx's chart is laid out
    // for a landscape Letter page and came out on a portrait one, cut off.
    if (worksheet.chartSheet && worksheet.pageSetup?.orientation === undefined) {
      worksheet = {
        ...worksheet,
        pageSetup: { ...worksheet.pageSetup, orientation: 'landscape' },
      };
    }
    worksheet = withRichValues(worksheet, richValueText);

    // §20.5: the sheet's drawing part — resolve chart frames, pictures and shapes
    // here; the projection emits a block per frame after the grid (W1 pictures,
    // W2 shapes).
    const charts: Array<SheetChartRef> = [];
    const images: Array<SheetImageRef> = [];
    const shapes: Array<SheetShape> = [];
    let legacyPlaces: ReadonlyMap<string, number> = new Map();
    if (worksheet.drawingRelId) {
      const wsRels = pkg.getPartRelationships(resolved.path);
      const drawingRel = wsRels.find((r) => r.id === worksheet.drawingRelId);
      const drawing = drawingRel ? pkg.resolveRelatedPart(resolved.path, drawingRel) : undefined;
      if (drawing) {
        losses.push(...unreadOf(pkg, drawing, `sheet "${sheet.name}"`));
        for (const what of leftOfDrawing(drawing.data)) unwritten.add(what);
        if (worksheet.oleObjects) legacyPlaces = legacyShapePlaces(drawing.data);
        const {
          charts: chartRefs,
          pictures,
          linked,
        } = parseSheetDrawing(drawing.data, drawing.path, pkg, worksheet, colUnit);
        for (const ref of chartRefs) {
          charts.push({
            chartPartPath: ref.chartPartPath,
            widthPt: ref.widthPt,
            heightPt: ref.heightPt,
            xPt: ref.xPt,
            yPt: ref.yPt,
            ...(ref.anchor ? { anchor: ref.anchor } : {}),
            ...(ref.screenOnly ? { screenOnly: true as const } : {}),
            order: ref.order,
          });
        }
        for (const pic of pictures) {
          const bytes = pkg.getPart(pic.imagePartPath);
          if (!bytes) continue;
          if (detectImageFormat(bytes) === null && !isPlayable(bytes)) metafilePictures++;
          images.push({
            resourceId: resources.put(bytes),
            widthPt: pic.widthPt,
            heightPt: pic.heightPt,
            xPt: pic.xPt,
            yPt: pic.yPt,
            ...(pic.screenOnly ? { screenOnly: true as const } : {}),
            ...(pic.rotation60k !== undefined ? { rotation60k: pic.rotation60k } : {}),
            ...(pic.flipH ? { flipH: true as const } : {}),
            ...(pic.flipV ? { flipV: true as const } : {}),
            ...(pic.crop ? { crop: pic.crop } : {}),
            ...(pic.anchor ? { anchor: pic.anchor } : {}),
            ...(pic.altText !== undefined ? { altText: pic.altText } : {}),
            ...(pic.link ? { link: pic.link } : {}),
            order: pic.order,
          });
        }
        if (linked > 0) {
          losses.push({
            severity: 'dropped',
            feature: FEATURES.images,
            detail: `${linked} picture(s) the file only names, outside of it, are not read`,
            where: `sheet "${sheet.name}"`,
          });
        }
        // xdr:sp shapes and xdr:cxnSp connectors (W2). The shared DrawingML readers need the
        // preserveOrder PoNode tree, so shapes parse the drawing a second time —
        // gated on a shape open tag (`:sp>`/`:sp `) so chart/picture-only drawings
        // skip it (xdr:spPr / xdr:grpSp do not match).
        if ([':sp>', ':sp ', ':cxnSp>', ':cxnSp '].some((t) => bytesInclude(drawing.data, t))) {
          const parsed = parseSheetShapes(
            drawing.data,
            worksheet,
            resolveColor,
            themeLineWidths,
            themeFillStyles,
            themeEffectStyles,
            colUnit,
            themeFonts,
            ...picturesOf(pkg, drawing.path, resources, losses),
            pkg.getPartRelationships(drawing.path),
          );
          shapes.push(...parsed);
        }
        // A SmartArt diagram is four parts of DESCRIPTION — data, layout, quick
        // style, colours — that a reader is meant to lay out itself, and nobody
        // outside Office does. The producer therefore also writes what it drew,
        // as plain DrawingML under `dsp:`, reachable by a `diagramDrawing`
        // relationship on the drawing part. tdf83671_SmartArt_import.xlsx draws
        // three nested circles there and we drew nothing at all.
        //
        // A frame is paired with the drawing at its own index: the relationship
        // names no frame, and a producer writes them in step.
        const frames = parseDiagramFrames(drawing.data, worksheet, colUnit);
        if (frames.length > 0) {
          const drawingRels = pkg.getPartRelationships(drawing.path);
          const dsp = drawingRels.filter((r) => r.type.endsWith('/diagramDrawing'));
          frames.forEach((frame, i) => {
            const rel = dsp[i];
            const part = rel ? pkg.resolveRelatedPart(drawing.path, rel) : undefined;
            if (!part) {
              losses.push(noDiagramOverrideLoss(`sheet "${sheet.name}"`));
              return;
            }
            const drawn = parseDiagramShapes(
              part.data,
              frame,
              resolveColor,
              themeLineWidths,
              themeFillStyles,
              themeEffectStyles,
              themeFonts,
              ...picturesOf(pkg, part.path, resources, losses),
            );
            // As a group's members have their places (groupMembers).
            const placed = drawn.map(
              (shape, k): SheetShape => ({
                shape,
                order: frame.order + (k + 1) / (drawn.length + 1),
                screenOnly: false,
                ...(frame.anchor ? { anchor: frame.anchor } : {}),
              }),
            );
            shapes.push(...placed);
          });
        }
      }
    }
    // §18.5: the sheet's table parts — resolve each relationship to its
    // tableN.xml, parse it, and resolve its named style to fill colours against
    // the workbook accent (E-SHEET SC3). The projection applies banded shading.
    let tables: Array<ExcelTable> | undefined;
    if (worksheet.tablePartRelIds && worksheet.tablePartRelIds.length > 0) {
      const wsRels = pkg.getPartRelationships(resolved.path);
      const resolvedTables: Array<ExcelTable> = [];
      for (const rid of worksheet.tablePartRelIds) {
        const rel = wsRels.find((r) => r.id === rid);
        const part = rel ? pkg.resolveRelatedPart(resolved.path, rel) : undefined;
        const full = part ? parseTablePartFull(part.data) : undefined;
        if (!full) continue;
        resolvedTables.push(
          withTableStyle(resolveTableStyle(full.table, palette), styles, themePalette),
        );
        // Index the table by id so a slicer can resolve its column (E-SHEET SV2).
        if (full.id !== undefined) {
          tableIndex.set(full.id, {
            cells: worksheet.cells,
            ref: full.table.ref,
            headerRows: full.table.headerRowCount,
            filters: full.filters,
          });
        }
      }
      if (resolvedTables.length > 0) tables = resolvedTables;
    }

    // §18.3 — the sheet's slicer parts (E-SHEET SV2), resolved after the loop.
    // Record the OUTPUT index this sheet will occupy: continued (skipped) sheets
    // make the output index trail the source index.
    {
      const wsRels = pkg.getPartRelationships(resolved.path);
      const defs: Array<SlicerDef> = [];
      for (const rel of wsRels) {
        if (!rel.type.endsWith(SLICER_REL_TAIL)) continue;
        const part = pkg.resolveRelatedPart(resolved.path, rel);
        if (part) defs.push(...parseSlicerPart(part.data));
      }
      if (defs.length > 0) pendingSlicers.push({ outIdx: sheetsOut.length, defs });
    }

    // §18.10: the sheet's pivot tables — referenced ONLY via the worksheet's
    // relationships (there is no element in the sheet XML), so enumerate the rels
    // by type. The output cells are already cached in the grid; PV1 just records
    // the location + named style for PV2 to band (E-PIVOT).
    let pivotTables: Array<PivotTable> | undefined;
    {
      const resolvedPivots: Array<PivotTable> = [];
      for (const rel of pkg.getPartRelationships(resolved.path)) {
        if (!isOoxmlRel(rel.type, 'pivotTable')) continue;
        const part = pkg.resolveRelatedPart(resolved.path, rel);
        const parsed = part ? parsePivotTablePart(part.data) : undefined;
        if (parsed) resolvedPivots.push(resolvePivotStyle(parsed, palette));
      }
      if (resolvedPivots.length > 0) pivotTables = resolvedPivots;
    }

    // §18.3.1.47 cell hyperlinks (W3): resolve each relId to its external URL via
    // the worksheet rels; location-only (in-workbook) links carry no URL.
    let hyperlinks: Array<SheetHyperlink> | undefined;
    if (worksheet.hyperlinks && worksheet.hyperlinks.length > 0) {
      const wsRels = pkg.getPartRelationships(resolved.path);
      const resolvedLinks: Array<SheetHyperlink> = [];
      for (const h of worksheet.hyperlinks) {
        if (h.relId === undefined) continue; // in-workbook location link → no URL
        const rel = wsRels.find((r) => r.id === h.relId);
        if (!rel || rel.targetMode !== 'External' || !rel.target) continue;
        const area = parseAreaRef(h.ref);
        if (!area) continue;
        resolvedLinks.push({
          ref: {
            startColumn: area.startColumn,
            startRow: area.startRow,
            endColumn: area.endColumn,
            endRow: area.endRow,
          },
          url: rel.target,
        });
      }
      if (resolvedLinks.length > 0) hyperlinks = resolvedLinks;
    }

    // §18.7 cell comments / notes (W7): legacy xl/comments and modern threaded
    // comments, both resolved through the worksheet rels. Legacy notes precede the
    // threaded conversation so a cell that has both reads oldest-first.
    let comments: Array<SheetComment> | undefined;
    {
      const wsRels = pkg.getPartRelationships(resolved.path);
      const resolvedComments: Array<SheetComment> = [];
      for (const rel of wsRels) {
        if (!isOoxmlRel(rel.type, 'comments')) continue;
        const part = pkg.resolveRelatedPart(resolved.path, rel);
        if (part) resolvedComments.push(...parseLegacyComments(part.data, colors));
      }
      for (const rel of wsRels) {
        if (!rel.type.endsWith(THREADED_COMMENTS_REL_TAIL)) continue;
        const part = pkg.resolveRelatedPart(resolved.path, rel);
        if (part) resolvedComments.push(...parseThreadedComments(part.data, persons));
      }
      if (resolvedComments.length > 0) comments = resolvedComments;
    }

    // §18.3.* form controls (W8): resolve each control's relId to its ctrlProp
    // part (objectType + state). The projection lists them after the grid.
    const wsRels = pkg.getPartRelationships(resolved.path);
    const resolvedAx: Array<SheetActiveXControl> = [];

    // The visible state of an ActiveX control: its property bag, plus — for a
    // persistStreamInit control, which keeps no <ax:ocxPr> — the caption /
    // value / group name recovered from the binary activeX#.bin (resolved
    // through the activeX#.xml part's own relationships). The property bag wins
    // where both carry a value, so a normal property-bag control is unchanged.
    const activeXState = (part: { path: string; data: Uint8Array }): SheetActiveXControl => {
      const props = parseActiveX(part.data);
      const binRelId = activeXBinRelId(part.data);
      const binRel = binRelId
        ? pkg.getPartRelationships(part.path).find((r) => r.id === binRelId)
        : undefined;
      const binPart = binRel ? pkg.resolveRelatedPart(part.path, binRel) : undefined;
      const binProps = binPart ? parseActiveXBin(binPart.data) : {};
      return { type: 'control', ...binProps, ...props };
    };

    // The legacy VML drawing is read before the <control> list because it is
    // the only part that carries geometry — an ActiveX control's box lives in
    // the `Pict` shape that shares its `shapeId`, nowhere else.
    const legacyVml = readLegacyVml(pkg, resolved.path, wsRels, worksheet, colUnit);
    if (comments && legacyVml.notes.length > 0) {
      comments = withNoteBoxes(comments, legacyVml.notes, worksheet, colUnit);
    }

    let formControls: Array<SheetFormControl> | undefined;
    if (worksheet.formControls && worksheet.formControls.length > 0) {
      const resolvedControls: Array<SheetFormControl> = [];
      for (const fc of worksheet.formControls) {
        // §18.3.1.20 `<controlPr print="0">`, and the same thing said the
        // legacy way by the VML shape this control points at. Excel's "Print
        // object" is on by default; a control that clears it is on screen only,
        // and button-form-control.xlsx — which says it BOTH ways — prints as a
        // blank page in Calc while we drew the button.
        if (fc.print === false) continue;
        if (fc.shapeId !== undefined && legacyVml.nonPrinting.has(fc.shapeId)) continue;
        const rel = wsRels.find((r) => r.id === fc.relId);
        const part = rel ? pkg.resolveRelatedPart(resolved.path, rel) : undefined;
        // §18.3.1.19 <control> reaches BOTH kinds: a form control's ctrlProps
        // part and an ActiveX control's activeX#.xml. Only the relationship
        // target says which, and reading an ocx part as a ctrlProps one yields
        // nothing — which is how a sheet of option buttons came out as a list
        // of bare names, its captions and values sitting unread in the .bin.
        // The <control> element carries no progId, so the type comes from the
        // class id.
        const box =
          fc.shapeId !== undefined
            ? (legacyVml.anchoredBoxes.get(fc.shapeId) ?? legacyVml.boxes.get(fc.shapeId))
            : undefined;
        if (part && ACTIVEX_PART.test(part.path)) {
          resolvedAx.push({
            ...activeXState(part),
            type: activeXTypeFromPart(part.data),
            ...(fc.name ? { name: fc.name } : {}),
            ...(box ? { box } : {}),
          });
          continue;
        }
        const props = part ? parseFormControlProps(part.data) : {};
        resolvedControls.push({
          ...(fc.name ? { name: fc.name } : {}),
          ...props,
          ...(box ? { box } : {}),
        });
      }
      if (resolvedControls.length > 0) formControls = resolvedControls;
    }

    // A control put on the sheet by Excel's Forms toolbar is declared ONLY in
    // the legacy VML drawing — no `<control>` entry, no ctrlProps part. Reading
    // just the `<controls>` list showed tdf111980_radioButtons.xlsx's five
    // ActiveX buttons and silently lost the five form radio buttons and the
    // group box beside them. Shapes whose id matches a `<control shapeId>` are
    // the ActiveX ones, already resolved above.
    if (legacyVml.controls.length > 0) {
      formControls = [...(formControls ?? []), ...legacyVml.controls];
    }

    // §18.3.1.59 ActiveX controls (W10) and embedded files. A control's relId
    // leads to its activeX part (progId → type + the property bag's visible
    // state), and it is listed after the grid, like form controls.
    if (worksheet.oleObjects && worksheet.oleObjects.length > 0) {
      for (const ole of worksheet.oleObjects) {
        // `<oleObjects>` holds two different things. A Forms control resolves to
        // an activeX XML part with a property bag; an EMBEDDED FILE ("Package",
        // "Word.Document", …) resolves to the file's own bytes, and reading
        // those as XML threw the whole conversion away on bug64512_embed.xlsx's
        // two attachments. What Excel shows of it is the picture its program
        // left, an icon with a caption or a page of it (WithEmbeded.xlsx's is a
        // table of numbers), and its legacy shape has that.
        if (!/^Forms\./i.test(ole.progId ?? '')) {
          const id = ole.shapeId ?? '';
          if (legacyVml.hidden.has(id)) continue;
          const picture = legacyVml.pictures.get(id);
          // The sheet's own word for the box before the legacy shape's, whose
          // offsets are in the pixels of the screen it was saved on:
          // bug64512_embed.xlsx's are of 240 to the inch.
          const box =
            (ole.anchor &&
              anchorBox(
                ole.anchor,
                makeColWidthPt(worksheet, colUnit),
                makeRowHeightPt(worksheet),
              )) ??
            legacyVml.anchoredBoxes.get(id) ??
            legacyVml.boxes.get(id);
          const previewRel = wsRels.find((r) => r.id === ole.previewRelId);
          const bytes =
            (picture && legacyVml.partOf(picture.relId)) ??
            (previewRel && pkg.resolveRelatedPart(resolved.path, previewRel)?.data);
          if (!box || !bytes) {
            embeddedObjects++;
            continue;
          }
          if (detectImageFormat(bytes) === null && !isPlayable(bytes)) metafilePictures++;
          const { fillHex, line, screenOnly } = picture ?? {};
          images.push({
            resourceId: resources.put(bytes),
            ...box,
            ...(fillHex ? { fillHex } : {}),
            ...(line ? { outline: line } : {}),
            ...(screenOnly || ole.print === false ? { screenOnly: true as const } : {}),
            // With no place of its own, under what the sheet draws over it.
            order: legacyPlaces.get(id) ?? -1,
          });
          continue;
        }
        const rel = wsRels.find((r) => r.id === ole.relId);
        const part = rel ? pkg.resolveRelatedPart(resolved.path, rel) : undefined;
        resolvedAx.push({
          ...(part ? activeXState(part) : {}),
          type: activeXType(ole.progId),
        });
      }
    }
    const activeXControls = resolvedAx.length > 0 ? resolvedAx : undefined;

    const grid =
      tables || pivotTables
        ? { ...worksheet, ...(tables ? { tables } : {}), ...(pivotTables ? { pivotTables } : {}) }
        : worksheet;
    if (sheetIdx === workbook.activeTab) activeSheet = sheetsOut.length;
    sheetsOut.push({
      name: sheet.name,
      ...(sheet.hidden ? { hidden: true } : {}),
      ...(sheet.veryHidden ? { veryHidden: true as const } : {}),
      grid,
      ...(charts.length > 0 ? { charts } : {}),
      ...(images.length > 0 ? { images } : {}),
      ...(shapes.length > 0
        ? {
            shapes: shapes.map(({ shape }) => shape),
            shapeOrder: shapes.map(({ order }) => order),
            shapeAnchors: shapes.map(({ anchor }) => anchor),
          }
        : {}),
      ...(shapes.some(({ screenOnly }) => screenOnly)
        ? {
            screenOnlyShapes: new Set(
              shapes.flatMap(({ screenOnly }, i) => (screenOnly ? [i] : [])),
            ),
          }
        : {}),
      ...(hyperlinks ? { hyperlinks } : {}),
      ...(comments ? { comments } : {}),
      ...(formControls ? { formControls } : {}),
      ...(activeXControls ? { activeXControls } : {}),
    });
  }

  // Every sheet is in hand, so that a formula finds the cells it names. What comes
  // after, slicers and charts, takes the results.
  const calculated = calculateOnOpening({
    grids: sheetsOut.map(({ name, grid }) => ({ name, grid })),
    sharedStrings,
    definedNames,
    date1904,
    calculation,
    ...(now ? { now } : {}),
  });
  losses.push(...calculated.losses);
  for (const [i, cells] of calculated.cells) {
    const { grid, ...sheet } = sheetsOut[i]!;
    for (const [id, table] of tableIndex) {
      if (table.cells === grid.cells) tableIndex.set(id, { ...table, cells });
    }
    sheetsOut[i] = { ...sheet, grid: { ...grid, cells } };
  }

  // §SV2 — resolve slicer panels now that every table is indexed. Slicer caches
  // are workbook-scoped (referenced from the workbook rels); each binds by name
  // to a slicer's @cache. A panel renders after its sheet's grid + charts.
  if (pendingSlicers.length > 0) {
    const cacheByName = new Map<string, SlicerCacheDef>();
    for (const rel of workbookRels) {
      if (!rel.type.endsWith(SLICER_CACHE_REL_TAIL)) continue;
      const part = pkg.resolveRelatedPart(WORKBOOK_PART, rel);
      const cache = part ? parseSlicerCachePart(part.data) : undefined;
      if (cache) cacheByName.set(cache.name, cache);
    }
    for (const { outIdx, defs } of pendingSlicers) {
      const sheet = sheetsOut[outIdx];
      if (!sheet) continue;
      const slicers = defs.map((def) =>
        resolveSlicer(
          def,
          cacheByName.get(def.cacheName),
          tableIndex,
          styles,
          sharedStrings,
          date1904,
          palette,
        ),
      );
      sheetsOut[outIdx] = { ...sheet, slicers };
    }
  }

  // The charts are read last, where every sheet is in hand: Excel plots the cells
  // a chart names, not the copy its part keeps (probe x9aa), and a chart on
  // sheet 1 routinely names sheet 4. 123233_charts.xlsx keeps no copy at all, and
  // taken at its word its four charts drew as empty axes with a legend of
  // "Series 1"…
  const cells = chartCellSource(
    sheetsOut,
    definedNames,
    workbookPrinter(sharedStrings, styles, date1904),
    date1904,
  );
  const around = {
    resolveColor,
    textDefaults: chartText,
    host: { ...chartHost, cells },
    styles: { fills: themeFillStyles, effects: themeEffectStyles },
    readShapes: parseChartShapes,
  };
  const unread = new Set<string>();
  for (const path of new Set(
    sheetsOut.flatMap((sheet) => (sheet.charts ?? []).map((c) => c.chartPartPath)),
  )) {
    const xml = pkg.getPart(path);
    const parsed = xml ? parseChartPart(pkg, path, xml, around, resources) : null;
    if (parsed) chartData.set(path, parsed);
    else unread.add(path);
  }
  for (const { name, charts } of sheetsOut) {
    for (const { chartPartPath } of charts ?? []) {
      if (unread.has(chartPartPath)) losses.push(unreadChartLoss(`sheet "${name}"`));
    }
  }
  // A frame whose part is no chart we read stands for nothing.
  for (const [i, { charts, ...sheet }] of unread.size > 0 ? sheetsOut.entries() : []) {
    const read = (charts ?? []).filter((c) => !unread.has(c.chartPartPath));
    sheetsOut[i] = { ...sheet, ...(read.length > 0 ? { charts: read } : {}) };
  }

  const coreData = pkg.getPart(CORE_PROPS_PART);
  const coreProps = coreData ? parseCoreProperties(coreData) : undefined;
  const info = infoFromCore(coreProps);

  return {
    kind: 'sheet',
    sheets: sheetsOut,
    styles,
    sharedStrings,
    // Carry rich runs only when some shared string actually has them (W6) — keeps
    // the common plain-text workbook's SheetDoc unchanged.
    ...(sharedStringRuns.some((r) => r !== undefined) ? { sharedStringRuns } : {}),
    definedNames,
    ...(activeSheet > 0 ? { activeSheet } : {}),
    date1904,
    ...(chartData.size > 0 ? { chartData } : {}),
    resources,
    themePalette,
    ...(theme ? { theme } : {}),
    ...(calculation ? { calculation } : {}),
    ...(workbook.protection ? { protection: workbook.protection } : {}),
    // A copy: whoever gave the bytes may write others over them.
    source: new Uint8Array(xlsx),
    ...(workbook.macroNames || workbookRels.some((r) => MACRO_PART.test(r.type))
      ? { macros: true as const }
      : {}),
    ...(externalBooks.length > 0
      ? { externalBooks: storedExternalBooks(pkg, workbookRels, externalBooks) }
      : {}),
    ...(embeddedObjects > 0 ? { embeddedObjects } : {}),
    ...(metafilePictures > 0 ? { metafilePictures } : {}),
    ...(info ? { info } : {}),
    ...(unwritten.size > 0 ? { unread: [...unwritten] } : {}),
  };
}

// The pictures a drawing part names, by the relationships of that part.
function imagesOf(
  pkg: OpcPackage,
  partPath: string,
  resources: ResourceStore,
): (relId: string) => ResourceId | undefined {
  return (relId) => {
    const rel = pkg.getPartRelationships(partPath).find((r) => r.id === relId);
    const part = rel ? pkg.resolveRelatedPart(partPath, rel) : undefined;
    return part ? resources.put(part.data) : undefined;
  };
}

/**
 * The pictures a drawing part's shapes are filled with, those of their text's
 * bullets, and who is told of what the text does not get.
 */
function picturesOf(
  pkg: OpcPackage,
  partPath: string,
  resources: ResourceStore,
  losses: Array<Loss>,
): [(relId: string) => ResourceId | undefined, BulletPictures, TellUndrawn] {
  const images = imagesOf(pkg, partPath, resources);
  return [images, bulletPictures(images, resources, (loss) => losses.push(loss)), tellOnce(losses)];
}

// Theme palette: the workbook's theme part merged over the built-in Office
// defaults (the docx reader's pattern). Drives both chart schemeClr resolution
// and the table-style accent (E-SHEET SC3).
/**
 * Fill in the paper size and orientation a `<pageSetup>` leaves to its
 * `printerSettings` part.
 *
 * `<pageSetup>` naming no `paperSize` does not mean "the default": Excel
 * records the print dialog's choice in the DEVMODE of the related part, and
 * LibreOffice reads it. simple-monthly-budget.xlsx and 45540_classic_Header.xlsx
 * both print on Letter that way while we assumed A4 — the most visible
 * difference on every page of either. What the sheet states itself always wins.
 */
/**
 * Replace the legacy stand-in in every cell that points at a rich value we can
 * read. Spill.xlsx caches `#VALUE!` in three cells whose rich value says
 * `#SPILL!` — the error Excel shows and the one that explains the sheet, since
 * the file also records which cell three rows down does the blocking.
 *
 * @param worksheet The parsed worksheet.
 * @param richValueText `vm` index → text, from {@link parseRichValueText}.
 * @returns The worksheet, unchanged when nothing resolved (byte-identical path).
 */

function withRichValues(
  worksheet: ParsedWorksheet,
  richValueText: ReadonlyMap<number, string>,
): ParsedWorksheet {
  if (richValueText.size === 0) return worksheet;
  const resolves = (cell: WorksheetCell): string | undefined =>
    cell.valueMetadataIndex !== undefined ? richValueText.get(cell.valueMetadataIndex) : undefined;
  // A workbook can carry rich values none of THIS sheet's cells point at; leave
  // it the object it was so nothing downstream sees a change that is not one.
  if (!worksheet.cells.some((cell) => resolves(cell) !== undefined)) return worksheet;
  const cells = worksheet.cells.map((cell) => {
    const text = resolves(cell);
    return text === undefined ? cell : { ...cell, rawValue: text };
  });
  return { ...worksheet, cells };
}

function withPrinterPageSetup(
  worksheet: ParsedWorksheet,
  pkg: OpcPackage,
  sheetPath: string,
  wsRels: ReadonlyArray<Relationship>,
): ParsedWorksheet {
  const setup = worksheet.pageSetup;
  const relId = setup?.printerSettingsRelId;
  if (!setup || relId === undefined) return worksheet;
  // The id has done its job once resolved, and it must not survive into the
  // model: a relationship id is a spelling, not a fact about the document, and
  // two dialects of the same workbook name the same part differently.
  const { printerSettingsRelId: _resolved, ...rest } = setup;
  void _resolved;
  const rel = wsRels.find((r) => r.id === relId);
  const part = rel ? pkg.resolveRelatedPart(sheetPath, rel) : undefined;
  const printer = part ? parsePrinterSettings(part.data) : {};
  return {
    ...worksheet,
    pageSetup: {
      ...rest,
      ...(rest.paperSize === undefined && printer.paperSize !== undefined
        ? { paperSize: printer.paperSize }
        : {}),
      ...(rest.orientation === undefined && printer.orientation !== undefined
        ? { orientation: printer.orientation }
        : {}),
    },
  };
}

/**
 * The sheet's form controls that live only in its legacy VML drawing (§18.3.1.36).
 *
 * Shapes that back an ActiveX control are skipped — their `o:spid` is the
 * `shapeId` of a `<control>` element, which the caller has already resolved
 * through the activeX part. What is left is the Forms-toolbar kind, whose
 * caption and checked state exist nowhere else in the package.
 */
function readLegacyVml(
  pkg: OpcPackage,
  sheetPath: string,
  wsRels: ReadonlyArray<Relationship>,
  worksheet: ParsedWorksheet,
  colUnitTwips?: number,
): {
  controls: Array<SheetFormControl>;
  notes: ReadonlyArray<VmlNote>;
  boxes: ReadonlyMap<string, VmlShapeBox>;
  anchoredBoxes: ReadonlyMap<string, VmlShapeBox>;
  nonPrinting: ReadonlySet<string>;
  hidden: ReadonlySet<string>;
  pictures: ReadonlyMap<string, VmlPicture>;
  /** The bytes a relationship of the drawing part leads to. */
  partOf: (relId: string) => Uint8Array | undefined;
} {
  const empty = {
    controls: [],
    notes: [],
    boxes: new Map<string, VmlShapeBox>(),
    anchoredBoxes: new Map<string, VmlShapeBox>(),
    nonPrinting: new Set<string>(),
    hidden: new Set<string>(),
    pictures: new Map<string, VmlPicture>(),
    partOf: () => undefined,
  };
  const relId = worksheet.legacyDrawingRelId;
  if (relId === undefined) return empty;
  const rel = wsRels.find((r) => r.id === relId);
  const part = rel ? pkg.resolveRelatedPart(sheetPath, rel) : undefined;
  if (!part) return empty;
  const activeXShapeIds = new Set(
    (worksheet.formControls ?? []).map((fc) => fc.shapeId).filter((id) => id !== undefined),
  );
  const drawing = parseVmlDrawing(part.data);
  // A control stands on the cells its anchor names, measured as the grid is.
  const colWidthPt = makeColWidthPt(worksheet, colUnitTwips);
  const rowHeightPt = makeRowHeightPt(worksheet);
  const anchoredBoxes = new Map<string, VmlShapeBox>();
  for (const [id, anchor] of drawing.anchors) {
    const box = anchoredBox(anchor, colWidthPt, rowHeightPt);
    if (box) anchoredBoxes.set(id, box);
  }
  // …and one placed by its box alone, on the cells that box covers in the
  // producer's own pixel grid (pixelAnchor). The tracks are walked once each.
  const colOnce = memoTrack(colWidthPt);
  const rowOnce = memoTrack(rowHeightPt);
  const onGrid = (box: VmlShapeBox): VmlShapeBox | undefined =>
    anchoredBox(pixelAnchor(box, colOnce, rowOnce), colOnce, rowOnce);
  for (const [id, box] of drawing.boxes) {
    if (anchoredBoxes.has(id)) continue;
    const placed = onGrid(box);
    if (placed) anchoredBoxes.set(id, placed);
  }
  const out: Array<SheetFormControl> = [];
  for (const shape of drawing.controls) {
    if (shape.shapeId !== undefined && activeXShapeIds.has(shape.shapeId)) continue;
    const box =
      (shape.anchor && anchoredBox(shape.anchor, colWidthPt, rowHeightPt)) ??
      (shape.box && onGrid(shape.box)) ??
      shape.box;
    out.push({
      objectType: shape.objectType,
      ...(shape.caption ? { name: shape.caption, caption: shape.caption } : {}),
      ...(shape.checked ? { checked: true } : {}),
      ...(box ? { box } : {}),
      ...(shape.fontSizePt !== undefined ? { fontSizePt: shape.fontSizePt } : {}),
    });
  }
  return {
    controls: out,
    notes: drawing.notes,
    boxes: drawing.boxes,
    anchoredBoxes,
    nonPrinting: drawing.nonPrinting,
    hidden: drawing.hidden,
    pictures: drawing.pictures,
    partOf: (id) => {
      const to = pkg.getPartRelationships(part.path).find((r) => r.id === id);
      return to && pkg.resolveRelatedPart(part.path, to)?.data;
    },
  };
}

/**
 * A legacy VML shape's box by the cells its `<x:Anchor>` names — on the grid
 * we draw, whatever measure of the columns the producer wrote its `style` in.
 *
 * @param anchor      The anchor: cells and pixels into them.
 * @param colWidthPt  The sheet's column widths.
 * @param rowHeightPt The sheet's row heights.
 * @returns The box, or undefined for an anchor that names no box on the sheet.
 */
function anchoredBox(
  anchor: VmlAnchor,
  colWidthPt: (col: number) => number,
  rowHeightPt: (row: number) => number,
): VmlShapeBox | undefined {
  if (anchor[0] < 0 || anchor[2] < 0) return undefined;
  const x0 = trackPt(anchor[0], anchor[1], colWidthPt);
  const x1 = trackPt(anchor[4], anchor[5], colWidthPt);
  const y0 = trackPt(anchor[2], anchor[3], rowHeightPt);
  const y1 = trackPt(anchor[6], anchor[7], rowHeightPt);
  return x1 > x0 && y1 > y0 ? { xPt: x0, yPt: y0, widthPt: x1 - x0, heightPt: y1 - y0 } : undefined;
}

/**
 * The cells a box placed by points alone stands on, as a `<x:Anchor>` would
 * name them — counted the way Excel counts its own sheet when it writes such a
 * box: columns in whole pixels, which ours are, and rows in whole pixels too,
 * a row's points truncated (20.1pt is 26px). 45540_form_Footer.xlsx says so
 * itself: a check box anchored at row 7 + 9px stands at `margin-top:184.5pt`,
 * and its seven rows above come to the 237px that leaves only truncated.
 * Taken as points on our grid, whose rows keep their fractions, a box placed
 * that way stood the more rows above its cells the further down it was.
 *
 * @param box         The box, in the producer's points.
 * @param colWidthPt  The sheet's column widths.
 * @param rowHeightPt The sheet's row heights.
 * @returns The anchor: cells, 0-based, and pixels into them.
 */
function pixelAnchor(
  box: VmlShapeBox,
  colWidthPt: (col: number) => number,
  rowHeightPt: (row: number) => number,
): VmlAnchor {
  const colPx = (i: number): number => Math.round(colWidthPt(i) / PT_PER_PX);
  const rowPx = (i: number): number => Math.trunc(rowHeightPt(i) / PT_PER_PX + 1e-6);
  const locate = (pt: number, track: (i: number) => number, limit: number): [number, number] => {
    let i = 0;
    let rest = pt / PT_PER_PX;
    while (i < limit && rest >= track(i)) {
      rest -= track(i);
      i++;
    }
    return [i, rest];
  };
  const [c0, dx0] = locate(box.xPt, colPx, MAX_COLUMNS);
  const [r0, dy0] = locate(box.yPt, rowPx, MAX_ROWS);
  const [c1, dx1] = locate(box.xPt + box.widthPt, colPx, MAX_COLUMNS);
  const [r1, dy1] = locate(box.yPt + box.heightPt, rowPx, MAX_ROWS);
  return [c0, dx0, r0, dy0, c1, dx1, r1, dy1];
}

/** A track accessor that answers each index once. */
function memoTrack(track: (i: number) => number): (i: number) => number {
  const seen = new Map<number, number>();
  return (i) => {
    let v = seen.get(i);
    if (v === undefined) seen.set(i, (v = track(i)));
    return v;
  };
}

/** SpreadsheetML's grid: 16 384 columns, 1 048 576 rows. */
const MAX_COLUMNS = 16_384;
const MAX_ROWS = 1_048_576;

/** Where `offsetPx` pixels into track `index` stands, in points from the first track. */
function trackPt(index: number, offsetPx: number, track: (i: number) => number): number {
  let total = 0;
  for (let i = 0; i < index; i++) total += track(i);
  return total + offsetPx * PT_PER_PX;
}

// A VML anchor's offsets are pixels at 96 per inch.
const PT_PER_PX = 0.75;

/**
 * §18.7 + the legacy VML drawing — a comment's box, and whether it is shown.
 * The comments part holds what a note says; the VML shape says whether it is
 * shown and where, and the two meet at the cell (`<x:Row>`/`<x:Column>`
 * against the comment's `ref`).
 *
 * The box is placed by its `<x:Anchor>` — cells plus pixels — so it lands on
 * the grid we draw, whatever widths the producer measured with; the shape's
 * `style` is the fallback for an anchor that is missing or unusable
 * (LibreOffice writes negative columns on a sheet that reads from the right).
 *
 * @param comments The sheet's comments, legacy and threaded.
 * @param notes    The note shapes of the sheet's legacy VML drawing.
 * @param worksheet The sheet, for its column widths, row heights and merges.
 * @returns The comments, each with its box.
 */
function withNoteBoxes(
  comments: ReadonlyArray<SheetComment>,
  notes: ReadonlyArray<VmlNote>,
  worksheet: ParsedWorksheet,
  colUnitTwips?: number,
): Array<SheetComment> {
  const byCell = new Map(notes.map((n) => [`${n.row}:${n.column}`, n]));
  const colWidthPt = makeColWidthPt(worksheet, colUnitTwips);
  const rowHeightPt = makeRowHeightPt(worksheet);
  const along = trackPt;
  return comments.map((c) => {
    if (c.threaded) return c;
    let cell: { row: number; column: number };
    try {
      cell = parseCellRef(c.ref);
    } catch {
      return c;
    }
    const note = byCell.get(`${cell.row}:${cell.column}`);
    if (!note) return c;
    let box = note.anchor ? anchoredBox(note.anchor, colWidthPt, rowHeightPt) : undefined;
    if (!box && note.box && note.box.xPt >= 0 && note.box.yPt >= 0) box = note.box;
    if (!box) return c;
    // The line runs to the cell's top-right corner — its merge's, when the
    // note sits on the first cell of one.
    const merge = worksheet.merges.find(
      (m) => m.startRow === cell.row && m.startColumn === cell.column,
    );
    const placed: SheetNoteBox = {
      ...box,
      cornerXPt: along((merge?.endColumn ?? cell.column) + 1, 0, colWidthPt),
      cornerYPt: along(cell.row, 0, rowHeightPt),
      fillHex: note.fillHex,
      lineHex: note.lineHex,
      shadow: note.shadow,
      ...(note.textAlign ? { textAlign: note.textAlign } : {}),
      ...(note.textAnchor ? { textAnchor: note.textAnchor } : {}),
    };
    return note.visible ? { ...c, shown: placed } : { ...c, hiddenBox: placed };
  });
}

/**
 * The colours the slots of a workbook's theme have.
 *
 * @param pkg          The workbook's package.
 * @param workbookRels What its workbook leads to.
 * @returns The colours by slot; those of the theme Excel starts from where it has none.
 */
export function buildThemePalette(
  pkg: OpcPackage,
  workbookRels: ReadonlyArray<Relationship>,
): Map<string, string> {
  // A workbook with no theme part is coloured with the theme Excel itself
  // starts from, Office 2023's; one with a theme states every slot it uses.
  const palette = new Map(OFFICE_2023_THEME_PALETTE);
  for (const rel of workbookRels) {
    if (!isOoxmlRel(rel.type, 'theme')) continue;
    const resolved = pkg.resolveRelatedPart(WORKBOOK_PART, rel);
    if (!resolved) continue;
    for (const [slot, hex] of parseTheme(resolved.data)) palette.set(slot, hex);
    break;
  }
  return palette;
}

// [MS-OFFMACRO2] §2.2.1 — a Visual Basic project, or a macro sheet of Excel 4.0.
const MACRO_PART = /\/(?:vbaProject|xl(?:Intl)?Macrosheet)$/;

// §18.14 — the parts of the other workbooks, one for each number a formula may
// have in its brackets: a part that is missing leaves an empty one.
function storedExternalBooks(
  pkg: OpcPackage,
  workbookRels: ReadonlyArray<Relationship>,
  ids: ReadonlyArray<string>,
): Array<SheetExternalBook> {
  return ids.map((id) => {
    const rel = workbookRels.find((r) => r.id === id);
    const part = rel ? pkg.resolveRelatedPart(WORKBOOK_PART, rel) : undefined;
    if (!part) return { xml: new Uint8Array(), targets: [] };
    const targets = pkg
      .getPartRelationships(part.path)
      .filter((r) => r.targetMode === 'External')
      .map((r) => ({ id: r.id, type: r.type, target: r.target }));
    return { xml: part.data, targets };
  });
}

// §20.1.6.9 — the theme part, and the pictures its fills name.
function storedTheme(
  pkg: OpcPackage,
  workbookRels: ReadonlyArray<Relationship>,
  resources: ResourceStore,
  version: number | undefined,
): SheetTheme | undefined {
  const rel = workbookRels.find((r) => isOoxmlRel(r.type, 'theme'));
  const part = rel ? pkg.resolveRelatedPart(WORKBOOK_PART, rel) : undefined;
  if (!part) return undefined;
  const pictures = new Map<string, ResourceId>();
  for (const own of pkg.getPartRelationships(part.path)) {
    const picture = isOoxmlRel(own.type, 'image')
      ? pkg.resolveRelatedPart(part.path, own)
      : undefined;
    if (picture) pictures.set(own.id, resources.put(picture.data));
  }
  return {
    xml: part.data,
    ...(pictures.size > 0 ? { pictures } : {}),
    ...(version !== undefined ? { version } : {}),
  };
}

// §20.1.4.1.16 — the theme's two fonts, when the workbook has a theme part.
function buildThemeFonts(
  pkg: OpcPackage,
  workbookRels: ReadonlyArray<Relationship>,
): ThemeFonts | undefined {
  for (const rel of workbookRels) {
    if (!isOoxmlRel(rel.type, 'theme')) continue;
    const resolved = pkg.resolveRelatedPart(WORKBOOK_PART, rel);
    if (resolved) return parseThemeFonts(resolved.data);
  }
  return undefined;
}

/**
 * The line styles of the theme a workbook without one is shown in, Office
 * 2023's, whose colours it takes too ({@link OFFICE_2023_THEME_PALETTE}): Excel
 * for Mac draws a chart's automatic rules in one 1 pt wide and its series' lines
 * 3 (probe x9h).
 */
const OFFICE_2023_LINE_WIDTHS: ReadonlyArray<number> = [1, 1.5, 2];

/** The last `defaultThemeVersion` of the Office 2007 theme; Office 2013's is 153222. */
const OFFICE_2010_THEME_VERSION = 124226;

function buildThemeLineWidths(
  pkg: OpcPackage,
  workbookRels: ReadonlyArray<Relationship>,
): Array<number> {
  for (const rel of workbookRels) {
    if (!isOoxmlRel(rel.type, 'theme')) continue;
    const resolved = pkg.resolveRelatedPart(WORKBOOK_PART, rel);
    if (resolved) return parseThemeLineWidths(resolved.data);
  }
  return [];
}

// §20.1.4.1.15 — the effect styles an `<a:effectRef idx>` indexes into.
function buildThemeEffectStyles(
  pkg: OpcPackage,
  workbookRels: ReadonlyArray<Relationship>,
): Array<PoNode> {
  for (const rel of workbookRels) {
    if (!isOoxmlRel(rel.type, 'theme')) continue;
    const resolved = pkg.resolveRelatedPart(WORKBOOK_PART, rel);
    if (resolved) return parseThemeEffectStyles(resolved.data);
  }
  return [];
}

// §20.1.4.1.13 — the fill styles an `<a:fillRef idx>` indexes into.
function buildThemeFillStyles(
  pkg: OpcPackage,
  workbookRels: ReadonlyArray<Relationship>,
): Array<PoNode> {
  for (const rel of workbookRels) {
    if (!isOoxmlRel(rel.type, 'theme')) continue;
    const resolved = pkg.resolveRelatedPart(WORKBOOK_PART, rel);
    if (resolved) return parseThemeFillStyles(resolved.data);
  }
  return [];
}

// Resolve a table's named built-in style to header / band fill colours against
// the workbook theme. The definitions live in Excel (not the file), but the
// name encodes the accent: TableStyle{Light|Medium|Dark}{N}, where the gallery
// is 7 columns wide — column (N-1)%7 picks the accent (0 = the neutral/grey
// column, 1..6 = accent1..6). Medium/Dark take a solid accent header with white
// text; Light a tinted header with black text; the band is a light tint. A
// style-less / unrecognized / TableStyleNone table is left uncoloured.
function resolveTableStyle(t: ExcelTable, palette: ReadonlyMap<string, string>): ExcelTable {
  const m = t.styleName ? /TableStyle(Light|Medium|Dark)(\d+)/i.exec(t.styleName) : null;
  if (!m) return t;
  const kind = m[1]!.toLowerCase();
  const column = (Number(m[2]) - 1) % 7;
  const base = column === 0 ? '7F7F7F' : (palette.get(`accent${column}`) ?? '4472C4');
  if (kind === 'light') {
    return { ...t, headerHex: lighten(base, 0.6), bandHex: lighten(base, 0.85) };
  }
  // medium / dark: a solid accent header with white text.
  return { ...t, headerHex: base, bandHex: lighten(base, 0.8), headerTextHex: 'FFFFFF' };
}

// §18.8.40 — the style a table names, region by region, in the workbook's own
// colours: what its header, its stripes, its totals and its rules look like.
function withTableStyle(
  t: ExcelTable,
  styles: XlsxStyles,
  theme: ReadonlyMap<string, string> | undefined,
): ExcelTable {
  if (t.styleName === undefined) return t;
  const style = resolveTableStyleFormat(t.styleName, styles, {
    ...(theme ? { theme } : {}),
    indexed: INDEXED_COLORS,
  });
  return style ? { ...t, style } : t;
}

// Resolve a pivot's named built-in style to header / band colours. Pivot styles
// (PivotStyle{Light|Medium|Dark}{N}) live in Excel, not the file; we approximate
// with the same accent-column heuristic as table styles — the pivot gallery
// differs in exact numbering, refined later (E-PIVOT PV2). A style-less /
// unrecognized pivot is left uncoloured (it then renders as a plain grid).
function resolvePivotStyle(p: PivotTable, palette: ReadonlyMap<string, string>): PivotTable {
  const m = p.styleName ? /PivotStyle(Light|Medium|Dark)(\d+)/i.exec(p.styleName) : null;
  if (!m) return p;
  const kind = m[1]!.toLowerCase();
  const column = (Number(m[2]) - 1) % 7;
  const base = column === 0 ? '7F7F7F' : (palette.get(`accent${column}`) ?? '4472C4');
  if (kind === 'light') {
    return { ...p, headerHex: lighten(base, 0.6), bandHex: lighten(base, 0.85) };
  }
  // medium / dark: a solid accent header with white text.
  return { ...p, headerHex: base, bandHex: lighten(base, 0.8), headerTextHex: 'FFFFFF' };
}

// §SV2 — resolve a slicer definition + its cache into a renderable panel: the
// caption, the column-button items with selection, and the style accent. A
// native-table cache resolves items from the referenced table column; an
// OLAP/pivot cache (no <tableSlicerCache>) yields a caption-only box.
function resolveSlicer(
  def: SlicerDef,
  cache: SlicerCacheDef | undefined,
  tableIndex: ReadonlyMap<number, TableLoc>,
  styles: XlsxStyles,
  sharedStrings: ReadonlyArray<string>,
  date1904: boolean,
  palette: ReadonlyMap<string, string>,
): SheetSlicer {
  const items = cache
    ? resolveTableSlicerItems(cache, tableIndex, styles, sharedStrings, date1904)
    : [];
  return {
    caption: def.caption,
    columnCount: def.columnCount,
    items,
    ...resolveSlicerStyle(def.styleName, palette),
  };
}

// The distinct values of the slicer's table column become its buttons (first-seen
// row order, header rows skipped, bounded by MAX_SLICER_ITEMS). Selection comes
// from the column's autofilter when present; an unfiltered column shows
// everything as selected (a freshly-saved slicer's default).
function resolveTableSlicerItems(
  cache: SlicerCacheDef,
  tableIndex: ReadonlyMap<number, TableLoc>,
  styles: XlsxStyles,
  sharedStrings: ReadonlyArray<string>,
  date1904: boolean,
): Array<SheetSlicerItem> {
  const loc = cache.tableId !== undefined ? tableIndex.get(cache.tableId) : undefined;
  if (!loc || cache.columnId === undefined) return [];
  const colOffset = cache.columnId - 1; // table column id (1-based) → range offset
  const absCol = loc.ref.startColumn + colOffset;
  if (absCol < loc.ref.startColumn || absCol > loc.ref.endColumn) return [];
  const firstDataRow = loc.ref.startRow + Math.max(1, loc.headerRows);
  const filter = loc.filters.find((f) => f.colId === colOffset);
  const kept = filter ? new Set(filter.values) : undefined;
  // The column's data cells in row order, resolved to display text.
  const byRow = new Map<number, string>();
  for (const c of loc.cells) {
    if (c.column !== absCol || c.row < firstDataRow || c.row > loc.ref.endRow) continue;
    byRow.set(c.row, resolveCellText(c, sharedStrings, styles, date1904));
  }
  const seen = new Set<string>();
  const out: Array<SheetSlicerItem> = [];
  for (const row of [...byRow.keys()].sort((a, b) => a - b)) {
    const label = byRow.get(row)!;
    if (label === '' || seen.has(label)) continue;
    seen.add(label);
    out.push({ label, selected: kept ? kept.has(label) : true });
    if (out.length >= MAX_SLICER_ITEMS) break;
  }
  return out;
}

// The number in a slicer style's name — `SlicerStyleLight3` → `3` — as
// `/SlicerStyle[A-Za-z]*?(\d+)/i` finds it: after the first `SlicerStyle`, in
// any case, whose letters end at a digit. Every `SlicerStyle` inside one run of
// letters ends where the run does, so a run that ends elsewhere is passed over
// whole; searched for as it was, each read the rest of the run again.
function slicerStyleNumber(name: string): string | undefined {
  const prefix = /SlicerStyle/gi;
  const isLetter = (i: number): boolean => /[A-Za-z]/.test(name[i] ?? '');
  const isDigit = (i: number): boolean => /\d/.test(name[i] ?? '');
  for (let found = prefix.exec(name); found; found = prefix.exec(name)) {
    let end = prefix.lastIndex;
    while (isLetter(end)) end++;
    if (isDigit(end)) {
      let digits = end;
      while (isDigit(digits)) digits++;
      return name.slice(end, digits);
    }
    prefix.lastIndex = end;
  }
  return undefined;
}

// SlicerStyle{Light|Dark|Other}{N} → an accent for the header + selected buttons
// (the same accent-column heuristic as table/pivot styles; the slicer gallery's
// exact numbering differs, refined later). White text reads on the accent; a
// style-less slicer falls back to accent1.
function resolveSlicerStyle(
  styleName: string | undefined,
  palette: ReadonlyMap<string, string>,
): { headerHex: string; headerTextHex: string; selectedHex: string; selectedTextHex: string } {
  const number = styleName ? slicerStyleNumber(styleName) : undefined;
  const column = number !== undefined ? (Number(number) - 1) % 7 : 1;
  const base = column === 0 ? '7F7F7F' : (palette.get(`accent${column}`) ?? '4472C4');
  return { headerHex: base, headerTextHex: 'FFFFFF', selectedHex: base, selectedTextHex: 'FFFFFF' };
}

// Lighten a 6-hex colour toward white by `amount` (0..1).
function lighten(hex: string, amount: number): string {
  const m = /^#?([0-9a-fA-F]{6})$/.exec(hex);
  const n = m ? parseInt(m[1]!, 16) : 0x4472c4;
  const ch = (shift: number): number => {
    const c = (n >> shift) & 0xff;
    return Math.round(c + (255 - c) * amount);
  };
  const hx = (c: number): string => c.toString(16).padStart(2, '0').toUpperCase();
  return `${hx(ch(16))}${hx(ch(8))}${hx(ch(0))}`;
}

/**
 * The OOXML `.xlsx` {@link DocumentReader}: sniffs the OPC ZIP's directory for
 * `xl/workbook.xml` and reads it into a {@link SheetDoc}. The reader's native
 * tree is the SheetDoc; the facade/Ream project it to a {@link FlowDoc} for
 * rendering (E-SHEET SB1).
 */
export const xlsxReader: DocumentReader<SheetDoc> = {
  id: 'xlsx',
  // The reader's native tree is the SheetDoc; the facade/Ream project it to a
  // FlowDoc for rendering (E-SHEET SB1).
  produces: 'sheet',
  supports: new Set([FEATURES.text, FEATURES.tables]),
  sniff: (bytes) =>
    bytes[0] === 0x50 && bytes[1] === 0x4b && packageHasPart(bytes, 'xl/workbook.xml'),
  read: (bytes, options) => {
    const read = (now?: Date): ReadResult<SheetDoc> => {
      const losses: Array<Loss> = [];
      return { doc: readXlsxToSheetDoc(bytes, losses, now), losses };
    };
    const result = read(options?.now);
    const dated = !options?.now && result.losses.some(isUndated);
    return dated ? { ...result, dated: read } : result;
  },
};

/** Whether a picture is a metafile (EMF, WMF) that says something when it is played. */
function isPlayable(bytes: Uint8Array): boolean {
  return (metafileOf(bytes)?.prims.length ?? 0) > 0;
}

/**
 * What of a sheet's drawing part is not drawn. A chart of a kind Office 2016
 * brought (waterfall, sunburst, box and whisker) is a part of another format,
 * offered beside a box of words that says so; the box is what we draw.
 */
function unreadOf(
  pkg: OpcPackage,
  drawing: { readonly path: string; readonly data: Uint8Array },
  where: string,
): ReadonlyArray<Loss> {
  const newer = pkg
    .getPartRelationships(drawing.path)
    .filter((r) => r.type.endsWith('/relationships/chartEx'));
  return [
    ...newer.map(
      (): Loss => ({
        severity: 'dropped',
        feature: FEATURES.charts,
        detail: 'a chart of a kind Office 2016 brought is left out',
        where,
      }),
    ),
  ];
}

/**
 * What a document says of itself in its core properties.
 *
 * @param core The properties; undefined where the document has none.
 * @returns What there is of what the tree has a place for.
 */
export function infoFromCore(core: CoreProperties | undefined): DocumentInfo | undefined {
  if (!core) return undefined;
  return {
    ...(core.title ? { title: core.title } : {}),
    ...(core.creator ? { author: core.creator } : {}),
    ...(core.subject ? { subject: core.subject } : {}),
    ...(core.keywords ? { keywords: core.keywords } : {}),
    ...(core.created ? { creationDate: core.created } : {}),
    ...(core.modified ? { modificationDate: core.modified } : {}),
  };
}
