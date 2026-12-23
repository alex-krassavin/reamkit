// XLSX writer (E-SHEET SD1) — SheetDoc → .xlsx. The first writer that consumes
// the SpreadsheetML IR node directly (not the FlowDoc projection): a meaningful
// spreadsheet writer is only possible on the grid tree, because the cells carry
// their RAW value + style index, which the print-model projection deliberately
// resolves away. Re-emits workbook / worksheets / sharedStrings / styles through
// the core OPC writer, so the SheetDoc is a stable round-trip fixpoint (SD2).
//
// Writes the full grid surface: cell values, shared strings, styles, merges,
// column widths, row heights, the page model with its headers and footers,
// conditional formatting, sparklines, table parts and embedded charts — a sheet's
// drawing + chart parts, re-serialized from the parsed Chart model (WT1) — and
// what the workbook has of its own: its theme and what it says of itself.
// Parts whose elements are many stand in `writer/`.

import type { DocumentWriter, WriteResult } from '@/core/ir/adapters';
import type { SheetDoc, SheetTheme } from '@/core/ir/sheet';
import type { WorkbookColors } from '@/excel/styles-parser';
import type { RuleTables } from '@/excel/writer/rules-xml';
import type { Loss } from '@/core/ir';
import type { OpcPart, Relationship } from '@/core/opc';
import type {
  ExcelTable,
  HeaderFooter,
  ParsedWorksheet,
  SheetPane,
  WorksheetCell,
  XlsxPageMargins,
  XlsxPageSetup,
  XlsxPrintOptions,
} from '@/core/spreadsheet-model';

import { FEATURES } from '@/core/ir';
import { PartCollection, buildOpcPackage, leadTo, transitional } from '@/core/opc';
import { OFFICE_2023_THEME_PALETTE } from '@/core/drawingml/colors';
import { INDEXED_COLORS } from '@/core/indexed-colors';
import { chartCellSource, workbookPrinter } from '@/excel/chart-cells';
import { MediaParts } from '@/excel/writer/media';
import { withoutPrograms } from '@/excel/writer/programs';
import { SPILLS_XML, formulaXml, isSpelled } from '@/excel/writer/formulas-xml';
import { spelledName, withHeaderNames } from '@/excel/writer/table-names';
import { booksRead, externalBookPart } from '@/excel/writer/external-books';
import { hyperlinksXml } from '@/excel/writer/links-xml';
import { rulesXml, sparklinesXml } from '@/excel/writer/rules-xml';
import { writeSheetDrawing } from '@/excel/writer/sheet-drawing-part';
import { leftOfSheet } from '@/excel/writer/sheet-losses';
import { CT_VML, writeSheetNotes } from '@/excel/writer/sheet-notes-part';
import { sharedStringsXml } from '@/excel/writer/strings-xml';
import { leftOfWorkbook, workbookXml } from '@/excel/writer/workbook-xml';
import {
  mayRepeat,
  withoutRepeats,
  writeCarriedData,
  writeProperties,
} from '@/excel/writer/properties';
import { protectionXml } from '@/excel/writer/protection-xml';
import { hasSameCells, workbookSource } from '@/excel/workbook-source';
import { sameTree } from '@/core/same-tree';
import { formatNumbers, leftOfStyles, storedStylesXml, stylesXml } from '@/excel/writer/styles-xml';
import { extendedValidationsXml, validationsXml } from '@/excel/writer/validations-xml';
import {
  DRAWING_NS,
  MAIN_NS,
  R_NS,
  XML_DECL,
  cellRef,
  escapeAttr,
  escapeCellText,
  escapeText,
  rangeRef,
} from '@/excel/writer/xml';

const encoder = new TextEncoder();
const WORKBOOK_PART = 'xl/workbook.xml';

const REL_OFFICE_DOCUMENT =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument';
const REL_WORKSHEET =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet';
const REL_SHARED_STRINGS =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings';
const REL_STYLES = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles';
const REL_TABLE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/table';
const REL_CHARTSHEET =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/chartsheet';
const REL_EXTERNAL_LINK =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLink';
const REL_HYPERLINK =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink';
const REL_METADATA =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/sheetMetadata';
const REL_THEME = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme';
const REL_IMAGE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image';
const REL_DRAWING = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing';

const CT_WORKBOOK = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml';
const CT_WORKSHEET = 'application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml';
const CT_CHARTSHEET = 'application/vnd.openxmlformats-officedocument.spreadsheetml.chartsheet+xml';
const CT_EXTERNAL_LINK =
  'application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml';
const CT_METADATA = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml';
const CT_THEME = 'application/vnd.openxmlformats-officedocument.theme+xml';
const CT_SHARED_STRINGS =
  'application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml';
const CT_STYLES = 'application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml';
const CT_TABLE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml';

/**
 * Serialize a {@link SheetDoc} back to a `.xlsx` (E-SHEET SD1). The first writer
 * that consumes the SpreadsheetML IR node directly (not the FlowDoc projection),
 * so the cells keep their RAW value + style index and the SheetDoc is a stable
 * round-trip fixpoint (SD2). Re-emits the full grid surface — values, shared
 * strings, styles, merges, column/row geometry, the page model, conditional
 * formatting, sparklines, table parts and embedded charts — through the core OPC
 * writer.
 *
 * @param given The spreadsheet IR tree to write.
 * @returns The encoded `.xlsx` bytes and any write-time losses (e.g. a chart
 *   frame whose data could not be resolved).
 */
export function writeXlsx(given: SheetDoc): WriteResult {
  const { doc: allowed, losses: programs } = withoutPrograms(given);
  const { doc: sheet, losses: headers } = withHeaderNames(allowed);
  const losses: Array<Loss> = [...programs, ...headers];
  const file = sheet.source && workbookSource(sheet.source);
  const { source, left: repeated } =
    file && mayRepeat(file) && !hasSameCells(given, sheet.source)
      ? withoutRepeats(file)
      : { source: file, left: [] };
  const parts = new PartCollection();
  const media = new MediaParts(sheet.resources, parts);
  const workbookRels: Array<Relationship> = [];
  const relate = (type: string, target: string): string => {
    const id = `rId${workbookRels.length + 1}`;
    workbookRels.push(leadTo(WORKBOOK_PART, id, type, target));
    return id;
  };
  let tableCounter = 0;
  const cells = chartCellSource(
    sheet.sheets,
    sheet.definedNames,
    workbookPrinter(sheet.sharedStrings, sheet.styles, sheet.date1904),
    sheet.date1904,
  );

  // What a colour of the written workbook can point at: the slots of its theme,
  // or of the one Excel takes for a workbook without, and the usual palette.
  const theme = themePart(sheet.theme);
  const colors: WorkbookColors = {
    theme: (theme && sheet.themePalette) ?? OFFICE_2023_THEME_PALETTE,
    indexed: sheet.styles.palette ?? INDEXED_COLORS,
  };
  let ruleCounter = 0;
  const rules: RuleTables = {
    dxfs: sheet.styles.dxfs ?? [],
    inline: [],
    colors,
    formatId: formatNumbers(sheet.styles),
    nextId: () => ++ruleCounter,
  };

  const sheets = sheet.sheets.map((s, i): string => {
    const where = `sheet "${s.name}"`;
    // §18.3.1.12 — a sheet that is nothing but its chart, as long as it has one.
    const chartOnly =
      s.grid.chartSheet === true &&
      (s.charts ?? []).some((c) => sheet.chartData?.has(c.chartPartPath) === true);
    const wsPath = `xl/${chartOnly ? 'chartsheets' : 'worksheets'}/sheet${i + 1}.xml`;
    const wsRels: Array<Relationship> = [];

    // §18.5 table parts (E-SHEET SD3b): one tableN.xml per table + a worksheet
    // relationship; the worksheet's <tableParts> references them by rId.
    const tableRelIds = (s.grid.tables ?? []).map((t) => {
      const id = ++tableCounter;
      const place = parts.add('xl/tables/table1.xml', CT_TABLE, tableXml(t, id));
      wsRels.push(leadTo(wsPath, `rIdTbl${id}`, REL_TABLE, place));
      return `rIdTbl${id}`;
    });

    // §20.5 — what lies over the cells: one drawing, and the parts it leads to.
    const drawing = writeSheetDrawing(s, sheet, {
      parts,
      media,
      losses,
      cells,
      keepsTheme: theme !== undefined,
    });
    const drawingRelId = drawing === undefined ? undefined : 'rIdDraw';
    if (drawing !== undefined) wsRels.push(leadTo(wsPath, 'rIdDraw', REL_DRAWING, drawing));

    // §18.3.1.51 — a chart sheet has no cells to note.
    const notes = chartOnly
      ? undefined
      : writeSheetNotes(s, i + 1, wsPath, sheet, { parts, losses, colors });
    wsRels.push(...(notes?.relationships ?? []));

    let linkCounter = 0;
    const hyperlinks = hyperlinksXml(s, (target) => {
      const id = `rIdLink${++linkCounter}`;
      wsRels.push({ id, type: REL_HYPERLINK, target, targetMode: 'External' });
      return id;
    });
    if (hyperlinks.refused > 0) {
      losses.push({
        severity: 'degraded',
        feature: FEATURES.hyperlinks,
        detail: `${hyperlinks.refused} link(s) whose target has a disallowed scheme are written as plain text`,
        where,
      });
    }

    losses.push(...leftOfSheet(s));

    const unspelled = s.grid.cells.filter((c) => c.formula && !isSpelled(c.formula)).length;
    if (unspelled > 0) {
      losses.push({
        severity: 'degraded',
        feature: FEATURES.formulas,
        detail: `${unspelled} formula(s) could not be written; their cells keep the results`,
        where,
      });
    }

    const place = parts.add(
      wsPath,
      chartOnly ? CT_CHARTSHEET : CT_WORKSHEET,
      chartOnly
        ? chartSheetXml(s.grid, drawingRelId)
        : worksheetXml(s.grid, sheet.sharedStrings, rules, {
            hyperlinks: hyperlinks.xml,
            drawingRelId,
            boxesRelId: notes?.boxesRelId,
            tableRelIds,
          }),
    );
    parts.relate(place, wsRels);
    return relate(chartOnly ? REL_CHARTSHEET : REL_WORKSHEET, place);
  });

  const texts = sharedStringsXml(sheet.sharedStrings, sheet.sharedStringRuns, sheet.sheets, colors);
  relate(REL_SHARED_STRINGS, parts.add('xl/sharedStrings.xml', CT_SHARED_STRINGS, texts));
  const { inline, formatId } = rules;
  const stored = source?.styles;
  // By the theme too: the colours of the part go by it.
  const isStored =
    sameTree(stored?.read, sheet.styles) &&
    sameTree(source?.theme, sheet.theme?.xml) &&
    !theme === !sheet.theme;
  const own =
    stored && isStored
      ? storedStylesXml(stored.xml, sheet.styles, inline, formatId, colors)
      : undefined;
  const styles = own ?? stylesXml(sheet.styles, inline, formatId, colors);
  if (styles !== undefined) relate(REL_STYLES, parts.add('xl/styles.xml', CT_STYLES, styles));
  if (theme) {
    const place = parts.add('xl/theme/theme1.xml', CT_THEME, theme);
    parts.relate(
      place,
      [...(sheet.theme?.pictures ?? [])].flatMap(([id, picture]) => {
        const image = media.placeOf(picture);
        return image === undefined ? [] : [leadTo(place, id, REL_IMAGE, image)];
      }),
    );
    relate(REL_THEME, place);
  }
  if (sheet.sheets.some((s) => s.grid.cells.some((c) => c.formula?.spills))) {
    relate(REL_METADATA, parts.add('xl/metadata.xml', CT_METADATA, SPILLS_XML));
  }
  const read = booksRead(sheet);
  const books = (sheet.externalBooks ?? []).map((book, i) => ({
    book,
    ...externalBookPart(book, read.has(i + 1)),
  }));
  const externalBooks = books.map(({ book, data }) => {
    const place = parts.add('xl/externalLinks/externalLink1.xml', CT_EXTERNAL_LINK, data);
    parts.relate(
      place,
      book.targets.map((target) => parts.lead(place, target)),
    );
    return relate(REL_EXTERNAL_LINK, place);
  });
  const left = [
    ...(sheet.unread ?? []),
    ...repeated,
    ...(books.some(({ leaves }) => leaves)
      ? ['values of another workbook that no formula reads']
      : []),
    ...(source ? leftOfWorkbook(source) : []),
    ...(stored && own === undefined ? leftOfStyles(stored.xml) : []),
  ];
  if (left.length > 0) {
    losses.push({
      severity: 'dropped',
      feature: FEATURES.unread,
      detail: `the workbook also has ${[...new Set(left)].join(', ')}; none of it is written`,
    });
  }
  writeCarriedData(source?.data ?? [], parts, relate);
  const properties = writeProperties(sheet.info, source, parts);

  const links = { sheets, externalBooks };
  const workbook: OpcPart = {
    path: WORKBOOK_PART,
    data: encoder.encode(workbookXml(sheet, source, links, theme && sheet.theme?.version)),
    contentType: CT_WORKBOOK,
  };
  const bytes = buildOpcPackage({
    parts: [workbook, ...parts.parts],
    rootRelationships: [leadTo('', 'rId1', REL_OFFICE_DOCUMENT, WORKBOOK_PART), ...properties],
    partRelationships: [
      { sourcePart: WORKBOOK_PART, relationships: workbookRels },
      ...parts.relationships,
    ],
    ...(parts.parts.some(({ contentType }) => contentType === CT_VML)
      ? { defaultsByExtension: { vml: CT_VML } }
      : {}),
  });

  return { bytes, losses };
}

/** The `.xlsx` {@link DocumentWriter}: a thin wrapper over {@link writeXlsx}. */
export const xlsxWriter: DocumentWriter<SheetDoc> = {
  id: 'xlsx',
  consumes: 'sheet',
  supports: new Set([FEATURES.text, FEATURES.tables]),
  write: (doc) => writeXlsx(doc),
};

// ── workbook.xml ───────────────────────────────────────────────────────────

// §20.1.6.9 — the theme part as this workbook can hold it. ISO 29500 Strict
// calls the same elements by other namespaces, and the workbook written is a
// transitional one; a theme in any other (a beta of Excel 2007 had its own) is
// one Excel does not know.
function themePart(theme: SheetTheme | undefined): Uint8Array | undefined {
  if (!theme) return undefined;
  const text = new TextDecoder().decode(theme.xml);
  if (text.includes(DRAWING_NS)) return theme.xml;
  const named = transitional(text);
  return named.includes(DRAWING_NS) ? encoder.encode(named) : undefined;
}

// ── worksheet.xml ──────────────────────────────────────────────────────────

/** What of a worksheet stands in parts of its own, by the relationships to them. */
interface SheetLinks {
  /** The `<hyperlinks>` element. */
  readonly hyperlinks: string;
  readonly drawingRelId: string | undefined;
  /** The boxes of its notes. */
  readonly boxesRelId: string | undefined;
  readonly tableRelIds: ReadonlyArray<string>;
}

function worksheetXml(
  grid: ParsedWorksheet,
  sharedStrings: ReadonlyArray<string>,
  tables: RuleTables,
  { hyperlinks, drawingRelId, boxesRelId, tableRelIds }: SheetLinks,
): string {
  const dimension =
    grid.maxRow >= 0 && grid.maxColumn >= 0
      ? `<dimension ref="A1:${cellRef(grid.maxRow, grid.maxColumn)}"/>`
      : '<dimension ref="A1"/>';

  const heightByRow = new Map(grid.rowHeights.map((rh) => [rh.row, rh]));

  // Group cells by row, ascending; cells within a row ascending by column. A
  // file may state a cell twice, which Excel does not open: the last is it.
  const cellsByRow = new Map<number, Map<number, WorksheetCell>>();
  for (const cell of grid.cells) {
    let row = cellsByRow.get(cell.row);
    if (!row) {
      row = new Map();
      cellsByRow.set(cell.row, row);
    }
    row.set(cell.column, cell);
  }
  const styleByRow = new Map(grid.rowStyles?.map((rs) => [rs.row, rs.styleIndex]));
  const rowIndices = new Set<number>([
    ...cellsByRow.keys(),
    ...heightByRow.keys(),
    ...styleByRow.keys(),
  ]);
  const sortedRows = [...rowIndices].sort((a, b) => a - b);

  const rowsXml = sortedRows
    .map((r) => {
      const cells = [...(cellsByRow.get(r)?.values() ?? [])].sort((a, b) => a.column - b.column);
      const h = heightByRow.get(r);
      // A hidden row that states no height is read as one of 0.
      const heightAttrs =
        h && (h.heightPt > 0 || !h.hidden)
          ? ` ht="${h.heightPt}"${h.customHeight ? ' customHeight="1"' : ''}`
          : '';
      const hidden = h?.hidden ? ' hidden="1"' : '';
      const style = styleByRow.get(r);
      const format = style === undefined ? '' : ` s="${style}" customFormat="1"`;
      return `<row r="${r + 1}"${format}${heightAttrs}${hidden}>${cells
        .map((c) => cellXml(c, sharedStrings))
        .join('')}</row>`;
    })
    .join('');

  const mergesXml =
    grid.merges.length > 0
      ? `<mergeCells count="${grid.merges.length}">${grid.merges
          .map(
            (m) =>
              `<mergeCell ref="${cellRef(m.startRow, m.startColumn)}:${cellRef(
                m.endRow,
                m.endColumn,
              )}"/>`,
          )
          .join('')}</mergeCells>`
      : '';

  const rules = rulesXml(grid.conditionalFormats, tables);
  const extensions =
    rules.extension +
    extendedValidationsXml(grid.extendedValidations) +
    sparklinesXml(grid.sparklines);

  // Worksheet child order follows the ECMA-376 §18.3.1.99 sequence so the output
  // opens in Excel and round-trips through the reader (E-SHEET SD3a).
  return (
    XML_DECL +
    `<worksheet xmlns="${MAIN_NS}" xmlns:r="${R_NS}">` +
    (grid.fitToPage ? '<sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>' : '') +
    dimension +
    sheetViewsXml(grid.pane, grid.showGridLines, grid.rightToLeft) +
    sheetFormatXml(grid) +
    colsXml(grid) +
    `<sheetData>${rowsXml}</sheetData>` +
    protectionXml(grid) +
    mergesXml +
    rules.main +
    validationsXml(grid.dataValidations) +
    hyperlinks +
    printOptionsXml(grid.printOptions) +
    pageMarginsXml(grid.pageMargins) +
    pageSetupXml(grid.pageSetup) +
    headerFooterXml(grid.headerFooter) +
    breaksXml('rowBreaks', grid.rowBreaks) +
    breaksXml('colBreaks', grid.colBreaks) +
    // §18.3.1.99 child order: the drawings, the tables, then extLst.
    (drawingRelId ? `<drawing r:id="${drawingRelId}"/>` : '') +
    (boxesRelId ? `<legacyDrawing r:id="${boxesRelId}"/>` : '') +
    (tableRelIds.length > 0
      ? `<tableParts count="${tableRelIds.length}">${tableRelIds
          .map((id) => `<tablePart r:id="${id}"/>`)
          .join('')}</tableParts>`
      : '') +
    (extensions ? `<extLst>${extensions}</extLst>` : '') +
    '</worksheet>'
  );
}

// §18.3.1.12 `<chartsheet>` — a sheet that is its chart and the page it prints on.
function chartSheetXml(grid: ParsedWorksheet, drawingRelId: string | undefined): string {
  const { paperSize, orientation } = grid.pageSetup ?? {};
  return (
    XML_DECL +
    `<chartsheet xmlns="${MAIN_NS}" xmlns:r="${R_NS}">` +
    '<sheetViews><sheetView zoomToFit="1" workbookViewId="0"/></sheetViews>' +
    protectionXml(grid, true) +
    pageMarginsXml(grid.pageMargins) +
    pageSetupXml({
      ...(paperSize !== undefined ? { paperSize } : {}),
      ...(orientation !== undefined ? { orientation } : {}),
    }) +
    headerFooterXml(grid.headerFooter) +
    (drawingRelId ? `<drawing r:id="${drawingRelId}"/>` : '') +
    '</chartsheet>'
  );
}

// §18.3.1.13 `<col>` — the widths of the columns, and the formats they hand to
// the cells the sheet does not write. The model keeps the two apart, each with
// spans of its own, and one element states both: it is cut wherever either ends.
// A format without a width has the sheet's usual one stated with it, since Excel
// prints a `<col>` that says none as no column at all (our probe run1w).
function colsXml(grid: ParsedWorksheet): string {
  const styles = grid.columnStyles ?? [];
  const spans = [...grid.columns, ...styles];
  if (spans.length === 0) return '';
  const usual = grid.defaultColWidthChars ?? (grid.baseColWidthChars ?? 8) + 1.140625;
  const starts = [...new Set(spans.flatMap((s) => [s.min, s.max + 1]))].sort((a, b) => a - b);
  const cols = starts.slice(0, -1).map((min, i) => {
    const max = starts[i + 1]! - 1;
    const over = <TSpan extends { readonly min: number; readonly max: number }>(
      list: ReadonlyArray<TSpan>,
    ): TSpan | undefined => list.find((s) => s.min <= min && max <= s.max);
    const width = over(grid.columns);
    const style = over(styles);
    if (!width && !style) return '';
    return (
      `<col min="${min}" max="${max}" width="${width?.widthChars ?? usual}"` +
      (width ? ' customWidth="1"' : '') +
      (style ? ` style="${style.styleIndex}"` : '') +
      (width?.hidden ? ' hidden="1"' : '') +
      '/>'
    );
  });
  return `<cols>${cols.join('')}</cols>`;
}

// §18.3.1.66 <sheetViews><sheetView><pane> — re-emit a frozen pane so the freeze
// survives a round-trip. The reader reads only xSplit/ySplit/state; topLeftCell
// and activePane are written for Excel's benefit but ignored on re-read. A
// sheet that hides its gridlines says so on the view (§18.3.1.87), and so does
// one that reads from the right.
function sheetViewsXml(
  pane: SheetPane | undefined,
  showGridLines?: boolean,
  rightToLeft?: boolean,
): string {
  const grid =
    (showGridLines === false ? ' showGridLines="0"' : '') + (rightToLeft ? ' rightToLeft="1"' : '');
  if (!pane || (pane.frozenRows <= 0 && pane.frozenCols <= 0)) {
    return grid ? `<sheetViews><sheetView${grid} workbookViewId="0"/></sheetViews>` : '';
  }
  const { frozenRows, frozenCols } = pane;
  const topLeftCell = cellRef(frozenRows, frozenCols);
  const activePane =
    frozenRows > 0 && frozenCols > 0 ? 'bottomRight' : frozenRows > 0 ? 'bottomLeft' : 'topRight';
  const attrs =
    (frozenCols > 0 ? ` xSplit="${frozenCols}"` : '') +
    (frozenRows > 0 ? ` ySplit="${frozenRows}"` : '') +
    ` topLeftCell="${topLeftCell}" activePane="${activePane}" state="frozen"`;
  return `<sheetViews><sheetView${grid} workbookViewId="0"><pane${attrs}/></sheetView></sheetViews>`;
}

// §18.3.1.81 `<sheetFormatPr>` — the width and height of every column and row
// that states none, which are the cells the drawings over them are held by. The
// element has to say a height: Excel's 15pt for Calibri 11, where none was read.
function sheetFormatXml(grid: ParsedWorksheet): string {
  const { baseColWidthChars: base, defaultColWidthChars: width, defaultRowHeightPt: height } = grid;
  if (base === undefined && width === undefined && height === undefined) return '';
  return (
    '<sheetFormatPr' +
    (base !== undefined ? ` baseColWidth="${base}"` : '') +
    (width !== undefined ? ` defaultColWidth="${width}"` : '') +
    ` defaultRowHeight="${height ?? 15}"` +
    (grid.defaultRowHeightCustom ? ' customHeight="1"' : '') +
    '/>'
  );
}

// §18.5.1.2 xl/tables/tableN.xml. Its columns keep their names — a structured
// reference (`tblIncome[Amount]`) finds a column by nothing else; the resolved
// header/band colours are NOT written — the reader re-derives them from the
// style name + theme (E-SHEET SD3b).
function tableXml(t: ExcelTable, id: number): string {
  const ref = rangeRef(t.ref);
  const name = t.name ?? `Table${id}`;
  const ncols = t.ref.endColumn - t.ref.startColumn + 1;
  const columns = Array.from(
    { length: ncols },
    (_, c) =>
      `<tableColumn id="${c + 1}" name="${escapeAttr(spelledName(t.columns?.[c] ?? `Column${c + 1}`))}"/>`,
  ).join('');
  const styleInfo = t.styleName
    ? `<tableStyleInfo name="${escapeAttr(t.styleName)}" showFirstColumn="${
        t.showFirstColumn ? 1 : 0
      }" showLastColumn="${t.showLastColumn ? 1 : 0}" showRowStripes="${
        t.showRowStripes ? 1 : 0
      }" showColumnStripes="${t.showColumnStripes ? 1 : 0}"/>`
    : '';
  return (
    XML_DECL +
    `<table xmlns="${MAIN_NS}" id="${id}" name="${escapeAttr(name)}" displayName="${escapeAttr(
      name,
    )}" ref="${ref}"${t.headerRowCount !== 1 ? ` headerRowCount="${t.headerRowCount}"` : ''}${
      t.totalsRowCount ? ` totalsRowCount="${t.totalsRowCount}"` : ' totalsRowShown="0"'
    }>` +
    (t.autoFilter ? `<autoFilter ref="${ref}"/>` : '') +
    `<tableColumns count="${ncols}">${columns}</tableColumns>` +
    styleInfo +
    '</table>'
  );
}

function printOptionsXml(po: XlsxPrintOptions | undefined): string {
  if (!po) return '';
  const flag = (name: string, v: boolean | undefined): string =>
    v !== undefined ? ` ${name}="${v ? '1' : '0'}"` : '';
  const attrs =
    flag('headings', po.headings) +
    flag('gridLines', po.gridLines) +
    flag('horizontalCentered', po.horizontalCentered) +
    flag('verticalCentered', po.verticalCentered);
  return attrs ? `<printOptions${attrs}/>` : '';
}

function pageMarginsXml(m: XlsxPageMargins | undefined): string {
  if (!m) return '';
  return (
    `<pageMargins left="${m.leftInches}" right="${m.rightInches}"` +
    ` top="${m.topInches}" bottom="${m.bottomInches}"` +
    (m.headerInches !== undefined ? ` header="${m.headerInches}"` : '') +
    (m.footerInches !== undefined ? ` footer="${m.footerInches}"` : '') +
    '/>'
  );
}

function pageSetupXml(s: XlsxPageSetup | undefined): string {
  if (!s) return '';
  const attr = (name: string, v: number | string | undefined): string =>
    v !== undefined ? ` ${name}="${v}"` : '';
  const attrs =
    attr('paperSize', s.paperSize) +
    attr('orientation', s.orientation) +
    attr('scale', s.scale) +
    attr('fitToWidth', s.fitToWidth) +
    attr('fitToHeight', s.fitToHeight) +
    attr('cellComments', s.cellComments);
  return attrs ? `<pageSetup${attrs}/>` : '';
}

// §18.3.1.46 — the bands above and below every page, in Excel's own codes.
function headerFooterXml(hf: HeaderFooter | undefined): string {
  if (!hf) return '';
  const band = (tag: string, text: string | undefined): string =>
    text ? `<${tag}>${escapeText(text)}</${tag}>` : '';
  return `<headerFooter>${band('oddHeader', hf.oddHeader)}${band('oddFooter', hf.oddFooter)}</headerFooter>`;
}

function breaksXml(tag: string, breaks: ReadonlyArray<number> | undefined): string {
  if (!breaks || breaks.length === 0) return '';
  const brks = breaks.map((id) => `<brk id="${id}" man="1"/>`).join('');
  return `<${tag} count="${breaks.length}" manualBreakCount="${breaks.length}">${brks}</${tag}>`;
}

function cellXml(cell: WorksheetCell, sharedStrings: ReadonlyArray<string>): string {
  const { formula, styleIndex, inlineText } = cell;
  const formulaTag = formulaXml(formula);
  // §18.18.11 — the text a formula comes to stands in its cell (`str`), not among
  // the workbook's own.
  const isResult = formulaTag !== '' && (cell.type === 's' || cell.type === 'inlineStr');
  const type = isResult ? 'str' : cell.type;
  const value = !isResult
    ? cell.rawValue
    : cell.type === 's'
      ? (sharedStrings[Number(cell.rawValue)] ?? '')
      : (inlineText ?? '');
  const start =
    `<c r="${cellRef(cell.row, cell.column)}"` +
    (styleIndex !== undefined ? ` s="${styleIndex}"` : '') +
    // `n` is the default type and is emitted without a t attribute (round-trips).
    (type === 'n' ? '' : ` t="${type}"`) +
    (formula?.spills ? ' cm="1"' : '');
  if (type === 'inlineStr') {
    return `${start}><is><t xml:space="preserve">${escapeCellText(inlineText ?? '')}</t></is></c>`;
  }
  const inner = formulaTag + (value === '' ? '' : `<v>${escapeCellText(value)}</v>`);
  return inner === '' ? `${start}/>` : `${start}>${inner}</c>`;
}
