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
import type { ChartCellSource } from '@/core/drawingml/chart-caches';
import type { WorkbookColors } from '@/excel/styles-parser';
import type { RuleTables } from '@/excel/writer/rules-xml';
import type { OwnSheet } from '@/excel/writer/sheet-settings';
import type { SheetRanges } from '@/excel/writer/sheet-ranges';
import type { Loss } from '@/core/ir';
import type { OpcPart, Relationship } from '@/core/opc';
import type { Dxf, ParsedWorksheet, WorksheetCell } from '@/core/spreadsheet-model';

import { FEATURES } from '@/core/ir';
import { PartCollection, buildOpcPackage, leadTo, transitional } from '@/core/opc';
import { OFFICE_2023_THEME_PALETTE } from '@/core/drawingml/colors';
import { INDEXED_COLORS } from '@/core/indexed-colors';
import { chartCellSource, workbookPrinter } from '@/excel/chart-cells';
import { MediaParts } from '@/excel/writer/media';
import { withoutPrograms } from '@/excel/writer/programs';
import { SPILLS_XML, formulaXml, isSpelled } from '@/excel/writer/formulas-xml';
import { withHeaderNames } from '@/excel/writer/table-names';
import { withLabelledTotals } from '@/excel/writer/table-totals';
import { isFormulaIn, keepsNames, tableXml } from '@/excel/writer/tables-xml';
import { originalSheet } from '@/excel/writer/original-sheet';
import { sheetRanges } from '@/excel/writer/sheet-ranges';
import { booksRead, externalBookPart } from '@/excel/writer/external-books';
import { hyperlinksXml } from '@/excel/writer/links-xml';
import { rulesXml, sparklinesXml } from '@/excel/writer/rules-xml';
import { writeSheetDrawing } from '@/excel/writer/sheet-drawing-part';
import { StoredCharts } from '@/excel/writer/stored-charts';
import { leftOfSheet } from '@/excel/writer/sheet-losses';
import { CT_VML, writeSheetNotes } from '@/excel/writer/sheet-notes-part';
import {
  calculationXml,
  columnsXml,
  formatXml,
  keepsPrinter,
  leftOfOwnSheet,
  outlineAttributes,
  ownSheet,
  pageXml,
  phoneticXml,
  propertiesXml,
  sheetExtensionsXml,
  viewsXml,
} from '@/excel/writer/sheet-settings';
import { richTextXml, sharedStringsXml } from '@/excel/writer/strings-xml';
import { frontSheet, leftOfWorkbook, windowsOf, workbookXml } from '@/excel/writer/workbook-xml';
import {
  mayRepeat,
  withoutRepeats,
  writeCarriedData,
  writeProperties,
} from '@/excel/writer/properties';
import { protectionXml } from '@/excel/writer/protection-xml';
import { hasSameCells, workbookSource } from '@/excel/workbook-source';
import { readXlsxToSheetDoc } from '@/excel/xlsx-reader';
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
const REL_PRINTER =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/printerSettings';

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
  const { doc: allowed, losses: programs, isWritten } = withoutPrograms(given);
  const { doc: headed, named, losses: headers } = withHeaderNames(allowed);
  const { doc: sheet, losses: totals } = withLabelledTotals(headed);
  const losses: Array<Loss> = [...programs, ...headers, ...totals];
  const file = sheet.source && workbookSource(sheet.source);
  let itself: SheetDoc | undefined;
  const asItWas = (): SheetDoc => (itself ??= readXlsxToSheetDoc(sheet.source!));
  let hasSame: boolean | undefined;
  const isSame = (): boolean => (hasSame ??= hasSameCells(given, asItWas()));
  const { source, left: repeated } =
    file && mayRepeat(file) && !isSame() ? withoutRepeats(file) : { source: file, left: [] };
  const parts = new PartCollection();
  const media = new MediaParts(sheet.resources, parts);
  const workbookRels: Array<Relationship> = [];
  const relate = (type: string, target: string): string => {
    const id = `rId${workbookRels.length + 1}`;
    workbookRels.push(leadTo(WORKBOOK_PART, id, type, target));
    return id;
  };
  let tableCounter = 0;
  const cells = cellsOf(sheet);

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

  const stored = source?.styles;
  // By the theme too: the colours of the part, and of the charts, go by it.
  const hasItsTheme = sameTree(source?.theme, sheet.theme?.xml) && !theme === !sheet.theme;
  const ownStyles = hasItsTheme && sameTree(stored?.read, sheet.styles) ? stored?.xml : undefined;
  const inOwnStyles = (added: ReadonlyArray<Dxf>): string | undefined =>
    ownStyles && storedStylesXml(ownStyles, sheet.styles, added, rules.formatId, colors);
  const keepsStyles = inOwnStyles([]) !== undefined;
  const charts = new StoredCharts(
    (hasItsTheme && source?.charts) || new Map(),
    source?.isOf2007 === true,
    sheet,
    asItWas,
    isSame,
    cellsOf,
  );
  const [front, windows] = [frontSheet(sheet), windowsOf(source)];
  // §18.3.1.12 — a sheet that is nothing but its chart, as long as it has one.
  const isChart = sheet.sheets.map(
    ({ grid, charts = [] }) =>
      grid.chartSheet === true &&
      charts.some((c) => sheet.chartData?.has(c.chartPartPath) === true),
  );
  const own = sheet.sheets.map((_, i) => ownSheet(source, sheet.sheets, i, isChart[i]!));
  const sheetNames = sheet.sheets.map(({ name }) => name);
  const isNamedAsItWas =
    (source?.sheets ?? []).every(({ name }) => sheetNames.includes(name)) &&
    keepsNames(
      allowed.sheets.flatMap(({ grid }) => grid.tables ?? []),
      own.flatMap(({ tables }) => tables),
    );
  const left: Array<string> = [];

  const sheets = sheet.sheets.map((s, i): string => {
    const where = `sheet "${s.name}"`;
    const chartOnly = isChart[i]!;
    const wsPath = `xl/${chartOnly ? 'chartsheets' : 'worksheets'}/sheet${i + 1}.xml`;
    const wsRels: Array<Relationship> = [];

    const original = originalSheet(given, given.sheets[i]!, asItWas, own[i]!.name);

    // §18.5 table parts (E-SHEET SD3b): one tableN.xml per table + a worksheet
    // relationship; the worksheet's <tableParts> references them by rId.
    const tableRelIds = (s.grid.tables ?? []).map((t) => {
      const id = ++tableCounter;
      const table = tableXml(
        t,
        id,
        own[i]!.tables.find(({ was }) => was.name === t.name),
        {
          changedIn: original.changedIn,
          textsIn: original.textsIn,
          isFormulaIn: (range, formula) => isFormulaIn(given.sheets[i]!, range, formula),
          keepsStyles,
          formulaNow: (formula) =>
            isNamedAsItWas && isWritten(formula) ? named(formula) : undefined,
          cellAt: (row, column) =>
            s.grid.cells.find((cell) => cell.row === row && cell.column === column),
          sharedStrings: sheet.sharedStrings,
        },
      );
      left.push(...table.left);
      const place = parts.add('xl/tables/table1.xml', CT_TABLE, table.xml);
      wsRels.push(leadTo(wsPath, `rIdTbl${id}`, REL_TABLE, place));
      return `rIdTbl${id}`;
    });
    const ranges = sheetRanges(own[i]!, original, sheetNames, keepsStyles);
    left.push(...ranges.left);

    // §20.5 — what lies over the cells: one drawing, and the parts it leads to.
    const drawing = writeSheetDrawing(s, sheet, {
      parts,
      media,
      losses,
      cells,
      charts,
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

    const lead = (id: string, type: string, target: string): string => {
      wsRels.push(leadTo(wsPath, id, type, target));
      return id;
    };
    const { printer, background } = own[i]!;
    const settings: SheetSettings = {
      own: own[i]!,
      isFront: i === front,
      windows,
      keepsStyles,
      ranges,
      printerRelId:
        printer && keepsPrinter(s.grid, own[i]!)
          ? lead('rIdPrinter', REL_PRINTER, parts.place(printer))
          : undefined,
      backgroundRelId: background && lead('rIdBack', REL_IMAGE, parts.place(background)),
    };

    const place = parts.add(
      wsPath,
      chartOnly ? CT_CHARTSHEET : CT_WORKSHEET,
      chartOnly
        ? chartSheetXml(s.grid, drawingRelId, settings)
        : worksheetXml(
            s.grid,
            sheet.sharedStrings,
            rules,
            {
              hyperlinks: hyperlinks.xml,
              drawingRelId,
              boxesRelId: notes?.boxesRelId,
              tableRelIds,
            },
            settings,
          ),
    );
    parts.relate(place, wsRels);
    return relate(chartOnly ? REL_CHARTSHEET : REL_WORKSHEET, place);
  });

  const texts = sharedStringsXml(sheet.sharedStrings, sheet.sharedStringRuns, sheet.sheets, colors);
  relate(REL_SHARED_STRINGS, parts.add('xl/sharedStrings.xml', CT_SHARED_STRINGS, texts));
  const { inline, formatId } = rules;
  const kept = inOwnStyles(inline);
  const styles = kept ?? stylesXml(sheet.styles, inline, formatId, colors);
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
  const lacks = [
    ...(sheet.unread ?? []),
    ...repeated,
    ...(books.some(({ leaves }) => leaves)
      ? ['values of another workbook that no formula reads']
      : []),
    ...(source ? leftOfWorkbook(source) : []),
    ...(stored && kept === undefined ? leftOfStyles(stored.xml) : []),
    ...left,
    ...sheet.sheets.flatMap(({ grid }, i) => leftOfOwnSheet(grid, own[i]!)),
  ];
  if (lacks.length > 0) {
    losses.push({
      severity: 'dropped',
      feature: FEATURES.unread,
      detail: `the workbook also has ${[...new Set(lacks)].join(', ')}; none of it is written`,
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

/** What a sheet had in its file beside what the tree has of it, and what of that goes back. */
interface SheetSettings {
  readonly own: OwnSheet;
  /** Whether the workbook opens on it. */
  readonly isFront: boolean;
  /** How many windows the workbook has. */
  readonly windows: number;
  /** Whether the fonts and the formats of the workbook have the numbers they had. */
  readonly keepsStyles: boolean;
  /** What it says of ranges of its cells. */
  readonly ranges: SheetRanges;
  readonly printerRelId: string | undefined;
  readonly backgroundRelId: string | undefined;
}

function worksheetXml(
  grid: ParsedWorksheet,
  sharedStrings: ReadonlyArray<string>,
  tables: RuleTables,
  { hyperlinks, drawingRelId, boxesRelId, tableRelIds }: SheetLinks,
  { own, isFront, windows, keepsStyles, ranges, printerRelId, backgroundRelId }: SheetSettings,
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
  const outlineByRow = new Map(grid.rowOutlines?.map((outline) => [outline.row, outline]));
  const rowIndices = new Set<number>([
    ...cellsByRow.keys(),
    ...heightByRow.keys(),
    ...styleByRow.keys(),
    ...outlineByRow.keys(),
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
      const outline = outlineAttributes(outlineByRow.get(r));
      return `<row r="${r + 1}"${format}${heightAttrs}${hidden}${outline}>${cells
        .map((c) => cellXml(c, sharedStrings, tables.colors))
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
    sparklinesXml(grid.sparklines) +
    sheetExtensionsXml(own);

  // Worksheet child order follows the ECMA-376 §18.3.1.99 sequence so the output
  // opens in Excel and round-trips through the reader (E-SHEET SD3a).
  return (
    XML_DECL +
    `<worksheet xmlns="${MAIN_NS}" xmlns:r="${R_NS}"${own.stored.namespaces}>` +
    propertiesXml(grid, own, ranges.isFiltered) +
    dimension +
    viewsXml(grid, own, isFront, windows) +
    formatXml(grid, own) +
    columnsXml(grid, own) +
    `<sheetData>${rowsXml}</sheetData>` +
    calculationXml(own) +
    protectionXml(grid) +
    ranges.beforeMerges +
    mergesXml +
    phoneticXml(own, keepsStyles) +
    rules.main +
    validationsXml(grid.dataValidations) +
    hyperlinks +
    pageXml(grid, own, printerRelId) +
    ranges.afterBreaks +
    // §18.3.1.99 child order: the drawings, the tables, then extLst.
    (drawingRelId ? `<drawing r:id="${drawingRelId}"/>` : '') +
    (boxesRelId ? `<legacyDrawing r:id="${boxesRelId}"/>` : '') +
    (backgroundRelId ? `<picture r:id="${backgroundRelId}"/>` : '') +
    (tableRelIds.length > 0
      ? `<tableParts count="${tableRelIds.length}">${tableRelIds
          .map((id) => `<tablePart r:id="${id}"/>`)
          .join('')}</tableParts>`
      : '') +
    (extensions ? `<extLst>${extensions}</extLst>` : '') +
    '</worksheet>'
  );
}

/** What the charts of a workbook read of its cells. */
const cellsOf = (doc: SheetDoc): ChartCellSource =>
  chartCellSource(
    doc.sheets,
    doc.definedNames,
    workbookPrinter(doc.sharedStrings, doc.styles, doc.date1904),
    doc.date1904,
  );

// §18.3.1.12 `<chartsheet>` — a sheet that is its chart and the page it prints on.
function chartSheetXml(
  grid: ParsedWorksheet,
  drawingRelId: string | undefined,
  { own, isFront, windows, printerRelId, backgroundRelId }: SheetSettings,
): string {
  return (
    XML_DECL +
    `<chartsheet xmlns="${MAIN_NS}" xmlns:r="${R_NS}"${own.stored.namespaces}>` +
    propertiesXml(grid, own) +
    (viewsXml(grid, own, isFront, windows) ||
      '<sheetViews><sheetView zoomToFit="1" workbookViewId="0"/></sheetViews>') +
    protectionXml(grid, true) +
    pageXml(grid, own, printerRelId) +
    (drawingRelId ? `<drawing r:id="${drawingRelId}"/>` : '') +
    (backgroundRelId ? `<picture r:id="${backgroundRelId}"/>` : '') +
    '</chartsheet>'
  );
}

function cellXml(
  cell: WorksheetCell,
  sharedStrings: ReadonlyArray<string>,
  colors: WorkbookColors,
): string {
  const { formula, styleIndex, inlineText, inlineRuns } = cell;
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
    return `${start}><is>${richTextXml(inlineText ?? '', inlineRuns, colors)}</is></c>`;
  }
  const inner = formulaTag + (value === '' ? '' : `<v>${escapeCellText(value)}</v>`);
  return inner === '' ? `${start}/>` : `${start}>${inner}</c>`;
}
