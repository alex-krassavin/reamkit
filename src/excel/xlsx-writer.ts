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
import type {
  Sheet,
  SheetCellAnchor,
  SheetCellPoint,
  SheetChartRef,
  SheetDoc,
  SheetTheme,
} from '@/core/ir/sheet';
import type { SheetBox } from '@/excel/drawing-group';
import type { WorkbookColors } from '@/excel/styles-parser';
import type { RuleTables } from '@/excel/writer/rules-xml';
import type { Loss } from '@/core/ir';
import type { ChartCellSource } from '@/core/drawingml/chart-caches';
import type { OpcPart, OpcPartRelationships, Relationship } from '@/core/opc';
import type {
  DataValidation,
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
import { chartLosses } from '@/core/drawingml/chart-losses';
import { chartSpaceLosses, chartSpaceXml } from '@/core/drawingml/chart-serializer';
import { REL_CORE_PROPERTIES, buildOpcPackage, corePropertiesXml } from '@/core/opc';
import { OFFICE_2023_THEME_PALETTE } from '@/core/drawingml/colors';
import { INDEXED_COLORS } from '@/core/indexed-colors';
import { cellsUnder, makeColWidthPt, makeRowHeightPt } from '@/excel/sheet-drawing';
import { columnUnitTwips } from '@/excel/print-model';
import { chartCellSource, workbookPrinter } from '@/excel/chart-cells';
import { MediaParts } from '@/excel/writer/media';
import { withoutPrograms } from '@/excel/writer/programs';
import {
  SPILLS_XML,
  calcPrXml,
  externalBookPart,
  externalReferencesXml,
  formulaXml,
  isSpelled,
} from '@/excel/writer/formulas-xml';
import { rulesXml, sparklinesXml } from '@/excel/writer/rules-xml';
import { formatNumbers, stylesXml } from '@/excel/writer/styles-xml';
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
  transitional,
} from '@/excel/writer/xml';

const encoder = new TextEncoder();
const EMU_PER_PT = 12700; // §20.1.2.1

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
const REL_METADATA =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/sheetMetadata';
const REL_THEME = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme';
const REL_IMAGE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image';
const REL_DRAWING = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing';
const REL_CHART = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart';
const CT_DRAWING = 'application/vnd.openxmlformats-officedocument.drawing+xml';
const CT_CHART = 'application/vnd.openxmlformats-officedocument.drawingml.chart+xml';
const XDR_NS = 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing';
const A_NS = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const C_NS = 'http://schemas.openxmlformats.org/drawingml/2006/chart';

const CT_WORKBOOK = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml';
const CT_WORKSHEET = 'application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml';
const CT_CHARTSHEET = 'application/vnd.openxmlformats-officedocument.spreadsheetml.chartsheet+xml';
const CT_EXTERNAL_LINK =
  'application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml';
const CT_METADATA = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml';
const CT_THEME = 'application/vnd.openxmlformats-officedocument.theme+xml';
const CT_CORE_PROPERTIES = 'application/vnd.openxmlformats-package.core-properties+xml';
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
  const { doc: sheet, losses: programs } = withoutPrograms(given);
  const losses: Array<Loss> = [...programs];

  const worksheetParts: Array<OpcPart> = [];
  const tableParts: Array<OpcPart> = [];
  const drawingParts: Array<OpcPart> = []; // drawingN.xml + chartN.xml (WT1)
  const worksheetRels: Array<OpcPartRelationships> = [];
  const drawingRels: Array<OpcPartRelationships> = [];
  const sheetEntries: Array<Parameters<typeof workbookXml>[0][number]> = [];
  const workbookRels: Array<Relationship> = [];
  let tableCounter = 0;
  let drawingCounter = 0;
  let chartCounter = 0;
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
    indexed: INDEXED_COLORS,
  };
  let ruleCounter = 0;
  const rules: RuleTables = {
    dxfs: sheet.styles.dxfs ?? [],
    inline: [],
    colors,
    formatId: formatNumbers(sheet.styles),
    nextId: () => ++ruleCounter,
  };
  const media = new MediaParts(sheet.resources);

  sheet.sheets.forEach((s, i) => {
    const idx = i + 1;
    const rid = `rId${idx}`;
    // §18.3.1.12 — a sheet that is nothing but its chart, as long as it has one.
    const chartOnly =
      s.grid.chartSheet === true &&
      (s.charts ?? []).some((c) => sheet.chartData?.has(c.chartPartPath) === true);
    const wsPath = `xl/${chartOnly ? 'chartsheets' : 'worksheets'}/sheet${idx}.xml`;

    const wsRels: Array<Relationship> = [];

    // §18.5 table parts (E-SHEET SD3b): one tableN.xml per table + a worksheet
    // relationship; the worksheet's <tableParts> references them by rId.
    const tableRelIds: Array<string> = [];
    for (const t of s.grid.tables ?? []) {
      const tid = ++tableCounter;
      const tRid = `rIdTbl${tid}`;
      tableRelIds.push(tRid);
      tableParts.push({
        path: `xl/tables/table${tid}.xml`,
        data: encoder.encode(tableXml(t, tid)),
        contentType: CT_TABLE,
      });
      wsRels.push(rel(tRid, REL_TABLE, `../tables/table${tid}.xml`));
    }

    // §20.5 embedded charts (WT1): one drawingN.xml carrying the sheet's chart
    // frames, each referencing a chartN.xml part the chart-serializer emits.
    const drawingRelId = emitSheetCharts(s, sheet, idx, {
      drawingParts,
      drawingRels,
      wsRels,
      nextDrawing: () => ++drawingCounter,
      nextChart: () => ++chartCounter,
      losses,
      cells,
    });

    const unspelled = s.grid.cells.filter((c) => c.formula && !isSpelled(c.formula)).length;
    if (unspelled > 0) {
      losses.push({
        severity: 'degraded',
        feature: FEATURES.formulas,
        detail: `${unspelled} formula(s) could not be written; their cells keep the results`,
        where: `sheet "${s.name}"`,
      });
    }
    if (wsRels.length > 0) worksheetRels.push({ sourcePart: wsPath, relationships: wsRels });

    worksheetParts.push({
      path: wsPath,
      data: encoder.encode(
        chartOnly
          ? chartSheetXml(s.grid, drawingRelId)
          : worksheetXml(s.grid, sheet.sharedStrings, rules, tableRelIds, drawingRelId),
      ),
      contentType: chartOnly ? CT_CHARTSHEET : CT_WORKSHEET,
    });
    workbookRels.push(
      rel(rid, chartOnly ? REL_CHARTSHEET : REL_WORKSHEET, wsPath.slice('xl/'.length)),
    );
    sheetEntries.push({ name: s.name, sheetId: idx, rid, hidden: s.hidden === true });
  });

  if (theme) {
    const relationships = [...(sheet.theme?.pictures ?? [])].flatMap(([id, picture]) => {
      const name = media.nameOf(picture);
      return name === undefined ? [] : [rel(id, REL_IMAGE, `../media/${name}`)];
    });
    drawingRels.push({ sourcePart: 'xl/theme/theme1.xml', relationships });
    drawingParts.push({
      path: 'xl/theme/theme1.xml',
      data: theme,
      contentType: CT_THEME,
    });
  }
  const properties = corePropertiesXml(sheet.info);

  // Shared strings, styles and the rest come after the sheets in the relationship list.
  const relate = (type: string, target: string): string => {
    const id = `rId${workbookRels.length + 1}`;
    workbookRels.push(rel(id, type, target));
    return id;
  };
  relate(REL_SHARED_STRINGS, 'sharedStrings.xml');
  const styles = stylesXml(sheet.styles, rules.inline, rules.formatId, colors);
  if (styles !== undefined) relate(REL_STYLES, 'styles.xml');
  if (theme) relate(REL_THEME, 'theme/theme1.xml');
  const formulaParts: Array<OpcPart> = [];
  if (sheet.sheets.some((s) => s.grid.cells.some((c) => c.formula?.spills))) {
    relate(REL_METADATA, 'metadata.xml');
    formulaParts.push({
      path: 'xl/metadata.xml',
      data: encoder.encode(SPILLS_XML),
      contentType: CT_METADATA,
    });
  }
  const externalBooks = (sheet.externalBooks ?? []).map((book, i) => {
    const path = `externalLinks/externalLink${i + 1}.xml`;
    formulaParts.push({
      path: `xl/${path}`,
      data: externalBookPart(book),
      contentType: CT_EXTERNAL_LINK,
    });
    drawingRels.push({
      sourcePart: `xl/${path}`,
      relationships: book.targets.map(({ id, type, target }) => ({
        id,
        type: transitional(type),
        target,
        targetMode: 'External',
      })),
    });
    return relate(REL_EXTERNAL_LINK, path);
  });

  const bytes = buildOpcPackage({
    parts: [
      {
        path: 'xl/workbook.xml',
        data: encoder.encode(
          workbookXml(sheetEntries, sheet, externalBooks, theme && sheet.theme?.version),
        ),
        contentType: CT_WORKBOOK,
      },
      ...worksheetParts,
      ...tableParts,
      ...drawingParts,
      {
        path: 'xl/sharedStrings.xml',
        data: encoder.encode(sharedStringsXml(sheet.sharedStrings)),
        contentType: CT_SHARED_STRINGS,
      },
      ...(styles !== undefined
        ? [{ path: 'xl/styles.xml', data: encoder.encode(styles), contentType: CT_STYLES }]
        : []),
      ...formulaParts,
      ...media.parts,
      ...(properties
        ? [
            {
              path: 'docProps/core.xml',
              data: encoder.encode(properties),
              contentType: CT_CORE_PROPERTIES,
            },
          ]
        : []),
    ],
    rootRelationships: [
      rel('rId1', REL_OFFICE_DOCUMENT, 'xl/workbook.xml'),
      ...(properties ? [rel('rId2', REL_CORE_PROPERTIES, 'docProps/core.xml')] : []),
    ],
    partRelationships: [
      { sourcePart: 'xl/workbook.xml', relationships: workbookRels },
      ...worksheetRels,
      ...drawingRels,
    ],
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

function rel(id: string, type: string, target: string): Relationship {
  return { id, type, target, targetMode: 'Internal' };
}

// ── embedded charts (WT1) ──────────────────────────────────────────────────

interface ChartEmitCtx {
  readonly drawingParts: Array<OpcPart>;
  readonly drawingRels: Array<OpcPartRelationships>;
  readonly wsRels: Array<Relationship>;
  readonly nextDrawing: () => number;
  readonly nextChart: () => number;
  readonly losses: Array<Loss>;
  /** The workbook's cells, which its charts name. */
  readonly cells: ChartCellSource;
}

// Emit a sheet's chart frames: one drawingN.xml (the spreadsheetDrawing) plus a
// chartN.xml per frame (the serialized Chart). Returns the worksheet relationship
// id of the drawing, or undefined when the sheet has no resolvable charts.
function emitSheetCharts(
  s: Sheet,
  doc: SheetDoc,
  idx: number,
  ctx: ChartEmitCtx,
): string | undefined {
  const refs = s.charts ?? [];
  if (refs.length === 0 || !doc.chartData) return undefined;

  const did = ctx.nextDrawing();
  const drawingPath = `xl/drawings/drawing${did}.xml`;
  const anchors: Array<string> = [];
  const dRels: Array<Relationship> = [];
  const colWidthPt = makeColWidthPt(s.grid, columnUnitTwips(doc.styles));
  const rowHeightPt = makeRowHeightPt(s.grid);
  const cellsOf = (box: SheetBox): SheetCellAnchor | undefined =>
    cellsUnder(box, colWidthPt, rowHeightPt);
  refs.forEach((ref, ci) => {
    const chart = doc.chartData?.get(ref.chartPartPath);
    if (!chart) {
      ctx.losses.push({
        severity: 'dropped',
        feature: FEATURES.charts,
        detail: `sheet "${s.name}": a chart frame had no resolved data and was dropped`,
      });
      return;
    }
    // A 3-D surface is written as one, and Excel lights it.
    const undrawn = chart.undrawn?.filter((part) => part !== 'unlitSurface') ?? [];
    const unread = chart.type === 'unknown' ? [] : chartLosses({ ...chart, undrawn });
    for (const { severity, detail } of [...unread, ...chartSpaceLosses(chart, ctx.cells)]) {
      ctx.losses.push({
        severity,
        feature: FEATURES.charts,
        detail: `sheet "${s.name}": ${detail}`,
      });
    }
    const cid = ctx.nextChart();
    ctx.drawingParts.push({
      path: `xl/charts/chart${cid}.xml`,
      data: encoder.encode(chartSpaceXml(chart, ctx.cells)),
      contentType: CT_CHART,
    });
    const cRel = `rIdChart${ci + 1}`;
    dRels.push(rel(cRel, REL_CHART, `../charts/chart${cid}.xml`));
    anchors.push(chartAnchorXml(ref, cRel, ci, cellsOf, s.grid.chartSheet === true));
  });
  if (anchors.length === 0) return undefined;

  ctx.drawingParts.push({
    path: drawingPath,
    data: encoder.encode(
      `${XML_DECL}<xdr:wsDr xmlns:xdr="${XDR_NS}" xmlns:a="${A_NS}">${anchors.join('')}</xdr:wsDr>`,
    ),
    contentType: CT_DRAWING,
  });
  ctx.drawingRels.push({ sourcePart: drawingPath, relationships: dRels });
  const dRid = `rIdDraw${idx}`;
  ctx.wsRels.push(rel(dRid, REL_DRAWING, `../drawings/drawing${did}.xml`));
  return dRid;
}

// One chart frame where it stands on the sheet: held by the cells it was
// anchored to, or by those under it where only its place is known. Written in
// points instead, the charts of our probe x9y stood a quarter too narrow in
// Excel for Mac and off their cells: its default column is wider than the 64
// pixels it is taken for here. One that says no place is anchored to the first
// column, below those before it.
function chartAnchorXml(
  ref: SheetChartRef,
  chartRelId: string,
  index: number,
  cellsOf: (box: SheetBox) => SheetCellAnchor | undefined,
  onChartSheet: boolean,
): string {
  const { widthPt, heightPt, xPt, yPt } = ref;
  const cx = Math.round(widthPt * EMU_PER_PT);
  const cy = Math.round(heightPt * EMU_PER_PT);
  const emu = (pt: number): number => Math.max(0, Math.round(pt * EMU_PER_PT));
  const point = (tag: 'from' | 'to', at: SheetCellPoint): string =>
    `<xdr:${tag}><xdr:col>${at.col}</xdr:col><xdr:colOff>${emu(at.colOffPt)}</xdr:colOff>` +
    `<xdr:row>${at.row}</xdr:row><xdr:rowOff>${emu(at.rowOffPt)}</xdr:rowOff></xdr:${tag}>`;
  const ext = `<xdr:ext cx="${cx}" cy="${cy}"/>`;
  const placed = xPt !== undefined && yPt !== undefined;
  const absolute = `<xdr:pos x="${emu(xPt ?? 0)}" y="${emu(yPt ?? 0)}"/>${ext}`;
  const cells: SheetCellAnchor | undefined = onChartSheet
    ? undefined
    : typeof ref.anchor === 'object'
      ? ref.anchor
      : !placed
        ? { from: { col: 0, colOffPt: 0, row: index * 16, rowOffPt: 0 } }
        : ref.anchor === 'absolute'
          ? undefined
          : cellsOf({ xPt, yPt, widthPt, heightPt });
  const anchor = !cells
    ? 'xdr:absoluteAnchor'
    : cells.to
      ? 'xdr:twoCellAnchor'
      : 'xdr:oneCellAnchor';
  return (
    `<${anchor}${cells?.to && cells.editAs ? ` editAs="${cells.editAs}"` : ''}>` +
    (cells ? point('from', cells.from) + (cells.to ? point('to', cells.to) : ext) : absolute) +
    '<xdr:graphicFrame macro="">' +
    `<xdr:nvGraphicFramePr><xdr:cNvPr id="${index + 2}" name="Chart ${index + 1}"/>` +
    '<xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>' +
    `<xdr:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></xdr:xfrm>` +
    `<a:graphic><a:graphicData uri="${C_NS}"><c:chart xmlns:c="${C_NS}" xmlns:r="${R_NS}" r:id="${chartRelId}"/></a:graphicData></a:graphic>` +
    '</xdr:graphicFrame>' +
    `<xdr:clientData${ref.screenOnly ? ' fPrintsWithSheet="0"' : ''}/>` +
    `</${anchor}>`
  );
}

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

function workbookXml(
  sheets: ReadonlyArray<{ name: string; sheetId: number; rid: string; hidden: boolean }>,
  { definedNames, date1904, calculation }: SheetDoc,
  externalBooks: ReadonlyArray<string>,
  themeVersion: number | undefined,
): string {
  const sheetTags = sheets
    .map(
      (s) =>
        `<sheet name="${escapeAttr(s.name)}" sheetId="${s.sheetId}"${
          s.hidden ? ' state="hidden"' : ''
        } r:id="${s.rid}"/>`,
    )
    .join('');
  const definedNamesXml =
    definedNames.length > 0
      ? `<definedNames>${definedNames
          .map(
            (d) =>
              `<definedName name="${escapeAttr(d.name)}"${
                d.localSheetId !== undefined ? ` localSheetId="${d.localSheetId}"` : ''
              }${d.hidden ? ' hidden="1"' : ''}>${escapeText(d.value)}</definedName>`,
          )
          .join('')}</definedNames>`
      : '';
  const properties =
    (date1904 ? ' date1904="1"' : '') +
    (themeVersion !== undefined ? ` defaultThemeVersion="${themeVersion}"` : '');
  return (
    XML_DECL +
    `<workbook xmlns="${MAIN_NS}" xmlns:r="${R_NS}">` +
    (properties ? `<workbookPr${properties}/>` : '') +
    `<sheets>${sheetTags}</sheets>` +
    externalReferencesXml(externalBooks) +
    definedNamesXml +
    calcPrXml(calculation) +
    '</workbook>'
  );
}

// ── worksheet.xml ──────────────────────────────────────────────────────────

function worksheetXml(
  grid: ParsedWorksheet,
  sharedStrings: ReadonlyArray<string>,
  tables: RuleTables,
  tableRelIds: ReadonlyArray<string> = [],
  drawingRelId?: string,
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
  const extensions = rules.extension + sparklinesXml(grid.sparklines);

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
    mergesXml +
    rules.main +
    dataValidationsXml(grid.dataValidations) +
    printOptionsXml(grid.printOptions) +
    pageMarginsXml(grid.pageMargins) +
    pageSetupXml(grid.pageSetup) +
    headerFooterXml(grid.headerFooter) +
    breaksXml('rowBreaks', grid.rowBreaks) +
    breaksXml('colBreaks', grid.colBreaks) +
    // §18.3.1.99 child order: <drawing> precedes <tableParts>, both before extLst.
    (drawingRelId ? `<drawing r:id="${drawingRelId}"/>` : '') +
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
      `<tableColumn id="${c + 1}" name="${escapeAttr(t.columns?.[c] ?? `Column${c + 1}`)}"/>`,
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

// §18.3.1.32 <dataValidations> — per-range input constraints written back so the
// SheetDoc stays a byte-stable fixpoint (E-SHEET SV1). Every field round-trips;
// `showDropDown` keeps ECMA's inverted sense (the attr is "1" to HIDE the in-cell
// dropdown). Sits between <conditionalFormatting> and <printOptions> per
// §18.3.1.99 child order.
function dataValidationsXml(dvs: ReadonlyArray<DataValidation> | undefined): string {
  if (!dvs || dvs.length === 0) return '';
  return `<dataValidations count="${dvs.length}">${dvs.map(dataValidationXml).join('')}</dataValidations>`;
}

function dataValidationXml(dv: DataValidation): string {
  const sqref = dv.ranges.map(rangeRef).join(' ');
  const attrs =
    (dv.type !== 'none' ? ` type="${dv.type}"` : '') +
    (dv.operator !== undefined ? ` operator="${escapeAttr(dv.operator)}"` : '') +
    (dv.allowBlank ? ' allowBlank="1"' : '') +
    (dv.showDropDown ? ' showDropDown="1"' : '') +
    (dv.showInputMessage ? ' showInputMessage="1"' : '') +
    (dv.showErrorMessage ? ' showErrorMessage="1"' : '') +
    (dv.errorStyle !== undefined ? ` errorStyle="${escapeAttr(dv.errorStyle)}"` : '') +
    (dv.promptTitle !== undefined ? ` promptTitle="${escapeAttr(dv.promptTitle)}"` : '') +
    (dv.prompt !== undefined ? ` prompt="${escapeAttr(dv.prompt)}"` : '') +
    (dv.errorTitle !== undefined ? ` errorTitle="${escapeAttr(dv.errorTitle)}"` : '') +
    (dv.error !== undefined ? ` error="${escapeAttr(dv.error)}"` : '') +
    ` sqref="${sqref}"`;
  const children =
    (dv.formula1 !== undefined ? `<formula1>${escapeText(dv.formula1)}</formula1>` : '') +
    (dv.formula2 !== undefined ? `<formula2>${escapeText(dv.formula2)}</formula2>` : '');
  return `<dataValidation${attrs}>${children}</dataValidation>`;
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

// ── sharedStrings.xml ──────────────────────────────────────────────────────

function sharedStringsXml(strings: ReadonlyArray<string>): string {
  const items = strings
    .map((s) => `<si><t xml:space="preserve">${escapeCellText(s)}</t></si>`)
    .join('');
  return (
    XML_DECL +
    `<sst xmlns="${MAIN_NS}" count="${strings.length}" uniqueCount="${strings.length}">` +
    items +
    '</sst>'
  );
}
