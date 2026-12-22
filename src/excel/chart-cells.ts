// The cells a chart plots, as Excel plots them — shared by the .xlsx reader,
// whose charts name them in a `c:f`, and the .xls reader, whose charts name them
// in a BRAI record's formula.
//
// What each kind of cell plots as is measured in Excel for Mac's PDF of our
// probes x9v to x9y: a number as itself, whatever its format prints; TRUE as 1;
// text as 0, "12" and "$1,000" among it; an error as 0 but for #N/A, which has
// no point; an empty cell as the chart's `c:dispBlanksAs` says.

import type { ChartCell, ChartCellColumn, ChartCellSource } from '@/core/drawingml/chart-caches';
import type {
  DefinedName,
  ParsedWorksheet,
  WorksheetCell,
  XlsxStyles,
} from '@/core/spreadsheet-model';
import type { CellRange } from '@/excel/defined-name-ref';
import { numberFormatCode } from '@/core/number-format';
import { formatCellRef } from '@/excel/cell-reference';
import { parseAreaRef } from '@/excel/defined-name-ref';
import { resolveCellText } from '@/excel/print-model';

/** What a chart reads of a sheet: its cells, and which rows and columns it hides. */
export type ChartSheet = Pick<ParsedWorksheet, 'cells'> &
  Partial<Pick<ParsedWorksheet, 'columns' | 'rowHeights'>>;

/** A rectangle of a sheet's cells, 0-indexed and inclusive. */
export interface ChartArea extends CellRange {
  readonly sheet: ChartSheet;
}

/** What a cell prints, and the code of the number format it prints in. */
export interface CellPrinter {
  readonly text: (cell: WorksheetCell) => string;
  readonly formatCode: (cell: WorksheetCell) => string;
}

/**
 * What the cells of a workbook print.
 *
 * @param sharedStrings Its shared strings.
 * @param styles        Its styles.
 * @param date1904      Whether its dates count from 1904.
 * @returns The printer.
 */
export function workbookPrinter(
  sharedStrings: ReadonlyArray<string>,
  styles: XlsxStyles,
  date1904: boolean,
): CellPrinter {
  return {
    text: (cell) => resolveCellText(cell, sharedStrings, styles, date1904),
    formatCode: (cell) =>
      numberFormatCode(styles.cellXfs[cell.styleIndex ?? 0]?.numFmtId ?? 0, styles.numFmts) ??
      'General',
  };
}

interface SheetIndex {
  readonly cellAt: ReadonlyMap<number, ReadonlyMap<number, WorksheetCell>>;
  readonly hiddenRows: ReadonlySet<number>;
  readonly hidesColumn: (column: number) => boolean;
}

/**
 * Reads the cells of ranges, finding each in an index of its sheet made once: a
 * range is the file's to name, `B2:B99999999999` among them, and is looked
 * through no further than it is told.
 */
export class ChartCells {
  readonly #sheets = new Map<ChartSheet, SheetIndex>();
  readonly #printer: CellPrinter;
  readonly #date1904: boolean;

  constructor(printer: CellPrinter, date1904: boolean) {
    this.#printer = printer;
    this.#date1904 = date1904;
  }

  /**
   * The cells of areas, column by column and one area after another: Excel
   * plots a range of two rows and three columns down each column in turn
   * (probe x9y). A column a union picks from in pieces, `A2:A4,A8:A9`, is one
   * column, not two levels of categories (probe x9v).
   *
   * @param areas       The areas.
   * @param visibleOnly Whether those of hidden rows and columns are left out.
   * @param most        The most cells to look at.
   * @returns The columns.
   */
  columnsOf(
    areas: ReadonlyArray<ChartArea>,
    visibleOnly: boolean,
    most: number,
  ): Array<ChartCellColumn> {
    const out: Array<Array<ChartCell | undefined>> = [];
    let left = most;
    for (const [i, area] of areas.entries()) {
      const before = areas[i - 1];
      const goesOn =
        before?.sheet === area.sheet &&
        [before.startColumn, before.endColumn, area.endColumn].every((c) => c === area.startColumn);
      const { cellAt, hiddenRows, hidesColumn } = this.#indexOf(area.sheet);
      for (let column = area.startColumn; column <= area.endColumn && left > 0; column++) {
        if (visibleOnly && hidesColumn(column)) {
          left--;
          continue;
        }
        const cells: Array<ChartCell | undefined> = [];
        const rows = cellAt.get(column);
        for (let row = area.startRow; row <= area.endRow && left > 0; row++, left--) {
          if (visibleOnly && hiddenRows.has(row)) continue;
          const cell = rows?.get(row);
          cells.push(cell && this.#read(cell));
        }
        const last = goesOn ? out.at(-1) : undefined;
        if (last) for (const cell of cells) last.push(cell);
        else if (cells.length > 0) out.push(cells);
      }
    }
    return out;
  }

  #read(cell: WorksheetCell): ChartCell | undefined {
    const { type, rawValue } = cell;
    // A cell that holds nothing but its format is an empty one.
    if (type === 'n' && rawValue.trim() === '' && !cell.uncalculated) return undefined;
    const printed = {
      text: this.#printer.text(cell),
      formatCode: this.#printer.formatCode(cell),
    };
    if (cell.uncalculated) return { kind: 'uncalculated', value: 0, ...printed };
    if (type === 'e') {
      return { kind: rawValue === '#N/A' ? 'notAvailable' : 'error', value: 0, ...printed };
    }
    if (type === 'b') return { kind: 'boolean', value: rawValue === '1' ? 1 : 0, ...printed };
    if (type !== 'n' && type !== 'd') return { kind: 'text', value: 0, ...printed };
    const value = type === 'n' ? Number(rawValue) : serialOfIsoDate(rawValue, this.#date1904);
    return { kind: 'number', value: Number.isFinite(value) ? value : 0, ...printed };
  }

  #indexOf(sheet: ChartSheet): SheetIndex {
    const made = this.#sheets.get(sheet);
    if (made) return made;
    const cellAt = new Map<number, Map<number, WorksheetCell>>();
    for (const cell of sheet.cells) {
      const rows = cellAt.get(cell.column) ?? new Map<number, WorksheetCell>();
      // The first of two cells at one address, as a search would find it.
      if (!rows.has(cell.row)) rows.set(cell.row, cell);
      cellAt.set(cell.column, rows);
    }
    const spans = (sheet.columns ?? []).filter((c) => c.hidden === true);
    const index: SheetIndex = {
      cellAt,
      hiddenRows: new Set(
        (sheet.rowHeights ?? []).filter((r) => r.hidden === true).map((r) => r.row),
      ),
      hidesColumn: (column) => spans.some((c) => column + 1 >= c.min && column + 1 <= c.max),
    };
    this.#sheets.set(sheet, index);
    return index;
  }
}

const DAY_MS = 86_400_000;
/** 1970-01-01 as a serial of each date system. */
const UNIX_EPOCH_SERIAL = 25_569;
const DAYS_BETWEEN_EPOCHS = 1462;

/**
 * The serial of the date a cell of type `d` states in ISO 8601.
 *
 * @param iso      The date.
 * @param date1904 Whether the workbook counts from 1904.
 * @returns Its serial, NaN where it is no date.
 */
function serialOfIsoDate(iso: string, date1904: boolean): number {
  const ms = Date.parse(
    /[T ]\d/.test(iso) && !/(?:Z|[+-]\d\d:?\d\d)$/i.test(iso) ? `${iso}Z` : iso,
  );
  const serial = ms / DAY_MS + UNIX_EPOCH_SERIAL;
  if (date1904) return serial - DAYS_BETWEEN_EPOCHS;
  // Excel counts a 29 February 1900 that never was.
  return serial < 61 ? serial - 1 : serial;
}

/** A sheet of the workbook, as a reference finds it. */
interface NamedSheet {
  readonly name: string;
  readonly grid: ChartSheet;
}

// A name may stand for another; none does so without end.
const MOST_NAMES = 8;

/**
 * The areas a chart's `c:f` names: `Sheet!A1:B2`, several of them in brackets,
 * or a defined name that stands for either (`Sheet!Sales`).
 *
 * @param formula      The reference.
 * @param sheets       Every sheet of the workbook, in tab order.
 * @param definedNames Its defined names.
 * @returns The areas, or `undefined` where any part of it names no cells: a
 *   sheet of another workbook, a whole column, a formula to work out.
 */
export function chartAreasOf(
  formula: string,
  sheets: ReadonlyArray<NamedSheet>,
  definedNames: ReadonlyArray<DefinedName> = [],
): ReadonlyArray<ChartArea> | undefined {
  const resolve = (text: string, depth: number): ReadonlyArray<ChartArea> | undefined => {
    const inner = text.trim();
    const parts = splitUnion(
      inner.startsWith('(') && inner.endsWith(')') ? inner.slice(1, -1) : inner,
    );
    const out: Array<ChartArea> = [];
    for (const part of parts) {
      const areas = one(part.trim(), depth);
      if (!areas) return undefined;
      out.push(...areas);
    }
    return out;
  };
  const one = (part: string, depth: number): ReadonlyArray<ChartArea> | undefined => {
    const bang = part.lastIndexOf('!');
    const qualifier = part.slice(0, Math.max(0, bang)).replace(/^'|'$/g, '').replace(/''/g, "'");
    // `[1]Sheet!` is of another workbook; `[0]!` is how Excel writes this one.
    if (/^\[(?!0\])/.test(qualifier)) return undefined;
    const local = part.slice(bang + 1);
    const at = sheets.findIndex((s) => s.name.toLowerCase() === qualifier.toLowerCase());
    const named = definedNames.filter((d) => d.name.toLowerCase() === local.toLowerCase());
    const name =
      named.find((d) => at >= 0 && d.localSheetId === at) ??
      named.find((d) => d.localSheetId === undefined);
    if (name) return depth < MOST_NAMES ? resolve(name.value, depth + 1) : undefined;
    const area = at < 0 ? undefined : parseAreaRef(local);
    return area ? [{ sheet: sheets[at]!.grid, ...area }] : undefined;
  };
  return resolve(formula, 0);
}

/** A union's parts: a comma in a quoted sheet name parts nothing. */
function splitUnion(text: string): Array<string> {
  const parts: Array<string> = [];
  let start = 0;
  let quoted = false;
  for (let i = 0; i < text.length; i++) {
    if (text[i] === "'") quoted = !quoted;
    else if (text[i] === ',' && !quoted) {
      parts.push(text.slice(start, i));
      start = i + 1;
    }
  }
  return [...parts, text.slice(start)];
}

/**
 * What a workbook's charts read their caches from.
 *
 * @param sheets       Every sheet of the workbook, in tab order.
 * @param definedNames Its defined names.
 * @param printer      What a cell prints.
 * @param date1904     Whether its dates count from 1904.
 * @returns The source.
 */
export function chartCellSource(
  sheets: ReadonlyArray<NamedSheet>,
  definedNames: ReadonlyArray<DefinedName>,
  printer: CellPrinter,
  date1904: boolean,
): ChartCellSource {
  const cells = new ChartCells(printer, date1904);
  return {
    date1904,
    cellsOf: (formula, visibleOnly, most) => {
      const areas = chartAreasOf(formula, sheets, definedNames);
      return areas && cells.columnsOf(areas, visibleOnly, most);
    },
  };
}

/**
 * The reference that names areas, `'Sheet1'!$A$1:$B$2`, and
 * several of them in brackets.
 *
 * @param areas  The areas.
 * @param nameOf The name of a sheet.
 * @returns The reference, or `undefined` where one of them is on no named sheet.
 */
export function referenceTo(
  areas: ReadonlyArray<ChartArea>,
  nameOf: (sheet: ChartSheet) => string | undefined,
): string | undefined {
  const parts: Array<string> = [];
  for (const { sheet, startRow, startColumn, endRow, endColumn } of areas) {
    const name = nameOf(sheet);
    if (name === undefined) return undefined;
    const from = absolute(startRow, startColumn);
    const to = absolute(endRow, endColumn);
    parts.push(`'${name.replace(/'/g, "''")}'!${from === to ? from : `${from}:${to}`}`);
  }
  return parts.length > 1 ? `(${parts.join(',')})` : parts[0];
}

const absolute = (row: number, column: number): string =>
  formatCellRef({ row, column }).replace(/^([A-Z]+)(\d+)$/, '$$$1$$$2');
