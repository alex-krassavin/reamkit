// The workbook a formula is worked out in: its sheets' cells, its defined names
// and its tables, seen from one sheet. A conditional format reads the results the
// file states; the recalculation works them out as they are asked for. Both see
// the workbook through this, over a grid of their own.

import type { DefinedName, ExcelTable } from '@/core/spreadsheet-model/types';
import type { Ast } from '@/excel/formula/parser';
import type { EvalContext, FormulaTable } from '@/excel/formula/context';
import type { FValue, Rect, Scalar } from '@/excel/formula/value';

import { NO_SHIFT, evaluate } from '@/excel/formula/eval';
import { bool, num, str } from '@/excel/formula/value';

/** The cells of one sheet as a formula sees them; rows and columns are 0-indexed. */
export interface FormulaGrid {
  /** The value of a cell, blank where there is none. */
  readonly get: (row: number, col: number) => Scalar;
  /** Visits every cell of a rectangle that holds something, in no order that is promised. */
  readonly each: (rect: Rect, visit: (row: number, col: number, value: Scalar) => void) => void;
  /** Whether a cell holds a subtotal; unset where the grid does not know. */
  readonly isSubtotal?: (row: number, col: number) => boolean;
  /** Whether a row is hidden; unset where the grid does not know. */
  readonly isRowHidden?: (row: number) => boolean;
  /** The last row and the last column that hold a value. */
  readonly last: () => { readonly row: number; readonly col: number };
}

/** One sheet of the workbook a formula is worked out in. */
export interface FormulaSheet {
  readonly name: string;
  readonly grid: FormulaGrid;
  readonly tables?: ReadonlyArray<ExcelTable>;
}

/** What {@link formulaContext} needs to know. */
export interface FormulaWorkbook {
  /** The cells of the sheet the formula is on. */
  readonly self: FormulaGrid;
  /** The whole workbook; without it a formula that names a sheet, a name or a table finds none. */
  readonly book?: {
    readonly sheets: ReadonlyArray<FormulaSheet>;
    /** Which of the sheets the formula is on. */
    readonly current?: number;
    readonly definedNames: ReadonlyArray<DefinedName>;
  };
  /** The day `TODAY()` is, as a serial number. */
  readonly nowSerial: number | undefined;
  readonly date1904: boolean;
  /** Told of what cannot be worked out here. */
  readonly unread: (what: string) => void;
  /** The cell of a range a formula of one cell means (see {@link EvalContext.intersect}). */
  readonly intersect?: EvalContext['intersect'];
  /** Parses a formula, and tells `unread` of one it cannot; undefined for that. */
  readonly compile: (formula: string) => Ast | undefined;
}

/**
 * The world a formula of one sheet is worked out in.
 *
 * @param of The sheet's cells, and the workbook around it.
 * @returns The context for `evaluate`.
 */
export function formulaContext(of: FormulaWorkbook): EvalContext {
  const { self, book, nowSerial, date1904, unread, compile, intersect } = of;
  const on = (sheet: number | undefined): FormulaGrid =>
    sheet === undefined ? self : book!.sheets[sheet]!.grid;
  const base: EvalContext = {
    nowSerial,
    date1904,
    unread,
    lastCell: () => self.last(),
    getCell: self.get,
    eachCell: self.each,
    ...(intersect ? { intersect } : {}),
    ...(self.isSubtotal && self.isRowHidden
      ? {
          isSubtotal: (sheet, row, col) => on(sheet).isSubtotal?.(row, col) ?? false,
          isRowHidden: (sheet, row) => on(sheet).isRowHidden?.(row) ?? false,
        }
      : {}),
  };
  if (!book) return base;
  const { sheets, current } = book;
  const sheetByName = new Map<string, number>();
  sheets.forEach((s, i) => sheetByName.set(s.name.toLowerCase(), i));

  // §18.2.5 — a defined name by its own (lower-cased) and the sheet it is local
  // to. One met on a sheet, or qualified with it (`Sheet2!Rate`), is that sheet's
  // where it has one, else the workbook's.
  const names = new Map<string, DefinedName>();
  const nameKey = (name: string, sheet?: number): string => `${sheet ?? ''}!${name.toLowerCase()}`;
  for (const dn of book.definedNames) {
    const key = nameKey(dn.name, dn.localSheetId);
    if (!names.has(key)) names.set(key, dn);
  }

  // §18.5 — every table of the workbook by its name, where it stands, for a
  // structured reference (`tblIncome[Amount]`). A table on another sheet is
  // read there.
  const tables = new Map<string, FormulaTable>();
  const onThisSheet: Array<FormulaTable> = [];
  sheets.forEach((s, i) => {
    for (const t of s.tables ?? []) {
      const table: FormulaTable = {
        ...(i !== current ? { sheet: i } : {}),
        ref: { r0: t.ref.startRow, c0: t.ref.startColumn, r1: t.ref.endRow, c1: t.ref.endColumn },
        headerRowCount: t.headerRowCount,
        totalsRowCount: t.totalsRowCount ?? 0,
        columns: t.columns ?? [],
      };
      if (t.name !== undefined) tables.set(t.name.toLowerCase(), table);
      if (i === current) onThisSheet.push(table);
    }
  });

  const resolving = new Set<string>(); // guards a name that references another name
  const ctx: EvalContext = {
    ...base,
    lastCell: (sheet) => on(sheet).last(),
    sheetIndex: (name) => sheetByName.get(name.toLowerCase()),
    getCellOn: (sheet, row, col) => sheets[sheet]!.grid.get(row, col),
    eachCellOn: (sheet, rect, visit) => {
      sheets[sheet]!.grid.each(rect, visit);
    },
    table: (name) => tables.get(name.toLowerCase()),
    tableAt: (row, col) =>
      onThisSheet.find(
        (t) => row >= t.ref.r0 && row <= t.ref.r1 && col >= t.ref.c0 && col <= t.ref.c1,
      ),
    resolveName: (rawName, sheet, from): FValue | undefined => {
      const home = sheet === undefined ? current : sheetByName.get(sheet.toLowerCase());
      const local = home === undefined ? undefined : names.get(nameKey(rawName, home));
      const dn = local ?? names.get(nameKey(rawName));
      if (!dn) return undefined;
      // The formula of a cell may use the name its neighbour uses, whose value it
      // asks for: only the name met again from the same cell names itself.
      const { curRow, curCol } = from ?? NO_SHIFT;
      const key = `${nameKey(dn.name, dn.localSheetId)}@${curRow},${curCol}`;
      if (resolving.has(key)) return undefined;
      const ast = compile(dn.value);
      if (!ast) return undefined;
      if (ast.k === 'num') return num(ast.v);
      if (ast.k === 'str') return str(ast.v);
      if (ast.k === 'bool') return bool(ast.v);
      // A name that holds a formula is that formula's value: simple-monthly-
      // budget.xlsx tops its bar at `TotalMonthlyIncome`, which is
      // `SUM(tblIncome[Amount])`. Its relative references are written for A1 and
      // count from the cell that uses the name.
      resolving.add(key);
      try {
        return evaluate(
          ast,
          ctx,
          curRow !== undefined && curCol !== undefined
            ? { dRow: curRow, dCol: curCol, curRow, curCol }
            : NO_SHIFT,
        );
      } finally {
        resolving.delete(key);
      }
    },
  };
  return ctx;
}
