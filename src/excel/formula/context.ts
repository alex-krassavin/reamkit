// Evaluation context (E-SHEET W9) — everything a formula needs from the world
// outside its own syntax tree: the grid's cached cell values, the injected
// reference date, and the workbook date epoch. The context is the seam that
// keeps the evaluator pure and deterministic — it never reads the wall clock or
// recomputes a cell; it only looks up values Excel already cached.

import type { FValue, Rect, Scalar } from '@/excel/formula/value';

/**
 * Everything a formula needs from the world outside its own syntax tree (E-SHEET
 * W9): the grid's cached cell values, the injected reference date, and the workbook
 * date epoch — optionally extended with cross-sheet / defined-name resolution. The
 * context is the seam that keeps the evaluator pure and deterministic: it never
 * reads the wall clock or recomputes a cell, only looking up values Excel already
 * cached.
 */
export interface EvalContext {
  /**
   * The cached value of the cell at `(row, col)` — both absolute, 0-indexed. An
   * absent or empty cell yields a blank scalar; the evaluator never recurses into a
   * referenced cell's own formula (there is none stored — we have only the cached
   * value), which is exactly why no recalculation engine is needed.
   */
  readonly getCell: (row: number, col: number) => Scalar;
  /**
   * Visit every POPULATED cell within a rectangle (blanks are skipped — they
   * contribute nothing to SUM/COUNT/COUNTIF). Iterating the sparse cell set keeps an
   * aggregate over a whole-column range O(populated), not O(rows), mirroring the
   * colorScale extent scan. The order is unspecified.
   */
  readonly eachCell: (rect: Rect, visit: (row: number, col: number, value: Scalar) => void) => void;
  /**
   * The reference "today" as an Excel serial day (`options.now`, converted with the
   * workbook epoch). `TODAY()`/`NOW()` and the `timePeriod` windows read it.
   * undefined ⇒ those clock-relative constructs yield `#VALUE!` / no-op, preserving
   * determinism when the caller supplies no date.
   */
  readonly nowSerial: number | undefined;
  /**
   * false = 1900 epoch (the default), true = 1904 epoch. Date functions
   * (YEAR/MONTH/DAY/DATE/WEEKDAY/…) convert serials ↔ calendar with it.
   */
  readonly date1904: boolean;
  // --- cross-workbook resolution (optional) — present only when the caller wired
  // the whole workbook in. Absent ⇒ a sheet-qualified reference / defined name
  // resolves to nothing (#REF!/#NAME?), exactly as before this was supported.
  /** A sheet name (case-insensitive) → its 0-based workbook index, or undefined. */
  readonly sheetIndex?: (name: string) => number | undefined;
  /** {@link EvalContext.getCell}, but on a specific sheet by index (cross-sheet references). */
  readonly getCellOn?: (sheet: number, row: number, col: number) => Scalar;
  /** {@link EvalContext.eachCell}, but on a specific sheet by index (cross-sheet references). */
  readonly eachCellOn?: (
    sheet: number,
    rect: Rect,
    visit: (row: number, col: number, value: Scalar) => void,
  ) => void;
  /**
   * Resolve a defined name (case-insensitive) to its target — a reference value (a
   * Rect, optionally on another sheet) or a literal scalar; undefined ⇒ `#NAME?`.
   * `sheet` is the sheet it is qualified with (`Sheet2!Rate`), where it is; `from`
   * is the cell the name is used in, which its relative references count from.
   */
  readonly resolveName?: (name: string, sheet?: string, from?: CallingCell) => FValue | undefined;
  /**
   * §18.5 — a table by its name (case-insensitive), for a structured reference
   * (`tblIncome[Amount]`); undefined ⇒ `#REF!`.
   */
  readonly table?: (name: string) => FormulaTable | undefined;
  /**
   * The last row and column a sheet holds a value in (the current sheet when
   * `sheet` is unset): what a search of whole columns need not look past.
   */
  readonly lastCell?: (sheet?: number) => { readonly row: number; readonly col: number };
  /**
   * Told what of a formula cannot be worked out here — a function or a construct
   * this engine does not have, a clock nobody set — where Excel would have a
   * result: its caller says that the formula was not read. An error Excel gives
   * itself (`1/0`, a name the workbook does not define) is no such thing.
   */
  readonly unread?: (what: string) => void;
  /**
   * The cell of a range that a formula of one cell means by it: the one in its own
   * row or column, `'none'` where the range has none there. Unset, or undefined,
   * where the formula is one that takes ranges whole.
   */
  readonly intersect?: (
    rect: Rect,
  ) => { readonly row: number; readonly col: number } | 'none' | undefined;
  /** Whether a cell holds a subtotal, which another one passes over; unset where nobody knows. */
  readonly isSubtotal?: (sheet: number | undefined, row: number, col: number) => boolean;
  /** Whether a row is hidden; unset where nobody knows. */
  readonly isRowHidden?: (sheet: number | undefined, row: number) => boolean;
  /** The table a cell stands in, for a reference that names none (`[@Amount]`). */
  readonly tableAt?: (row: number, col: number) => FormulaTable | undefined;
}

/** What {@link EvalContext.unread} is told of a formula that asks for the day where none is set. */
export const NO_DAY = 'without a date set as `now`';

/** The cell a formula is worked out for, 0-indexed; neither is known for a rule's stop. */
export interface CallingCell {
  readonly curRow?: number;
  readonly curCol?: number;
}

/** What a structured reference needs of a table (§18.5.1.2). */
export interface FormulaTable {
  /** The sheet it is on, when not the formula's own; undefined ⇒ the formula's sheet. */
  readonly sheet?: number;
  /** Its whole range — headers, data and totals. */
  readonly ref: Rect;
  readonly headerRowCount: number;
  readonly totalsRowCount: number;
  /** Its columns' names, left to right. */
  readonly columns: ReadonlyArray<string>;
}
