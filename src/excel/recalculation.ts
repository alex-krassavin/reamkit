// Working a workbook out. A program that writes formulas without calculating them
// (Apache POI, XlsxWriter, openpyxl) stores 0 or nothing for their results and
// leaves the arithmetic to Excel, which does it as it opens the file. The stored
// zeros are no results, and printed they are wrong figures.
//
// Each formula is worked out once, the cells it names first. What this cannot work
// out — a function the engine does not have, a day nobody gave, a formula that
// depends on itself — keeps what the file stores, and so does every formula that
// uses it; the caller is told of them. Nothing is guessed.

import type {
  DefinedName,
  ExcelTable,
  MergedRange,
  RowHeight,
  WorksheetCell,
} from '@/core/spreadsheet-model';
import type { FormulaGrid } from '@/excel/formula/workbook';
import type { EvalContext, FErr, FValue, Rect, Scalar } from '@/excel/formula';
import type { Ast } from '@/excel/formula/parser';

import { BLANK, bool, compileFormula, deref, err, evaluate, num, str } from '@/excel/formula';
import { formulaContext } from '@/excel/formula/workbook';
import { shiftedFormula } from '@/excel/formula/shift-text';

/** One sheet of a workbook to be worked out. */
export interface SheetToCalculate {
  readonly name: string;
  readonly cells: ReadonlyArray<WorksheetCell>;
  readonly tables?: ReadonlyArray<ExcelTable>;
  /** Its rows of a height of their own, the hidden ones among them. */
  readonly rowHeights?: ReadonlyArray<RowHeight>;
}

/** A workbook to be worked out. */
export interface WorkbookToCalculate {
  readonly sheets: ReadonlyArray<SheetToCalculate>;
  readonly sharedStrings: ReadonlyArray<string>;
  readonly definedNames: ReadonlyArray<DefinedName>;
  readonly date1904: boolean;
  /** The day `TODAY()` is, as a serial number; without one no formula that asks is worked out. */
  readonly nowSerial?: number;
  /** Which formulas to work out; a result of the others is taken as it is stored. */
  readonly wanted: (cell: WorksheetCell) => boolean;
}

/** A formula that keeps what the file stores of it. */
export interface UnreadFormula {
  readonly sheet: number;
  readonly cell: WorksheetCell;
  /** What stands in the way: "the function XLOOKUP". */
  readonly reason: string;
}

/** What {@link recalculate} makes of a workbook. */
export interface CalculatedWorkbook {
  /** The cells of each sheet, with their new results; a sheet where none changed is the one given. */
  readonly sheets: ReadonlyArray<ReadonlyArray<WorksheetCell>>;
  readonly unread: ReadonlyArray<UnreadFormula>;
}

const COLS = 16384; // key stride: a column is 0..16383 (XFD)

/** How deep formulas nest before the innermost is worked out first (see `run`). */
const MAX_NESTED = 100;

/**
 * How many cells all formulas together may look at. Ten thousand lookups in a list
 * of ten thousand rows are a hundred million; past that the rest stays as stored.
 */
const MAX_LOOKS = 50_000_000;

const SUBTOTAL = /\b(?:SUBTOTAL|AGGREGATE)\s*\(/i;
const CIRCULAR = 'a formula that depends on itself';
const TOO_MANY_LOOKS = 'more cells than are looked at';

/** Thrown to unwind a chain of formulas too long for the stack: this cell comes first. */
class TooDeep {
  constructor(
    readonly sheet: number,
    readonly key: number,
  ) {}
}

/** A formula as it reads in its cell. */
interface Spelled {
  readonly cell: WorksheetCell;
  /** Empty for one that is not spelled out: a data table's. */
  readonly text: string;
  /** The cells an array formula fills, from its own. */
  readonly fills?: MergedRange;
}

/** What a cell holds while the workbook is worked out. */
interface Slot {
  /** The value: a constant, or a formula's result once it is there. */
  value: Scalar;
  /** The formula still to be worked out. */
  formula?: Spelled;
  /** The cell is a formula to be worked out, or takes its value from one. */
  readonly asked?: true;
  /** Its formula is a subtotal, which others pass over. */
  readonly subtotal?: true;
  /** It is being worked out: whoever asks for it now is part of a circle. */
  running?: true;
  /** Why the formula keeps what is stored. */
  unread?: string;
  /** The array formula whose range the cell is in: which cell holds it. */
  partOf?: number;
}

/** A formula being worked out. */
interface Frame {
  readonly formula: Spelled;
  /** Why it will keep what is stored. */
  unread?: string;
}

/** One sheet while the workbook is worked out. */
interface Sheet {
  readonly slots: Map<number, Slot>;
  readonly last: { row: number; col: number };
  readonly hiddenRows: ReadonlySet<number>;
}

/**
 * Work out the formulas of a workbook.
 *
 * @param book The cells, names and tables, and which formulas are wanted.
 * @returns The sheets with the new results, and the formulas that have none.
 */
export function recalculate(book: WorkbookToCalculate): CalculatedWorkbook {
  const sheets = book.sheets.map((s) => slotsOf(s, book));
  const calculator = new Calculator(book, sheets);
  const unread: Array<UnreadFormula> = [];
  const out = book.sheets.map((given, sheet) => {
    const cells = given.cells.map((cell) => {
      const key = cell.row * COLS + cell.column;
      const slot = sheets[sheet]!.slots.get(key);
      if (!slot?.asked) return cell;
      const reason = calculator.settle(sheet, key);
      if (reason !== undefined) {
        if (cell.formula !== undefined) unread.push({ sheet, cell, reason });
        return cell;
      }
      if (same(storedValue(cell, book.sharedStrings), slot.value)) return cell;
      return withResult(cell, slot.value);
    });
    return cells.some((cell, i) => cell !== given.cells[i]) ? cells : given.cells;
  });
  return { sheets: out, unread };
}

/** Works out the cells of a workbook as they are asked for, each once. */
class Calculator {
  private readonly contexts: Array<EvalContext>;
  private readonly asts = new Map<string, Ast | undefined>();
  /** The cells being worked out now, outermost first; `unread` is about the last one. */
  private readonly running: Array<Frame> = [];
  private looks = 0;

  constructor(
    private readonly book: WorkbookToCalculate,
    private readonly sheets: ReadonlyArray<Sheet>,
  ) {
    const grids = sheets.map((_, i) => this.grid(i));
    this.contexts = grids.map((self, current) =>
      formulaContext({
        self,
        book: {
          sheets: book.sheets.map((s, i) => ({
            name: s.name,
            grid: grids[i]!,
            ...(s.tables ? { tables: s.tables } : {}),
          })),
          current,
          definedNames: book.definedNames,
        },
        nowSerial: book.nowSerial,
        date1904: book.date1904,
        intersect: (rect) => this.intersect(rect),
        unread: (what) => {
          this.taint(what);
        },
        compile: (formula) => this.compile(formula),
      }),
    );
  }

  /**
   * Work out one cell from the outside. A chain of formulas longer than the stack
   * allows is unwound to its {@link MAX_NESTED}th cell, which is worked out before
   * the ones that wait for it; the results met on the way stay, so each round goes
   * that much further.
   *
   * @returns Why the cell keeps what is stored; undefined where it has its result.
   */
  settle(sheet: number, key: number): string | undefined {
    const waiting = [{ sheet, key }];
    while (waiting.length > 0) {
      const { sheet: s, key: k } = waiting.at(-1)!;
      try {
        this.value(s, k);
        waiting.pop();
      } catch (e) {
        if (!(e instanceof TooDeep)) throw e;
        const deeper = e;
        if (waiting.some((w) => w.sheet === deeper.sheet && w.key === deeper.key)) {
          // It waits for itself: a circle longer than the stack.
          this.keep(this.sheets[deeper.sheet]!.slots.get(deeper.key)!, CIRCULAR);
        } else {
          waiting.push({ sheet: deeper.sheet, key: deeper.key });
        }
      }
    }
    return this.sheets[sheet]!.slots.get(key)?.unread;
  }

  /** The value of a cell, worked out where it has not been. */
  private value(sheet: number, key: number): Scalar {
    const slot = this.sheets[sheet]!.slots.get(key);
    if (!slot) return BLANK;
    if (slot.partOf !== undefined) this.value(sheet, slot.partOf);
    else if (slot.formula) this.calculate(sheet, key, slot, slot.formula);
    if (slot.unread !== undefined) this.taint(slot.unread);
    return slot.value;
  }

  private calculate(sheet: number, key: number, slot: Slot, formula: Spelled): void {
    if (slot.running) {
      this.taint(CIRCULAR);
      return;
    }
    if (this.running.length >= MAX_NESTED) throw new TooDeep(sheet, key);
    const { cell, text, fills } = formula;
    const frame: Frame = { formula };
    this.running.push(frame);
    slot.running = true;
    // A formula that spilled over its neighbours names one cell as its range.
    if (slot.value.t === 'err' && (slot.value.v as string) === '#SPILL!') this.taint('a spill');
    let rows: ReadonlyArray<ReadonlyArray<Scalar>> = [];
    try {
      const ast = this.looks > MAX_LOOKS ? undefined : this.compile(text);
      if (!ast) this.taint(TOO_MANY_LOOKS);
      else {
        const at = {
          dRow: 0,
          dCol: 0,
          curRow: cell.row,
          curCol: cell.column,
          ...(fills ? { array: true as const } : {}),
        };
        rows = this.results(evaluate(ast, this.contexts[sheet]!, at), sheet, fills);
      }
    } finally {
      this.running.pop();
      delete slot.running;
    }
    const parts = fills ? [...this.partsOf(sheet, key, fills)] : [];
    if (frame.unread !== undefined) {
      for (const [, part] of parts) this.keep(part, frame.unread);
      this.keep(slot, frame.unread);
      return;
    }
    // A single row or column of results is repeated over a range that is larger.
    const pick = (row: number, column: number): Scalar => {
      const results = rows[rows.length === 1 ? 0 : row];
      return settled(results?.[results.length === 1 ? 0 : column] ?? err('#N/A'));
    };
    for (const [at, part] of parts) {
      delete part.partOf;
      part.value = pick(Math.floor(at / COLS) - fills!.startRow, (at % COLS) - fills!.startColumn);
    }
    delete slot.formula;
    slot.value = pick(0, 0);
  }

  /**
   * The cell of a range that a formula of one cell means: the one in its own row of
   * a column, in its own column of a row. An array formula means them all.
   */
  private intersect({ r0, c0, r1, c1 }: Rect): ReturnType<NonNullable<EvalContext['intersect']>> {
    const formula = this.running.at(-1)?.formula;
    if (!formula || formula.fills) return undefined;
    const { row, column } = formula.cell;
    if (c0 === c1) return row >= r0 && row <= r1 ? { row, col: c0 } : 'none';
    if (r0 === r1) return column >= c0 && column <= c1 ? { row: r0, col: column } : 'none';
    return 'none';
  }

  /** The values a formula gives: one, or those an array formula fills its range with. */
  private results(
    result: FValue,
    sheet: number,
    fills: MergedRange | undefined,
  ): ReadonlyArray<ReadonlyArray<Scalar>> {
    if (result.t === 'arr') return result.rows;
    if (result.t !== 'ref') return [[result]];
    const { r0, c0, r1, c1 } = result.rect;
    if ((r0 !== r1 || c0 !== c1) && !fills) {
      return [[deref(result, this.contexts[sheet]!)]];
    }
    const on = result.sheet ?? sheet;
    const height = fills ? fills.endRow - fills.startRow : 0;
    const width = fills ? fills.endColumn - fills.startColumn : 0;
    const rows: Array<Array<Scalar>> = [];
    for (let r = r0; r <= Math.min(r1, r0 + height); r++) {
      const row: Array<Scalar> = [];
      for (let c = c0; c <= Math.min(c1, c0 + width); c++) row.push(this.look(on, r, c));
      rows.push(row);
    }
    return rows;
  }

  /** The other cells an array formula fills, by their key. */
  private *partsOf(
    sheet: number,
    home: number,
    range: MergedRange,
  ): Generator<readonly [number, Slot]> {
    const { startRow: r0, startColumn: c0, endRow: r1, endColumn: c1 } = range;
    for (const entry of within(this.sheets[sheet]!.slots, { r0, c0, r1, c1 })) {
      if (entry[1].partOf === home) yield entry;
    }
  }

  private keep(slot: Slot, reason: string): void {
    delete slot.formula;
    delete slot.partOf;
    slot.unread = reason;
  }

  /** The formula being worked out now keeps what is stored; the first reason is told. */
  private taint(reason: string): void {
    const frame = this.running.at(-1);
    if (frame) frame.unread ??= reason;
  }

  /** The value of a cell a formula names; counted, since a crafted file could ask forever. */
  private look(sheet: number, row: number, col: number): Scalar {
    if (++this.looks > MAX_LOOKS) {
      this.taint(TOO_MANY_LOOKS);
      return BLANK;
    }
    return this.value(sheet, row * COLS + col);
  }

  private compile(formula: string): Ast | undefined {
    if (!this.asts.has(formula)) this.asts.set(formula, compileFormula(formula)?.ast);
    const ast = this.asts.get(formula);
    if (!ast) {
      this.taint(formula === '' ? 'a data table' : `the formula ${formula}`);
    }
    return ast;
  }

  private grid(sheet: number): FormulaGrid {
    const { slots, last, hiddenRows } = this.sheets[sheet]!;
    return {
      last: () => last,
      isRowHidden: (row) => hiddenRows.has(row),
      isSubtotal: (row, col) => slots.get(row * COLS + col)?.subtotal === true,
      get: (row, col) => this.look(sheet, row, col),
      each: (rect, visit) => {
        const r1 = Math.min(rect.r1, last.row);
        const c1 = Math.min(rect.c1, last.col);
        for (const [key] of within(slots, { ...rect, r1, c1 })) {
          const row = Math.floor(key / COLS);
          const col = key % COLS;
          const value = this.look(sheet, row, col);
          if (value.t !== 'blank') visit(row, col, value);
          if (this.looks > MAX_LOOKS) return;
        }
      },
    };
  }
}

/** Every cell of a sheet that holds something, and the formulas that are wanted. */
function slotsOf(sheet: SheetToCalculate, book: WorkbookToCalculate): Sheet {
  const slots = new Map<number, Slot>();
  const last = { row: -1, col: -1 };
  const arrays: Array<Spelled> = [];
  const shared = new Map<number, WorksheetCell>();
  for (const cell of sheet.cells) {
    const { text, shared: number } = cell.formula ?? {};
    if (number !== undefined && text !== undefined) shared.set(number, cell);
  }
  for (const cell of sheet.cells) {
    const value = storedValue(cell, book.sharedStrings);
    const wanted = (cell.formula !== undefined || cell.uncalculated === true) && book.wanted(cell);
    if (value.t === 'blank' && !wanted) continue;
    last.row = Math.max(last.row, cell.row);
    last.col = Math.max(last.col, cell.column);
    const first = cell.formula?.text === undefined ? shared.get(cell.formula?.shared ?? -1) : cell;
    const formula = wanted ? spelled(cell, first) : undefined;
    slots.set(cell.row * COLS + cell.column, {
      value,
      ...(formula ? { formula, asked: true as const } : {}),
      ...(SUBTOTAL.test(first?.formula?.text ?? '') ? { subtotal: true as const } : {}),
    });
    if (formula?.fills) arrays.push(formula);
  }
  // The other cells of an array formula's range take their values from it.
  for (const { cell, fills } of arrays) {
    const { startRow: r0, startColumn: c0, endRow: r1, endColumn: c1 } = fills!;
    const home = cell.row * COLS + cell.column;
    if (r0 === r1 && c0 === c1) continue;
    for (const [key, slot] of within(slots, { r0, c0, r1, c1 })) {
      if (key === home || slot.partOf !== undefined) continue;
      delete slot.formula;
      slots.set(key, { ...slot, asked: true, partOf: home });
    }
  }
  const hiddenRows = new Set(
    (sheet.rowHeights ?? []).filter((r) => r.hidden === true).map((r) => r.row),
  );
  return { slots, last, hiddenRows };
}

/**
 * A cell's formula, moved there from the first of the cells that share it.
 *
 * @param cell  The cell.
 * @param first The one that has the text, which may be itself.
 * @returns The formula as it reads in the cell.
 */
function spelled(cell: WorksheetCell, first: WorksheetCell | undefined): Spelled {
  const { text = '', shared, range } = first?.formula ?? {};
  if (first && first !== cell) {
    const moved = shiftedFormula(text, cell.row - first.row, cell.column - first.column);
    return { cell, text: moved ?? '' };
  }
  return { cell, text, ...(range && shared === undefined ? { fills: range } : {}) };
}

/** The cells of a rectangle that hold something: by its places, or by the cells where it has more. */
function* within(
  slots: ReadonlyMap<number, Slot>,
  { r0, c0, r1, c1 }: Rect,
): Generator<readonly [number, Slot]> {
  if (Math.max(0, r1 - r0 + 1) * Math.max(0, c1 - c0 + 1) <= slots.size) {
    for (let row = r0; row <= r1; row++) {
      for (let col = c0; col <= c1; col++) {
        const key = row * COLS + col;
        const slot = slots.get(key);
        if (slot) yield [key, slot];
      }
    }
    return;
  }
  for (const entry of slots) {
    const row = Math.floor(entry[0] / COLS);
    const col = entry[0] % COLS;
    if (row >= r0 && row <= r1 && col >= c0 && col <= c1) yield entry;
  }
}

/** What the file stores in a cell. */
function storedValue(cell: WorksheetCell, sharedStrings: ReadonlyArray<string>): Scalar {
  switch (cell.type) {
    case 's':
      return str(sharedStrings[Number(cell.rawValue)] ?? '');
    case 'str':
    case 'd':
      return str(cell.rawValue);
    case 'inlineStr':
      return str(cell.inlineText ?? cell.rawValue);
    case 'b':
      return bool(cell.rawValue === '1' || cell.rawValue.toLowerCase() === 'true');
    case 'e':
      return err(cell.rawValue as FErr);
    case 'n': {
      const n = Number(cell.rawValue);
      return cell.rawValue === '' || !Number.isFinite(n) ? BLANK : num(n);
    }
  }
}

/** A formula's result as a cell holds it: nothing is 0, as in `=A1` of an empty A1. */
function settled(value: Scalar): Scalar {
  if (value.t === 'blank') return num(0);
  // −0 is 0: `=-A1` of a 0 prints no sign.
  return value.t === 'num' && value.v === 0 ? num(0) : value;
}

function same(a: Scalar, b: Scalar): boolean {
  return a.t === b.t && (a.t === 'blank' || b.t === 'blank' || a.v === b.v);
}

/** A cell with a new result. */
function withResult(cell: WorksheetCell, value: Scalar): WorksheetCell {
  const {
    uncalculated: _,
    inlineText: _text,
    inlineRuns: _runs,
    valueMetadataIndex: _vm,
    ...rest
  } = cell;
  switch (value.t) {
    case 'num':
      return { ...rest, type: 'n', rawValue: String(value.v) };
    case 'str':
      return { ...rest, type: 'str', rawValue: value.v };
    case 'bool':
      return { ...rest, type: 'b', rawValue: value.v ? '1' : '0' };
    case 'err':
      return { ...rest, type: 'e', rawValue: value.v };
    case 'blank':
      return cell;
  }
}
