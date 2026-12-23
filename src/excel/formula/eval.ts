// Formula evaluator (E-SHEET W9) — walks the AST against an EvalContext and a
// per-cell shift (how far the current cell sits from the rule's origin, used to
// resolve a conditional-format expression's relative references). Cells and
// ranges evaluate to reference values; scalar operators dereference them.
// Operator semantics follow Excel: arithmetic coerces operands to numbers (blank
// → 0), `&` to text, comparisons order number < text < logical with
// case-insensitive text and #DIV/0!/#VALUE!/#NUM! where Excel raises them.

import type { Ast, BinOp, CellRef, StructuredRef, TableArea } from '@/excel/formula/parser';
import type { EvalContext } from '@/excel/formula/context';
import type { FErr, FValue, Scalar } from '@/excel/formula/value';

import { lifted } from '@/excel/formula/arrays';
import { callFn } from '@/excel/formula/functions';
import { MAX_COL, MAX_ROW } from '@/excel/formula/parser';
import { BLANK, bool, deref, err, num, raised, str, toNumber, toText } from '@/excel/formula/value';

/**
 * The cell's offset from the rule origin, added to UNANCHORED reference axes.
 * `curRow`/`curCol` carry the ABSOLUTE current cell (origin + delta) so `ROW()`/
 * `COLUMN()` with no argument can report it; absent ({@link NO_SHIFT}) ⇒ those
 * no-arg forms have no cell to name and yield `#VALUE!`.
 */
export interface Shift {
  /** Row delta from the rule origin, added to an unanchored row axis. */
  readonly dRow: number;
  /** Column delta from the rule origin, added to an unanchored column axis. */
  readonly dCol: number;
  /** The absolute current row, for no-arg `ROW()`; absent ⇒ `#VALUE!`. */
  readonly curRow?: number;
  /** The absolute current column, for no-arg `COLUMN()`; absent ⇒ `#VALUE!`. */
  readonly curCol?: number;
  /**
   * Ranges are taken whole and worked on cell by cell: an array formula, and what
   * `SUMPRODUCT` is given.
   */
  readonly array?: true;
}

/** The zero shift — no offset and no current cell (no-arg `ROW`/`COLUMN` → `#VALUE!`). */
export const NO_SHIFT: Shift = { dRow: 0, dCol: 0 };

/**
 * Evaluate an {@link Ast} against an `EvalContext` and a per-cell {@link Shift},
 * yielding an `FValue` (a scalar, a reference, or an array). Cells/ranges
 * evaluate to reference values; scalar operators dereference them.
 *
 * @param ast   The syntax tree to evaluate.
 * @param ctx   The evaluation context (grid access, defined names, date system).
 * @param shift The current cell's offset from the rule origin.
 * @returns The computed value.
 */
export function evaluate(ast: Ast, ctx: EvalContext, shift: Shift): FValue {
  switch (ast.k) {
    case 'num':
      return num(ast.v);
    case 'str':
      return str(ast.v);
    case 'bool':
      return bool(ast.v);
    case 'err':
      return err(ast.v);
    case 'cell': {
      const sheet = sheetIdx(ast.sheet, ctx);
      if (sheet === false) return err('#REF!');
      const r = resolveRef(ast.ref, shift);
      return {
        t: 'ref',
        rect: { r0: r.row, c0: r.col, r1: r.row, c1: r.col },
        ...(sheet !== undefined ? { sheet } : {}),
      };
    }
    case 'range': {
      const sheet = sheetIdx(ast.sheet, ctx);
      if (sheet === false) return err('#REF!');
      const a = resolveRef(ast.a, shift);
      const b = resolveRef(ast.b, shift);
      return {
        t: 'ref',
        rect: {
          r0: Math.min(a.row, b.row),
          c0: Math.min(a.col, b.col),
          r1: Math.max(a.row, b.row),
          c1: Math.max(a.col, b.col),
        },
        ...(sheet !== undefined ? { sheet } : {}),
      };
    }
    case 'span': {
      if (ast.a.k === 'name' && 'sheet' in ast.b) {
        // `SUM(First:Last!A1)`: a cell of every sheet from one to another.
        ctx.unread?.('a reference across several sheets');
        return err('#REF!');
      }
      const a = evaluate(ast.a, ctx, shift);
      const b = evaluate(ast.b, ctx, shift);
      if (a.t === 'err') return a;
      if (b.t === 'err') return b;
      if (a.t !== 'ref' || b.t !== 'ref') return err('#VALUE!');
      // The second end of `Sheet2!A1:B3` is on the sheet of the first.
      const { sheet } = a;
      if (b.sheet !== undefined && b.sheet !== sheet) return err('#REF!');
      return {
        t: 'ref',
        rect: {
          r0: Math.min(a.rect.r0, b.rect.r0),
          c0: Math.min(a.rect.c0, b.rect.c0),
          r1: Math.max(a.rect.r1, b.rect.r1),
          c1: Math.max(a.rect.c1, b.rect.c1),
        },
        ...(sheet !== undefined ? { sheet } : {}),
      };
    }
    case 'name':
      // A defined name resolves against the workbook (a reference or a literal);
      // an unknown name — or no workbook wired in — is #NAME?. `[1]!Rate` is one
      // of another workbook, whatever this one calls Rate.
      if (ast.sheet?.includes('[')) {
        ctx.unread?.(ANOTHER_WORKBOOK);
        return err('#REF!');
      }
      return ctx.resolveName?.(ast.name, ast.sheet, shift) ?? err('#NAME?');
    case 'missing':
      return BLANK;
    case 'sref':
      return structuredRef(ast.ref, ctx, shift);
    case 'array':
      // An inline array constant → its scalar elements (each reduced now).
      return {
        t: 'arr',
        rows: ast.rows.map((row) => row.map((el) => deref(evaluate(el, ctx, shift), ctx))),
      };
    case 'value':
      return ast.v;
    case 'unary':
      return lifted([evaluate(ast.x, ctx, shift)], ctx, shift.array, ([x]) =>
        evalUnary(ast.op, x!, ctx),
      );
    case 'pct':
      return lifted([evaluate(ast.x, ctx, shift)], ctx, shift.array, ([x]) => {
        const n = toNumber(x!, ctx);
        return typeof n === 'string' ? err(n) : num(n / 100);
      });
    case 'bin':
      return evalBin(ast.op, ast.a, ast.b, ctx, shift);
    case 'call': {
      const call = (args: ReadonlyArray<Ast>): FValue =>
        callFn(
          ast.name,
          args,
          (a, whole) => evaluate(a, ctx, whole ? { ...shift, array: true } : shift),
          ctx,
          shift,
        );
      if (!shift.array || !ONE_BY_ONE.has(ast.name)) return call(ast.args);
      return lifted(
        ast.args.map((a) => evaluate(a, ctx, shift)),
        ctx,
        shift.array,
        (args) => call(args.map((v) => ({ k: 'value', v }))),
      );
    }
  }
}

/**
 * §18.17.6.4 — the cells a structured reference names: the parts of the table
 * it asks for (its data rows when it names none), across the columns it names
 * (all of them when it names none). `#This Row` is the current cell's row.
 *
 * @param ref   The reference.
 * @param ctx   The evaluation context, which knows the tables.
 * @param shift The current cell, for `#This Row` and for a reference naming no table.
 * @returns The range, or `#REF!` for a table, column or part that is not there.
 */
function structuredRef(ref: StructuredRef, ctx: EvalContext, shift: Shift): FValue {
  const table =
    ref.table.length > 0
      ? ctx.table?.(ref.table)
      : shift.curRow !== undefined && shift.curCol !== undefined
        ? ctx.tableAt?.(shift.curRow, shift.curCol)
        : undefined;
  if (!table) return err('#REF!');
  const { r0, c0, r1, c1 } = table.ref;
  const headerEnd = r0 + table.headerRowCount - 1;
  const totalsStart = r1 - table.totalsRowCount + 1;
  const rows = (area: TableArea): [number, number] | undefined => {
    switch (area) {
      case '#All':
        return [r0, r1];
      case '#Data':
        return [headerEnd + 1, totalsStart - 1];
      case '#Headers':
        return table.headerRowCount > 0 ? [r0, headerEnd] : undefined;
      case '#Totals':
        return table.totalsRowCount > 0 ? [totalsStart, r1] : undefined;
      case '#This Row':
        return shift.curRow !== undefined ? [shift.curRow, shift.curRow] : undefined;
    }
  };
  const spans = (ref.areas.length > 0 ? ref.areas : (['#Data'] as const)).map(rows);
  if (spans.some((s) => s === undefined || s[1] < s[0])) return err('#REF!');
  const top = Math.min(...spans.map((s) => s![0]));
  const bottom = Math.max(...spans.map((s) => s![1]));
  let left = c0;
  let right = c1;
  if (ref.columns) {
    const names = table.columns.map((c) => c.toLowerCase());
    // A name can end in a blank, and one can stand in its brackets for looks.
    const at = (name: string): number => {
      const exact = names.indexOf(name.toLowerCase());
      return exact < 0 ? names.indexOf(name.trim().toLowerCase()) : exact;
    };
    const a = at(ref.columns[0]);
    const b = at(ref.columns[1]);
    if (a < 0 || b < 0) return err('#REF!');
    left = c0 + Math.min(a, b);
    right = c0 + Math.max(a, b);
  }
  return {
    t: 'ref',
    rect: { r0: top, c0: left, r1: bottom, c1: right },
    ...(table.sheet !== undefined ? { sheet: table.sheet } : {}),
  };
}

// Resolve a reference axis with the shift: an anchored ($) axis stays put, an
// unanchored axis moves by the cell's offset from the origin — round the grid
// where it runs off its edge: a rule about the cell on the left, written for
// column A, names column XFD, and in column B that is A.
function resolveRef(ref: CellRef, shift: Shift): { row: number; col: number } {
  const row = ref.row.abs ? ref.row.index : ref.row.index + shift.dRow;
  const col = ref.col.abs ? ref.col.index : ref.col.index + shift.dCol;
  return { row: around(row, MAX_ROW + 1), col: around(col, MAX_COL + 1) };
}

function around(index: number, size: number): number {
  return ((index % size) + size) % size;
}

// Resolve a sheet-qualifier name to a workbook sheet index: undefined ⇒ the
// rule's own sheet (no qualifier); a number ⇒ that sheet; false ⇒ a sheet the
// workbook has not (or no workbook wired in), which the caller turns into #REF!.
// Excel writes none such but for a sheet of another workbook, `[1]Sheet1!A1`.
function sheetIdx(name: string | undefined, ctx: EvalContext): number | undefined | false {
  if (name === undefined) return undefined;
  const idx = ctx.sheetIndex?.(name);
  if (idx !== undefined) return idx;
  ctx.unread?.(name.includes('[') ? ANOTHER_WORKBOOK : `the sheet ${name}, which is not there`);
  return false;
}

const ANOTHER_WORKBOOK = 'another workbook';

/** The functions of single values, which over a range give a value for each of its cells. */
const ONE_BY_ONE: ReadonlySet<string> = new Set(
  (
    'ABS SIGN SQRT INT MOD POWER ROUND ROUNDUP ROUNDDOWN TRUNC QUOTIENT CEILING FLOOR MROUND EVEN ' +
    'ODD EXP LN LOG LOG10 SIN COS TAN ASIN ACOS ATAN ATAN2 SINH COSH TANH DEGREES RADIANS FACT ' +
    'IF IFERROR IFNA NOT ISBLANK ISNUMBER ISTEXT ISNONTEXT ISLOGICAL ISERROR ISERR ISNA ISEVEN ' +
    'ISODD LEN LEFT RIGHT MID LOWER UPPER TRIM CLEAN PROPER EXACT SEARCH FIND SUBSTITUTE REPLACE ' +
    'REPT CHAR CODE UNICHAR UNICODE VALUE TEXT DATE YEAR MONTH DAY WEEKDAY HOUR MINUTE SECOND TIME'
  ).split(' '),
);

// Plus leaves its operand as it is, a text a text; minus makes a number of it.
function evalUnary(op: '-' | '+', x: FValue, ctx: EvalContext): FValue {
  if (op === '+') return deref(x, ctx);
  const n = toNumber(x, ctx);
  return typeof n === 'string' ? err(n) : num(-n);
}

function evalBin(op: BinOp, aAst: Ast, bAst: Ast, ctx: EvalContext, shift: Shift): FValue {
  const operands = [evaluate(aAst, ctx, shift), evaluate(bAst, ctx, shift)];
  return lifted(operands, ctx, shift.array, ([a, b]) => applyBin(op, a!, b!, ctx));
}

// Apply a binary operator to a (scalar/reference) operand pair — the core scalar
// semantics, shared by the direct path and by array broadcasting.
function applyBin(op: BinOp, a: FValue, b: FValue, ctx: EvalContext): FValue {
  if (op === '&') {
    const ta = toText(a, ctx);
    if (typeof ta !== 'string') return err(ta.v);
    const tb = toText(b, ctx);
    if (typeof tb !== 'string') return err(tb.v);
    return str(ta + tb);
  }
  if (op === '=' || op === '<>' || op === '<' || op === '>' || op === '<=' || op === '>=') {
    return compareOp(op, deref(a, ctx), deref(b, ctx));
  }
  // Arithmetic.
  const na = toNumber(a, ctx);
  if (typeof na === 'string') return err(na);
  const nb = toNumber(b, ctx);
  if (typeof nb === 'string') return err(nb);
  switch (op) {
    case '+':
      return num(na + nb);
    case '-':
      return num(na - nb);
    case '*':
      return num(na * nb);
    case '/':
      return nb === 0 ? err('#DIV/0!') : num(na / nb);
    case '^':
      return raised(na, nb);
  }
}

function compareOp(op: BinOp, a: Scalar, b: Scalar): FValue {
  const c = compare(a, b);
  if (typeof c === 'string') return err(c);
  switch (op) {
    case '=':
      return bool(c === 0);
    case '<>':
      return bool(c !== 0);
    case '<':
      return bool(c < 0);
    case '>':
      return bool(c > 0);
    case '<=':
      return bool(c <= 0);
    case '>=':
      return bool(c >= 0);
    default:
      return err('#VALUE!');
  }
}

/**
 * Compare two values as Excel orders them: number < text < logical.
 * Text compares case-insensitively; a blank takes the neutral element of the
 * other operand's category (0 vs a number, "" vs text, FALSE vs a logical).
 *
 * @param a The left value.
 * @param b The right value.
 * @returns Below, at or above zero as `a` is less than, equal to or greater than
 *          `b`; the error, where either is one.
 */
export function compare(a: Scalar, b: Scalar): number | FErr {
  if (a.t === 'err') return a.v;
  if (b.t === 'err') return b.v;
  const na = normalizeBlank(a, b);
  const nb = normalizeBlank(b, a);
  const ca = category(na);
  const cb = category(nb);
  if (ca !== cb) return ca < cb ? -1 : 1;
  if (na.t === 'str' && nb.t === 'str') {
    const la = na.v.toLowerCase();
    const lb = nb.v.toLowerCase();
    return la < lb ? -1 : la > lb ? 1 : 0;
  }
  const va = scalarNumber(na);
  const vb = scalarNumber(nb);
  // Fifteen digits are compared: `0.1+0.2=0.3` is true.
  if (va === vb || va.toPrecision(15) === vb.toPrecision(15)) return 0;
  return va < vb ? -1 : 1;
}

// A blank operand mirrors the other's category so 0 = blank-vs-number, "" =
// blank-vs-text, FALSE = blank-vs-logical. Two blanks compare equal (as 0).
function normalizeBlank(s: Scalar, other: Scalar): Scalar {
  if (s.t !== 'blank') return s;
  switch (other.t) {
    case 'str':
      return { t: 'str', v: '' };
    case 'bool':
      return { t: 'bool', v: false };
    default:
      return { t: 'num', v: 0 };
  }
}

function category(s: Scalar): number {
  switch (s.t) {
    case 'num':
      return 0;
    case 'str':
      return 1;
    case 'bool':
      return 2;
    default:
      return 0; // blank already normalised away by the caller
  }
}

function scalarNumber(s: Scalar): number {
  if (s.t === 'num') return s.v;
  if (s.t === 'bool') return s.v ? 1 : 0;
  return 0;
}
