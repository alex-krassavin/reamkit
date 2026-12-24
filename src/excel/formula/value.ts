// Formula value model (E-SHEET W9) — the runtime values a formula evaluates to,
// plus the Excel coercion rules between them. A spreadsheet formula yields one of
// five scalar kinds (number, text, logical, error, blank) or a reference to a
// rectangle of cells; the evaluator (eval.ts) and the function library
// (functions.ts) thread these through. Errors propagate: any operand that is an
// error short-circuits to that error (§18.17.2 error values).

import type { EvalContext } from '@/excel/formula/context';

import { serialToParts } from '@/core/number-format';
import { serialFromYmd } from '@/excel/formula/dates';

/**
 * §18.17.2 — the seven error values a formula can carry. Stored as their literal
 * display text so they round-trip and read naturally in diagnostics.
 */
export type FErr = '#NULL!' | '#DIV/0!' | '#VALUE!' | '#REF!' | '#NAME?' | '#NUM!' | '#N/A';

/**
 * A rectangle of cells (absolute, 0-indexed, inclusive) — the value an `A1:B3`
 * reference evaluates to. A single cell is a 1×1 rect. Aggregate functions iterate
 * it; scalar contexts dereference it (1×1 → its value, else `#VALUE!`).
 */
export interface Rect {
  readonly r0: number;
  readonly c0: number;
  readonly r1: number;
  readonly c1: number;
}

/** One of the five scalar value kinds a formula evaluates to. */
export type Scalar =
  | { readonly t: 'num'; readonly v: number }
  | { readonly t: 'str'; readonly v: string }
  | { readonly t: 'bool'; readonly v: boolean }
  | { readonly t: 'err'; readonly v: FErr }
  | { readonly t: 'blank' };

/**
 * Any value a formula evaluates to: a {@link Scalar}, a `ref` (a {@link Rect},
 * optionally cross-sheet), or an `arr` (an inline array constant).
 *
 * `sheet` (a workbook sheet index) is set only for a cross-sheet qualifier
 * (`Sheet2!A1`) or a defined name that targets another sheet; when undefined the
 * reference is on the rule's own sheet (the common case).
 *
 * An `arr` value is an inline array constant (`{1,2;3,4}`) — rows of scalars. It
 * flattens into aggregates, broadcasts element-wise against a scalar in the
 * operators, and collapses to its top-left element in a scalar context (Excel's
 * implicit intersection of a constant array).
 */
export type FValue =
  | Scalar
  | { readonly t: 'ref'; readonly rect: Rect; readonly sheet?: number }
  | {
      readonly t: 'arr';
      readonly rows: ReadonlyArray<ReadonlyArray<Scalar>>;
      /** Whole columns or rows, of which only what the sheet fills is here. */
      readonly cut?: true;
    };

/** The blank scalar (an empty / absent cell). */
export const BLANK: Scalar = { t: 'blank' };
/** The logical TRUE scalar. */
export const TRUE: Scalar = { t: 'bool', v: true };
/** The logical FALSE scalar. */
export const FALSE: Scalar = { t: 'bool', v: false };

/** Wrap a number as a scalar; a non-finite result (overflow, 0/0) becomes `#NUM!`. */
export function num(v: number): Scalar {
  // A non-finite arithmetic result (overflow, 0/0 handled by callers) is #NUM!.
  return Number.isFinite(v) ? { t: 'num', v } : { t: 'err', v: '#NUM!' };
}
/** Wrap a string as a text scalar. */
export function str(v: string): Scalar {
  return { t: 'str', v };
}
/** The {@link TRUE} / {@link FALSE} scalar for a boolean. */
export function bool(v: boolean): Scalar {
  return v ? TRUE : FALSE;
}
/** Wrap an error code as an error scalar. */
export function err(v: FErr): Scalar {
  return { t: 'err', v };
}

/** Type guard: is the value an error scalar? */
export function isErr(v: FValue): v is { t: 'err'; v: FErr } {
  return v.t === 'err';
}

/**
 * Collapse a reference to a scalar: a 1×1 rect yields the cell's value (a blank cell
 * → blank); any larger rect in a scalar context is `#VALUE!` (we do not implement
 * implicit intersection). An array constant collapses to its top-left element;
 * non-refs pass through unchanged.
 */
export function deref(v: FValue, ctx: EvalContext): Scalar {
  if (v.t === 'arr') return v.rows[0]?.[0] ?? BLANK; // implicit intersection → top-left
  if (v.t !== 'ref') return v;
  const { r0, c0, r1, c1 } = v.rect;
  if (r0 === r1 && c0 === c1) return refGet(v.sheet, ctx, r0, c0);
  // A formula of one cell takes the cell of a column in its own row,
  // or the one of a row in its own column.
  const at = ctx.intersect?.(v.rect);
  if (at === 'none') return err('#VALUE!');
  if (at) return refGet(v.sheet, ctx, at.row, at.col);
  ctx.unread?.('a range of cells where one value is meant');
  return err('#VALUE!');
}

/** Visit every scalar element of an array constant, row by row. */
export function arrEach(
  rows: ReadonlyArray<ReadonlyArray<Scalar>>,
  visit: (value: Scalar) => void,
): void {
  for (const row of rows) for (const s of row) visit(s);
}

/**
 * Iterate the populated cells of a reference, honouring a cross-sheet qualifier (an
 * absent `eachCellOn` ⇒ no cross-sheet support ⇒ the foreign range is empty).
 */
export function refEach(
  v: { readonly rect: Rect; readonly sheet?: number },
  ctx: EvalContext,
  visit: (row: number, col: number, value: Scalar) => void,
): void {
  if (v.sheet !== undefined) ctx.eachCellOn?.(v.sheet, v.rect, visit);
  else ctx.eachCell(v.rect, visit);
}

/** Read one absolute cell on a reference's sheet (the current sheet when `sheet` is unset). */
export function refGet(
  sheet: number | undefined,
  ctx: EvalContext,
  row: number,
  col: number,
): Scalar {
  return sheet !== undefined ? (ctx.getCellOn?.(sheet, row, col) ?? BLANK) : ctx.getCell(row, col);
}

/**
 * §18.17.3 — number coercion. blank → 0, logical → 1/0, a numeric string → its
 * number (Excel parses `"5"` and `" 5 "` leniently); non-numeric text → `#VALUE!`.
 * An error propagates (returned as the {@link FErr}); references are dereferenced first.
 */
export function toNumber(v: FValue, ctx: EvalContext): number | FErr {
  const s = deref(v, ctx);
  switch (s.t) {
    case 'num':
      return s.v;
    case 'bool':
      return s.v ? 1 : 0;
    case 'blank':
      return 0;
    case 'err':
      return s.v;
    case 'str':
      return numberOfText(s.v, ctx) ?? '#VALUE!';
  }
}

/**
 * §18.17.3 — text coercion. A number formats with the shortest round-trip
 * representation, a logical as `TRUE`/`FALSE`, blank as the empty string. Errors
 * propagate (returned as the {@link FErr}).
 */
export function toText(v: FValue, ctx: EvalContext): string | { readonly v: FErr } {
  const s = deref(v, ctx);
  switch (s.t) {
    case 'str':
      return s.v;
    case 'num':
      return numToText(s.v);
    case 'bool':
      return s.v ? 'TRUE' : 'FALSE';
    case 'blank':
      return '';
    case 'err':
      // An error is an error whatever is made of it: `LEN(#N/A)` is not 4.
      return { v: s.v };
  }
}

/**
 * A number to a power, with Excel's errors: `0^0` is none, `0^-1` divides by 0.
 *
 * @param base     The number.
 * @param exponent The power.
 * @returns The result.
 */
export function raised(base: number, exponent: number): Scalar {
  if (base === 0 && exponent < 0) return err('#DIV/0!');
  const r = base === 0 && exponent === 0 ? NaN : Math.pow(base, exponent);
  return Number.isNaN(r) ? err('#NUM!') : num(r);
}

// §18.17.3 — logical coercion for IF/AND/OR and a rule's final truth test. A
// number is true iff non-zero; a numeric string coerces then tests; blank →
// false; non-numeric text → #VALUE!. Errors propagate.
export function toBool(v: FValue, ctx: EvalContext): boolean | FErr {
  const s = deref(v, ctx);
  switch (s.t) {
    case 'bool':
      return s.v;
    case 'num':
      return s.v !== 0;
    case 'blank':
      return false;
    case 'err':
      return s.v;
    case 'str': {
      const u = s.v.trim().toUpperCase();
      if (u === 'TRUE') return true;
      if (u === 'FALSE') return false;
      return '#VALUE!';
    }
  }
}

// A number written out: `1,234.50`, `$5`, `(5)`, `12%`, `1e3`, `.5`.
const NUMBER_TEXT =
  /^([-+(]?)\s*(?:[$€£¥]\s*)?([-+]?)((?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d*)?|\.\d+)(e[-+]?\d+)?\s*(%?)(\)?)$/i;
const ISO_DATE = /^(\d{4})-(\d{1,2})-(\d{1,2})$/;
const CLOCK = /^(\d{1,2}):(\d{1,2})(?::(\d{1,2}))?$/;

/**
 * The number a text stands for where one is asked for, as Excel reads what is
 * typed into a cell. A date written the way of one country is told to `unread`:
 * which day `3/4/2026` is the file does not say.
 *
 * @param text The text.
 * @param ctx  The context, for the epoch and for what cannot be read.
 * @returns The number, or undefined where the text is none.
 */
export function numberOfText(text: string, ctx: EvalContext): number | undefined {
  const trimmed = text.trim();
  const m = NUMBER_TEXT.exec(trimmed);
  if (m) {
    const [, before, sign, digits, exponent = '', percent, after] = m;
    const bracketed = before === '(';
    if (bracketed !== (after === ')')) return undefined;
    const n = Number(digits!.replaceAll(',', '') + exponent) / (percent === '%' ? 100 : 1);
    if (!Number.isFinite(n)) return undefined;
    const minus = (bracketed ? 1 : 0) + (before === '-' ? 1 : 0) + (sign === '-' ? 1 : 0);
    return minus % 2 === 1 ? -n : n;
  }
  const date = ISO_DATE.exec(trimmed);
  if (date) {
    const [year, month, day] = [Number(date[1]), Number(date[2]), Number(date[3])];
    const serial = serialFromYmd(year, month, day, ctx.date1904);
    return month >= 1 && month <= 12 && serialToParts(serial, ctx.date1904).day === day
      ? serial
      : undefined;
  }
  const clock = CLOCK.exec(trimmed);
  if (clock && Number(clock[2]) < 60 && Number(clock[3] ?? 0) < 60) {
    return (Number(clock[1]) * 3600 + Number(clock[2]) * 60 + Number(clock[3] ?? 0)) / 86400;
  }
  if (
    /^\d{1,4}\s?[-/. ]\s?(?:\d{1,2}|\p{L}{3,})\.?(?:\s?[-/. ,]\s?\d{1,4})?(?:\s|$)/u.test(trimmed)
  ) {
    ctx.unread?.('a date written as text');
  }
  return undefined;
}

// The shortest text for a number that still round-trips — JS `String` already
// gives Excel-compatible output for the integer / short-decimal values that
// dominate cached cell values (Excel itself caps at 15 significant digits).
function numToText(n: number): string {
  if (Number.isInteger(n)) return String(n);
  return String(n);
}
