// What the functions of formulas share: an argument taken as a number, a text or a
// range, the numbers of several, a value looked for in a list, a text matched
// against a pattern.

import type { Ast } from '@/excel/formula/parser';
import type { EvalContext } from '@/excel/formula/context';
import type { FErr, FValue, Rect, Scalar } from '@/excel/formula/value';

import { arrEach, num, refEach, refGet, toNumber, toText } from '@/excel/formula/value';

/** Works an argument out; `whole` where the function takes ranges cell by cell. */
export type Ev = (a: Ast, whole?: true) => FValue;

export function numArg(
  args: ReadonlyArray<Ast>,
  ev: Ev,
  ctx: EvalContext,
  i: number,
): number | { e: FErr } {
  const n = toNumber(ev(args[i]!), ctx);
  return typeof n === 'string' ? { e: n } : n;
}

export function textArg(
  args: ReadonlyArray<Ast>,
  ev: Ev,
  ctx: EvalContext,
  i: number,
): string | { v: FErr } {
  return toText(ev(args[i]!), ctx);
}

// A reference value reduced to its rectangle + (optional cross-sheet) sheet index;
// undefined when the value is not a reference. Range functions iterate it through
// refEach/refGet so a cross-sheet qualifier reads the right sheet.
export type RefVal = { readonly rect: Rect; readonly sheet?: number };

export function asRef(v: FValue): RefVal | undefined {
  return v.t === 'ref'
    ? { rect: v.rect, ...(v.sheet !== undefined ? { sheet: v.sheet } : {}) }
    : undefined;
}

// The range an argument names; the error it is, where it is one.
export function refArg(arg: Ast, ev: Ev, ctx: EvalContext): RefVal | { readonly v: FErr } {
  const v = ev(arg);
  const ref = asRef(v);
  if (ref) return ref;
  if (v.t === 'err') return { v: v.v };
  if (v.t === 'arr') ctx.unread?.('an array where a range of cells is meant');
  return { v: '#VALUE!' };
}

// Collect the numeric values across the arguments. Of a range or an array only its
// numbers count. A value given directly counts whatever it is: a logical as 1 or
// 0, a text as the number it spells, nothing between two commas as 0. An error
// anywhere short-circuits to that error. The caller decides whether an empty set
// is valid (AVERAGE turns it into #DIV/0!).
export function gatherNumbers(
  args: ReadonlyArray<Ast>,
  ev: Ev,
  ctx: EvalContext,
  texts: 'read' | 'refused' = 'read',
): Array<number> | FErr {
  const out: Array<number> = [];
  for (const a of args) {
    const v = ev(a);
    if (v.t === 'ref' || v.t === 'arr') {
      let e: FErr | undefined;
      const take = (s: Scalar): void => {
        if (s.t === 'num') out.push(s.v);
        else if (s.t === 'err') e ??= s.v;
      };
      if (v.t === 'arr') arrEach(v.rows, take);
      else refEach(v, ctx, (_r, _c, s) => take(s));
      if (e) return e;
      continue;
    }
    if (v.t === 'str' && texts === 'refused') return '#VALUE!';
    const n = toNumber(v, ctx);
    if (typeof n === 'string') return n;
    out.push(n);
  }
  return out;
}

// Exact-equality between two scalars (text case-insensitive), for SWITCH/MATCH.
export function scalarEquals(a: Scalar, b: Scalar): boolean {
  if (a.t === 'num' && b.t === 'num') return a.v === b.v;
  if (a.t === 'str' && b.t === 'str') return a.v.toLowerCase() === b.v.toLowerCase();
  if (a.t === 'bool' && b.t === 'bool') return a.v === b.v;
  return a.t === 'blank' && b.t === 'blank';
}

// Three-way compare for MATCH/VLOOKUP approximate search; undefined ⇒ different
// types (incomparable, skipped). Text compares case-insensitively.
export function cmpScalar(a: Scalar, b: Scalar): number | undefined {
  if (a.t === 'num' && b.t === 'num') return a.v < b.v ? -1 : a.v > b.v ? 1 : 0;
  if (a.t === 'str' && b.t === 'str') {
    const x = a.v.toLowerCase();
    const y = b.v.toLowerCase();
    return x < y ? -1 : x > y ? 1 : 0;
  }
  if (a.t === 'bool' && b.t === 'bool') return a.v === b.v ? 0 : a.v ? 1 : -1;
  return undefined;
}

// Cap a positional range scan (MATCH/INDEX/lookup/CONCAT/TEXTJOIN) so a
// whole-column reference cannot make a per-cell rule iterate millions of cells.
// A range past the cap yields a graceful error (the rule no-ops), never a hang.
export const MAX_SCAN = 200_000;

/** What an array of more cells than MAX_SCAN is reported as. */
export const TOO_LONG = `a search of more than ${MAX_SCAN} cells`;

// How far along a row or column a search has to look: to its end, or to the last
// cell the sheet holds anything in — `MATCH(A1,B:B,0)` names a million rows.
export function searched(range: RefVal, ctx: EvalContext, across: boolean): number {
  const { r0, c0, r1, c1 } = range.rect;
  const last = ctx.lastCell?.(range.sheet);
  const end = across ? Math.min(c1, last?.col ?? c1) : Math.min(r1, last?.row ?? r1);
  return Math.max(0, end - (across ? c0 : r0) + 1);
}

/** The cells of one row or column, first to last. */
export interface List {
  readonly length: number;
  readonly at: (i: number) => Scalar;
}

// A row or a column to search, of a range or of an array.
export function listOf(v: FValue, ctx: EvalContext): List | { readonly v: FErr } {
  if (v.t === 'err') return { v: v.v };
  if (v.t === 'arr') {
    const { rows } = v;
    if (rows.length === 1) return { length: rows[0]!.length, at: (i) => rows[0]![i]! };
    if (rows[0]!.length !== 1) return { v: '#N/A' };
    return { length: rows.length, at: (i) => rows[i]![0]! };
  }
  const range = asRef(v);
  if (!range) return { v: '#N/A' };
  const { r0, c0, r1, c1 } = range.rect;
  if (r0 !== r1 && c0 !== c1) return { v: '#N/A' };
  const across = r0 === r1;
  const length = searched(range, ctx, across);
  if (length > MAX_SCAN) {
    ctx.unread?.(TOO_LONG);
    return { v: '#N/A' };
  }
  return {
    length,
    at: (i) => refGet(range.sheet, ctx, across ? r0 : r0 + i, across ? c0 + i : c0),
  };
}

// The first place that equals the target, a text taken as a pattern; −1 for none.
export function findEqual(length: number, at: (i: number) => Scalar, target: Scalar): number {
  const wanted = target.t === 'blank' ? num(0) : target;
  const pattern = wanted.t === 'str' ? wildcard(wanted.v) : undefined;
  for (let i = 0; i < length; i++) {
    const cell = at(i);
    if (pattern ? cell.t === 'str' && pattern.test(cell.v) : scalarEquals(cell, wanted)) return i;
  }
  return -1;
}

// The last place that is not greater than the target, in a list that ascends: by
// halves, as Excel looks, so that in one that does not the same cell is found.
// Cells of another kind are passed over. −1 where even the first is greater.
export function findSorted(length: number, at: (i: number) => Scalar, target: Scalar): number {
  const wanted = target.t === 'blank' ? num(0) : target;
  let low = 0;
  let high = length - 1;
  let best = -1;
  while (low <= high) {
    const middle = (low + high) >> 1;
    let i = middle;
    let cmp = cmpScalar(at(i), wanted);
    while (cmp === undefined && i < high) cmp = cmpScalar(at(++i), wanted);
    if (cmp === undefined) {
      high = middle - 1;
    } else if (cmp > 0) {
      high = middle - 1;
    } else {
      best = i;
      low = i + 1;
      if (cmp === 0) {
        while (low < length && cmpScalar(at(low), wanted) === 0) best = low++;
        return best;
      }
    }
  }
  return best;
}

/** A text matched against an Excel wildcard pattern. */
export interface Wildcard {
  /** Whether the whole text is one the pattern describes. */
  readonly test: (text: string) => boolean;
  /** Where in the text one begins, looked for from a place on; −1 for nowhere. */
  readonly find: (text: string, from: number) => number;
}

// Excel wildcard text criteria: `*` = any run, `?` = one char, `~` escapes the
// next wildcard. Case-insensitive, anchored to the whole string.
//
// Matched piece by piece rather than as one `^….*….*…$`: that expression
// backtracks through every way of placing its stars — the text's length to
// the power of how many there are — and a criteria of a few stars over one
// long cell did not come back. Between the stars the pattern is a run of fixed
// width, a `?` or a character being one code unit, so the first run must
// start the text, the last must end it, and each one between takes the
// earliest place after the one before, which leaves the most room for the
// rest. Each run is still an expression with the same flags, so what a letter
// matches is what it matched before.
export function wildcard(pattern: string): Wildcard {
  const pieces: Array<Array<string>> = [[]];
  for (let i = 0; i < pattern.length; i++) {
    const ch = pattern[i]!;
    const atoms = pieces[pieces.length - 1]!;
    if (
      ch === '~' &&
      (pattern[i + 1] === '*' || pattern[i + 1] === '?' || pattern[i + 1] === '~')
    ) {
      atoms.push(escapeRe(pattern[i + 1]!));
      i++;
    } else if (ch === '*') {
      pieces.push([]);
    } else {
      atoms.push(ch === '?' ? '.' : escapeRe(ch));
    }
  }
  const all = pieces.map(
    (atoms): WildcardPiece => ({
      at: new RegExp(atoms.join(''), 'isy'),
      search: new RegExp(atoms.join(''), 'gis'),
      width: atoms.length,
    }),
  );
  const fits = (piece: WildcardPiece, text: string, at: number): boolean => {
    piece.at.lastIndex = at;
    return piece.at.test(text);
  };
  const first = all[0]!;
  // The first run at its earliest place leaves the most room for the others.
  const find = (text: string, from: number): number => {
    let begin = -1;
    let at = from;
    for (const piece of all) {
      if (piece.width === 0) {
        if (begin < 0) begin = at;
        continue;
      }
      piece.search.lastIndex = at;
      const found = piece.search.exec(text);
      if (found === null) return -1;
      if (begin < 0) begin = found.index;
      at = found.index + piece.width;
    }
    return begin;
  };
  if (all.length === 1) {
    return { find, test: (text) => text.length === first.width && fits(first, text, 0) };
  }
  const last = all[all.length - 1]!;
  const between = all.slice(1, -1).filter((piece) => piece.width > 0);
  return {
    find,
    test(text) {
      const end = text.length - last.width;
      if (end < first.width || !fits(first, text, 0) || !fits(last, text, end)) return false;
      let at = first.width;
      for (const piece of between) {
        piece.search.lastIndex = at;
        const found = piece.search.exec(text);
        if (found === null || found.index + piece.width > end) return false;
        at = found.index + piece.width;
      }
      return true;
    },
  };
}

/** A piece of a wildcard pattern between two stars, and how many units it spans. */
interface WildcardPiece {
  readonly at: RegExp;
  readonly search: RegExp;
  readonly width: number;
}

function escapeRe(ch: string): string {
  return /[.*+?^${}()|[\]\\]/.test(ch) ? `\\${ch}` : ch;
}
