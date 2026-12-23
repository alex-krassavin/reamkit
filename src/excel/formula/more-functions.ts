// The second half of the function library: the functions of worksheets that rules
// of conditional formats hardly use. Subtotals; a number written out (TEXT, FIXED);
// lists (LOOKUP, XLOOKUP); references made of numbers and texts (OFFSET, INDIRECT,
// ADDRESS); the figures of a loan; working days; rounding by CEILING.MATH and its
// like. What a formula cannot do here it says to the context's `unread`.

import type { Ev, List, RefVal } from '@/excel/formula/arguments';
import type { Ast, CellRef } from '@/excel/formula/parser';
import type { EvalContext } from '@/excel/formula/context';
import type { FErr, FValue, Scalar } from '@/excel/formula/value';

import { applyNumberFormat, applyTextFormat, generalToWidth } from '@/core/number-format';
import {
  asRef,
  cmpScalar,
  findEqual,
  findSorted,
  gatherNumbers,
  listOf,
  numArg,
  refArg,
  textArg,
} from '@/excel/formula/arguments';
import { arrayOf } from '@/excel/formula/arrays';
import { serialToParts } from '@/excel/formula/dates';
import { MAX_COL, MAX_ROW, columnLetters, parse } from '@/excel/formula/parser';
import {
  arrEach,
  deref,
  err,
  num,
  numberOfText,
  refEach,
  str,
  toBool,
  toNumber,
} from '@/excel/formula/value';

/** Calls a function of the library by its name. */
type Call = (name: string, args: ReadonlyArray<Ast>) => FValue;

/**
 * Work out a function of this half.
 *
 * @param name The upper-cased function name.
 * @param args Its unevaluated arguments.
 * @param ev   Works an argument out.
 * @param ctx  The evaluation context.
 * @param call Calls another function of the library.
 * @returns The result; undefined for a function that is not here.
 */
export function moreFunction(
  name: string,
  args: ReadonlyArray<Ast>,
  ev: Ev,
  ctx: EvalContext,
  call: Call,
): FValue | undefined {
  switch (name) {
    case 'SUBTOTAL':
      return subtotal(args, ev, ctx, call);
    case 'TEXT':
      return textFn(args, ev, ctx);
    case 'FIXED':
      return fixed(args, ev, ctx);
    case 'HYPERLINK':
      if (args.length < 1 || args.length > 2) return err('#VALUE!');
      return deref(ev(args.at(-1)!), ctx);
    case 'LOOKUP':
      return lookup(args, ev, ctx);
    case 'XLOOKUP':
      return xlookup(args, ev, ctx);
    case 'TRANSPOSE':
      return transpose(args, ev, ctx);
    case 'OFFSET':
      return offset(args, ev, ctx);
    case 'INDIRECT':
      return indirect(args, ev, ctx);
    case 'ADDRESS':
      return address(args, ev, ctx);
    case 'PMT':
    case 'IPMT':
    case 'PPMT':
    case 'PV':
    case 'FV':
    case 'NPER':
      return loan(name, args, ev, ctx);
    case 'NPV':
      return netPresentValue(args, ev, ctx);
    case 'WORKDAY':
      return workday(args, ev, ctx);
    case 'NETWORKDAYS':
      return networkdays(args, ev, ctx);
    case 'DAYS360':
      return days360(args, ev, ctx);
    case 'DATEVALUE':
    case 'TIMEVALUE': {
      if (args.length !== 1) return err('#VALUE!');
      const text = textArg(args, ev, ctx, 0);
      if (typeof text !== 'string') return err(text.v);
      const n = /[-/.:]/.test(text) ? numberOfText(text, ctx) : undefined;
      if (n === undefined) return err('#VALUE!');
      return num(name === 'DATEVALUE' ? Math.floor(n) : n - Math.floor(n));
    }
    case 'CEILING.MATH':
      return stepped(args, ev, ctx, Math.ceil, 'math');
    case 'FLOOR.MATH':
      return stepped(args, ev, ctx, Math.floor, 'math');
    case 'CEILING.PRECISE':
    case 'ISO.CEILING':
      return stepped(args, ev, ctx, Math.ceil, 'precise');
    case 'FLOOR.PRECISE':
      return stepped(args, ev, ctx, Math.floor, 'precise');
    case 'ASINH':
      return ofOne(args, ev, ctx, Math.asinh);
    case 'ACOSH':
      return ofOne(args, ev, ctx, Math.acosh);
    case 'ATANH':
      return ofOne(args, ev, ctx, Math.atanh);
    default:
      return undefined;
  }
}

function ofOne(
  args: ReadonlyArray<Ast>,
  ev: Ev,
  ctx: EvalContext,
  f: (x: number) => number,
): FValue {
  if (args.length !== 1) return err('#VALUE!');
  const x = numArg(args, ev, ctx, 0);
  if (typeof x !== 'number') return err(x.e);
  const r = f(x);
  return Number.isFinite(r) ? num(r) : err('#NUM!');
}

/**
 * The arguments as numbers, those left out or omitted as their defaults.
 *
 * @returns The numbers, or the first error among the arguments.
 */
function numbers(
  args: ReadonlyArray<Ast>,
  ev: Ev,
  ctx: EvalContext,
  defaults: ReadonlyArray<number>,
): ReadonlyArray<number> | FErr {
  const out: Array<number> = [];
  for (let i = 0; i < Math.max(args.length, defaults.length); i++) {
    const arg = args[i];
    if (!arg || arg.k === 'missing') {
      out.push(defaults[i] ?? 0);
      continue;
    }
    const n = numArg(args, ev, ctx, i);
    if (typeof n !== 'number') return n.e;
    out.push(n);
  }
  return out;
}

// --- subtotals -------------------------------------------------------------

/** What SUBTOTAL makes of its cells, by its first argument. */
const SUBTOTALS = 'AVERAGE COUNT COUNTA MAX MIN PRODUCT STDEV STDEVP SUM VAR VARP'.split(' ');

// SUBTOTAL(1…11 or 101…111, range, …): the other subtotals in the range are passed
// over, and by 101…111 the rows that are hidden. The others pass over those a filter
// hides and take those hidden by hand; which it was the cells do not say.
function subtotal(args: ReadonlyArray<Ast>, ev: Ev, ctx: EvalContext, call: Call): FValue {
  if (args.length < 2) return err('#VALUE!');
  const { isSubtotal, isRowHidden } = ctx;
  if (!isSubtotal || !isRowHidden) return unread(ctx, 'the function SUBTOTAL');
  const code = numArg(args, ev, ctx, 0);
  if (typeof code !== 'number') return err(code.e);
  const which = Math.trunc(code);
  const visible = which > 100;
  const name = SUBTOTALS[(visible ? which - 100 : which) - 1];
  if (name === undefined) return err('#VALUE!');
  const values: Array<Scalar> = [];
  for (const arg of args.slice(1)) {
    const range = refArg(arg, ev, ctx);
    if ('v' in range) return err(range.v);
    refEach(range, ctx, (row, col, value) => {
      if (isSubtotal(range.sheet, row, col)) return;
      if (isRowHidden(range.sheet, row)) {
        if (visible) return;
        ctx.unread?.('a subtotal over hidden rows');
      }
      values.push(value);
    });
  }
  return call(name, [{ k: 'value', v: { t: 'arr', rows: [values] } }]);
}

function unread(ctx: EvalContext, what: string): FValue {
  ctx.unread?.(what);
  return err('#VALUE!');
}

// --- a number written out --------------------------------------------------

const GIVEN = 164; // the first number of a format of one's own (§18.8.30)

/**
 * A section of a number format whose digits are written as Excel writes them, its
 * literals taken out for a `'`: digits with a decimal point and an exponent of
 * zeros, a fraction of its own, or digits apart (`000-00-0000`). In what is odder,
 * an exponent cut by a literal or a fraction after one, Excel has its own ways.
 */
const PLAIN_SECTION =
  /^[^0#?/]*(?:[0#?][0#?,]*(?:\.[0#?,]*)?|[0#?,]*0(?:\.[0#?]*)?E[-+]0+|(?:[#0]+ +)?[#?0]+\/[#?0-9]+|[0#?]+(?:[-() ']+[0#?]+)+)?[^0#?/E]*$/i;

// TEXT(value, format). The letters of a format are those of the language Excel ran
// in: `TT.MM.JJJJ` is a date in German, and nothing says which it was.
function textFn(args: ReadonlyArray<Ast>, ev: Ev, ctx: EvalContext): FValue {
  if (args.length !== 2) return err('#VALUE!');
  const value = deref(ev(args[0]!), ctx);
  const code = textArg(args, ev, ctx, 1);
  if (typeof code !== 'string') return err(code.v);
  if (value.t === 'err') return value;
  const formats = new Map([[GIVEN, code]]);
  if (value.t === 'bool') return str(applyTextFormat(value.v ? 'TRUE' : 'FALSE', GIVEN, formats));
  const bare = code.replace(/"[^"]*"|\\.|_.|\*./g, "'").replace(/\[[^\]]*\]/g, '');
  const elapsed = [...code.matchAll(/\[(h+|m+|s+)\]/gi)].map((m) => m[1]!);
  const time = elapsed.join('') + bare.replace(/am\/pm|a\/p/gi, '');
  if (/[^\P{L}ymdhsebgn]/iu.test(time.replace(/general/gi, ''))) {
    return unread(ctx, 'a number format in the letters of another language');
  }
  const n = value.t === 'str' ? numberOfText(value.v, ctx) : value.t === 'num' ? value.v : 0;
  if (n === undefined) {
    return str(value.t === 'str' ? applyTextFormat(value.v, GIVEN, formats) : '');
  }
  if (/^\s*general\s*$/i.test(code)) {
    return str(generalToWidth(String(n), () => true));
  }
  if (/[ymdhsg]/i.test(time)) {
    // Hours that go on past the day come first and once, or Excel counts in its own way.
    const first = /[ymdhs[]/i.exec(code.replace(/"[^"]*"|\\.|\[[^\]hms]*\]/gi, ''))?.[0];
    const [unit] = elapsed;
    if (
      unit !== undefined &&
      (first !== '[' || bare.toLowerCase().includes(unit[0]!.toLowerCase()))
    ) {
      return unread(ctx, `the number format ${code}`);
    }
    if (n >= 0) return str(applyNumberFormat(String(n), GIVEN, formats, ctx.date1904));
    // Before the first day only the workbooks that count from 1904 have a time.
    if (!ctx.date1904) return unread(ctx, 'a time before the first day, written out');
    return str(`-${applyNumberFormat(String(-n), GIVEN, formats, true)}`);
  }
  const conditional = n < 0 && /\[[<>=]/.test(code);
  if (conditional || !bare.split(';').every((section) => PLAIN_SECTION.test(section))) {
    return unread(ctx, `the number format ${code}`);
  }
  return str(code === '' ? '' : applyNumberFormat(String(n), GIVEN, formats));
}

function fixed(args: ReadonlyArray<Ast>, ev: Ev, ctx: EvalContext): FValue {
  if (args.length < 1 || args.length > 3) return err('#VALUE!');
  const given = numbers(args.slice(0, 2), ev, ctx, [0, 2]);
  if (typeof given === 'string') return err(given);
  const plain = args.length === 3 ? toBool(ev(args[2]!), ctx) : false;
  if (typeof plain === 'string') return err(plain);
  const places = Math.trunc(given[1]!);
  if (places > 127) return err('#VALUE!');
  const rounded = places < 0 ? Math.round(given[0]! * 10 ** places) / 10 ** places : given[0]!;
  const code = `${plain ? '0' : '#,##0'}${places > 0 ? `.${'0'.repeat(places)}` : ''}`;
  return str(applyNumberFormat(String(rounded), GIVEN, new Map([[GIVEN, code]])));
}

// --- lists -----------------------------------------------------------------

// LOOKUP(value, list, [results]): the last that is not greater. A list of more than
// one row and column is searched along its longer side, its last row or column has
// the results.
function lookup(args: ReadonlyArray<Ast>, ev: Ev, ctx: EvalContext): FValue {
  if (args.length < 2 || args.length > 3) return err('#VALUE!');
  const target = deref(ev(args[0]!), ctx);
  if (target.t === 'err') return target;
  const given = ev(args[1]!, true);
  const list = listOf(given, ctx);
  if (args.length === 3 || !('v' in list)) {
    if ('v' in list) return err(list.v);
    const results = args.length === 3 ? listOf(ev(args[2]!, true), ctx) : list;
    if ('v' in results) return err(results.v);
    const found = findSorted(list.length, list.at, target);
    return found < 0 ? err('#N/A') : results.at(found);
  }
  const array = arrayOf(given, ctx);
  if (array.t !== 'arr') return err(list.v);
  const { rows } = array;
  const width = rows[0]!.length;
  const across = width > rows.length;
  const at = (i: number): Scalar => (across ? rows[0]![i]! : rows[i]![0]!);
  const found = findSorted(across ? width : rows.length, at, target);
  if (found < 0) return err('#N/A');
  return across ? rows.at(-1)![found]! : rows[found]![width - 1]!;
}

// XLOOKUP(value, list, results, [none], [match], [order]).
function xlookup(args: ReadonlyArray<Ast>, ev: Ev, ctx: EvalContext): FValue {
  if (args.length < 3 || args.length > 6) return err('#VALUE!');
  const target = deref(ev(args[0]!), ctx);
  if (target.t === 'err') return target;
  const list = listOf(ev(args[1]!, true), ctx);
  if ('v' in list) return err(list.v);
  const results = refArg(args[2]!, ev, ctx);
  if ('v' in results) return err(results.v);
  const modes = numbers(args.slice(4), ev, ctx, [0, 1]);
  if (typeof modes === 'string') return err(modes);
  const [match, order] = modes as [number, number];
  if (![-1, 0, 1, 2].includes(match) || ![-2, -1, 1, 2].includes(order)) return err('#VALUE!');
  // A search by halves of a list out of order finds what its steps happen on.
  if (Math.abs(order) === 2 && !isSorted(list, order < 0)) {
    return unread(ctx, 'a search by halves of a list that is not sorted');
  }
  const back = order === -1;
  const found = matched(list, target, match, back);
  if (found < 0) {
    return args[3] === undefined || args[3].k === 'missing' ? err('#N/A') : ev(args[3]);
  }
  const { r0, c0, r1, c1 } = results.rect;
  const looked = asRef(ev(args[1]!));
  const across = looked
    ? looked.rect.r0 === looked.rect.r1 && looked.rect.c0 !== looked.rect.c1
    : false;
  const rect = across
    ? { r0, r1, c0: c0 + found, c1: c0 + found }
    : { r0: r0 + found, r1: r0 + found, c0, c1 };
  return { t: 'ref', ...(results.sheet !== undefined ? { sheet: results.sheet } : {}), rect };
}

function isSorted(list: List, down: boolean): boolean {
  for (let i = 1; i < list.length; i++) {
    const cmp = cmpScalar(list.at(i - 1), list.at(i));
    if (cmp === undefined || (down ? cmp < 0 : cmp > 0)) return false;
  }
  return true;
}

// The place of a value in a list: of its equal, else, for −1 and 1, of the next
// smaller or greater one; for 2 a text is a pattern.
function matched(list: List, target: Scalar, match: number, back: boolean): number {
  const at = back ? (i: number): Scalar => list.at(list.length - 1 - i) : list.at;
  const place = (i: number): number => (back && i >= 0 ? list.length - 1 - i : i);
  if (match === 2) return place(findEqual(list.length, at, target));
  let best = -1;
  for (let i = 0; i < list.length; i++) {
    const cmp = cmpScalar(at(i), target);
    if (cmp === 0) return place(i);
    if (cmp === undefined || match === 0 || cmp < 0 !== match < 0) continue;
    const nearer = best < 0 ? undefined : cmpScalar(at(i), at(best));
    if (nearer === undefined || nearer < 0 !== match < 0) best = i;
  }
  return place(best);
}

function transpose(args: ReadonlyArray<Ast>, ev: Ev, ctx: EvalContext): FValue {
  if (args.length !== 1) return err('#VALUE!');
  const v = arrayOf(ev(args[0]!, true), ctx);
  if (v.t !== 'arr') return v;
  return { t: 'arr', rows: v.rows[0]!.map((_, c) => v.rows.map((row) => row[c]!)) };
}

// --- references ------------------------------------------------------------

function offset(args: ReadonlyArray<Ast>, ev: Ev, ctx: EvalContext): FValue {
  if (args.length < 3 || args.length > 5) return err('#VALUE!');
  const from = refArg(args[0]!, ev, ctx);
  if ('v' in from) return err(from.v);
  const { rect } = from;
  const given = numbers(args.slice(1), ev, ctx, [
    0,
    0,
    rect.r1 - rect.r0 + 1,
    rect.c1 - rect.c0 + 1,
  ]);
  if (typeof given === 'string') return err(given);
  const [down, right, height, width] = given.map(Math.trunc) as [number, number, number, number];
  if (height === 0 || width === 0) return err('#REF!');
  const row = rect.r0 + down;
  const col = rect.c0 + right;
  // A height below 0 counts upwards from the cell.
  const r0 = Math.min(row, row + height + 1);
  const c0 = Math.min(col, col + width + 1);
  const r1 = Math.max(row, row + height - 1);
  const c1 = Math.max(col, col + width - 1);
  if (r0 < 0 || c0 < 0 || r1 > MAX_ROW || c1 > MAX_COL) return err('#REF!');
  return {
    t: 'ref',
    ...(from.sheet !== undefined ? { sheet: from.sheet } : {}),
    rect: {
      r0: height < 0 ? r0 : row,
      c0: width < 0 ? c0 : col,
      r1: height < 0 ? row : r1,
      c1: width < 0 ? col : c1,
    },
  };
}

// INDIRECT(text): the reference the text spells. What it names is what is meant
// wherever the formula stands, so nothing of it moves along.
function indirect(args: ReadonlyArray<Ast>, ev: Ev, ctx: EvalContext): FValue {
  if (args.length < 1 || args.length > 2) return err('#VALUE!');
  const text = textArg(args, ev, ctx, 0);
  if (typeof text !== 'string') return err(text.v);
  if (args.length === 2) {
    const letters = toBool(ev(args[1]!), ctx);
    if (typeof letters === 'string') return err(letters);
    if (!letters) return unread(ctx, 'INDIRECT of a reference written R1C1');
  }
  let ast: Ast;
  try {
    ast = parse(text);
  } catch {
    return err('#REF!');
  }
  switch (ast.k) {
    case 'cell':
      return ev({ ...ast, ref: fixedRef(ast.ref) });
    case 'range':
      return ev({ ...ast, a: fixedRef(ast.a), b: fixedRef(ast.b) });
    case 'name':
    case 'sref': {
      const v = ev(ast);
      return v.t === 'ref' ? v : err('#REF!');
    }
    default:
      return err('#REF!');
  }
}

function fixedRef(ref: CellRef): CellRef {
  return { col: { ...ref.col, abs: true }, row: { ...ref.row, abs: true } };
}

// ADDRESS(row, column, [which is fixed], [A1], [sheet]).
function address(args: ReadonlyArray<Ast>, ev: Ev, ctx: EvalContext): FValue {
  if (args.length < 2 || args.length > 5) return err('#VALUE!');
  const given = numbers(args.slice(0, 4), ev, ctx, [0, 0, 1, 1]);
  if (typeof given === 'string') return err(given);
  const [row, column, fixedAxes, letters] = given.map(Math.trunc) as [
    number,
    number,
    number,
    number,
  ];
  if (row < 1 || row > MAX_ROW + 1 || column < 1 || column > MAX_COL + 1) return err('#VALUE!');
  if (fixedAxes < 1 || fixedAxes > 4) return err('#VALUE!');
  const rowFixed = fixedAxes <= 2;
  const columnFixed = fixedAxes === 1 || fixedAxes === 3;
  const cell = letters
    ? `${columnFixed ? '$' : ''}${columnLetters(column - 1)}${rowFixed ? '$' : ''}${row}`
    : `R${rowFixed ? row : `[${row}]`}C${columnFixed ? column : `[${column}]`}`;
  if (args.length < 5) return str(cell);
  const sheet = textArg(args, ev, ctx, 4);
  if (typeof sheet !== 'string') return err(sheet.v);
  const quoted = /^[\p{L}_[][\p{L}\p{N}_.[\]]*$/u.test(sheet)
    ? sheet
    : `'${sheet.replaceAll("'", "''")}'`;
  return str(`${quoted}!${cell}`);
}

// --- loans -----------------------------------------------------------------

/** What is left after some periods of payments, in the sign Excel has for it. */
function futureValue(
  rate: number,
  periods: number,
  payment: number,
  now: number,
  early: number,
): number {
  if (rate === 0) return -(now + payment * periods);
  const growth = (1 + rate) ** periods;
  return -(now * growth + (payment * (1 + rate * early) * (growth - 1)) / rate);
}

function paymentOf(
  rate: number,
  periods: number,
  now: number,
  then: number,
  early: number,
): number {
  if (rate === 0) return -(now + then) / periods;
  const growth = (1 + rate) ** periods;
  return (-(now * growth + then) * rate) / ((1 + rate * early) * (growth - 1));
}

function loan(
  name: 'PMT' | 'IPMT' | 'PPMT' | 'PV' | 'FV' | 'NPER',
  args: ReadonlyArray<Ast>,
  ev: Ev,
  ctx: EvalContext,
): FValue {
  const parts = name === 'IPMT' || name === 'PPMT';
  if (args.length < (parts ? 4 : 3) || args.length > (parts ? 6 : 5)) return err('#VALUE!');
  const given = numbers(args, ev, ctx, parts ? [0, 0, 0, 0, 0, 0] : [0, 0, 0, 0, 0]);
  if (typeof given === 'string') return err(given);
  const early = given.at(-1) === 0 ? 0 : 1;
  const [rate] = given as [number];
  const result = (n: number): FValue => (Number.isFinite(n) ? num(n) : err('#NUM!'));
  if (parts) {
    const [, period, periods, now, then] = given as [number, number, number, number, number];
    if (period < 1 || period > periods) return err('#NUM!');
    const payment = paymentOf(rate, periods, now, then, early);
    // The interest is on what was left at the period's beginning; paid early, the
    // first payment has none.
    const interest =
      early === 0
        ? futureValue(rate, period - 1, payment, now, 0) * rate
        : period === 1
          ? 0
          : (futureValue(rate, period - 2, payment, now, 1) - payment) * rate;
    return result(name === 'IPMT' ? interest : payment - interest);
  }
  const [, second, third, fourth] = given as [number, number, number, number];
  switch (name) {
    case 'PMT':
      return second === 0 ? err('#NUM!') : result(paymentOf(rate, second, third, fourth, early));
    case 'FV':
      return result(futureValue(rate, second, third, fourth, early));
    case 'PV': {
      if (rate === 0) return result(-(fourth + third * second));
      const growth = (1 + rate) ** second;
      return result(-(fourth + (third * (1 + rate * early) * (growth - 1)) / rate) / growth);
    }
    default: {
      if (rate === 0) return second === 0 ? err('#NUM!') : result(-(third + fourth) / second);
      const paid = second * (1 + rate * early);
      return result(Math.log((paid - fourth * rate) / (paid + third * rate)) / Math.log(1 + rate));
    }
  }
}

function netPresentValue(args: ReadonlyArray<Ast>, ev: Ev, ctx: EvalContext): FValue {
  if (args.length < 2) return err('#VALUE!');
  const rate = numArg(args, ev, ctx, 0);
  if (typeof rate !== 'number') return err(rate.e);
  let total = 0;
  let period = 0;
  for (const arg of args.slice(1)) {
    // The order counts, which a range alone does not promise.
    const v = arrayOf(ev(arg), ctx);
    const flows = gatherNumbers([{ k: 'value', v }], (a) => (a.k === 'value' ? a.v : ev(a)), ctx);
    if (!Array.isArray(flows)) return err(flows);
    for (const flow of flows) total += flow / (1 + rate) ** ++period;
  }
  return Number.isFinite(total) ? num(total) : err('#DIV/0!');
}

// --- days ------------------------------------------------------------------

/** How many working days are counted one by one: two lifetimes. */
const MAX_WORKDAYS = 40_000;

function holidays(arg: Ast | undefined, ev: Ev, ctx: EvalContext): ReadonlySet<number> | FErr {
  if (!arg || arg.k === 'missing') return new Set();
  const days = gatherNumbers([arg], ev, ctx);
  return Array.isArray(days) ? new Set(days.map(Math.floor)) : days;
}

function isWorkday(serial: number, free: ReadonlySet<number>, ctx: EvalContext): boolean {
  const { dow } = serialToParts(serial, ctx.date1904);
  return dow !== 0 && dow !== 6 && !free.has(serial);
}

function workday(args: ReadonlyArray<Ast>, ev: Ev, ctx: EvalContext): FValue {
  if (args.length < 2 || args.length > 3) return err('#VALUE!');
  const given = numbers(args.slice(0, 2), ev, ctx, []);
  if (typeof given === 'string') return err(given);
  const free = holidays(args[2], ev, ctx);
  if (typeof free === 'string') return err(free);
  const [start, days] = given.map(Math.trunc) as [number, number];
  if (Math.abs(days) > MAX_WORKDAYS) return unread(ctx, 'a day too many working days away');
  const step = days < 0 ? -1 : 1;
  let day = start;
  for (let left = Math.abs(days); left > 0; ) {
    day += step;
    if (day < 0) return err('#NUM!');
    if (isWorkday(day, free, ctx)) left--;
  }
  return num(day);
}

function networkdays(args: ReadonlyArray<Ast>, ev: Ev, ctx: EvalContext): FValue {
  if (args.length < 2 || args.length > 3) return err('#VALUE!');
  const given = numbers(args.slice(0, 2), ev, ctx, []);
  if (typeof given === 'string') return err(given);
  const free = holidays(args[2], ev, ctx);
  if (typeof free === 'string') return err(free);
  const [from, to] = given.map(Math.floor) as [number, number];
  if (Math.min(from, to) < 0) return err('#NUM!');
  if (Math.abs(to - from) > MAX_WORKDAYS) return unread(ctx, 'too many working days to count');
  let count = 0;
  for (let day = Math.min(from, to); day <= Math.max(from, to); day++) {
    if (isWorkday(day, free, ctx)) count++;
  }
  return num(to < from ? -count : count);
}

// DAYS360(start, end, [European]): a year of twelve months of thirty days.
function days360(args: ReadonlyArray<Ast>, ev: Ev, ctx: EvalContext): FValue {
  if (args.length < 2 || args.length > 3) return err('#VALUE!');
  const given = numbers(args.slice(0, 2), ev, ctx, []);
  if (typeof given === 'string') return err(given);
  const european = args.length === 3 ? toBool(ev(args[2]!), ctx) : false;
  if (typeof european === 'string') return err(european);
  if (given.some((serial) => serial < 0)) return err('#NUM!');
  const [from, to] = given.map((serial) => serialToParts(serial, ctx.date1904));
  let { day: first } = from!;
  let { day: last } = to!;
  if (european) {
    first = Math.min(first, 30);
    last = Math.min(last, 30);
  } else {
    // The last of February is a 30th to begin with, and a 31st at the end only after one.
    const next = serialToParts(Math.floor(given[0]!) + 1, ctx.date1904);
    if (first === 31 || (from!.month === 2 && next.month === 3)) first = 30;
    if (last === 31 && first >= 30) last = 30;
  }
  return num((to!.year - from!.year) * 360 + (to!.month - from!.month) * 30 + (last - first));
}

// --- rounding --------------------------------------------------------------

// CEILING.MATH(number, [significance], [mode]) and its like: the sign of the
// significance says nothing. Up and down are those of the number line, but for a
// mode with a number below 0, where they are away from 0 and towards it.
function stepped(
  args: ReadonlyArray<Ast>,
  ev: Ev,
  ctx: EvalContext,
  round: (x: number) => number,
  kind: 'math' | 'precise',
): FValue {
  if (args.length < 1 || args.length > (kind === 'math' ? 3 : 2)) return err('#VALUE!');
  const given = numbers(args, ev, ctx, [0, 1, 0]);
  if (typeof given === 'string') return err(given);
  const [x, significance, mode] = given as [number, number, number];
  const step = Math.abs(significance);
  if (step === 0) return num(0);
  const mirrored = kind === 'math' && mode !== 0 && x < 0;
  const q = (mirrored ? -x : x) / step;
  const whole = Math.abs(q - Math.round(q)) < 1e-9 ? Math.round(q) : round(q);
  return num((mirrored ? -whole : whole) * step);
}
