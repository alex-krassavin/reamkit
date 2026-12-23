// Formula function library (E-SHEET W9) — a deterministic subset of the Excel
// function set broad enough for what conditional-format expressions actually use:
//   logic / info: AND/OR/NOT/IF/IFERROR/IFNA/IFS/SWITCH/XOR/NA + IS* (incl.
//     ISEVEN/ISODD/ISNONTEXT/ISREF);
//   math: ABS/SIGN/SQRT/INT/MOD/POWER/ROUND…/TRUNC/PRODUCT/QUOTIENT/GCD/LCM/
//     MROUND/EVEN/ODD/CEILING/FLOOR + the aggregates SUM/AVERAGE/MIN/MAX/MEDIAN/
//     LARGE/SMALL/COUNT/COUNTA/COUNTBLANK/SUMPRODUCT;
//   range predicates: COUNTIF/SUMIF/AVERAGEIF + the multi-criteria COUNTIFS/
//     SUMIFS/AVERAGEIFS;
//   text: LEN/LEFT/RIGHT/MID/LOWER/UPPER/TRIM/PROPER/CONCATENATE/CONCAT/TEXTJOIN/
//     SUBSTITUTE/REPLACE/REPT/EXACT/SEARCH/FIND/CHAR/CODE/CLEAN/T/VALUE;
//   lookup: CHOOSE/MATCH/INDEX/VLOOKUP/HLOOKUP;
//   date / time: TODAY/NOW/YEAR/MONTH/DAY/WEEKDAY/DATE/EDATE/EOMONTH/DAYS/HOUR/
//     MINUTE/SECOND/TIME/WEEKNUM/ISOWEEKNUM — the clock-relative ones read the
//     injected reference day.
// Wave 4 broadens this toward the full surface a CF predicate can reach: the trig /
// exponential family (PI/EXP/LN/LOG/LOG10/SIN…/ASIN…/SINH…/DEGREES/RADIANS/SQRTPI/
// FACT/COMBIN/PERMUT/SUMSQ), the statistics (STDEV(P)/VAR(P) + .S/.P aliases, AVEDEV/
// DEVSQ/GEOMEAN/HARMEAN, AVERAGEA/MAXA/MINA, MODE/RANK + aliases, PERCENTILE/QUARTILE),
// the position functions (ROW/COLUMN — with or without a reference —, ROWS/COLUMNS),
// the info functions (TYPE/ERROR.TYPE), and UNICHAR/UNICODE.
// An unknown function (or a misused one) returns #NAME?/#VALUE! so the rule simply
// does not apply — Ream never guesses and never misrenders. Where an exact Excel
// semantic is ambiguous (e.g. CEILING with mixed-sign significance) the engine
// errs to #NUM! rather than risk a wrong truth value.

import type { Ast } from '@/excel/formula/parser';
import type { EvalContext } from '@/excel/formula/context';
import type { Shift } from '@/excel/formula/eval';
import type { FErr, FValue, Rect, Scalar } from '@/excel/formula/value';

import { arrayOf, lifted } from '@/excel/formula/arrays';
import { serialFromYmd, serialToParts } from '@/excel/formula/dates';
import {
  BLANK,
  arrEach,
  bool,
  deref,
  err,
  isErr,
  num,
  numberOfText,
  raised,
  refEach,
  refGet,
  str,
  toBool,
  toNumber,
  toText,
} from '@/excel/formula/value';

/** Works an argument out; `whole` where the function takes ranges cell by cell. */
type Ev = (a: Ast, whole?: true) => FValue;

/**
 * Dispatch a built-in formula function by name, evaluating its arguments through
 * `ev`. An unknown or misused function returns `#NAME?`/`#VALUE!` so the calling
 * conditional-format rule simply does not apply — Ream never guesses.
 *
 * @param name  The upper-cased function name (e.g. `SUM`, `VLOOKUP`).
 * @param args  The unevaluated argument expressions.
 * @param ev    Evaluator for one argument (closes over the context + shift).
 * @param ctx   The evaluation context (grid access, defined names, date system).
 * @param shift The per-cell shift (used by no-arg `ROW`/`COLUMN`).
 * @returns The function's result value.
 */
export function callFn(
  name: string,
  args: ReadonlyArray<Ast>,
  ev: Ev,
  ctx: EvalContext,
  shift: Shift,
): FValue {
  switch (name) {
    // --- logic ---------------------------------------------------------------
    case 'TRUE':
      return bool(true);
    case 'FALSE':
      return bool(false);
    case 'NOT': {
      if (args.length !== 1) return err('#VALUE!');
      const b = toBool(ev(args[0]!), ctx);
      return typeof b === 'string' ? err(b) : bool(!b);
    }
    case 'AND':
    case 'OR':
      return andOr(name, args, ev, ctx);
    case 'IF': {
      if (args.length < 2 || args.length > 3) return err('#VALUE!');
      const c = toBool(ev(args[0]!), ctx);
      if (typeof c === 'string') return err(c);
      if (c) return ev(args[1]!);
      return args.length === 3 ? ev(args[2]!) : bool(false);
    }
    case 'IFERROR': {
      if (args.length !== 2) return err('#VALUE!');
      const v = ev(args[0]!);
      return isErr(deref(v, ctx)) ? ev(args[1]!) : v;
    }
    case 'ISBLANK':
      return is1(args, ev, ctx, (s) => s.t === 'blank');
    case 'ISNUMBER':
      return is1(args, ev, ctx, (s) => s.t === 'num');
    case 'ISTEXT':
      return is1(args, ev, ctx, (s) => s.t === 'str');
    case 'ISLOGICAL':
      return is1(args, ev, ctx, (s) => s.t === 'bool');
    case 'ISERROR':
      return is1(args, ev, ctx, (s) => s.t === 'err');
    case 'ISERR':
      return is1(args, ev, ctx, (s) => s.t === 'err' && s.v !== '#N/A');
    case 'ISNA':
      return is1(args, ev, ctx, (s) => s.t === 'err' && s.v === '#N/A');
    case 'N': {
      if (args.length !== 1) return err('#VALUE!');
      const s = deref(ev(args[0]!), ctx);
      if (s.t === 'num') return s;
      if (s.t === 'bool') return num(s.v ? 1 : 0);
      if (s.t === 'err') return s;
      return num(0);
    }

    // --- math ----------------------------------------------------------------
    case 'ABS':
      return math1(args, ev, ctx, Math.abs);
    case 'SIGN':
      return math1(args, ev, ctx, Math.sign);
    case 'SQRT':
      return math1(args, ev, ctx, (x) => (x < 0 ? NaN : Math.sqrt(x)));
    case 'INT':
      return math1(args, ev, ctx, Math.floor);
    case 'MOD':
      return mod(args, ev, ctx);
    case 'POWER':
      return power(args, ev, ctx);
    case 'ROUND':
      return roundFn(args, ev, ctx, 'round');
    case 'ROUNDUP':
      return roundFn(args, ev, ctx, 'up');
    case 'ROUNDDOWN':
    case 'TRUNC':
      return roundFn(args, ev, ctx, 'down');
    case 'SUM':
      return aggregate(args, ev, ctx, (ns) => ns.reduce((a, b) => a + b, 0));
    case 'AVERAGE':
      return aggregate(
        args,
        ev,
        ctx,
        (ns) => (ns.length ? ns.reduce((a, b) => a + b, 0) / ns.length : NaN),
        true,
      );
    case 'MIN':
      return aggregate(args, ev, ctx, (ns) => (ns.length ? Math.min(...ns) : 0));
    case 'MAX':
      return aggregate(args, ev, ctx, (ns) => (ns.length ? Math.max(...ns) : 0));
    case 'COUNT':
      return countFn(args, ev, ctx, false);
    case 'COUNTA':
      return countFn(args, ev, ctx, true);
    case 'COUNTIF':
      return ifFn(args, ev, ctx, shift, 'count');
    case 'SUMIF':
      return ifFn(args, ev, ctx, shift, 'sum');

    // --- text ----------------------------------------------------------------
    case 'LEN': {
      const t = textArg(args, ev, ctx, 0);
      return typeof t === 'string' ? num(t.length) : err(t.v);
    }
    case 'LEFT':
      return leftRight(args, ev, ctx, true);
    case 'RIGHT':
      return leftRight(args, ev, ctx, false);
    case 'MID':
      return mid(args, ev, ctx);
    case 'LOWER':
      return text1(args, ev, ctx, (s) => s.toLowerCase());
    case 'UPPER':
      return text1(args, ev, ctx, (s) => s.toUpperCase());
    case 'TRIM':
      return text1(args, ev, ctx, (s) =>
        s
          .split(' ')
          .filter((word) => word !== '')
          .join(' '),
      );
    case 'CONCATENATE':
      return concat(args, ev, ctx);
    case 'EXACT':
      return exact(args, ev, ctx);
    case 'SEARCH':
      return findSearch(args, ev, ctx, false);
    case 'FIND':
      return findSearch(args, ev, ctx, true);
    case 'VALUE': {
      const t = textArg(args, ev, ctx, 0);
      if (typeof t !== 'string') return err(t.v);
      const n = numberOfText(t, ctx);
      return n !== undefined ? num(n) : err('#VALUE!');
    }

    // --- date ----------------------------------------------------------------
    case 'TODAY':
    case 'NOW':
      // NOW carries no time-of-day here (we keep the integer day) so the engine
      // stays deterministic; both read the injected reference serial.
      if (ctx.nowSerial !== undefined) return num(ctx.nowSerial);
      ctx.unread?.(`${name}() without a date set as \`now\``);
      return err('#VALUE!');
    case 'YEAR':
      return datePart(args, ev, ctx, (p) => p.year);
    case 'MONTH':
      return datePart(args, ev, ctx, (p) => p.month);
    case 'DAY':
      return datePart(args, ev, ctx, (p) => p.day);
    case 'WEEKDAY':
      return weekday(args, ev, ctx);
    case 'DATE':
      return dateFn(args, ev, ctx);
    case 'EDATE':
      return edate(args, ev, ctx, false);
    case 'EOMONTH':
      return edate(args, ev, ctx, true);
    case 'DAYS':
      return daysFn(args, ev, ctx);
    case 'HOUR':
      return timePart(args, ev, ctx, 'h');
    case 'MINUTE':
      return timePart(args, ev, ctx, 'm');
    case 'SECOND':
      return timePart(args, ev, ctx, 's');
    case 'TIME':
      return timeFn(args, ev, ctx);
    case 'WEEKNUM':
      return weekNum(args, ev, ctx, false);
    case 'ISOWEEKNUM':
      return weekNum(args, ev, ctx, true);

    // --- extended logic / information ---------------------------------------
    case 'ISNONTEXT':
      return is1(args, ev, ctx, (s) => s.t !== 'str');
    case 'ISREF':
      return args.length === 1 ? bool(ev(args[0]!).t === 'ref') : err('#VALUE!');
    case 'ISEVEN':
      return isParity(args, ev, ctx, true);
    case 'ISODD':
      return isParity(args, ev, ctx, false);
    case 'NA':
      return err('#N/A');
    case 'IFNA': {
      if (args.length !== 2) return err('#VALUE!');
      const v = ev(args[0]!);
      const d = deref(v, ctx);
      return d.t === 'err' && d.v === '#N/A' ? ev(args[1]!) : v;
    }
    case 'XOR':
      return xorFn(args, ev, ctx);
    case 'IFS':
      return ifsFn(args, ev, ctx);
    case 'SWITCH':
      return switchFn(args, ev, ctx);

    // --- extended math ------------------------------------------------------
    case 'PRODUCT':
      return aggregate(args, ev, ctx, (ns) => (ns.length ? ns.reduce((a, b) => a * b, 1) : 0));
    case 'MEDIAN':
      return medianFn(args, ev, ctx);
    case 'LARGE':
      return largeSmall(args, ev, ctx, true);
    case 'SMALL':
      return largeSmall(args, ev, ctx, false);
    case 'QUOTIENT':
      return quotient(args, ev, ctx);
    case 'CEILING':
      return ceilingFloor(args, ev, ctx, 'ceil');
    case 'FLOOR':
      return ceilingFloor(args, ev, ctx, 'floor');
    case 'MROUND':
      return mround(args, ev, ctx);
    case 'EVEN':
      return evenOdd(args, ev, ctx, true);
    case 'ODD':
      return evenOdd(args, ev, ctx, false);
    case 'GCD':
      return gcdLcm(args, ev, ctx, 'gcd');
    case 'LCM':
      return gcdLcm(args, ev, ctx, 'lcm');
    case 'SUMPRODUCT':
      return sumProduct(args, ev, ctx);
    case 'COUNTBLANK':
      return countBlank(args, ev, ctx);
    case 'COUNTIFS':
      return ifsOverRanges(args, ev, ctx, shift, 'count');
    case 'SUMIFS':
      return ifsOverRanges(args, ev, ctx, shift, 'sum');
    case 'AVERAGEIFS':
      return ifsOverRanges(args, ev, ctx, shift, 'avg');
    case 'AVERAGEIF':
      return ifFn(args, ev, ctx, shift, 'avg');

    // --- extended text ------------------------------------------------------
    case 'CONCAT':
      return concatFlatten(args, ev, ctx);
    case 'TEXTJOIN':
      return textJoin(args, ev, ctx);
    case 'SUBSTITUTE':
      return substitute(args, ev, ctx);
    case 'REPLACE':
      return replaceFn(args, ev, ctx);
    case 'REPT':
      return rept(args, ev, ctx);
    case 'PROPER':
      return text1(args, ev, ctx, properCase);
    case 'CHAR':
      return charFn(args, ev, ctx);
    case 'CODE':
      return codeFn(args, ev, ctx);
    case 'CLEAN':
      return text1(args, ev, ctx, stripControl);
    case 'T':
      return tFn(args, ev, ctx);

    // --- lookup -------------------------------------------------------------
    case 'CHOOSE':
      return chooseFn(args, ev, ctx);
    case 'MATCH':
      return matchFn(args, ev, ctx);
    case 'INDEX':
      return indexFn(args, ev, ctx);
    case 'VLOOKUP':
      return lookupFn(args, ev, ctx, 'v');
    case 'HLOOKUP':
      return lookupFn(args, ev, ctx, 'h');

    // --- trig / exponential / extended math (Wave 4) ------------------------
    case 'PI':
      return args.length === 0 ? num(Math.PI) : err('#VALUE!');
    case 'EXP':
      return math1(args, ev, ctx, Math.exp);
    case 'LN':
      return math1(args, ev, ctx, (x) => (x <= 0 ? NaN : Math.log(x)));
    case 'LOG10':
      return math1(args, ev, ctx, (x) => (x <= 0 ? NaN : Math.log10(x)));
    case 'LOG':
      return logFn(args, ev, ctx);
    case 'SIN':
      return math1(args, ev, ctx, Math.sin);
    case 'COS':
      return math1(args, ev, ctx, Math.cos);
    case 'TAN':
      return math1(args, ev, ctx, Math.tan);
    case 'ASIN':
      return math1(args, ev, ctx, (x) => (Math.abs(x) > 1 ? NaN : Math.asin(x)));
    case 'ACOS':
      return math1(args, ev, ctx, (x) => (Math.abs(x) > 1 ? NaN : Math.acos(x)));
    case 'ATAN':
      return math1(args, ev, ctx, Math.atan);
    case 'ATAN2':
      // Excel ATAN2(x, y) is the angle of the point (x, y) — JS atan2 takes (y, x).
      return math2(args, ev, ctx, (x, y) => (x === 0 && y === 0 ? '#DIV/0!' : Math.atan2(y, x)));
    case 'SINH':
      return math1(args, ev, ctx, Math.sinh);
    case 'COSH':
      return math1(args, ev, ctx, Math.cosh);
    case 'TANH':
      return math1(args, ev, ctx, Math.tanh);
    case 'DEGREES':
      return math1(args, ev, ctx, (x) => (x * 180) / Math.PI);
    case 'RADIANS':
      return math1(args, ev, ctx, (x) => (x * Math.PI) / 180);
    case 'SQRTPI':
      return math1(args, ev, ctx, (x) => (x < 0 ? NaN : Math.sqrt(x * Math.PI)));
    case 'FACT':
      return factFn(args, ev, ctx);
    case 'COMBIN':
      return combinPermut(args, ev, ctx, false);
    case 'PERMUT':
      return combinPermut(args, ev, ctx, true);
    case 'SUMSQ':
      return aggregate(args, ev, ctx, (ns) => ns.reduce((a, b) => a + b * b, 0));

    // --- statistics (Wave 4) -------------------------------------------------
    case 'STDEV':
    case 'STDEV.S':
      return statSpread(args, ev, ctx, 'stdev', true);
    case 'STDEVP':
    case 'STDEV.P':
      return statSpread(args, ev, ctx, 'stdev', false);
    case 'VAR':
    case 'VAR.S':
      return statSpread(args, ev, ctx, 'var', true);
    case 'VARP':
    case 'VAR.P':
      return statSpread(args, ev, ctx, 'var', false);
    case 'AVEDEV':
      return statSpread(args, ev, ctx, 'avedev', false);
    case 'DEVSQ':
      return statSpread(args, ev, ctx, 'devsq', false);
    case 'GEOMEAN':
      return geoHarMean(args, ev, ctx, true);
    case 'HARMEAN':
      return geoHarMean(args, ev, ctx, false);
    case 'AVERAGEA':
      return aggregateA(args, ev, ctx, 'avg');
    case 'MAXA':
      return aggregateA(args, ev, ctx, 'max');
    case 'MINA':
      return aggregateA(args, ev, ctx, 'min');
    case 'MODE':
    case 'MODE.SNGL':
      return modeFn(args, ev, ctx);
    case 'RANK':
    case 'RANK.EQ':
      return rankFn(args, ev, ctx);
    case 'PERCENTILE':
    case 'PERCENTILE.INC':
      return percentileFn(args, ev, ctx);
    case 'QUARTILE':
    case 'QUARTILE.INC':
      return quartileFn(args, ev, ctx);

    // --- reference / information (Wave 4) -----------------------------------
    case 'ROW':
      return rowColFn(args, ev, shift, true);
    case 'COLUMN':
      return rowColFn(args, ev, shift, false);
    case 'ROWS':
      return rowsColsFn(args, ev, true);
    case 'COLUMNS':
      return rowsColsFn(args, ev, false);
    case 'TYPE':
      return typeFn(args, ev, ctx);
    case 'ERROR.TYPE':
      return errorTypeFn(args, ev, ctx);

    // --- text (Wave 4) -------------------------------------------------------
    case 'UNICHAR':
      return unicharFn(args, ev, ctx);
    case 'UNICODE':
      return unicodeFn(args, ev, ctx);

    default:
      ctx.unread?.(`the function ${name}`);
      return err('#NAME?');
  }
}

// --- helpers ---------------------------------------------------------------

function is1(
  args: ReadonlyArray<Ast>,
  ev: Ev,
  ctx: EvalContext,
  test: (s: Scalar) => boolean,
): FValue {
  if (args.length !== 1) return err('#VALUE!');
  return bool(test(deref(ev(args[0]!), ctx)));
}

function numArg(
  args: ReadonlyArray<Ast>,
  ev: Ev,
  ctx: EvalContext,
  i: number,
): number | { e: FErr } {
  const n = toNumber(ev(args[i]!), ctx);
  return typeof n === 'string' ? { e: n } : n;
}

function textArg(
  args: ReadonlyArray<Ast>,
  ev: Ev,
  ctx: EvalContext,
  i: number,
): string | { v: FErr } {
  return toText(ev(args[i]!), ctx);
}

function math1(
  args: ReadonlyArray<Ast>,
  ev: Ev,
  ctx: EvalContext,
  f: (x: number) => number,
): FValue {
  if (args.length !== 1) return err('#VALUE!');
  const a = numArg(args, ev, ctx, 0);
  if (typeof a !== 'number') return err(a.e);
  const r = f(a);
  return Number.isNaN(r) ? err('#NUM!') : num(r);
}

function text1(
  args: ReadonlyArray<Ast>,
  ev: Ev,
  ctx: EvalContext,
  f: (s: string) => string,
): FValue {
  if (args.length !== 1) return err('#VALUE!');
  const t = textArg(args, ev, ctx, 0);
  return typeof t === 'string' ? str(f(t)) : err(t.v);
}

function mod(args: ReadonlyArray<Ast>, ev: Ev, ctx: EvalContext): FValue {
  if (args.length !== 2) return err('#VALUE!');
  const a = numArg(args, ev, ctx, 0);
  if (typeof a !== 'number') return err(a.e);
  const b = numArg(args, ev, ctx, 1);
  if (typeof b !== 'number') return err(b.e);
  if (b === 0) return err('#DIV/0!');
  // Excel MOD takes the sign of the divisor: n - d*FLOOR(n/d).
  return num(a - b * Math.floor(a / b));
}

function power(args: ReadonlyArray<Ast>, ev: Ev, ctx: EvalContext): FValue {
  if (args.length !== 2) return err('#VALUE!');
  const a = numArg(args, ev, ctx, 0);
  if (typeof a !== 'number') return err(a.e);
  const b = numArg(args, ev, ctx, 1);
  if (typeof b !== 'number') return err(b.e);
  return raised(a, b);
}

function roundFn(
  args: ReadonlyArray<Ast>,
  ev: Ev,
  ctx: EvalContext,
  mode: 'round' | 'up' | 'down',
): FValue {
  if (args.length < 1 || args.length > 2) return err('#VALUE!');
  const a = numArg(args, ev, ctx, 0);
  if (typeof a !== 'number') return err(a.e);
  let digits = 0;
  if (args.length === 2) {
    const d = numArg(args, ev, ctx, 1);
    if (typeof d !== 'number') return err(d.e);
    digits = Math.trunc(d);
  }
  // Excel rounds half away from zero; ROUNDUP/DOWN are ceil/trunc on magnitude. It
  // rounds the fifteen digits it would show, not the binary fraction behind them:
  // 0.764275 is a hair less, and goes up to 0.76428.
  const x = scaled(Number(Math.abs(a).toPrecision(15)), digits);
  const m = mode === 'round' ? Math.round(x) : mode === 'up' ? Math.ceil(x) : Math.floor(x);
  return num(Math.sign(a) * scaled(m, -digits));
}

// A number with its point moved, exact where a product with a power of ten is not.
function scaled(x: number, places: number): number {
  const [mantissa, exponent = '0'] = String(x).split('e');
  return Number(`${mantissa}e${Number(exponent) + places}`);
}

function andOr(name: 'AND' | 'OR', args: ReadonlyArray<Ast>, ev: Ev, ctx: EvalContext): FValue {
  let any = false;
  let acc = name === 'AND';
  for (const a of args) {
    const v = ev(a);
    if (v.t === 'ref') {
      let e: FErr | undefined;
      refEach(v, ctx, (_r, _c, s) => {
        if (s.t === 'err') {
          e ??= s.v;
        } else if (s.t === 'num' || s.t === 'bool') {
          const b = s.t === 'bool' ? s.v : s.v !== 0;
          any = true;
          acc = name === 'AND' ? acc && b : acc || b;
        }
        // text / blank cells are ignored by AND/OR over a range
      });
      if (e) return err(e);
    } else if (v.t === 'arr') {
      let e: FErr | undefined;
      arrEach(v.rows, (s) => {
        if (s.t === 'err') e ??= s.v;
        else if (s.t === 'num' || s.t === 'bool') {
          const b = s.t === 'bool' ? s.v : s.v !== 0;
          any = true;
          acc = name === 'AND' ? acc && b : acc || b;
        }
      });
      if (e) return err(e);
    } else {
      const b = toBool(v, ctx);
      if (typeof b === 'string') return err(b);
      any = true;
      acc = name === 'AND' ? acc && b : acc || b;
    }
  }
  return any ? bool(acc) : err('#VALUE!');
}

// Collect the numeric values across the arguments. Of a range or an array only its
// numbers count. A value given directly counts whatever it is: a logical as 1 or
// 0, a text as the number it spells, nothing between two commas as 0. An error
// anywhere short-circuits to that error. The caller decides whether an empty set
// is valid (AVERAGE turns it into #DIV/0!).
function gatherNumbers(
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

function aggregate(
  args: ReadonlyArray<Ast>,
  ev: Ev,
  ctx: EvalContext,
  reduce: (ns: ReadonlyArray<number>) => number,
  requireSome = false,
): FValue {
  const ns = gatherNumbers(args, ev, ctx);
  if (!Array.isArray(ns)) return err(ns);
  if (requireSome && ns.length === 0) return err('#DIV/0!');
  const r = reduce(ns);
  return Number.isNaN(r) ? err('#DIV/0!') : num(r);
}

function countFn(args: ReadonlyArray<Ast>, ev: Ev, ctx: EvalContext, nonBlank: boolean): FValue {
  let count = 0;
  for (const a of args) {
    const v = ev(a);
    if (v.t === 'ref') {
      refEach(v, ctx, (_r, _c, s) => {
        if (nonBlank ? s.t !== 'blank' : s.t === 'num') count++;
      });
    } else if (v.t === 'arr') {
      arrEach(v.rows, (s) => {
        if (nonBlank ? s.t !== 'blank' : s.t === 'num') count++;
      });
    } else if (nonBlank || typeof toNumber(v, ctx) === 'number') {
      // Given directly, a logical, a number in quotes and nothing at all count.
      count++;
    }
  }
  return num(count);
}

function leftRight(args: ReadonlyArray<Ast>, ev: Ev, ctx: EvalContext, left: boolean): FValue {
  if (args.length < 1 || args.length > 2) return err('#VALUE!');
  const t = textArg(args, ev, ctx, 0);
  if (typeof t !== 'string') return err(t.v);
  let n = 1;
  if (args.length === 2) {
    const d = numArg(args, ev, ctx, 1);
    if (typeof d !== 'number') return err(d.e);
    n = Math.trunc(d);
    if (n < 0) return err('#VALUE!');
  }
  return str(left ? t.slice(0, n) : n === 0 ? '' : t.slice(Math.max(0, t.length - n)));
}

function mid(args: ReadonlyArray<Ast>, ev: Ev, ctx: EvalContext): FValue {
  if (args.length !== 3) return err('#VALUE!');
  const t = textArg(args, ev, ctx, 0);
  if (typeof t !== 'string') return err(t.v);
  const start = numArg(args, ev, ctx, 1);
  if (typeof start !== 'number') return err(start.e);
  const len = numArg(args, ev, ctx, 2);
  if (typeof len !== 'number') return err(len.e);
  if (start < 1 || len < 0) return err('#VALUE!');
  const s = Math.trunc(start) - 1;
  return str(t.slice(s, s + Math.trunc(len)));
}

function concat(args: ReadonlyArray<Ast>, ev: Ev, ctx: EvalContext): FValue {
  let out = '';
  for (let i = 0; i < args.length; i++) {
    const t = textArg(args, ev, ctx, i);
    if (typeof t !== 'string') return err(t.v);
    out += t;
  }
  return str(out);
}

function exact(args: ReadonlyArray<Ast>, ev: Ev, ctx: EvalContext): FValue {
  if (args.length !== 2) return err('#VALUE!');
  const a = textArg(args, ev, ctx, 0);
  if (typeof a !== 'string') return err(a.v);
  const b = textArg(args, ev, ctx, 1);
  if (typeof b !== 'string') return err(b.v);
  return bool(a === b);
}

function findSearch(
  args: ReadonlyArray<Ast>,
  ev: Ev,
  ctx: EvalContext,
  caseSensitive: boolean,
): FValue {
  if (args.length < 2 || args.length > 3) return err('#VALUE!');
  const needle = textArg(args, ev, ctx, 0);
  if (typeof needle !== 'string') return err(needle.v);
  const hay = textArg(args, ev, ctx, 1);
  if (typeof hay !== 'string') return err(hay.v);
  let start = 1;
  if (args.length === 3) {
    const s = numArg(args, ev, ctx, 2);
    if (typeof s !== 'number') return err(s.e);
    start = Math.trunc(s);
    if (start < 1) return err('#VALUE!');
  }
  if (start > hay.length + 1) return err('#VALUE!');
  // SEARCH takes `*` and `?`, FIND the text as it is.
  const idx = caseSensitive
    ? hay.indexOf(needle, start - 1)
    : wildcard(needle).find(hay, start - 1);
  return idx < 0 ? err('#VALUE!') : num(idx + 1);
}

function datePart(
  args: ReadonlyArray<Ast>,
  ev: Ev,
  ctx: EvalContext,
  pick: (p: { year: number; month: number; day: number; dow: number }) => number,
): FValue {
  if (args.length !== 1) return err('#VALUE!');
  const a = numArg(args, ev, ctx, 0);
  if (typeof a !== 'number') return err(a.e);
  if (a < 0) return err('#NUM!');
  return num(pick(serialToParts(a, ctx.date1904)));
}

function weekday(args: ReadonlyArray<Ast>, ev: Ev, ctx: EvalContext): FValue {
  if (args.length < 1 || args.length > 2) return err('#VALUE!');
  const a = numArg(args, ev, ctx, 0);
  if (typeof a !== 'number') return err(a.e);
  if (a < 0) return err('#NUM!');
  let type = 1;
  if (args.length === 2) {
    const t = numArg(args, ev, ctx, 1);
    if (typeof t !== 'number') return err(t.e);
    type = Math.trunc(t);
  }
  const dow = serialToParts(a, ctx.date1904).dow; // 0 = Sun … 6 = Sat
  if (type === 3) return num((dow + 6) % 7); // Mon=0 … Sun=6
  // 1 and 17 count from Sunday, 2 and 11 from Monday, 12 from Tuesday, …
  const first = weekStartDow(type);
  return first === undefined ? err('#NUM!') : num(((dow - first + 7) % 7) + 1);
}

function dateFn(args: ReadonlyArray<Ast>, ev: Ev, ctx: EvalContext): FValue {
  if (args.length !== 3) return err('#VALUE!');
  const y = numArg(args, ev, ctx, 0);
  if (typeof y !== 'number') return err(y.e);
  const m = numArg(args, ev, ctx, 1);
  if (typeof m !== 'number') return err(m.e);
  const d = numArg(args, ev, ctx, 2);
  if (typeof d !== 'number') return err(d.e);
  // A year before 1900 counts from there: DATE(108,1,2) is in 2008.
  const year = Math.trunc(y);
  if (year < 0 || year > 9999) return err('#NUM!');
  const serial = serialFromYmd(
    year < 1900 ? year + 1900 : year,
    Math.trunc(m),
    Math.trunc(d),
    ctx.date1904,
  );
  return serial < 0 ? err('#NUM!') : num(serial);
}

function edate(args: ReadonlyArray<Ast>, ev: Ev, ctx: EvalContext, endOfMonth: boolean): FValue {
  if (args.length !== 2) return err('#VALUE!');
  const a = numArg(args, ev, ctx, 0);
  if (typeof a !== 'number') return err(a.e);
  if (a < 0) return err('#NUM!');
  const m = numArg(args, ev, ctx, 1);
  if (typeof m !== 'number') return err(m.e);
  const p = serialToParts(a, ctx.date1904);
  const idx = p.year * 12 + (p.month - 1) + Math.trunc(m);
  const ty = Math.floor(idx / 12);
  const tm = (idx % 12) + 1; // 1-indexed
  // Excel's 1900 is a leap year.
  const dim = !ctx.date1904 && ty === 1900 && tm === 2 ? 29 : daysInMonth(ty, tm);
  const day = endOfMonth ? dim : Math.min(p.day, dim);
  const serial = serialFromYmd(ty, tm, day, ctx.date1904);
  return serial < 0 ? err('#NUM!') : num(serial);
}

function daysInMonth(year: number, month1: number): number {
  return new Date(Date.UTC(year, month1, 0)).getUTCDate();
}

// COUNTIF / SUMIF / AVERAGEIF — one range and one criterion; the values, where they
// are not the tested cells themselves, are the same number of cells from the value
// range's first one on, whatever that range's own size.
function ifFn(
  args: ReadonlyArray<Ast>,
  ev: Ev,
  ctx: EvalContext,
  shift: Shift,
  mode: 'count' | 'sum' | 'avg',
): FValue {
  if (args.length < 2 || args.length > (mode === 'count' ? 2 : 3)) return err('#VALUE!');
  const range = refArg(args[0]!, ev, ctx);
  if ('v' in range) return err(range.v);
  let values: RefVal | undefined;
  if (mode !== 'count') {
    const given = args.length === 3 ? refArg(args[2]!, ev, ctx) : range;
    if ('v' in given) return err(given.v);
    const { r0, c0 } = given.rect;
    const { rect } = range;
    values = {
      ...given,
      rect: { r0, c0, r1: r0 + rect.r1 - rect.r0, c1: c0 + rect.c1 - rect.c0 },
    };
  }
  return lifted([ev(args[1]!)], ctx, shift.array, ([crit]) =>
    overMatches([{ range, crit: criteriaOf(deref(crit!, ctx), ctx) }], values, ctx, mode),
  );
}

/** One of the ranges a …IF function tests, and what its cells must be. */
interface Test {
  readonly range: RefVal;
  readonly crit: Criteria;
}

/**
 * Count, add up or average over the places where every range fits its criterion.
 *
 * @param tests  The ranges, all of one shape, and their criteria.
 * @param values The range of that shape whose cells are added up; unset for a count.
 * @param ctx    The evaluation context.
 * @param mode   What is asked for.
 * @returns The number, or the first error among the cells added up.
 */
function overMatches(
  tests: ReadonlyArray<Test>,
  values: RefVal | undefined,
  ctx: EvalContext,
  mode: 'count' | 'sum' | 'avg',
): FValue {
  let count = 0;
  let total = 0;
  let numbers = 0;
  let e: FErr | undefined;
  const visit = (dr: number, dc: number): void => {
    for (const { range, crit } of tests) {
      const { r0, c0 } = range.rect;
      if (!crit.fits(refGet(range.sheet, ctx, r0 + dr, c0 + dc))) return;
    }
    count++;
    if (!values) return;
    const value = refGet(values.sheet, ctx, values.rect.r0 + dr, values.rect.c0 + dc);
    if (value.t === 'num') {
      total += value.v;
      numbers++;
    } else if (value.t === 'err') e ??= value.v;
  };
  // A criterion an empty cell does not fit is met among the cells that hold
  // something. Where all are met by empty cells too, every place counts: those of
  // the sheets' filled part are looked at, and the rest are empty in all of them.
  const picky = tests.find((t) => !t.crit.fits(BLANK));
  if (picky) {
    const { r0, c0 } = picky.range.rect;
    refEach(picky.range, ctx, (r, c) => visit(r - r0, c - c0));
  } else {
    const { rect } = tests[0]!.range;
    const height = rect.r1 - rect.r0 + 1;
    const width = rect.c1 - rect.c0 + 1;
    let rows = 0;
    let columns = 0;
    for (const { rect: at, sheet } of values
      ? [...tests.map((t) => t.range), values]
      : tests.map((t) => t.range)) {
      const last = ctx.lastCell?.(sheet);
      rows = Math.max(rows, Math.min(height, (last?.row ?? at.r1) - at.r0 + 1));
      columns = Math.max(columns, Math.min(width, (last?.col ?? at.c1) - at.c0 + 1));
    }
    if (rows * columns > MAX_SCAN) {
      ctx.unread?.(TOO_LONG);
      return err('#VALUE!');
    }
    for (let dr = 0; dr < rows; dr++) for (let dc = 0; dc < columns; dc++) visit(dr, dc);
    count += height * width - rows * columns;
  }
  if (e) return err(e);
  if (mode === 'count') return num(count);
  if (mode === 'sum') return num(total);
  return numbers === 0 ? err('#DIV/0!') : num(total / numbers);
}

// A reference value reduced to its rectangle + (optional cross-sheet) sheet index;
// undefined when the value is not a reference. Range functions iterate it through
// refEach/refGet so a cross-sheet qualifier reads the right sheet.
type RefVal = { readonly rect: Rect; readonly sheet?: number };
function asRef(v: FValue): RefVal | undefined {
  return v.t === 'ref'
    ? { rect: v.rect, ...(v.sheet !== undefined ? { sheet: v.sheet } : {}) }
    : undefined;
}

// The range an argument names; the error it is, where it is one.
function refArg(arg: Ast, ev: Ev, ctx: EvalContext): RefVal | { readonly v: FErr } {
  const v = ev(arg);
  const ref = asRef(v);
  if (ref) return ref;
  if (v.t === 'err') return { v: v.v };
  if (v.t === 'arr') ctx.unread?.('an array where a range of cells is meant');
  return { v: '#VALUE!' };
}

/** What a …IF function asks of a cell. */
interface Criteria {
  readonly fits: (cell: Scalar) => boolean;
}

/**
 * A criterion of COUNTIF and its like. A number, a logical or an error is met by
 * its equals; a text may begin with a comparison and end in a number, a logical,
 * an error or a text with `*` and `?`. "Not equal" is met by every other cell, the
 * empty ones too, and an order only by cells of the same kind.
 *
 * @param s   The value given; an empty cell asks for 0.
 * @param ctx The evaluation context.
 * @returns The criterion.
 */
function criteriaOf(s: Scalar, ctx: EvalContext): Criteria {
  if (s.t === 'blank') return criteriaOf(num(0), ctx);
  if (s.t !== 'str') return { fits: equalTo(s, ctx) };
  const [, op = '', rest = ''] = /^(<>|>=|<=|>|<|=|)([\s\S]*)$/.exec(s.v)!;
  if (rest === '') {
    // "" is met by what looks empty, "=" by what is, "<>" by everything else.
    if (op === '') return { fits: (c) => c.t === 'blank' || (c.t === 'str' && c.v === '') };
    if (op === '=') return { fits: (c) => c.t === 'blank' };
    return { fits: (c) => op === '<>' && c.t !== 'blank' };
  }
  const n = numberOfText(rest, ctx);
  const upper = rest.trim().toUpperCase();
  const value: Scalar =
    n !== undefined
      ? num(n)
      : upper === 'TRUE' || upper === 'FALSE'
        ? bool(upper === 'TRUE')
        : upper in ERROR_TYPE_CODES
          ? err(upper as FErr)
          : str(rest);
  if (op === '' || op === '=') return { fits: equalTo(value, ctx) };
  if (op === '<>') {
    const equal = equalTo(value, ctx);
    return { fits: (c) => !equal(c) };
  }
  return {
    fits(c) {
      const order = cmpScalar(c, value);
      if (order === undefined) return false;
      if (order === 0) return op === '>=' || op === '<=';
      return order < 0 === op.startsWith('<');
    },
  };
}

// The cells that equal a criterion: a number also where it is written as text.
function equalTo(value: Scalar, ctx: EvalContext): (cell: Scalar) => boolean {
  switch (value.t) {
    case 'num':
      return (c) =>
        c.t === 'num'
          ? c.v === value.v
          : c.t === 'str' && numberOfText(c.v, silent(ctx)) === value.v;
    case 'str': {
      const pattern = wildcard(value.v);
      return (c) => c.t === 'str' && pattern.test(c.v);
    }
    default:
      return (c) =>
        scalarEquals(c, value) || (c.t === 'err' && value.t === 'err' && c.v === value.v);
  }
}

// A cell that is no number is no question left open.
function silent(ctx: EvalContext): EvalContext {
  const { unread: _, ...rest } = ctx;
  return rest;
}

/** A text matched against an Excel wildcard pattern. */
interface Wildcard {
  /** Whether the whole text is one the pattern describes. */
  readonly test: (text: string) => boolean;
  /** Where in the text one begins, looked for from a place on; −1 for nowhere. */
  readonly find: (text: string, from: number) => number;
}

/** A piece of a wildcard pattern between two stars, and how many units it spans. */
interface WildcardPiece {
  readonly at: RegExp;
  readonly search: RegExp;
  readonly width: number;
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
function wildcard(pattern: string): Wildcard {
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

function escapeRe(ch: string): string {
  return /[.*+?^${}()|[\]\\]/.test(ch) ? `\\${ch}` : ch;
}

// --- extended library helpers (broader CF function coverage) ---------------

// Cap a positional range scan (MATCH/INDEX/lookup/CONCAT/TEXTJOIN) so a
// whole-column reference cannot make a per-cell rule iterate millions of cells.
// A range past the cap yields a graceful error (the rule no-ops), never a hang.
const MAX_SCAN = 200_000;

// How far along a row or column a search has to look: to its end, or to the last
// cell the sheet holds anything in — `MATCH(A1,B:B,0)` names a million rows.
function searched(range: RefVal, ctx: EvalContext, across: boolean): number {
  const { r0, c0, r1, c1 } = range.rect;
  const last = ctx.lastCell?.(range.sheet);
  const end = across ? Math.min(c1, last?.col ?? c1) : Math.min(r1, last?.row ?? r1);
  return Math.max(0, end - (across ? c0 : r0) + 1);
}

/** What an array of more cells than MAX_SCAN is reported as. */
const TOO_LONG = `a search of more than ${MAX_SCAN} cells`;

function isParity(args: ReadonlyArray<Ast>, ev: Ev, ctx: EvalContext, even: boolean): FValue {
  if (args.length !== 1) return err('#VALUE!');
  const a = numArg(args, ev, ctx, 0);
  if (typeof a !== 'number') return err(a.e);
  const odd = Math.abs(Math.trunc(a)) % 2 === 1;
  return bool(even ? !odd : odd);
}

function xorFn(args: ReadonlyArray<Ast>, ev: Ev, ctx: EvalContext): FValue {
  let trues = 0;
  let any = false;
  for (const a of args) {
    const v = ev(a);
    if (v.t === 'ref') {
      let e: FErr | undefined;
      refEach(v, ctx, (_r, _c, s) => {
        if (s.t === 'err') e ??= s.v;
        else if (s.t === 'num' || s.t === 'bool') {
          any = true;
          if (s.t === 'bool' ? s.v : s.v !== 0) trues++;
        }
      });
      if (e) return err(e);
    } else {
      const b = toBool(v, ctx);
      if (typeof b === 'string') return err(b);
      any = true;
      if (b) trues++;
    }
  }
  return any ? bool(trues % 2 === 1) : err('#VALUE!');
}

function ifsFn(args: ReadonlyArray<Ast>, ev: Ev, ctx: EvalContext): FValue {
  if (args.length < 2 || args.length % 2 !== 0) return err('#VALUE!');
  for (let i = 0; i < args.length; i += 2) {
    const c = toBool(ev(args[i]!), ctx);
    if (typeof c === 'string') return err(c);
    if (c) return ev(args[i + 1]!);
  }
  return err('#N/A');
}

function switchFn(args: ReadonlyArray<Ast>, ev: Ev, ctx: EvalContext): FValue {
  if (args.length < 3) return err('#VALUE!');
  const target = deref(ev(args[0]!), ctx);
  if (target.t === 'err') return target;
  let i = 1;
  for (; i + 1 < args.length; i += 2) {
    const cand = deref(ev(args[i]!), ctx);
    if (cand.t === 'err') return cand;
    if (scalarEquals(target, cand)) return ev(args[i + 1]!);
  }
  // A trailing odd argument is the default value.
  return i < args.length ? ev(args[i]!) : err('#N/A');
}

// Exact-equality between two scalars (text case-insensitive), for SWITCH/MATCH.
function scalarEquals(a: Scalar, b: Scalar): boolean {
  if (a.t === 'num' && b.t === 'num') return a.v === b.v;
  if (a.t === 'str' && b.t === 'str') return a.v.toLowerCase() === b.v.toLowerCase();
  if (a.t === 'bool' && b.t === 'bool') return a.v === b.v;
  return a.t === 'blank' && b.t === 'blank';
}

// Three-way compare for MATCH/VLOOKUP approximate search; undefined ⇒ different
// types (incomparable, skipped). Text compares case-insensitively.
function cmpScalar(a: Scalar, b: Scalar): number | undefined {
  if (a.t === 'num' && b.t === 'num') return a.v < b.v ? -1 : a.v > b.v ? 1 : 0;
  if (a.t === 'str' && b.t === 'str') {
    const x = a.v.toLowerCase();
    const y = b.v.toLowerCase();
    return x < y ? -1 : x > y ? 1 : 0;
  }
  if (a.t === 'bool' && b.t === 'bool') return a.v === b.v ? 0 : a.v ? 1 : -1;
  return undefined;
}

function quotient(args: ReadonlyArray<Ast>, ev: Ev, ctx: EvalContext): FValue {
  if (args.length !== 2) return err('#VALUE!');
  const a = numArg(args, ev, ctx, 0);
  if (typeof a !== 'number') return err(a.e);
  const b = numArg(args, ev, ctx, 1);
  if (typeof b !== 'number') return err(b.e);
  if (b === 0) return err('#DIV/0!');
  return num(Math.trunc(a / b));
}

// CEILING / FLOOR of two arguments: up or down to a multiple of the significance.
// With a significance below 0, which only a number below 0 may have, up and down
// are away from 0 and towards it.
function ceilingFloor(
  args: ReadonlyArray<Ast>,
  ev: Ev,
  ctx: EvalContext,
  mode: 'ceil' | 'floor',
): FValue {
  if (args.length !== 2) return err('#VALUE!');
  const a = numArg(args, ev, ctx, 0);
  if (typeof a !== 'number') return err(a.e);
  const sig = numArg(args, ev, ctx, 1);
  if (typeof sig !== 'number') return err(sig.e);
  if (a === 0) return num(0);
  if (sig === 0) return mode === 'ceil' ? num(0) : err('#DIV/0!');
  if (a > 0 && sig < 0) return err('#NUM!');
  const q = a / sig;
  const snapped = Math.abs(q - Math.round(q)) < 1e-9 ? Math.round(q) : q;
  return num((mode === 'ceil' ? Math.ceil(snapped) : Math.floor(snapped)) * sig);
}

// Round a non-negative ratio half-away-from-zero, snapping a value within a
// floating tolerance of *.5 up (1.3/0.2 = 6.4999… must round to 7, like Excel).
function roundHalfAway(q: number): number {
  const f = Math.floor(q);
  return Math.abs(q - f - 0.5) < 1e-9 ? f + 1 : Math.round(q);
}

function mround(args: ReadonlyArray<Ast>, ev: Ev, ctx: EvalContext): FValue {
  if (args.length !== 2) return err('#VALUE!');
  const n = numArg(args, ev, ctx, 0);
  if (typeof n !== 'number') return err(n.e);
  const mult = numArg(args, ev, ctx, 1);
  if (typeof mult !== 'number') return err(mult.e);
  if (mult === 0) return num(0);
  if (n !== 0 && n > 0 !== mult > 0) return err('#NUM!');
  const mag = roundHalfAway(Math.abs(n) / Math.abs(mult)) * Math.abs(mult);
  return num(n < 0 ? -mag : mag);
}

function evenOdd(args: ReadonlyArray<Ast>, ev: Ev, ctx: EvalContext, even: boolean): FValue {
  if (args.length !== 1) return err('#VALUE!');
  const a = numArg(args, ev, ctx, 0);
  if (typeof a !== 'number') return err(a.e);
  let m = Math.ceil(Math.abs(a)); // round the magnitude away from zero to an int
  if (even) {
    if (m % 2 !== 0) m++;
  } else if (m % 2 === 0) {
    m++;
  }
  return num(a < 0 ? -m : m);
}

function gcd2(a: number, b: number): number {
  a = Math.abs(a);
  b = Math.abs(b);
  while (b) {
    const t = a % b;
    a = b;
    b = t;
  }
  return a;
}

function gcdLcm(args: ReadonlyArray<Ast>, ev: Ev, ctx: EvalContext, mode: 'gcd' | 'lcm'): FValue {
  const ns = gatherNumbers(args, ev, ctx);
  if (!Array.isArray(ns)) return err(ns);
  if (ns.length === 0) return err('#VALUE!');
  const ints: Array<number> = [];
  for (const n of ns) {
    const t = Math.trunc(n);
    if (t < 0) return err('#NUM!');
    ints.push(t);
  }
  if (mode === 'gcd') return num(ints.reduce((a, b) => gcd2(a, b)));
  let l = ints[0]!;
  for (let i = 1; i < ints.length; i++) {
    const b = ints[i]!;
    if (l === 0 || b === 0) {
      l = 0;
      continue;
    }
    l = (l / gcd2(l, b)) * b;
    if (!Number.isSafeInteger(l)) return err('#NUM!');
  }
  return num(l);
}

function medianFn(args: ReadonlyArray<Ast>, ev: Ev, ctx: EvalContext): FValue {
  const ns = gatherNumbers(args, ev, ctx);
  if (!Array.isArray(ns)) return err(ns);
  if (ns.length === 0) return err('#NUM!');
  const s = [...ns].sort((a, b) => a - b);
  const midIdx = Math.floor(s.length / 2);
  return num(s.length % 2 ? s[midIdx]! : (s[midIdx - 1]! + s[midIdx]!) / 2);
}

function largeSmall(args: ReadonlyArray<Ast>, ev: Ev, ctx: EvalContext, large: boolean): FValue {
  if (args.length !== 2) return err('#VALUE!');
  const ns = gatherNumbers([args[0]!], ev, ctx);
  if (!Array.isArray(ns)) return err(ns);
  const k = numArg(args, ev, ctx, 1);
  if (typeof k !== 'number') return err(k.e);
  const ki = Math.trunc(k);
  if (ki < 1 || ki > ns.length) return err('#NUM!');
  const s = [...ns].sort((a, b) => (large ? b - a : a - b));
  return num(s[ki - 1]!);
}

function countBlank(args: ReadonlyArray<Ast>, ev: Ev, ctx: EvalContext): FValue {
  if (args.length !== 1) return err('#VALUE!');
  const r = refArg(args[0]!, ev, ctx);
  if ('v' in r) return err(r.v);
  const area = (r.rect.r1 - r.rect.r0 + 1) * (r.rect.c1 - r.rect.c0 + 1);
  let filled = 0;
  refEach(r, ctx, (_x, _y, s) => {
    // An empty-string cell counts as blank for COUNTBLANK (like Excel).
    if (!(s.t === 'blank' || (s.t === 'str' && s.v === ''))) filled++;
  });
  return num(Math.max(0, area - filled));
}

// COUNTIFS / SUMIFS / AVERAGEIFS — pairs of a range and a criterion, all met at the
// same place. The value range is the first argument but for a count.
function ifsOverRanges(
  args: ReadonlyArray<Ast>,
  ev: Ev,
  ctx: EvalContext,
  shift: Shift,
  mode: 'count' | 'sum' | 'avg',
): FValue {
  const from = mode === 'count' ? 0 : 1;
  if (args.length < from + 2 || (args.length - from) % 2 !== 0) return err('#VALUE!');
  const values = from === 1 ? refArg(args[0]!, ev, ctx) : undefined;
  if (values && 'v' in values) return err(values.v);
  const ranges: Array<RefVal> = [];
  const wanted: Array<FValue> = [];
  for (let i = from; i < args.length; i += 2) {
    const range = refArg(args[i]!, ev, ctx);
    if ('v' in range) return err(range.v);
    ranges.push(range);
    wanted.push(ev(args[i + 1]!));
  }
  const { rect } = ranges[0]!;
  const alike = (r: RefVal): boolean =>
    r.rect.r1 - r.rect.r0 === rect.r1 - rect.r0 && r.rect.c1 - r.rect.c0 === rect.c1 - rect.c0;
  if (!ranges.every(alike) || (values && !alike(values))) return err('#VALUE!');
  // A list of criteria, `{"a","b"}`, gives a list of results.
  return lifted(wanted, ctx, shift.array, (crits) =>
    overMatches(
      ranges.map((range, i) => ({ range, crit: criteriaOf(deref(crits[i]!, ctx), ctx) })),
      values,
      ctx,
      mode,
    ),
  );
}

// SUMPRODUCT: the products of the values at the same place, added up. Ranges and
// arrays are taken cell by cell, conditions over them included
// (`SUMPRODUCT((A1:A9="x")*B1:B9)`); of what an argument holds only numbers count,
// a logical or a text is a 0.
function sumProduct(args: ReadonlyArray<Ast>, ev: Ev, ctx: EvalContext): FValue {
  if (args.length === 0) return err('#VALUE!');
  const given = args.map((a) => ev(a, true));
  const failed = given.find(isErr);
  if (failed) return failed;
  const arrays = given.map((v) => arrayOf(v, ctx));
  if (arrays.every((v) => v.t !== 'arr' && v.t !== 'ref')) {
    let product = 1;
    for (const v of arrays) {
      if (v.t === 'err') return v;
      if (v.t === 'str') return err('#VALUE!');
      const n = toNumber(v, ctx);
      if (typeof n === 'string') return err(n);
      product *= n;
    }
    return num(product);
  }
  const rows = arrays.map((v) => (v.t === 'arr' ? v.rows : [[deref(v, ctx)]]));
  const height = rows[0]!.length;
  const width = rows[0]![0]!.length;
  if (rows.some((v) => v.length !== height || v[0]!.length !== width)) {
    if (arrays.some((v) => v.t === 'arr' && v.cut)) {
      ctx.unread?.('whole columns of different sheets');
    }
    return err('#VALUE!');
  }
  let total = 0;
  for (let r = 0; r < height; r++) {
    for (let c = 0; c < width; c++) {
      let product = 1;
      for (const v of rows) {
        const s = v[r]![c]!;
        if (s.t === 'err') return s;
        product *= s.t === 'num' ? s.v : 0;
      }
      total += product;
    }
  }
  return num(total);
}

function concatFlatten(args: ReadonlyArray<Ast>, ev: Ev, ctx: EvalContext): FValue {
  let out = '';
  for (const a of args) {
    const v = ev(a);
    if (v.t === 'ref') {
      const { r0, c0, r1, c1 } = v.rect;
      if ((r1 - r0 + 1) * (c1 - c0 + 1) > MAX_SCAN) return err('#VALUE!');
      for (let r = r0; r <= r1; r++) {
        for (let c = c0; c <= c1; c++) {
          const t = toText(refGet(v.sheet, ctx, r, c), ctx);
          if (typeof t !== 'string') return err(t.v);
          out += t;
          if (out.length > 32767) return err('#VALUE!');
        }
      }
    } else {
      const t = toText(v, ctx);
      if (typeof t !== 'string') return err(t.v);
      out += t;
    }
  }
  return str(out);
}

function textJoin(args: ReadonlyArray<Ast>, ev: Ev, ctx: EvalContext): FValue {
  if (args.length < 3) return err('#VALUE!');
  const delim = textArg(args, ev, ctx, 0);
  if (typeof delim !== 'string') return err(delim.v);
  const ignore = toBool(ev(args[1]!), ctx);
  if (typeof ignore === 'string') return err(ignore);
  const parts: Array<string> = [];
  for (let i = 2; i < args.length; i++) {
    const v = ev(args[i]!);
    if (v.t === 'ref') {
      const { r0, c0, r1, c1 } = v.rect;
      if ((r1 - r0 + 1) * (c1 - c0 + 1) > MAX_SCAN) return err('#VALUE!');
      for (let r = r0; r <= r1; r++) {
        for (let c = c0; c <= c1; c++) {
          const t = toText(refGet(v.sheet, ctx, r, c), ctx);
          if (typeof t !== 'string') return err(t.v);
          if (!(ignore && t === '')) parts.push(t);
        }
      }
    } else {
      const t = toText(v, ctx);
      if (typeof t !== 'string') return err(t.v);
      if (!(ignore && t === '')) parts.push(t);
    }
  }
  return str(parts.join(delim));
}

function substitute(args: ReadonlyArray<Ast>, ev: Ev, ctx: EvalContext): FValue {
  if (args.length < 3 || args.length > 4) return err('#VALUE!');
  const text = textArg(args, ev, ctx, 0);
  if (typeof text !== 'string') return err(text.v);
  const oldT = textArg(args, ev, ctx, 1);
  if (typeof oldT !== 'string') return err(oldT.v);
  const newT = textArg(args, ev, ctx, 2);
  if (typeof newT !== 'string') return err(newT.v);
  if (oldT === '') return str(text);
  if (args.length === 3) return str(text.split(oldT).join(newT));
  const inst = numArg(args, ev, ctx, 3);
  if (typeof inst !== 'number') return err(inst.e);
  const k = Math.trunc(inst);
  if (k < 1) return err('#VALUE!');
  let idx = -1;
  let count = 0;
  for (;;) {
    idx = text.indexOf(oldT, idx + 1);
    if (idx < 0) return str(text); // fewer than k occurrences ⇒ unchanged
    if (++count === k) return str(text.slice(0, idx) + newT + text.slice(idx + oldT.length));
  }
}

function replaceFn(args: ReadonlyArray<Ast>, ev: Ev, ctx: EvalContext): FValue {
  if (args.length !== 4) return err('#VALUE!');
  const text = textArg(args, ev, ctx, 0);
  if (typeof text !== 'string') return err(text.v);
  const start = numArg(args, ev, ctx, 1);
  if (typeof start !== 'number') return err(start.e);
  const len = numArg(args, ev, ctx, 2);
  if (typeof len !== 'number') return err(len.e);
  const newT = textArg(args, ev, ctx, 3);
  if (typeof newT !== 'string') return err(newT.v);
  const s = Math.trunc(start);
  const l = Math.trunc(len);
  if (s < 1 || l < 0) return err('#VALUE!');
  return str(text.slice(0, s - 1) + newT + text.slice(s - 1 + l));
}

function rept(args: ReadonlyArray<Ast>, ev: Ev, ctx: EvalContext): FValue {
  if (args.length !== 2) return err('#VALUE!');
  const text = textArg(args, ev, ctx, 0);
  if (typeof text !== 'string') return err(text.v);
  const n = numArg(args, ev, ctx, 1);
  if (typeof n !== 'number') return err(n.e);
  const k = Math.trunc(n);
  if (k < 0) return err('#VALUE!');
  if (text.length * k > 32767) return err('#VALUE!'); // Excel's cell text cap
  return str(text.repeat(k));
}

// PROPER: capitalise the first letter of each run of letters, lowercase the rest.
function properCase(s: string): string {
  return s.replace(/\p{L}+/gu, (w) => w[0]!.toUpperCase() + w.slice(1).toLowerCase());
}

// The 256 characters CHAR and CODE count: the code page of Windows.
const WINDOWS_1252 = new TextDecoder('windows-1252').decode(
  Uint8Array.from({ length: 256 }, (_, i) => i),
);

function charFn(args: ReadonlyArray<Ast>, ev: Ev, ctx: EvalContext): FValue {
  if (args.length !== 1) return err('#VALUE!');
  const n = numArg(args, ev, ctx, 0);
  if (typeof n !== 'number') return err(n.e);
  const code = Math.trunc(n);
  if (code < 1 || code > 255) return err('#VALUE!');
  return str(WINDOWS_1252[code]!);
}

function codeFn(args: ReadonlyArray<Ast>, ev: Ev, ctx: EvalContext): FValue {
  const t = textArg(args, ev, ctx, 0);
  if (typeof t !== 'string') return err(t.v);
  if (t.length === 0) return err('#VALUE!');
  const code = WINDOWS_1252.indexOf(t[0]!);
  return num(code < 0 ? 63 : code); // 63: a `?`, for a character the code page has not
}

// CLEAN: drop the non-printing control characters (code < 32).
function stripControl(s: string): string {
  let out = '';
  for (let i = 0; i < s.length; i++) if (s.charCodeAt(i) >= 32) out += s[i];
  return out;
}

function tFn(args: ReadonlyArray<Ast>, ev: Ev, ctx: EvalContext): FValue {
  if (args.length !== 1) return err('#VALUE!');
  const s = deref(ev(args[0]!), ctx);
  if (s.t === 'err') return s;
  return s.t === 'str' ? s : str('');
}

function daysFn(args: ReadonlyArray<Ast>, ev: Ev, ctx: EvalContext): FValue {
  if (args.length !== 2) return err('#VALUE!');
  const end = numArg(args, ev, ctx, 0);
  if (typeof end !== 'number') return err(end.e);
  const start = numArg(args, ev, ctx, 1);
  if (typeof start !== 'number') return err(start.e);
  return num(Math.trunc(end) - Math.trunc(start));
}

// HOUR/MINUTE/SECOND read the time-of-day from a serial's fractional part. A
// whole-day serial (the common cached value) has no time, so all three are 0;
// a TIME()-built fraction decodes back exactly.
function timePart(
  args: ReadonlyArray<Ast>,
  ev: Ev,
  ctx: EvalContext,
  part: 'h' | 'm' | 's',
): FValue {
  if (args.length !== 1) return err('#VALUE!');
  const a = numArg(args, ev, ctx, 0);
  if (typeof a !== 'number') return err(a.e);
  if (a < 0) return err('#NUM!');
  let secs = Math.round((a - Math.floor(a)) * 86400);
  if (secs >= 86400) secs -= 86400;
  if (part === 'h') return num(Math.floor(secs / 3600));
  if (part === 'm') return num(Math.floor(secs / 60) % 60);
  return num(secs % 60);
}

function timeFn(args: ReadonlyArray<Ast>, ev: Ev, ctx: EvalContext): FValue {
  if (args.length !== 3) return err('#VALUE!');
  const h = numArg(args, ev, ctx, 0);
  if (typeof h !== 'number') return err(h.e);
  const m = numArg(args, ev, ctx, 1);
  if (typeof m !== 'number') return err(m.e);
  const s = numArg(args, ev, ctx, 2);
  if (typeof s !== 'number') return err(s.e);
  const total = Math.trunc(h) * 3600 + Math.trunc(m) * 60 + Math.trunc(s);
  return num((((total % 86400) + 86400) % 86400) / 86400); // Excel wraps mod 24h
}

// The Excel WEEKNUM return_type → the weekday (0=Sun…6=Sat) that begins the week.
function weekStartDow(type: number): number | undefined {
  switch (type) {
    case 1:
    case 17:
      return 0; // week begins Sunday
    case 2:
    case 11:
      return 1; // week begins Monday
    case 12:
      return 2;
    case 13:
      return 3;
    case 14:
      return 4;
    case 15:
      return 5;
    case 16:
      return 6;
    default:
      return undefined;
  }
}

function weekNum(args: ReadonlyArray<Ast>, ev: Ev, ctx: EvalContext, iso: boolean): FValue {
  if (args.length < 1 || args.length > 2) return err('#VALUE!');
  const a = numArg(args, ev, ctx, 0);
  if (typeof a !== 'number') return err(a.e);
  if (a < 0) return err('#NUM!');
  const serial = Math.floor(a);
  if (iso) return num(isoWeek(serial, ctx.date1904));
  let type = 1;
  if (args.length === 2) {
    const t = numArg(args, ev, ctx, 1);
    if (typeof t !== 'number') return err(t.e);
    type = Math.trunc(t);
  }
  if (type === 21) return num(isoWeek(serial, ctx.date1904));
  const firstDow = weekStartDow(type);
  if (firstDow === undefined) return err('#NUM!');
  const parts = serialToParts(serial, ctx.date1904);
  const jan1 = serialFromYmd(parts.year, 1, 1, ctx.date1904);
  const jan1Dow = serialToParts(jan1, ctx.date1904).dow;
  const offset = (jan1Dow - firstDow + 7) % 7; // days from the week-start to Jan 1
  const dayOfYear = serial - jan1 + 1; // 1-indexed
  return num(Math.floor((dayOfYear + offset - 1) / 7) + 1);
}

// ISO 8601 week number: weeks start Monday; week 1 holds the year's first
// Thursday. Computed from the Thursday of the target's week (which fixes the year).
function isoWeek(serial: number, date1904: boolean): number {
  const isoDow = (serialToParts(serial, date1904).dow + 6) % 7; // Mon=0…Sun=6
  const thursday = serial - isoDow + 3;
  const ty = serialToParts(thursday, date1904).year;
  const jan1 = serialFromYmd(ty, 1, 1, date1904);
  return Math.floor((thursday - jan1) / 7) + 1;
}

function chooseFn(args: ReadonlyArray<Ast>, ev: Ev, ctx: EvalContext): FValue {
  if (args.length < 2) return err('#VALUE!');
  const i = numArg(args, ev, ctx, 0);
  if (typeof i !== 'number') return err(i.e);
  const k = Math.trunc(i);
  if (k < 1 || k > args.length - 1) return err('#VALUE!');
  return ev(args[k]!);
}

function matchFn(args: ReadonlyArray<Ast>, ev: Ev, ctx: EvalContext): FValue {
  if (args.length < 2 || args.length > 3) return err('#VALUE!');
  const target = deref(ev(args[0]!), ctx);
  if (target.t === 'err') return target;
  const list = listOf(ev(args[1]!, true), ctx);
  if ('v' in list) return err(list.v);
  let type = 1;
  if (args.length === 3) {
    const t = numArg(args, ev, ctx, 2);
    if (typeof t !== 'number') return err(t.e);
    type = Math.sign(t);
  }
  const { length, at } = list;
  if (type >= 0) {
    const found = type === 0 ? findEqual(length, at, target) : findSorted(length, at, target);
    return found < 0 ? err('#N/A') : num(found + 1);
  }
  // −1: the smallest value that is not less, in a list that descends.
  let best = -1;
  for (let i = 0; i < length; i++) {
    const cmp = cmpScalar(at(i), target);
    if (cmp === undefined) continue;
    if (cmp < 0) break;
    best = i;
  }
  return best < 0 ? err('#N/A') : num(best + 1);
}

/** The cells of one row or column, first to last. */
interface List {
  readonly length: number;
  readonly at: (i: number) => Scalar;
}

// A row or a column to search, of a range or of an array.
function listOf(v: FValue, ctx: EvalContext): List | { readonly v: FErr } {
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
function findEqual(length: number, at: (i: number) => Scalar, target: Scalar): number {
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
function findSorted(length: number, at: (i: number) => Scalar, target: Scalar): number {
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

function indexFn(args: ReadonlyArray<Ast>, ev: Ev, ctx: EvalContext): FValue {
  if (args.length < 2 || args.length > 3) return err('#VALUE!');
  const from = ev(args[0]!);
  if (from.t === 'err') return from;
  const range = asRef(from);
  const rect = range?.rect ?? {
    r0: 0,
    c0: 0,
    r1: from.t === 'arr' ? from.rows.length - 1 : 0,
    c1: from.t === 'arr' ? from.rows[0]!.length - 1 : 0,
  };
  const rn = numArg(args, ev, ctx, 1);
  if (typeof rn !== 'number') return err(rn.e);
  let r = Math.trunc(rn);
  let cn = 1;
  if (args.length === 3) {
    const c = numArg(args, ev, ctx, 2);
    if (typeof c !== 'number') return err(c.e);
    cn = Math.trunc(c);
  }
  const rows = rect.r1 - rect.r0 + 1;
  const cols = rect.c1 - rect.c0 + 1;
  // A single index into a one-row range selects the column.
  if (args.length === 2 && rows === 1 && cols > 1) {
    cn = r;
    r = 1;
  }
  if (r < 0 || cn < 0 || r > rows || cn > cols) return err('#REF!');
  if (!range) {
    const rowsOf = from.t === 'arr' ? from.rows : [[deref(from, ctx)]];
    const picked = r === 0 ? rowsOf : [rowsOf[r - 1]!];
    return { t: 'arr', rows: cn === 0 ? picked : picked.map((row) => [row[cn - 1]!]) };
  }
  // 0 takes the whole column, or the whole row.
  return {
    t: 'ref',
    rect: {
      r0: r === 0 ? rect.r0 : rect.r0 + r - 1,
      r1: r === 0 ? rect.r1 : rect.r0 + r - 1,
      c0: cn === 0 ? rect.c0 : rect.c0 + cn - 1,
      c1: cn === 0 ? rect.c1 : rect.c0 + cn - 1,
    },
    ...(range.sheet !== undefined ? { sheet: range.sheet } : {}),
  };
}

function lookupFn(args: ReadonlyArray<Ast>, ev: Ev, ctx: EvalContext, vh: 'v' | 'h'): FValue {
  if (args.length < 3 || args.length > 4) return err('#VALUE!');
  const target = deref(ev(args[0]!), ctx);
  if (target.t === 'err') return target;
  const table = refArg(args[1]!, ev, ctx);
  if ('v' in table) return err(table.v);
  const rect = table.rect;
  const sh = table.sheet;
  const idx = numArg(args, ev, ctx, 2);
  if (typeof idx !== 'number') return err(idx.e);
  const line = Math.trunc(idx);
  let approx = true;
  if (args.length === 4) {
    const b = toBool(ev(args[3]!), ctx);
    if (typeof b === 'string') return err(b);
    approx = b;
  }
  const rows = rect.r1 - rect.r0 + 1;
  const cols = rect.c1 - rect.c0 + 1;
  const vertical = vh === 'v';
  const vecLen = searched(table, ctx, !vertical);
  if (line < 1 || line > (vertical ? cols : rows)) return err('#REF!');
  if (vecLen > MAX_SCAN) {
    ctx.unread?.(TOO_LONG);
    return err('#N/A');
  }
  const keyAt = (i: number): Scalar =>
    vertical ? refGet(sh, ctx, rect.r0 + i, rect.c0) : refGet(sh, ctx, rect.r0, rect.c0 + i);
  const resultAt = (i: number): Scalar =>
    vertical
      ? refGet(sh, ctx, rect.r0 + i, rect.c0 + line - 1)
      : refGet(sh, ctx, rect.r0 + line - 1, rect.c0 + i);
  const found = approx ? findSorted(vecLen, keyAt, target) : findEqual(vecLen, keyAt, target);
  return found < 0 ? err('#N/A') : resultAt(found);
}

// === Wave 4 helpers — broadening the library toward the full CF surface ======

// A two-argument numeric function (ATAN2, LOG-with-base style).
function math2(
  args: ReadonlyArray<Ast>,
  ev: Ev,
  ctx: EvalContext,
  f: (a: number, b: number) => number | FErr,
): FValue {
  if (args.length !== 2) return err('#VALUE!');
  const a = numArg(args, ev, ctx, 0);
  if (typeof a !== 'number') return err(a.e);
  const b = numArg(args, ev, ctx, 1);
  if (typeof b !== 'number') return err(b.e);
  const r = f(a, b);
  if (typeof r === 'string') return err(r);
  return Number.isNaN(r) ? err('#NUM!') : num(r);
}

// LOG(number, [base = 10]).
function logFn(args: ReadonlyArray<Ast>, ev: Ev, ctx: EvalContext): FValue {
  if (args.length < 1 || args.length > 2) return err('#VALUE!');
  const x = numArg(args, ev, ctx, 0);
  if (typeof x !== 'number') return err(x.e);
  let base = 10;
  if (args.length === 2) {
    const b = numArg(args, ev, ctx, 1);
    if (typeof b !== 'number') return err(b.e);
    base = b;
  }
  if (x <= 0 || base <= 0 || base === 1) return err('#NUM!');
  return num(Math.log(x) / Math.log(base));
}

// FACT(n) — n! over the truncated non-negative integer (capped to avoid overflow).
function factFn(args: ReadonlyArray<Ast>, ev: Ev, ctx: EvalContext): FValue {
  if (args.length !== 1) return err('#VALUE!');
  const n = numArg(args, ev, ctx, 0);
  if (typeof n !== 'number') return err(n.e);
  const k = Math.trunc(n);
  if (k < 0 || k > 170) return err('#NUM!');
  let r = 1;
  for (let i = 2; i <= k; i++) r *= i;
  return num(r);
}

// COMBIN(n, k) = C(n,k); PERMUT(n, k) = P(n,k) = n!/(n−k)!.
function combinPermut(args: ReadonlyArray<Ast>, ev: Ev, ctx: EvalContext, perm: boolean): FValue {
  if (args.length !== 2) return err('#VALUE!');
  const nN = numArg(args, ev, ctx, 0);
  if (typeof nN !== 'number') return err(nN.e);
  const kN = numArg(args, ev, ctx, 1);
  if (typeof kN !== 'number') return err(kN.e);
  const n = Math.trunc(nN);
  const k = Math.trunc(kN);
  if (n < 0 || k < 0 || k > n) return err('#NUM!');
  let p = 1;
  for (let i = 0; i < k; i++) p *= n - i;
  if (perm) return num(p);
  let kf = 1;
  for (let i = 2; i <= k; i++) kf *= i;
  return num(Math.round(p / kf));
}

// STDEV/VAR (sample → ÷(n−1), population → ÷n) and the deviation aggregates
// AVEDEV (mean |x−μ|) and DEVSQ (Σ(x−μ)²).
function statSpread(
  args: ReadonlyArray<Ast>,
  ev: Ev,
  ctx: EvalContext,
  kind: 'stdev' | 'var' | 'avedev' | 'devsq',
  sample: boolean,
): FValue {
  const ns = gatherNumbers(args, ev, ctx);
  if (!Array.isArray(ns)) return err(ns);
  const n = ns.length;
  if (n === 0) return err(kind === 'avedev' || kind === 'devsq' ? '#NUM!' : '#DIV/0!');
  if (sample && n < 2) return err('#DIV/0!');
  const mean = ns.reduce((a, b) => a + b, 0) / n;
  if (kind === 'avedev') return num(ns.reduce((a, b) => a + Math.abs(b - mean), 0) / n);
  const ss = ns.reduce((a, b) => a + (b - mean) * (b - mean), 0);
  if (kind === 'devsq') return num(ss);
  const variance = ss / (sample ? n - 1 : n);
  return num(kind === 'var' ? variance : Math.sqrt(variance));
}

// GEOMEAN (all values must be > 0) / HARMEAN.
function geoHarMean(args: ReadonlyArray<Ast>, ev: Ev, ctx: EvalContext, geo: boolean): FValue {
  const ns = gatherNumbers(args, ev, ctx);
  if (!Array.isArray(ns)) return err(ns);
  if (ns.length === 0 || ns.some((x) => x <= 0)) return err('#NUM!');
  if (geo) return num(Math.exp(ns.reduce((a, b) => a + Math.log(b), 0) / ns.length));
  return num(ns.length / ns.reduce((a, b) => a + 1 / b, 0));
}

// AVERAGEA/MAXA/MINA — like AVERAGE/MAX/MIN but text counts as 0 and a logical as
// 1/0, so they enter the count / extent.
function aggregateA(
  args: ReadonlyArray<Ast>,
  ev: Ev,
  ctx: EvalContext,
  kind: 'avg' | 'max' | 'min',
): FValue {
  const ns: Array<number> = [];
  let e: FErr | undefined;
  const take = (s: Scalar): void => {
    if (s.t === 'num') ns.push(s.v);
    else if (s.t === 'bool') ns.push(s.v ? 1 : 0);
    else if (s.t === 'str') ns.push(0);
    else if (s.t === 'err') e ??= s.v;
  };
  for (const a of args) {
    const v = ev(a);
    if (v.t === 'ref') refEach(v, ctx, (_r, _c, s) => take(s));
    else if (v.t === 'arr') arrEach(v.rows, take);
    else {
      // Given directly, a text is the number it spells.
      const n = toNumber(v, ctx);
      take(typeof n === 'string' ? err(n) : num(n));
    }
  }
  if (e) return err(e);
  if (ns.length === 0) return kind === 'avg' ? err('#DIV/0!') : num(0);
  if (kind === 'avg') return num(ns.reduce((a, b) => a + b, 0) / ns.length);
  return num(kind === 'max' ? Math.max(...ns) : Math.min(...ns));
}

// MODE — the most frequent number, ties broken by earliest occurrence; #N/A when
// every value is unique.
function modeFn(args: ReadonlyArray<Ast>, ev: Ev, ctx: EvalContext): FValue {
  const ns = gatherNumbers(args, ev, ctx, 'refused');
  if (!Array.isArray(ns)) return err(ns);
  const counts = new Map<number, number>();
  for (const x of ns) counts.set(x, (counts.get(x) ?? 0) + 1);
  let maxCount = 1;
  for (const c of counts.values()) if (c > maxCount) maxCount = c;
  if (maxCount < 2) return err('#N/A');
  for (const x of ns) if (counts.get(x) === maxCount) return num(x);
  return err('#N/A');
}

// RANK(number, ref, [order]) — order 0/omitted ranks descending (largest = 1).
function rankFn(args: ReadonlyArray<Ast>, ev: Ev, ctx: EvalContext): FValue {
  if (args.length < 2 || args.length > 3) return err('#VALUE!');
  const x = numArg(args, ev, ctx, 0);
  if (typeof x !== 'number') return err(x.e);
  const ns = gatherNumbers([args[1]!], ev, ctx);
  if (!Array.isArray(ns)) return err(ns);
  let asc = false;
  if (args.length === 3) {
    const o = numArg(args, ev, ctx, 2);
    if (typeof o !== 'number') return err(o.e);
    asc = o !== 0;
  }
  if (!ns.includes(x)) return err('#N/A');
  let rank = 1;
  for (const v of ns) if (asc ? v < x : v > x) rank++;
  return num(rank);
}

// PERCENTILE(array, k∈[0,1]) — the inclusive (linear-interpolation) method.
function percentileFn(args: ReadonlyArray<Ast>, ev: Ev, ctx: EvalContext): FValue {
  if (args.length !== 2) return err('#VALUE!');
  const ns = gatherNumbers([args[0]!], ev, ctx);
  if (!Array.isArray(ns)) return err(ns);
  const k = numArg(args, ev, ctx, 1);
  if (typeof k !== 'number') return err(k.e);
  return percentile(ns, k);
}

// QUARTILE(array, q) — q 0..4 maps to the 0/25/50/75/100th percentile.
function quartileFn(args: ReadonlyArray<Ast>, ev: Ev, ctx: EvalContext): FValue {
  if (args.length !== 2) return err('#VALUE!');
  const ns = gatherNumbers([args[0]!], ev, ctx);
  if (!Array.isArray(ns)) return err(ns);
  const q = numArg(args, ev, ctx, 1);
  if (typeof q !== 'number') return err(q.e);
  const qi = Math.trunc(q);
  if (qi < 0 || qi > 4) return err('#NUM!');
  return percentile(ns, qi / 4);
}

function percentile(ns: ReadonlyArray<number>, k: number): FValue {
  if (ns.length === 0 || k < 0 || k > 1) return err('#NUM!');
  const sorted = [...ns].sort((a, b) => a - b);
  const pos = k * (sorted.length - 1);
  const lo = Math.floor(pos);
  const hi = Math.ceil(pos);
  return num(sorted[lo]! + (sorted[hi]! - sorted[lo]!) * (pos - lo));
}

// The reference an argument evaluates to (ROW/COLUMN/ROWS/COLUMNS), else undefined.
function rectArg(arg: Ast, ev: Ev): Rect | undefined {
  const v = ev(arg);
  return v.t === 'ref' ? v.rect : undefined;
}

// ROW([ref]) / COLUMN([ref]): with a reference, the top row/left column (1-based)
// of its rectangle; with no argument, the current cell from the per-cell shift.
function rowColFn(args: ReadonlyArray<Ast>, ev: Ev, shift: Shift, isRow: boolean): FValue {
  if (args.length === 0) {
    const cur = isRow ? shift.curRow : shift.curCol;
    return cur === undefined ? err('#VALUE!') : num(cur + 1);
  }
  if (args.length !== 1) return err('#VALUE!');
  const rect = rectArg(args[0]!, ev);
  return rect ? num((isRow ? rect.r0 : rect.c0) + 1) : err('#VALUE!');
}

// ROWS(ref) / COLUMNS(ref): the height / width of the reference's rectangle.
function rowsColsFn(args: ReadonlyArray<Ast>, ev: Ev, isRows: boolean): FValue {
  if (args.length !== 1) return err('#VALUE!');
  const rect = rectArg(args[0]!, ev);
  if (!rect) return err('#VALUE!');
  return num(isRows ? rect.r1 - rect.r0 + 1 : rect.c1 - rect.c0 + 1);
}

// TYPE: 1 number (and blank), 2 text, 4 logical, 16 error.
function typeFn(args: ReadonlyArray<Ast>, ev: Ev, ctx: EvalContext): FValue {
  if (args.length !== 1) return err('#VALUE!');
  const s = deref(ev(args[0]!), ctx);
  if (s.t === 'str') return num(2);
  if (s.t === 'bool') return num(4);
  if (s.t === 'err') return num(16);
  return num(1);
}

// §18.17.2 ERROR.TYPE — the 1..7 code for an error value; #N/A for a non-error.
const ERROR_TYPE_CODES: Readonly<Record<FErr, number>> = {
  '#NULL!': 1,
  '#DIV/0!': 2,
  '#VALUE!': 3,
  '#REF!': 4,
  '#NAME?': 5,
  '#NUM!': 6,
  '#N/A': 7,
};
function errorTypeFn(args: ReadonlyArray<Ast>, ev: Ev, ctx: EvalContext): FValue {
  if (args.length !== 1) return err('#VALUE!');
  const s = deref(ev(args[0]!), ctx);
  return s.t === 'err' ? num(ERROR_TYPE_CODES[s.v]) : err('#N/A');
}

// UNICHAR(n) → the character for a Unicode code point; UNICODE(text) → the code
// point of the first character.
function unicharFn(args: ReadonlyArray<Ast>, ev: Ev, ctx: EvalContext): FValue {
  if (args.length !== 1) return err('#VALUE!');
  const n = numArg(args, ev, ctx, 0);
  if (typeof n !== 'number') return err(n.e);
  const cp = Math.trunc(n);
  if (cp < 1 || cp > 0x10ffff) return err('#VALUE!');
  return str(String.fromCodePoint(cp));
}
function unicodeFn(args: ReadonlyArray<Ast>, ev: Ev, ctx: EvalContext): FValue {
  const t = textArg(args, ev, ctx, 0);
  if (typeof t !== 'string') return err(t.v);
  if (args.length !== 1 || t.length === 0) return err('#VALUE!');
  return num(t.codePointAt(0)!);
}
