/**
 * What a series says of its points beside them: the curve that runs through them
 * (§21.2.2.211 `c:trendline`), with its equation, and how far each may be off
 * (§21.2.2.55 `c:errBars`). As Excel for Mac prints our probe ch7a; LibreOffice reckons
 * a deviation over all the points and words an equation its own way.
 */
import type { ChartErrorBars, ChartTrendline } from '@/core/document-model';
import { generalToWidth } from '@/core/number-format';

type Point = readonly [number, number];

/** A piece of a line of words; an exponent stands raised. */
export interface EquationPiece {
  readonly text: string;
  readonly raised?: true;
}

/** A curve through a series' points. */
export interface Trend {
  /** Where it runs, from its least x to its greatest. */
  readonly points: ReadonlyArray<Point>;
  /** What it is, term by term; none for a moving average. */
  readonly terms?: TrendTerms;
  /** How much of the points' spread it accounts for; none where they do not spread. */
  readonly rSquared?: number;
}

/** The numbers of a curve's equation. */
type TrendTerms =
  /** `y = c₀ + c₁x + c₂x² …` */
  | { readonly of: 'powers'; readonly by: ReadonlyArray<number> }
  /** `y = c·e^(bx)`, `y = c·x^b`, `y = b·ln x + c` */
  | { readonly of: 'exp' | 'power' | 'log'; readonly c: number; readonly b: number };

/** How many stretches a curve is drawn in, as LibreOffice's are. */
const CURVE_STEPS = 100;
/** What a term may add to a value, as a share of the greatest, and still be no more than rounding. */
const NOISE = 1e-10;

/** The sum of a product, item by item. */
const dot = (a: ReadonlyArray<number>, b: ReadonlyArray<number>): number =>
  a.reduce((sum, v, i) => sum + v * b[i]!, 0);

/**
 * What each of `columns` is taken times to come closest to `ys` together, by the least
 * squares: a column that the ones before it make up is taken no times.
 */
function leastSquares(
  columns: ReadonlyArray<ReadonlyArray<number>>,
  ys: ReadonlyArray<number>,
): Array<number> {
  const across: Array<ReadonlyArray<number>> = [];
  const upper = columns.map((column, k) => {
    let rest = [...column];
    const row = new Array<number>(columns.length).fill(0);
    // Twice over: once leaves too much of the others where they are nearly alike.
    for (let pass = 0; pass < 2; pass++) {
      for (let j = 0; j < k; j++) {
        const share = dot(across[j]!, rest);
        row[j]! += share;
        rest = rest.map((v, i) => v - share * across[j]![i]!);
      }
    }
    const length = Math.sqrt(dot(rest, rest));
    const isNew = length > 1e-10 * Math.sqrt(dot(column, column));
    row[k] = isNew ? length : 0;
    across.push(rest.map((v) => (isNew ? v / length : 0)));
    return row;
  });
  const times = new Array<number>(columns.length).fill(0);
  for (let k = columns.length - 1; k >= 0; k--) {
    if (upper[k]![k] === 0) continue;
    let left = dot(across[k]!, ys);
    for (let j = k + 1; j < columns.length; j++) left -= upper[j]![k]! * times[j]!;
    times[k] = left / upper[k]![k]!;
  }
  return times;
}

/** A polynomial's value at `x`, its coefficients from the constant up. */
const polynomial = (by: ReadonlyArray<number>, x: number): number =>
  by.reduceRight((sum, c) => sum * x + c, 0);

/** How much of the spread of `ys` round their mean, or round `about`, is that of `at` them. */
function shareTold(
  ys: ReadonlyArray<number>,
  told: ReadonlyArray<number>,
  about: number | undefined,
): number | undefined {
  const middle = about ?? ys.reduce((sum, y) => sum + y, 0) / ys.length;
  const spread = ys.reduce((sum, y) => sum + (y - middle) ** 2, 0);
  const off = ys.reduce((sum, y, i) => sum + (y - told[i]!) ** 2, 0);
  return spread > 0 ? Math.max(0, 1 - off / spread) : undefined;
}

/** The curve of a polynomial of `order`, through `intercept` where the file states one. */
function polynomialFit(
  points: ReadonlyArray<Point>,
  order: number,
  intercept: number | undefined,
): {
  readonly at: (x: number) => number;
  readonly by: ReadonlyArray<number>;
  readonly r2?: number;
} {
  const xs = points.map(([x]) => x);
  const ys = points.map(([, y]) => y);
  // Round the middle of the x values and in shares of their reach, or powers of dates are all alike.
  const [low, high] = [Math.min(...xs), Math.max(...xs)];
  const middle = intercept === undefined ? (low + high) / 2 : 0;
  const reach = Math.max(high - middle, middle - low) || 1;
  const from = intercept === undefined ? 0 : 1;
  const columns = Array.from({ length: order + 1 - from }, (_, k) =>
    xs.map((x) => ((x - middle) / reach) ** (k + from)),
  );
  const times = leastSquares(
    columns,
    ys.map((y) => y - (intercept ?? 0)),
  );
  const own = intercept === undefined ? times : [intercept, ...times];
  const at = (x: number): number => polynomial(own, (x - middle) / reach);
  // The same in powers of x itself.
  const by = own.reduceRight<Array<number>>((sum, c) => {
    const next = new Array<number>(sum.length + 1).fill(0);
    sum.forEach((v, k) => {
      next[k]! -= (v * middle) / reach;
      next[k + 1]! += v / reach;
    });
    next[0]! += c;
    return next;
  }, []);
  const most = Math.max(...ys.map(Math.abs));
  const farthest = Math.max(Math.abs(low), Math.abs(high));
  const r2 = shareTold(ys, xs.map(at), intercept);
  return {
    at,
    by: by.slice(0, order + 1).map((c, k) => (Math.abs(c) * farthest ** k > NOISE * most ? c : 0)),
    ...(r2 === undefined ? {} : { r2 }),
  };
}

/**
 * The square of how a curve's values go with those it is drawn through: 1 where they are all on
 * it, 0 where it is level, and none where the values are all alike.
 */
function goTogether(ys: ReadonlyArray<number>, told: ReadonlyArray<number>): number | undefined {
  // In shares of the greatest, or the squares of large values are none.
  const apart = (row: ReadonlyArray<number>): ReadonlyArray<number> => {
    const most = Math.max(...row.map(Math.abs)) || 1;
    const mean = row.reduce((sum, v) => sum + v / most, 0) / row.length;
    return row.map((v) => v / most - mean);
  };
  const [p, q] = [apart(ys), apart(told)];
  if (!(dot(p, p) > 0)) return undefined;
  // What a level curve's values differ by is rounding, which may go with anything.
  if (q.every((v) => Math.abs(v) < NOISE)) return 0;
  return dot(p, q) ** 2 / (dot(p, p) * dot(q, q));
}

/** The mean of the last few points at each that has so many up to it. */
function movingAverage(points: ReadonlyArray<Point>, period: number): Trend | undefined {
  const means = points.flatMap(([x], i): ReadonlyArray<Point> => {
    if (i < period - 1) return [];
    const last = points.slice(i - period + 1, i + 1);
    return [[x, last.reduce((sum, [, y]) => sum + y, 0) / period]];
  });
  return means.length > 0 ? { points: means } : undefined;
}

/**
 * The curve a trend line draws through points, as Microsoft words its kinds: by the least
 * squares; an exponential, a power and a logarithm by those of the logarithms they are
 * straight in. The R² of the first two is not of those logarithms: Excel for Mac prints how
 * the values go with the curve's own at the same places, squared (our probe ch23).
 *
 * @param line          What the file says of it.
 * @param points        The series' points, in their order; those that do not plot left out.
 * @param byLibreOffice Whether its R² is LibreOffice's, that of the logarithms.
 * @returns The curve, or `undefined` where there is none: too few points, some whose
 *          logarithm it needs and which have none, or numbers too great to square.
 */
export function trendThrough(
  line: ChartTrendline,
  points: ReadonlyArray<Point>,
  byLibreOffice = false,
): Trend | undefined {
  if (line.kind === 'movingAvg') return movingAverage(points, Math.max(2, line.period ?? 2));
  const xs = points.map(([x]) => x);
  const [low, high] = [Math.min(...xs), Math.max(...xs)];
  if (points.length < 2 || !(high > low)) return undefined;
  const byLogX = line.kind === 'log' || line.kind === 'power';
  const byLogY = line.kind === 'exp' || line.kind === 'power';
  if (points.some(([x, y]) => (byLogX && !(x > 0)) || (byLogY && !(y > 0)))) return undefined;
  const [backward, forward] = [Math.max(0, line.backward ?? 0), Math.max(0, line.forward ?? 0)];
  const from = byLogX && low - backward <= 0 ? low : low - backward;
  const to = high + forward;
  const over = (at: (x: number) => number, steps: number): ReadonlyArray<Point> =>
    Array.from({ length: steps + 1 }, (_, k) => {
      const x = from + ((to - from) * k) / steps;
      return [x, at(x)] as const;
    }).filter(([, y]) => Number.isFinite(y));
  if (line.kind === 'linear' || line.kind === 'poly') {
    const asked = line.kind === 'linear' ? 1 : Math.min(6, Math.max(2, line.order ?? 2));
    const order = Math.min(asked, new Set(xs).size - (line.intercept === undefined ? 1 : 0));
    const { at, by, r2 } = polynomialFit(points, order, line.intercept);
    if (!Number.isFinite(at(low)) || !Number.isFinite(at(high))) return undefined;
    return {
      points: over(at, order === 1 ? 1 : CURVE_STEPS),
      terms: { of: 'powers', by },
      ...(r2 === undefined ? {} : { rSquared: r2 }),
    };
  }
  const { kind, intercept } = line;
  const straight = points.map(
    ([x, y]): Point => [byLogX ? Math.log(x) : x, byLogY ? Math.log(y) : y],
  );
  // Only an exponential's may be stated: where it crosses the value axis.
  const stated = kind === 'exp' && intercept !== undefined && intercept > 0;
  const fit = polynomialFit(straight, 1, stated ? Math.log(intercept) : undefined);
  const [first = 0, b = 0] = fit.by;
  const c = byLogY ? Math.exp(first) : first;
  const at = (x: number): number => {
    const told = fit.at(byLogX ? Math.log(x) : x);
    return byLogY ? Math.exp(told) : told;
  };
  if (!Number.isFinite(at(low)) || !Number.isFinite(at(high))) return undefined;
  const r2 =
    byLogY && !byLibreOffice
      ? goTogether(
          points.map(([, y]) => y),
          xs.map(at),
        )
      : fit.r2;
  return {
    points: over(at, CURVE_STEPS),
    terms: { of: kind, c, b },
    ...(r2 === undefined ? {} : { rSquared: r2 }),
  };
}

// ── words ──────────────────────────────────────────────────────────────────

/** What Excel gives a number of an equation that states no format: five digits and a point. */
const EQUATION_CHARS = 6;

/** A number of an equation in General: 0.7212, 2.4823, 3E-14. */
export const equationNumber = (value: number): string =>
  generalToWidth(String(value), (text) => text.replace('-', '').length <= EQUATION_CHARS);

/** One term after another, each with its sign: the first's before it, another's between them. */
function signed(
  terms: ReadonlyArray<{ readonly times: number; readonly rest: ReadonlyArray<EquationPiece> }>,
  write: (value: number) => string,
  { gap = '', minus = '-' }: { readonly gap?: string; readonly minus?: string } = {},
): ReadonlyArray<EquationPiece> {
  const shown = terms.filter(({ times }) => times !== 0);
  if (shown.length === 0) return [{ text: write(0) }];
  return shown.flatMap(({ times, rest }, k) => {
    const sign = times < 0 ? (k > 0 ? ` ${minus} ` : minus) : k > 0 ? ' + ' : '';
    const number = write(Math.abs(times));
    // One time something is that itself.
    const said = rest.length > 0 && number === '1' ? '' : rest.length > 0 ? number + gap : number;
    const [first, ...others] = rest;
    return [{ text: sign + said + (first?.text ?? '') }, ...others];
  });
}

/** `x` to the power of `k`. */
const powerOfX = (k: number): ReadonlyArray<EquationPiece> =>
  k === 0 ? [] : k === 1 ? [{ text: 'x' }] : [{ text: 'x' }, { text: String(k), raised: true }];

/**
 * A curve's equation, as Excel words it: `y = 1.5x + 1.3`, its exponents raised.
 *
 * @param terms Its numbers.
 * @param write What writes a number.
 */
export function equationOf(
  terms: TrendTerms,
  write: (value: number) => string,
): ReadonlyArray<EquationPiece> {
  const head = { text: 'y = ' };
  if (terms.of === 'powers') {
    const falling = terms.by.map((times, k) => ({ times, rest: powerOfX(k) })).reverse();
    return joined([head, ...signed(falling, write)]);
  }
  const { c, b } = terms;
  if (terms.of === 'log') {
    const said = [
      { times: b, rest: [{ text: 'ln(x)' }] },
      { times: c, rest: [] },
    ];
    return joined([head, ...signed(said, write)]);
  }
  if (terms.of === 'power')
    return joined([
      head,
      ...signed([{ times: c, rest: [{ text: 'x' }, { text: write(b), raised: true }] }], write),
    ]);
  const [power] = signed([{ times: b, rest: [{ text: 'x' }] }], write);
  return joined([
    head,
    ...signed([{ times: c, rest: [{ text: 'e' }, { text: power!.text, raised: true }] }], write),
  ]);
}

/** Pieces that stand alike, one after another, as one. */
const joined = (pieces: ReadonlyArray<EquationPiece>): ReadonlyArray<EquationPiece> =>
  pieces.reduce<Array<EquationPiece>>((all, piece) => {
    const last = all.at(-1);
    if (last && last.raised === piece.raised)
      all[all.length - 1] = { ...last, text: last.text + piece.text };
    else all.push(piece);
    return all;
  }, []);

const RAISED_DIGITS = ['⁰', '¹', '²', '³', '⁴', '⁵', '⁶'];

/** …and as LibreOffice words it: `f(x) = 1.5 x + 1.3`, in one line of plain characters. */
export function plainEquationOf(terms: TrendTerms, write: (value: number) => string): string {
  const looks = { gap: ' ', minus: '−' };
  const said = (pieces: ReadonlyArray<EquationPiece>): string =>
    `f(x) = ${pieces.map(({ text }) => text).join('')}`;
  if (terms.of === 'powers') {
    const falling = terms.by.map((times, k) => ({
      times,
      rest: k === 0 ? [] : [{ text: k === 1 ? 'x' : `x${RAISED_DIGITS[k]}` }],
    }));
    return said(signed(falling.reverse(), write, looks));
  }
  const { c, b } = terms;
  if (terms.of === 'log') {
    const rest = [{ text: 'ln(x)' }];
    return said(
      signed(
        [
          { times: b, rest },
          { times: c, rest: [] },
        ],
        write,
        looks,
      ),
    );
  }
  const power = b < 0 ? `−${write(-b)}` : write(b);
  const rest = [{ text: terms.of === 'power' ? `x^${power}` : `exp( ${power} x )` }];
  return said(signed([{ times: c, rest }], write, looks));
}

const NAMES = {
  linear: ['Linear', 'Linear'],
  exp: ['Expon.', 'Exponential'],
  log: ['Log.', 'Logarithmic'],
  power: ['Power', 'Power'],
  poly: ['Poly.', 'Polynomial'],
  movingAvg: ['Mov. Avg.', 'Moving average'],
} as const satisfies Record<ChartTrendline['kind'], readonly [string, string]>;

/**
 * What the legend calls a trend line.
 *
 * @param line          The line.
 * @param series        Its series' name.
 * @param byLibreOffice Whether LibreOffice is followed.
 */
export function trendName(line: ChartTrendline, series: string, byLibreOffice = false): string {
  if (line.name) return line.name;
  const kind = NAMES[line.kind][byLibreOffice ? 1 : 0];
  const many = line.kind === 'movingAvg' && !byLibreOffice ? `${line.period ?? 2} per. ` : '';
  return `${many}${kind} (${series})`;
}

// ── error bars ─────────────────────────────────────────────────────────────

/** Between what values an error bar runs, and which it is one of: that of its point, or the mean. */
export interface ErrorReach {
  readonly from: number;
  readonly middle: number;
  readonly to: number;
}

/**
 * How far each of a series' error bars reaches. A standard deviation hangs on the mean of
 * the values, whatever its point's: so Excel and LibreOffice draw it.
 *
 * @param bars          The error bars.
 * @param values        The values of the points that plot, along the bars.
 * @param byLibreOffice Whether LibreOffice is followed, which takes the points for all there are.
 * @returns The reach of the bar of a point, by its index and its value.
 */
export function errorSpans(
  bars: ChartErrorBars,
  values: ReadonlyArray<number>,
  byLibreOffice = false,
): (idx: number, value: number) => ErrorReach {
  const { by, ends, value: said } = bars;
  const count = values.length;
  const mean = values.reduce((sum, v) => sum + v, 0) / Math.max(1, count);
  const squares = values.reduce((sum, v) => sum + (v - mean) ** 2, 0);
  const deviation = Math.sqrt(squares / Math.max(1, byLibreOffice ? count : count - 1));
  const amount = (own: ReadonlyArray<number> | undefined, idx: number, value: number): number => {
    if (by === 'custom') return Math.max(0, own?.[own.length === 1 ? 0 : idx] ?? 0);
    if (by === 'percent') return (Math.abs(value) * Math.max(0, said ?? 0)) / 100;
    if (by === 'deviation') return deviation * Math.max(0, said ?? 1);
    if (by === 'error') return deviation / Math.sqrt(Math.max(1, count));
    return Math.max(0, said ?? 0);
  };
  return (idx, value) => {
    const middle = by === 'deviation' ? mean : value;
    return {
      from: ends === 'plus' ? middle : middle - amount(bars.minus, idx, value),
      middle,
      to: ends === 'minus' ? middle : middle + amount(bars.plus, idx, value),
    };
  };
}
