// §21.2.2.39 `c:dateAx` — a category axis in dates: it stands a slot for each
// day, month or year from its first date to its last, whether a category falls
// there or not, and each point at its own date. How far apart the points stand
// is the standard's; which base unit, step and label Office chooses where the
// file states none is not measured yet, and is marked so below.

import type { NameStep } from '@/core/drawingml/chart-axis-labels';
import type { ChartDateAxis, ChartTimeUnit } from '@/core/document-model';
import { excelSerialFromUtcParts, excelSerialToDate, isDateFormat } from '@/core/number-format';

/** The most labels an axis is given, whatever step a file states. */
const MOST_LABELS = 2000;
/** The last serial Excel writes a date for, 31 December 9999. */
const LAST_SERIAL = 2_958_465;

/** The least days a month and a year of units apart can be. */
const SHORTEST: Readonly<Record<ChartTimeUnit, number>> = { days: 1, months: 28, years: 365 };
const MONTHS: Readonly<Record<'months' | 'years', number>> = { months: 1, years: 12 };

/** A date axis from its first unit to its last. */
export interface DateScale {
  readonly base: ChartTimeUnit;
  /** How many units it runs over. */
  readonly count: number;
  /** The unit a category stands in, counted from the first; `undefined` where it has no date or is off the axis. */
  readonly placeOf: (category: number) => number | undefined;
  /** …and where between two units a serial of its own is, on the axis or off it. */
  readonly placeAt: (serial: number) => number;
  /** The categories that stand on it, the earliest first. */
  readonly inOrder: ReadonlyArray<number>;
  /** The date a unit's label prints, as a serial. */
  readonly serialAt: (unit: number) => number;
  /** The steps its labels may stand apart, the closest first; the author's alone where they state one. */
  readonly steps: ReadonlyArray<NameStep>;
}

/**
 * Whether a number is a date's serial.
 *
 * @param n The number.
 * @returns Whether Excel writes a date for it.
 */
export const isSerial = (n: number | undefined): n is number =>
  n !== undefined && Number.isFinite(n) && n >= 0 && n < LAST_SERIAL + 1;

/**
 * The scale of a date axis.
 *
 * @param axis  The axis, a date to each category.
 * @param ahead How many units it runs on past its last date, where the file states no end.
 * @returns The scale, or `undefined` where no category has a date on it.
 */
export function dateScale(axis: ChartDateAxis, ahead = 0): DateScale | undefined {
  const date1904 = axis.date1904 === true;
  const dated = axis.serials.filter(isSerial).map(Math.floor);
  if (dated.length === 0) return undefined;
  const base = axis.baseUnit ?? closestUnit(dated, date1904);
  const unitOf = (serial: number): number => unitIn(base, serial, date1904);
  let first = Infinity;
  let last = -Infinity;
  for (const serial of dated) {
    const unit = unitOf(serial);
    first = Math.min(first, unit);
    last = Math.max(last, unit);
  }
  const from = isSerial(axis.min) ? unitOf(axis.min) : first;
  const to = isSerial(axis.max) ? unitOf(axis.max) : last + ahead;
  // Ends the wrong way round are none.
  if (from <= to) [first, last] = [from, to];
  const count = last - first + 1;

  // A month's label prints its first day, a year's the first of January: not
  // measured in Office; LibreOffice's do.
  const serialOf = (unit: number): number => {
    if (base === 'days') return unit;
    const [year, month] = base === 'years' ? [unit, 0] : [Math.floor(unit / 12), unit % 12];
    return excelSerialFromUtcParts(year, month, 1, date1904);
  };
  const startsAt = excelSerialToDate(base === 'days' ? first : 0, date1904);

  /** The units `every` of `unit` apart from the first on. */
  const stepOf = (every: number, unit: ChartTimeUnit): NameStep | undefined => {
    const at: Array<number> = [];
    if (unit === 'days' || base !== 'days') {
      const months = unit === 'days' ? 0 : MONTHS[unit] * every;
      const by =
        base === 'days' ? every : base === 'months' ? Math.max(1, months) : Math.ceil(months / 12);
      const step = Math.max(1, Math.round(by));
      if (count / step > MOST_LABELS) return undefined;
      for (let u = 0; u < count; u += step) at.push(u);
      return { at, apart: step };
    }
    // Months and years over days fall on the first date's own day, or on the
    // last of a month without it.
    const months = Math.max(1, Math.round(MONTHS[unit] * every));
    if (count / (28 * months) > MOST_LABELS) return undefined;
    for (let k = 0; ; k++) {
      const month = startsAt.getUTCMonth() + k * months;
      const days = new Date(Date.UTC(startsAt.getUTCFullYear(), month + 1, 0)).getUTCDate();
      const u =
        excelSerialFromUtcParts(
          startsAt.getUTCFullYear(),
          month,
          Math.min(startsAt.getUTCDate(), days),
          date1904,
        ) - first;
      if (!(u < count)) break;
      at.push(u);
    }
    return { at, apart: SHORTEST.months * months };
  };

  const stated = axis.majorUnit && stepOf(axis.majorUnit.count, axis.majorUnit.unit);
  const places = axis.serials.map((serial) => {
    if (!isSerial(serial)) return undefined;
    const unit = unitOf(serial) - first;
    return unit >= 0 && unit < count ? unit : undefined;
  });
  // Names closer together than any two points say nothing more: those of weeks
  // begin at seven days, and stand under their points.
  const taken = [...new Set(places.filter((p) => p !== undefined))].sort((a, b) => a - b);
  const apart = taken.reduce((m, p, i) => (i > 0 ? Math.min(m, p - taken[i - 1]!) : m), Infinity);
  const all = STEPS.flatMap(([every, unit]) =>
    SHORTEST[unit] >= SHORTEST[base] ? (stepOf(every, unit) ?? []) : [],
  );
  const closer = all.filter((step) => step.apart <= apart).length;
  return {
    base,
    count,
    placeOf: (category) => places[category],
    placeAt: (serial) => {
      if (base === 'days') return serial - first;
      const unit = unitOf(serial);
      const [from, next] = [serialOf(unit), serialOf(unit + 1)];
      return unit - first + (serial - from) / (next - from);
    },
    inOrder: places
      .flatMap((place, category) => (place === undefined ? [] : [category]))
      .sort((a, b) => axis.serials[a]! - axis.serials[b]! || a - b),
    serialAt: (unit) => serialOf(first + unit),
    steps: stated ? [stated] : all.slice(apart === Infinity ? 0 : Math.max(closer - 1, 0)),
  };
}

/** The steps a calendar is read in. Office's own choice of them is not measured. */
const STEPS: ReadonlyArray<readonly [number, ChartTimeUnit]> = [
  ...[1, 2, 7, 14].map((n) => [n, 'days'] as const),
  ...[1, 2, 3, 6].map((n) => [n, 'months'] as const),
  ...[1, 2, 5, 10, 20, 50, 100, 200, 500, 1000, 2000, 5000].map((n) => [n, 'years'] as const),
];

/** The day, month or year a serial falls in, counted from any one of them. */
function unitIn(unit: ChartTimeUnit, serial: number, date1904: boolean): number {
  if (unit === 'days') return Math.floor(serial);
  const d = excelSerialToDate(Math.floor(serial), date1904);
  return unit === 'years' ? d.getUTCFullYear() : d.getUTCFullYear() * 12 + d.getUTCMonth();
}

/**
 * The base unit where the file states none: the largest its dates stand at
 * least one of apart, and no two of them in the same one, so that each keeps a
 * place of its own. Office writes the one it chose, and tdf165503.xlsx's months
 * and tdf82824.docx's days are these; how it chooses is not measured.
 */
function closestUnit(serials: ReadonlyArray<number>, date1904: boolean): ChartTimeUnit {
  const inOrder = [...new Set(serials)].sort((a, b) => a - b);
  if (inOrder.length < 2) return 'days';
  const apart = (unit: ChartTimeUnit): boolean =>
    inOrder.every((serial, i) => {
      const last = inOrder[i - 1];
      return (
        last === undefined ||
        (serial - last >= SHORTEST[unit] &&
          unitIn(unit, serial, date1904) > unitIn(unit, last, date1904))
      );
    });
  return apart('years') ? 'years' : apart('months') ? 'months' : 'days';
}

/**
 * Whether a number format prints a day, a month or a year: whether the numbers
 * in it are dates to an axis that is to find that out for itself.
 *
 * @param code The format code (§18.8.31).
 * @returns Whether it does; not for a time of day alone.
 */
export function printsDate(code: string | undefined): boolean {
  if (!code || !isDateFormat(code)) return false;
  const letters = code
    .split(';', 1)[0]!
    .replace(/"[^"]*"|\\.|\[[^\]]*\]|general/giu, '')
    .toLowerCase();
  return /[dyeg]|mmm/u.test(letters) || (letters.includes('m') && !/[hs]/u.test(letters));
}
