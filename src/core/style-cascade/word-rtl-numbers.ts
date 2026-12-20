// A right-to-left run's European numbers, set apart as Word sets them.

import type { Run, RunProperties } from '@/core/document-model';
import { wordRtlStretch, wordSetsDigitsApart } from '@/core/bidi';

/**
 * The parts a run may have and still be split: one that is more than its text
 * (a note's mark, a field, a bullet, a picture, a comment's anchor) is set
 * whole. A list's number is split as a run is: its pieces are the marker's.
 */
const SPLITTABLE: ReadonlySet<string> = new Set([
  'text',
  'properties',
  'href',
  'native',
  'listMarker',
]);

const HYPHEN_MINUS = 0x2d;
const OBJECT_REPLACEMENT = 0xfffc;

/** Whether a run's resolved types resolve a number: European or Arabic. */
const isNumber = (type: string | undefined): boolean => type === 'EN' || type === 'AN';

/** Whether a code point is a European digit, 0 to 9. */
const isEuropeanDigit = (cp: number): boolean => cp >= 0x30 && cp <= 0x39;

/** Whether a code point is an Arabic-Indic digit, of Arabic or of Persian and Urdu. */
const isArabicIndicDigit = (cp: number): boolean =>
  (cp >= 0x660 && cp <= 0x669) || (cp >= 0x6f0 && cp <= 0x6f9);

/**
 * A paragraph's runs with each European number of a right-to-left run split
 * off into a run of its own, marked `europeanNumber`: Word draws it in the
 * run's ascii face, every character of it, where the rest of the run is in its
 * complex-script one (our probes cd1 to cd4, 20.12).
 *
 * A number is one as Word reads the run's stretch of right-to-left runs (see
 * `wordRtlStretch`): its digits 0 to 9, and the signs and separators the
 * bidi rules keep whole with them — a colon, a full stop or a comma between
 * two of its digits, ٫ and ٬; after a Hebrew letter a plus between, a $, #, %,
 * ‰ or ° beside — all but a hyphen-minus, which Word draws in the
 * complex-script face though it keeps "1-2" whole. Word sets "ש 1,234.56",
 * "ש 1+2", "ש 5%" and "ש $5" in Courier New where the run's cs font is Arial,
 * and the "-" of "ש 1-2" in Arial. Neither a no-break space nor a solidus
 * keeps a number whole, nor anything before or after one read as Arabic.
 *
 * Not where the run's complex-script language is Hebrew or Yiddish (see
 * `wordSetsDigitsApart`), and not after a Latin letter of the stretch: such a
 * number is the letter's (rule W7), and "a 123" and "a1b2c3" are Arial's
 * whole. Arabic-Indic digits and superscript ones stay in the complex-script
 * face, and so do the blanks between numbers.
 *
 * A run's properties are read as resolved: the reader's, which the cascade
 * resolved already. A run split once is split no further: the same runs read
 * again are given back.
 *
 * @param runs The paragraph's runs, in order.
 * @returns The runs, those numbers split off; `runs` itself when none is.
 */
export function withWordRtlNumbers(runs: ReadonlyArray<Run>): ReadonlyArray<Run> {
  if (!runs.some((run) => run.properties.rtl === true)) return runs;
  // Whether each code point of each run is a number's, by run.
  const marks: Array<Array<boolean> | undefined> = runs.map(() => undefined);
  const splittable = runs.map((run) => Object.keys(run).every((key) => SPLITTABLE.has(key)));
  let i = 0;
  while (i < runs.length) {
    if (runs[i]!.properties.rtl !== true) {
      i++;
      continue;
    }
    // A stretch of consecutive right-to-left runs, as the layout reads one: a
    // run with no text joins none and splits none.
    const codePoints: Array<number> = [];
    const owners: Array<[run: number, at: number]> = [];
    let lang: string | undefined;
    let first = true;
    // A list's marker is a stretch of its own, as the layout reads it.
    let marker = false;
    for (; i < runs.length; i++) {
      const run = runs[i]!;
      const object = run.inlineImage !== undefined || run.math !== undefined;
      const cps = object ? [OBJECT_REPLACEMENT] : [...run.text].map((c) => c.codePointAt(0)!);
      if (cps.length === 0) continue;
      if (run.properties.rtl !== true) break;
      if (!first && (run.listMarker === true) !== marker) break;
      if (first) {
        lang = run.properties.bidiLang;
        marker = run.listMarker === true;
      }
      first = false;
      cps.forEach((cp, at) => {
        codePoints.push(cp);
        owners.push([i, at]);
      });
    }
    const { types } = wordRtlStretch(codePoints, lang);
    // A position may take the ascii face: its run is split, in a language
    // whose digits Word sets apart.
    const may = (k: number): boolean => {
      const run = owners[k]![0];
      return splittable[run]! && wordSetsDigitsApart(runs[run]!.properties.bidiLang);
    };
    // Each stretch of numbers the bidi rules keep together, set apart where it
    // holds a European digit.
    let k = 0;
    while (k < codePoints.length) {
      if (!isNumber(types[k])) {
        k++;
        continue;
      }
      let end = k;
      while (end < codePoints.length && isNumber(types[end])) end++;
      let european = false;
      for (let m = k; m < end; m++) if (isEuropeanDigit(codePoints[m]!) && may(m)) european = true;
      if (european) {
        for (let m = k; m < end; m++) {
          const cp = codePoints[m]!;
          if (cp === HYPHEN_MINUS || isArabicIndicDigit(cp) || !may(m)) continue;
          const [run, at] = owners[m]!;
          (marks[run] ??= new Array<boolean>([...runs[run]!.text].length).fill(false))[at] = true;
        }
      }
      k = end;
    }
  }
  let out: Array<Run> | undefined;
  runs.forEach((run, r) => {
    const pieces = piecesOf(run, marks[r]);
    if (pieces !== undefined) out ??= runs.slice(0, r);
    out?.push(...(pieces ?? [run]));
  });
  return out ?? runs;
}

/**
 * A run cut where its numbers start and end, each number's piece marked; or
 * `undefined` where it stays as it is.
 *
 * @param run   The run.
 * @param marks Whether each of its code points is a number's.
 * @returns Its pieces, in order.
 */
function piecesOf(run: Run, marks: ReadonlyArray<boolean> | undefined): Array<Run> | undefined {
  const was = run.properties.europeanNumber === true;
  if (marks === undefined || !marks.includes(true)) {
    return was ? [{ ...run, properties: plain(run.properties) }] : undefined;
  }
  if (!marks.includes(false)) return was ? undefined : [marked(run, run.text)];
  const chars = [...run.text];
  const pieces: Array<Run> = [];
  let start = 0;
  for (let k = 1; k <= chars.length; k++) {
    if (k < chars.length && marks[k] === marks[start]) continue;
    const text = chars.slice(start, k).join('');
    pieces.push(
      marks[start] === true
        ? marked(run, text)
        : { ...run, text, properties: plain(run.properties) },
    );
    start = k;
  }
  return pieces;
}

/** `text` of `run`, marked a number of it. */
function marked(run: Run, text: string): Run {
  const properties: RunProperties = { ...run.properties, europeanNumber: true };
  return { ...run, text, properties };
}

/** `properties` without the mark of a number. */
function plain(properties: RunProperties): RunProperties {
  if (properties.europeanNumber !== true) return properties;
  const { europeanNumber: _number, ...rest } = properties;
  return rest;
}
