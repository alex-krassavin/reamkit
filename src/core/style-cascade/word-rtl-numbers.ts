// A right-to-left run's European numbers, set apart as Word sets them.

import type { Run, RunProperties } from '@/core/document-model';
import { wordRtlStretch, wordSameRtlStretch, wordSetsDigitsApart } from '@/core/bidi';

/**
 * The parts a run may have and still be split: one that is more than its text
 * (a note's mark, a field, a bullet, a picture, a comment's anchor) is set
 * whole. A list's number is split as a run is: its pieces are the marker's,
 * and the script its level writes.
 */
const SPLITTABLE: ReadonlySet<string> = new Set([
  'text',
  'properties',
  'href',
  'native',
  'listMarker',
  'listMarkerLetters',
]);

/**
 * Whether Word sets a run's European digits apart: by its complex-script
 * language (see `wordSetsDigitsApart`), but a list's number by the script its
 * level writes, whatever the language: an Arabic, Thai or Hindi level's apart,
 * a Hebrew level's not. Word draws the "3" of an `arabicAlpha` level's "3.س."
 * in Courier New under he-IL, and of a `hebrew1` level's "3.ג." in Arial
 * under no language (our probes lvq1 and lvq2, 21.12, and opn, 22.12).
 */
function digitsApart(run: Run): boolean {
  const letters = run.listMarkerLetters;
  if (letters !== undefined) return letters !== 'hebrew';
  return wordSetsDigitsApart(run.properties.bidiLang);
}

const HYPHEN_MINUS = 0x2d;
const OBJECT_REPLACEMENT = 0xfffc;

/** Whether a run's resolved types resolve a number: European or Arabic. */
const isNumber = (type: string | undefined): boolean => type === 'EN' || type === 'AN';

/** Whether a code point is a European digit, 0 to 9. */
const isEuropeanDigit = (cp: number): boolean => cp >= 0x30 && cp <= 0x39;

/** Whether a code point is a fullwidth digit, ０ to ９. */
const isFullwidthDigit = (cp: number): boolean => cp >= 0xff10 && cp <= 0xff19;

/** The slot a number's character is drawn in: a European digit's, a fullwidth one's. */
type NumberSlot = 'ascii' | 'eastAsia';

/** Whether a code point is an Arabic-Indic digit, of Arabic or of Persian and Urdu. */
const isArabicIndicDigit = (cp: number): boolean =>
  (cp >= 0x660 && cp <= 0x669) || (cp >= 0x6f0 && cp <= 0x6f9);

/**
 * Whether a run is a note's mark, as Word sets one: a `w:footnoteReference`
 * or `w:endnoteReference` in the text, a `w:footnoteRef` or `w:endnoteRef` in
 * the note's own; not a mark of the author's own (`w:customMarkFollows`).
 *
 * @param run The run.
 * @returns Whether it is one.
 */
export function isWordNoteMark(run: Run): boolean {
  return (
    (run.footnoteRef !== undefined || run.endnoteRef !== undefined || run.noteNumber === true) &&
    run.customMark !== true
  );
}

/** Whether a run is a page-number field's result (`PAGE`, `NUMPAGES`). */
const isPageField = (run: Run): boolean => run.field !== undefined;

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
 * and the "-" of "ש 1-2" in Arial. A no-break space keeps no number whole, nor
 * a solidus under the languages Word splits one at (see `wordRtlStretch`), nor
 * anything before or after one read as Arabic.
 *
 * Not where the run's complex-script language is Hebrew or Yiddish (see
 * `wordSetsDigitsApart`) or the list level it numbers writes Hebrew letters
 * (see `Run.listMarkerLetters`), and not after a Latin letter of the stretch: such a
 * number is the letter's (rule W7), and "a 123" and "a1b2c3" are Arial's
 * whole. Arabic-Indic digits and superscript ones stay in the complex-script
 * face, and so do the blanks between numbers. Fullwidth digits of a number,
 * "１２３", Word draws in the run's East Asian face, MS Gothic where the run
 * names none (cd2): split off so, marked `eastAsianNumber`.
 *
 * A note's mark in a run marked `w:rtl` or `w:cs` is marked `europeanNumber`
 * whole, in any language: Word draws "12" in Courier New under ar-SA and
 * he-IL alike, at the run's complex-script size and cut. A `PAGE` or
 * `NUMPAGES` field's result of European digits is marked so whole where the
 * run's digits are drawn so, as a number of its stretch: Word draws a page's
 * "56" in Courier New under ar-SA and no language, in Arial under he-IL, in
 * the text and in a footer alike (our probes nf1 and nf2, 20.12).
 *
 * A run's properties are read as resolved: the reader's, which the cascade
 * resolved already. A run split once is split no further: the same runs read
 * again are given back.
 *
 * @param runs The paragraph's runs, in order.
 * @returns The runs, those numbers split off; `runs` itself when none is.
 */
export function withWordRtlNumbers(runs: ReadonlyArray<Run>): ReadonlyArray<Run> {
  const complex = (run: Run): boolean =>
    run.properties.rtl === true || run.properties.complexScript === true;
  if (!runs.some((run) => run.properties.rtl === true || (isWordNoteMark(run) && complex(run)))) {
    return runs;
  }
  // The slot each code point of each run is drawn in as a number's, by run.
  const marks: Array<Array<NumberSlot | undefined> | undefined> = runs.map(() => undefined);
  const mark = ([run, at]: readonly [number, number], slot: NumberSlot): void => {
    (marks[run] ??= new Array<NumberSlot | undefined>([...runs[run]!.text].length))[at] = slot;
  };
  // The runs drawn in the ascii face whole: a note's mark, a page number.
  const whole = runs.map((run) => isWordNoteMark(run) && complex(run));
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
      // A change of language starts the stretch anew (see `wordSameRtlStretch`).
      if (!first && !wordSameRtlStretch(lang, run.properties.bidiLang)) break;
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
    const { types } = wordRtlStretch(codePoints, lang, marker);
    // A position may take the ascii face: its run is split, in a language
    // whose digits Word sets apart.
    const may = (k: number): boolean => {
      const run = owners[k]![0];
      return splittable[run]! && digitsApart(runs[run]!);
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
      for (let m = k; m < end; m++) {
        const cp = codePoints[m]!;
        if (!may(m)) continue;
        if (isFullwidthDigit(cp)) mark(owners[m]!, 'eastAsia');
        else if (european && cp !== HYPHEN_MINUS && !isArabicIndicDigit(cp)) {
          mark(owners[m]!, 'ascii');
        }
      }
      k = end;
    }
    // A page number of European digits, each of them a number of the stretch.
    for (let m = 0; m < codePoints.length; ) {
      const run = owners[m]![0];
      let end = m;
      while (end < codePoints.length && owners[end]![0] === run) end++;
      const digits = codePoints.slice(m, end).every((cp, d) => {
        return isEuropeanDigit(cp) && isNumber(types[m + d]);
      });
      if (
        isPageField(runs[run]!) &&
        digits &&
        wordSetsDigitsApart(runs[run]!.properties.bidiLang)
      ) {
        whole[run] = true;
      }
      m = end;
    }
  }
  let out: Array<Run> | undefined;
  runs.forEach((run, r) => {
    const pieces =
      whole[r] === true
        ? run.properties.europeanNumber === true
          ? undefined
          : [marked(run, run.text, 'ascii')]
        : piecesOf(run, marks[r]);
    if (pieces !== undefined) out ??= runs.slice(0, r);
    out?.push(...(pieces ?? [run]));
  });
  return out ?? runs;
}

/**
 * A run cut where its numbers start and end, each number's piece marked with
 * the slot it is drawn in; or `undefined` where it stays as it is.
 *
 * @param run   The run.
 * @param marks The slot each of its code points is drawn in as a number's.
 * @returns Its pieces, in order.
 */
function piecesOf(
  run: Run,
  marks: ReadonlyArray<NumberSlot | undefined> | undefined,
): Array<Run> | undefined {
  const was = slotOf(run.properties);
  const chars = [...run.text];
  const at = (k: number): NumberSlot | undefined => marks?.[k];
  if (chars.every((_, k) => at(k) === was)) return undefined;
  const pieces: Array<Run> = [];
  let start = 0;
  for (let k = 1; k <= chars.length; k++) {
    if (k < chars.length && at(k) === at(start)) continue;
    pieces.push(marked(run, chars.slice(start, k).join(''), at(start)));
    start = k;
  }
  return pieces;
}

/** The slot a run's properties mark it a number of, if any. */
function slotOf(properties: RunProperties): NumberSlot | undefined {
  if (properties.europeanNumber === true) return 'ascii';
  return properties.eastAsianNumber === true ? 'eastAsia' : undefined;
}

/** `text` of `run`, marked a number of the slot given, or of none. */
function marked(run: Run, text: string, slot: NumberSlot | undefined): Run {
  const { europeanNumber: _european, eastAsianNumber: _eastAsian, ...plain } = run.properties;
  const properties: RunProperties =
    slot === 'ascii'
      ? { ...plain, europeanNumber: true }
      : slot === 'eastAsia'
        ? { ...plain, eastAsianNumber: true }
        : plain;
  return { ...run, text, properties };
}
