// A Word document's runs split by LibreOffice's script type of each character.

import type { Run, RunProperties, ScriptType } from '@/core/document-model';
import type { ScriptClass } from '@/core/fonts/scripts';
import { bidiClass, computeBidi } from '@/core/bidi';
import { libreOfficeScriptClass } from '@/core/fonts/scripts';
import {
  EMPTY_STYLE_SHEET,
  resolveRunProperties,
  withScriptType,
} from '@/core/style-cascade/resolver';

/**
 * The parts a run may have and still be split: one that is more than its text
 * (a note's mark, a field, a picture, a comment's anchor, a bullet) is typed
 * whole, by the type of its first character.
 */
const SPLITTABLE: ReadonlySet<string> = new Set([
  'text',
  'properties',
  'href',
  'native',
  'commentRangeRefs',
]);

const OBJECT_REPLACEMENT = 0xfffc;
const NARROW_NO_BREAK_SPACE = 0x202f;
const COMBINING_MARK = /\p{M}/u;

/** Whether a code point is Mongolian, which a narrow no-break space joins. */
const isMongolian = (cp: number): boolean => cp >= 0x1800 && cp <= 0x18af;

/**
 * A paragraph's runs, each cut where LibreOffice's script type of its
 * characters changes and every piece set as LibreOffice sets that type (see
 * `RunProperties.scriptType`): a Latin or East Asian one in the run's `w:b`,
 * `w:i` and `w:sz` and its ascii or eastAsia face, a complex one in its
 * `w:bCs`, `w:iCs` and `w:szCs` and its cs face, whether or not the run is
 * marked `w:rtl` or `w:cs`.
 *
 * The type is LibreOffice 26.8's (`GreedyScriptChangeScanner` of its
 * i18nutil): each character's class (see `libreOfficeScriptClass`), a weak one
 * taking the type before it, those at the paragraph's start the type of its
 * first character that is not weak, and of a paragraph all weak Latin; a weak
 * character before a combining mark that starts a type, the mark's. A run's
 * `w:hint="eastAsia"` makes its weak characters Asian and `w:hint="cs"`
 * complex. Then the paragraph's own bidi levels, as UAX #9 resolves its text
 * whatever `w:rtl` says: a character at a right-to-left level is complex, and
 * so is one at a left-to-right level above the paragraph's in a run of that
 * level with no left-to-right letter in it — the digits after Arabic, the
 * digits of a right-to-left paragraph — East Asian ones apart, and but where
 * the hint is `eastAsia`. In LibreOffice's PDFs of our probes loscript1 to
 * loscript4 (21.12) the blank and the "123" after "عربي" are set at the run's
 * `w:szCs`, the ". " after it at its `w:sz`; the blank after "漢字" in its
 * eastAsia face and the "123" in its ascii one; the "." after "abc" in a
 * right-to-left paragraph at `w:szCs`; and "abc" in a run marked `w:rtl` bold
 * by its `w:b`.
 *
 * A list's marker is left as it is: it is not of the paragraph's text.
 *
 * @param runs         The paragraph's runs, their properties resolved by the
 *                     reader.
 * @param rtlParagraph Whether the paragraph is right to left (`w:bidi`).
 * @returns The runs, split and typed; `runs` itself when none changed.
 */
export function withLibreOfficeScriptTypes(
  runs: ReadonlyArray<Run>,
  rtlParagraph: boolean,
): ReadonlyArray<Run> {
  const codePoints: Array<number> = [];
  // The run each position is of, and where in its code points.
  const owners: Array<readonly [run: number, at: number]> = [];
  const hints: Array<ScriptType | undefined> = [];
  runs.forEach((run, r) => {
    if (run.listMarker === true) return;
    const object = run.inlineImage !== undefined || run.math !== undefined;
    const cps = object ? [OBJECT_REPLACEMENT] : [...run.text].map((c) => c.codePointAt(0)!);
    const hint = run.properties.fontHint;
    const typed = hint === 'eastAsia' ? 'asian' : hint === 'cs' ? 'complex' : undefined;
    cps.forEach((cp, at) => {
      codePoints.push(cp);
      owners.push([r, at]);
      hints.push(typed);
    });
  });
  if (codePoints.length === 0) return runs;
  const types = scriptTypesOf(codePoints, hints, rtlParagraph);

  let out: Array<Run> | undefined;
  let k = 0;
  runs.forEach((run, r) => {
    const own: Array<ScriptType> = [];
    while (k < owners.length && owners[k]![0] === r) own.push(types[k++]!);
    const pieces = own.length === 0 ? undefined : piecesOf(run, own);
    if (pieces !== undefined) out ??= runs.slice(0, r);
    out?.push(...(pieces ?? [run]));
  });
  return out ?? runs;
}

/**
 * LibreOffice's script type of each character of a paragraph's text (see
 * {@link withLibreOfficeScriptTypes}).
 *
 * @param codePoints   The text, an object as U+FFFC.
 * @param hints        The type each character's run hints its weak ones at.
 * @param rtlParagraph Whether the paragraph is right to left.
 * @returns One type per code point.
 */
export function scriptTypesOf(
  codePoints: ReadonlyArray<number>,
  hints: ReadonlyArray<ScriptType | undefined>,
  rtlParagraph: boolean,
): Array<ScriptType> {
  const n = codePoints.length;
  const classes: Array<ScriptClass> = codePoints.map(libreOfficeScriptClass);
  const { levels } = computeBidi(codePoints, rtlParagraph ? 'rtl' : 'ltr');
  // Whether the run of equal levels each position stands in holds a
  // left-to-right letter (or embedding, or override).
  const strongLtr: Array<boolean> = new Array<boolean>(n).fill(false);
  for (let start = 0; start < n; ) {
    let end = start;
    let strong = false;
    while (end < n && levels[end] === levels[start]) {
      const type = bidiClass(codePoints[end]!);
      if (type === 'L' || type === 'LRE' || type === 'LRO') strong = true;
      end++;
    }
    for (let i = start; i < end; i++) strongLtr[i] = strong;
    start = end;
  }

  // The type before the paragraph's first: its first that is not weak.
  let previous: ScriptType = 'latin';
  for (const type of classes) {
    if (type === 'weak') continue;
    previous = type;
    break;
  }
  const types: Array<ScriptType> = new Array<ScriptType>(n);
  for (let i = 0; i < n; i++) {
    const hint = hints[i];
    let type: ScriptClass = classes[i]!;
    if (type === 'weak' && hint !== undefined) type = hint;
    const level = levels[i] ?? 0;
    const rtl = level % 2 === 1;
    const embedded = level > 0;
    if (hint !== 'asian' && (rtl || (embedded && !strongLtr[i]))) {
      if (type !== 'asian') type = 'complex';
    } else if (type === 'weak') {
      type = previous;
    }
    types[i] = type;
    // A weak character before a combining mark that starts a type is the
    // mark's: a dotted circle before a vowel sign, a narrow no-break space
    // before Mongolian.
    if (i > 0 && type !== previous && classes[i - 1] === 'weak') {
      const cp = codePoints[i]!;
      const mark = COMBINING_MARK.test(String.fromCodePoint(cp));
      if (mark || (codePoints[i - 1] === NARROW_NO_BREAK_SPACE && isMongolian(cp))) {
        types[i - 1] = type;
      }
    }
    previous = type;
  }
  return types;
}

/**
 * A run cut where the type of its characters changes, each piece typed; or
 * `undefined` where it stays as it is.
 *
 * @param run   The run.
 * @param types The type of each of its code points (one for an object).
 * @returns Its pieces, in order.
 */
function piecesOf(run: Run, types: ReadonlyArray<ScriptType>): Array<Run> | undefined {
  const splittable = Object.keys(run).every((key) => SPLITTABLE.has(key));
  if (!splittable || run.inlineImage !== undefined || run.math !== undefined) {
    const typed = typedAs(run.properties, types[0]!);
    return typed === run.properties ? undefined : [{ ...run, properties: typed }];
  }
  const chars = [...run.text];
  if (chars.every((_, k) => types[k] === types[0])) {
    const typed = typedAs(run.properties, types[0]!);
    return typed === run.properties ? undefined : [{ ...run, properties: typed }];
  }
  const pieces: Array<Run> = [];
  let start = 0;
  for (let k = 1; k <= chars.length; k++) {
    if (k < chars.length && types[k] === types[start]) continue;
    const properties = typedAs(run.properties, types[start]!);
    pieces.push({ ...run, text: chars.slice(start, k).join(''), properties });
    start = k;
  }
  return pieces;
}

/** A run's properties, resolved by the reader, set as LibreOffice sets `type`. */
function typedAs(properties: RunProperties, type: ScriptType): RunProperties {
  if (properties.scriptType === type) return properties;
  return withScriptType(resolveRunProperties(properties, {}, EMPTY_STYLE_SHEET), type);
}
