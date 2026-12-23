// The room between the characters of a formula.
//
// Office gives it by the kind of the two characters that meet, not by typed
// spaces. The table and the kinds are those of Unicode Technical Note 28
// (UnicodeMath, §3.16 and Appendix B), by the author of Office's math engine;
// they follow p. 170 of The TeXbook. Word for Mac prints a formula in Cambria Math by
// them (probes fml1 and fml2, 24pt); what differs from the note, or it does not have, is
// marked "measured" here.

/** What a character is to the ones beside it. */
export type MathKind =
  | 'ord'
  | 'unary'
  | 'binary'
  | 'rel'
  | 'open'
  | 'close'
  | 'punct'
  | 'tight'
  | 'inner'
  | 'factorial';

/** The room between a kind and the one after it, in 1/18 em (§3.16). */
const ROOM: Readonly<Record<MathKind, Partial<Readonly<Record<MathKind, number>>>>> = {
  ord: { binary: 4, rel: 5, inner: 3 },
  unary: { binary: 4 },
  binary: { ord: 4, unary: 4, open: 4, inner: 4 },
  rel: { ord: 5, unary: 5, open: 5, inner: 5 },
  open: {},
  close: { binary: 4, rel: 5, inner: 3 },
  punct: { ord: 3, unary: 3, rel: 3, open: 3, close: 3, punct: 3, inner: 3 },
  // A fraction, or dots between letters: measured beside a letter, a bar, an operator and
  // a bracket; the rest is The TeXbook's.
  inner: { ord: 3, unary: 3, binary: 4, rel: 5, open: 3, punct: 3, inner: 3 },
  // Measured before a letter; before a sign as after any letter.
  factorial: { ord: 3, binary: 4, rel: 5, inner: 3 },
  // An operator set close to its operands: a sign after it is the operand's.
  tight: {},
};

/** Relations: the note's, in the runs of code points they make up, and ASCII's. */
const RELATION =
  /[<=>\u2190-\u21b1\u21b3-\u21ff\u2208-\u220d\u221d\u2223-\u2226\u2234-\u2237\u2239-\u223d\u2241-\u228b\u228f-\u2292\u22a2-\u22b5\u22b8\u22c8\u22cd\u22d0\u22d1\u22d6-\u22ee\u22f0\u22f1\u27f5-\u27ff\u2aaf\u2ab0]/u;
/** Binary operators: the note's, and those Unicode sets beside them. */
const BINARY =
  /[+*\u00b1\u00b7\u00d7\u00f7\u2212-\u2219\u2227-\u222a\u2238\u2240\u228c-\u228e\u2293-\u22a1\u22ba-\u22bc\u22c4-\u22c7\u22c9-\u22cc\u22ce\u22cf\u22d2\u22d3\u2a2f]/u;
const TIGHT = '/\u2044';
const OPEN = '([{\u2308\u230a\u2329\u27e6\u27e8\u27ea\u3008';
const CLOSE = ')]}\u2309\u230b\u232a\u27e7\u27e9\u27eb\u3009';

/** Whether a character is an operator or a relation. */
export const isMathSign = (ch: string): boolean => RELATION.test(ch) || BINARY.test(ch);

/** Whether a sign that comes after a kind is its operand's own: −x, = −x, (−x. */
const SIGN_AFTER: ReadonlySet<MathKind | undefined> = new Set([
  undefined,
  'unary',
  'binary',
  'rel',
  'open',
  'punct',
  'tight',
]);

/**
 * What a character of a formula is where it stands.
 *
 * @param ch     The character, as it is drawn.
 * @param before The kind of what comes before it, `undefined` where nothing does.
 * @param prev   The character before it in its run.
 * @param next   The character after it in its run, `undefined` at its end.
 */
export function mathKind(
  ch: string,
  before: MathKind | undefined,
  prev: string | undefined,
  next: string | undefined,
): MathKind {
  if (RELATION.test(ch)) return 'rel';
  if (BINARY.test(ch)) return SIGN_AFTER.has(before) ? 'unary' : 'binary';
  if (TIGHT.includes(ch)) return 'tight';
  if (OPEN.includes(ch)) return 'open';
  if (CLOSE.includes(ch)) return 'close';
  // §3.14 — a comma or a full stop between digits is the number's, and a full
  // stop before one the start of a number.
  if (ch === ',' || ch === '.') {
    const digitAfter = /^\d/u.test(next ?? '');
    if (digitAfter && (/\d$/u.test(prev ?? '') || (ch === '.' && prev === undefined))) return 'ord';
    return 'punct';
  }
  if (ch === ';' || ch === ':') return 'punct';
  if (ch === '!') return 'factorial';
  return ch === '\u2026' || ch === '\u22ef' ? 'inner' : 'ord';
}

/** The room between two characters that meet, in ems; none at the start of a row. */
export function mathRoom(before: MathKind | undefined, kind: MathKind): number {
  return before === undefined ? 0 : (ROOM[before][kind] ?? 0) / 18;
}
