// The characters of a formula as they are drawn.
//
// Unicode has an alphabet of its own for the letters of mathematics
// (U+1D400–1D7FF): PowerPoint writes `𝐴 = 𝜋𝑟²` where Word writes `A = πr²` and
// leaves the slant to its math font. No text face draws the block, so a letter
// of it is drawn as the letter it is, in the weight and slant it states.

import type { MathNode, MathRun } from '@/core/document-model/types';

/** A mathematical letter as the plain letter it stands for, and its style. */
export interface MathLetter {
  readonly text: string;
  readonly bold: boolean;
  readonly italic: boolean;
}

/** First code point of an alphabet of 52 Latin letters, and its style. */
const LATIN: ReadonlyArray<readonly [first: number, bold: boolean, italic: boolean]> = [
  [0x1d400, true, false],
  [0x1d434, false, true],
  [0x1d468, true, true],
  // The sans-serif ones: a formula is set in one face, which has no other.
  [0x1d5a0, false, false],
  [0x1d5d4, true, false],
  [0x1d608, false, true],
  [0x1d63c, true, true],
];

/** First code point of an alphabet of 58 Greek letters and signs, and its style. */
const GREEK: ReadonlyArray<readonly [first: number, bold: boolean, italic: boolean]> = [
  [0x1d6a8, true, false],
  [0x1d6e2, false, true],
  [0x1d71c, true, true],
  [0x1d756, true, false],
  [0x1d790, true, true],
];

/** The letters of a Greek alphabet of the block, in its order. */
const GREEK_ORDER = [...'ΑΒΓΔΕΖΗΘΙΚΛΜΝΞΟΠΡϴΣΤΥΦΧΨΩ∇αβγδεζηθικλμνξοπρςστυφχψω∂ϵϑϰϕϱϖ'];

/** First code point of ten digits, and their weight. */
const DIGITS: ReadonlyArray<readonly [first: number, bold: boolean]> = [
  [0x1d7ce, true],
  [0x1d7e2, false],
  [0x1d7ec, true],
];

/**
 * The plain letter a letter of Unicode's mathematical alphabets stands for.
 *
 * @param ch One character.
 * @returns The letter and the style its alphabet states, or `undefined` for any
 *          other character, and for the script, Fraktur, double-struck and
 *          monospace alphabets, whose letters no slant or weight stands for.
 */
export function mathLetter(ch: string): MathLetter | undefined {
  const cp = ch.codePointAt(0) ?? 0;
  // The one italic letter older than the block, whose place in it is empty.
  if (cp === 0x210e) return { text: 'h', bold: false, italic: true };
  if (cp < 0x1d400 || cp > 0x1d7ff) return undefined;
  for (const [first, bold, italic] of LATIN) {
    const k = cp - first;
    if (k >= 0 && k < 52) {
      return { text: String.fromCharCode(k < 26 ? 0x41 + k : 0x61 + k - 26), bold, italic };
    }
  }
  for (const [first, bold, italic] of GREEK) {
    const text = GREEK_ORDER[cp - first];
    if (text !== undefined) return { text, bold, italic };
  }
  for (const [first, bold] of DIGITS) {
    const k = cp - first;
    if (k >= 0 && k < 10) return { text: String(k), bold, italic: false };
  }
  return undefined;
}

/**
 * First code point of the script, Fraktur, double-struck and monospace alphabets,
 * plain and bold (their own again where there is no bold one), and of the digits.
 */
const ALPHABETS: ReadonlyMap<
  NonNullable<MathRun['script']>,
  { readonly plain: number; readonly bold: number; readonly digits?: number }
> = new Map([
  ['script', { plain: 0x1d49c, bold: 0x1d4d0 }],
  ['fraktur', { plain: 0x1d504, bold: 0x1d56c }],
  ['double-struck', { plain: 0x1d538, bold: 0x1d538, digits: 0x1d7d8 }],
  ['monospace', { plain: 0x1d670, bold: 0x1d670, digits: 0x1d7f6 }],
]);

/** The letters of those alphabets older than the block, whose places in it are empty. */
const OLDER: ReadonlyMap<number, string> = new Map([
  [0x1d49d, '\u212c'],
  [0x1d4a0, '\u2130'],
  [0x1d4a1, '\u2131'],
  [0x1d4a3, '\u210b'],
  [0x1d4a4, '\u2110'],
  [0x1d4a7, '\u2112'],
  [0x1d4a8, '\u2133'],
  [0x1d4ad, '\u211b'],
  [0x1d4ba, '\u212f'],
  [0x1d4bc, '\u210a'],
  [0x1d4c4, '\u2134'],
  [0x1d506, '\u212d'],
  [0x1d50b, '\u210c'],
  [0x1d50c, '\u2111'],
  [0x1d515, '\u211c'],
  [0x1d51d, '\u2128'],
  [0x1d53a, '\u2102'],
  [0x1d53f, '\u210d'],
  [0x1d545, '\u2115'],
  [0x1d547, '\u2119'],
  [0x1d548, '\u211a'],
  [0x1d549, '\u211d'],
  [0x1d551, '\u2124'],
]);

/**
 * A Latin letter or a digit in the alphabet a run names (`m:scr`), upright and in
 * the alphabet's own weight; `undefined` for what the alphabet does not hold. The
 * sans-serif one is drawn in the formula's face, as {@link mathLetter} does.
 */
function scriptLetter(ch: string, run: MathRun): MathLetter | undefined {
  const alphabet = run.script && ALPHABETS.get(run.script);
  if (!alphabet) return undefined;
  const { plain, bold, digits } = alphabet;
  const at = /^[A-Za-z]$/.test(ch)
    ? (run.bold ? bold : plain) + ch.charCodeAt(0) - (ch <= 'Z' ? 0x41 : 0x61 - 26)
    : digits !== undefined && /^[0-9]$/.test(ch)
      ? digits + Number(ch)
      : undefined;
  if (at === undefined) return undefined;
  return { text: OLDER.get(at) ?? String.fromCodePoint(at), bold: false, italic: false };
}

/**
 * What Office draws for a sign typed on the keyboard (Unicode Technical Note 28,
 * §4.1 and §3.12): a minus for a hyphen, a prime for an apostrophe, an asterisk
 * on the axis for a raised one.
 */
const TYPED_SIGNS: ReadonlyMap<string, string> = new Map([
  ['-', '\u2212'],
  ["'", '\u2032'],
  ['*', '\u2217'],
]);

/** The keyboard's sign for one {@link mathChars} drew in its place, for a face without it. */
export const TYPED_FOR: ReadonlyMap<string, string> = new Map(
  [...TYPED_SIGNS].map(([typed, drawn]) => [drawn, typed]),
);

/** Characters that say how a formula is read and are not drawn (U+2061–2064, U+200B). */
const UNSEEN = /[\u200b\u2061-\u2064]/gu;

/** A character of a formula as it is drawn, with the style its alphabet states. */
export type MathChar = Pick<MathLetter, 'text'> & Partial<MathLetter>;

/**
 * The characters of a run as they are drawn.
 *
 * @param run A run of a formula; one of ordinary text (`nor`) is drawn as typed.
 */
export function mathChars(run: MathRun): ReadonlyArray<MathChar> {
  if (run.nor) return [...run.text].map((text) => ({ text }));
  return [...run.text.replace(UNSEEN, '')].map(
    (ch) => scriptLetter(ch, run) ?? mathLetter(ch) ?? { text: TYPED_SIGNS.get(ch) ?? ch },
  );
}

/** The brackets, and the bars between them, drawn as paths. */
export const DRAWN_BRACKETS: ReadonlySet<string> = new Set([
  ...'()[]{}|\u2016\u2223\u2225\u2308\u2309\u230a\u230b\u2329\u232a\u2502',
  ...'\u27e6\u27e7\u27e8\u27e9\u27ea\u27eb\u3008\u3009\u300a\u300b',
]);

/** The accents, arrows, bars and braces over or under a base, drawn as paths. */
export const DRAWN_MARKS: ReadonlySet<string> = new Set([
  ...'^~`._\u00a8\u00af\u00b4\u02c6\u02c7\u02c9\u02ca\u02cb\u02d8\u02d9\u02da\u02dc',
  ...'\u0300\u0301\u0302\u0303\u0304\u0305\u0306\u0307\u0308\u030a\u030c\u0331\u0332\u0333\u033f',
  ...'\u2015\u2017\u203e\u20d0\u20d1\u20d6\u20d7\u20db\u20e1\u2500',
  ...'\u2190\u2192\u2194\u21bc\u21c0\u21d0\u21d2\u21d4\u27f5\u27f6\u27f7\u27f8\u27f9\u27fa',
  ...'\u23b4\u23b5\u23dc\u23dd\u23de\u23df',
]);

/** The big operators drawn as paths, which ask no face for a glyph. */
export const DRAWN_OPERATORS: ReadonlySet<string> = new Set(['∑', '∏', '∫', '∮']);

/**
 * Every character a formula draws with a face, in no order that matters: what
 * decides which faces it needs.
 *
 * @param node The formula, or a part of one.
 */
export function mathText(node: MathNode): string {
  const all = (nodes: ReadonlyArray<MathNode | undefined>): string =>
    nodes.map((n) => (n ? mathText(n) : '')).join('');
  switch (node.type) {
    case 'run':
      return mathChars(node)
        .map(({ text }) => text)
        .join('');
    case 'row':
      return all(node.children);
    case 'fraction':
      return all([node.num, node.den]);
    case 'script':
      return all([node.base, node.sub, node.sup]);
    case 'radical':
      return all([node.radicand, node.degree]);
    case 'nary':
      return (DRAWN_OPERATORS.has(node.op) ? '' : node.op) + all([node.body, node.sub, node.sup]);
    case 'func':
      return all([node.name, node.body]);
    case 'limit':
      return all([node.base, node.lim]);
    case 'delimiter':
      return (
        [node.begChr, node.endChr, node.sepChr ?? '']
          .filter((c) => !DRAWN_BRACKETS.has(c))
          .join('') + all(node.children)
      );
    case 'matrix':
      return node.rows.map(all).join('');
    case 'eqArr':
      return all(node.rows);
    case 'accent':
    case 'groupChr':
      return (DRAWN_MARKS.has(node.char) ? '' : node.char) + all([node.base]);
    case 'bar':
    case 'borderBox':
      return all([node.base]);
    case 'phantom':
      return node.hidden ? '' : all([node.base]);
  }
}
