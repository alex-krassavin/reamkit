// The numbers PowerPoint gives the lines of a list by itself (§21.1.2.4.1 `a:buAutoNum`,
// [MS-PPT] TextAutoNumberScheme): how each is written, and which number a line has.

import type { NumberingFormat } from '@/core/document-model';
import { formatCounter } from '@/core/numbering/formats';

/** What a paragraph states of its number. */
export interface AutoNumbering {
  /** §20.1.10.61 `ST_TextAutonumberScheme`. */
  readonly scheme: string;
  /** The number a list of it begins with. */
  readonly startAt: number;
}

/** The scheme of a list that names none. */
export const DEFAULT_SCHEME = 'arabicPeriod';

/** Wingdings has ten black circles, ❶ to ❿; a number past them is taken to be in digits. */
const blackCircled = (n: number): string =>
  n >= 1 && n <= 10 ? String.fromCodePoint(0x2776 + n - 1) : String(n);

/** The numerals of the schemes, by the start of their names. */
const NUMERALS: ReadonlyArray<readonly [string, NumberingFormat | typeof blackCircled]> = [
  ['alphaLc', 'lowerLetter'],
  ['alphaUc', 'upperLetter'],
  ['romanLc', 'lowerRoman'],
  ['romanUc', 'upperRoman'],
  ['arabicDb', 'decimalFullWidth'],
  ['arabic1', 'arabicAlpha'],
  ['arabic2', 'arabicAbjad'],
  ['arabic', 'decimal'],
  ['circleNumDb', 'decimalEnclosedCircle'],
  ['circleNumWdWhite', 'decimalEnclosedCircleChinese'],
  ['circleNumWdBlack', blackCircled],
  // "ea1" is the first East Asian way to count, as in Excel's [DBNum1]: 一, 二, 三. Not
  // measured; LibreOffice has the second, 壹 贰 叁, in the Chinese schemes.
  ['ea1Chs', 'chineseCountingThousand'],
  ['ea1Cht', 'taiwaneseCountingThousand'],
  ['ea1Jpn', 'japaneseCounting'],
  ['hebrew2', 'hebrew2'],
  ['thaiAlpha', 'thaiLetters'],
  ['thaiNum', 'thaiNumbers'],
  // The vowels, and in `hindiAlpha1` the consonants. The two formats of Word's have their
  // names the wrong way round (see `formatCounter`).
  ['hindiAlpha1', 'hindiVowels'],
  ['hindiAlpha', 'hindiConsonants'],
  ['hindiNum', 'hindiNumbers'],
];

/** What stands round the numerals, by the end of the names. A "Db" period is a wide one. */
const MARKS: ReadonlyArray<readonly [string, string, string]> = [
  ['ParenBoth', '(', ')'],
  ['ParenR', '', ')'],
  ['DbPeriod', '', '．'],
  ['Period', '', '.'],
  ['Minus', '', '-'],
];

/**
 * A number of a list as its scheme writes it: `romanLcParenBoth` 4 is "(iv)". A letter
 * comes twice from 27 on, "aa", and three times from 53, as the standard says of
 * `@startAt`.
 *
 * @param scheme §20.1.10.61 `ST_TextAutonumberScheme`; "1." for one that is not known.
 * @param n      The number.
 * @returns The number's text.
 */
export function autoNumberText(scheme: string, n: number): string {
  const numerals = NUMERALS.find(([start]) => scheme.startsWith(start))?.[1];
  if (numerals === undefined) return `${n}.`;
  const [, before, after] = MARKS.find(([end]) => scheme.endsWith(end)) ?? ['', '', ''];
  const text = typeof numerals === 'function' ? numerals(n) : formatCounter(numerals, n);
  return before + text + after;
}

/** [MS-PPT] TextAutoNumberSchemeEnum, by value, in the words of a .pptx. */
export const SCHEMES_BY_NUMBER: ReadonlyArray<string> = [
  ...['alphaLcPeriod', 'alphaUcPeriod', 'arabicParenR', 'arabicPeriod', 'romanLcParenBoth'],
  ...['romanLcParenR', 'romanLcPeriod', 'romanUcPeriod', 'alphaLcParenBoth', 'alphaLcParenR'],
  ...['alphaUcParenBoth', 'alphaUcParenR', 'arabicParenBoth', 'arabicPlain', 'romanUcParenBoth'],
  ...['romanUcParenR', 'ea1ChsPlain', 'ea1ChsPeriod', 'circleNumDbPlain', 'circleNumWdWhitePlain'],
  ...['circleNumWdBlackPlain', 'ea1ChtPlain', 'ea1ChtPeriod', 'arabic1Minus', 'arabic2Minus'],
  ...['hebrew2Minus', 'ea1JpnKorPlain', 'ea1JpnKorPeriod', 'arabicDbPlain', 'arabicDbPeriod'],
  ...['thaiAlphaPeriod', 'thaiAlphaParenR', 'thaiAlphaParenBoth', 'thaiNumPeriod'],
  ...['thaiNumParenR', 'thaiNumParenBoth', 'hindiAlphaPeriod', 'hindiNumPeriod'],
  ...['ea1JpnChsDbPeriod', 'hindiNumParenR', 'hindiAlpha1Period'],
];

/**
 * The count of the lines of one text, a level each. A level counts on while its lines
 * state the same scheme and the same start: PowerPoint's thumbnail of n90255.pptx has
 * 3. 4. II. III. where each line of the pairs states the start. A line of the level with
 * another numbering or with none begins it afresh, and so does one of a level above it;
 * those below do not (its thumbnail of NumberedList-12ab-ab-34.pptx).
 */
export class AutoCount {
  private readonly levels: Array<(AutoNumbering & { next: number }) | undefined> = [];

  /**
   * @param level     The level of the text's next paragraph.
   * @param numbering What it states of its number, where it has one.
   * @param hasWords  Whether it has words: an empty one shows no number and takes none
   *   (probe i8n).
   * @returns Its number, or `undefined` for a paragraph without one.
   */
  step(level: number, numbering: AutoNumbering | undefined, hasWords: boolean): number | undefined {
    this.levels.length = level + 1;
    const open = this.levels[level];
    const goesOn = open?.scheme === numbering?.scheme && open?.startAt === numbering?.startAt;
    const count = goesOn ? open : numbering && { ...numbering, next: numbering.startAt };
    this.levels[level] = count;
    return count && hasWords ? count.next++ : undefined;
  }
}
