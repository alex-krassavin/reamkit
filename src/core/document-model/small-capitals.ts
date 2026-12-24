// §17.3.2.33 `w:smallCaps`, §21.1.2.3.9 `cap="small"` — letters shown in capitals, those that
// were lower case smaller. Word for Mac sets them its own way (our probes sc1 to sc3, 20.12).

const IDEOGRAPHIC_SPACE = '\u3000';

/**
 * Whether small capitals set a character smaller: a lower-case letter, and in Word every
 * space of the run, U+0020 and U+3000, between capitals too.
 *
 * @param ch     The character.
 * @param inWord Whether Word sets it.
 * @returns Whether it is set smaller.
 */
export function isSmallCapital(ch: string, inWord: boolean): boolean {
  if (inWord && (ch === ' ' || ch === IDEOGRAPHIC_SPACE)) return true;
  return ch.toLowerCase() === ch && ch.toUpperCase() !== ch;
}

/**
 * The size of the smaller letters: four fifths of the run's, in Word rounded to the nearest
 * half point, 9.5 at 12 pt and 9 at 11.
 *
 * @param sizePt The size of the run.
 * @param inWord Whether Word sets it.
 * @returns Their size in points.
 */
export function smallCapitalPt(sizePt: number, inWord: boolean): number {
  return inWord ? Math.round(sizePt * 0.8 * 2) / 2 : sizePt * 0.8;
}
