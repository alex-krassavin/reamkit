// How much room words take, for the writers that have no face to measure them with: a .docx
// and a page of HTML are set by whoever opens them. What is known is the widths of the
// standard faces; the rest is counted a little wide.

import type { Paragraph, RunProperties, ShapeTextBody } from '@/core/document-model';
import { textBodySized } from '@/core/drawingml/text-body-sized';
import { isCjkWide } from '@/core/line-breaker/cjk';
import { standardFace, standardWidth } from '@/pdf-reader/standard-widths';

/** How wide a run's letters are, each in shares of its size. */
type LetterWidths = (properties: RunProperties) => (char: string) => number;

/** §21.1.2.1.1 — how far a tab goes at the most, where a text states no stops: an inch. */
const FARTHEST_TAB_PT = 72;

/** §21.1.2.3.9 `@sz` — a slide's words where nothing states their size. */
export const DEFAULT_SLIDE_SIZE_PT = 18;

/** The smallest share of its size that words are fitted at. */
const LEAST_FITTED = 0.05;

/**
 * Whether a family is Calibri, or Carlito, the open face of its widths.
 *
 * @param family The family's name.
 * @returns Whether it is.
 */
export const isCalibri = (family: string | undefined): boolean =>
  /^\s*(?:calibri|carlito)\b/iu.test(family ?? '');

/**
 * A width in points that the lines of a paragraph stay within, its indents
 * included. The writer has no faces to measure with: it goes by the widths of
 * the standard ones, and by a quarter more for a face that is none of them,
 * which Verdana needs and Calibri does not. What it cannot tell the width of is
 * as wide as can be.
 *
 * @param paragraph The paragraph.
 * @returns The width.
 */
export function atMostWide({ properties, runs }: Paragraph): number {
  let [line, widest] = [0, 0];
  for (const run of runs) {
    const { fontSizePt, letterSpacingPt = 0, caps, smallCaps } = run.properties;
    if (fontSizePt === undefined || run.inlineImage || run.text.includes('\t')) return Infinity;
    const wide = atMostWideLetter(run.properties);
    for (const char of caps || smallCaps ? run.text.toUpperCase() : run.text) {
      line = char === '\n' ? 0 : line + wide(char) * fontSizePt + Math.max(0, letterSpacingPt);
      widest = Math.max(widest, line);
    }
  }
  const { indentLeft = 0, indentRight = 0, indentFirstLine = 0 } = properties;
  return widest + Math.max(0, indentLeft) + Math.max(0, indentRight) + Math.max(0, indentFirstLine);
}

/**
 * A height in points that a slide's paragraph stays within in lines so wide, its
 * spaces included: its lines broken by the widths {@link atMostWide} goes by. A word
 * wider than a line is cut into as many as it fills.
 *
 * @param paragraph The paragraph.
 * @param widePt    The width of its lines.
 * @param linePt    How high one of them is.
 * @param letterOf  How wide its letters are.
 * @returns The height, and whether a word was cut.
 */
export function atMostHigh(
  { properties, runs }: Paragraph,
  widePt: number,
  linePt: number,
  letterOf: LetterWidths = atMostWideLetter,
): { readonly high: number; readonly isCut: boolean } {
  const { indentLeft = 0, indentRight = 0, indentFirstLine = 0 } = properties;
  const room = Math.max(1, widePt - Math.max(0, indentLeft) - Math.max(0, indentRight));
  let [lines, line, word, isCut] = [1, Math.max(0, indentFirstLine), 0, false];
  const put = (width: number): void => {
    word += width;
    if (line + word <= room) return;
    // The word goes to the next line, and over as many as it is long.
    if (line > 0) lines++;
    line = 0;
    while (word > room) [lines, word, isCut] = [lines + 1, word - room, true];
  };
  const endWord = (blank = 0): void => {
    [line, word] = [line + word + blank, 0];
  };
  for (const { text, properties: own, listMarker } of runs) {
    // The bullet hangs in the indent.
    if (listMarker === true) continue;
    const size = own.fontSizePt ?? DEFAULT_SLIDE_SIZE_PT;
    const letter = letterOf(own);
    const spaced = Math.max(0, own.letterSpacingPt ?? 0);
    for (const char of own.caps || own.smallCaps ? text.toUpperCase() : text) {
      if (char === '\n') [lines, line, word] = [lines + 1, 0, 0];
      else if (char === '\t') endWord(FARTHEST_TAB_PT);
      else if (/\s/u.test(char)) endWord(letter(char) * size + spaced);
      else {
        put(letter(char) * size + spaced);
        if (char === '-' || char > '\u2e7f') endWord();
      }
    }
  }
  const { spacingBefore = 0, spacingAfter = 0 } = properties;
  return { high: lines * linePt + Math.max(0, spacingBefore) + Math.max(0, spacingAfter), isCut };
}

/**
 * The share of their size at which the words of a box fit it that nobody has fitted, which a
 * diagram laid out from its layout part has (see `ShapeTextBody.shrinkToFit`): a layout asks for 65 pt
 * and leaves the shrinking (§20.1.10.42 `a:normAutofit`) to who draws the box. No word is
 * broken for it. With no face to measure with they may come a little smaller than they
 * could be.
 *
 * @param text   The text.
 * @param widePt The width of the box's lines.
 * @param highPt The height it has for them.
 * @param lineOf How high a line of a paragraph is, in points.
 * @param letterOf How wide the letters are taken to be.
 * @param sizeOf The size that a size may be stated as; any, where left out.
 * @returns The share, 1 where they fit as they are.
 */
export function shareThatFits(
  text: ShapeTextBody,
  widePt: number,
  highPt: number,
  lineOf: (paragraph: Paragraph) => number,
  letterOf: LetterWidths,
  sizeOf: (sizePt: number) => number = (size) => size,
): number {
  const fits = ({ content }: ShapeTextBody): boolean => {
    const needed = content.flatMap((el) =>
      el.kind === 'paragraph'
        ? [atMostHigh(el.paragraph, widePt, lineOf(el.paragraph), letterOf)]
        : [],
    );
    return !needed.some((p) => p.isCut) && needed.reduce((sum, p) => sum + p.high, 0) <= highPt;
  };
  const at = (share: number): ShapeTextBody => textBodySized(text, (size) => sizeOf(size * share));
  if (fits(text)) return 1;
  let [low, up] = [LEAST_FITTED, 1];
  while (up - low > 0.001) {
    const middle = (low + up) / 2;
    if (fits(at(middle))) low = middle;
    else up = middle;
  }
  return low;
}

/**
 * How wide a letter is in a run's face, in shares of the size, where a word a little wider
 * than that does no harm: Calibri's go by a figure of their own, which 99 of 100 words of
 * English stay within in Carlito, the open face of its widths.
 *
 * @param run The run's properties.
 * @returns The width of a letter.
 */
export function nearlyAsWideLetter(run: RunProperties): (char: string) => number {
  return atMostWideLetter(run, isCalibri(run.fontFamily?.ascii) ? 1.07 : undefined);
}

/**
 * How wide a letter usually is in a run's face, in shares of the size, where nothing is cut
 * and a word may run a little over: nine of ten words of English are no wider in Carlito,
 * and none in the face a browser shows for one it lacks, Helvetica or its like.
 *
 * @param run The run's properties.
 * @returns The width of a letter.
 */
export function usuallyWideLetter(run: RunProperties): (char: string) => number {
  const ofCalibri = run.bold ? 0.92 : 0.99;
  return atMostWideLetter(run, isCalibri(run.fontFamily?.ascii) ? ofCalibri : 1);
}

/**
 * How wide faces set words and section numbers, in shares of Helvetica's widths, regular and
 * bold: the middle of the two medians over 9 000 words of our own guides and 1 000 numbers.
 */
const FACE_SHARES: ReadonlyMap<string, readonly [number, number]> = new Map([
  ['calibri', [0.93, 0.9]],
  ['carlito', [0.93, 0.9]],
  ['cambria', [0.87, 0.93]],
  ['verdana', [1.16, 1.23]],
  ['tahoma', [1, 1.1]],
  ['georgia', [0.98, 1.1]],
  ['trebuchet ms', [1.02, 1.05]],
  ['lucida sans unicode', [1.12, 1.12]],
  ['century gothic', [1.06, 1.02]],
  ['book antiqua', [0.96, 0.93]],
  ['bookman old style', [1.12, 1.15]],
  ['century schoolbook', [1.03, 1.07]],
  ['candara', [0.93, 0.88]],
  ['corbel', [0.92, 0.93]],
  ['constantia', [0.93, 0.95]],
  ['gill sans mt', [0.9, 0.98]],
  ['arial black', [1.23, 1.13]],
]);

/**
 * About how wide a letter is in a run's face, in shares of the size: neither at the most nor
 * at the least, to tell where words end that nothing is cut for.
 *
 * @param run The run's properties.
 * @returns The width of a letter.
 */
export function aboutWideLetter({ fontFamily, bold }: RunProperties): (char: string) => number {
  const family = (fontFamily?.ascii ?? '').trim();
  const shares = FACE_SHARES.get(family.toLowerCase());
  const own = shares ? undefined : standardFace(bold ? `${family} Bold` : family);
  const face = own ?? (bold ? 'Helvetica-Bold' : 'Helvetica');
  const share = (shares?.[bold ? 1 : 0] ?? 1) / 1000;
  const widthOf = (char: string): number | undefined => standardWidth(face, -1, char);
  return (char) => {
    if (/[\p{M}\p{Cf}]/u.test(char)) return 0;
    // What the standard faces lack is a full cell in East Asia. Elsewhere it is nearly as wide
    // as their n and N: Russian words, by how often each letter comes, 0.96 to 0.99 of the n
    // and 0.95 to 1.01 of the N in Liberation Serif and Sans, plain and bold.
    if (isCjkWide(char.codePointAt(0)!)) return 1;
    const known = widthOf(char) ?? 0.975 * (widthOf(/\p{Lu}/u.test(char) ? 'N' : 'n') ?? 513);
    return known * share;
  };
}

/** How wide a letter is at the most in a run's face, in shares of the size. */
function atMostWideLetter(
  { fontFamily, bold }: RunProperties,
  ofHelvetica = 1.25,
): (char: string) => number {
  const family = (fontFamily?.ascii ?? '').trim();
  const measured = /^(?:arial|helvetica|times new roman|times|courier new|courier)$/iu.test(family);
  const even = !measured && /mono|consol|menlo|monaco|code|typewriter|courier/iu.test(family);
  const face = (measured && standardFace(bold ? `${family} Bold` : family)) || undefined;
  const standard = face ?? (bold ? 'Helvetica-Bold' : 'Helvetica');
  // A fiftieth for the face that stands in for a measured one.
  const share = (measured ? 1.02 : ofHelvetica) / 1000;
  return (char) => {
    const width = standardWidth(standard, -1, char);
    return width === undefined ? 1.2 : even ? 0.62 : width * share;
  };
}
