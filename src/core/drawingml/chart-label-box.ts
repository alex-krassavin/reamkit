// The box of a data label and the lines in it, by Excel for Mac's prints of our probes
// ch21, ch23 and ch25: Calibri at 10 and 14 pt, beside and over bars and points, on
// slices and turned.

import { faceLine, wholeAscent } from '@/core/drawingml/chart-axis-labels';

/** What the box keeps clear at either end of its lines, and over and under them. */
export const LABEL_BOX_PT = [3, 1.95] as const;
/** How far a label's box stands off its bar, or off the edge of its point's marker. */
export const LABEL_GAP_PT = 2.5;
/** …which a point without one has room for all the same: one of 5 pt, as `c:size` is where unsaid. */
export const UNMARKED_PT = 5;

/** A line of a label by the middle of its lines: where its letters begin and how wide they are. */
export interface LabelRow {
  readonly text: string;
  readonly left: number;
  readonly width: number;
  /** Its baseline, y up. */
  readonly base: number;
}

/** A label's lines. */
export interface LabelRows {
  readonly rows: ReadonlyArray<LabelRow>;
  /** From their middle to either side of the widest. */
  readonly half: number;
  /** …and what they are high together. */
  readonly height: number;
}

/**
 * How wide Excel takes a text to be: each letter of a word a whole number of points, and each
 * word begun at the whole point nearest to where it would. "Cid" at 10 pt is 5 + 2 + 5.
 *
 * @param text    The text.
 * @param widthOf How wide a text of its face is.
 * @returns The width, in points.
 */
export function wholeWidth(text: string, widthOf: (text: string) => number): number {
  const from = text.trimEnd().lastIndexOf(' ') + 1;
  const [before, last] = [text.slice(0, from), text.slice(from)];
  const letters = [...last];
  const stepped = letters.reduce((sum, letter) => sum + Math.round(widthOf(letter)), 0);
  const real = widthOf(last);
  // Letters that join, as Arabic ones do, are not as wide as each by itself.
  const isStepped = Math.abs(stepped - real) <= letters.length / 2;
  return (before ? Math.round(widthOf(before)) : 0) + (isStepped ? stepped : Math.round(real));
}

/**
 * The lines of a label, each in the middle of its box and a whole number of points under the
 * one before, though the box is as high as they are by their face.
 *
 * @param texts   What each says.
 * @param face    The face they are set in.
 * @param widthOf How wide a text of that face is.
 * @returns The lines by the middle of the box.
 */
export function labelRows(
  texts: ReadonlyArray<string>,
  face: { readonly family?: string; readonly sizePt: number },
  widthOf: (text: string) => number,
): LabelRows {
  const { over, under } = faceLine(face);
  const line = over + under;
  const height = texts.length * line;
  const first = height / 2 - wholeAscent(face);
  const halves = texts.map((text) => Math.ceil(wholeWidth(text, widthOf) / 2));
  return {
    rows: texts.map((text, k) => ({
      text,
      left: -halves[k]!,
      width: widthOf(text),
      base: first - k * Math.round(line),
    })),
    half: halves.reduce((most, half) => Math.max(most, half), 0),
    height,
  };
}
