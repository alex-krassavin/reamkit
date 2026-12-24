// Where a word wider than its line is not to be broken in HTML.

import type { Run } from '@/core/document-model/types';
import type { ResolvedRunProperties } from '@/core/style-cascade';
import { aboutWideLetter } from '@/core/drawingml/words-room';

/** What ends a word: a blank, a hyphen, a dash or a slash with no digit after it, every letter of East Asia. */
const WORDS_END = new RegExp(
  '(?<=[-\\u2010-\\u2014/])(?!\\d)|[\\s\\u00ad\\u200b]+|' +
    '(?=[\\u1100-\\u11ff\\u2e80-\\u9fff\\uac00-\\ud7ff\\uf900-\\ufaff\\uff00-\\uffef])',
  'u',
);

/** How far a word may go over its line and still stay whole: letters are a little wider in one face than in another. */
const HAIR = 1.15;

/** …and how much narrower than told it has to be to surely stand in it. */
const SURELY = 0.95;

export interface LineRoom {
  readonly linePt: number;
  readonly firstPt: number;
  readonly indentsPt: number;
}

/**
 * Whether the words of a paragraph stay whole though one may be wider than its line: by a hair, as
 * far as can be told without its face, or because the line has no room for a letter, or none is left
 * between its indents in a window half as wide as the page. A word much wider goes on in the next line.
 *
 * @param runs   The paragraph's runs.
 * @param room   How wide its lines are, how wide the first of them is, and what their indents take.
 * @param lookOf What a run looks like.
 */
export function staysWhole(
  runs: ReadonlyArray<Run>,
  { linePt, firstPt, indentsPt }: LineRoom,
  lookOf: (run: Run) => ResolvedRunProperties,
): boolean {
  let widePt = 0;
  let widestPt = 0;
  let largestPt = 0;
  for (const run of runs) {
    if (run.text === '') continue;
    const look = lookOf(run);
    largestPt = Math.max(largestPt, look.fontSizePt);
    const letter = aboutWideLetter(look);
    run.text.split(WORDS_END).forEach((part, i) => {
      if (i > 0) widePt = 0;
      const shown = look.caps ? part.toUpperCase() : part;
      for (const char of shown) widePt += letter(char) * look.fontSizePt;
      widestPt = Math.max(widestPt, widePt);
    });
  }
  if (widestPt === 0) return false;
  const hasNoRoom = Math.min(linePt, firstPt) < largestPt || indentsPt > linePt;
  return hasNoRoom || (widestPt > linePt * SURELY && widestPt <= linePt * HAIR);
}
