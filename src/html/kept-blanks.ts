// Ordinary blanks a browser would not show: all but one of several in a row, and those at the
// beginning of a line (CSS Text 3 §4.1.1 and §4.1.2, white-space processing).

import type { Run } from '@/core/document-model/types';

export interface BlankRules {
  /** Whether a run shows something here, whatever its text is. */
  readonly isDrawn: (run: Run) => boolean;
  /** Whether its blanks have a line under or through them, which is drawn at a line's end too. */
  readonly isRuled: (run: Run) => boolean;
  /** Blanks at a line's end would move its words: it does not begin where the line does. */
  readonly endsCount: boolean;
}

/** Several blanks in a row, or one at the beginning of a line, with words after them. */
const SHOWN_BLANKS = / {2}[^ \t\n]|(?:^|\n) +[^ \n]/u;

/**
 * The runs of a paragraph whose blanks the page shows and a browser would not, for a paragraph
 * that keeps its blanks. As on the page, those that end a line take no room there unless a line
 * is drawn under them.
 *
 * @returns Undefined where a browser shows all there is.
 */
export function withKeptBlanks(
  runs: ReadonlyArray<Run>,
  { isDrawn, isRuled, endsCount }: BlankRules,
): ReadonlyArray<Run> | undefined {
  // What a run that draws something stands for is no blank.
  const text = runs.map((run) => (isDrawn(run) ? '\ufffc' : run.text)).join('');
  if (!text.includes(' ')) return undefined;
  const out = [...runs];
  let isRuledEnd = false;
  let atEnd = true;
  for (let i = runs.length - 1; i >= 0; i--) {
    const run = runs[i]!;
    if (isDrawn(run)) {
      atEnd = false;
      continue;
    }
    const lines = run.text.split('\n');
    for (let k = lines.length - 1; k >= 0; k--) {
      if (k < lines.length - 1) atEnd = true;
      const words = lines[k]!.replace(/ +$/u, '');
      if (atEnd && words !== lines[k]) {
        if (isRuled(run)) {
          isRuledEnd = true;
          atEnd = false;
        } else if (endsCount) lines[k] = words;
      }
      if (words !== '') atEnd = false;
    }
    out[i] = endsCount ? { ...run, text: lines.join('\n') } : run;
  }
  return isRuledEnd || SHOWN_BLANKS.test(text) ? out : undefined;
}
