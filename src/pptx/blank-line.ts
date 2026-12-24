// §21.1.2.2.3 `a:endParaRPr` — what says how tall the last line of a slide's paragraph is where
// no word stands on it.

import type { Run, RunProperties } from '@/core/document-model';

/**
 * The properties of a paragraph's last line where it holds nothing or blanks alone. A line of
 * blanks is as tall as its tallest blank, whatever the paragraph's mark says, as a line of
 * words is; one with nothing on it is as tall as the mark.
 *
 * @param runs The paragraph's own runs, its bullet left out.
 * @param mark The mark's properties.
 * @returns The properties, or nothing where the line holds a word, a formula or a picture.
 */
export function wordlessLineProps(
  runs: ReadonlyArray<Run>,
  mark: RunProperties | undefined,
): RunProperties | undefined {
  let tallest: RunProperties | undefined;
  for (let i = runs.length - 1; i >= 0; i--) {
    const run = runs[i]!;
    const brokenAt = run.text.lastIndexOf('\n');
    const onLine = run.text.slice(brokenAt + 1);
    if (/\S/u.test(onLine) || (onLine === '' && brokenAt < 0)) return undefined;
    if (onLine !== '' && !((run.properties.fontSizePt ?? 0) <= (tallest?.fontSizePt ?? -1)))
      tallest = run.properties;
    if (brokenAt >= 0) break;
  }
  return tallest ?? mark;
}
