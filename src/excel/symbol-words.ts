// The words of a cell, a note or a header that a symbol font draws.

import type { Run } from '@/core/document-model';

import { withLineSymbolsRead } from '@/core/drawingml/symbol-text';

/** The face whose letters and digits Symbol's are. */
const LIKE_SYMBOL = 'Times New Roman';

const isSymbol = (run: Run): boolean =>
  run.properties.fontFamily?.ascii?.trim().toLowerCase() === 'symbol';

/**
 * A line with what its symbol fonts draw, read ({@link withLineSymbolsRead}), and the
 * letters and digits of Symbol in a face with serifs: α and 1234 are Times's there, as
 * Excel and LibreOffice print our probe w13. Nobody but them has the font, and a name
 * without a stand-in of its own is a sans.
 *
 * @param runs The line's runs.
 * @returns The runs that stand for them.
 */
export function withSheetSymbolsRead(runs: ReadonlyArray<Run>): Array<Run> {
  return withLineSymbolsRead(runs).map((run) =>
    isSymbol(run)
      ? { ...run, properties: { ...run.properties, fontFamily: { ascii: LIKE_SYMBOL } } }
      : run,
  );
}
