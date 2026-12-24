// §17.4.20 `w:hideMark` — a cell whose end-of-cell mark asks its row for no height.

import type { BodyElement, Run, TableCell } from './types';

/** What a run may state and still hold nothing: its text's looks, its links, the comments over it. */
const EMPTY_RUN_KEYS: ReadonlySet<string> = new Set<keyof Run>([
  'native',
  'text',
  'properties',
  'href',
  'anchor',
  'commentRangeRefs',
]);

/** Whether a run draws nothing and refers to nothing: Word drops it as it opens a document. */
export function holdsNothing(run: Run): boolean {
  if (run.text !== '') return false;
  return Object.entries(run).every(
    ([key, value]) => value === undefined || EMPTY_RUN_KEYS.has(key),
  );
}

/**
 * Which paragraph of a cell is but its hidden end-of-cell mark (§17.4.20 `w:hideMark`) and asks
 * its row for no height: the last one, where nothing else is in it. An empty one before it
 * counts like any other (Word, our probe trz15). -1 for none.
 */
export function hiddenMarkAt(cell: TableCell): number {
  const last = cell.content.at(-1);
  if (cell.properties.hideMark !== true || last?.kind !== 'paragraph') return -1;
  return last.paragraph.runs.every(holdsNothing) ? cell.content.length - 1 : -1;
}

/**
 * A Word document's body, the mark of its first cell counted though the cell hides it, where
 * that mark is the document's very first paragraph. In Word a document that opens with such a
 * table has its first row as high as that line, whatever the marks beside it (our probes trv15
 * and trx15). A mark under text goes without (trb16), as does the first row of a later table,
 * of a section, a page, a header, a footer or a nested table (trw15).
 */
export function withFirstMark(body: ReadonlyArray<BodyElement>): ReadonlyArray<BodyElement> {
  const first = body[0];
  if (first?.kind !== 'table') return body;
  const [row, ...rows] = first.table.rows;
  const [cell, ...cells] = row?.cells ?? [];
  if (row === undefined || cell === undefined || hiddenMarkAt(cell) !== 0) return body;
  const opened = { ...cell, properties: { ...cell.properties, hideMark: false } };
  const table = { ...first.table, rows: [{ ...row, cells: [opened, ...cells] }, ...rows] };
  return [{ ...first, table }, ...body.slice(1)];
}
