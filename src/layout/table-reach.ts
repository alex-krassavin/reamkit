// A worksheet's table is made on an estimate of how wide its words are: columns
// past all the sheet holds, and pages, for words that run on over them. Here it
// is cut down to what the words, once measured, do reach.
import type { Table, TableCell, TableRow } from '@/core/document-model';
import { pt } from '@/core/ir';

/** Where words of a row show, across the table from its left edge. */
export interface WordsShown {
  /** The row's index in its table. */
  readonly row: number;
  /** The grid column their cell begins in. */
  readonly column: number;
  readonly fromPt: number;
  readonly toPt: number;
}

/** How far over a column's edge words may come and not be in it: the noise of the sums. */
const HAIR_PT = 0.05;

/**
 * The rows of a table with words that may run on out of their cell, by index:
 * the ones to measure.
 */
export function rowsOfRunningWords(table: Table): Array<number> {
  const runs = ({ properties: p }: TableCell): boolean =>
    p.cut !== undefined || p.textRoom !== undefined || p.textAcross !== undefined;
  return [...table.rows.keys()].filter((i) => table.rows[i]!.cells.some(runs));
}

/**
 * The parts of a page's columns with the grid columns and the last rows their
 * words reach ({@link TableReach}, {@link RowProperties.ifReached}).
 *
 * @param parts The band's tables, one under the other: two where the title rows
 *   stand further down the sheet, or else one.
 * @param shown Where the words of each show.
 * @returns The same tables cut down, undefined for one nothing is left of.
 */
export function asReached(
  parts: ReadonlyArray<Table>,
  shown: ReadonlyArray<ReadonlyArray<WordsShown>>,
): Array<Table | undefined> {
  const { spareColumns = 0, atStart = false, titleColumns = 0 } = parts[0]?.properties.reach ?? {};
  const grid = parts[0]?.grid ?? [];
  const isOwn = ({ column }: WordsShown): boolean =>
    atStart ? column < grid.length - titleColumns : column >= titleColumns;
  const own = shown.map((words) => words.filter(isOwn));
  const words = own.flat();
  let unused = 0;
  const left = words.reduce((least, w) => Math.min(least, w.fromPt), Infinity);
  const right = words.reduce((most, w) => Math.max(most, w.toPt), -Infinity);
  let edge = atStart ? 0 : grid.reduce((sum, w) => sum + w, 0);
  while (unused < spareColumns) {
    const width = grid[atStart ? unused : grid.length - 1 - unused]!;
    edge += atStart ? width : -width;
    if (atStart ? left < edge - HAIR_PT : right > edge + HAIR_PT) break;
    unused++;
  }
  if (unused + titleColumns === grid.length) return parts.map(() => undefined);
  // The rows the title columns hold something in stay where the page does.
  const stays = parts.some((part, i) => withoutBlankEnd(part.rows, own[i] ?? [], false).length > 0);
  const out: Array<Table | undefined> = [];
  let isLast = true;
  for (let i = parts.length - 1; i >= 0; i--) {
    const rows = isLast ? withoutBlankEnd(parts[i]!.rows, own[i] ?? [], stays) : parts[i]!.rows;
    if (rows.length > 0) isLast = false;
    out[i] = rows.length > 0 ? withColumns({ ...parts[i]!, rows }, unused, atStart) : undefined;
  }
  return out;
}

/**
 * Rows without the last ones that are there only for words, where none come: and
 * without those that only the title columns hold something in, unless they count.
 */
function withoutBlankEnd(
  rows: ReadonlyArray<TableRow>,
  shown: ReadonlyArray<WordsShown>,
  countsTitles: boolean,
): ReadonlyArray<TableRow> {
  if (rows[rows.length - 1]?.properties.ifReached !== true) return rows;
  const places = new Set(shown.map((w) => `${String(w.row)}:${String(w.column)}`));
  // The columns of the merged cells going on whose words show, which every row
  // of theirs is there for.
  const merged = new Set<number>();
  let count = 0;
  for (const [r, { cells, properties }] of rows.entries()) {
    let isThere =
      properties.ifReached !== true || (countsTitles && properties.holdsTitles === true);
    let column = 0;
    for (const { properties: p } of cells) {
      const hasWords = places.has(`${String(r)}:${String(column)}`);
      const goesOn = p.merge === 'middle' || p.merge === 'end';
      if (!goesOn) merged.delete(column);
      if (hasWords && p.merge === 'start') merged.add(column);
      if (hasWords || (goesOn && merged.has(column))) isThere = true;
      column += p.colSpan ?? 1;
    }
    if (isThere) count = r + 1;
  }
  return rows.slice(0, count);
}

/** A table without its last grid columns, or its first ones, and no longer a guess. */
function withColumns(table: Table, unused: number, atStart: boolean): Table {
  const { reach: _reach, ...properties } = table.properties;
  if (unused === 0) return { ...table, properties };
  const count = table.grid.length;
  const [from, to] = atStart ? [unused, count] : [0, count - unused];
  const cellsOf = (row: TableRow): Array<TableCell> => {
    let column = 0;
    return row.cells.filter(({ properties: p }) => {
      const start = column;
      column += p.colSpan ?? 1;
      return column > from && start < to;
    });
  };
  const { overlay } = table;
  const gonePt = table.grid.slice(0, from).reduce((sum, w) => sum + w, 0);
  return {
    ...table,
    properties,
    grid: table.grid.slice(from, to),
    rows: table.rows.map((row) => ({ ...row, cells: cellsOf(row) })),
    ...(overlay && gonePt > 0
      ? {
          overlay: {
            ...overlay,
            leftPt: pt(overlay.leftPt - gonePt),
            ...(overlay.titles
              ? { titles: { ...overlay.titles, leftPt: pt(overlay.titles.leftPt - gonePt) } }
              : {}),
          },
        }
      : {}),
  };
}
