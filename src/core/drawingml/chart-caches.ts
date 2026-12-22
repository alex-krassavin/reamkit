// ECMA-376 Part 1 §21.2 — a chart's caches, read afresh from its workbook.
//
// A chart names the cells it plots (`c:numRef`, `c:strRef`, `c:multiLvlStrRef`,
// each with its `c:f`) and keeps a copy of what they held beside the name. A
// workbook written by a library often has the name alone, or a copy that has
// gone stale. Excel plots the cells whatever the copy says: for Mac it prints our
// probe x9aa's 10, 20, 30, 40 where the cache holds 1, 2, 3, 4, and the cache
// only of a reference that names no cells, `#REF!`, or of a pivot chart. So does
// this, writing the copy anew in the elements Excel writes, and everything read
// of a cached chart — values, formats, blanks, names, category levels — is read
// of any chart the same way.

import type { PoNode, PoTree } from '@/core/po-helpers';
import { poChildren, poIs, poTag, poText, poVal } from '@/core/po-helpers';

/** A cell as a chart reads it. */
export interface ChartCell {
  /**
   * What it holds: a date is a `number`, `#N/A` alone is `notAvailable`, and a
   * formula the file states no value of, which Excel would work out and we do
   * not, is `uncalculated`.
   */
  readonly kind: 'number' | 'boolean' | 'text' | 'error' | 'notAvailable' | 'uncalculated';
  /** Its number, 1 or 0 for a boolean, and 0 — as Excel plots them — for the rest. */
  readonly value: number;
  /** What its sheet prints. */
  readonly text: string;
  /** Its number format's code. */
  readonly formatCode: string;
}

/** The cells of one column of a range, top to bottom; `undefined`, an empty one. */
export type ChartCellColumn = ReadonlyArray<ChartCell | undefined>;

/** The workbook a chart reads its cells from. */
export interface ChartCellSource {
  /** Whether the workbook's dates count from 1904. */
  readonly date1904: boolean;
  /**
   * The cells a reference names, column by column.
   *
   * @param formula     The reference, a `c:f`.
   * @param visibleOnly Whether the cells of hidden rows and columns are left out.
   * @param most        The most cells to look at.
   * @returns The columns, or `undefined` where it names no cells of the workbook.
   */
  readonly cellsOf: (
    formula: string,
    visibleOnly: boolean,
    most: number,
  ) => ReadonlyArray<ChartCellColumn> | undefined;
}

/** The categories of a range: one level of cells, or several, the innermost first. */
export interface ChartCategoryLevels {
  readonly inner: ChartCellColumn;
  readonly outer: ReadonlyArray<ChartCellColumn>;
}

/**
 * The levels of a category range: its columns, the last of them the innermost,
 * or its rows where the series runs along a row. Excel for Mac prints our probe
 * x9v's `G2:H5` as a, b, c, d over North and South.
 *
 * @param columns The range's columns.
 * @param along   The columns of the values it labels, which say which way it runs.
 * @returns Its levels.
 */
export function categoryLevels(
  columns: ReadonlyArray<ChartCellColumn>,
  along: ReadonlyArray<ChartCellColumn> = columns,
): ChartCategoryLevels {
  const rows = longest(columns);
  if (columns.length < 2 || rows < 2) return { inner: columns.flat(), outer: [] };
  const byRow = along.length > longest(along);
  const levels = byRow
    ? Array.from({ length: rows }, (_, r) => columns.map((column) => column[r]))
    : columns;
  return { inner: levels.at(-1)!, outer: levels.slice(0, -1).reverse() };
}

const longest = (columns: ReadonlyArray<ChartCellColumn>): number =>
  columns.reduce((most, column) => Math.max(most, column.length), 0);

/** The name several cells give a series: Excel sets their texts a space apart. */
export function nameOfCells(columns: ReadonlyArray<ChartCellColumn>): string {
  return columns
    .flat()
    .map((cell) => cell?.text ?? '')
    .filter((text) => text !== '')
    .join(' ');
}

const REFERENCES = new Set(['c:numRef', 'c:strRef', 'c:multiLvlStrRef']);
const CACHES = ['c:numCache', 'c:strCache', 'c:multiLvlStrCache'];

const element = (
  tag: string,
  children: ReadonlyArray<PoNode>,
  attributes: Readonly<Record<string, string>> = {},
): PoNode => ({
  [tag]: children,
  ':@': Object.fromEntries(Object.entries(attributes).map(([k, v]) => [`@_${k}`, v])),
});

const leaf = (tag: string, text: string): PoNode => element(tag, [{ '#text': text }]);

const pointCount = (n: number): PoNode => element('c:ptCount', [], { val: String(n) });

// The cells of a known value, each a `c:pt` under its index.
const pointsOf = (
  cells: ChartCellColumn,
  text: (cell: ChartCell) => string,
  attributes: (cell: ChartCell) => Readonly<Record<string, string>> = () => ({}),
): Array<PoNode> =>
  cells.flatMap((cell, idx) =>
    cell && cell.kind !== 'uncalculated'
      ? [element('c:pt', [leaf('c:v', text(cell))], { idx: String(idx), ...attributes(cell) })]
      : [],
  );

/** Cells as Excel caches numbers: text plots as 0, an empty cell has no point. */
function numberCache(cells: ChartCellColumn): PoNode {
  const code = cells.find((cell) => cell !== undefined)?.formatCode ?? 'General';
  return element('c:numCache', [
    leaf('c:formatCode', code),
    pointCount(cells.length),
    ...pointsOf(
      cells,
      (cell) => (cell.kind === 'notAvailable' ? '#N/A' : String(cell.value)),
      (cell) => (cell.formatCode === code ? {} : { formatCode: cell.formatCode }),
    ),
  ]);
}

function textCache(cells: ChartCellColumn): PoNode {
  return element('c:strCache', [pointCount(cells.length), ...pointsOf(cells, (cell) => cell.text)]);
}

function categoryCache({ inner, outer }: ChartCategoryLevels): PoNode {
  if (outer.length > 0) {
    return element('c:multiLvlStrCache', [
      pointCount(inner.length),
      ...[inner, ...outer].map((level) =>
        element(
          'c:lvl',
          pointsOf(level, (cell) => cell.text),
        ),
      ),
    ]);
  }
  // Categories whose every cell is hidden are blank, not numbered: one blank
  // label says so (our probe x9x's third chart).
  if (inner.length === 0) return element('c:strCache', [pointCount(1)]);
  const numbers = inner.every((cell) => cell === undefined || cell.kind === 'number');
  return numbers && inner.some((cell) => cell !== undefined)
    ? numberCache(inner)
    : textCache(inner);
}

/** Whether a reference has a copy of its cells: one of no points is none. */
function isCached(reference: PoNode): boolean {
  const cache = poChildren(reference).find((c) => CACHES.includes(poTag(c) ?? ''));
  if (!cache) return false;
  const count = Number(poVal(poChildren(cache).find((c) => poIs(c, 'c:ptCount'))) ?? 0);
  return count > 0 || poChildren(cache).some((c) => poIs(c, 'c:pt') || poIs(c, 'c:lvl'));
}

const formulaOf = (reference: PoNode | undefined): string =>
  poText(poChildren(reference).find((c) => poIs(c, 'c:f'))).trim();

/**
 * A chart part with each reference's cache read from the cells it names. One that
 * names no cells of the workbook stays as it is, and so do a cache of cells not
 * all worked out and a pivot chart's.
 *
 * @param tree   The parsed chart part.
 * @param source The workbook.
 * @param most   The most points each of `n` series keeps.
 * @returns The part, itself where it names no cells.
 */
export function withCellCaches(
  tree: PoTree,
  source: ChartCellSource,
  most: (n: number) => number,
): PoTree {
  const space = tree.find((c) => poIs(c, 'c:chartSpace'));
  const chart = poChildren(space).find((c) => poIs(c, 'c:chart'));
  // `c:plotVisOnly` — the cells of hidden rows and columns are plotted only
  // where it says 0: a chart silent about it leaves them out too (probe x9x).
  const plotVisOnly = poVal(poChildren(chart).find((c) => poIs(c, 'c:plotVisOnly')));
  const visibleOnly = plotVisOnly !== '0' && plotVisOnly !== 'false';
  const share = most(countSeries(chart));
  // A pivot chart (`c:pivotSource`) plots its table without the totals its
  // references take in: read from the cells, forum-mso-de-104083.xlsx's weeks
  // stood flat under a bar of their sum. Its copy is the only true one, and to
  // write its references again would bring the totals back.
  const pivot = poChildren(space).some((c) => poIs(c, 'c:pivotSource'));

  const copyOf = (reference: PoNode, role: string, series: PoNode | undefined): PoNode => {
    if (!pivot) return filled(reference, role, series);
    const copy = isCached(reference) ? reference : filled(reference, role, series);
    const tag = poTag(copy)!;
    return { ...copy, [tag]: poChildren(copy).filter((c) => !poIs(c, 'c:f')) };
  };
  const filled = (reference: PoNode, role: string, series: PoNode | undefined): PoNode => {
    const formula = formulaOf(reference);
    if (formula === '') return reference;
    // A name is read from a hidden row all the same.
    const columns = source.cellsOf(formula, visibleOnly && role !== 'c:tx', share);
    if (!columns) return reference;
    const unknown = columns.some((column) => column.some((cell) => cell?.kind === 'uncalculated'));
    if (unknown && isCached(reference)) return reference;
    const tag = poTag(reference)!;
    const kept = poChildren(reference).filter((c) => !CACHES.includes(poTag(c) ?? ''));
    return { ...reference, [tag]: [...kept, cacheFor(role, columns, series)] };
  };
  const cacheFor = (
    role: string,
    columns: ReadonlyArray<ChartCellColumn>,
    series: PoNode | undefined,
  ): PoNode => {
    if (role === 'c:tx') {
      return element('c:strCache', [
        pointCount(1),
        element('c:pt', [leaf('c:v', nameOfCells(columns))], { idx: '0' }),
      ]);
    }
    if (role === 'c:cat') {
      const values = poChildren(series).find((c) => poIs(c, 'c:val'));
      const formula = formulaOf(poChildren(values).find((c) => REFERENCES.has(poTag(c) ?? '')));
      const along = formula === '' ? undefined : source.cellsOf(formula, visibleOnly, share);
      return categoryCache(categoryLevels(columns, along));
    }
    const cells = columns.flat();
    // One text among a scatter's x values, and Excel counts its points instead.
    return role === 'c:xVal' && cells.some((cell) => cell?.kind === 'text')
      ? textCache(cells)
      : numberCache(cells);
  };
  const walk = (node: PoNode, role: string, series: PoNode | undefined): PoNode => {
    const tag = poTag(node);
    if (tag === undefined || tag === 'c:extLst') return node;
    if (REFERENCES.has(tag)) return copyOf(node, role, series);
    const within = tag === 'c:ser' ? node : series;
    const children = poChildren(node);
    const walked = children.map((child) => walk(child, tag, within));
    return walked.some((child, i) => child !== children[i]) ? { ...node, [tag]: walked } : node;
  };
  const out = tree.map((node) => walk(node, '', undefined));
  if (out.every((node, i) => node === tree[i])) return tree;
  // The dates just read count from where the workbook's do.
  if (!source.date1904 || poChildren(space).some((c) => poIs(c, 'c:date1904'))) return out;
  return out.map((node) =>
    poIs(node, 'c:chartSpace')
      ? {
          ...node,
          'c:chartSpace': [element('c:date1904', [], { val: '1' }), ...poChildren(node)],
        }
      : node,
  );
}

function countSeries(node: PoNode | undefined): number {
  return poChildren(node).reduce(
    (n, child) => n + (poIs(child, 'c:ser') ? 1 : countSeries(child)),
    0,
  );
}
