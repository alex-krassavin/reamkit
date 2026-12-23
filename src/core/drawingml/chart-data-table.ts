// §21.2.2.54 `c:dTable` — the table of a chart's values under its plot: a column a
// category, under the plot's own, and a row a series, its name and its key beside it.
// Measured on Excel for Mac's prints of our probes ch7b, ch15b and ch16, at 10 pt, and
// on LibreOffice's.

import type { ChartDataTable, ChartLineStyle } from '@/core/document-model';

/** What one row of the table says. */
export interface DataTableRow {
  /** The series' name, in the lines its column leaves it. */
  readonly name: ReadonlyArray<string>;
  /** The series' values as their cells print them, in the lines their columns leave them. */
  readonly cells: ReadonlyArray<ReadonlyArray<string>>;
}

/** What is known of the table before the plot is laid out. */
export interface DataTableAsk {
  readonly table: ChartDataTable;
  /** The names of the categories, each in the lines its column leaves it. */
  readonly heads: ReadonlyArray<ReadonlyArray<string>>;
  readonly rows: ReadonlyArray<DataTableRow>;
  /** Whether it stands apart from the plot, under the labels of a value axis that lies. */
  readonly apart: boolean;
  /** Whether a series among them has a line for a key. */
  readonly lineKeys: boolean;
  /** The height of a line of its text, and how much of it is over the baseline. */
  readonly linePt: number;
  readonly overPt: number;
  readonly byLibreOffice: boolean;
  /** How wide the chart is. */
  readonly chartPt: number;
  readonly widthOf: (text: string) => number;
}

/** The room a table takes and where its parts stand in it. */
export interface DataTableRoom {
  /** How wide the column of the names is, left of the plot. */
  readonly namesPt: number;
  /** How far the table reaches from its top. */
  readonly heightPt: number;
  /** Its head, the row of the categories. */
  readonly headPt: number;
  readonly rowPts: ReadonlyArray<number>;
  /** How far from the table's left a row's key begins, and how wide it is. */
  readonly key: { readonly atPt: number; readonly widthPt: number; readonly heightPt: number };
  /** …and its name. */
  readonly nameAtPt: number;
}

/** Where a table stands: the corner under the plot, y up, and how wide its columns run. */
export interface DataTablePlace {
  readonly left: number;
  readonly right: number;
  readonly top: number;
}

/** A line of the table's rules. */
export type TableRule = readonly [readonly [number, number], readonly [number, number]];

/** What a table is made of but for its text and keys, all in points. */
interface TableMeasures {
  /** How much higher than its line a row is. */
  readonly rowMore: number;
  /** …and the head, where it hangs from the plot, or stands apart. */
  readonly headMore: number;
  readonly headMoreApart: number;
  /** From the left of the table to a key, and how much of the key's side besides… */
  readonly toKey: number;
  readonly besideKey: number;
  /** …a filled one's side, in lines, and the length of a line's and of its cell… */
  readonly keySide: number;
  readonly lineKey: number;
  readonly lineKeyCell: number;
  /** …and on to the name. */
  readonly keyToName: number;
  /** From the left to a name without a key. */
  readonly toName: number;
  /** From the name to the plot. */
  readonly nameToPlot: number;
  /** How much of the chart's width the names take at most, and from the longest then to the plot. */
  readonly mostNames: number;
  readonly longNameToPlot: number;
}

const EXCEL: TableMeasures = {
  rowMore: 3.38,
  headMore: 3.18,
  headMoreApart: 0,
  toKey: 0.75,
  besideKey: 0.5,
  keySide: 0.45,
  lineKey: 19.2,
  lineKeyCell: 18.5,
  keyToName: -0.33,
  toName: 1.87,
  nameToPlot: 2.58,
  mostNames: 1 / 3,
  longNameToPlot: 1.5,
};

const LIBRE_OFFICE: TableMeasures = {
  rowMore: 3.53,
  headMore: 3.53,
  headMoreApart: 3.53,
  toKey: 2.83,
  besideKey: 0,
  keySide: 0.488,
  lineKey: 22.62,
  lineKeyCell: 22.62,
  keyToName: 4.62,
  toName: 1.81,
  nameToPlot: 1.71,
  mostNames: Infinity,
  longNameToPlot: 1.71,
};

/** Where a row's key begins and ends, and its name begins. */
function rowHead({
  table,
  lineKeys,
  linePt,
  byLibreOffice,
}: Pick<DataTableAsk, 'table' | 'lineKeys' | 'linePt' | 'byLibreOffice'>): Pick<
  DataTableRoom,
  'key' | 'nameAtPt'
> {
  const m = byLibreOffice ? LIBRE_OFFICE : EXCEL;
  const side = linePt * m.keySide;
  const cell = lineKeys ? m.lineKeyCell : side;
  const widthPt = lineKeys ? m.lineKey : side;
  const beside = side * m.besideKey;
  const toCell = m.toKey + beside;
  return {
    key: { atPt: toCell + (cell - widthPt) / 2, widthPt, heightPt: side },
    nameAtPt: table.keys ? toCell + cell + beside + m.keyToName : m.toName,
  };
}

/**
 * How wide a line of a name may be: Excel gives the names a third of the chart at most,
 * and a longer one goes on in another line.
 *
 * @param ask The table, its keys and its text.
 * @returns The width, in points; without end in LibreOffice.
 */
export function nameRoom(
  ask: Pick<DataTableAsk, 'table' | 'lineKeys' | 'linePt' | 'byLibreOffice' | 'chartPt'>,
): number {
  const m = ask.byLibreOffice ? LIBRE_OFFICE : EXCEL;
  return ask.chartPt * m.mostNames - rowHead(ask).nameAtPt - m.longNameToPlot;
}

/**
 * How much room the table takes: its names beside the plot, its rows under it.
 *
 * @param ask What it shows, and in what face.
 * @returns The room, and where its parts stand.
 */
export function dataTableRoom(ask: DataTableAsk): DataTableRoom {
  const m = ask.byLibreOffice ? LIBRE_OFFICE : EXCEL;
  const { linePt } = ask;
  const head = rowHead(ask);
  const widest = ask.rows
    .flatMap(({ name }) => name)
    .reduce((most, line) => Math.max(most, ask.widthOf(line)), 0);
  const linesOf = (cells: DataTableRow['cells']): number =>
    cells.reduce((most, lines) => Math.max(most, lines.length), 1);
  const headPt = linesOf(ask.heads) * linePt + (ask.apart ? m.headMoreApart : m.headMore);
  const rowPts = ask.rows.map(({ name, cells }) => linesOf([name, ...cells]) * linePt + m.rowMore);
  return {
    namesPt: Math.min(head.nameAtPt + widest + m.nameToPlot, ask.chartPt * m.mostNames),
    heightPt: rowPts.reduce((sum, h) => sum + h, headPt),
    headPt,
    rowPts,
    ...head,
  };
}

/** The baseline of the first of `lines` lines in the middle of a cell of the table. */
export const baselineIn = (
  { linePt, overPt }: Pick<DataTableAsk, 'linePt' | 'overPt'>,
  top: number,
  height: number,
  lines = 1,
): number => top - (height - lines * linePt) / 2 - overPt;

/**
 * The rules of the table: round it, between its rows and between its columns, each
 * where the chart asks for them. The head has no cell over the names, so the outline
 * steps in round it.
 *
 * @param table   What the chart asks for.
 * @param room    The table's room.
 * @param place   Where it stands: `left` and `right` those of its columns of values.
 * @param columns Where the columns end, left to right, from `left` to `right`.
 * @returns The lines.
 */
export function dataTableRules(
  { rowRules, columnRules, outline }: ChartDataTable,
  { namesPt, headPt, heightPt, rowPts }: DataTableRoom,
  { left, right, top }: DataTablePlace,
  columns: ReadonlyArray<number>,
): ReadonlyArray<TableRule> {
  const [edge, under, foot] = [left - namesPt, top - headPt, top - heightPt];
  const across = (y: number, from = edge): TableRule => [
    [from, y],
    [right, y],
  ];
  const down = (x: number, from = top): TableRule => [
    [x, from],
    [x, foot],
  ];
  let y = under;
  const between = rowPts.slice(0, -1).map((h) => (y -= h));
  const inner = columns.filter((x) => x > left + 0.01 && x < right - 0.01);
  const names: TableRule = [
    [left, top],
    [left, under],
  ];
  return [
    ...(outline ? [across(top, left), down(right), across(foot), down(edge, under)] : []),
    // The corner without a cell: its two sides are the outline's.
    ...(outline && !columnRules ? [names] : []),
    ...(outline && !rowRules
      ? [
          [
            [edge, under],
            [left, under],
          ] satisfies TableRule,
        ]
      : []),
    ...(rowRules ? [across(under), ...between.map((at) => across(at))] : []),
    ...(columnRules ? [down(left), ...inner.map((x) => down(x))] : []),
  ];
}

/** What the table is ruled in; none where its author took the rules away. */
export const tableStroke = (
  line: ChartLineStyle | undefined,
): { readonly strokeHex: string; readonly widthPt: number } | undefined =>
  line?.none
    ? undefined
    : { strokeHex: line?.colorHex ?? '898989', widthPt: line?.widthPt ?? 0.75 };
