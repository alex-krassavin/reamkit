// §21.2.2.204 `c:surfaceChart` and §21.2.2.203 `c:surface3DChart` — a sheet laid
// over a grid of values, a category to a column and a series to a row, coloured
// by the band of the value axis each part of it lies in. What is here is that
// sheet; the box it stands in is chart-box.ts's, and where they stand on the chart,
// and what is written round them, chart-geometry.ts's.

import type { SeenBox } from '@/core/drawingml/chart-box';

/** A point of the sheet: how far along the categories, up the values, into the series. */
export type SheetPoint = readonly [x: number, value: number, z: number];

/** A part of the sheet that lies in one band of the value axis. */
export interface SheetPiece {
  /** Which band, from the lowest. */
  readonly band: number;
  readonly points: ReadonlyArray<SheetPoint>;
}

/** A stretch of a line on the sheet, in one band. */
export interface SheetLine {
  readonly band: number;
  readonly from: SheetPoint;
  readonly to: SheetPoint;
}

type SheetTriangle = readonly [SheetPoint, SheetPoint, SheetPoint];

/** A flat part of the sheet, cut along the value axis' major units. */
export interface SheetFace {
  readonly corners: ReadonlyArray<SheetPoint>;
  readonly pieces: ReadonlyArray<SheetPiece>;
  /** Where it crosses those units, each line in the band under it. */
  readonly contours: ReadonlyArray<SheetLine>;
}

/** The sheet between two neighbouring categories and two neighbouring series. */
export interface SheetCell {
  /** The two triangles it is folded into; one alone where it is not. */
  readonly faces: ReadonlyArray<SheetFace>;
  /** Its corners, round it. */
  readonly corners: readonly [SheetPoint, SheetPoint, SheetPoint, SheetPoint];
}

/** Past so many rows or columns a cell is under two points of any page. */
const MOST_ACROSS = 150;

/** As many cells as leave each a few points of a chart. */
const SMALL_CELLS = 1000;

/** The band a value lies in: the last whose foot is not over it. */
export function bandOf(value: number, levels: ReadonlyArray<number>): number {
  let lo = 0;
  let hi = levels.length - 2;
  while (lo < hi) {
    const mid = (lo + hi + 1) >> 1;
    if (levels[mid]! <= value) lo = mid;
    else hi = mid - 1;
  }
  return lo;
}

/** Every `step`th of `count` places, the last always among them. */
function placesBy(step: number, count: number): Array<number> {
  const out: Array<number> = [];
  for (let i = 0; i < count - 1; i += step) out.push(i);
  out.push(count - 1);
  return out;
}

/** The grid the sheet is laid over: each corner's place from 0 to 1 and its value. */
interface SheetGrid {
  readonly columns: number;
  readonly rows: number;
  readonly at: (row: number, column: number) => SheetPoint;
}

/**
 * The grid of a chart's values, as fine as it can be drawn.
 *
 * @param rows    The values of each series.
 * @param columns How many categories there are.
 * @param levels  The value axis' major units, from its foot to its head. A value
 *                past them is drawn at the end it is past.
 * @param most    How many pieces it may be cut into.
 */
function gridOf(
  rows: ReadonlyArray<ReadonlyArray<number>>,
  columns: number,
  levels: ReadonlyArray<number>,
  most: number,
): SheetGrid {
  const [low, high] = [levels[0]!, levels.at(-1)!];
  const valueAt = (row: number, column: number): number =>
    Math.min(high, Math.max(low, rows[row]?.[column] ?? 0));
  const of = (step: number): SheetGrid => {
    const own = [placesBy(step, columns), placesBy(step, rows.length)] as const;
    return {
      columns: own[0].length,
      rows: own[1].length,
      at: (row, column) => {
        const [c, r] = [own[0][column]!, own[1][row]!];
        return [c / (columns - 1), valueAt(r, c), r / (rows.length - 1)];
      },
    };
  };
  let step = Math.ceil(Math.max(columns, rows.length) / MOST_ACROSS);
  for (;;) {
    const grid = of(step);
    if ((grid.columns <= 2 && grid.rows <= 2) || piecesIn(grid, levels) <= most) return grid;
    step = Math.ceil(step * 1.3);
  }
}

/** About how many pieces a grid is cut into. */
function piecesIn(grid: SheetGrid, levels: ReadonlyArray<number>): number {
  let sum = 0;
  for (let r = 0; r + 1 < grid.rows; r++) {
    for (let c = 0; c + 1 < grid.columns; c++) {
      // A triangle crosses fewer bands than its cell does, half of them or so.
      const bands = cornersOf(grid, r, c).map(([, v]) => bandOf(v, levels));
      const across = Math.max(...bands) - Math.min(...bands);
      sum += across === 0 ? 1 : 4 + 2 * across;
    }
  }
  return sum;
}

const cornersOf = (grid: SheetGrid, r: number, c: number): SheetCell['corners'] => [
  grid.at(r, c),
  grid.at(r, c + 1),
  grid.at(r + 1, c + 1),
  grid.at(r + 1, c),
];

/** The point between two where the sheet has a value they lie either side of. */
function between(a: SheetPoint, b: SheetPoint, value: number): SheetPoint {
  const t = (value - a[1]) / (b[1] - a[1]);
  return [a[0] + (b[0] - a[0]) * t, value, a[2] + (b[2] - a[2]) * t];
}

/** What of a polygon on the sheet lies on one side of a value. */
function sideOfValue(
  points: ReadonlyArray<SheetPoint>,
  value: number,
  above: boolean,
): Array<SheetPoint> {
  const out: Array<SheetPoint> = [];
  const inside = ([, v]: SheetPoint): boolean => (above ? v >= value : v <= value);
  points.forEach((a, i) => {
    const b = points[(i + 1) % points.length]!;
    if (inside(a)) out.push(a);
    if (inside(a) !== inside(b)) out.push(between(a, b, value));
  });
  return out;
}

/** A cell's two triangles: it is folded along the diagonal that stands higher, as Excel folds it. */
function trianglesOf([a, b, c, d]: SheetCell['corners']): Array<SheetTriangle> {
  return a[1] + c[1] >= b[1] + d[1]
    ? [
        [a, b, c],
        [a, c, d],
      ]
    : [
        [a, b, d],
        [b, c, d],
      ];
}

/** Where a triangle of the sheet crosses the major units between its corners. */
function contoursOf(triangle: SheetTriangle, levels: ReadonlyArray<number>): Array<SheetLine> {
  const bands = triangle.map(([, v]) => bandOf(v, levels));
  const lines: Array<SheetLine> = [];
  for (let band = Math.min(...bands) + 1; band <= Math.max(...bands); band++) {
    const level = levels[band]!;
    const ends = triangle.flatMap((a, i) => {
      const b = triangle[(i + 1) % 3]!;
      return a[1] < level === b[1] < level ? [] : [between(a, b, level)];
    });
    if (ends.length === 2) lines.push({ band: band - 1, from: ends[0]!, to: ends[1]! });
  }
  return lines;
}

/**
 * The sheet over a grid of values, cell by cell, each cut along the value axis'
 * major units.
 *
 * @param rows    The values of each series.
 * @param columns How many categories there are.
 * @param levels  The value axis' major units, from its foot to its head.
 * @param most    About how many pieces it may be cut into; past them it is coarser.
 */
export function sheetCells(
  rows: ReadonlyArray<ReadonlyArray<number>>,
  columns: number,
  levels: ReadonlyArray<number>,
  most: number,
): Array<SheetCell> {
  if (rows.length < 2 || columns < 2 || levels.length < 2) return [];
  const grid = gridOf(rows, columns, levels, most);
  // Of so many cells none is large enough for its fold to show: one band, one piece.
  const small = (grid.rows - 1) * (grid.columns - 1) >= SMALL_CELLS;
  const cells: Array<SheetCell> = [];
  for (let r = 0; r + 1 < grid.rows; r++) {
    for (let c = 0; c + 1 < grid.columns; c++) {
      const corners = cornersOf(grid, r, c);
      const bands = corners.map(([, v]) => bandOf(v, levels));
      const whole = bands.every((band) => band === bands[0]);
      if (whole && (small || isFlat(corners))) {
        const band = bands[0]!;
        const pieces = [{ band, points: corners }];
        cells.push({ corners, faces: [{ corners, contours: [], pieces }] });
        continue;
      }
      const faces = trianglesOf(corners).map((triangle) => ({
        corners: triangle,
        contours: contoursOf(triangle, levels),
        pieces: piecesOf(triangle, levels),
      }));
      cells.push({ corners, faces });
    }
  }
  return cells;
}

/** A triangle of the sheet, cut along the major units between its corners. */
function piecesOf(
  triangle: ReadonlyArray<SheetPoint>,
  levels: ReadonlyArray<number>,
): Array<SheetPiece> {
  const bands = triangle.map(([, v]) => bandOf(v, levels));
  const cut: Array<SheetPiece> = [];
  for (let band = Math.min(...bands); band <= Math.max(...bands); band++) {
    const over = sideOfValue(triangle, levels[band]!, true);
    const points = sideOfValue(over, levels[band + 1]!, false);
    if (points.length >= 3) cut.push({ band, points });
  }
  return cut;
}

/** Whether a cell's four corners lie in one plane. */
function isFlat([a, b, c, d]: SheetCell['corners']): boolean {
  const span = Math.max(a[1], b[1], c[1], d[1]) - Math.min(a[1], b[1], c[1], d[1]);
  return Math.abs(a[1] + c[1] - b[1] - d[1]) <= span * 1e-9;
}

/** A straight line on the sheet, cut where the bands change. */
export function cutByBand(
  a: SheetPoint,
  b: SheetPoint,
  levels: ReadonlyArray<number>,
): Array<SheetLine> {
  const [low, high] = a[1] <= b[1] ? [a, b] : [b, a];
  const lines: Array<SheetLine> = [];
  const top = bandOf(high[1], levels);
  let from = low;
  for (let band = bandOf(low[1], levels); band < top; band++) {
    const to = between(low, high, levels[band + 1]!);
    lines.push({ band, from, to });
    from = to;
  }
  if (from !== high) lines.push({ band: top, from, to: high });
  return lines;
}

/** The grid's own lines, along the categories and into the series, each once. */
export function meshLines(
  cells: ReadonlyArray<SheetCell>,
  levels: ReadonlyArray<number>,
): Array<SheetLine> {
  return cells.flatMap(({ corners: [a, b, c, d] }) => [
    ...cutByBand(a, b, levels),
    ...cutByBand(a, d, levels),
    ...(b[0] === 1 ? cutByBand(b, c, levels) : []),
    ...(d[2] === 1 ? cutByBand(d, c, levels) : []),
  ]);
}

/**
 * The faces of a sheet in the order they are painted in, those behind first. Any
 * line of sight runs away from the eye along the categories and into the series
 * both, so a cell can hide only such as are more cells away.
 */
export function backToFront(
  cells: ReadonlyArray<SheetCell>,
  [eyeX, , eyeZ]: SeenBox['eye'],
  columns: number,
  rows: number,
): Array<{ readonly cell: SheetCell; readonly faces: ReadonlyArray<SheetFace> }> {
  const away = ({ corners: [a, , c] }: SheetCell): number =>
    Math.abs((a[0] + c[0]) / 2 - eyeX) * (columns - 1) +
    Math.abs((a[2] + c[2]) / 2 - eyeZ) * (rows - 1);
  return cells
    .map((cell) => ({ cell, away: away(cell) }))
    .sort((a, b) => b.away - a.away)
    .map(({ cell }) => {
      const [first, second] = cell.faces;
      const faces = second && isNearer(first!, second, eyeX, eyeZ) ? [second, first!] : cell.faces;
      return { cell, faces };
    });
}

/** Whether the first of a cell's two triangles is on the eye's side of the fold between them. */
function isNearer(first: SheetFace, second: SheetFace, eyeX: number, eyeZ: number): boolean {
  const [from, to] = first.corners.filter((p) => second.corners.includes(p));
  const own = first.corners.find((p) => !second.corners.includes(p));
  if (!from || !to || !own) return false;
  const sideOf = (x: number, z: number): number =>
    (to[0] - from[0]) * (z - from[2]) - (to[2] - from[2]) * (x - from[0]);
  return sideOf(own[0], own[2]) * sideOf(eyeX, eyeZ) > 0;
}
