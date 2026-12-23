// §21.2.2.204 `c:surfaceChart` and §21.2.2.203 `c:surface3DChart` — a sheet laid
// over a grid of values, a category to a column and a series to a row, coloured
// by the band of the value axis each part of it lies in. What is here is that
// sheet and the view it is seen in; where they stand on the chart, and what is
// written round them, is chart-geometry.ts's.

import type { ChartView3D } from '@/core/document-model';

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

/** The sheet between two neighbouring categories and two neighbouring series. */
export interface SheetCell {
  readonly pieces: ReadonlyArray<SheetPiece>;
  /** Where it crosses the value axis' major units, each line in the band over it. */
  readonly contours: ReadonlyArray<SheetLine>;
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

/** A cell's four triangles, which meet over its middle at the mean of its corners. */
function trianglesOf(
  corners: ReadonlyArray<SheetPoint>,
): Array<readonly [SheetPoint, SheetPoint, SheetPoint]> {
  const mean = (k: 0 | 1 | 2): number => corners.reduce((sum, p) => sum + p[k] / 4, 0);
  const middle: SheetPoint = [mean(0), mean(1), mean(2)];
  return corners.map((corner, i) => [corner, corners[(i + 1) % 4]!, middle] as const);
}

/** Where a triangle of the sheet crosses the major units between its corners. */
function contoursOf(
  triangle: readonly [SheetPoint, SheetPoint, SheetPoint],
  levels: ReadonlyArray<number>,
): Array<SheetLine> {
  const bands = triangle.map(([, v]) => bandOf(v, levels));
  const lines: Array<SheetLine> = [];
  for (let band = Math.min(...bands) + 1; band <= Math.max(...bands); band++) {
    const level = levels[band]!;
    const ends = triangle.flatMap((a, i) => {
      const b = triangle[(i + 1) % 3]!;
      return a[1] < level === b[1] < level ? [] : [between(a, b, level)];
    });
    if (ends.length === 2) lines.push({ band, from: ends[0]!, to: ends[1]! });
  }
  return lines;
}

/**
 * The sheet over a grid of values, cell by cell, each cut along the value axis'
 * major units. Between four values it is the four triangles that meet at their
 * mean, so that it leans to neither diagonal.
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
  // Of so many cells none is large enough for its middle to show: one band, one piece.
  const small = (grid.rows - 1) * (grid.columns - 1) >= SMALL_CELLS;
  const cells: Array<SheetCell> = [];
  for (let r = 0; r + 1 < grid.rows; r++) {
    for (let c = 0; c + 1 < grid.columns; c++) {
      const corners = cornersOf(grid, r, c);
      const bands = corners.map(([, v]) => bandOf(v, levels));
      const whole = bands.every((band) => band === bands[0]);
      if (whole && (small || isFlat(corners))) {
        const band = bands[0]!;
        cells.push({ corners, contours: [], pieces: [{ band, points: corners }] });
        continue;
      }
      const triangles = trianglesOf(corners);
      cells.push({
        corners,
        contours: triangles.flatMap((triangle) => contoursOf(triangle, levels)),
        pieces: triangles.flatMap((triangle) => piecesOf(triangle, levels)),
      });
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

/** All of a sheet that lies in one band or over it, by its outlines: what it leaves out runs the other way. */
export interface SheetRegion {
  readonly band: number;
  readonly rings: ReadonlyArray<ReadonlyArray<SheetPoint>>;
}

/**
 * A sheet as it is seen from above, the lowest band first, each with all that
 * lies over it: painted in that order no seam shows between two of them.
 */
export function regionsOf(cells: ReadonlyArray<SheetCell>): Array<SheetRegion> {
  const byBand = new Map<number, Array<SheetPiece>>();
  for (const piece of cells.flatMap((cell) => cell.pieces)) {
    const own = byBand.get(piece.band);
    if (own) own.push(piece);
    else byBand.set(piece.band, [piece]);
  }
  const outline = new Outline();
  return [...byBand.keys()]
    .sort((a, b) => b - a)
    .map((band) => {
      for (const { points } of byBand.get(band)!) outline.add(points);
      return { band, rings: outline.rings() };
    })
    .reverse();
}

/** The outline of polygons that lie side by side: the edges no two of them share. */
class Outline {
  /**
   * Each edge's end by its start, and the points by their names. A piece no wider
   * than a line runs along one edge both ways, so an edge may be there twice.
   */
  private readonly edges = new Map<string, Array<string>>();
  private readonly points = new Map<string, SheetPoint>();

  add(polygon: ReadonlyArray<SheetPoint>): void {
    const names = polygon.map((point) => {
      const name = `${point[0].toFixed(9)},${point[2].toFixed(9)}`;
      this.points.set(name, point);
      return name;
    });
    names.forEach((from, i) => {
      const to = names[(i + 1) % names.length]!;
      if (from === to) return;
      const back = this.edges.get(to);
      const at = back?.indexOf(from) ?? -1;
      if (at >= 0) {
        back!.splice(at, 1);
        return;
      }
      const ends = this.edges.get(from);
      if (ends) ends.push(to);
      else this.edges.set(from, [to]);
    });
  }

  rings(): Array<Array<SheetPoint>> {
    const left = new Map([...this.edges].map(([from, ends]) => [from, [...ends]]));
    const rings: Array<Array<SheetPoint>> = [];
    for (const start of left.keys()) {
      while (left.get(start)!.length > 0) {
        const ring: Array<SheetPoint> = [];
        let at = start;
        // As many edges reach a point as leave it, so a walk ends where it began.
        for (let next = left.get(at)?.pop(); next !== undefined; next = left.get(at)?.pop()) {
          ring.push(this.points.get(at)!);
          at = next;
          if (at === start) break;
        }
        const turns = ring.filter((point, i) =>
          isTurn(ring[(i || ring.length) - 1]!, point, ring[(i + 1) % ring.length]!),
        );
        if (turns.length >= 3) rings.push(turns);
      }
    }
    return rings;
  }
}

/** Whether an outline turns at a point, or runs straight on through it. */
function isTurn(before: SheetPoint, at: SheetPoint, after: SheetPoint): boolean {
  const [ax, az] = [at[0] - before[0], at[2] - before[2]];
  const [bx, bz] = [after[0] - at[0], after[2] - at[2]];
  return Math.abs(ax * bz - az * bx) > 1e-9 * Math.hypot(ax, az) * Math.hypot(bx, bz);
}

/** How a box is seen: where its points are on the page, and where the eye is. */
export interface SeenBox {
  /** Where a point of it is, each way from 0 to 1. */
  readonly at: (x: number, y: number, z: number) => readonly [number, number];
  /** Where the eye is over its floor, in the same measure; far off, a million of it away. */
  readonly eye: readonly [x: number, z: number];
}

/**
 * The cells of a sheet in the order they are painted in, those behind first. Any
 * line of sight runs away from the eye along the categories and into the series
 * both, so a cell can hide only such as are more cells away.
 */
export function backToFront(
  cells: ReadonlyArray<SheetCell>,
  [eyeX, eyeZ]: SeenBox['eye'],
  columns: number,
  rows: number,
): Array<SheetCell> {
  const away = ({ corners: [a, , c] }: SheetCell): number =>
    Math.abs((a[0] + c[0]) / 2 - eyeX) * (columns - 1) +
    Math.abs((a[2] + c[2]) / 2 - eyeZ) * (rows - 1);
  return cells
    .map((cell) => ({ cell, away: away(cell) }))
    .sort((a, b) => b.away - a.away)
    .map(({ cell }) => cell);
}

/** How far off an eye without a perspective stands. */
const FAR_OFF = 1e6;

/**
 * The view of a box `w` wide, `h` high and `d` deep, about its middle. The first
 * series stands in front, and a turn to the right shows the box's left side, as
 * Excel turns its 3-D columns.
 *
 * @param view Its angles; `perspective` is twice the angle the box fills in the
 *             eye, which Excel's own dialog shows as 15° where the file says 30.
 */
export function seenBox(view: ChartView3D, w: number, h: number, d: number): SeenBox {
  const rad = Math.PI / 180;
  const [sinX, cosX] = [Math.sin(view.rotX * rad), Math.cos(view.rotX * rad)];
  const [sinY, cosY] = [Math.sin(view.rotY * rad), Math.cos(view.rotY * rad)];
  const eyeAt = (x: number, z: number): SeenBox['eye'] => [0.5 + x / w, 0.5 + z / d];
  if (view.rightAngles) {
    return {
      at: (x, y, z) => {
        const bz = (z - 0.5) * d;
        return [(x - 0.5) * w + bz * sinY, (y - 0.5) * h + bz * sinX];
      },
      eye: eyeAt(FAR_OFF * sinY, -FAR_OFF),
    };
  }
  const half = Math.hypot(w, h, d) / 2;
  const angle = Math.min(120, view.perspective / 2) * rad;
  // Never inside the box, however wide the angle.
  const away = angle > 0 ? Math.max(half * 1.1, half / Math.tan(angle / 2)) : FAR_OFF;
  return {
    at: (x, y, z) => {
      const [bx, by, bz] = [(x - 0.5) * w, (y - 0.5) * h, (z - 0.5) * d];
      const deep = bz * cosY - bx * sinY;
      const near = angle > 0 ? away / (away + deep * cosX - by * sinX) : 1;
      return [(bx * cosY + bz * sinY) * near, (by * cosX + deep * sinX) * near];
    },
    eye: eyeAt(away * cosX * sinY, -away * cosX * cosY),
  };
}
