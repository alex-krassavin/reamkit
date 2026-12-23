// The silhouette of a shape as a picture in greys: how much of each point is
// covered by its fill, by the line round it and by the heads of that line, and
// softened. It is what a blurred shadow is drawn with in a PDF, whose operators
// know no blur (ISO 32000-1 §8.5).

import type { ShadowPicture, StrokeStyle, VectorPath, VectorShape } from '@/core/vector';

import { SHADOW_REACH, shadowSigma } from '@/core/drawingml/shape-shadow';
import { gradientField, outlineOf } from '@/pdf/page-ground';

type Point = readonly [number, number];
type Ring = ReadonlyArray<Point>;
type Matrix = VectorShape['transform'];

/** A picture in greys, its rows from the top, over a part of the page (y down). */
export interface Silhouette {
  readonly x: number;
  readonly y: number;
  /** The side of one of its points, in points of the page. */
  readonly step: number;
  readonly columns: number;
  readonly rows: number;
  /** How dark each point is, 0…255. */
  readonly values: Uint8Array;
}

/** The finest a silhouette is drawn: 300 points to the inch. */
const FINEST_PT = 0.24;
/** Points of the picture to one sigma of the blur: a soft edge needs no more. */
const STEPS_IN_SIGMA = 6;
const MOST_POINTS = 1_500_000;
/** Lines one row of the picture is looked at along. */
const LINES_IN_ROW = 4;
const CURVE_STEPS = 24;
const ROUND_STEPS = 24;
const MITER_LIMIT = 10;

/**
 * The shadow of a shape as a picture.
 *
 * @param shape  The shape, its shadow as it falls and its transform to the page.
 * @param maskOf How see-through a picture is that casts the shadow.
 * @returns The picture, its darkness that of the shadow, placed as if the shape's
 *   transform moved it nowhere and the shadow had no offset; `undefined` where
 *   there is nothing to see.
 */
export function silhouetteOf(
  shape: VectorShape,
  maskOf?: (resourceName: string) => PictureMask | undefined,
): Silhouette | undefined {
  const { shadow, paths } = shape;
  if (!shadow) return undefined;
  const [a, b, c, d] = shape.transform;
  const at: Matrix = [a, b, c, d, 0, 0];
  const { line, fillAlpha = 1 } = shadow;
  const isFaces = paths.some((path) => path.apart === true);
  const filled = fillAlpha <= 0 ? [] : isFaces ? paths.map((path) => [path]) : [paths];
  const fills = filled.map((of) => outlineOf(of, at, CURVE_STEPS));
  const drawn = line ? penRings(shadow.linePaths ?? paths, line, at) : [];
  drawn.push(
    ...(shadow.heads ?? []).flatMap((p) => outlineOf([p], at, CURVE_STEPS).rings.map(positive)),
  );
  const points = [...fills.flatMap((fill) => fill.rings), ...drawn].flat();
  if (points.length === 0) return undefined;
  const sigma = shadowSigma(shadow.blurPt);
  const [x0, x1] = spanOf(points, 0);
  const [y0, y1] = spanOf(points, 1);
  const reach = SHADOW_REACH * sigma;
  const [width, height] = [x1 - x0 + 2 * reach, y1 - y0 + 2 * reach];
  const step = Math.max(
    FINEST_PT,
    sigma / STEPS_IN_SIGMA,
    Math.sqrt((width * height) / MOST_POINTS),
  );
  const grid: Grid = {
    // One point of nothing on every side.
    x: x0 - reach - step,
    y: y0 - reach - step,
    step,
    columns: Math.ceil(width / step) + 2,
    rows: Math.ceil(height / step) + 2,
  };
  const { fillFade, fillPicture } = shadow;
  const field = fillFade
    ? gradientField({ paths, transform: at }, fillFade)
    : fillPicture && pictureField(fillPicture, at, maskOf?.(fillPicture.resourceName));
  let seen: Float32Array<ArrayBuffer> | undefined;
  for (const fill of fills) {
    const part = coverageOf(fill.rings, fill.evenOdd, grid);
    if (!seen) seen = part;
    else for (let i = 0; i < part.length; i++) seen[i] = Math.max(seen[i]!, part[i]!);
  }
  if (seen && (field || fillAlpha < 1)) {
    for (let i = 0; i < seen.length; i++) {
      if (seen[i] === 0) continue;
      const alpha = field
        ? field(
            grid.x + ((i % grid.columns) + 0.5) * step,
            grid.y + (Math.floor(i / grid.columns) + 0.5) * step,
          ).alpha
        : fillAlpha;
      seen[i]! *= alpha;
    }
  }
  if (drawn.length > 0) {
    const part = coverageOf(drawn, false, grid);
    const alpha = line?.alpha ?? 1;
    if (!seen) seen = part.map((v) => v * alpha);
    else for (let i = 0; i < part.length; i++) seen[i]! += (1 - seen[i]!) * part[i]! * alpha;
  }
  if (!seen) return undefined;
  const soft = soften(seen, grid, sigma / step);
  const values = Uint8Array.from(soft, (v) => Math.round(Math.min(v, 1) * shadow.alpha * 255));
  return { ...grid, values };
}

type Grid = Omit<Silhouette, 'values'>;

/** How opaque a picture is, 0…255 a pixel, its rows from the top. */
export interface PictureMask {
  readonly widthPx: number;
  readonly heightPx: number;
  readonly alpha: Uint8Array;
}

/** Where in a tile a place in a row of them is, every second one of them mirrored or none. */
function inTile(at: number, mirrored = false): number {
  const tile = Math.floor(at);
  return mirrored && tile % 2 !== 0 ? tile + 1 - at : at - tile;
}

/** How opaque a picture is at a point of the page, 0…1; nothing where it does not reach. */
function pictureField(
  picture: ShadowPicture,
  [a, b, c, d]: Matrix,
  mask: PictureMask | undefined,
): (x: number, y: number) => { readonly alpha: number } {
  const { map, repeats, flip, crop, alpha: most = 1 } = picture;
  const { left = 0, top = 0, right = 0, bottom = 0 } = crop ?? {};
  const det = a * d - b * c;
  return (x, y) => {
    let u = ((d * x - c * y) / det - map[4]) / map[0];
    let v = ((a * y - b * x) / det - map[5]) / map[3];
    if (repeats) [u, v] = [inTile(u, flip?.includes('x')), inTile(v, flip?.includes('y'))];
    if (!(u >= 0 && u <= 1 && v >= 0 && v <= 1)) return { alpha: 0 };
    if (!mask) return { alpha: most };
    const pixel = (at: number, from: number, to: number, count: number): number =>
      Math.min(count - 1, Math.floor((from + at * (1 - from - to)) * count));
    const row = pixel(v, top, bottom, mask.heightPx);
    const seen = mask.alpha[row * mask.widthPx + pixel(u, left, right, mask.widthPx)] ?? 0;
    return { alpha: (seen / 255) * most };
  };
}

/** How much of each point of the grid is inside the rings, by exact widths along a few lines of each row. */
function coverageOf(
  rings: ReadonlyArray<Ring>,
  evenOdd: boolean,
  grid: Grid,
): Float32Array<ArrayBuffer> {
  const { columns, rows, step } = grid;
  const lines = rows * LINES_IN_ROW;
  const crossings: Array<Array<Point> | undefined> = new Array<undefined>(lines).fill(undefined);
  for (const ring of rings) {
    for (let i = 0; i < ring.length; i++) {
      const [ax, ay] = ring[i]!;
      const [bx, by] = ring[(i + 1) % ring.length]!;
      if (ay === by) continue;
      const lineOf = (y: number): number => ((y - grid.y) / step) * LINES_IN_ROW - 0.5;
      const [from, to] = ay < by ? [lineOf(ay), lineOf(by)] : [lineOf(by), lineOf(ay)];
      const slope = (bx - ax) / (by - ay);
      for (let l = Math.max(0, Math.ceil(from)); l < Math.min(lines, to); l++) {
        const y = grid.y + ((l + 0.5) / LINES_IN_ROW) * step;
        (crossings[l] ??= []).push([(ax + (y - ay) * slope - grid.x) / step, by > ay ? 1 : -1]);
      }
    }
  }
  const out = new Float32Array(columns * rows);
  // The change from one point to the next, summed up along the row in the end.
  const change = new Float32Array(columns + 2);
  const turn = (x: number, by: number): void => {
    const at = Math.max(0, Math.min(columns, x));
    const column = Math.floor(at);
    change[column]! += by * (1 - (at - column));
    change[column + 1]! += by * (at - column);
  };
  for (let row = 0; row < rows; row++) {
    let isEmpty = true;
    for (let k = 0; k < LINES_IN_ROW; k++) {
      const found = crossings[row * LINES_IN_ROW + k];
      if (!found) continue;
      isEmpty = false;
      found.sort((p, q) => p[0] - q[0]);
      let winding = 0;
      for (const [x, by] of found) {
        const was = evenOdd ? winding % 2 !== 0 : winding !== 0;
        winding += by;
        const is = evenOdd ? winding % 2 !== 0 : winding !== 0;
        if (is !== was) turn(x, is ? 1 : -1);
      }
    }
    if (isEmpty) continue;
    let sum = 0;
    for (let column = 0; column < columns; column++) {
      sum += change[column]!;
      out[row * columns + column] = Math.max(0, Math.min(1, sum / LINES_IN_ROW));
    }
    change.fill(0);
  }
  return out;
}

/** What a pen paints that follows the paths, as rings on the page that may lie over each other. */
function penRings(paths: ReadonlyArray<VectorPath>, pen: StrokeStyle, at: Matrix): Array<Ring> {
  const half = pen.widthPt / 2;
  const out: Array<Ring> = [];
  const add = (ring: Ring): void => {
    const [a, b, c, d, e, f] = at;
    out.push(positive(ring.map(([x, y]) => [a * x + c * y + e, b * x + d * y + f])));
  };
  const disc = ([x, y]: Point): void => {
    add(
      Array.from({ length: ROUND_STEPS }, (_, i) => {
        const angle = (i / ROUND_STEPS) * 2 * Math.PI;
        return [x + half * Math.cos(angle), y + half * Math.sin(angle)] as const;
      }),
    );
  };
  const { rings } = outlineOf(paths, [1, 0, 0, 1, 0, 0], CURVE_STEPS);
  for (const ring of rings) {
    const line = ring.filter((p, i) => i === 0 || !isSame(p, ring[i - 1]!));
    const isClosed = line.length > 2 && isSame(line[0]!, line.at(-1)!);
    const pieces = pen.dash?.some((v) => v > 0) ? dashed(line, pen.dash) : [line];
    for (const piece of pieces) {
      const whole = piece === line && isClosed;
      strokePiece(piece, whole);
    }
  }
  return out;

  function strokePiece(line: Ring, isClosed: boolean): void {
    if (line.length === 1) {
      if (pen.cap === 'round') disc(line[0]!);
      return;
    }
    const sides = line.slice(1).map((q, i) => {
      const p = line[i]!;
      const length = Math.hypot(q[0] - p[0], q[1] - p[1]);
      return { p, q, ux: (q[0] - p[0]) / length, uy: (q[1] - p[1]) / length };
    });
    sides.forEach(({ p, q, ux, uy }, i) => {
      const [nx, ny] = [-uy * half, ux * half];
      const over = pen.cap === 'square' && !isClosed ? half : 0;
      const [s, e] = [i === 0 ? over : 0, i === sides.length - 1 ? over : 0];
      const [px, py] = [p[0] - ux * s, p[1] - uy * s];
      const [qx, qy] = [q[0] + ux * e, q[1] + uy * e];
      add([
        [px + nx, py + ny],
        [qx + nx, qy + ny],
        [qx - nx, qy - ny],
        [px - nx, py - ny],
      ]);
      const next = sides[i + 1] ?? (isClosed ? sides[0] : undefined);
      if (next) corner(q, [ux, uy], [next.ux, next.uy]);
    });
    if (pen.cap === 'round' && !isClosed) {
      disc(line[0]!);
      disc(line.at(-1)!);
    }
  }

  function corner([x, y]: Point, [ux, uy]: Point, [vx, vy]: Point): void {
    const cross = ux * vy - uy * vx;
    const dot = ux * vx + uy * vy;
    if (Math.abs(cross) < 1e-6 && dot > 0) return;
    if (pen.join === 'round') {
      disc([x, y]);
      return;
    }
    // The outer side is the one the line turns away from.
    const side = cross > 0 ? -half : half;
    const from: Point = [x - uy * side, y + ux * side];
    const to: Point = [x - vy * side, y + vx * side];
    // §8.4.3.5 — the miter's length against the line's width.
    const share = Math.sqrt((1 + dot) / 2);
    const isPointed = pen.join !== 'bevel' && share > 1 / MITER_LIMIT;
    const [mx, my] = [from[0] + to[0] - 2 * x, from[1] + to[1] - 2 * y];
    const long = half / share / (Math.hypot(mx, my) || 1);
    add([[x, y], from, ...(isPointed ? [[x + mx * long, y + my * long] as const] : []), to]);
  }
}

/** The dashes of a line, from its start on. */
function dashed(line: Ring, pattern: ReadonlyArray<number>): Array<Ring> {
  const out: Array<Ring> = [];
  let index = 0;
  let left = pattern[0]!;
  let piece: Array<Point> = [line[0]!];
  const isOn = (): boolean => index % 2 === 0;
  for (let i = 1; i < line.length; i++) {
    let from = line[i - 1]!;
    const to = line[i]!;
    let rest = Math.hypot(to[0] - from[0], to[1] - from[1]);
    while (rest > left) {
      const share = left / rest;
      from = [from[0] + (to[0] - from[0]) * share, from[1] + (to[1] - from[1]) * share];
      rest -= left;
      if (isOn()) out.push([...piece, from]);
      index++;
      left = Math.max(pattern[index % pattern.length]!, 1e-3);
      piece = [from];
    }
    left -= rest;
    if (rest > 0) piece.push(to);
  }
  if (isOn() && piece.length > 1) out.push(piece);
  return out;
}

const isSame = (p: Point, q: Point): boolean =>
  Math.abs(p[0] - q[0]) < 1e-9 && Math.abs(p[1] - q[1]) < 1e-9;

/** A ring run through one way round, so that many of them fill as one. */
function positive(ring: Ring): Ring {
  let area = 0;
  for (let i = 0; i < ring.length; i++) {
    const [p, q] = [ring[i]!, ring[(i + 1) % ring.length]!];
    area += p[0] * q[1] - q[0] * p[1];
  }
  return area < 0 ? [...ring].reverse() : ring;
}

function spanOf(points: ReadonlyArray<Point>, axis: 0 | 1): [number, number] {
  let [min, max] = [Infinity, -Infinity];
  for (const point of points) {
    min = Math.min(min, point[axis]);
    max = Math.max(max, point[axis]);
  }
  return [min, max];
}

/**
 * A Gaussian of `sigma` points, as three means in a row over a window whose
 * outermost points count for a part (Gwosdek et al., "Theoretical Foundations of
 * Gaussian Convolution by Extended Box Filtering", 2011).
 */
function soften(
  values: Float32Array<ArrayBuffer>,
  { columns, rows }: Grid,
  sigma: number,
): Float32Array {
  if (sigma < 0.1) return values;
  const spread = (sigma * sigma) / 3;
  const r = Math.floor((Math.sqrt(12 * spread + 1) - 1) / 2);
  const part = ((2 * r + 1) * (r * (r + 1) - 3 * spread)) / (6 * (spread - (r + 1) * (r + 1)));
  const share = 1 / (2 * r + 1 + 2 * part);
  let from = values;
  let to = new Float32Array(values.length);
  const pass = (count: number, along: number, others: number, across: number): void => {
    for (let o = 0; o < others; o++) {
      const start = o * across;
      const at = (i: number): number => (i < 0 || i >= count ? 0 : from[start + i * along]!);
      let sum = 0;
      for (let i = 0; i <= r; i++) sum += at(i);
      for (let i = 0; i < count; i++) {
        to[start + i * along] = share * (sum + part * (at(i - r - 1) + at(i + r + 1)));
        sum += at(i + r + 1) - at(i - r);
      }
    }
    [from, to] = [to, from];
  };
  for (let i = 0; i < 3; i++) pass(columns, 1, rows, columns);
  for (let i = 0; i < 3; i++) pass(rows, columns, columns, 1);
  return from;
}
