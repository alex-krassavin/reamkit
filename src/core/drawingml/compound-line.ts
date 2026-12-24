// §20.1.10.15 `a:ln @cmpd` — a line that is several side by side within its width. Excel for
// Mac prints each as what lies between two parallels of the outline (our probe dml1): the
// parts of the width below are read from there, counted from the outside of a shape in.

import type { ShapeLine } from '@/core/document-model';
import type { PathSegment, StrokeStyle, VectorPath, VectorShape } from '@/core/vector';

type Compound = Exclude<NonNullable<ShapeLine['compound']>, 'sng'>;

/** Where each of the lines begins and ends, in shares of the width. */
const LINES: Readonly<Record<Compound, ReadonlyArray<readonly [number, number]>>> = {
  dbl: [
    [0, 1 / 3],
    [2 / 3, 1],
  ],
  thickThin: [
    [0, 0.6],
    [0.8, 1],
  ],
  thinThick: [
    [0, 0.2],
    [0.4, 1],
  ],
  tri: [
    [0, 1 / 6],
    [1 / 3, 2 / 3],
    [5 / 6, 1],
  ],
};

/**
 * The lines that a line of several side by side is.
 *
 * @param paths     The outline it follows, in a frame whose y runs up.
 * @param stroke    The line: its whole width.
 * @param compound  Which lines there are.
 * @param transform Where the frame lies on the page.
 * @returns A shape for each line, from the outside in. The outside of a line that is not closed
 *          is taken to be on its left, as it is for an outline that goes round clockwise.
 */
export function compoundLines(
  paths: ReadonlyArray<VectorPath>,
  stroke: StrokeStyle,
  compound: Compound,
  transform: VectorShape['transform'],
): Array<VectorShape> {
  const side = goesRoundLeft(paths) ? -1 : 1;
  return LINES[compound].map(([from, to]) => ({
    paths: paths.map(({ segments, ...rest }) => ({
      ...rest,
      segments: parallelTo(segments, side * stroke.widthPt * (0.5 - (from + to) / 2)),
    })),
    transform,
    stroke: { ...stroke, widthPt: stroke.widthPt * (to - from) },
  }));
}

type Point = readonly [number, number];
/** A piece of a path: a straight one, or a curve with its two handles. */
interface Piece {
  readonly from: Point;
  readonly to: Point;
  readonly handles?: readonly [Point, Point];
}

const plus = ([a, b]: Point, [c, d]: Point, times = 1): Point => [a + c * times, b + d * times];
const minus = (p: Point, q: Point): Point => plus(p, q, -1);
const dot = ([a, b]: Point, [c, d]: Point): number => a * c + b * d;
const cross = ([a, b]: Point, [c, d]: Point): number => a * d - b * c;
const midway = (p: Point, q: Point): Point => [(p[0] + q[0]) / 2, (p[1] + q[1]) / 2];
const unit = (p: Point): Point => {
  const length = Math.hypot(...p);
  return length < NEAR_PT ? [0, 0] : [p[0] / length, p[1] / length];
};

/** Points nearer to each other than this are one. */
const NEAR_PT = 1e-6;
/** How far a curve bends at the most to be moved as a whole: about 20 degrees. */
const LITTLE_BEND = 0.94;
/** How far out a corner goes at the most, in shares of how far off the line is. */
const MITRE_LIMIT = 10;

/**
 * A path that runs beside another, its corners as sharp as that one's.
 *
 * @param segments The path.
 * @param off      How far off it runs, to the left where it is above zero.
 * @returns The parallel; the path itself where that is no way off.
 */
export function parallelTo(
  segments: ReadonlyArray<PathSegment>,
  off: number,
): ReadonlyArray<PathSegment> {
  if (Math.abs(off) < NEAR_PT) return segments;
  return subpathsOf(segments).flatMap(({ pieces, isClosed }) => {
    const moved = pieces.flatMap((piece) => movedAside(piece, off));
    const joined = moved.flatMap((piece, i) => {
      const next = moved[i + 1] ?? (isClosed ? moved[0] : undefined);
      return next ? [{ piece, corner: cornerOf(piece, next, off) }] : [{ piece, corner: [] }];
    });
    return pathOf(joined, isClosed);
  });
}

/** Whether the largest of the closed outlines has its inside on its left. */
function goesRoundLeft(paths: ReadonlyArray<VectorPath>): boolean {
  let largest = 0;
  for (const { pieces, isClosed } of paths.flatMap(({ segments }) => subpathsOf(segments))) {
    if (!isClosed) continue;
    const area = pieces.reduce((sum, { from, to }) => sum + cross(from, to), 0) / 2;
    if (Math.abs(area) > Math.abs(largest)) largest = area;
  }
  return largest > 0;
}

/** The pieces of each subpath, a closing line among them, and curves in ones that bend little. */
function subpathsOf(
  segments: ReadonlyArray<PathSegment>,
): Array<{ readonly pieces: ReadonlyArray<Piece>; readonly isClosed: boolean }> {
  const out: Array<{ pieces: Array<Piece>; isClosed: boolean }> = [];
  let [start, at]: [Point, Point] = [
    [0, 0],
    [0, 0],
  ];
  const add = (piece: Piece): void => {
    if (Math.hypot(...minus(piece.to, piece.from)) >= NEAR_PT || piece.handles) {
      out.at(-1)?.pieces.push(...(piece.handles ? unbent(piece) : [piece]));
    }
    at = piece.to;
  };
  for (const seg of segments) {
    if (seg.op === 'move') {
      start = at = [seg.x, seg.y];
      out.push({ pieces: [], isClosed: false });
    } else if (seg.op === 'line') add({ from: at, to: [seg.x, seg.y] });
    else if (seg.op === 'cubic') {
      const handles = [
        [seg.x1, seg.y1],
        [seg.x2, seg.y2],
      ] as const;
      add({ from: at, to: [seg.x, seg.y], handles });
    } else {
      add({ from: at, to: start });
      const last = out.at(-1);
      if (last) last.isClosed = true;
    }
  }
  return out.filter((sub) => sub.pieces.length > 0);
}

/** The direction a piece sets out in, and the one it arrives in. */
function headings({ from, to, handles }: Piece): readonly [Point, Point] {
  const through = [from, ...(handles ?? []), to];
  const first = through.find((p) => Math.hypot(...minus(p, from)) >= NEAR_PT) ?? to;
  const last = [...through].reverse().find((p) => Math.hypot(...minus(to, p)) >= NEAR_PT) ?? from;
  return [unit(minus(first, from)), unit(minus(to, last))];
}

/** A curve cut in halves until none bends far. */
function unbent(piece: Piece, times = 5): Array<Piece> {
  const { from, to, handles } = piece;
  const chord = unit(minus(to, from));
  const [out, home] = headings(piece);
  const bendsLittle = dot(out, chord) > LITTLE_BEND && dot(home, chord) > LITTLE_BEND;
  if (!handles || bendsLittle || times === 0) return [piece];
  const [a, b, c] = [midway(from, handles[0]), midway(...handles), midway(handles[1], to)];
  const [d, e] = [midway(a, b), midway(b, c)];
  const middle = midway(d, e);
  return [
    ...unbent({ from, to: middle, handles: [a, d] }, times - 1),
    ...unbent({ from: middle, to, handles: [e, c] }, times - 1),
  ];
}

const leftOf = ([x, y]: Point): Point => [-y, x];

/** A piece moved aside; none where it bends more narrowly than the parallel is off. */
function movedAside(piece: Piece, off: number): Array<Piece> {
  const { from, to, handles } = piece;
  const [out, home] = headings(piece);
  const [start, end] = [plus(from, leftOf(out), off), plus(to, leftOf(home), off)];
  if (!handles) return [{ from: start, to: end }];
  const [chord, moved] = [minus(to, from), minus(end, start)];
  if (dot(chord, moved) <= NEAR_PT) return [];
  const longer = Math.hypot(...moved) / Math.hypot(...chord);
  return [
    {
      from: start,
      to: end,
      handles: [
        plus(start, minus(handles[0], from), longer),
        plus(end, minus(handles[1], to), longer),
      ],
    },
  ];
}

/** What a path goes through between two pieces: nothing, the corner, or its two ends cut off. */
function cornerOf(piece: Piece, next: Piece, off: number): ReadonlyArray<Point> {
  const gap = minus(next.from, piece.to);
  if (Math.hypot(...gap) < NEAR_PT) return [];
  const [, home] = headings(piece);
  const [out] = headings(next);
  const turn = cross(home, out);
  if (Math.abs(turn) < NEAR_PT) return [next.from];
  const corner = plus(piece.to, home, cross(gap, out) / turn);
  return Math.hypot(...minus(corner, midway(piece.to, next.from))) > MITRE_LIMIT * Math.abs(off)
    ? [piece.to, next.from]
    : [corner];
}

/** A curve up to the corners at its ends, where those cut a bit of it off. */
function cutBack(piece: Piece, before: Point | undefined, after: Point | undefined): Piece {
  const { from, to, handles } = piece;
  if (!handles) return piece;
  const [out, home] = headings(piece);
  const start = before && dot(minus(before, from), out) > 0 ? before : from;
  const end = after && dot(minus(after, to), home) < 0 ? after : to;
  return {
    from: start,
    to: end,
    handles: [plus(handles[0], minus(start, from)), plus(handles[1], minus(end, to))],
  };
}

/** The path that goes along the pieces and through their corners. */
function pathOf(
  joined: ReadonlyArray<{ readonly piece: Piece; readonly corner: ReadonlyArray<Point> }>,
  isClosed: boolean,
): Array<PathSegment> {
  const out: Array<PathSegment> = [];
  let at: Point | undefined;
  const go = (to: Point): void => {
    if (at && Math.hypot(...minus(to, at)) < NEAR_PT) return;
    out.push({ op: at ? 'line' : 'move', x: to[0], y: to[1] });
    at = to;
  };
  let before = isClosed ? joined.at(-1)?.corner.at(-1) : undefined;
  for (const { piece, corner } of joined) {
    const { from, to, handles } = cutBack(piece, before, corner[0]);
    if (before) go(before);
    if (handles || !before) go(from);
    if (handles) {
      const [[x1, y1], [x2, y2]] = handles;
      out.push({ op: 'cubic', x1, y1, x2, y2, x: to[0], y: to[1] });
      at = to;
    } else if (corner.length === 0) go(to);
    for (const point of corner) go(point);
    before = corner.at(-1);
  }
  return isClosed && out.length > 0 ? [...out, { op: 'close' }] : out;
}
