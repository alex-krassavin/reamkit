// §20.1.8.38 `a:headEnd`, §20.1.8.57 `a:tailEnd` — the heads a line ends in, and
// the line cut back to make room for them. The figures are Excel for Mac's own:
// its print of our probe cg2 draws a line and its heads as outlines.

import type { LineEnd, ShapeLine } from '@/core/document-model';
import type { PathSegment, StrokeStyle, VectorPath } from '@/core/vector';

import { PathBuilder, strokedPaths } from '@/core/vector';

type Size = NonNullable<LineEnd['width']>;
type Sizes = Readonly<Record<Size, number>>;

/** A line and its heads, in the frame of the shape. */
export interface EndedLine {
  /** The shape's paths, those its line follows cut back where a head stands. */
  readonly paths: ReadonlyArray<VectorPath>;
  /** The heads, to be filled in the line's colour. */
  readonly heads: ReadonlyArray<VectorPath>;
}

// All in pens, a pen being the line's width and two points at the least.
const MIN_PEN_PT = 2;
const HEAD: Sizes = { sm: 2, med: 3, lg: 5 };
/** How far in the back of a `stealth` head is cut. */
const NOTCH: Sizes = { sm: 1, med: 2, lg: 3 };
/** An open `arrow`: how far its two strokes go back, and how far apart they end. */
const ARM: Sizes = { sm: 2, med: 3, lg: 4.5 };
const SPREAD: Sizes = { sm: 2.5, med: 3.5, lg: 5 };

const CIRCLE = 0.5522847498;
const SAME_PT = 1e-4;

interface Point {
  readonly x: number;
  readonly y: number;
}

/** A straight or a curved piece of a path. */
interface Piece {
  readonly from: Point;
  readonly to: Point;
  readonly controls?: readonly [Point, Point];
}

interface Subpath {
  readonly pieces: ReadonlyArray<Piece>;
  readonly isClosed: boolean;
}

interface Head {
  readonly path: VectorPath;
  /** How far from its tip the line stops, in points. */
  readonly cutPt: number;
}

/**
 * The heads of a line, each turned along the chord from its tip to where the line
 * leaves it, and the line without the stretch they cover.
 *
 * The first open path has the head, the last one the tail, at every open piece of
 * it. A path that ends where it began has neither.
 *
 * @param paths    The shape's paths.
 * @param line     The line as the file states it.
 * @param stroke   The line as it is drawn.
 * @param isFilled Whether the shape has a fill, which the cut leaves whole.
 * @returns The line and its heads, or `undefined` where it has none.
 */
export function endedLine(
  paths: ReadonlyArray<VectorPath>,
  line: ShapeLine | undefined,
  stroke: StrokeStyle | undefined,
  isFilled: boolean,
): EndedLine | undefined {
  if (!stroke || !line || (!line.headEnd && !line.tailEnd)) return undefined;
  const open = strokedPaths(paths).filter((path) => subpaths(path).some(isOpen));
  const heads: Array<VectorPath> = [];
  const cut = new Map<VectorPath, VectorPath>();
  for (const path of open) {
    const head = path === open[0] ? line.headEnd : undefined;
    const tail = path === open[open.length - 1] ? line.tailEnd : undefined;
    if (!head && !tail) continue;
    const kept = subpaths(path).flatMap((sub) => {
      const { pieces } = sub;
      if (!isOpen(sub)) return drawn(sub);
      const afterHead = head ? withHead(pieces, pieces, head, stroke, heads) : pieces;
      const back = afterHead.map(reversed).reverse();
      const whole = pieces.map(reversed).reverse();
      const rest = tail ? withHead(whole, back, tail, stroke, heads) : back;
      return drawn({ pieces: rest.map(reversed).reverse(), isClosed: false });
    });
    cut.set(path, { ...path, segments: kept });
  }
  return heads.length > 0 ? { paths: relined(paths, cut, isFilled), heads } : undefined;
}

// The paths with the cut ones in place; a filled one stays whole, for its fill alone.
function relined(
  paths: ReadonlyArray<VectorPath>,
  cut: ReadonlyMap<VectorPath, VectorPath>,
  isFilled: boolean,
): Array<VectorPath> {
  const lineOf = (path: VectorPath): VectorPath => cut.get(path) ?? path;
  if (!isFilled) return paths.map(lineOf);
  const inOne = paths.every((p) => !p.apart && !p.unstroked && p.fillMode === undefined);
  if (inOne) {
    // One outline, whose fill rule may cut one path out of another.
    const [first] = paths;
    const all = (of: (p: VectorPath) => VectorPath): Array<PathSegment> =>
      paths.flatMap((p) => [...of(p).segments]);
    return [
      { ...first, segments: all((p) => p), unstroked: true },
      { segments: all(lineOf), fillMode: 'none' },
    ];
  }
  return paths.flatMap((path): Array<VectorPath> => {
    const line = cut.get(path);
    if (!line) return [path];
    if (path.fillMode === 'none') return [line];
    return [
      { ...path, unstroked: true },
      { ...line, fillMode: 'none' },
    ];
  });
}

// Draws one head at the start of `whole` and cuts what is left of the line, `rest`, for it.
function withHead(
  whole: ReadonlyArray<Piece>,
  rest: ReadonlyArray<Piece>,
  end: LineEnd,
  stroke: StrokeStyle,
  heads: Array<VectorPath>,
): ReadonlyArray<Piece> {
  const { x, y } = whole[0]!.from;
  const pen = Math.max(stroke.widthPt, MIN_PEN_PT);
  const length = (end.type === 'arrow' ? ARM : HEAD)[end.length ?? 'med'] * pen;
  const at = reach(whole, { x, y }, length);
  const base = at ? pointOf(whole[at.index]!, at.t) : whole[whole.length - 1]!.to;
  const chord = Math.hypot(base.x - x, base.y - y);
  if (chord < SAME_PT) return rest;
  const [ux, uy] = [(base.x - x) / chord, (base.y - y) / chord];
  const head = headOf(end, pen, stroke, (back, across) => ({
    x: x + ux * back - uy * across,
    y: y + uy * back + ux * across,
  }));
  heads.push(head.path);
  if (head.cutPt === 0) return rest;
  const from = reach(rest, { x, y }, head.cutPt);
  if (!from) return [];
  return [split(rest[from.index]!, from.t)[1], ...rest.slice(from.index + 1)];
}

/** One head: `at` gives the point so far back from the tip and so far to the side. */
function headOf(
  { type, width = 'med', length = 'med' }: LineEnd,
  pen: number,
  stroke: StrokeStyle,
  at: (back: number, across: number) => Point,
): Head {
  const long = HEAD[length] * pen;
  const half = (HEAD[width] * pen) / 2;
  const path = new PathBuilder();
  const move = (p: Point): PathBuilder => path.moveTo(p.x, p.y);
  const line = (p: Point): PathBuilder => path.lineTo(p.x, p.y);
  const curve = (a: Point, b: Point, p: Point): PathBuilder =>
    path.cubicTo(a.x, a.y, b.x, b.y, p.x, p.y);
  if (type === 'diamond') {
    move(at(-long / 2, 0));
    line(at(0, half));
    line(at(long / 2, 0));
    line(at(0, -half));
    return { path: path.close().build(), cutPt: 0 };
  }
  if (type === 'oval') {
    const a = long / 2;
    move(at(-a, 0));
    curve(at(-a, half * CIRCLE), at(-a * CIRCLE, half), at(0, half));
    curve(at(a * CIRCLE, half), at(a, half * CIRCLE), at(a, 0));
    curve(at(a, -half * CIRCLE), at(a * CIRCLE, -half), at(0, -half));
    curve(at(-a * CIRCLE, -half), at(-a, -half * CIRCLE), at(-a, 0));
    return { path: path.close().build(), cutPt: 0 };
  }
  if (type === 'arrow') {
    // Two strokes as thick as the line, mitred at the tip and round at their ends.
    const arm = ARM[length] * pen;
    const side = (SPREAD[width] * pen) / 2;
    const slant = Math.hypot(arm, side);
    const [cos, sin] = [arm / slant, side / slant];
    const r = stroke.widthPt / 2;
    const apex = r / sin;
    /** A point by the end of an arm, so far on along it and so far out from it. */
    const by = (sign: 1 | -1, on: number, out: number): Point =>
      at(apex + arm + r * (on * cos - out * sin), sign * (side + r * (on * sin + out * cos)));
    const k = CIRCLE;
    move(at(0, 0));
    line(by(1, 0, 1));
    curve(by(1, k, 1), by(1, 1, k), by(1, 1, 0));
    curve(by(1, 1, -k), by(1, k, -1), by(1, 0, -1));
    line(at(2 * apex, 0));
    line(by(-1, 0, -1));
    curve(by(-1, k, -1), by(-1, 1, -k), by(-1, 1, 0));
    curve(by(-1, 1, k), by(-1, k, 1), by(-1, 0, 1));
    return { path: path.close().build(), cutPt: apex };
  }
  move(at(0, 0));
  line(at(long, half));
  if (type === 'stealth') line(at(NOTCH[length] * pen, 0));
  line(at(long, -half));
  path.close();
  if (type === 'stealth') return { path: path.build(), cutPt: NOTCH[length] * pen };
  // The line goes half a pen into a triangle; one that is see-through would show it.
  const lap = (stroke.alpha ?? 1) < 1 ? 0 : pen / 2;
  return { path: path.build(), cutPt: long - lap };
}

/** Where a path first gets `far` from a point, or `undefined` where it never does. */
function reach(
  pieces: ReadonlyArray<Piece>,
  from: Point,
  far: number,
): { readonly index: number; readonly t: number } | undefined {
  const isPast = (piece: Piece, t: number): boolean => {
    const p = pointOf(piece, t);
    return Math.hypot(p.x - from.x, p.y - from.y) >= far;
  };
  for (const [index, piece] of pieces.entries()) {
    const steps = piece.controls ? 16 : 1;
    for (let i = 1; i <= steps; i++) {
      if (!isPast(piece, i / steps)) continue;
      let [low, high] = [(i - 1) / steps, i / steps];
      for (let n = 0; n < 40; n++) {
        const middle = (low + high) / 2;
        if (isPast(piece, middle)) high = middle;
        else low = middle;
      }
      return { index, t: high };
    }
  }
  return undefined;
}

const between = (a: Point, b: Point, t: number): Point => ({
  x: a.x + (b.x - a.x) * t,
  y: a.y + (b.y - a.y) * t,
});

const pointOf = (piece: Piece, t: number): Point =>
  piece.controls ? split(piece, t)[0].to : between(piece.from, piece.to, t);

/** A piece in two, by de Casteljau's rule. */
function split({ from, to, controls }: Piece, t: number): readonly [Piece, Piece] {
  if (!controls) {
    const at = between(from, to, t);
    return [
      { from, to: at },
      { from: at, to },
    ];
  }
  const [a, b, c] = [
    between(from, controls[0], t),
    between(controls[0], controls[1], t),
    between(controls[1], to, t),
  ];
  const [ab, bc] = [between(a, b, t), between(b, c, t)];
  const at = between(ab, bc, t);
  return [
    { from, to: at, controls: [a, ab] },
    { from: at, to, controls: [bc, c] },
  ];
}

const reversed = ({ from, to, controls }: Piece): Piece => ({
  from: to,
  to: from,
  ...(controls ? { controls: [controls[1], controls[0]] as const } : {}),
});

const isOpen = ({ pieces, isClosed }: Subpath): boolean => {
  const [first, last] = [pieces[0]!.from, pieces[pieces.length - 1]!.to];
  return !isClosed && Math.hypot(last.x - first.x, last.y - first.y) > SAME_PT;
};

/** A path's subpaths; those of no piece are left out. */
function subpaths(path: VectorPath): Array<Subpath> {
  const out: Array<Subpath> = [];
  let start: Point = { x: 0, y: 0 };
  let at = start;
  let pieces: Array<Piece> = [];
  const finish = (isClosed: boolean): void => {
    if (pieces.length > 0) out.push({ pieces, isClosed });
    pieces = [];
  };
  for (const seg of path.segments) {
    if (seg.op === 'move') {
      finish(false);
      start = at = { x: seg.x, y: seg.y };
    } else if (seg.op === 'close') {
      finish(true);
      at = start;
    } else {
      const to = { x: seg.x, y: seg.y };
      const controls =
        seg.op === 'cubic'
          ? ([
              { x: seg.x1, y: seg.y1 },
              { x: seg.x2, y: seg.y2 },
            ] as const)
          : undefined;
      pieces.push({ from: at, to, ...(controls ? { controls } : {}) });
      at = to;
    }
  }
  finish(false);
  return out;
}

function drawn({ pieces, isClosed }: Subpath): Array<PathSegment> {
  const [first] = pieces;
  if (!first) return [];
  const segments: Array<PathSegment> = [{ op: 'move', ...first.from }];
  for (const { to, controls } of pieces) {
    segments.push(
      controls
        ? {
            op: 'cubic',
            x1: controls[0].x,
            y1: controls[0].y,
            x2: controls[1].x,
            y2: controls[1].y,
            ...to,
          }
        : { op: 'line', ...to },
    );
  }
  if (isClosed) segments.push({ op: 'close' });
  return segments;
}
