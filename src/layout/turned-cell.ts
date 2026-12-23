// §18.8.1 `textRotation` — where a worksheet cell's turned text stands, as Excel
// for Mac sets it (probes trA to trD, 2026-12-23).
//
// One geometry serves every angle. The lines stand on a common level, the foot
// of the text where it reads upwards and its top where it reads down, each
// beginning a line's height over sin(a) along from the one before it: at a
// quarter turn that is the next column, at 45 degrees a line and a half to the
// side. The whole keeps inside the row: its height is that of the longest line
// turned, sin(a) of its length and cos(a) of its height.

import type { TurnedCellText } from '@/core/document-model';

/** A line of turned text: how long and how tall it is, and its baseline over its foot. */
export interface TurnedLine {
  readonly widthPt: number;
  readonly heightPt: number;
  readonly baselinePt: number;
}

/** The box turned text stands in, in the page's top-left frame, its margins with it. */
export interface TurnedBox {
  readonly x0: number;
  readonly y0: number;
  readonly x1: number;
  readonly y1: number;
  readonly padLeft: number;
  readonly padRight: number;
  readonly padTop: number;
  readonly padBottom: number;
}

/** Where turned text stands in its box. */
export interface TurnedStand {
  /** Degrees counter-clockwise, -90 to 90, not 0. */
  readonly turnDeg: number;
  readonly across: TurnedCellText['across'];
  readonly down: 'top' | 'center' | 'bottom';
  /** Whether the box leans with the text (TurnedCellText.leans). */
  readonly leans?: boolean;
}

/** Text placed: where each line's baseline begins, and the box all of it fills. */
export interface TurnedPlaces {
  readonly origins: ReadonlyArray<{ readonly x: number; readonly y: number }>;
  readonly x0: number;
  readonly y0: number;
  readonly x1: number;
  readonly y1: number;
}

/** The sine and cosine of a turn, its direction left out; a quarter's cosine is 0. */
function slopeOf(turnDeg: number): { readonly sin: number; readonly cos: number } {
  if (Math.abs(turnDeg) === 90) return { sin: 1, cos: 0 };
  const rad = (Math.abs(turnDeg) * Math.PI) / 180;
  return { sin: Math.sin(rad), cos: Math.cos(rad) };
}

/**
 * How long a line of turned text may be in a room of a given height.
 *
 * @param roomPt   The row's height less the cell's margins.
 * @param heightPt The line's height.
 * @param turnDeg  How far it is turned.
 * @returns The length, at least a point.
 */
export function turnedMeasure(roomPt: number, heightPt: number, turnDeg: number): number {
  const { sin, cos } = slopeOf(turnDeg);
  return Math.max(1, (roomPt - heightPt * cos) / sin);
}

/**
 * How much of a row's height turned text takes.
 *
 * @param lines   Its lines.
 * @param turnDeg How far they are turned.
 * @returns The height, in points.
 */
export function turnedHeight(lines: ReadonlyArray<TurnedLine>, turnDeg: number): number {
  const { sin, cos } = slopeOf(turnDeg);
  return lines.length === 0 ? 0 : longest(lines) * sin + tallest(lines) * cos;
}

function longest(lines: ReadonlyArray<TurnedLine>): number {
  return lines.reduce((w, l) => Math.max(w, l.widthPt), 0);
}

function tallest(lines: ReadonlyArray<TurnedLine>): number {
  return lines.reduce((h, l) => Math.max(h, l.heightPt), 0);
}

/**
 * How far a leaned cell's top stands to the right of its foot; to the left, a
 * negative number, for text that reads down.
 *
 * @param rowHeightPt The row's height.
 * @param turnDeg     How far its text is turned.
 * @returns The distance, in points; 0 at a quarter turn.
 */
export function leanOf(rowHeightPt: number, turnDeg: number): number {
  const { sin, cos } = slopeOf(turnDeg);
  return (Math.sign(turnDeg) * rowHeightPt * cos) / sin;
}

/**
 * Where the lines of a cell's turned text stand.
 *
 * At a quarter turn the cell's vertical alignment is the side its lines end
 * against, at any other angle the horizontal one. Text taller than the row
 * keeps to its foot, and runs out over its top, except where it reads straight
 * down, which keeps to the top.
 *
 * In a leaned cell the text stands between the slanted sides: the band of its
 * lines, their heights over sin(a) wide, is set by the horizontal alignment
 * between the sides as they are at the text's own height.
 *
 * @param lines The lines, first to last.
 * @param stand How the text is turned and aligned.
 * @param box   The cell's box, its margins and any indent in them.
 * @returns The places.
 */
export function placeTurned(
  lines: ReadonlyArray<TurnedLine>,
  stand: TurnedStand,
  box: TurnedBox,
): TurnedPlaces {
  const { turnDeg, across, down, leans } = stand;
  const { sin, cos } = slopeOf(turnDeg);
  const up = turnDeg > 0;
  const quarter = cos === 0;
  const width = longest(lines);
  const height = turnedHeight(lines, turnDeg);
  const slack = box.y1 - box.padBottom - box.y0 - box.padTop - height;
  const lift =
    slack < 0
      ? quarter && !up
        ? slack
        : 0
      : down === 'top'
        ? slack
        : down === 'center'
          ? slack / 2
          : 0;
  const y1 = box.y1 - box.padBottom - lift;
  // The level the lines begin on, at the foot of their own boxes.
  const level = up ? y1 : y1 - height + tallest(lines) * cos;
  // Each line's step from the first along that level.
  const steps: Array<number> = [];
  let step = 0;
  for (const [i, line] of lines.entries()) {
    if (i > 0) step += line.heightPt / sin;
    steps.push(step);
  }
  const first = lines[0]?.heightPt ?? 0;
  const left = box.x0 + box.padLeft;
  const right = box.x1 - box.padRight;
  const between = (at0: number, at1: number): number =>
    across === 'left'
      ? left - at0
      : across === 'right'
        ? right - at1
        : (left + right - at0 - at1) / 2;
  // What the first line's beginning, set at 0, would leave on either side.
  const cot = cos / sin;
  let start: number;
  if (leans && !quarter) {
    // Measured on the level of the row's foot, where the sides are the cell's.
    const off = (up ? -1 : 1) * (box.y1 - level) * cot;
    start = up ? between(off - first / sin, off + step) : between(off - step, off + first / sin);
  } else {
    start = up
      ? between(-first * sin, step + width * cos)
      : between(-step, width * cos + first * sin);
  }
  const share = quarter
    ? down === 'center'
      ? 0.5
      : (down === 'top') === up
        ? 1
        : 0
    : across === 'left'
      ? 0
      : across === 'center'
        ? 0.5
        : 1;
  const dir = up ? 1 : -1;
  const origins = lines.map((line, i) => {
    const along = (width - line.widthPt) * share;
    return {
      x: start + dir * steps[i]! + along * cos - dir * line.baselinePt * sin,
      y: level - dir * along * sin - line.baselinePt * cos,
    };
  });
  return {
    origins,
    x0: start - (up ? first * sin : step),
    x1: start + width * cos + (up ? step : first * sin),
    y0: y1 - height,
    y1,
  };
}

/** A point of the page, in its top-left frame. */
interface Corner {
  readonly x: number;
  readonly y: number;
}

/**
 * A convex outline less what of it stands past a box.
 *
 * @param corners The outline's corners, in order.
 * @param box     The box.
 * @returns The corners of what is left; none where nothing is.
 */
export function cutOutline(
  corners: ReadonlyArray<Corner>,
  box: { readonly x0: number; readonly y0: number; readonly x1: number; readonly y1: number },
): Array<Corner> {
  // How far inside each side a corner stands; the outline crosses the side
  // between two corners where that changes its sign.
  const sides: ReadonlyArray<(p: Corner) => number> = [
    (p) => p.x - box.x0,
    (p) => box.x1 - p.x,
    (p) => p.y - box.y0,
    (p) => box.y1 - p.y,
  ];
  let ring = [...corners];
  for (const inside of sides) {
    ring = ring.flatMap((p, i) => {
      const next = ring[(i + 1) % ring.length]!;
      const [from, to] = [inside(p), inside(next)];
      const kept = from >= 0 ? [p] : [];
      if (from * to >= 0) return kept;
      const t = from / (from - to);
      return [...kept, { x: p.x + t * (next.x - p.x), y: p.y + t * (next.y - p.y) }];
    });
  }
  return ring;
}
