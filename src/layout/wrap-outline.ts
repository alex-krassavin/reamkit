// §20.4.2.18 `wp:wrapTight`, §20.4.2.19 `wp:wrapThrough` — the outline that text
// hugging a drawing keeps clear of, and what a line of that text finds of it.
//
// A line stands beside an outline over its whole height: the text begins where
// the farthest point of the outline between the line's top and its foot ends.
// Word for Mac and LibreOffice agree on that to the hundredth of a point (our
// probes tws14 and tws15, 72 cases each, and twl and twm, 23.12). They differ
// in what the outline is, and in how the stand-off goes round it.

import type { VectorPath } from '@/core/vector';

/** A point of an outline, from the top left of its drawing's extent, right and down. */
export type OutlinePoint = readonly [xPt: number, yPt: number];

/** The closed rings an outline is made of, each filled whatever lies in it. */
export type OutlineRings = ReadonlyArray<ReadonlyArray<OutlinePoint>>;

/** How far the text keeps from an outline on each side. */
export interface OutlineDistance {
  readonly leftPt: number;
  readonly topPt: number;
  readonly rightPt: number;
  readonly bottomPt: number;
}

/** What text that hugs a drawing goes round. */
export interface WrapOutline {
  readonly rings: OutlineRings;
  /** §20.4.2.19 `through` — the text fills what the outline leaves open inside its bounds too. */
  readonly through?: true;
  /**
   * The stand-off goes round the corners: a line `d` under the outline keeps off
   * by what is left there of an ellipse as wide and as tall as the distances are
   * (LibreOffice). Without it the line keeps the whole distance off its sides for
   * as long as it is nearer than the distance above and below (Word).
   */
  readonly rounded?: true;
}

/** A stretch across the page. */
export type OutlineSpan = readonly [x0: number, x1: number];

/** What is left of a stand-off of `across`, `down` tall, at `away` from the outline. */
function acrossAt(across: number, down: number, away: number, rounded: boolean): number {
  if (!rounded || away <= 0 || down <= 0) return across;
  return across * Math.sqrt(Math.max(0, 1 - (away / down) ** 2));
}

/**
 * How far to one side an edge reaches between two heights, with its stand-off.
 *
 * @param from    The edge's point nearest to the line, and how far off it is.
 * @param to      Its farthest one.
 * @param across  The stand-off to that side.
 * @param down    The stand-off towards the line.
 * @param rounded Whether it goes round (see {@link WrapOutline.rounded}).
 * @returns The farthest point, x growing to that side.
 */
function reachOfEdge(
  from: { readonly x: number; readonly away: number },
  to: { readonly x: number; readonly away: number },
  across: number,
  down: number,
  rounded: boolean,
): number {
  const at = (x: number, away: number): number => x + acrossAt(across, down, away, rounded);
  let reach = Math.max(at(from.x, from.away), at(to.x, to.away));
  const run = to.away - from.away;
  if (rounded && across > 0 && down > 0 && run > 0) {
    // Where an edge that leans outwards leaves the ellipse: the point between
    // its ends that reaches farthest.
    const slope = (to.x - from.x) / run;
    const away = (slope * down * down) / Math.hypot(across, slope * down);
    if (away > from.away && away < to.away) {
      reach = Math.max(reach, at(from.x + slope * (away - from.away), away));
    }
  }
  return reach;
}

/** The parts of a ring between two heights, as a line at `line` finds them with their stand-off. */
function ringSpans(
  ring: ReadonlyArray<OutlinePoint>,
  line: { readonly topPt: number; readonly footPt: number },
  keep: OutlineDistance,
  rounded: boolean,
): Array<OutlineSpan> {
  const top = line.topPt - keep.bottomPt;
  const foot = line.footPt + keep.topPt;
  // One that is a level line covers as much of the line it runs through.
  const [level] = ring;
  if (level && ring.every(([, y]) => y === level[1])) {
    if (level[1] <= top || level[1] >= foot) return [];
    const xs = ring.map(([x]) => x);
    return [[Math.min(...xs) - keep.leftPt, Math.max(...xs) + keep.rightPt]];
  }
  const heights = [top, line.topPt, line.footPt, foot];
  for (const [, y] of ring) if (y > top && y < foot) heights.push(y);
  const steps = [...new Set(heights)].sort((a, b) => a - b);
  const spans: Array<OutlineSpan> = [];
  // The ring between each two heights: its edges cross from one to the other.
  for (let i = 0; i + 1 < steps.length; i++) {
    const [upper, lower] = [steps[i]!, steps[i + 1]!];
    const middle = (upper + lower) / 2;
    const edges: Array<{ upperX: number; lowerX: number }> = [];
    for (const [k, [ax, ay]] of ring.entries()) {
      const [bx, by] = ring[(k + 1) % ring.length]!;
      if (ay === by || middle < Math.min(ay, by) || middle > Math.max(ay, by)) continue;
      const at = (y: number): number => ax + ((bx - ax) * (y - ay)) / (by - ay);
      edges.push({ upperX: at(upper), lowerX: at(lower) });
    }
    edges.sort((a, b) => a.upperX + a.lowerX - b.upperX - b.lowerX);
    // The line stands under what is over it, and over what is under it.
    const over = middle < line.topPt;
    const awayAt = (y: number): number =>
      over ? line.topPt - y : middle > line.footPt ? y - line.footPt : 0;
    const down = over ? keep.bottomPt : keep.topPt;
    const [nearY, farY] = over ? [lower, upper] : [upper, lower];
    const side = (edge: (typeof edges)[number], sign: 1 | -1, across: number): number =>
      sign *
      reachOfEdge(
        { x: sign * (over ? edge.lowerX : edge.upperX), away: awayAt(nearY) },
        { x: sign * (over ? edge.upperX : edge.lowerX), away: awayAt(farY) },
        across,
        down,
        rounded,
      );
    for (let k = 0; k + 1 < edges.length; k += 2) {
      spans.push([side(edges[k]!, -1, keep.leftPt), side(edges[k + 1]!, 1, keep.rightPt)]);
    }
  }
  return spans;
}

/**
 * What a line finds of an outline: the stretches no text may stand in, from
 * left to right. One, from its first to its last, for text that only hugs the
 * drawing; each by itself for text that goes through it.
 *
 * @param outline The outline.
 * @param line    The line's top and foot, down from the top of the drawing's extent.
 * @param keep    How far the text keeps from the outline.
 * @returns The stretches, from the left of the drawing's extent; none where the
 *          line stands clear of it.
 */
export function outlineSpans(
  outline: WrapOutline,
  line: { readonly topPt: number; readonly footPt: number },
  keep: OutlineDistance,
): ReadonlyArray<OutlineSpan> {
  const rounded = outline.rounded === true;
  const spans = outline.rings
    .flatMap((ring) => ringSpans(ring, line, keep, rounded))
    .sort((a, b) => a[0] - b[0]);
  const out: Array<[number, number]> = [];
  for (const [x0, x1] of spans) {
    const last = out.at(-1);
    if (last && (outline.through !== true || x0 <= last[1] + 1e-6)) last[1] = Math.max(last[1], x1);
    else out.push([x0, x1]);
  }
  return out;
}

/**
 * The bounds of an outline.
 *
 * @param rings Its rings.
 * @returns The bounds, from the top left of the drawing's extent; undefined where there is none.
 */
export function outlineBounds(
  rings: OutlineRings,
): { left: number; top: number; right: number; bottom: number } | undefined {
  const bounds = { left: Infinity, top: Infinity, right: -Infinity, bottom: -Infinity };
  for (const ring of rings) {
    for (const [x, y] of ring) {
      bounds.left = Math.min(bounds.left, x);
      bounds.right = Math.max(bounds.right, x);
      bounds.top = Math.min(bounds.top, y);
      bounds.bottom = Math.max(bounds.bottom, y);
    }
  }
  return bounds.left <= bounds.right ? bounds : undefined;
}

/** How a drawing stands on its extent: mirrored, then turned about its middle, clockwise. */
export interface DrawingTurn {
  readonly turnDeg?: number;
  readonly flipH?: boolean;
  readonly flipV?: boolean;
}

/**
 * An outline mirrored and turned with its drawing.
 *
 * @param rings    Its rings, as the drawing is made.
 * @param widthPt  The extent's width.
 * @param heightPt Its height.
 * @param turn     How the drawing stands on it.
 * @returns The rings as it stands.
 */
export function outlineAsPlaced(
  rings: OutlineRings,
  widthPt: number,
  heightPt: number,
  turn: DrawingTurn,
): OutlineRings {
  const { turnDeg = 0, flipH = false, flipV = false } = turn;
  if (turnDeg % 360 === 0 && !flipH && !flipV) return rings;
  const angle = (turnDeg * Math.PI) / 180;
  const [cos, sin] = [Math.cos(angle), Math.sin(angle)];
  const [cx, cy] = [widthPt / 2, heightPt / 2];
  return rings.map((ring) =>
    ring.map(([x, y]): OutlinePoint => {
      const [dx, dy] = [flipH ? cx - x : x - cx, flipV ? cy - y : y - cy];
      return [cx + dx * cos - dy * sin, cy + dx * sin + dy * cos];
    }),
  );
}

/** The chords a curve is taken by: off by less than a hundredth of its height. */
const CURVE_STEPS = 16;

/**
 * What a shape's paths draw, as rings: each part closed, its curves as chords.
 *
 * @param paths    The paths, y up from the foot of the shape's extent.
 * @param heightPt The extent's height.
 * @returns The rings, down from the extent's top.
 */
export function ringsOfPaths(paths: ReadonlyArray<VectorPath>, heightPt: number): OutlineRings {
  const rings: Array<Array<OutlinePoint>> = [];
  for (const { segments } of paths) {
    let ring: Array<OutlinePoint> = [];
    let [x, y] = [0, 0];
    const to = (nextX: number, nextY: number): void => {
      ring.push([nextX, heightPt - nextY]);
    };
    for (const seg of segments) {
      if (seg.op === 'close') continue;
      if (seg.op === 'move') {
        ring = [];
        rings.push(ring);
      }
      if (seg.op === 'cubic') {
        for (let i = 1; i < CURVE_STEPS; i++) {
          const t = i / CURVE_STEPS;
          const u = 1 - t;
          const [a, b, c, d] = [u * u * u, 3 * u * u * t, 3 * u * t * t, t * t * t];
          to(
            a * x + b * seg.x1 + c * seg.x2 + d * seg.x,
            a * y + b * seg.y1 + c * seg.y2 + d * seg.y,
          );
        }
      }
      to(seg.x, seg.y);
      [x, y] = [seg.x, seg.y];
    }
  }
  return rings.filter((ring) => ring.length > 1);
}
