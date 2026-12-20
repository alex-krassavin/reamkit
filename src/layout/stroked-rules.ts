// §17.18.2 ST_Border — the patterns Word for Mac draws in hairline strokes
// rather than in lines: `wave`, `doubleWave` and `dashDotStroked`, as our
// probes sp d0–d2 measure them (a paragraph boxed in each at w:sz 2 to 48,
// space 4, grey band, Arial 11, mode 15). Every stroke is one dot of a 300 dpi
// printer, 0.24 pt. Across, the pattern stands against the rule's inner
// edge, filling all but a sliver of the depth the paragraph keeps for it
// (stBorderStrokesDepth); down a side, Word cuts the band to whole dots
// (wholeDots) and lays the pattern from its left edge, whichever side it
// rules (tp t5–t7, sp d0–d2). Every pattern is laid on one lattice for the whole
// page: a period starts 0.12 pt, half a dot, plus whole periods from the
// page's left edge along a rule across and from its top down a rule down
// (our probes tp t5–t7 and sp d0–d2: every piece of every rule, in tables
// and boxes at different places on the page, starts on it). So a rule drawn
// in pieces runs on unbroken from one into the next, as Word's do.

import type { ShapeItem } from '@/layout/page-doc';
import { PathBuilder } from '@/core/vector';

/** A pattern drawn in strokes (see Border.strokes). */
export type RuleStrokes = 'wave' | 'doubleWave' | 'dashDotStroked';

/** One dot at 300 dpi: the width of every stroke, and of a zigzag's flat. */
const DOT = 0.24;

/** Where a period of every pattern starts, along its rule: half a dot, plus whole periods, from the page's edge. */
const LATTICE = DOT / 2;

/**
 * A length of a rule's geometry as Word for Mac draws it: in whole dots of
 * its 300 dpi grid, the fraction dropped. A box's side rule stands 1.44 pt
 * and its `w:space` so cut out from the text (4 pt: 3.84, 10: 9.84, 12: 12),
 * a 1 pt rule is 0.96 deep and a 2 pt one 1.92, and a wave's 3 pt band 2.88
 * (our probes fn-bdr pA–pK, fn-fr5 bA–bC, sp d0–d3, tp t5–t7: every side of
 * every box and table on whole dots, so measured from text at whole points).
 *
 * @param lengthPt The length, in points.
 * @returns It in whole dots, in points.
 */
export function wholeDots(lengthPt: number): number {
  return Math.floor(lengthPt / DOT + 1e-6) * DOT;
}

/**
 * A place on the page as Word for Mac puts a page's rule: on the dot of its
 * 300 dpi grid nearest it. A rule 4 pt out from a 1-inch margin stands at
 * 67.92 and 544.08, 17 dots out, not 16 (our probes pgb g0–g5).
 *
 * @param atPt The place, in points from the page's edge.
 * @returns The nearest dot, in points.
 */
export function nearestDot(atPt: number): number {
  return Math.round(atPt / DOT) * DOT;
}

/** A rule's whole depth along its side, in page points, y down. */
export interface RuleBand {
  readonly x0: number;
  readonly y0: number;
  readonly x1: number;
  readonly y1: number;
}

type Side = 'top' | 'bottom' | 'left' | 'right';

/**
 * A rule drawn in strokes, as one shape: a `wave` a zigzag of 45° flanks and
 * flats of a dot, 2.64 pt high from crest to trough and repeating every 5.76
 * pt (3.36 and 7.2 pt in the deeper wave of w:sz 12); a `doubleWave` two
 * zigzags 2.16 pt high, 2.4 pt apart, across a dot short of the inner edge,
 * each period 4.8 pt of zigzag and a dot left blank, every 5.04 pt (tp t6, sp
 * d1: Word draws it so in tables and in boxes); a `dashDotStroked` 45° hatching
 * 2.88 pt deep, five strokes 0.72 pt apart and a sixth 1.44 pt on, every 5.76
 * pt. On every side a zigzag stands at its crest lowest or furthest right on
 * the page where each period starts on the page's lattice (LATTICE), and the
 * hatching leans the same way, rising to the right, from each period's
 * corner nearest the page's top left: a stroke 0.72 pt on from it, the five
 * 0.72 pt apart from there, the sixth 1.44 pt after the fifth (tp t7: every
 * tile of every piece, on every side). Down a side every pattern starts half
 * a dot in from the band's left edge, the band cut to whole dots by its
 * caller (wholeDots); round a page it does so on every side, from the band's
 * top edge across it (pgb g0–g2: a bottom's double wave and hatching half a
 * dot below its band's top, not a dot and a half nor on it).
 *
 * @param strokes  The pattern.
 * @param side     The side it rules, which says which edge of the band is its inner one.
 * @param band     The rule's band: its whole depth along its side.
 * @param colorHex Its colour.
 * @param fromEdge Whether it lies from the band's top edge across it too, as a page's does.
 * @returns The shape.
 */
export function strokedRuleItem(
  strokes: RuleStrokes,
  side: Side,
  band: RuleBand,
  colorHex: string,
  fromEdge = false,
): ShapeItem {
  const across = side === 'top' || side === 'bottom';
  // Whether it lies from the band's top or left edge rather than against its inner one.
  const fromStart = !across || fromEdge;
  // The band along and across its side: `u` along, `v` across.
  const [u0, u1] = across ? [band.x0, band.x1] : [band.y0, band.y1];
  const [v0, v1] = across ? [band.y0, band.y1] : [band.x0, band.x1];
  // Whether the inner edge is the band's far one (top, left) or near one.
  const innerFar = side === 'top' || side === 'left';
  const at = (u: number, v: number): [number, number] => (across ? [u, v] : [v, u]);
  const path = new PathBuilder();
  if (strokes === 'dashDotStroked') {
    const depth = 12 * DOT;
    // Down a side the hatching lies from the band's left edge, half a dot in,
    // whichever side it rules (tp t7, sp d2: left, inside and right alike).
    const lo = fromStart ? v0 + DOT / 2 : innerFar ? v1 - depth : v0;
    // A period's corner nearest the page's top left is on the lattice along
    // the rule and at the hatching's edge across it: its strokes are the lines
    // x + y = c, the first 0.72 pt before that corner's.
    hatch(
      path,
      across ? [u0, lo, u1, lo + depth] : [lo, u0, lo + depth, u1],
      lo + LATTICE - 3 * DOT,
    );
  } else {
    const deep = strokes === 'wave' && v1 - v0 > 3.5;
    const double = strokes === 'doubleWave';
    const height = double ? 9 * DOT : (deep ? 14 : 11) * DOT;
    const slack = double ? DOT : 0;
    const blank = double ? DOT : 0;
    // Where each zigzag's crest lowest or furthest right stands: across, the
    // innermost a dot short of the inner edge in a double wave; down a side,
    // the first half a dot in from the band's left edge, whichever side it
    // rules (tp t5/t6, sp d0/d1: a right side's double wave has no dot to
    // spare at its inner edge).
    const first = fromStart
      ? v0 + DOT / 2 + height
      : innerFar
        ? v1 - DOT / 2 - slack
        : v0 + DOT / 2 + slack + height;
    const step = (!fromStart && innerFar ? -1 : 1) * 10 * DOT;
    const rows = double ? [first, first + step] : [first];
    for (const vMax of rows) zigzag(path, u0, u1, vMax, height, blank, at);
  }
  return {
    type: 'shape',
    shape: {
      paths: [path.build()],
      stroke: { colorHex, widthPt: DOT, cap: 'butt', join: 'miter' },
      transform: [1, 0, 0, 1, 0, 0],
    },
  };
}

/**
 * A zigzag from `u0` to `u1`, each period starting on the page's lattice at
 * `vMax`, rising `height` toward smaller v at 45°, a dot flat, falling back,
 * a dot flat, and then `blank` left undrawn.
 */
function zigzag(
  path: PathBuilder,
  u0: number,
  u1: number,
  vMax: number,
  height: number,
  blank: number,
  at: (u: number, v: number) => [number, number],
): void {
  if (u1 - u0 <= 0) return;
  const period = 2 * (height + DOT) + blank;
  // A period's corners from its start, along it and how far from vMax.
  const turns: ReadonlyArray<readonly [number, number]> = [
    [0, 0],
    [height, height],
    [height + DOT, height],
    [2 * height + DOT, 0],
    [2 * (height + DOT), 0],
  ];
  // Where the last piece drawn ended, to go on from it or start anew.
  let end = Number.NaN;
  for (let k = Math.floor((u0 - LATTICE) / period); LATTICE + k * period < u1; k++) {
    const t0 = LATTICE + k * period;
    for (let i = 0; i + 1 < turns.length; i++) {
      const [a, ra] = turns[i]!;
      const [b, rb] = turns[i + 1]!;
      const lo = Math.max(t0 + a, u0);
      const hi = Math.min(t0 + b, u1);
      if (hi - lo <= 1e-9) continue;
      const rise = (u: number): number => ra + ((rb - ra) * (u - t0 - a)) / (b - a);
      if (!(Math.abs(lo - end) <= 1e-9)) path.moveTo(...at(lo, vMax - rise(lo)));
      path.lineTo(...at(hi, vMax - rise(hi)));
      end = hi;
    }
  }
}

/**
 * Hatching rising to the right across the rectangle `[x0, y0, x1, y1]`, y
 * down: the lines x + y = c, a period's first at `first` and every 5.76 pt
 * on.
 */
function hatch(
  path: PathBuilder,
  [x0, y0, x1, y1]: readonly [number, number, number, number],
  first: number,
): void {
  const period = 24 * DOT;
  const strokes = [0, 3, 6, 9, 12, 18].map((n) => n * DOT);
  for (let k = Math.floor((x0 + y0 - first) / period) - 1; first + k * period < x1 + y1; k++) {
    for (const o of strokes) {
      const c = first + k * period + o;
      const lo = Math.max(y0, c - x1);
      const hi = Math.min(y1, c - x0);
      if (hi - lo <= 1e-9) continue;
      path.moveTo(c - hi, hi).lineTo(c - lo, lo);
    }
  }
}
