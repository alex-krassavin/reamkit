// §17.18.2 ST_Border — the patterns Word for Mac draws in hairline strokes
// rather than in lines: `wave`, `doubleWave` and `dashDotStroked`, as our
// probes sp d0–d2 measure them (a paragraph boxed in each at w:sz 2 to 48,
// space 4, grey band, Arial 11, mode 15). Every stroke is one dot of a 300 dpi
// printer, 0.24 pt, and the pattern stands against the rule's inner edge,
// filling all but a sliver of the depth the paragraph keeps for it
// (stBorderStrokesDepth). The top and bottom rules run the box's whole width;
// the side rules run between them. Word adds pieces of its own at the corners,
// which we do not draw.

import type { ShapeItem } from '@/layout/page-doc';
import { PathBuilder } from '@/core/vector';

/** A pattern drawn in strokes (see Border.strokes). */
export type RuleStrokes = 'wave' | 'doubleWave' | 'dashDotStroked';

/** One dot at 300 dpi: the width of every stroke, and of a zigzag's flat. */
const DOT = 0.24;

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
 * zigzags 2.16 pt high, every 4.8 pt, 2.4 pt apart, a dot short of the inner
 * edge; a `dashDotStroked` 45° hatching 2.88 pt deep, five strokes 0.72 pt
 * apart and a sixth 1.44 pt on, every 5.76 pt. On every side a zigzag starts
 * at its crest lowest or furthest right on the page, and the hatching leans
 * the same way, rising to the right.
 *
 * @param strokes  The pattern.
 * @param side     The side it rules, which says which edge of the band is its inner one.
 * @param band     The rule's band: its whole depth along its side.
 * @param colorHex Its colour.
 * @returns The shape.
 */
export function strokedRuleItem(
  strokes: RuleStrokes,
  side: Side,
  band: RuleBand,
  colorHex: string,
): ShapeItem {
  const across = side === 'top' || side === 'bottom';
  // The band along and across its side: `u` along, `v` across.
  const [u0, u1] = across ? [band.x0, band.x1] : [band.y0, band.y1];
  const [v0, v1] = across ? [band.y0, band.y1] : [band.x0, band.x1];
  // Whether the inner edge is the band's far one (top, left) or near one.
  const innerFar = side === 'top' || side === 'left';
  const at = (u: number, v: number): [number, number] => (across ? [u, v] : [v, u]);
  const path = new PathBuilder();
  if (strokes === 'dashDotStroked') {
    const depth = 12 * DOT;
    const lo = innerFar ? v1 - depth : v0;
    hatch(path, across ? [u0, lo, u1, lo + depth] : [lo, u0, lo + depth, u1]);
  } else {
    const deep = strokes === 'wave' && v1 - v0 > 3.5;
    const height = strokes === 'doubleWave' ? 9 * DOT : (deep ? 14 : 11) * DOT;
    const slack = strokes === 'doubleWave' ? DOT : 0;
    // Where the innermost zigzag's crest lowest or furthest right stands.
    const inner = innerFar ? v1 - DOT / 2 - slack : v0 + DOT / 2 + slack + height;
    const outward = innerFar ? -1 : 1;
    const rows = strokes === 'doubleWave' ? [0, 10 * DOT] : [0];
    for (const off of rows) zigzag(path, u0, u1, inner + outward * off, height, at);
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
 * A zigzag from `u0` to `u1`, starting at `vMax` and rising `height` toward
 * smaller v at 45°, a dot flat at each turn.
 */
function zigzag(
  path: PathBuilder,
  u0: number,
  u1: number,
  vMax: number,
  height: number,
  at: (u: number, v: number) => [number, number],
): void {
  const length = u1 - u0;
  if (length <= 0) return;
  const period = 2 * (height + DOT);
  // How far from vMax the zigzag stands at `t` along it.
  const rise = (t: number): number => {
    const r = t - Math.floor(t / period) * period;
    if (r < height) return r;
    if (r < height + DOT) return height;
    if (r < 2 * height + DOT) return height - (r - height - DOT);
    return 0;
  };
  const turns = [0, height, height + DOT, 2 * height + DOT];
  path.moveTo(...at(u0, vMax));
  for (let k = 0; k * period < length; k++) {
    for (const o of turns) {
      const t = k * period + o;
      if (t <= 0 || t >= length) continue;
      path.lineTo(...at(u0 + t, vMax - rise(t)));
    }
  }
  path.lineTo(...at(u1, vMax - rise(length)));
}

/** Hatching rising to the right across the rectangle `[x0, y0, x1, y1]`, y down. */
function hatch(
  path: PathBuilder,
  [x0, y0, x1, y1]: readonly [number, number, number, number],
): void {
  const period = 24 * DOT;
  const strokes = [0, 3, 6, 9, 12, 18].map((n) => n * DOT);
  // A stroke is the line x + y = c; the pattern's first period starts 3.6 pt
  // before the one through the rectangle's lower left corner (sp d2).
  // A tall side rule's strokes start far above that corner: from the period
  // reaching the upper left one.
  const first = x0 + y1 - 15 * DOT;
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
