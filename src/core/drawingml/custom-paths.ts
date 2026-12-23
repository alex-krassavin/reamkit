import type { CustomGeometry } from '@/core/document-model';
import type { VectorPath } from '@/core/vector';
import { PathBuilder } from '@/core/vector';
import { arcToBeziers } from '@/core/arc-to-bezier';

const clamp = (v: number, lo: number, hi: number): number => Math.max(lo, Math.min(hi, v));
// Degrees as radians, for a guide's angle (§20.1.10.3: 60000ths of a degree).
const degrees = (d: number): number => (d * Math.PI) / 180;

/**
 * The parameter of the point where the ray at an angle crosses an ellipse, both
 * in radians and in the same turn: the two are the same on a circle.
 */
function onEllipse(angle: number, rx: number, ry: number): number {
  if (rx === ry || rx === 0 || ry === 0) return angle;
  const t = Math.atan2(rx * Math.sin(angle), ry * Math.cos(angle));
  return t + 2 * Math.PI * Math.round((angle - t) / (2 * Math.PI));
}

/**
 * Convert a custom geometry (§20.1.9) to a vector path. Path-space coordinates
 * (y-down, origin top-left) are scaled to the shape box and flipped to the local
 * y-up frame; quadratics are elevated to cubics; `arcTo` is decomposed via the
 * shared arc helper. Angles are 1/60000° clockwise in y-down, which becomes
 * negative (CCW) once y is flipped.
 *
 * An arc's angles are those the eye sees from the middle of its ellipse, in the
 * path's own units: Word and Excel for Mac begin a 45° arc of 300 by 100 where
 * the ray at 45° crosses it (our probe cg1, nine arcs). A sweep past a whole turn
 * ends after one, and a path that does not begin with a move is not drawn.
 *
 * @param geom The parsed custom geometry (path size + draw commands).
 * @param wPt  Box width in points.
 * @param hPt  Box height in points.
 * @returns A single-element array holding the built path.
 */
export function customPaths(geom: CustomGeometry, wPt: number, hPt: number): Array<VectorPath> {
  const sx = geom.pathWidth > 0 ? wPt / geom.pathWidth : 1;
  const sy = geom.pathHeight > 0 ? hPt / geom.pathHeight : 1;
  const tx = (x: number): number => x * sx;
  const ty = (y: number): number => hPt - y * sy;

  const b = new PathBuilder();
  if (geom.commands[0]?.cmd !== 'move') return [b.build()];
  // Current point in path-space (needed to derive arcTo's ellipse centre), and
  // where its subpath began.
  let curX = 0;
  let curY = 0;
  let start = { x: 0, y: 0 };
  for (const cmd of geom.commands) {
    switch (cmd.cmd) {
      case 'move':
        b.moveTo(tx(cmd.x), ty(cmd.y));
        curX = cmd.x;
        curY = cmd.y;
        start = cmd;
        break;
      case 'line':
        b.lineTo(tx(cmd.x), ty(cmd.y));
        curX = cmd.x;
        curY = cmd.y;
        break;
      case 'cubic':
        b.cubicTo(tx(cmd.x1), ty(cmd.y1), tx(cmd.x2), ty(cmd.y2), tx(cmd.x), ty(cmd.y));
        curX = cmd.x;
        curY = cmd.y;
        break;
      case 'quad': {
        // Elevate (P0=cur, ctrl, P2) to a cubic in path-space, then transform.
        const c1x = curX + (2 / 3) * (cmd.x1 - curX);
        const c1y = curY + (2 / 3) * (cmd.y1 - curY);
        const c2x = cmd.x + (2 / 3) * (cmd.x1 - cmd.x);
        const c2y = cmd.y + (2 / 3) * (cmd.y1 - cmd.y);
        b.cubicTo(tx(c1x), ty(c1y), tx(c2x), ty(c2y), tx(cmd.x), ty(cmd.y));
        curX = cmd.x;
        curY = cmd.y;
        break;
      }
      case 'arc': {
        const { wR, hR } = cmd;
        const swept = clamp(cmd.swAng / 60000, -360, 360);
        const st = onEllipse(degrees(cmd.stAng / 60000), wR, hR);
        const sw = onEllipse(degrees(cmd.stAng / 60000 + swept), wR, hR) - st;
        // The current point is the arc start; derive the ellipse centre in
        // path-space, then map to local (negating angles for the y-flip).
        const cxP = curX - wR * Math.cos(st);
        const cyP = curY - hR * Math.sin(st);
        curX = cxP + wR * Math.cos(st + sw);
        curY = cyP + hR * Math.sin(st + sw);
        // An ellipse with no width or no height is run through in a line.
        if (wR === 0 || hR === 0) b.lineTo(tx(curX), ty(curY));
        else b.append(arcToBeziers(tx(cxP), ty(cyP), wR * sx, hR * sy, -st, -sw));
        break;
      }
      case 'close':
        b.close();
        curX = start.x;
        curY = start.y;
        break;
    }
  }
  return [b.build(geom.evenOdd ? 'evenodd' : undefined)];
}
