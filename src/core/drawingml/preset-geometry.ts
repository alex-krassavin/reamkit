// ECMA-376 §20.1.10.55 — preset shape geometries → vector paths.
//
// Produces paths in a LOCAL y-up frame (origin bottom-left) sized w×h points,
// matching the vector-graphics emit layer. The y-down→y-up flip therefore
// lives here (and in custGeom), never at emit time. Adjust values are the raw
// a:gd numbers (Word's preset guides are mostly thousandths-of-a-percent).

import type { CustomGeometry } from '@/core/document-model';
import type { PathFillMode, PathSegment, VectorPath } from '@/core/vector';
import { arcToBeziers, ellipseSegments, roundRectSegments } from '@/core/arc-to-bezier';
import { PathBuilder } from '@/core/vector';

/**
 * The four closed segments of the `w`×`h` bounding rectangle, in the local y-up
 * frame (origin bottom-left). The fallback geometry for unknown presets.
 */
export function rectSegments(w: number, h: number): ReadonlyArray<PathSegment> {
  return new PathBuilder().moveTo(0, 0).lineTo(w, 0).lineTo(w, h).lineTo(0, h).close().build()
    .segments;
}

/** The `w`×`h` bounding rectangle as a {@link VectorPath}. */
export function rectPath(w: number, h: number): VectorPath {
  return { segments: rectSegments(w, h) };
}

// Closed polygon from a point list (y-up, points in path order).
function polygon(points: ReadonlyArray<readonly [number, number]>): VectorPath {
  const b = new PathBuilder();
  points.forEach(([x, y], i) => (i === 0 ? b.moveTo(x, y) : b.lineTo(x, y)));
  return b.close().build();
}

const clamp = (v: number, lo: number, hi: number): number => Math.max(lo, Math.min(hi, v));

// Adjust guide as a fraction (raw a:gd val ÷ 100000), with a default.
const frac = (adjust: ReadonlyMap<string, number>, key: string, def: number): number =>
  (adjust.get(key) ?? def) / 100000;

type Point = readonly [number, number];

/**
 * §20.1.10.55 `bentConnector2`…`5` and `curvedConnector2`…`5` — the path from a
 * box's top left corner to its bottom right one in as many legs as the name
 * counts, level and upright in turn, square at the corners or rounded through
 * them. `adj1` and `adj3` say how far across the box the uprights stand and
 * `adj2` how far down it the level between them, half way unless stated. None
 * is held inside the box: a connector goes round a shape by standing outside it.
 *
 * @param preset The preset's name.
 * @param w      The box's width.
 * @param h      The box's height.
 * @param adjust The adjust guides the shape states.
 * @returns The open path, in the local y-up frame.
 */
function connectorPath(
  preset: string,
  w: number,
  h: number,
  adjust: ReadonlyMap<string, number>,
): VectorPath {
  const legs = Number(preset.slice(-1));
  const x1 = legs === 2 ? w : frac(adjust, 'adj1', 50000) * w;
  const y2 = legs < 4 ? h : frac(adjust, 'adj2', 50000) * h;
  const x3 = legs === 5 ? frac(adjust, 'adj3', 50000) * w : w;
  // Its ends and the corners between them, down from the top.
  const all: ReadonlyArray<Point> = [
    [0, 0],
    [x1, 0],
    [x1, y2],
    [x3, y2],
    [x3, h],
    [w, h],
  ];
  const corners = all.slice(0, legs + 1);
  const b = new PathBuilder().moveTo(0, h);
  if (preset.startsWith('bent')) {
    for (const [x, y] of corners.slice(1)) b.lineTo(x, h - y);
    return b.build();
  }
  const between = (p: Point, q: Point): Point => [(p[0] + q[0]) / 2, (p[1] + q[1]) / 2];
  // Rounded, each leg but the first and the last is passed through half way
  // along, and each corner is a curve that leaves and arrives along its legs,
  // reaching half of what is left to the corner.
  let from = corners[0]!;
  for (let i = 1; i < legs; i++) {
    const corner = corners[i]!;
    const to = i === legs - 1 ? corners[legs]! : between(corner, corners[i + 1]!);
    const [ax, ay] = between(from, corner);
    const [bx, by] = between(corner, to);
    b.cubicTo(ax, h - ay, bx, h - by, to[0], h - to[1]);
    from = to;
  }
  return b.build();
}

/** How far a shape's text rectangle stands in from each edge of its box, in points. */
export interface TextRectInsets {
  readonly left: number;
  readonly top: number;
  readonly right: number;
  readonly bottom: number;
}

/**
 * §20.1.9.22 `a:rect` — the rectangle a preset sets its text in, as its
 * definition (presetShapeDefinitions.xml) gives it from its guides: an
 * ellipse's is the one inscribed in it, its corners on the curve at 45°, a
 * rounded rectangle's stands in 0.29289 of its corners' radius, a triangle's
 * is the lower half of the box between its sides' midpoints, an arrow's is its
 * shaft out to where the head's slant meets the shaft's edge. Word for Mac sets
 * a text box's text there, its insets inside it: the ellipse and the rounded
 * rectangle (probes fn-bdr2 yA–yF), and the twenty presets here after them,
 * each at its default guides (fn-pt pA–pP, rA–rD) and five at others (rE–rI:
 * hexagon past half its reach, where its rectangle takes the other branch),
 * and the heptagon, decagon and dodecagon (po oA–oC), the folded corner and
 * the smiley face (oK, oL). PowerPoint for Mac sets a slide's there (i10a, and
 * i10b, the chevron and the home plate too), and Excel for Mac a sheet's (an
 * arrow and a home plate, turned and flipped: grp3).
 * Presets that set their text in their whole box, and those not yet measured,
 * have none.
 *
 * @param preset The preset geometry name.
 * @param w      Box width in points.
 * @param h      Box height in points.
 * @param adjust Raw `a:gd` adjust guides by name (thousandths of a percent).
 * @returns The text rectangle's insets from the box's edges, or `null` where it is the box.
 */
export function presetTextRect(
  preset: string,
  w: number,
  h: number,
  adjust: ReadonlyMap<string, number>,
): TextRectInsets | null {
  switch (preset) {
    case 'ellipse':
    case 'smileyFace': {
      // il = hc − wd2·cos 45°, it = vc − hd2·sin 45°.
      const x = (w / 2) * (1 - Math.SQRT1_2);
      const y = (h / 2) * (1 - Math.SQRT1_2);
      return { left: x, top: y, right: x, bottom: y };
    }
    case 'roundRect': {
      // il = x1·29289/100000, x1 = ss·a/100000 with a pinned to 0…50000.
      const r = clamp(frac(adjust, 'adj', 16667), 0, 0.5) * Math.min(w, h);
      const i = (r * 29289) / 100000;
      return { left: i, top: i, right: i, bottom: i };
    }
    case 'triangle': {
      // x1 = w·a/200000, x3 = x1 + wd2; the rect x1, vc, x3, b.
      const x1 = (w * clamp(frac(adjust, 'adj', 50000), 0, 1)) / 2;
      return { left: x1, top: h / 2, right: w / 2 - x1, bottom: 0 };
    }
    case 'rtTriangle':
      // The rect wd12, 7h/12, 7w/12, 11h/12.
      return { left: w / 12, top: (h * 7) / 12, right: (w * 5) / 12, bottom: h / 12 };
    case 'diamond':
    case 'flowChartDecision':
      // The rect wd4, hd4, 3w/4, 3h/4.
      return { left: w / 4, top: h / 4, right: w / 4, bottom: h / 4 };
    case 'parallelogram': {
      // q2 = (1 + 5·a/maxAdj) / 12, maxAdj = 100000·w/ss; il = q2·w, it = q2·h.
      const ss = Math.min(w, h);
      if (!(ss > 0)) return null;
      const maxAdj = w / ss;
      const q2 = (1 + (5 * clamp(frac(adjust, 'adj', 25000), 0, maxAdj)) / maxAdj) / 12;
      return { left: q2 * w, top: q2 * h, right: q2 * w, bottom: q2 * h };
    }
    case 'trapezoid': {
      // il = wd3·a/maxAdj, it = hd3·a/maxAdj, maxAdj = 50000·w/ss; the rect il, it, ir, b.
      const ss = Math.min(w, h);
      if (!(ss > 0)) return null;
      const maxAdj = (0.5 * w) / ss;
      const k = clamp(frac(adjust, 'adj', 25000), 0, maxAdj) / maxAdj;
      return { left: (w / 3) * k, top: (h / 3) * k, right: (w / 3) * k, bottom: 0 };
    }
    case 'pentagon': {
      // swd2 = wd2·hf, shd2 = hd2·vf, svc = vc·vf; dx1 = swd2·cos 18°, dx2 =
      // swd2·cos 306°, dy1 = shd2·sin 18°, dy2 = shd2·sin 306°; the rect
      // hc − dx2, (svc − dy1)·dx2/dx1, hc + dx2, svc − dy2.
      const swd2 = (w / 2) * frac(adjust, 'hf', 105146);
      const shd2 = (h / 2) * frac(adjust, 'vf', 110557);
      const dx1 = swd2 * Math.cos(degrees(18));
      const dx2 = swd2 * Math.cos(degrees(306));
      const top = dx1 !== 0 ? ((shd2 - shd2 * Math.sin(degrees(18))) * dx2) / dx1 : 0;
      return {
        left: w / 2 - dx2,
        top,
        right: w / 2 - dx2,
        bottom: h - shd2 + shd2 * Math.sin(degrees(306)),
      };
    }
    case 'heptagon':
    case 'decagon':
    case 'dodecagon': {
      // Between the polygon's corners (galleryPolygon): the heptagon's x2, y1,
      // x5, b − y1; the decagon's x1, y2, x4, y3; the dodecagon's x1, y1, x4,
      // y4 (po oA–oC).
      const c = galleryPolygon(preset, w, h, adjust);
      const [near, far] =
        preset === 'heptagon' ? [c[1]!, c[3]!] : [c[1]!, c[preset === 'decagon' ? 6 : 7]!];
      return {
        left: near[0],
        top: near[1],
        right: w - far[0],
        bottom: preset === 'heptagon' ? near[1] : h - far[1],
      };
    }
    case 'hexagon': {
      // maxAdj = 50000·w/ss, q1 = −maxAdj/2, q2 = a + q1; q3, q4, q5 = 4, 3,
      // q1 where q2 > 0, else 2, 2, 0; q8 = q3 − q4·(a + q5)/q1; il = w·q8/24,
      // it = h·q8/24.
      const ss = Math.min(w, h);
      if (!(ss > 0 && w > 0)) return null;
      const maxAdj = (0.5 * w) / ss;
      const a = clamp(frac(adjust, 'adj', 25000), 0, maxAdj);
      const q1 = -maxAdj / 2;
      const far = a + q1 > 0;
      const q8 = (far ? 4 : 2) - ((far ? 3 : 2) * (a + (far ? q1 : 0))) / q1;
      return {
        left: (w * q8) / 24,
        top: (h * q8) / 24,
        right: (w * q8) / 24,
        bottom: (h * q8) / 24,
      };
    }
    case 'octagon': {
      // il = x1/2, x1 = ss·a/100000 with a pinned to 0…50000.
      const i = (Math.min(w, h) * clamp(frac(adjust, 'adj', 29289), 0, 0.5)) / 2;
      return { left: i, top: i, right: i, bottom: i };
    }
    case 'plaque': {
      // il = x1·70711/100000, x1 = ss·a/100000 with a pinned to 0…50000.
      const i = (Math.min(w, h) * clamp(frac(adjust, 'adj', 16667), 0, 0.5) * 70711) / 100000;
      return { left: i, top: i, right: i, bottom: i };
    }
    case 'can': {
      // y1 = ss·a/200000, a pinned to 0…50000·h/ss; the rect l, 2·y1, r, b − y1.
      const ss = Math.min(w, h);
      if (!(ss > 0)) return null;
      const y1 = (ss * clamp(frac(adjust, 'adj', 25000), 0, (0.5 * h) / ss)) / 2;
      return { left: 0, top: 2 * y1, right: 0, bottom: y1 };
    }
    case 'foldedCorner': {
      // dy2 = ss·a/100000, a pinned to 0…50000; the rect l, t, r, b − dy2.
      const d = Math.min(w, h) * clamp(frac(adjust, 'adj', 16667), 0, 0.5);
      return { left: 0, top: 0, right: 0, bottom: d };
    }
    case 'cube': {
      // y1 = ss·a/100000; the rect l, y1, r − y1, b.
      const y1 = Math.min(w, h) * clamp(frac(adjust, 'adj', 25000), 0, 1);
      return { left: 0, top: y1, right: y1, bottom: 0 };
    }
    case 'flowChartTerminator':
      // The rect w·1018/21600, h·3163/21600, w·20582/21600, h·18437/21600.
      return {
        left: (w * 1018) / 21600,
        top: (h * 3163) / 21600,
        right: (w * 1018) / 21600,
        bottom: (h * 3163) / 21600,
      };
    case 'rightArrow':
    case 'leftArrow':
    case 'leftRightArrow': {
      // The shaft, dy1 = h·a1/200000 either side of vc, out to where the head's
      // slant meets its edge: dx2 = y1·dx1/hd2 in from the head's base, its
      // length dx1 = ss·a2/100000 (a2 pinned to 0…100000·w/ss, half that for
      // two heads).
      const ss = Math.min(w, h);
      if (!(ss > 0 && h > 0)) return null;
      const both = preset === 'leftRightArrow';
      const y1 = (h - h * clamp(frac(adjust, 'adj1', 50000), 0, 1)) / 2;
      const dx1 = ss * clamp(frac(adjust, 'adj2', 50000), 0, ((both ? 0.5 : 1) * w) / ss);
      const head = dx1 - (y1 * dx1) / (h / 2);
      return {
        left: preset === 'rightArrow' ? 0 : head,
        top: y1,
        right: preset === 'leftArrow' ? 0 : head,
        bottom: y1,
      };
    }
    case 'homePlate':
    case 'chevron': {
      // x1 = ss·a/100000, a pinned to 0…100000·w/ss. The plate's rect goes half
      // way along its point, l, t, (w − x1 + r)/2, b; the chevron's lies
      // between its notch and its point, x1, t, w − x1, b, where the two leave
      // any room.
      const ss = Math.min(w, h);
      if (!(ss > 0)) return null;
      const x1 = ss * clamp(frac(adjust, 'adj', 50000), 0, w / ss);
      if (preset === 'homePlate') return { left: 0, top: 0, right: x1 / 2, bottom: 0 };
      const notch = w - 2 * x1 > 0 ? x1 : 0;
      return { left: notch, top: 0, right: notch, bottom: 0 };
    }
    case 'upArrow':
    case 'downArrow': {
      // The same turned upright: dx1 = w·a1/200000 either side of hc, the head
      // dy2 = ss·a2/100000 long (a2 pinned to 0…100000·h/ss).
      const ss = Math.min(w, h);
      if (!(ss > 0 && w > 0)) return null;
      const x1 = (w - w * clamp(frac(adjust, 'adj1', 50000), 0, 1)) / 2;
      const dy2 = ss * clamp(frac(adjust, 'adj2', 50000), 0, h / ss);
      const head = dy2 - (x1 * dy2) / (w / 2);
      return {
        left: x1,
        top: preset === 'upArrow' ? head : 0,
        right: x1,
        bottom: preset === 'downArrow' ? head : 0,
      };
    }
    case 'star5': {
      // iwd2 = swd2·a/50000, ihd2 = shd2·a/50000 (a pinned to 0…50000); the
      // rect hc − iwd2·cos 342°, svc − ihd2·sin 54°, hc + iwd2·cos 342°, svc + ihd2.
      const a = clamp(frac(adjust, 'adj', 19098), 0, 0.5);
      const iwd2 = (w / 2) * frac(adjust, 'hf', 105146) * 2 * a;
      const shd2 = (h / 2) * frac(adjust, 'vf', 110557);
      const ihd2 = shd2 * 2 * a;
      const sdx1 = iwd2 * Math.cos(degrees(342));
      return {
        left: w / 2 - sdx1,
        top: shd2 - ihd2 * Math.sin(degrees(54)),
        right: w / 2 - sdx1,
        bottom: h - shd2 - ihd2,
      };
    }
    default:
      return null;
  }
}

// Degrees as radians, for a guide's angle (§20.1.10.3: 60000ths of a degree).
const degrees = (d: number): number => (d * Math.PI) / 180;

/**
 * Map a preset shape name (§20.1.10.55) to its vector path(s) in the local y-up
 * frame, sized `w`×`h` points and shaped by the `adjust` guides. Returns `null`
 * for an unknown preset so the caller falls back to the bounding rectangle —
 * graceful degradation that keeps even unimplemented presets visible (with the
 * right fill/line) and never throws.
 *
 * @param preset The preset geometry name (e.g. `'roundRect'`, `'rightArrow'`).
 * @param w      Box width in points.
 * @param h      Box height in points.
 * @param adjust Raw `a:gd` adjust guides by name (thousandths of a percent).
 * @returns The path(s), or `null` for an unrecognised preset.
 */
export function presetPaths(
  preset: string,
  w: number,
  h: number,
  adjust: ReadonlyMap<string, number>,
): Array<VectorPath> | null {
  switch (preset) {
    case 'rect':
      return [rectPath(w, h)];
    case 'roundRect': {
      // adj is a fraction of the shorter side (default 16667 ⇒ ~1/6).
      return [{ segments: roundRectSegments(w, h, frac(adjust, 'adj', 16667) * Math.min(w, h)) }];
    }
    case 'ellipse':
      return [{ segments: ellipseSegments(w, h) }];
    case 'triangle': {
      // adj = horizontal apex position (default centred).
      const apexX = clamp(frac(adjust, 'adj', 50000), 0, 1) * w;
      return [
        polygon([
          [0, 0],
          [w, 0],
          [apexX, h],
        ]),
      ];
    }
    case 'rtTriangle':
      return [
        polygon([
          [0, 0],
          [w, 0],
          [0, h],
        ]),
      ];
    case 'diamond':
    case 'flowChartDecision':
      return [
        polygon([
          [w / 2, 0],
          [w, h / 2],
          [w / 2, h],
          [0, h / 2],
        ]),
      ];
    // The slants of these and the hexagon below are the SHORTER side times
    // their guide, pinned to the width (fn-pt pD, pE, pG, rG, rI), not the width
    // times it.
    case 'parallelogram': {
      const ss = Math.min(w, h);
      const s = ss > 0 ? ss * clamp(frac(adjust, 'adj', 25000), 0, w / ss) : 0;
      return [
        polygon([
          [0, 0],
          [w - s, 0],
          [w, h],
          [s, h],
        ]),
      ];
    }
    case 'trapezoid': {
      const ss = Math.min(w, h);
      const t = ss > 0 ? ss * clamp(frac(adjust, 'adj', 25000), 0, w / 2 / ss) : 0;
      return [
        polygon([
          [0, 0],
          [w, 0],
          [w - t, h],
          [t, h],
        ]),
      ];
    }
    // §20.1.10.55 — the polygons the gallery names by their side count. They
    // are not inscribed in the box's ellipse: each definition stretches its
    // polygon to fill the box, an odd one standing on a flat edge with its apex
    // at the top (fn-pt pF, po oA–oC).
    case 'pentagon':
    case 'heptagon':
    case 'decagon':
    case 'dodecagon':
      return [polygon(galleryPolygon(preset, w, h, adjust).map(([x, y]) => [x, h - y] as const))];
    case 'octagon': {
      // Corners cut `ss` times the guide in from each side (fn-pt pH).
      const ss = Math.min(w, h);
      const c = ss * clamp(frac(adjust, 'adj', 29289), 0, 0.5);
      return [
        polygon([
          [0, h - c],
          [c, h],
          [w - c, h],
          [w, h - c],
          [w, c],
          [w - c, 0],
          [c, 0],
          [0, c],
        ]),
      ];
    }
    // A ring and a rectangular frame are each one shape with a HOLE, which is
    // an inner subpath wound the same way and filled even-odd.
    case 'donut': {
      const t = clamp(frac(adjust, 'adj', 25000), 0, 0.5) * Math.min(w, h);
      const b = new PathBuilder().append(ellipseSegments(w, h));
      const [ix, iy] = [w / 2 - t, h / 2 - t];
      if (ix > 0 && iy > 0) {
        b.moveTo(w / 2 + ix, h / 2).append(arcToBeziers(w / 2, h / 2, ix, iy, 0, 2 * Math.PI));
        b.close();
      }
      return [b.build('evenodd')];
    }
    case 'frame': {
      const t = clamp(frac(adjust, 'adj', 12500), 0, 0.5) * Math.min(w, h);
      const b = new PathBuilder()
        .moveTo(0, 0)
        .lineTo(w, 0)
        .lineTo(w, h)
        .lineTo(0, h)
        .close()
        .moveTo(t, t)
        .lineTo(w - t, t)
        .lineTo(w - t, h - t)
        .lineTo(t, h - t)
        .close();
      return [b.build('evenodd')];
    }
    // A band laid across the box corner to corner: the fraction it names is how
    // far along each edge it starts.
    case 'diagStripe': {
      const a = clamp(frac(adjust, 'adj', 50000), 0, 1);
      return [
        polygon([
          [0, h - h * a],
          [w * a, h],
          [w, h],
          [0, 0],
        ]),
      ];
    }
    // A circle with one quadrant pulled out to the corner of the box.
    case 'teardrop': {
      const a = clamp(frac(adjust, 'adj', 100000), 0, 2);
      const [rx, ry] = [w / 2, h / 2];
      const b = new PathBuilder()
        .moveTo(rx, h)
        .append(arcToBeziers(rx, ry, rx, ry, Math.PI / 2, (3 * Math.PI) / 2))
        .lineTo(w * (0.5 + a / 2), h * (0.5 + a / 2))
        .close();
      return [b.build()];
    }
    // A cylinder seen from the side: the body under an ellipse, and the ellipse
    // drawn again on top so its near edge shows.
    // A box seen from above and to the right: its front face, its right side
    // and its top, the depth `ss` times the guide. Each face is its own path,
    // so their outlines draw the inner edges too, as Word strokes them (fn-pt
    // pK); the side darkened a little and the top lightened a little, as the
    // definition asks and Word shades them (po oH).
    case 'cube': {
      const ss = Math.min(w, h);
      const d = ss * clamp(frac(adjust, 'adj', 25000), 0, 1);
      return [
        polygon([
          [0, 0],
          [w - d, 0],
          [w - d, h - d],
          [0, h - d],
        ]),
        {
          ...polygon([
            [w - d, 0],
            [w, d],
            [w, h],
            [w - d, h - d],
          ]),
          fillMode: 'darkenLess',
        },
        {
          ...polygon([
            [0, h - d],
            [w - d, h - d],
            [w, h],
            [d, h],
          ]),
          fillMode: 'lightenLess',
        },
      ];
    }
    // A page with its bottom right corner folded up over it: the page, and the
    // fold darkened a little, dy2 = ss·a deep with its tip a fifth of that in
    // from the corner, as the definition draws them and Word shades them (po
    // oK). The two outlines together are the definition's own.
    case 'foldedCorner': {
      const d = Math.min(w, h) * clamp(frac(adjust, 'adj', 16667), 0, 0.5);
      const tip = d / 5;
      return [
        polygon([
          [0, h],
          [w, h],
          [w, d],
          [w - d, 0],
          [0, 0],
        ]),
        {
          ...polygon([
            [w - d, 0],
            [w - d + tip, d - tip],
            [w, d],
          ]),
          fillMode: 'darkenLess',
        },
      ];
    }
    // A face: the ellipse, its eyes darkened a little and its mouth a curve
    // only stroked, a smile `adj` deep (a frown below 0), as the definition
    // draws them and Word shades them (po oL).
    case 'smileyFace':
      return smileyFace(w, h, clamp(adjust.get('adj') ?? 4653, -4653, 4653) / 100000);
    // A flowchart's start or end: a bar whose ends are half-ellipses as tall as
    // the box and w·3475/21600 deep (fn-pt pM).
    case 'flowChartTerminator': {
      const rx = (w * 3475) / 21600;
      const ry = h / 2;
      return [
        new PathBuilder()
          .moveTo(rx, h)
          .lineTo(w - rx, h)
          .append(arcToBeziers(w - rx, ry, rx, ry, Math.PI / 2, -Math.PI))
          .lineTo(rx, 0)
          .append(arcToBeziers(rx, ry, rx, ry, -Math.PI / 2, -Math.PI))
          .close()
          .build(),
      ];
    }
    case 'wedgeRectCallout':
      return [polygon(wedgeRectCallout(w, h, adjust).map(([x, y]) => [x, h - y] as const))];
    // A can's lid is lightened, as the definition asks and Word shades it (po oJ).
    case 'can': {
      const [body, lid] = cylinder(w, h, (clamp(frac(adjust, 'adj', 25000), 0, 0.5) * h) / 2);
      return [body!, { ...lid!, fillMode: 'lighten' }];
    }
    // Two bars meeting at a mitred corner — the top-left half of a frame. Each
    // bar's thickness is a fraction of the SHORTER side, and the mitre runs at
    // the box's own diagonal, so it is the thickness scaled by the aspect.
    case 'halfFrame': {
      const ss = Math.min(w, h);
      const x1 = clamp(frac(adjust, 'adj2', 33333), 0, 1) * ss;
      const y1 = clamp(frac(adjust, 'adj1', 33333), 0, 1) * ss;
      const x2 = w - (h === 0 ? 0 : (y1 * w) / h);
      const y2 = h - (w === 0 ? 0 : (x1 * h) / w);
      return [
        polygon([
          [0, 0],
          [0, h],
          [w, h],
          [x2, h - y1],
          [x1, h - y1],
          [x1, h - y2],
        ]),
      ];
    }
    // A rectangle with its four edges chamfered inwards, each face shaded to
    // make it read as a raised block, as the definition asks and Word shades
    // them (po oI, oM–oV): the top lightened a little, the left lightened, the
    // foot darkened a little and the right darkened.
    case 'bevel': {
      const t = clamp(frac(adjust, 'adj', 12500), 0, 0.5) * Math.min(w, h);
      const face = (
        pts: ReadonlyArray<readonly [number, number]>,
        fillMode: PathFillMode,
      ): VectorPath => ({ ...polygon(pts), fillMode });
      return [
        face(
          [
            [0, h],
            [w, h],
            [w - t, h - t],
            [t, h - t],
          ],
          'lightenLess',
        ),
        face(
          [
            [0, h],
            [t, h - t],
            [t, t],
            [0, 0],
          ],
          'lighten',
        ),
        face(
          [
            [w, 0],
            [0, 0],
            [t, t],
            [w - t, t],
          ],
          'darkenLess',
        ),
        face(
          [
            [w, 0],
            [w - t, t],
            [w - t, h - t],
            [w, h],
          ],
          'darken',
        ),
        polygon([
          [t, t],
          [w - t, t],
          [w - t, h - t],
          [t, h - t],
        ]),
      ];
    }
    // A rectangle whose corners are cut IN rather than off — the quarter circle
    // is centred outside the shape, so it bites into it.
    case 'plaque': {
      const t = clamp(frac(adjust, 'adj', 16667), 0, 0.5) * Math.min(w, h);
      // Each quarter circle is centred ON the box corner, so it bites inwards;
      // centred inside, the same radius rounds the corner off instead.
      const b = new PathBuilder()
        .moveTo(t, 0)
        .lineTo(w - t, 0)
        .append(arcToBeziers(w, 0, t, t, Math.PI, -Math.PI / 2))
        .lineTo(w, h - t)
        .append(arcToBeziers(w, h, t, t, (3 * Math.PI) / 2, -Math.PI / 2))
        .lineTo(t, h)
        .append(arcToBeziers(0, h, t, t, 0, -Math.PI / 2))
        .lineTo(0, t)
        .append(arcToBeziers(0, 0, t, t, Math.PI / 2, -Math.PI / 2))
        .close();
      return [b.build()];
    }
    case 'hexagon': {
      const ss = Math.min(w, h);
      const inset = ss > 0 ? ss * clamp(frac(adjust, 'adj', 25000), 0, w / 2 / ss) : 0;
      return [
        polygon([
          [inset, 0],
          [w - inset, 0],
          [w, h / 2],
          [w - inset, h],
          [inset, h],
          [0, h / 2],
        ]),
      ];
    }
    // §20.1.10.55 — the rectangles whose corners are rounded or cut off. Each
    // names which corners with one or two adjust guides; the radius is that
    // fraction of the SHORTER side.
    case 'round1Rect':
    case 'round2SameRect':
    case 'round2DiagRect':
    case 'snip1Rect':
    case 'snip2SameRect':
    case 'snip2DiagRect':
    case 'snipRoundRect':
      return [cornerRect(preset, w, h, adjust)];
    case 'star4':
    case 'star5':
    case 'star6':
    case 'star7':
    case 'star8':
    case 'star10':
    case 'star12':
    case 'star16':
    case 'star24':
    case 'star32': {
      const s = STARS.get(preset);
      return s ? [star(w, h, s, adjust)] : null;
    }
    case 'line':
    case 'straightConnector1':
      // Box diagonal (top-left → bottom-right in y-down ⇒ (0,h)→(w,0) here).
      // Open path: a connector is stroked, never filled.
      return [new PathBuilder().moveTo(0, h).lineTo(w, 0).build()];
    // VML's bent connector (`o:spt="34"`) is the preset's shape too:
    // groupshape-child-rotation.docx joins its two boxes with one.
    case 'bentConnector2':
    case 'bentConnector3':
    case 'bentConnector4':
    case 'bentConnector5':
    case 'curvedConnector2':
    case 'curvedConnector3':
    case 'curvedConnector4':
    case 'curvedConnector5':
      return [connectorPath(preset, w, h, adjust)];
    case 'rightArrow':
      return [blockArrow(w, h, adjust, 'right')];
    case 'leftArrow':
      return [blockArrow(w, h, adjust, 'left')];
    case 'upArrow':
      return [blockArrow(w, h, adjust, 'up')];
    case 'downArrow':
      return [blockArrow(w, h, adjust, 'down')];
    case 'leftRightArrow': {
      // A shaft with a head at each end: the shaft the height times its guide,
      // each head the short side times its guide, at most half the width
      // (po oE).
      const ss = Math.min(w, h);
      const t = clamp(frac(adjust, 'adj1', 50000), 0, 1) * h;
      const hl = ss > 0 ? ss * clamp(frac(adjust, 'adj2', 50000), 0, w / 2 / ss) : 0;
      const [sb, st] = [(h - t) / 2, (h + t) / 2];
      return [
        polygon([
          [0, h / 2],
          [hl, h],
          [hl, st],
          [w - hl, st],
          [w - hl, h],
          [w, h / 2],
          [w - hl, 0],
          [w - hl, sb],
          [hl, sb],
          [hl, 0],
        ]),
      ];
    }
    case 'notchedRightArrow': {
      // A right arrow whose tail is cut back into a V — the notch is as deep as
      // the head is long, which is what makes it read as a ribbon.
      const ss = Math.min(w, h);
      const t = clamp(frac(adjust, 'adj1', 50000), 0, 1) * ss;
      const hl = clamp(frac(adjust, 'adj2', 50000), 0, 1) * ss;
      const [sb, st] = [(h - t) / 2, (h + t) / 2];
      const notch = Math.min(hl, w / 2);
      return [
        polygon([
          [0, sb],
          [w - hl, sb],
          [w - hl, 0],
          [w, h / 2],
          [w - hl, h],
          [w - hl, st],
          [0, st],
          [notch, h / 2],
        ]),
      ];
    }
    case 'stripedRightArrow': {
      // The same arrow behind two bars: a thin one at the very tail and a
      // wider one beside it, both a slice of the short side (§20.1.10.55).
      const ss = Math.min(w, h);
      const t = clamp(frac(adjust, 'adj1', 50000), 0, 1) * ss;
      const hl = clamp(frac(adjust, 'adj2', 50000), 0, 1) * ss;
      const [sb, st] = [(h - t) / 2, (h + t) / 2];
      const unit = ss / 12;
      return [
        polygon([
          [0, sb],
          [unit, sb],
          [unit, st],
          [0, st],
        ]),
        polygon([
          [unit * 2, sb],
          [unit * 4, sb],
          [unit * 4, st],
          [unit * 2, st],
        ]),
        polygon([
          [unit * 5, sb],
          [w - hl, sb],
          [w - hl, 0],
          [w, h / 2],
          [w - hl, h],
          [w - hl, st],
          [unit * 5, st],
        ]),
      ];
    }
    case 'bentUpArrow': {
      // An L standing on its long arm, with the head at the top of the short
      // one: the corner a flow turns at.
      const ss = Math.min(w, h);
      const t = clamp(frac(adjust, 'adj2', 25000), 0, 1) * ss;
      const hw = clamp(frac(adjust, 'adj3', 25000), 0, 1) * ss * 2;
      const hh = Math.min(hw, h);
      const cx = w - hw / 2;
      return [
        polygon([
          [0, 0],
          [cx + t / 2, 0],
          [cx + t / 2, h - hh],
          [w, h - hh],
          [cx, h],
          [cx - hw / 2, h - hh],
          [cx - t / 2, h - hh],
          [cx - t / 2, t],
          [0, t],
        ]),
      ];
    }
    case 'chevron':
    case 'homePlate': {
      // A block that points: the same pentagon, with the chevron notched at the
      // back so a row of them interlocks.
      const ss = Math.min(w, h);
      const x = Math.min(clamp(frac(adjust, 'adj', 50000), 0, 1) * ss, w);
      const points: Array<readonly [number, number]> = [
        [0, 0],
        [w - x, 0],
        [w, h / 2],
        [w - x, h],
        [0, h],
      ];
      if (preset === 'chevron') points.push([x, h / 2]);
      return [polygon(points)];
    }
    case 'corner': {
      // §20.1.10.55 — an L: `adj1` is the thickness of the horizontal arm,
      // `adj2` of the vertical one, both against the short side.
      const ss = Math.min(w, h);
      const th = clamp(frac(adjust, 'adj1', 50000), 0, 1) * ss;
      const tw = clamp(frac(adjust, 'adj2', 50000), 0, 1) * ss;
      return [
        polygon([
          [0, 0],
          [w, 0],
          [w, th],
          [tw, th],
          [tw, h],
          [0, h],
        ]),
      ];
    }
    case 'pieWedge': {
      // §20.1.10.55 — a QUARTER of an ellipse, centred on the box's
      // bottom-right corner: from the bottom-left corner round to the top-right
      // one, bulging towards the top-left. Four of them, each turned another
      // quarter, are the disc a cycle-matrix diagram is built from.
      return [
        new PathBuilder()
          .moveTo(0, 0)
          .append(arcToBeziers(w, 0, w, h, Math.PI, -Math.PI / 2))
          .lineTo(w, 0)
          .close()
          .build(),
      ];
    }
    case 'pie':
    case 'blockArc': {
      // Angles are 60 000ths of a degree, clockwise from due east in the
      // y-DOWN frame the spec measures in — negated here, as custGeom's arcs
      // are. A pie closes through its centre; a block arc closes through the
      // inner arc `adj3` names.
      const [rx, ry] = [w / 2, h / 2];
      const start = -((adjust.get('adj1') ?? 0) / 60000) * (Math.PI / 180);
      const end =
        -((adjust.get('adj2') ?? (preset === 'pie' ? 16200000 : 10800000)) / 60000) *
        (Math.PI / 180);
      let sweep = end - start;
      if (sweep > 0) sweep -= 2 * Math.PI;
      const at = (a: number, r: number): readonly [number, number] => [
        rx + rx * r * Math.cos(a),
        ry + ry * r * Math.sin(a),
      ];
      const b = new PathBuilder();
      const [sx0, sy0] = at(start, 1);
      b.moveTo(sx0, sy0).append(arcToBeziers(rx, ry, rx, ry, start, sweep));
      if (preset === 'pie') return [b.lineTo(rx, ry).close().build()];
      const inner = 1 - clamp(frac(adjust, 'adj3', 25000), 0, 1);
      const [ix, iy] = at(start + sweep, inner);
      return [
        b
          .lineTo(ix, iy)
          .append(arcToBeziers(rx, ry, rx * inner, ry * inner, start + sweep, -sweep))
          .close()
          .build(),
      ];
    }
    case 'gear6':
    case 'gear9': {
      // A gear is a circle with N square teeth — the tooth depth and half-width
      // are what `adj1`/`adj2` name, against the short side.
      const teeth = preset === 'gear6' ? 6 : 9;
      const ss = Math.min(w, h);
      const depth = clamp(frac(adjust, 'adj1', 15000), 0, 0.4) * ss;
      const [cx, cy] = [w / 2, h / 2];
      const outer = Math.min(w, h) / 2;
      const root = outer - depth;
      const half = Math.PI / teeth / 2.6; // half a tooth, in radians
      const pts: Array<readonly [number, number]> = [];
      for (let i = 0; i < teeth; i++) {
        const a = (i * 2 * Math.PI) / teeth;
        const gap = Math.PI / teeth;
        pts.push([cx + root * Math.cos(a - gap + half), cy + root * Math.sin(a - gap + half)]);
        pts.push([cx + outer * Math.cos(a - half), cy + outer * Math.sin(a - half)]);
        pts.push([cx + outer * Math.cos(a + half), cy + outer * Math.sin(a + half)]);
        pts.push([cx + root * Math.cos(a + gap - half), cy + root * Math.sin(a + gap - half)]);
      }
      return [polygon(pts)];
    }
    case 'circularArrow':
    case 'leftCircularArrow': {
      // A band of arc with a head on it — the arrow a cycle diagram turns on.
      // Angles are 60 000ths of a degree in the spec's y-DOWN frame, so they
      // negate here; `adj1` is the band's thickness against the short side.
      const ss = Math.min(w, h);
      const t = clamp(frac(adjust, 'adj1', 12500), 0.02, 0.45) * ss;
      // The head stands a thickness proud of the band on each side, so the band
      // is inset by that much: the arrow fills its box and no more.
      const [rx, ry] = [Math.max(t, w / 2 - t), Math.max(t, h / 2 - t)];
      const [cx, cy] = [w / 2, h / 2];
      const deg = (v: number): number => -(v / 60000) * (Math.PI / 180);
      const tail = deg(adjust.get('adj3') ?? (preset === 'circularArrow' ? 20457681 : 12500000));
      const head = deg(adjust.get('adj2') ?? (preset === 'circularArrow' ? 1142319 : 1142319));
      let sweep = head - tail;
      // Keep the shorter way round, in the direction the preset turns.
      const turn = preset === 'circularArrow' ? -1 : 1;
      while (sweep * turn < 0) sweep += turn * 2 * Math.PI;
      while (Math.abs(sweep) > 2 * Math.PI) sweep -= turn * 2 * Math.PI;
      // The head eats the last stretch of the band and stands t/2 proud of it.
      const headSweep = turn * Math.min(Math.abs(sweep) / 3, 0.35);
      const bandEnd = tail + sweep - headSweep;
      // Everything is clamped to the box: an arc's Bézier control points ride a
      // little outside the curve, and a head that overshoots is a head drawn
      // over its neighbour.
      const at = (a: number, r: number): readonly [number, number] => [
        clamp(cx + (rx + r) * Math.cos(a), 0, w),
        clamp(cy + (ry + r) * Math.sin(a), 0, h),
      ];
      const b = new PathBuilder();
      const [ox, oy] = at(tail, t / 2);
      b.moveTo(ox, oy).append(
        arcToBeziers(cx, cy, rx + t / 2, ry + t / 2, tail, bandEnd - tail).map((seg) =>
          seg.op === 'cubic'
            ? {
                op: 'cubic' as const,
                x1: clamp(seg.x1, 0, w),
                y1: clamp(seg.y1, 0, h),
                x2: clamp(seg.x2, 0, w),
                y2: clamp(seg.y2, 0, h),
                x: clamp(seg.x, 0, w),
                y: clamp(seg.y, 0, h),
              }
            : seg,
        ),
      );
      const [hx1, hy1] = at(bandEnd, t);
      const [tipX, tipY] = at(tail + sweep, 0);
      const [hx2, hy2] = at(bandEnd, -t);
      const [ix, iy] = at(bandEnd, -t / 2);
      return [
        b
          .lineTo(hx1, hy1)
          .lineTo(tipX, tipY)
          .lineTo(hx2, hy2)
          .lineTo(ix, iy)
          .append(arcToBeziers(cx, cy, rx - t / 2, ry - t / 2, bandEnd, tail - bandEnd))
          .close()
          .build(),
      ];
    }
    case 'actionButtonBlank':
      return [{ segments: roundRectSegments(w, h, Math.min(w, h) * 0.1) }];
    case 'flowChartMerge':
      return [
        polygon([
          [0, h],
          [w, h],
          [w / 2, 0],
        ]),
      ];
    case 'flowChartExtract':
      return [
        polygon([
          [0, 0],
          [w, 0],
          [w / 2, h],
        ]),
      ];
    case 'flowChartDelay': {
      // A rectangle whose right end is a half-circle.
      const b = new PathBuilder().moveTo(0, 0).lineTo(w / 2, 0);
      return [
        b
          .append(arcToBeziers(w / 2, h / 2, w / 2, h / 2, -Math.PI / 2, Math.PI))
          .lineTo(0, h)
          .close()
          .build(),
      ];
    }
    // The flowchart's stored data is a cylinder too, with a fixed lid.
    case 'flowChartMagneticDisk':
      return cylinder(w, h, h / 6);
    // The direct-access drum is the same cylinder lying on its side, so its cap
    // is the RIGHT end and the body's far end bulges left.
    case 'flowChartMagneticDrum':
      return drum(w, h, w / 6);
    case 'flowChartMagneticTape': {
      // A circle with a short foot out of its bottom right. Drawn as the two
      // shapes it reads as, which keeps every control point inside the box.
      const foot = h / 8;
      return [
        { segments: ellipseSegments(w, h) },
        polygon([
          [w / 2, 0],
          [w, 0],
          [w, foot],
          [w / 2, foot],
        ]),
      ];
    }
    case 'flowChartPunchedTape': {
      // A rectangle with a wave along the top and the bottom.
      const wave = h / 5;
      const b = new PathBuilder().moveTo(0, wave);
      return [
        b
          .cubicTo(w / 4, wave * 2, (w * 3) / 4, 0, w, wave)
          .lineTo(w, h - wave)
          .cubicTo((w * 3) / 4, h - wave * 2, w / 4, h, 0, h - wave)
          .close()
          .build(),
      ];
    }
    case 'wedgeRoundRectCallout': {
      // A rounded rectangle with a tail run out to the point `adj1`/`adj2`
      // name, as fractions of the box measured from its CENTRE.
      const r = clamp(frac(adjust, 'adj3', 16667), 0, 0.5) * Math.min(w, h);
      const tipX = w / 2 + frac(adjust, 'adj1', -20833) * w;
      const tipY = h / 2 - frac(adjust, 'adj2', 62500) * h;
      const [cx, cy] = [w / 2, h / 2];
      const len = Math.hypot(tipX - cx, tipY - cy) || 1;
      const [ux, uy] = [(tipX - cx) / len, (tipY - cy) / len];
      const base = Math.min(w, h) / 6;
      return [
        { segments: roundRectSegments(w, h, r) },
        polygon([
          [cx - uy * base, cy + ux * base],
          [cx + uy * base, cy - ux * base],
          [tipX, tipY],
        ]),
      ];
    }
    case 'leftBracket':
    case 'rightBracket':
    case 'leftBrace':
    case 'rightBrace': {
      // Stroked, never filled: an open path. A bracket turns at its two
      // corners; a brace turns again at the middle, where its point is.
      const brace = preset === 'leftBrace' || preset === 'rightBrace';
      const r = Math.min(clamp(frac(adjust, 'adj1', 8333), 0, 0.5) * h, brace ? w / 2 : w);
      const mirrored = preset === 'rightBracket' || preset === 'rightBrace';
      const x = (v: number): number => (mirrored ? w - v : v);
      // A brace's spine stands a corner in from the edge so its middle point
      // can reach the edge; a bracket's spine IS the edge.
      const spine = brace ? r : 0;
      const b = new PathBuilder()
        .moveTo(x(w), 0)
        .lineTo(x(spine + r), 0)
        .lineTo(x(spine), r);
      if (brace) {
        const mid = clamp(frac(adjust, 'adj2', 50000), 0, 1) * h;
        b.lineTo(x(spine), Math.max(r, mid - r))
          .lineTo(x(0), mid)
          .lineTo(x(spine), Math.min(h - r, mid + r));
      }
      return [
        b
          .lineTo(x(spine), h - r)
          .lineTo(x(spine + r), h)
          .lineTo(x(w), h)
          .build(),
      ];
    }
    default:
      return null;
  }
}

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

/** How one corner of a {@link cornerRect} is finished. */
type Corner = { readonly cut: number; readonly round: boolean };
const SQUARE: Corner = { cut: 0, round: false };

// The corners in path order — top-left, top-right, bottom-right, bottom-left —
// as [which adjust guide, rounded or snipped] for each preset. `undefined`
// leaves the corner square.
const CORNER_RECTS: ReadonlyMap<
  string,
  {
    readonly defaults: readonly [number, number];
    readonly corners: readonly [
      0 | 1 | undefined,
      0 | 1 | undefined,
      0 | 1 | undefined,
      0 | 1 | undefined,
    ];
    readonly round: boolean | readonly [boolean, boolean];
  }
> = new Map([
  // One corner: the top-right, the one Word's own preview shows cut.
  [
    'round1Rect',
    { defaults: [16667, 0], corners: [undefined, 0, undefined, undefined], round: true },
  ],
  [
    'snip1Rect',
    { defaults: [16667, 0], corners: [undefined, 0, undefined, undefined], round: false },
  ],
  // Two the same: adj1 the top pair, adj2 the bottom pair.
  ['round2SameRect', { defaults: [16667, 0], corners: [0, 0, 1, 1], round: true }],
  ['snip2SameRect', { defaults: [16667, 0], corners: [0, 0, 1, 1], round: false }],
  // Two diagonal: adj1 top-left and bottom-right, adj2 the other pair.
  ['round2DiagRect', { defaults: [16667, 0], corners: [0, 1, 0, 1], round: true }],
  ['snip2DiagRect', { defaults: [16667, 0], corners: [0, 1, 0, 1], round: false }],
  // One snipped (top-left) and one rounded (top-right).
  [
    'snipRoundRect',
    { defaults: [16667, 16667], corners: [0, 1, undefined, undefined], round: [false, true] },
  ],
]);

// A rectangle whose corners are rounded or cut off by the preset's guides.
function cornerRect(
  preset: string,
  w: number,
  h: number,
  adjust: ReadonlyMap<string, number>,
): VectorPath {
  const spec = CORNER_RECTS.get(preset)!;
  const ss = Math.min(w, h);
  // The one-guide presets name it `adj`; the two-guide ones `adj1`/`adj2`.
  const guide = (i: 0 | 1): number => {
    const named =
      adjust.get(i === 0 ? 'adj1' : 'adj2') ?? (i === 0 ? adjust.get('adj') : undefined);
    return clamp((named ?? spec.defaults[i]) / 100000, 0, 0.5) * ss;
  };
  const corners = spec.corners.map((g): Corner => {
    if (g === undefined) return SQUARE;
    const round = typeof spec.round === 'boolean' ? spec.round : spec.round[g];
    return { cut: guide(g), round };
  }) as [Corner, Corner, Corner, Corner];
  return roundedCorners(w, h, corners);
}

// Traverse the box clockwise in the y-up frame — top-left, top-right,
// bottom-right, bottom-left — finishing each corner as its {@link Corner} says.
function roundedCorners(
  w: number,
  h: number,
  [tl, tr, br, bl]: readonly [Corner, Corner, Corner, Corner],
): VectorPath {
  // Corner: its own point, its centre when rounded, and the angle the incoming
  // edge arrives at (each corner sweeps 90° clockwise from there).
  const at: ReadonlyArray<{
    c: Corner;
    from: readonly [number, number];
    to: readonly [number, number];
    centre: readonly [number, number];
    start: number;
  }> = [
    { c: tl, from: [0, h - tl.cut], to: [tl.cut, h], centre: [tl.cut, h - tl.cut], start: Math.PI },
    {
      c: tr,
      from: [w - tr.cut, h],
      to: [w, h - tr.cut],
      centre: [w - tr.cut, h - tr.cut],
      start: Math.PI / 2,
    },
    { c: br, from: [w, br.cut], to: [w - br.cut, 0], centre: [w - br.cut, br.cut], start: 0 },
    { c: bl, from: [bl.cut, 0], to: [0, bl.cut], centre: [bl.cut, bl.cut], start: -Math.PI / 2 },
  ];
  const b = new PathBuilder();
  at.forEach((corner, i) => {
    if (i === 0) b.moveTo(corner.from[0], corner.from[1]);
    else b.lineTo(corner.from[0], corner.from[1]);
    if (corner.c.cut <= 0) return;
    if (corner.c.round) {
      b.append(
        arcToBeziers(
          corner.centre[0],
          corner.centre[1],
          corner.c.cut,
          corner.c.cut,
          corner.start,
          -Math.PI / 2,
        ),
      );
    } else {
      b.lineTo(corner.to[0], corner.to[1]);
    }
  });
  return b.close().build();
}

// §20.1.10.55 star4…star32 — the star family's three published guides. `adj` is
// the inner radius as a fraction of 50000; `hf`/`vf` stretch the vertex ellipse
// so the outermost points land exactly on the box, which is why an odd star
// (star5, star7) needs a different pull horizontally and vertically.
interface StarPreset {
  readonly points: number;
  readonly adj: number;
  readonly hf: number;
  readonly vf: number;
}

const STARS: ReadonlyMap<string, StarPreset> = new Map([
  ['star4', { points: 4, adj: 12500, hf: 100000, vf: 100000 }],
  ['star5', { points: 5, adj: 19098, hf: 105146, vf: 110557 }],
  ['star6', { points: 6, adj: 28868, hf: 115470, vf: 100000 }],
  ['star7', { points: 7, adj: 34601, hf: 102572, vf: 105210 }],
  ['star8', { points: 8, adj: 37500, hf: 100000, vf: 100000 }],
  ['star10', { points: 10, adj: 42533, hf: 105146, vf: 100000 }],
  ['star12', { points: 12, adj: 37500, hf: 100000, vf: 100000 }],
  ['star16', { points: 16, adj: 37500, hf: 100000, vf: 100000 }],
  ['star24', { points: 24, adj: 37500, hf: 100000, vf: 100000 }],
  ['star32', { points: 32, adj: 37500, hf: 100000, vf: 100000 }],
]);

// An n-pointed star: outer vertices every 360/n° starting at the top, inner
// vertices halfway between them at `adj/50000` of the radius. The ellipse is
// (w/2·hf, h/2·vf) about a centre pushed to (w/2, h/2·vf), so `vf` scales the
// whole figure about the box's TOP edge and the topmost point stays at y=0.
function star(
  w: number,
  h: number,
  preset: StarPreset,
  adjust: ReadonlyMap<string, number>,
): VectorPath {
  const inner = clamp(frac(adjust, 'adj', preset.adj) * 2, 0, 1);
  const hf = preset.hf / 100000;
  const vf = preset.vf / 100000;
  const pts: Array<readonly [number, number]> = [];
  for (let i = 0; i < preset.points; i++) {
    const out = -Math.PI / 2 + (i * 2 * Math.PI) / preset.points;
    for (const [angle, r] of [
      [out, 1],
      [out + Math.PI / preset.points, inner],
    ] as const) {
      const x = (w / 2) * (1 + hf * r * Math.cos(angle));
      // Path space is y-down; the local frame is y-up, hence h − y.
      pts.push([x, h - (h / 2) * vf * (1 + r * Math.sin(angle))]);
    }
  }
  return polygon(pts);
}

// Regular n-gon inscribed in the box, first vertex at the top (pointing up).
/**
 * The smiley face's paths in the local y-up frame, from its definition's
 * guides (y down there): eyes of w·1125/21600 by h·1125/21600 whose left ends
 * stand at w·6215/21600 and w·13135/21600, h·7570/21600 down; a mouth from
 * w·4969/21699 to w·16640/21600 at h·16515/21600 less h·a down, through the
 * control point h·3a under that at the middle.
 *
 * @param w Box width in points.
 * @param h Box height in points.
 * @param a The smile's depth, a fraction of the height (−0.04653…0.04653).
 * @returns The face, the eyes and the mouth.
 */
function smileyFace(w: number, h: number, a: number): Array<VectorPath> {
  const [rx, ry] = [(w * 1125) / 21600, (h * 1125) / 21600];
  const eyeY = h - (h * 7570) / 21600;
  const eyes = new PathBuilder();
  for (const x of [(w * 6215) / 21600, (w * 13135) / 21600]) {
    eyes
      .moveTo(x, eyeY)
      .append(arcToBeziers(x + rx, eyeY, rx, ry, Math.PI, -2 * Math.PI))
      .close();
  }
  // The mouth's quadratic, from (x1, y2) about (hc, y5) to (x4, y2), as a cubic.
  const [x1, x4] = [(w * 4969) / 21699, (w * 16640) / 21600];
  const y2 = (h * 16515) / 21600 - h * a;
  const y5 = y2 + 4 * h * a;
  const [from, to, bend] = [h - y2, h - y2, h - y5];
  const mouth = new PathBuilder()
    .moveTo(x1, from)
    .cubicTo(
      x1 + ((w / 2 - x1) * 2) / 3,
      from + ((bend - from) * 2) / 3,
      x4 + ((w / 2 - x4) * 2) / 3,
      to + ((bend - to) * 2) / 3,
      x4,
      to,
    )
    .build();
  return [
    { segments: ellipseSegments(w, h) },
    { ...eyes.build(), fillMode: 'darkenLess' },
    { ...mouth, fillMode: 'none' },
  ];
}

/**
 * A cylinder standing on its base: the body under its lid, and the lid drawn
 * again on top so its near edge shows.
 *
 * Both paths are wound the SAME way round. Wound against each other a nonzero
 * fill cancels the two and the top comes out hollow, which is how the flowchart
 * disk of tdf114848's fifth page had been drawn all along; and the base bulges
 * DOWN, which the same shape had going up.
 */
function cylinder(w: number, h: number, ry: number): Array<VectorPath> {
  const [rx, cx] = [w / 2, w / 2];
  const body = new PathBuilder()
    .moveTo(0, ry)
    .lineTo(0, h - ry)
    .append(arcToBeziers(cx, h - ry, rx, ry, Math.PI, -Math.PI))
    .lineTo(w, ry)
    .append(arcToBeziers(cx, ry, rx, ry, 0, -Math.PI))
    .close()
    .build();
  const lid = new PathBuilder()
    .moveTo(w, h - ry)
    .append(arcToBeziers(cx, h - ry, rx, ry, 0, -2 * Math.PI))
    .close()
    .build();
  return [body, lid];
}

/**
 * A cylinder lying on its side: the body with a rounded end at each side, and
 * the near cap drawn again over the right one. Wound like {@link cylinder}, and
 * for the same reason — the two paths must turn the same way or a nonzero fill
 * cancels them.
 */
function drum(w: number, h: number, rx: number): Array<VectorPath> {
  const [ry, cy] = [h / 2, h / 2];
  const body = new PathBuilder()
    .moveTo(w - rx, h)
    .lineTo(rx, h)
    .append(arcToBeziers(rx, cy, rx, ry, Math.PI / 2, Math.PI))
    .lineTo(w - rx, 0)
    .append(arcToBeziers(w - rx, cy, rx, ry, -Math.PI / 2, Math.PI))
    .close()
    .build();
  const cap = new PathBuilder()
    .moveTo(w, cy)
    .append(arcToBeziers(w - rx, cy, rx, ry, 0, 2 * Math.PI))
    .close()
    .build();
  return [body, cap];
}

/**
 * A rectangular callout's outline as its definition in
 * presetShapeDefinitions.xml gives it, y DOWN: the rectangle, its tail run out
 * from whichever side faces the point `adj1`/`adj2` name (fractions of the box
 * from its centre), between 2/12 and 5/12 of that side or 7/12 and 10/12 of
 * it, nearer the point (fn-pt pN). The definition keeps a corner on each side
 * whether or not the tail leaves it; those that repeat the one before are
 * dropped.
 *
 * @param w      Box width in points.
 * @param h      Box height in points.
 * @param adjust Raw `a:gd` adjust guides by name.
 * @returns The corners in path order, y down.
 */
function wedgeRectCallout(
  w: number,
  h: number,
  adjust: ReadonlyMap<string, number>,
): Array<readonly [number, number]> {
  const dxPos = w * frac(adjust, 'adj1', -20833);
  const dyPos = h * frac(adjust, 'adj2', 62500);
  const [xPos, yPos] = [w / 2 + dxPos, h / 2 + dyPos];
  // Which side the tail leaves: past the box's diagonal, the top or bottom.
  const dz = Math.abs(dyPos) - Math.abs(w > 0 ? (dxPos * h) / w : 0);
  const [x1, x2] = dxPos > 0 ? [(w * 7) / 12, (w * 10) / 12] : [(w * 2) / 12, (w * 5) / 12];
  const [y1, y2] = dyPos > 0 ? [(h * 7) / 12, (h * 10) / 12] : [(h * 2) / 12, (h * 5) / 12];
  const pick = <T>(c: number, a: T, b: T): T => (c > 0 ? a : b);
  const xl = pick(dz, 0, pick(dxPos, 0, xPos));
  const yl = pick(dz, y1, pick(dxPos, y1, yPos));
  const xt = pick(dz, pick(dyPos, x1, xPos), x1);
  const yt = pick(dz, pick(dyPos, 0, yPos), 0);
  const xr = pick(dz, w, pick(dxPos, xPos, w));
  const yr = pick(dz, y1, pick(dxPos, yPos, y1));
  const xb = pick(dz, pick(dyPos, xPos, x1), x1);
  const yb = pick(dz, pick(dyPos, yPos, h), h);
  const pts: Array<readonly [number, number]> = [
    [0, 0],
    [x1, 0],
    [xt, yt],
    [x2, 0],
    [w, 0],
    [w, y1],
    [xr, yr],
    [w, y2],
    [w, h],
    [x2, h],
    [xb, yb],
    [x1, h],
    [0, h],
    [0, y2],
    [xl, yl],
    [0, y1],
  ];
  return pts.filter(([x, y], i) => i === 0 || x !== pts[i - 1]![0] || y !== pts[i - 1]![1]);
}

/**
 * The corners of a pentagon, heptagon, decagon or dodecagon as its definition
 * in presetShapeDefinitions.xml gives them, y DOWN. The pentagon and heptagon
 * stretch a regular one by their `hf`/`vf` guides so it fills the box, the
 * decagon by `vf` alone; the dodecagon is set by fixed fractions of the box.
 * Word for Mac draws them there (fn-pt pF, po oA–oC).
 *
 * @param preset `'pentagon'`, `'heptagon'`, `'decagon'` or `'dodecagon'`.
 * @param w      Box width in points.
 * @param h      Box height in points.
 * @param adjust Raw `a:gd` adjust guides by name.
 * @returns The corners in path order, y down.
 */
function galleryPolygon(
  preset: string,
  w: number,
  h: number,
  adjust: ReadonlyMap<string, number>,
): Array<readonly [number, number]> {
  const hc = w / 2;
  if (preset === 'dodecagon') {
    const [x1, x2, x3, x4] = [2894, 7906, 13694, 18706].map((f) => (w * f) / 21600);
    const [y1, y2, y3, y4] = [2894, 7906, 13694, 18706].map((f) => (h * f) / 21600);
    return [
      [0, y2!],
      [x1!, y1!],
      [x2!, 0],
      [x3!, 0],
      [x4!, y1!],
      [w, y2!],
      [w, y3!],
      [x4!, y4!],
      [x3!, h],
      [x2!, h],
      [x1!, y4!],
      [0, y3!],
    ];
  }
  if (preset === 'decagon') {
    const shd2 = (h / 2) * frac(adjust, 'vf', 105146);
    const deg = Math.PI / 180;
    const [dx1, dx2] = [(w / 2) * Math.cos(36 * deg), (w / 2) * Math.cos(72 * deg)];
    const [dy1, dy2] = [shd2 * Math.sin(72 * deg), shd2 * Math.sin(36 * deg)];
    const vc = h / 2;
    return [
      [0, vc],
      [hc - dx1, vc - dy2],
      [hc - dx2, vc - dy1],
      [hc + dx2, vc - dy1],
      [hc + dx1, vc - dy2],
      [w, vc],
      [hc + dx1, vc + dy2],
      [hc + dx2, vc + dy1],
      [hc - dx2, vc + dy1],
      [hc - dx1, vc + dy2],
    ];
  }
  if (preset === 'heptagon') {
    const swd2 = (w / 2) * frac(adjust, 'hf', 102572);
    const shd2 = (h / 2) * frac(adjust, 'vf', 105210);
    const svc = shd2;
    const [dx1, dx2, dx3] = [97493, 78183, 43388].map((f) => (swd2 * f) / 100000);
    const [dy1, dy2, dy3] = [62349, 22252, 90097].map((f) => (shd2 * f) / 100000);
    return [
      [hc - dx1!, svc + dy2!],
      [hc - dx2!, svc - dy1!],
      [hc, 0],
      [hc + dx2!, svc - dy1!],
      [hc + dx1!, svc + dy2!],
      [hc + dx3!, svc + dy3!],
      [hc - dx3!, svc + dy3!],
    ];
  }
  const swd2 = (w / 2) * frac(adjust, 'hf', 105146);
  const shd2 = (h / 2) * frac(adjust, 'vf', 110557);
  const svc = shd2;
  const deg = Math.PI / 180;
  const [dx1, dx2] = [swd2 * Math.cos(18 * deg), swd2 * Math.cos(54 * deg)];
  const [dy1, dy2] = [shd2 * Math.sin(18 * deg), shd2 * Math.sin(54 * deg)];
  return [
    [hc - dx1, svc - dy1],
    [hc, 0],
    [hc + dx1, svc - dy1],
    [hc + dx2, svc + dy2],
    [hc - dx2, svc + dy2],
  ];
}

// Single-headed block arrow. adj1 = body thickness fraction (default 0.5),
// adj2 = head length fraction (default 0.5).
function blockArrow(
  w: number,
  h: number,
  adjust: ReadonlyMap<string, number>,
  dir: 'right' | 'left' | 'up' | 'down',
): VectorPath {
  const thick = clamp(frac(adjust, 'adj1', 50000), 0, 1);
  // The head is measured against `ss`, the SHORTER side of the box, not the
  // direction the arrow points, and may run the arrow's whole length: a tall
  // thin `upArrow` 23pt × 156pt has a 12pt head, not a 78pt one
  // (tdf135828_Shape_Rect.xlsx). The shaft is the CROSS side times its guide:
  // the width for an arrow up or down, the height for one left or right
  // (fn-pt rB, rC, po oD–oG).
  const ss = Math.min(w, h);
  const along = dir === 'right' || dir === 'left' ? w : h;
  const head = ss > 0 ? clamp(frac(adjust, 'adj2', 50000), 0, along / ss) : 0;
  if (dir === 'right' || dir === 'left') {
    const sb = (h - h * thick) / 2;
    const st = (h + h * thick) / 2;
    const hl = head * ss;
    if (dir === 'right') {
      const bx = w - hl;
      return polygon([
        [0, sb],
        [bx, sb],
        [bx, 0],
        [w, h / 2],
        [bx, h],
        [bx, st],
        [0, st],
      ]);
    }
    const bx = hl;
    return polygon([
      [w, sb],
      [bx, sb],
      [bx, 0],
      [0, h / 2],
      [bx, h],
      [bx, st],
      [w, st],
    ]);
  }
  const sl = (w - w * thick) / 2;
  const sr = (w + w * thick) / 2;
  const hh = head * ss;
  if (dir === 'up') {
    const by = h - hh;
    return polygon([
      [sl, 0],
      [sr, 0],
      [sr, by],
      [w, by],
      [w / 2, h],
      [0, by],
      [sl, by],
    ]);
  }
  const ty = hh;
  return polygon([
    [sl, h],
    [sr, h],
    [sr, ty],
    [w, ty],
    [w / 2, 0],
    [0, ty],
    [sl, ty],
  ]);
}
