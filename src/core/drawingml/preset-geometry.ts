// ECMA-376 §20.1.10.55 — preset shape geometries → vector paths.
//
// Produces paths in a LOCAL y-up frame (origin bottom-left) sized w×h points,
// matching the vector-graphics emit layer. The y-down→y-up flip therefore
// lives here (and in custGeom), never at emit time. Adjust values are the raw
// a:gd numbers (Word's preset guides are mostly thousandths-of-a-percent).

import type { PathSegment, VectorPath } from '@/core/vector';
import { arcToBeziers, ellipseSegments, roundRectSegments } from '@/core/arc-to-bezier';
import { PathBuilder } from '@/core/vector';
import { drawnPreset } from '@/core/drawingml/preset-shapes';
import { LEAST_ROOM_PT } from '@/core/drawingml/shape-formulas';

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
  const insets = textInsets(preset, w, h, adjust);
  if (!insets) return null;
  const { left, top, right, bottom } = insets;
  // The words of a shape whose rectangle has no room for them stand in its box.
  const holds = w - left - right >= LEAST_ROOM_PT && h - top - bottom >= LEAST_ROOM_PT;
  return holds ? insets : null;
}

function textInsets(
  preset: string,
  w: number,
  h: number,
  adjust: ReadonlyMap<string, number>,
): TextRectInsets | null {
  const drawn = drawnPreset(preset, w, h, adjust);
  if (drawn) {
    if (!drawn.text) return null;
    const { left, top, right, bottom } = drawn.text;
    return { left, top, right: w - right, bottom: h - bottom };
  }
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
    default:
      return null;
  }
}

// Degrees as radians, for a guide's angle (§20.1.10.3: 60000ths of a degree).
const degrees = (d: number): number => (d * Math.PI) / 180;

/**
 * Whether a name is that of a preset shape, or of the box one unknown is drawn as.
 *
 * @param preset The name (§20.1.10.55).
 * @returns `true` where {@link presetPaths} has an outline for it.
 */
export const isKnownPreset = (preset: string): boolean =>
  presetPaths(preset, 1, 1, new Map()) !== null;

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
  const drawn = drawnPreset(preset, w, h, adjust);
  if (drawn) return [...drawn.paths];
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
    case 'line':
    case 'straightConnector1':
      // Box diagonal (top-left → bottom-right in y-down ⇒ (0,h)→(w,0) here).
      // Open path: a connector is stroked, never filled.
      return [{ ...new PathBuilder().moveTo(0, h).lineTo(w, 0).build(), fillMode: 'none' }];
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
      return [{ ...connectorPath(preset, w, h, adjust), fillMode: 'none' }];
    case 'rightArrow':
      return [blockArrow(w, h, adjust, 'right')];
    case 'leftArrow':
      return [blockArrow(w, h, adjust, 'left')];
    case 'upArrow':
      return [blockArrow(w, h, adjust, 'up')];
    case 'downArrow':
      return [blockArrow(w, h, adjust, 'down')];
    case 'chevron':
    case 'homePlate': {
      // A block that points: the same pentagon, with the chevron notched at the
      // back so a row of them interlocks.
      const ss = Math.min(w, h);
      const x = ss > 0 ? clamp(frac(adjust, 'adj', 50000), 0, w / ss) * ss : 0;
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
    default:
      return null;
  }
}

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
