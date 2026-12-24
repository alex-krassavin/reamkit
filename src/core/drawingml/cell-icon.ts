// The icons of a conditional format (ECMA-376 Part 1 §18.3.1.49, [MS-XLSX]
// ST_IconSetType) as vector shapes, in a y-up frame of `s` by `s` points. The page
// layout and the HTML writer draw the same ones.

import type { CellIcon } from '@/core/document-model';
import type { StrokeStyle, VectorPath } from '@/core/vector';

import { arcToBeziers } from '@/core/arc-to-bezier';
import { PathBuilder } from '@/core/vector';

/** One shape of an icon. */
export interface CellIconPrim {
  readonly paths: ReadonlyArray<VectorPath>;
  readonly fillColorHex?: string;
  readonly stroke?: StrokeStyle;
}

type Point = readonly [x: number, y: number];

/** What is not lit of an icon that has parts: a bar, a slice, a box, the half of a star. */
const EMPTY_HEX = 'BFBFBF';
/** The dark of a flag's pole and of the frame round a light. */
const DARK_HEX = '404040';
const WHITE_HEX = 'FFFFFF';

/**
 * How large an icon is beside its cell's letters: Excel prints one of 12 pt by letters of 11.
 *
 * @param icon The icon.
 * @returns The side of its square, in points.
 */
export const cellIconSide = ({ lettersPt = 11 }: CellIcon): number => (lettersPt * 12) / 11;

/**
 * Draw an icon.
 *
 * @param icon The icon.
 * @param s    The side of the square it fills.
 * @returns Its shapes, the hindmost first.
 */
export function cellIconPrims(icon: CellIcon, s: number): ReadonlyArray<CellIconPrim> {
  if (icon.on === 'disc') {
    const inner = glyphPrims({ ...icon, colorHex: WHITE_HEX }, s * 0.7);
    return [
      { paths: [circle(s / 2, s / 2, s * 0.46)], fillColorHex: icon.colorHex },
      ...inner.map((prim) => ({ ...prim, paths: prim.paths.map((p) => moved(p, s * 0.15)) })),
    ];
  }
  if (icon.on === 'frame') {
    return [
      { paths: [rect(s * 0.04, s * 0.04, s * 0.92, s * 0.92)], fillColorHex: DARK_HEX },
      { paths: [circle(s / 2, s / 2, s * 0.36)], fillColorHex: icon.colorHex },
    ];
  }
  return glyphPrims(icon, s);
}

function glyphPrims(icon: CellIcon, s: number): ReadonlyArray<CellIconPrim> {
  const color = icon.colorHex;
  const filled = (points: ReadonlyArray<Point>, fillColorHex = color): CellIconPrim => ({
    paths: [polygon(points.map(([x, y]) => [x * s, y * s]))],
    fillColorHex,
  });
  const stroke = { colorHex: color, widthPt: s * 0.16 };
  switch (icon.shape) {
    case 'circle':
      return [{ paths: [circle(s / 2, s / 2, s * 0.42)], fillColorHex: color }];
    case 'square':
      return [{ paths: [rect(s * 0.12, s * 0.12, s * 0.76, s * 0.76)], fillColorHex: color }];
    case 'dash':
      return [{ paths: [rect(s * 0.08, s * 0.38, s * 0.84, s * 0.24)], fillColorHex: color }];
    case 'diamond':
      return [filled(DIAMOND)];
    case 'triangleUp':
      return [filled(TRIANGLE)];
    case 'triangleRight':
      return [filled(turned(TRIANGLE, 90))];
    case 'flatTriangleUp':
      return [filled(FLAT_TRIANGLE)];
    case 'flatTriangleDown':
      return [filled(turned(FLAT_TRIANGLE, 180))];
    case 'arrowUp':
      return [filled(ARROW)];
    case 'arrowUpRight':
      return [filled(turned(ARROW, 45))];
    case 'arrowRight':
      return [filled(turned(ARROW, 90))];
    case 'arrowDownRight':
      return [filled(turned(ARROW, 135))];
    case 'arrowDown':
      return [filled(turned(ARROW, 180))];
    case 'flag':
      return [filled(POLE, DARK_HEX), filled(BANNER)];
    case 'check':
      return [{ paths: [polyline(CHECK, s)], stroke }];
    case 'cross':
      return [{ paths: CROSS.map((line) => polyline(line, s)), stroke }];
    case 'exclamation':
      return [
        {
          paths: [
            rect(s * 0.41, s * 0.34, s * 0.18, s * 0.56),
            rect(s * 0.41, s * 0.1, s * 0.18, s * 0.16),
          ],
          fillColorHex: color,
        },
      ];
    case 'star':
      return starPrims(icon, filled);
    case 'boxes':
      return BOXES.map(([x, y], i) => ({
        paths: [rect(x * s, y * s, s * 0.4, s * 0.4)],
        fillColorHex: i < (icon.fill?.filled ?? 0) ? color : EMPTY_HEX,
      }));
    case 'bars':
      return barPrims(icon, s);
    case 'pie':
      return piePrims(icon, s);
  }
}

const DIAMOND: ReadonlyArray<Point> = [
  [0.5, 0.92],
  [0.92, 0.5],
  [0.5, 0.08],
  [0.08, 0.5],
];
const TRIANGLE: ReadonlyArray<Point> = [
  [0.5, 0.9],
  [0.1, 0.12],
  [0.9, 0.12],
];
/** The triangles of the set `3Triangles`, half as high as the one of `3Signs` (probe w6). */
const FLAT_TRIANGLE: ReadonlyArray<Point> = [
  [0.5, 0.74],
  [0.08, 0.3],
  [0.92, 0.3],
];
const ARROW: ReadonlyArray<Point> = [
  [0.5, 0.94],
  [0.92, 0.5],
  [0.67, 0.5],
  [0.67, 0.08],
  [0.33, 0.08],
  [0.33, 0.5],
  [0.08, 0.5],
];
const POLE: ReadonlyArray<Point> = [
  [0.18, 0.04],
  [0.28, 0.04],
  [0.28, 0.96],
  [0.18, 0.96],
];
const BANNER: ReadonlyArray<Point> = [
  [0.28, 0.94],
  [0.92, 0.7],
  [0.28, 0.44],
];
const CHECK: ReadonlyArray<Point> = [
  [0.16, 0.5],
  [0.4, 0.26],
  [0.84, 0.78],
];
const CROSS: ReadonlyArray<ReadonlyArray<Point>> = [
  [
    [0.24, 0.24],
    [0.76, 0.76],
  ],
  [
    [0.24, 0.76],
    [0.76, 0.24],
  ],
];
/** The four boxes in the order they fill: the lower two first. */
const BOXES: ReadonlyArray<Point> = [
  [0.06, 0.06],
  [0.54, 0.06],
  [0.06, 0.54],
  [0.54, 0.54],
];
/** Five points out and five in, from the top one clockwise. */
const STAR: ReadonlyArray<Point> = Array.from({ length: 10 }, (_, i): Point => {
  const r = i % 2 === 0 ? 0.48 : 0.2;
  const a = Math.PI / 2 - (i * Math.PI) / 5;
  return [0.5 + r * Math.cos(a), 0.47 + r * Math.sin(a)];
});

/** A star of `levels` 2: none, its left half or the whole of it in its colour. */
function starPrims(
  icon: CellIcon,
  filled: (points: ReadonlyArray<Point>, hex?: string) => CellIconPrim,
): ReadonlyArray<CellIconPrim> {
  const lit = icon.fill?.filled ?? 2;
  if (lit >= 2) return [filled(STAR)];
  const empty = filled(STAR, EMPTY_HEX);
  return lit <= 0 ? [empty] : [empty, filled([STAR[0]!, ...STAR.slice(5)])];
}

/** Ratings: `levels` bars that rise to the right, the first `filled` of them lit. */
function barPrims(icon: CellIcon, s: number): ReadonlyArray<CellIconPrim> {
  const n = Math.max(1, icon.fill?.levels ?? 4);
  const lit = icon.fill?.filled ?? 0;
  const gap = s * 0.12;
  const width = (s - gap * (n - 1)) / n;
  return Array.from({ length: n }, (_, i) => ({
    paths: [rect(i * (width + gap), 0, width, s * (0.32 + (0.68 * (i + 1)) / n))],
    fillColorHex: i < lit ? icon.colorHex : EMPTY_HEX,
  }));
}

/** Quarters: `filled` of `levels` slices, clockwise from the top, over an empty disc. */
function piePrims(icon: CellIcon, s: number): ReadonlyArray<CellIconPrim> {
  const c = s / 2;
  const r = s * 0.46;
  const levels = Math.max(1, icon.fill?.levels ?? 4);
  const lit = Math.max(0, Math.min(levels, icon.fill?.filled ?? 0));
  const disc = (fillColorHex: string): CellIconPrim => ({ paths: [circle(c, c, r)], fillColorHex });
  if (lit >= levels) return [disc(icon.colorHex)];
  if (lit <= 0) return [disc(EMPTY_HEX)];
  const slice = new PathBuilder()
    .moveTo(c, c)
    .lineTo(c, c + r)
    .append(arcToBeziers(c, c, r, r, Math.PI / 2, -(lit / levels) * 2 * Math.PI))
    .close()
    .build();
  return [disc(EMPTY_HEX), { paths: [slice], fillColorHex: icon.colorHex }];
}

function circle(cx: number, cy: number, r: number): VectorPath {
  const path = new PathBuilder().moveTo(cx, cy + r);
  const quarter = 0.5522847498307936 * r;
  path.cubicTo(cx + quarter, cy + r, cx + r, cy + quarter, cx + r, cy);
  path.cubicTo(cx + r, cy - quarter, cx + quarter, cy - r, cx, cy - r);
  path.cubicTo(cx - quarter, cy - r, cx - r, cy - quarter, cx - r, cy);
  path.cubicTo(cx - r, cy + quarter, cx - quarter, cy + r, cx, cy + r);
  return path.close().build();
}

function rect(x: number, y: number, w: number, h: number): VectorPath {
  return polygon([
    [x, y],
    [x + w, y],
    [x + w, y + h],
    [x, y + h],
  ]);
}

function polygon(points: ReadonlyArray<Point>): VectorPath {
  return traced(points).close().build();
}

function polyline(points: ReadonlyArray<Point>, s: number): VectorPath {
  return traced(points.map(([x, y]): Point => [x * s, y * s])).build();
}

function traced(points: ReadonlyArray<Point>): PathBuilder {
  const path = new PathBuilder();
  points.forEach(([x, y], i) => (i === 0 ? path.moveTo(x, y) : path.lineTo(x, y)));
  return path;
}

/** Points turned clockwise about the middle of the unit square. */
function turned(points: ReadonlyArray<Point>, degrees: number): ReadonlyArray<Point> {
  const a = (degrees * Math.PI) / 180;
  const [sin, cos] = [Math.sin(a), Math.cos(a)];
  return points.map(([x, y]): Point => {
    const [dx, dy] = [x - 0.5, y - 0.5];
    return [0.5 + dx * cos + dy * sin, 0.5 - dx * sin + dy * cos];
  });
}

function moved(path: VectorPath, by: number): VectorPath {
  return {
    ...path,
    segments: path.segments.map((s) => {
      if (s.op === 'close') return s;
      const to = { ...s, x: s.x + by, y: s.y + by };
      return to.op === 'cubic'
        ? { ...to, x1: to.x1 + by, y1: to.y1 + by, x2: to.x2 + by, y2: to.y2 + by }
        : to;
    }),
  };
}
