// §20.1.8.45 `a:outerShdw` — what of a shape casts a shadow, and where it
// falls. Every rule here is read off prints of Word and Excel for Mac (our
// probes cg2, shd1, shd2 and page 6 of spt1).

import type { ShapeShadow } from '@/core/document-model';
import type { ShadowPicture, VectorPath, VectorShadow, VectorShape } from '@/core/vector';

import { filledPaths, strokedPaths } from '@/core/vector';
import { hasFadingStops, pathsBox } from '@/core/drawingml/gradient-axis';

/** A map of the plane: `[a b c d e f]` takes x, y to ax + cy + e, bx + dy + f. */
type Affine = readonly [number, number, number, number, number, number];

/** How a shape is turned and mirrored. */
interface Turn {
  readonly rotation60k?: number;
  readonly flipH?: boolean;
  readonly flipV?: boolean;
}

/** How far the Gaussian reaches that a shadow is softened with, in sigmas; beyond it nothing shows. */
export const SHADOW_REACH = 3;

/**
 * The Gaussian a shadow is softened with, of its `blurRad`: the edge of a
 * shadow of 10, 20 and 30 pt in Word for Mac's print (page 6 of spt1). Excel for
 * Mac prints one 300 / 72 times as wide: it counts the radius in the printer's
 * dots and draws the picture at 72 to the inch.
 *
 * @param blurPt The shadow's `blurRad`, in points.
 * @returns The standard deviation, in points.
 */
export const shadowSigma = (blurPt: number): number => Math.max(blurPt, 0) * 0.338;

/** Whether a shadow lets nothing through: it is one colour, up to a hard edge. */
export const isSolidShadow = ({
  alpha,
  blurPt,
  fillAlpha,
  fillFade,
  line,
}: VectorShadow): boolean =>
  alpha >= 1 &&
  !(blurPt > 0) &&
  fillFade === undefined &&
  (fillAlpha === undefined || fillAlpha === 0 || fillAlpha >= 1) &&
  (line?.alpha ?? 1) >= 1;

/** The map that does `first` and then `then`. */
function compose(then: Affine, first: Affine): Affine {
  const [a, b, c, d, e, f] = then;
  const [p, q, r, s, t, u] = first;
  return [
    a * p + c * q,
    b * p + d * q,
    a * r + c * s,
    b * r + d * s,
    a * t + c * u + e,
    b * t + d * u + f,
  ];
}

/**
 * The shadow a shape states, as it falls on the page. It turns and is mirrored
 * with the shape unless the file says `rotWithShape="0"`: its direction, the
 * frame it is scaled and skewed in, and the point of the shape that stays
 * where it is. That point lies on the box round all there is to see, half the
 * line's thickness included.
 *
 * @param shadow The shadow as the file states it.
 * @param shape  The shape, its transform to a page whose y runs down.
 * @param turn   How the shape is turned and mirrored.
 * @returns The shadow, in the page's frame.
 */
export function castShadow(
  shadow: ShapeShadow,
  shape: Pick<VectorShape, 'paths' | 'transform' | 'stroke'>,
  turn: Turn,
): VectorShadow {
  const { warp, turnsWithShape, dxPt, dyPt, ...look } = shadow;
  const held = turnsWithShape !== true;
  const angle = held ? 0 : ((turn.rotation60k ?? 0) / 60000) * (Math.PI / 180);
  const across = !held && turn.flipH === true ? -1 : 1;
  const down = !held && turn.flipV === true ? -1 : 1;
  const [cos, sin] = [Math.cos(angle), Math.sin(angle)];
  const turned: Affine = [across * cos, across * sin, -down * sin, down * cos, 0, 0];
  const back: Affine = [across * cos, -down * sin, across * sin, down * cos, 0, 0];
  const moved =
    angle === 0 && across === 1 && down === 1
      ? { dxPt, dyPt }
      : { dxPt: turned[0] * dxPt + turned[2] * dyPt, dyPt: turned[1] * dxPt + turned[3] * dyPt };
  const cast = { ...look, ...moved };
  const box = warp && inkBox(shape, compose(back, shape.transform));
  if (!warp || !box) return cast;
  const tan = (deg: number): number => Math.tan((deg * Math.PI) / 180);
  const [a, b, c, d] = [warp.scaleX, tan(warp.skewYDeg), tan(warp.skewXDeg), warp.scaleY];
  // 'ctr' is the middle both ways, whatever letters it is written with.
  const at = warp.align === 'ctr' ? '' : warp.align;
  const x = at.endsWith('l') ? box.minX : at.endsWith('r') ? box.maxX : (box.minX + box.maxX) / 2;
  const y = at.startsWith('t')
    ? box.minY
    : at.startsWith('b')
      ? box.maxY
      : (box.minY + box.maxY) / 2;
  const scaled: Affine = [a, b, c, d, x - a * x - c * y, y - b * x - d * y];
  return { ...cast, warp: compose(turned, compose(scaled, back)) };
}

/** The size of letters in points from which on their shadow is as the file states it. */
const FULL_SIZE_PT = 77;
/** What of a distance is not made less for smaller letters, in points. */
const KEPT_PT = 0.4;

/**
 * The shadow a run states for its letters, as it falls from letters of their size: the
 * smaller they are, the nearer and the less soft, by the 0.7th power of the size. In Excel's
 * print of our probe dml3, fifteen sizes from 8 to 60 points and distances from 0.5 to 24, no
 * shadow is 0.1 of a point off this; larger letters are inferred. A shape's own shadow falls
 * as it is stated from letters of any size.
 *
 * @param shadow The shadow as the file states it.
 * @param sizePt The size of the largest such letters on the line, before they are raised or
 *               set in small capitals.
 */
export function shadowOfLetters(shadow: ShapeShadow, sizePt: number): ShapeShadow {
  const share = Math.min(1, (Math.max(0, sizePt) / FULL_SIZE_PT) ** 0.7);
  const nearer = (stated: number): number =>
    stated > KEPT_PT ? KEPT_PT + (stated - KEPT_PT) * share : stated;
  const { dxPt, dyPt, blurPt } = shadow;
  const distance = Math.hypot(dxPt, dyPt);
  const by = distance > 0 ? nearer(distance) / distance : 1;
  return { ...shadow, dxPt: dxPt * by, dyPt: dyPt * by, blurPt: nearer(blurPt) };
}

/** The box round a shape and half its line, `at` mapping its paths into the box's frame. */
export function inkBox(
  { paths, stroke }: Pick<VectorShape, 'paths' | 'stroke'>,
  at: Affine,
): ReturnType<typeof pathsBox> {
  const [a, b, c, d, e, f] = at;
  const x = (u: number, v: number): number => a * u + c * v + e;
  const y = (u: number, v: number): number => b * u + d * v + f;
  const placed = paths.map(({ segments }) => ({
    segments: segments.map((seg) => {
      if (seg.op === 'close') return seg;
      const end = { x: x(seg.x, seg.y), y: y(seg.x, seg.y) };
      if (seg.op !== 'cubic') return { op: seg.op, ...end };
      return {
        op: seg.op,
        x1: x(seg.x1, seg.y1),
        y1: y(seg.x1, seg.y1),
        x2: x(seg.x2, seg.y2),
        y2: y(seg.x2, seg.y2),
        ...end,
      };
    }),
  }));
  const box = pathsBox(placed);
  const pen = (stroke?.widthPt ?? 0) / 2;
  return box
    ? {
        minX: box.minX - pen,
        minY: box.minY - pen,
        maxX: box.maxX + pen,
        maxY: box.maxY + pen,
      }
    : undefined;
}

/**
 * The shadows a shape casts, all of them under all it paints: one of the fill,
 * the line round it and the heads of that line together, one of the line alone
 * where nothing is filled, none of a shape that has neither. What is see-through
 * casts one as faint as itself.
 *
 * @param shape    The shape, its fill, line and shadow as stated.
 * @param isFilled Whether it is filled, with a picture as well; the picture, where
 *                 its shadow is not that of the whole outline.
 * @returns Shapes of nothing but a shadow.
 */
export function shadowParts(
  shape: VectorShape,
  isFilled: boolean | ShadowPicture,
): Array<VectorShape> {
  const { paths, transform, shadow, stroke } = shape;
  if (!shadow) return [];
  const { warp, heads, ...look } = shadow;
  const at = warp ? compose(warp, transform) : transform;
  const filled = isFilled !== false && (shape.fillAlpha ?? 1) > 0 ? filledPaths(paths) : [];
  const lined = stroke && (stroke.alpha ?? 1) > 0 ? strokedPaths(paths) : [];
  // A gradient whose stops fade goes by them alone.
  const seen =
    typeof isFilled === 'object'
      ? { fillPicture: isFilled }
      : hasFadingStops(shape.fillGradient)
        ? { fillFade: shape.fillGradient! }
        : (shape.fillAlpha ?? 1) < 1
          ? { fillAlpha: shape.fillAlpha! }
          : {};
  // Faces are filled one over the other; a plain outline is filled in one go.
  const inFaces = paths.some((path) => path.fillMode !== undefined || path.unstroked === true);
  const plain = ({ segments, fillRule }: VectorPath): VectorPath => ({
    segments,
    ...(fillRule ? { fillRule } : {}),
    ...(inFaces ? { apart: true as const } : {}),
  });
  let ends = heads;
  return castingGroups(paths).flatMap((group) => {
    const fills = group.filter((path) => filled.includes(path));
    const lines = group.filter((path) => lined.includes(path));
    if (fills.length === 0 && lines.length === 0) return [];
    const along =
      fills.length > 0 && (fills.length !== lines.length || fills.some((p, i) => p !== lines[i]))
        ? { linePaths: lines.map(plain) }
        : {};
    const capped = lines.length > 0 && ends ? { heads: ends } : {};
    if (lines.length > 0) ends = undefined;
    return [
      {
        paths: (fills.length > 0 ? fills : lines).map(plain),
        transform: at,
        shadow: {
          ...look,
          ...(fills.length === 0 ? { fillAlpha: 0 } : seen),
          ...(stroke && lines.length > 0 ? { line: stroke, ...along, ...capped } : {}),
        },
      },
    ];
  });
}

/**
 * The paths that cast one shadow together. The faces of a preset do, with the
 * lines over them: a cube, a can, a smiley's eyes and mouth, a pair of brackets
 * round their ground. A line beside the body (a callout's) casts its own, and so
 * does each path of a file's own geometry.
 */
function castingGroups(paths: ReadonlyArray<VectorPath>): ReadonlyArray<ReadonlyArray<VectorPath>> {
  if (paths.some((path) => path.unstroked === true)) return [paths];
  if (paths.some((path) => path.apart === true)) return paths.map((path) => [path]);
  if (paths.some((path) => path.fillMode !== undefined && path.fillMode !== 'none')) return [paths];
  const body = paths.filter((path) => path.fillMode !== 'none');
  const lines = paths.filter((path) => path.fillMode === 'none').map((path) => [path]);
  return body.length > 0 ? [body, ...lines] : lines;
}

/**
 * How far a shadow stands out past the paths that cast it, in points: half the
 * line, and as much of the blur as can be seen.
 *
 * @param shadow The shadow.
 * @param scale  How much larger the page has the shape than its own frame.
 */
export const shadowOutset = ({ blurPt, line }: VectorShadow, scale = 1): number =>
  ((line?.widthPt ?? 0) / 2) * scale + 2 * shadowSigma(blurPt);
