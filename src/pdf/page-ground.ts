// What lies under a part of a page, read from the items painted there before:
// one colour, or a mix that cannot be stated as one. It is what a see-through
// colour is mixed with where the file may hold no transparency.

import type { ImageItem, PageItem, PageWindow, ShapeItem } from '@/layout/page-doc';
import type { PathBox, ShapeGradient, VectorPath, VectorShadow } from '@/core/vector';

import { gradientAxis, gradientBoxOf } from '@/core/drawingml/gradient-axis';
import { clipBounds, pageItemBounds } from '@/layout/page-doc';
import { isSolidShadow, shadowOutset } from '@/core/drawingml/shape-shadow';
import { placeInSweep, sweepCircles } from '@/core/drawingml/sweep-circles';

/** Red, green and blue, 0…255. */
export type Rgb = readonly [number, number, number];
type Point = readonly [number, number];
type Matrix = readonly [number, number, number, number, number, number];
/** A part of the page: its left, top, right and bottom edges. */
export type Box = ReturnType<typeof pageItemBounds>;

/** A path's outlines as points of the page, top-left frame, its curves cut into short lines. */
export interface Outline {
  readonly rings: ReadonlyArray<ReadonlyArray<Point>>;
  readonly evenOdd: boolean;
}

/**
 * A shape's paths as points of the page.
 *
 * @param paths     The paths, in the shape's own frame.
 * @param transform The matrix that maps them onto the page.
 * @param steps     How many short lines a curve is cut into.
 */
export function outlineOf(
  paths: ReadonlyArray<VectorPath>,
  transform: Matrix,
  steps = 12,
): Outline {
  const [a, b, c, d, e, f] = transform;
  const at = (x: number, y: number): Point => [a * x + c * y + e, b * x + d * y + f];
  const rings: Array<Array<Point>> = [];
  let ring: Array<Point> = [];
  let from = { x: 0, y: 0 };
  let start = from;
  for (const path of paths) {
    for (const seg of path.segments) {
      if (seg.op === 'move') {
        ring = [at(seg.x, seg.y)];
        rings.push(ring);
        from = start = { x: seg.x, y: seg.y };
      } else if (seg.op === 'line') {
        ring.push(at(seg.x, seg.y));
        from = { x: seg.x, y: seg.y };
      } else if (seg.op === 'cubic') {
        for (let i = 1; i <= steps; i++) {
          const t = i / steps;
          const u = 1 - t;
          const mix = (p0: number, p1: number, p2: number, p3: number): number =>
            u * u * u * p0 + 3 * u * u * t * p1 + 3 * u * t * t * p2 + t * t * t * p3;
          ring.push(at(mix(from.x, seg.x1, seg.x2, seg.x), mix(from.y, seg.y1, seg.y2, seg.y)));
        }
        from = { x: seg.x, y: seg.y };
      } else {
        ring.push(at(start.x, start.y));
        from = start;
      }
    }
  }
  return { rings, evenOdd: paths.some((p) => p.fillRule === 'evenodd') };
}

/** Whether a point is inside an outline, by its fill rule (ISO 32000-1 §8.5.3.3). */
export function isInside(outline: Outline, x: number, y: number): boolean {
  let winding = 0;
  let crossings = 0;
  for (const ring of outline.rings) {
    for (let i = 0; i < ring.length; i++) {
      const [x0, y0] = ring[i]!;
      const [x1, y1] = ring[(i + 1) % ring.length]!;
      if (y0 <= y === y1 <= y) continue;
      if (x0 + ((y - y0) * (x1 - x0)) / (y1 - y0) <= x) continue;
      crossings++;
      winding += y1 > y0 ? 1 : -1;
    }
  }
  return outline.evenOdd ? crossings % 2 === 1 : winding !== 0;
}

/** A rectangle as an outline, turned about its centre, degrees clockwise. */
export function boxOutline(box: Box, turnDeg = 0): Outline {
  const [cx, cy] = [(box.x0 + box.x1) / 2, (box.y0 + box.y1) / 2];
  const rad = (turnDeg * Math.PI) / 180;
  const turned = (x: number, y: number): Point => [
    cx + (x - cx) * Math.cos(rad) - (y - cy) * Math.sin(rad),
    cy + (x - cx) * Math.sin(rad) + (y - cy) * Math.cos(rad),
  ];
  const ring = [
    turned(box.x0, box.y0),
    turned(box.x1, box.y0),
    turned(box.x1, box.y1),
    turned(box.x0, box.y1),
  ];
  return { rings: [ring], evenOdd: false };
}

/** Reads a 6-hex colour. */
export function rgbOf(hex: string): Rgb {
  const n = parseInt(hex, 16);
  return Number.isNaN(n) ? [0, 0, 0] : [(n >> 16) & 255, (n >> 8) & 255, n & 255];
}

/** Writes a colour as 6-hex. */
export function hexOf(rgb: Rgb): string {
  return rgb
    .map((v) =>
      Math.round(Math.max(0, Math.min(255, v)))
        .toString(16)
        .padStart(2, '0'),
    )
    .join('')
    .toUpperCase();
}

/** One colour over another at an opacity of `alpha`. */
export function over(top: Rgb, alpha: number, below: Rgb): Rgb {
  const mix = (i: 0 | 1 | 2): number => top[i] * alpha + below[i] * (1 - alpha);
  return [mix(0), mix(1), mix(2)];
}

/** What a gradient paints at a point: a mix of the two stops it stands between. */
export interface GradientPoint {
  readonly rgb: Rgb;
  readonly alpha: number;
  /** The stop before it and the one after, and how far it is from the one to the other, 0…1. */
  readonly from: Rgb;
  readonly to: Rgb;
  readonly share: number;
}

/**
 * A gradient's colour and opacity from place to place.
 *
 * @param shape    The shape it fills, whose own frame it is laid out in.
 * @param gradient The gradient.
 * @returns What it paints at a point of the page (top-left frame), or
 *   `undefined` for a shape of no size.
 */
export function gradientField(
  shape: ShapeItem['shape'],
  gradient: ShapeGradient,
): ((x: number, y: number) => GradientPoint) | undefined {
  const box = gradientBoxOf(shape);
  const [a, b, c, d, e, f] = shape.transform;
  const det = a * d - b * c;
  if (!box || det === 0) return undefined;
  const stops = gradient.stops
    .map((s) => ({ offset: s.offset, rgb: rgbOf(s.colorHex), alpha: s.alpha ?? 1 }))
    .sort((p, q) => p.offset - q.offset);
  const along = gradientPlace(gradient, box, shape.transform);
  return (x, y) => {
    const lx = (d * (x - e) - c * (y - f)) / det;
    const ly = (a * (y - f) - b * (x - e)) / det;
    const t = along(lx, ly);
    const next = stops.findIndex((s) => s.offset >= t);
    const hi = stops[next === -1 ? stops.length - 1 : next] ?? { offset: 0, rgb: BLACK, alpha: 1 };
    const lo = stops[next <= 0 ? (next === -1 ? stops.length - 1 : 0) : next - 1] ?? hi;
    const span = hi.offset - lo.offset;
    const share = span > 1e-9 ? (t - lo.offset) / span : 1;
    return {
      rgb: over(hi.rgb, share, lo.rgb),
      alpha: hi.alpha * share + lo.alpha * (1 - share),
      from: lo.rgb,
      to: hi.rgb,
      share,
    };
  };
}

const BLACK: Rgb = [0, 0, 0];

/** How far along a gradient a point of its shape's frame is, 0…1, as its shading has it. */
function gradientPlace(
  gradient: ShapeGradient,
  box: PathBox,
  placed: ShapeItem['shape']['transform'],
): (x: number, y: number) => number {
  const { minX, minY, maxX, maxY } = box;
  const clamp = (t: number): number => Math.max(0, Math.min(1, t));
  if (gradient.kind === 'radial') {
    const centre = gradient.center ?? { x: 0.5, y: 0.5 };
    const cx = minX + centre.x * (maxX - minX);
    const cy = maxY - centre.y * (maxY - minY);
    if (gradient.sweep === 'rect' || gradient.sweep === 'oval') {
      // Out to the edge on every side of the focus, as the shading has it.
      const along = (v: number, c: number, min: number, max: number): number => {
        const reach = v < c ? c - min : max - c;
        return reach > 1e-6 ? Math.abs(v - c) / reach : 0;
      };
      const across = gradient.sweep === 'rect' ? Math.max : Math.hypot;
      return (x, y) => clamp(across(along(x, cx, minX, maxX), along(y, cy, minY, maxY)));
    }
    const along = placeInSweep(sweepCircles(gradient, box));
    return (x, y) => clamp(along(x, y));
  }
  const { from, to } = gradientAxis(gradient, box, placed);
  const [dx, dy] = [to.x - from.x, to.y - from.y];
  const length = dx * dx + dy * dy;
  return (x, y) => clamp(((x - from.x) * dx + (y - from.y) * dy) / length);
}

/** What is painted at a point: its colour, how much of what is below it hides, and whether it is one flat colour there. */
interface Paint {
  readonly rgb: Rgb;
  readonly alpha: number;
  readonly flat: boolean;
}

/** Something painted on the page. */
interface Cover {
  readonly box: Box;
  /** What it paints at a point, or `undefined` where it paints nothing. */
  readonly at: (x: number, y: number) => Paint | undefined;
  /** Its one colour, where it has one. */
  readonly rgb?: Rgb;
  /** The lines it is made of, too thin to be found point by point. */
  readonly rules?: { readonly rings: Outline['rings']; readonly halfWidth: number };
  /** It is words: their colour counts for nothing in what lies there on the whole. */
  readonly words?: true;
}

/** What lies under a part of the page. */
export interface Ground {
  /** Whether it is one colour all over. */
  readonly plain: boolean;
  /** That colour, or the mean of what is there, words left out. */
  readonly rgb: Rgb;
}

/** A part of the page something is to be painted on. */
export interface Region {
  readonly outline: Outline;
  /** Only what of it is in here counts: the shape a picture fills. */
  readonly clip?: Outline;
  /** A part of it that does not count, being covered at once. */
  readonly except?: Outline;
}

/**
 * What a picture paints at a place in it, from its top left corner, both 0…1:
 * a colour and how much it hides, or `undefined` where it paints nothing.
 */
export type PictureLook = (
  u: number,
  v: number,
) => { readonly rgb: Rgb; readonly alpha: number } | undefined;

const PAPER: Rgb = [255, 255, 255];
/** What a picture whose colours cannot be read is taken for: a middle grey. */
export const UNKNOWN: Rgb = [128, 128, 128];
/** How far two colours may be apart, of 255, and still be taken for one. */
const SAME = 2;
const alike = (p: Rgb, q: Rgb): boolean =>
  Math.max(Math.abs(p[0] - q[0]), Math.abs(p[1] - q[1]), Math.abs(p[2] - q[2])) <= SAME;

/** A page as it is painted, item by item. */
export class PageGround {
  private readonly covers: Array<Cover> = [];

  /** @param looks Tells what a picture looks like, by its resource name, if it can be read. */
  constructor(private readonly looks: (imageResourceName: string) => PictureLook | undefined) {}

  /** Paint an item, over all there is. What is see-through in it is taken as a screen of dots. */
  add(item: PageItem): void {
    for (const cover of coversOf(item, this.looks)) {
      this.covers.push(item.window ? within(cover, item.window) : cover);
    }
  }

  /**
   * What lies under a filled part of the page.
   *
   * @param region The part.
   * @returns Its colour, and whether it is the only one there.
   */
  under(region: Region): Ground {
    const box = boundsOf(region.outline);
    const covers = this.covers.filter((c) => meet(c.box, box));
    const holds = (x: number, y: number): boolean =>
      isInside(region.outline, x, y) &&
      (!region.clip || isInside(region.clip, x, y)) &&
      !(region.except && isInside(region.except, x, y));
    const points = gridOf(box, 24).filter(([x, y]) => holds(x, y));
    if (points.length === 0) points.push(...edgesOf(region.outline));
    const seen = points.map(([x, y]) => paintedAt(covers, x, y));
    const first = seen[0]!.rgb;
    const plain =
      seen.every((p) => p.flat && alike(p.rgb, first)) &&
      covers.every((c, i) =>
        c.rgb !== undefined && alike(c.rgb, first)
          ? true
          : !this.shows(c, covers.slice(i + 1), box, holds),
      );
    return { plain, rgb: plain ? first : meanOf(points, covers) };
  }

  /**
   * What lies under a line drawn along an outline. Other lines it crosses do
   * not count.
   *
   * @param outline The outline.
   * @returns The colour, and whether it is the only one there.
   */
  along(outline: Outline): Ground {
    const covers = this.covers.filter((c) => meet(c.box, boundsOf(outline)));
    const points = outline.rings.flatMap((ring) => pointsAlong(ring, 4));
    if (points.length === 0) return { plain: true, rgb: PAPER };
    const seen = points.map(([x, y]) => paintedAt(covers, x, y));
    const first = seen[0]!.rgb;
    const plain = seen.every((p) => p.flat && alike(p.rgb, first));
    return { plain, rgb: plain ? first : meanOf(points, covers) };
  }

  /** Whether an item shows in a region, or later ones hide all of it that is there. */
  private shows(
    cover: Cover,
    later: ReadonlyArray<Cover>,
    box: Box,
    holds: (x: number, y: number) => boolean,
  ): boolean {
    const visible = (x: number, y: number): boolean =>
      holds(x, y) && !later.some((l) => (l.at(x, y)?.alpha ?? 0) >= 1);
    if (cover.rules) {
      // A line that only edges the region is not under it.
      const inset = cover.rules.halfWidth + 0.1;
      return cover.rules.rings.some((ring) =>
        pointsAlong(ring, 1).some(
          ([x, y]) =>
            visible(x, y) &&
            holds(x - inset, y) &&
            holds(x + inset, y) &&
            holds(x, y - inset) &&
            holds(x, y + inset),
        ),
      );
    }
    const shared = {
      x0: Math.max(cover.box.x0, box.x0),
      y0: Math.max(cover.box.y0, box.y0),
      x1: Math.min(cover.box.x1, box.x1),
      y1: Math.min(cover.box.y1, box.y1),
    };
    return gridOf(shared, 6).some(([x, y]) => visible(x, y) && cover.at(x, y) !== undefined);
  }
}

/** The colour at a point of the page, from the topmost item down to the paper. */
function paintedAt(
  covers: ReadonlyArray<Cover>,
  x: number,
  y: number,
  words = true,
): { readonly rgb: Rgb; readonly flat: boolean } {
  const seen: Array<Paint> = [];
  for (let i = covers.length - 1; i >= 0; i--) {
    if (covers[i]!.words && !words) continue;
    const paint = covers[i]!.at(x, y);
    if (!paint) continue;
    seen.push(paint);
    if (paint.alpha >= 1) break;
  }
  const rgb = seen.reduceRight<Rgb>((below, p) => over(p.rgb, p.alpha, below), PAPER);
  return { rgb, flat: seen.every((p) => p.flat) };
}

/** The mean of what is painted at some points, words left out. */
function meanOf(points: ReadonlyArray<Point>, covers: ReadonlyArray<Cover>): Rgb {
  const sum = [0, 0, 0];
  for (const [x, y] of points) {
    paintedAt(covers, x, y, false).rgb.forEach((v, i) => (sum[i]! += v));
  }
  return [sum[0]! / points.length, sum[1]! / points.length, sum[2]! / points.length];
}

/** What an item paints, as the covers it is made of. */
function coversOf(
  item: PageItem,
  looks: (imageResourceName: string) => PictureLook | undefined,
): Array<Cover> {
  const box = pageItemBounds(item);
  switch (item.type) {
    case 'fill':
      return [
        solid(
          box,
          item.outline
            ? { rings: [item.outline.map((p): Point => [p.x, p.y])], evenOdd: false }
            : boxOutline(box),
          rgbOf(item.fillColorHex),
        ),
      ];
    case 'border': {
      const half = item.borderSizePt / 2;
      const [x0, y0, x1, y1] = [item.x, item.y, item.x + item.width, item.y + item.height];
      const ends: Record<typeof item.side, ReadonlyArray<Point>> = {
        top: [
          [x0, y0],
          [x1, y0],
        ],
        bottom: [
          [x0, y1],
          [x1, y1],
        ],
        left: [
          [x0, y0],
          [x0, y1],
        ],
        right: [
          [x1, y0],
          [x1, y1],
        ],
      };
      return [rule([ends[item.side]], half, rgbOf(item.borderColorHex))];
    }
    case 'image': {
      if (item.imageResourceName === '') return [];
      const { outline, clip } = pictureRegion(item);
      const at: Cover['at'] = (x, y) => {
        if (!isInside(outline, x, y) || (clip && !isInside(clip, x, y))) return undefined;
        const look = looks(item.imageResourceName);
        if (!look) return { rgb: UNKNOWN, alpha: 1, flat: false };
        const [u, v] = placeInPicture(item, x, y);
        // A crop past the picture's edge leaves that part of the frame free.
        if (item.crop && (u < 0 || u > 1 || v < 0 || v > 1)) return undefined;
        const seen = look(u, v);
        return seen && { ...seen, flat: false };
      };
      return [{ box, at }];
    }
    case 'line': {
      if (!item.line.tokens.some((t) => t.kind !== 'text' || t.text.trim() !== '')) return [];
      // A picture or an equation on the line stands higher than its letters.
      const tall = Math.max(
        0,
        ...item.line.tokens.map((t) =>
          t.kind === 'image' ? t.heightPt : t.kind === 'math' ? t.ascentPt : 0,
        ),
      );
      const words = { ...box, y0: Math.min(box.y0, item.baselineY - tall) };
      const at: Cover['at'] = (x, y) =>
        x >= words.x0 && x <= words.x1 && y >= words.y0 && y <= words.y1
          ? { rgb: BLACK, alpha: 1, flat: false }
          : undefined;
      return [{ box: words, at, words: true }];
    }
    case 'shape':
      return shapeCovers(item, box);
  }
}

/**
 * The part of the page a picture is drawn on: its frame, and of that what is in
 * the shape it fills, when it fills one.
 *
 * @param item The picture.
 */
export function pictureRegion(item: ImageItem): Region {
  const frame = { x0: item.x, y0: item.y, x1: item.x + item.width, y1: item.y + item.height };
  return {
    outline: boxOutline(frame, item.rotationDeg),
    ...(item.clip ? { clip: outlineOf(item.clip.paths, item.clip.transform) } : {}),
  };
}

/** Where in a picture a point of the page falls, from its top left corner, both 0…1. */
function placeInPicture(item: ImageItem, x: number, y: number): [number, number] {
  const { crop } = item;
  const turn = ((item.rotationDeg ?? 0) * Math.PI) / 180;
  const dx = x - (item.x + item.width / 2);
  const dy = y - (item.y + item.height / 2);
  // §20.1.7.6 — the picture is mirrored first, and then turned clockwise.
  const across = (dx * Math.cos(turn) + dy * Math.sin(turn)) / item.width;
  const down = (dy * Math.cos(turn) - dx * Math.sin(turn)) / item.height;
  const u = 0.5 + (item.flipH === true ? -across : across);
  const v = 0.5 + (item.flipV === true ? -down : down);
  if (!crop) return [u, v];
  return [
    crop.left + u * (1 - crop.left - crop.right),
    crop.top + v * (1 - crop.top - crop.bottom),
  ];
}

/**
 * Where a shape's shadow falls: the outline that casts it, stretched to where the
 * soft edge can no longer be seen.
 *
 * @param shape  The shape.
 * @param shadow Its shadow.
 * @returns The outline, in the page's frame.
 */
export function shadowOutline(shape: ShapeItem['shape'], shadow: VectorShadow): Outline {
  const [a, b, c, d, e, f] = shape.transform;
  const at: Matrix = [a, b, c, d, e + shadow.dxPt, f + shadow.dyPt];
  const outline = outlineOf(shape.paths, at);
  const box = boundsOf(outline);
  const out = shadowOutset(shadow, Math.sqrt(Math.abs(a * d - b * c)) || 1);
  const [cx, cy] = [(box.x0 + box.x1) / 2, (box.y0 + box.y1) / 2];
  const grown = (v: number, middle: number, half: number): number =>
    middle + (v - middle) * (half > 1e-6 ? (half + out) / half : 1);
  const rings = outline.rings.map((ring) =>
    ring.map(([x, y]): Point => [grown(x, cx, box.x1 - cx), grown(y, cy, box.y1 - cy)]),
  );
  return { ...outline, rings };
}

/** A shape's shadow as a cover: what of it cannot be seen through a hard one, a mix else. */
function shadowCover(shape: ShapeItem['shape'], shadow: VectorShadow, box: Box): Cover {
  const own = rgbOf(shadow.colorHex);
  const { alpha, groundHex, line } = shadow;
  const rgb = groundHex === undefined ? own : over(own, alpha, rgbOf(groundHex));
  if (shadow.fillAlpha === 0) {
    const { line: _line, ...edge } = shadow;
    const { rings } = shadowOutline(shape, { ...edge, blurPt: 0 });
    return rule(rings, (line?.widthPt ?? 0) / 2, rgb);
  }
  const outline = shadowOutline(shape, shadow);
  const isFlat = isSolidShadow(shadow) || (groundHex !== undefined && !(shadow.blurPt > 0));
  const paint = { rgb, alpha: groundHex === undefined ? alpha : 1, flat: isFlat };
  return {
    box,
    at: (x, y) => (isInside(outline, x, y) ? paint : undefined),
    ...(isFlat ? { rgb } : {}),
  };
}

/** A shape's shadow, its fill and its line, each a cover, cut to the box the shape is seen in. */
function shapeCovers(item: ShapeItem, box: Box): Array<Cover> {
  const { shape } = item;
  const out: Array<Cover> = shape.shadow ? [shadowCover(shape, shape.shadow, box)] : [];
  const outline = outlineOf(shape.paths, shape.transform);
  const field = shape.fillGradient && gradientField(shape, shape.fillGradient);
  if (field) {
    const alpha = shape.fillAlpha ?? 1;
    out.push({
      box,
      at: (x, y) => {
        if (!isInside(outline, x, y)) return undefined;
        const p = field(x, y);
        // Seen through a screen of dots, it is no flat colour.
        return { rgb: p.rgb, alpha: p.alpha * alpha, flat: p.alpha * alpha >= 1 };
      },
    });
  } else if (shape.fillColorHex !== undefined) {
    out.push(solid(box, outline, rgbOf(shape.fillColorHex), shape.fillAlpha ?? 1));
  }
  const { stroke } = shape;
  if (stroke) {
    const [a, b, c, d] = shape.transform;
    const scale = Math.sqrt(Math.abs(a * d - b * c)) || 1;
    out.push(rule(outline.rings, (stroke.widthPt * scale) / 2, rgbOf(stroke.colorHex)));
  }
  return item.clip ? out.map((c) => within(c, item.clip!)) : out;
}

/** A flat colour over an area. */
function solid(box: Box, outline: Outline, rgb: Rgb, alpha = 1): Cover {
  const paint = { rgb, alpha, flat: alpha >= 1 };
  return {
    box,
    at: (x, y) => (isInside(outline, x, y) ? paint : undefined),
    ...(paint.flat ? { rgb } : {}),
  };
}

/** Lines of one colour. Only one over two points wide counts for what it hides. */
function rule(rings: Outline['rings'], halfWidth: number, rgb: Rgb): Cover {
  const inner = boundsOf({ rings, evenOdd: false });
  const box = {
    x0: inner.x0 - halfWidth,
    y0: inner.y0 - halfWidth,
    x1: inner.x1 + halfWidth,
    y1: inner.y1 + halfWidth,
  };
  const paint: Paint = { rgb, alpha: 1, flat: true };
  const at: Cover['at'] = (x, y) =>
    halfWidth > 1 && rings.some((ring) => isNear(ring, x, y, halfWidth)) ? paint : undefined;
  return { box, at, rgb, rules: { rings, halfWidth } };
}

/** Whether a point is within `reach` of a line of points. */
function isNear(ring: ReadonlyArray<Point>, x: number, y: number, reach: number): boolean {
  for (let i = 0; i + 1 < ring.length; i++) {
    const [[x0, y0], [x1, y1]] = [ring[i]!, ring[i + 1]!];
    const [dx, dy] = [x1 - x0, y1 - y0];
    const length = dx * dx + dy * dy;
    const t = length > 0 ? Math.max(0, Math.min(1, ((x - x0) * dx + (y - y0) * dy) / length)) : 0;
    if (Math.hypot(x - x0 - t * dx, y - y0 - t * dy) <= reach) return true;
  }
  return false;
}

/** A cover seen only through a window. */
function within(cover: Cover, window: PageWindow): Cover {
  const w = clipBounds(window);
  const shows = (x: number, y: number): boolean => x >= w.x0 && x <= w.x1 && y >= w.y0 && y <= w.y1;
  const box = {
    x0: Math.max(cover.box.x0, w.x0),
    y0: Math.max(cover.box.y0, w.y0),
    x1: Math.min(cover.box.x1, w.x1),
    y1: Math.min(cover.box.y1, w.y1),
  };
  return { ...cover, box, at: (x, y) => (shows(x, y) ? cover.at(x, y) : undefined) };
}

const meet = (p: Box, q: Box): boolean => p.x0 < q.x1 && q.x0 < p.x1 && p.y0 < q.y1 && q.y0 < p.y1;

/** The box round an outline. */
export function boundsOf(outline: Outline): Box {
  const box = { x0: Infinity, y0: Infinity, x1: -Infinity, y1: -Infinity };
  for (const ring of outline.rings) {
    for (const [x, y] of ring) {
      box.x0 = Math.min(box.x0, x);
      box.y0 = Math.min(box.y0, y);
      box.x1 = Math.max(box.x1, x);
      box.y1 = Math.max(box.y1, y);
    }
  }
  return box;
}

/** Points spread over a box, at most `most` across and down, half a point apart at the least. */
function gridOf(box: Box, most: number): Array<Point> {
  const count = (length: number): number => Math.max(1, Math.min(most, Math.ceil(length / 0.5)));
  const [nx, ny] = [count(box.x1 - box.x0), count(box.y1 - box.y0)];
  const points: Array<Point> = [];
  for (let j = 0; j < ny; j++) {
    for (let i = 0; i < nx; i++) {
      points.push([
        box.x0 + ((i + 0.5) * (box.x1 - box.x0)) / nx,
        box.y0 + ((j + 0.5) * (box.y1 - box.y0)) / ny,
      ]);
    }
  }
  return points;
}

/** The middles of an outline's sides, for one too thin for any point of a grid to fall in. */
function edgesOf(outline: Outline): Array<Point> {
  const points = outline.rings.flatMap((ring) => pointsAlong(ring, 4));
  return points.length > 0 ? points : [[0, 0]];
}

/** Points along a line of points, `step` apart at the most, two hundred a side at the most. */
function pointsAlong(ring: ReadonlyArray<Point>, step: number): Array<Point> {
  const points: Array<Point> = [];
  for (let i = 0; i + 1 < ring.length; i++) {
    const [[x0, y0], [x1, y1]] = [ring[i]!, ring[i + 1]!];
    const n = Math.max(1, Math.min(200, Math.ceil(Math.hypot(x1 - x0, y1 - y0) / step)));
    for (let k = 0; k < n; k++) {
      const t = (k + 0.5) / n;
      points.push([x0 + (x1 - x0) * t, y0 + (y1 - y0) * t]);
    }
  }
  return points;
}
