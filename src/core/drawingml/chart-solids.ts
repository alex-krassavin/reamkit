// What stands in a 3-D chart's box, whichever way that is seen: bars, slabs of areas and
// ribbons of lines, as faces of the box's own measure (each way from 0 to 1), the furthest
// first. How bright each is was read off Excel for Mac 16.118's print of our probe ch18.

import { sinesOf } from './chart-box';
import type { ChartView3D } from '@/core/document-model';

import type { BoxShape, SeenBox } from './chart-box';

/** A place in a box: across it, up it, and into it from its front. */
export type BoxPoint = readonly [x: number, y: number, z: number];
type Span = readonly [from: number, to: number];

/** A piece of a solid's surface that is seen. */
export interface SolidFace {
  readonly points: ReadonlyArray<BoxPoint>;
  /** Its share of the solid's own brightness. */
  readonly share: number;
  /** One of the strips a round side is cut into, which has no rule of its own. */
  readonly strip?: true;
}

/** How a box is seen, for what stands in it. */
export interface SolidSight {
  readonly view: ChartView3D;
  readonly eye: SeenBox['eye'];
  readonly shape: BoxShape;
}

/** A bar: the block it stands in, and how much of that is as wide as it is at its two ends. */
export interface SolidBar {
  readonly x: Span;
  readonly y: Span;
  readonly z: Span;
  /** Whether it lies along x. */
  readonly lying: boolean;
  readonly round: boolean;
  /** Its width at its lower or left end and at the other, of the block's. */
  readonly ends: readonly [number, number];
}

/** How bright a face is by the way it is turned, of its front; at right angles the left one is darker. */
export const FACES = { front: 1, side: 0.637, top: 0.755, beneath: 0.43, squareLeft: 0.4 } as const;
/** …and how much more light a front catches that leans back, for each part of its way up. */
const LEANING_LIGHT = 0.45;
/** Round bars: the brightest across what is seen of one, where that is, and how it falls to either side. */
const ROUND = {
  upright: { peak: 1.06, at: 0.5, falls: 1.6 },
  lying: { peak: 1.12, at: 0.65, falls: 1.09 },
} as const;
const CONE_LIGHT = 2.44;
/** How many strips a round side has. */
const STRIPS = 32;
/**
 * The top of an area or a ribbon falls away from the light as it slopes: the least it has,
 * what the light adds, and the slope, falling to the side the view shows, that it falls on squarely.
 */
const SLOPE = { least: 0.465, lit: 0.368, squarely: (38 * Math.PI) / 180 } as const;
const UNDERSIDE = 0.4;
/** A front or a back that is turned from the light. */
const TURNED_AWAY = 0.4;

/**
 * Where the light comes from in a box that is turned: over the end of the categories or their
 * beginning, and on to the fronts of its bodies or their backs. A box turned by just 90, 180
 * or 270 degrees is lit as before it passes them (our probe ch21); at right angles it shows
 * its fronts however it is turned.
 */
function lightOn(view: ChartView3D): { readonly end: boolean; readonly front: boolean } {
  const { sinY, cosY } = sinesOf(view);
  return { end: sinY > -1e-5, front: view.rightAngles === true || cosY > -1e-5 };
}

/** How bright the front of a body is, or its back. */
const frontLight = (view: ChartView3D, side: 'front' | 'back'): number =>
  lightOn(view).front === (side === 'front') ? FACES.front : TURNED_AWAY;

const middleOf = ([from, to]: Span): number => (from + to) / 2;
/** How far off a span is that the eye looks at from outside it. */
const distanceTo = ([from, to]: Span, eye: number): number => Math.max(from - eye, eye - to, 0);

/**
 * Bars that stand clear of each other, from the furthest to the nearest: by the row they
 * stand in, then across the way the categories run, then along the bars themselves.
 */
export function barsBackToFront<T extends Pick<SolidBar, 'x' | 'y' | 'z' | 'lying'>>(
  bars: ReadonlyArray<T>,
  [eyeX, eyeY, eyeZ]: SeenBox['eye'],
): Array<T> {
  const away = ({ x, y, z, lying }: T): readonly [number, number, number] => {
    const [across, along] = [distanceTo(x, eyeX), distanceTo(y, eyeY)];
    return [distanceTo(z, eyeZ), ...(lying ? [along, across] : [across, along])] as [
      number,
      number,
      number,
    ];
  };
  return bars
    .map((bar) => ({ bar, away: away(bar) }))
    .sort((a, b) => b.away[0] - a.away[0] || b.away[1] - a.away[1] || b.away[2] - a.away[2])
    .map(({ bar }) => bar);
}

/** The faces of a bar that are seen, which hide none of each other. */
export function facesOfBar(bar: SolidBar, sight: SolidSight): Array<SolidFace> {
  const { x, y, z, lying, ends, round } = bar;
  const [halfX, halfY, halfZ] = [x, y, z].map(([from, to]) => (to - from) / 2) as [
    number,
    number,
    number,
  ];
  const middle: BoxPoint = [middleOf(x), middleOf(y), middleOf(z)];
  const isSeen = seenFrom(sight.eye, middle);
  // A place at one end, as far across and behind as a share of its halves there.
  const at = (end: 0 | 1, across: number, behind: number): BoxPoint => {
    const wide = ends[end];
    const deep = middle[2] + behind * halfZ * wide;
    return lying
      ? [x[end], middle[1] + across * halfY * wide, deep]
      : [middle[0] + across * halfX * wide, y[end], deep];
  };
  const { height, depth } = sight.shape;
  const length = lying ? x[1] - x[0] : (y[1] - y[0]) * height;
  // How far its front leans back, as the tangent of that angle: that of one that lies none.
  const lean = lying || length <= 0 ? 0 : ((ends[0] - ends[1]) * halfZ * depth) / length;
  const left = sight.view.rightAngles ? FACES.squareLeft : FACES.side;
  const caps = lying ? ([left, FACES.side] as const) : ([FACES.beneath, FACES.top] as const);
  const faces: Array<SolidFace> = [];
  const add = (points: ReadonlyArray<BoxPoint>, share: number, strip = false): void => {
    if (isSeen(points)) faces.push({ points, share, ...(strip ? { strip } : {}) });
  };
  if (round) pushRound(add, at, { lying, wider: ends[1] > ends[0] ? 1 : 0, lean, sight, middle });
  else {
    const side = (a: Span, b: Span): Array<BoxPoint> => [
      at(0, ...a),
      at(0, ...b),
      at(1, ...b),
      at(1, ...a),
    ];
    const leaning = LEANING_LIGHT * lean;
    add(side([-1, -1], [1, -1]), frontLight(sight.view, 'front') + leaning);
    add(side([1, 1], [-1, 1]), frontLight(sight.view, 'back') + leaning);
    add(side([-1, 1], [-1, -1]), lying ? FACES.beneath : left);
    add(side([1, -1], [1, 1]), lying ? FACES.top : FACES.side);
  }
  for (const end of [0, 1] as const) {
    if (ends[end] <= 0) continue;
    const around = round
      ? Array.from({ length: STRIPS }, (_, i) => (2 * Math.PI * i) / STRIPS).map((angle) =>
          at(end, Math.cos(angle), Math.sin(angle)),
        )
      : [at(end, -1, -1), at(end, 1, -1), at(end, 1, 1), at(end, -1, 1)];
    add(around, caps[end]);
  }
  return faces;
}

/** The side of a cylinder or a cone in strips, each as bright as its place across what is seen has it. */
function pushRound(
  add: (points: ReadonlyArray<BoxPoint>, share: number, strip: boolean) => void,
  at: (end: 0 | 1, across: number, behind: number) => BoxPoint,
  {
    lying,
    wider,
    lean,
    sight,
    middle,
  }: {
    readonly lying: boolean;
    /** The end that is no narrower than the other. */
    readonly wider: 0 | 1;
    readonly lean: number;
    readonly sight: SolidSight;
    readonly middle: BoxPoint;
  },
): void {
  // Of the plane the bar stands square to, how far what is seen of it reaches to either side.
  const { eye, shape } = sight;
  const toEye = [
    (lying ? eye[1] - middle[1] : eye[0] - middle[0]) * (lying ? shape.height : 1),
    (eye[2] - middle[2]) * shape.depth,
  ] as const;
  const away = Math.hypot(...toEye) || 1;
  const [acrossX, acrossZ] = [-toEye[1] / away, toEye[0] / away];
  const [wideX, wideZ] = [1, 0].map((share) => {
    const [from, to] = [at(wider, 0, 0), at(wider, share, 1 - share)];
    return Math.hypot(
      to[0] - from[0],
      (to[1] - from[1]) * shape.height,
      (to[2] - from[2]) * shape.depth,
    );
  }) as [number, number];
  const reach = Math.hypot(wideX * acrossX, wideZ * acrossZ) || 1;
  const { peak, at: middleOfLight, falls } = lying ? ROUND.lying : ROUND.upright;
  const least = peak - falls * Math.max(middleOfLight, 1 - middleOfLight) ** 2;
  for (let i = 0; i < STRIPS; i++) {
    const [from, to, mid] = [i, i + 1, i + 0.5].map((n) => {
      const angle = (2 * Math.PI * n) / STRIPS;
      return [Math.cos(angle), Math.sin(angle)] as const;
    }) as [Span, Span, Span];
    const offset = mid[0] * wideX * acrossX + mid[1] * wideZ * acrossZ;
    const across = (1 + offset / reach) / 2;
    const light = peak - falls * (across - middleOfLight) ** 2;
    const share = Math.max(0, least + (light - least) * (1 + CONE_LIGHT * lean));
    add([at(0, ...from), at(0, ...to), at(1, ...to), at(1, ...from)], share, true);
  }
}

/** Whether a face of a solid without a dent round `middle` has its outer side to the eye. */
function seenFrom(
  eye: SeenBox['eye'],
  middle: BoxPoint,
): (points: ReadonlyArray<BoxPoint>) => boolean {
  return (points) => {
    const normal = normalOf(points);
    const [first] = points;
    if (!first) return false;
    const beyond = (to: BoxPoint): number =>
      normal[0] * (to[0] - first[0]) +
      normal[1] * (to[1] - first[1]) +
      normal[2] * (to[2] - first[2]);
    return beyond(eye) * beyond(middle) < 0;
  };
}

/** A face's normal, as long as twice the face is large. */
function normalOf(points: ReadonlyArray<BoxPoint>): BoxPoint {
  let [nx, ny, nz] = [0, 0, 0];
  points.forEach(([x0, y0, z0], i) => {
    const [x1, y1, z1] = points[(i + 1) % points.length]!;
    nx += (y0 - y1) * (z0 + z1);
    ny += (z0 - z1) * (x0 + x1);
    nz += (x0 - x1) * (y0 + y1);
  });
  return [nx, ny, nz];
}

/** One series of an area at a category: how high it reaches there, and from where. */
export interface AreaPlace {
  readonly x: number;
  readonly top: number;
  readonly base: number;
}

/** A run of a series between two gaps, as a slab or a ribbon stands in the box. */
export interface Layer<T> {
  readonly of: T;
  readonly run: ReadonlyArray<AreaPlace>;
  readonly z: Span;
}

/**
 * The faces of areas in one row of a box, the furthest first: what is seen of their upper
 * and lower sides and their ends, by how far off each stands, then the sides they turn to
 * the eye, which lie in one plane.
 */
export function facesOfSlabs<T>(
  layers: ReadonlyArray<Layer<T>>,
  sight: SolidSight,
): Array<SolidFace & { readonly of: T }> {
  const [eyeX, eyeY, eyeZ] = sight.eye;
  const behind: Array<{ face: SolidFace; of: T; away: readonly [number, number] }> = [];
  const fronts: Array<SolidFace & { readonly of: T }> = [];
  for (const { of, run, z } of layers) {
    const places = crossedOver(run);
    const add = (points: ReadonlyArray<BoxPoint>, share: number, x: Span): void => {
      const up = middleOf([
        Math.min(...points.map((p) => p[1])),
        Math.max(...points.map((p) => p[1])),
      ]);
      behind.push({
        face: { points, share },
        of,
        away: [distanceTo(x, eyeX), Math.abs(up - eyeY)],
      });
    };
    for (let i = 1; i < places.length; i++) {
      const [a, b] = [places[i - 1]!, places[i]!];
      const isUp = a.top + b.top >= a.base + b.base;
      for (const side of ['top', 'base'] as const) {
        const strip = stripOf([a.x, a[side]], [b.x, b[side]], z);
        const isUpper = (side === 'top') === isUp;
        if (isAbove(sight.eye, strip) !== isUpper) continue;
        add(strip, isUpper ? topLight(strip, sight) : FACES.beneath, [a.x, b.x]);
      }
    }
    const [first, last] = [places[0], places.at(-1)];
    const square = sight.view.rightAngles;
    if (first && eyeX < first.x) {
      add(endOf(first, z), square ? FACES.squareLeft : FACES.side, [first.x, first.x]);
    }
    if (last && eyeX > last.x) add(endOf(last, z), FACES.side, [last.x, last.x]);
    const near = eyeZ < z[0] ? z[0] : eyeZ > z[1] ? z[1] : undefined;
    if (near === undefined || places.length < 2) continue;
    const points = [
      ...places.map(({ x, top }): BoxPoint => [x, top, near]),
      ...[...places].reverse().map(({ x, base }): BoxPoint => [x, base, near]),
    ];
    fronts.push({ points, share: frontLight(sight.view, near === z[0] ? 'front' : 'back'), of });
  }
  return [
    ...behind
      .sort((a, b) => b.away[0] - a.away[0] || b.away[1] - a.away[1])
      .map(({ face, of }) => ({ ...face, of })),
    ...fronts,
  ];
}

/** The faces of a line that is a ribbon as wide as `z`: each piece of it from above or beneath, the furthest first. */
export function facesOfRibbon(
  run: ReadonlyArray<readonly [x: number, y: number]>,
  z: Span,
  sight: SolidSight,
): Array<SolidFace> {
  return run
    .slice(1)
    .map((to, i) => ({ from: run[i]!, to }))
    .sort(
      (a, b) =>
        distanceTo([b.from[0], b.to[0]], sight.eye[0]) -
        distanceTo([a.from[0], a.to[0]], sight.eye[0]),
    )
    .map(({ from, to }) => {
      const points = stripOf(from, to, z);
      return { points, share: isAbove(sight.eye, points) ? topLight(points, sight) : UNDERSIDE };
    });
}

const stripOf = (
  a: readonly [number, number],
  b: readonly [number, number],
  [near, far]: Span,
): Array<BoxPoint> => [
  [...a, near],
  [...b, near],
  [...b, far],
  [...a, far],
];

const endOf = ({ x, top, base }: AreaPlace, [near, far]: Span): Array<BoxPoint> => [
  [x, base, near],
  [x, base, far],
  [x, top, far],
  [x, top, near],
];

/** Whether the eye is over a strip that runs across the box. */
function isAbove(eye: SeenBox['eye'], [a, b]: ReadonlyArray<BoxPoint>): boolean {
  const [[x0, y0], [x1, y1]] = [a!, b!];
  return (eye[1] - y0) * (x1 - x0) > (y1 - y0) * (eye[0] - x0);
}

function topLight([a, b]: ReadonlyArray<BoxPoint>, { view, shape }: SolidSight): number {
  const falls = Math.atan2((a![1] - b![1]) * shape.height, b![0] - a![0]);
  const { end } = lightOn(view);
  // At right angles the light stays where it is, and what is turned from it is as dark as a bar's left side.
  if (view.rightAngles && !end && falls < 0) return FACES.squareLeft;
  const toTheLight = end || view.rightAngles ? falls : -falls;
  return SLOPE.least + SLOPE.lit * Math.max(0, Math.cos(toTheLight - SLOPE.squarely));
}

/** A run with a place more wherever its top passes through its base, so that no piece of it is twisted. */
function crossedOver(run: ReadonlyArray<AreaPlace>): Array<AreaPlace> {
  return run.flatMap((place, i) => {
    const before = run[i - 1];
    if (!before) return [place];
    const [was, is] = [before.top - before.base, place.top - place.base];
    if (was * is >= 0) return [place];
    const share = was / (was - is);
    const between = (from: number, to: number): number => from + (to - from) * share;
    const level = between(before.base, place.base);
    return [{ x: between(before.x, place.x), top: level, base: level }, place];
  });
}
