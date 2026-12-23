import type { Place, PresetBox, PresetDrawing, PresetPen } from '@/core/drawingml/preset-pen';
import { FACE_ONLY, LINE_ONLY, clamp, mirrored } from '@/core/drawingml/preset-pen';

const inRadians = (angle: number): number => (angle * Math.PI) / 180;

/** How far in from its corner a rounded one is at 45°, as a share of its radius. */
const ROUND_BITE = 1 - Math.SQRT1_2;

/** Which guide finishes a corner, and whether it rounds it or cuts it off. */
type Finish = readonly [guide: 0 | 1, how: 'round' | 'cut'] | null;

/**
 * A rectangle whose corners are rounded or cut off, from the top left one the way
 * the clock goes. Its text keeps out of what is taken from them; `level` says
 * that it goes up as far as beside its first corner, whatever the second is.
 */
const corners =
  (
    otherwise: readonly [number, number],
    finishes: readonly [Finish, Finish, Finish, Finish],
    level?: true,
  ): PresetDrawing =>
  (box) => {
    const { w, h, ss } = box;
    const first = box.share('adj', otherwise[0]) * 100000;
    const sizes = [box.share('adj1', first), box.share('adj2', otherwise[1])].map(
      (v) => clamp(v, 0, 0.5) * ss,
    );
    const taken = finishes.map((finish) => (finish ? sizes[finish[0]]! : 0));
    const [tl, tr, br, bl] = taken as [number, number, number, number];
    const pen = box.pen();
    const turn = (i: number, from: Place, to: Place): void => {
      if (i === 0) pen.move(...from);
      else pen.line(from);
      const size = taken[i]!;
      if (size === 0) return;
      if (finishes[i]![1] === 'round') pen.arc(size, size, 180 + i * 90, 90);
      else pen.line(to);
    };
    turn(0, [0, tl], [tl, 0]);
    turn(1, [w - tr, 0], [w, tr]);
    turn(2, [w, h - br], [w - br, h]);
    turn(3, [bl, h], [0, h - bl]);
    const [a, b, c, d] = finishes.map(
      (finish, i) => taken[i]! * (finish?.[1] === 'round' ? ROUND_BITE : 0.5),
    ) as [number, number, number, number];
    return {
      paths: [pen.close().path()],
      text: {
        left: Math.max(a, d),
        top: level ? a : Math.max(a, b),
        right: w - Math.max(b, c),
        bottom: h - Math.max(c, d),
      },
    };
  };

/** A star's points and what its guides are where the file states none. */
interface Star {
  readonly points: number;
  readonly inner: number;
  /** How much wider and higher than the box the ellipse its points stand on is. */
  readonly wider?: number;
  readonly higher?: number;
  /** The angles, from level, of the inner corners its text reaches: across, up and down. */
  readonly text?: readonly [across: number, up: number, down: number];
}

/**
 * A star: its points on an ellipse, its inner corners halfway between them on a
 * smaller one. The middle of both stands as much lower as they are higher than
 * the box, so that the first point is at its top.
 */
const star =
  ({ points, inner, wider = 100000, higher = 100000, text = [45, 45, 45] }: Star): PresetDrawing =>
  (box) => {
    const { hc, vc } = box;
    const [rx, ry] = [hc * box.share('hf', wider), vc * box.share('vf', higher)];
    const cy = ry;
    const deep = 2 * clamp(box.share('adj', inner), 0, 0.5);
    const at = (far: number, angle: number): Place => [
      hc + far * rx * Math.cos(inRadians(angle)),
      cy + far * ry * Math.sin(inRadians(angle)),
    ];
    const places = Array.from({ length: 2 * points }, (_, i) =>
      at(i % 2 === 0 ? 1 : deep, -90 + (i * 180) / points),
    );
    const [across, up, down] = text;
    const [right, left] = [at(deep, across)[0], at(deep, 180 - across)[0]];
    return {
      paths: [box.polygon(places)],
      text: { left, top: at(deep, -up)[1], right, bottom: at(deep, down)[1] },
    };
  };

/** A bracket open to the right: its corners quarters of ellipses as wide as the box. */
const leftBracket: PresetDrawing = (box) => {
  const { w, h, ss } = box;
  const deep = ss * clamp(box.share('adj', 8333), 0, h / 2 / ss);
  const draw = (): PresetPen =>
    box.pen().move(w, h).arc(w, deep, 90, 90).line([0, deep]).arc(w, deep, 180, 90);
  const bite = deep * ROUND_BITE;
  return {
    paths: [draw().close().path(FACE_ONLY), draw().path(LINE_ONLY)],
    text: { left: w * ROUND_BITE, top: bite, right: w, bottom: h - bite },
  };
};

/** A brace open to the right, its tip at the box's left edge. */
const leftBrace: PresetDrawing = (box) => {
  const { w, h, ss, hc } = box;
  const at = clamp(box.share('adj2', 50000), 0, 1);
  const deep = ss * clamp(box.share('adj1', 8333), 0, ((Math.min(at, 1 - at) / 2) * h) / ss);
  const tip = h * at;
  const draw = (): PresetPen =>
    box
      .pen()
      .move(w, h)
      .arc(hc, deep, 90, 90)
      .line([hc, tip + deep])
      .arc(hc, deep, 0, -90)
      .arc(hc, deep, 90, -90)
      .line([hc, deep])
      .arc(hc, deep, 180, 90);
  const bite = deep * ROUND_BITE;
  return {
    paths: [draw().close().path(FACE_ONLY), draw().path(LINE_ONLY)],
    text: { left: w - hc * Math.SQRT1_2, top: bite, right: w, bottom: h - bite },
  };
};

/** A bracket or a brace at each side, and the face between them, which has no line. */
const pair =
  (
    sizeOf: (box: PresetBox) => number,
    left: (pen: PresetPen, box: PresetBox, r: number) => PresetPen,
    right: (pen: PresetPen, box: PresetBox, r: number) => PresetPen,
    textOf: (r: number) => readonly [across: number, top: number, foot: number],
  ): PresetDrawing =>
  (box) => {
    const { w, h } = box;
    const r = sizeOf(box);
    const [across, top, foot] = textOf(r);
    const whole = right(left(box.pen().move(2 * r, h), box, r).line([w - 2 * r, 0]), box, r);
    return {
      paths: [
        whole.close().path(FACE_ONLY),
        right(left(box.pen().move(2 * r, h), box, r).move(w - 2 * r, 0), box, r).path(LINE_ONLY),
      ],
      text: { left: across, top, right: w - across, bottom: h - foot },
    };
  };

const bracketPair = pair(
  (box) => (box.ss * clamp(box.share('adj', 16667), 0, 0.5)) / 2,
  (pen, _box, half) =>
    pen
      .arc(2 * half, 2 * half, 90, 90)
      .line([0, 2 * half])
      .arc(2 * half, 2 * half, 180, 90),
  (pen, { w, h }, half) =>
    pen
      .arc(2 * half, 2 * half, 270, 90)
      .line([w, h - 2 * half])
      .arc(2 * half, 2 * half, 0, 90),
  (half) => [2 * half * ROUND_BITE, 2 * half * ROUND_BITE, 2 * half * ROUND_BITE],
);

const bracePair = pair(
  (box) => box.ss * clamp(box.share('adj', 8333), 0, 0.25),
  (pen, { vc }, r) =>
    pen
      .arc(r, r, 90, 90)
      .line([r, vc + r])
      .arc(r, r, 0, -90)
      .arc(r, r, 90, -90)
      .line([r, r])
      .arc(r, r, 180, 90),
  (pen, { w, h, vc }, r) =>
    pen
      .arc(r, r, 270, 90)
      .line([w - r, vc - r])
      .arc(r, r, 180, -90)
      .arc(r, r, 270, -90)
      .line([w - r, h - r])
      .arc(r, r, 0, 90),
  // Its words begin as far down as they stand in, and end nearer to its foot.
  (r) => [r + r * ROUND_BITE, r + r * ROUND_BITE, r * ROUND_BITE],
);

/**
 * A hexagon, its slants pinned to half the width and its upper and lower corners
 * where the sides of a regular one of its breadth would end.
 */
const hexagon: PresetDrawing = (box) => {
  const { w, ss, vc } = box;
  const most = w / 2 / ss;
  const a = clamp(box.share('adj', 25000), 0, most);
  const half = vc * box.share('vf', 115470) * Math.sin(inRadians(60));
  const x = ss * a;
  // The text's sides go in with the slants, faster once these are past their half.
  const by = a > most / 2 ? 1 + (6 * a) / most : 2 + (4 * a) / most;
  const text = box.inset(by / 24, by / 24, by / 24, by / 24);
  return {
    paths: [
      box.polygon([
        [0, vc],
        [x, vc - half],
        [w - x, vc - half],
        [w, vc],
        [w - x, vc + half],
        [x, vc + half],
      ]),
    ],
    text,
  };
};

/** §20.1.10.55 — the rectangles with finished corners, the stars, the brackets and the braces. */
export const OUTLINES: Readonly<Record<string, PresetDrawing>> = {
  round1Rect: corners([16667, 0], [null, [0, 'round'], null, null], true),
  round2SameRect: corners(
    [16667, 0],
    [
      [0, 'round'],
      [0, 'round'],
      [1, 'round'],
      [1, 'round'],
    ],
  ),
  round2DiagRect: corners(
    [16667, 0],
    [
      [0, 'round'],
      [1, 'round'],
      [0, 'round'],
      [1, 'round'],
    ],
  ),
  snip1Rect: corners([16667, 0], [null, [0, 'cut'], null, null]),
  snip2SameRect: corners(
    [16667, 0],
    [
      [0, 'cut'],
      [0, 'cut'],
      [1, 'cut'],
      [1, 'cut'],
    ],
  ),
  snip2DiagRect: corners(
    [0, 16667],
    [
      [0, 'cut'],
      [1, 'cut'],
      [0, 'cut'],
      [1, 'cut'],
    ],
  ),
  snipRoundRect: corners([16667, 16667], [[0, 'round'], [1, 'cut'], null, null], true),
  star4: star({ points: 4, inner: 12500 }),
  star5: star({ points: 5, inner: 19098, wider: 105146, higher: 110557, text: [18, 54, 90] }),
  star6: star({ points: 6, inner: 28868, wider: 115470, text: [0, 60, 60] }),
  star7: star({
    points: 7,
    inner: 34601,
    wider: 102572,
    higher: 105210,
    text: [270 / 7, 450 / 7, 270 / 7],
  }),
  star8: star({ points: 8, inner: 37500, text: [22.5, 67.5, 67.5] }),
  star10: star({ points: 10, inner: 42533, wider: 105146, text: [36, 36, 36] }),
  star12: star({ points: 12, inner: 37500 }),
  star16: star({ points: 16, inner: 37500 }),
  star24: star({ points: 24, inner: 37500 }),
  star32: star({ points: 32, inner: 37500 }),
  hexagon,
  leftBracket,
  rightBracket: mirrored(leftBracket),
  leftBrace,
  rightBrace: mirrored(leftBrace),
  bracketPair,
  bracePair,
};
