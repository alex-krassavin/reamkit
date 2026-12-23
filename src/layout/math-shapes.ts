// The signs of a formula that are drawn, not set: brackets, roots, big operators,
// accents, and the characters that stretch over a text or under it. Their sizes
// are those Word for Mac prints them in, in Cambria Math of 24pt (probes fml1 and
// fml2), as parts of the em; the shapes are ours.

import type { MathDrawItem, MeasureMath } from '@/layout/math-layout';
import type { PathSegment } from '@/core/vector';

/** The height of the axis of a formula: of a fraction's rule, a minus, a bracket's middle. */
export const AXIS = 0.287;
/** The thickness of a fraction's rule, a root's, a bar's. */
export const RULE = 0.06;

/** A sign as it stands on the baseline: what it draws, and the room it takes. */
export interface MathSign {
  readonly width: number;
  readonly ascent: number;
  readonly descent: number;
  readonly items: ReadonlyArray<MathDrawItem>;
}

// The brackets drawn as paths, by the shape they share; Unicode has an angle
// bracket thrice (U+27E8, and U+2329 and U+3008 of the East Asian sets) and a
// norm's double bar twice.
const PARENS = '()';
const SQUARES = '[]';
const FLOORS = '\u230a\u230b';
const CEILINGS = '\u2308\u2309';
const WHITE_SQUARES = '\u27e6\u27e7';
const BRACES = '{}';
const ANGLES = '\u27e8\u27e9\u2329\u232a\u3008\u3009';
const DOUBLE_ANGLES = '\u27ea\u27eb\u300a\u300b';
const BARS = '|\u2223\u2502';
const DOUBLE_BARS = '\u2016\u2225';
/** The angle brackets Word sets as large as their text whatever they hold. */
const UNGROWN = '\u2329\u232a\u3008\u3009\u300a\u300b';

/** Whether a character is a bar, which between the parts of a bracket grows with it. */
export const isBar = (chr: string): boolean => BARS.includes(chr) || DOUBLE_BARS.includes(chr);

/** The heights a bracket has before it is put together to any height. */
const BRACKET_HEIGHTS = [0.925, 1.21, 1.645];

/**
 * How tall a bracket is about a text, in points: TeX's rule, nine tenths of what the
 * text reaches over the axis and under it, twice the larger of the two, or all of it but
 * half an em. Brackets about brackets are a size larger, though nothing in them asks.
 *
 * @param ascent  How far the text rises over the baseline.
 * @param descent How far it falls under it.
 * @param size    The em, in points.
 * @param nested  Whether the text is itself in brackets.
 */
export function bracketHeight(
  ascent: number,
  descent: number,
  size: number,
  nested = false,
): number {
  const reach = 2 * Math.max(ascent / size - AXIS, descent / size + AXIS);
  const least = Math.max(0.901 * reach, reach - 0.5);
  const [small, second, third] = BRACKET_HEIGHTS as [number, number, number];
  // Each of the three serves a text that asks for a twelfth more than it has.
  const serves = (height: number): boolean => least <= 1.084 * height;
  if (serves(small) && !nested) return small * size;
  return (serves(second) ? second : serves(third) ? third : least) * size;
}

/**
 * A bracket or a bar about a text: a path, or, for one no path here is the shape of,
 * its own glyph, as large as its text.
 *
 * @param chr     The character; empty for none.
 * @param height  The height the brackets of the text have (see {@link bracketHeight}).
 * @param size    The em, in points.
 * @param measure What a text is wide.
 */
export function bracketSign(
  chr: string,
  height: number,
  size: number,
  measure: MeasureMath,
): MathSign {
  if (chr === '') return { width: 0, ascent: 0, descent: 0, items: [] };
  // An angle bracket is a seventh taller than the others about the same text.
  const angle = ANGLES.includes(chr) || DOUBLE_ANGLES.includes(chr);
  const small = BRACKET_HEIGHTS[0]! * size;
  // Past 4.2 em it grows no further.
  const grownAngle = Math.max(height, Math.min(1.15 * height, 4.2 * size));
  const full = UNGROWN.includes(chr) ? small : height > small && angle ? grownAngle : height;
  const mid = AXIS * size;
  const [top, bot] = [mid + full / 2, mid - full / 2];
  const stroke = Math.max(0.07 * size, 0.7);
  const grown = Math.max(0, full / size - 0.925);
  // The second of each pair is the first turned about: ]a, b[ is drawn as written.
  const opens = (pair: string): boolean => pair.indexOf(chr) % 2 === 0;
  /** A sign drawn as wide as it is, with its room before it and after it. */
  const sign = (
    open: boolean,
    ink: number,
    [outside, inside]: readonly [number, number],
    items: (x: (at: number) => number) => ReadonlyArray<MathDrawItem>,
  ): MathSign => {
    const width = (outside + ink + inside) * size;
    // `at` runs from the bracket's back, 0, to its open side, 1.
    const x = (at: number): number =>
      open ? (outside + at * ink) * size : width - (outside + at * ink) * size;
    return { width, ascent: top, descent: -bot, items: items(x) };
  };
  const path = (segments: ReadonlyArray<PathSegment>): ReadonlyArray<MathDrawItem> => [
    { kind: 'path', segments, strokeWidthPt: stroke },
  ];
  const [high, low] = [top - stroke / 2, bot + stroke / 2];
  const upright = (x: number): ReadonlyArray<PathSegment> => [
    { op: 'move', x, y: top },
    { op: 'line', x, y: bot },
  ];

  if (PARENS.includes(chr)) {
    const ink = Math.min(0.305 + 0.09 * grown, 0.63);
    // A crescent: two curves, at its tips half a stroke apart.
    const bend = 0.32 * (top - bot);
    const tip = stroke / 2;
    return sign(opens(PARENS), ink, [0.09, 0.02], (x) => {
      const back = -1 / 3;
      const front = back + (stroke * 1.7) / (ink * size);
      return [
        {
          kind: 'path',
          fill: true,
          segments: [
            { op: 'move', x: x(1), y: top },
            {
              op: 'cubic',
              x1: x(back),
              y1: top - bend,
              x2: x(back),
              y2: bot + bend,
              x: x(1),
              y: bot,
            },
            { op: 'line', x: x(1), y: bot + tip },
            {
              op: 'cubic',
              x1: x(front),
              y1: bot + tip + bend,
              x2: x(front),
              y2: top - tip - bend,
              x: x(1),
              y: top - tip,
            },
            { op: 'close' },
          ],
        },
      ];
    });
  }
  for (const pair of [SQUARES, FLOORS, CEILINGS, WHITE_SQUARES]) {
    if (!pair.includes(chr)) continue;
    const white = pair === WHITE_SQUARES;
    const ink = (white ? 0.31 : 0.22) + 0.015 * grown;
    const half = stroke / 2 / (ink * size);
    return sign(opens(pair), ink, white ? [0.11, 0.02] : [0.11, 0.02], (x) => [
      // A floor has no arm above, a ceiling none below.
      ...path([
        ...(pair === FLOORS
          ? [{ op: 'move' as const, x: x(half), y: top }]
          : [
              { op: 'move' as const, x: x(1), y: high },
              { op: 'line' as const, x: x(half), y: high },
            ]),
        { op: 'line', x: x(half), y: pair === CEILINGS ? bot : low },
        ...(pair === CEILINGS ? [] : [{ op: 'line' as const, x: x(1), y: low }]),
      ]),
      ...(white ? path(upright(x(0.5))) : []),
    ]);
  }
  if (BRACES.includes(chr)) {
    const ink = Math.min(0.315 + 0.07 * grown, 0.585);
    const stem = 0.5;
    // Two stems, each bent out at its end and in to the tip in the middle.
    const bend = Math.min(0.55 * size, (top - mid) / 2);
    return sign(opens(BRACES), ink, [0.045, 0.027], (x) =>
      path([
        { op: 'move', x: x(1), y: high },
        { op: 'cubic', x1: x(stem), y1: high, x2: x(stem), y2: high, x: x(stem), y: high - bend },
        { op: 'line', x: x(stem), y: mid + bend },
        { op: 'cubic', x1: x(stem), y1: mid, x2: x(stem), y2: mid, x: x(0), y: mid },
        { op: 'cubic', x1: x(stem), y1: mid, x2: x(stem), y2: mid, x: x(stem), y: mid - bend },
        { op: 'line', x: x(stem), y: low + bend },
        { op: 'cubic', x1: x(stem), y1: low, x2: x(stem), y2: low, x: x(1), y: low },
      ]),
    );
  }
  for (const pair of [ANGLES, DOUBLE_ANGLES]) {
    if (!pair.includes(chr)) continue;
    const step = pair === DOUBLE_ANGLES ? 0.16 : 0;
    const one = Math.min(0.245 + 0.03 * grown, 0.335);
    const ink = one + step;
    const arrow = (x: (at: number) => number, from: number): ReadonlyArray<PathSegment> => [
      { op: 'move', x: x(from + one / ink), y: top },
      { op: 'line', x: x(from), y: mid },
      { op: 'line', x: x(from + one / ink), y: bot },
    ];
    return sign(opens(pair), ink, [0.06, 0.055], (x) =>
      path([...arrow(x, 0), ...(step > 0 ? arrow(x, step / ink) : [])]),
    );
  }
  if (DOUBLE_BARS.includes(chr))
    return sign(true, 0.29, [0.12, 0.12], (x) => path([...upright(x(0.13)), ...upright(x(0.87))]));
  if (BARS.includes(chr)) return sign(true, 0.076, [0.12, 0.12], (x) => path(upright(x(0.5))));
  return {
    width: measure(chr, size, 'regular'),
    ascent: 0.7 * size,
    descent: 0.18 * size,
    items: [{ kind: 'glyph', x: 0, y: 0, text: chr, variant: 'regular', sizePt: size }],
  };
}

/** The heights the sign of a root has before it is as tall as what it holds asks. */
const ROOT_HEIGHTS = [0.96, 1.245, 2.23, 3.335];

/**
 * The sign of a root and the rule over what it holds, from the sign's left edge.
 *
 * @param inside What stands under the rule: its width, ascent and descent.
 * @param size   The em, in points.
 */
export function rootSign(
  inside: { readonly width: number; readonly ascent: number; readonly descent: number },
  size: number,
): MathSign & { readonly insideX: number; readonly height: number } {
  const rule = RULE * size;
  const least = 0.08 * size;
  // A letter without an ascender has the rule where one with an ascender has.
  const ascent = Math.max(inside.ascent, 0.61 * size);
  const text = ascent + inside.descent;
  const need = text + least + rule;
  const height = (ROOT_HEIGHTS.find((h) => h * size >= need) ?? need / size) * size;
  // What the sign is too tall by goes half above the text and half below it.
  const top = ascent + (height - rule - text + least) / 2 + rule;
  const bottom = top - height;
  const insideX = 0.657 * size;
  const tick = bottom + Math.min(0.5 * height, 0.62 * size);
  const y = top - rule / 2;
  return {
    width: insideX + inside.width,
    insideX,
    height,
    ascent: top,
    descent: -bottom,
    items: [
      {
        kind: 'path',
        strokeWidthPt: Math.max(rule, 0.6),
        segments: [
          { op: 'move', x: 0.04 * size, y: tick - 0.05 * size },
          { op: 'line', x: 0.15 * size, y: tick },
          { op: 'line', x: 0.34 * size, y: bottom + 0.08 * size },
          { op: 'line', x: insideX - 0.02 * size, y },
          { op: 'line', x: insideX + inside.width, y },
        ],
      },
    ],
  };
}

/** The integral signs: how many each has, and whether a ring goes round them. */
const INTEGRALS: ReadonlyMap<string, readonly [count: number, ring: boolean]> = new Map([
  ['\u222b', [1, false]],
  ['\u222c', [2, false]],
  ['\u222d', [3, false]],
  ['\u222e', [1, true]],
  ['\u222f', [2, true]],
  ['\u2230', [3, true]],
]);

/** An operator with limits, and how it holds them. */
export interface BigOperator extends MathSign {
  /** How much further left the limit at its foot stands: an integral leans. */
  readonly lean: number;
  /** Whether it is an integral, whose limits stand by its ends in a line of text too. */
  readonly integral: boolean;
}

/**
 * A big operator: a sum, a product and the integrals are drawn, any other is its own
 * glyph.
 *
 * @param op      The character.
 * @param size    The em, in points.
 * @param large   Whether it has the size of a formula on a line of its own.
 * @param measure What a text is wide.
 */
export function bigOperator(
  op: string,
  size: number,
  large: boolean,
  measure: MeasureMath,
): BigOperator {
  const of = (
    { width, top, foot }: { readonly width: number; readonly top: number; readonly foot: number },
    items: ReadonlyArray<MathDrawItem>,
    lean?: number,
  ): BigOperator => ({
    width: width * size,
    ascent: top * size,
    descent: -foot * size,
    items,
    lean: (lean ?? 0) * size,
    integral: lean !== undefined,
  });
  const integral = INTEGRALS.get(op);
  if (integral) {
    const [count, ring] = integral;
    const box = large ? { top: 1.357, foot: -0.793 } : { top: 0.823, foot: -0.257 };
    const [ink, one, step] = large ? [0.645, 0.807, 0.46] : [0.47, 0.586, 0.337];
    const width = one + (count - 1) * step;
    const items: Array<MathDrawItem> = Array.from({ length: count }, (_, k) =>
      integralPath(
        (0.05 + k * step) * size,
        box.foot * size,
        ink * size,
        (box.top - box.foot) * size,
      ),
    );
    if (ring) {
      const [x, y] = [((width - 0.02) / 2) * size, ((box.top + box.foot) / 2) * size];
      const r = 0.17 * (large ? 1.6 : 1) * size;
      items.push(ringPath(x, y, r + ((count - 1) * step * size) / 2, r, 0.05 * size));
    }
    return of({ width, ...box }, items, large ? 0.369 : 0.2);
  }
  if (op === '\u2211' || op === '\u220f') {
    const sum = op === '\u2211';
    const box = large ? { top: 1.237, foot: -0.673 } : { top: 0.738, foot: -0.172 };
    const [ink, width] = sum
      ? large
        ? [1.225, 1.326]
        : [0.63, 0.708]
      : large
        ? [1.4, 1.57]
        : [0.725, 0.812];
    const thin = (large ? 0.07 : 0.055) * size;
    const thick = (large ? 0.14 : 0.09) * size;
    const [l, r] = [(sum ? 0.015 : 0.045) * size, 0];
    const [x0, x1] = [l + r, l + ink * size];
    const [y0, y1] = [box.foot * size, box.top * size];
    const mid = (y0 + y1) / 2;
    const lines = (...points: ReadonlyArray<readonly [number, number]>): MathDrawItem => ({
      kind: 'path',
      fill: true,
      segments: [
        ...points.map(([x, y], k): PathSegment => ({ op: k === 0 ? 'move' : 'line', x, y })),
        { op: 'close' },
      ],
    });
    if (sum) {
      const tip = x0 + 0.5 * (x1 - x0);
      const end = 0.12 * (y1 - y0);
      return of({ width, ...box }, [
        lines(
          [x0, y1],
          [x1, y1],
          [x1, y1 - end],
          [x1 - 0.6 * thin, y1 - end],
          [x1 - 1.6 * thin, y1 - thin],
          [x0 + 1.5 * thick, y1 - thin],
          [tip + 0.45 * thick, mid],
          [x0 + 1.1 * thick, y0 + 1.5 * thin],
          [x1 - 1.6 * thin, y0 + 1.5 * thin],
          [x1 - 0.6 * thin, y0 + end * 1.2],
          [x1, y0 + end * 1.2],
          [x1, y0],
          [x0, y0],
          [x0, y0 + thin],
          [tip - 0.75 * thick, mid - 0.2 * thick],
          [x0, y1 - thin],
        ),
      ]);
    }
    const leg = (at: number): MathDrawItem => ({
      kind: 'rule',
      x: at,
      y: y0,
      w: thick,
      h: y1 - y0,
    });
    const inset = 0.14 * (x1 - x0);
    return of({ width, ...box }, [
      { kind: 'rule', x: x0, y: y1 - thin, w: x1 - x0, h: thin },
      leg(x0 + inset),
      leg(x1 - inset - thick),
      ...[x0 + inset, x1 - inset - thick].map(
        (at): MathDrawItem => ({
          kind: 'rule',
          x: at - 0.7 * thick,
          y: y0,
          w: 2.4 * thick,
          h: 0.7 * thin,
        }),
      ),
    ]);
  }
  // The others about the axis, as large as a sum beside them.
  const k = large ? 2 : 1;
  return of(
    {
      width: measure(op, k * size, 'regular') / size,
      top: AXIS + k * 0.39,
      foot: AXIS - k * 0.39,
    },
    [
      {
        kind: 'glyph',
        x: 0,
        y: AXIS * (1 - k) * size,
        text: op,
        variant: 'regular',
        sizePt: k * size,
      },
    ],
  );
}

/** An integral sign in a box: a leaning stem that ends in a hook above and one below. */
function integralPath(x: number, y: number, w: number, h: number): MathDrawItem {
  // Its upper half, up its left side and back down its right; the lower one is the
  // upper turned half round.
  const upper: ReadonlyArray<readonly [number, number]> = [
    [0.42, 0.5],
    [0.44, 0.78],
    [0.55, 1],
    [0.8, 1],
    [0.92, 1],
    [1, 0.97],
    [1, 0.935],
    [1, 0.905],
    [0.9, 0.9],
    [0.86, 0.925],
    [0.83, 0.95],
    [0.83, 0.975],
    [0.77, 0.975],
    [0.66, 0.975],
    [0.62, 0.8],
    [0.58, 0.5],
  ];
  const lower = upper.slice(1).map(([a, b]): readonly [number, number] => [1 - a, 1 - b]);
  const points = [...upper, ...lower].map(([a, b]) => ({ x: x + a * w, y: y + b * h }));
  const segments: Array<PathSegment> = [{ op: 'move', ...points[0]! }];
  for (let k = 1; k + 2 < points.length; k += 3) {
    const [a, b, c] = [points[k]!, points[k + 1]!, points[k + 2]!];
    segments.push({ op: 'cubic', x1: a.x, y1: a.y, x2: b.x, y2: b.y, x: c.x, y: c.y });
  }
  segments.push({ op: 'close' });
  return { kind: 'path', segments, fill: true };
}

/** An ellipse about a point. */
function ringPath(x: number, y: number, rx: number, ry: number, stroke: number): MathDrawItem {
  // The control points of a quarter of a circle.
  const [kx, ky] = [0.5523 * rx, 0.5523 * ry];
  return {
    kind: 'path',
    strokeWidthPt: Math.max(stroke, 0.5),
    segments: [
      { op: 'move', x: x - rx, y },
      { op: 'cubic', x1: x - rx, y1: y + ky, x2: x - kx, y2: y + ry, x, y: y + ry },
      { op: 'cubic', x1: x + kx, y1: y + ry, x2: x + rx, y2: y + ky, x: x + rx, y },
      { op: 'cubic', x1: x + rx, y1: y - ky, x2: x + kx, y2: y - ry, x, y: y - ry },
      { op: 'cubic', x1: x - kx, y1: y - ry, x2: x - rx, y2: y - ky, x: x - rx, y },
      { op: 'close' },
    ],
  };
}

/** A mark drawn from the line x = 0 it is centred on, upwards from y = 0. */
export interface MathMark {
  readonly items: ReadonlyArray<MathDrawItem>;
  /** The room it takes above its base, or below it. */
  readonly height: number;
  /** The room between it and what it stands over, in ems, where it has its own. */
  readonly gap?: number;
}

// The accents, by what each looks like: the combining character Office writes
// and the spacing ones of the same shape.
const ACCENT_SHAPES: ReadonlyMap<string, AccentShape> = byCharacter<AccentShape>({
  hat: '^\u02c6\u0302',
  check: '\u02c7\u030c',
  tilde: '~\u02dc\u0303',
  acute: '\u00b4\u02ca\u0301',
  grave: '`\u02cb\u0300',
  breve: '\u02d8\u0306',
  ring: '\u02da\u030a',
  dot: '.\u02d9\u0307',
  dots: '\u00a8\u0308',
  threeDots: '\u20db',
});

/** Which shape each character has, from the characters of each shape. */
function byCharacter<TShape extends string>(
  shapes: Readonly<Record<TShape, string>>,
): ReadonlyMap<string, TShape> {
  const out = new Map<string, TShape>();
  for (const shape in shapes) for (const ch of shapes[shape]) out.set(ch, shape);
  return out;
}

type AccentShape =
  | 'hat'
  | 'check'
  | 'tilde'
  | 'acute'
  | 'grave'
  | 'breve'
  | 'ring'
  | 'dot'
  | 'dots'
  | 'threeDots';

export function accentMark(
  char: string,
  baseW: number,
  size: number,
  measure: MeasureMath,
): MathMark {
  const shape = ACCENT_SHAPES.get(char);
  if (shape === undefined) {
    // An arrow over a letter is as wide over any letter, a harpoon too; over a text both
    // are as wide as it is, and so is a bar.
    const arrow = ARROWS.get(char);
    const letter = (arrow?.startsWith('both') ? 0.62 : 0.37) * size;
    const width = baseW > size ? 0.97 * baseW : arrow ? letter : 0.8 * baseW;
    const mark = spanMark(char, width, size, measure, 0.09);
    return { ...mark, gap: arrow?.endsWith('Half') ? 0.17 : arrow ? 0.075 : 0.11 };
  }
  const thick = Math.max(0.05 * size, 0.7);
  // A hat and a tilde stretch to 1.8 em, the other marks are as wide as over a letter.
  const wide = Math.min(Math.max(0.4 * size, baseW - 0.15 * size), 1.8 * size);
  /** A stroke whose ink is as wide and as high as stated, `x` and `y` running from 0 to 1. */
  const stroke = (
    width: number,
    height: number,
    gap: number,
    draw: (x: (at: number) => number, y: (at: number) => number) => ReadonlyArray<PathSegment>,
  ): MathMark => ({
    items: [
      {
        kind: 'path',
        strokeWidthPt: thick,
        segments: draw(
          (at) => (at - 0.5) * (width - thick),
          (at) => thick / 2 + at * (height - thick),
        ),
      },
    ],
    height,
    gap,
  });
  const dots = (gap: number, ...at: ReadonlyArray<number>): MathMark => {
    const r = Math.max(0.055 * size, 0.4);
    return {
      items: at.map((x) => ({ ...ringPath(x * size, r, r, r, 0), fill: true })),
      height: 2 * r,
      gap,
    };
  };
  switch (shape) {
    case 'hat':
    case 'check': {
      const [end, middle] = shape === 'hat' ? [0, 1] : [1, 0];
      return stroke(wide, (wide > size ? 0.15 : 0.18) * size, 0.05, (x, y) => [
        { op: 'move', x: x(0), y: y(end) },
        { op: 'line', x: x(0.5), y: y(middle) },
        { op: 'line', x: x(1), y: y(end) },
      ]);
    }
    case 'tilde':
      return stroke(wide, 0.125 * size, 0.075, (x, y) => [
        { op: 'move', x: x(0), y: y(0) },
        { op: 'cubic', x1: x(0.2), y1: y(1.6), x2: x(0.36), y2: y(0.9), x: x(0.5), y: y(0.5) },
        { op: 'cubic', x1: x(0.64), y1: y(0.1), x2: x(0.8), y2: y(-0.6), x: x(1), y: y(1) },
      ]);
    case 'acute':
    case 'grave': {
      const [foot, top] = shape === 'acute' ? [0, 1] : [1, 0];
      return stroke(0.185 * size, 0.18 * size, 0.05, (x, y) => [
        { op: 'move', x: x(foot), y: y(0) },
        { op: 'line', x: x(top), y: y(1) },
      ]);
    }
    case 'breve':
      return stroke(0.39 * size, 0.145 * size, 0.055, (x, y) => [
        { op: 'move', x: x(0), y: y(1) },
        { op: 'cubic', x1: x(0.15), y1: y(-0.33), x2: x(0.85), y2: y(-0.33), x: x(1), y: y(1) },
      ]);
    case 'ring': {
      const r = 0.11 * size - thick / 2;
      return { items: [ringPath(0, 0.11 * size, r, r, thick)], height: 0.22 * size, gap: 0.05 };
    }
    case 'dot':
      return dots(0.09, 0);
    case 'dots':
      return dots(0.09, -0.1, 0.1);
    case 'threeDots':
      return dots(0.11, -0.205, 0, 0.205);
  }
}

/** The arrows a base wears, single and double, and the harpoons, which have half a head. */
const ARROWS: ReadonlyMap<string, ArrowShape> = byCharacter<ArrowShape>({
  left: '\u2190\u20d6\u27f5',
  right: '\u2192\u20d7\u27f6',
  both: '\u2194\u20e1\u27f7',
  leftDouble: '\u21d0\u27f8',
  rightDouble: '\u21d2\u27f9',
  bothDouble: '\u21d4\u27fa',
  leftHalf: '\u21bc\u20d0',
  rightHalf: '\u21c0\u20d1',
});
type ArrowShape =
  | 'left'
  | 'right'
  | 'both'
  | 'leftDouble'
  | 'rightDouble'
  | 'bothDouble'
  | 'leftHalf'
  | 'rightHalf';

/** Bars over or under a base. */
const RULES = '\u00af\u02c9\u203e\u0304\u0305_\u0331\u0332\u2015\u2500';

/** Two bars. */
const DOUBLE_RULES = '\u033f\u0333\u2017';

/**
 * A mark as wide as what it spans: an arrow, a bar, a brace, a bracket or a
 * parenthesis lying on its side. What has no shape here is its own glyph.
 *
 * @param char    The character.
 * @param width   The width it spans, in points.
 * @param size    The em, in points.
 * @param measure What a text is wide.
 * @param head    How far an arrow's head reaches to each side of its shaft, in ems.
 */
export function spanMark(
  char: string,
  width: number,
  size: number,
  measure: MeasureMath,
  head = 0.17,
): MathMark {
  const w = width / 2;
  const thick = Math.max(0.05 * size, 0.7);
  const stroke = (height: number, segments: ReadonlyArray<PathSegment>): MathMark => ({
    items: [{ kind: 'path', segments, strokeWidthPt: thick }],
    height,
  });
  const arrow = ARROWS.get(char);
  if (arrow) {
    const double = arrow.endsWith('Double');
    const half = arrow.endsWith('Half');
    const [toLeft, toRight] = [!arrow.startsWith('right'), !arrow.startsWith('left')];
    const reach = Math.min((double ? 1.35 : 1) * head * size, w);
    const gap = double ? 0.6 * head * size : 0;
    // A harpoon has nothing under its shaft.
    const axis = (half ? 0 : reach) + thick / 2;
    const tip = w - 0.7 * thick;
    const shafts = (double ? [-gap, gap] : [0]).flatMap(
      (dy): Array<PathSegment> => [
        { op: 'move', x: toLeft ? gap - tip : -w, y: axis + dy },
        { op: 'line', x: toRight ? tip - gap : w, y: axis + dy },
      ],
    );
    const headAt = (dir: 1 | -1): Array<PathSegment> => [
      { op: 'move', x: dir * (tip - reach), y: axis + reach },
      { op: 'line', x: dir * tip, y: axis },
      ...(half ? [] : [{ op: 'line' as const, x: dir * (tip - reach), y: axis - reach }]),
    ];
    return stroke(axis + reach + thick / 2, [
      ...shafts,
      ...(toLeft ? headAt(-1) : []),
      ...(toRight ? headAt(1) : []),
    ]);
  }
  const rule = (y: number): MathDrawItem => ({ kind: 'rule', x: -w, y, w: width, h: thick });
  if (RULES.includes(char) && char !== '') return { items: [rule(0)], height: thick };
  if (DOUBLE_RULES.includes(char) && char !== '')
    return { items: [rule(0), rule(0.12 * size)], height: 0.12 * size + thick };

  // What opens downwards lies over its base; what opens upwards, under it. The end of
  // either is by the base, and its middle away from it.
  const over = '\u23de\u23dc\u23b4'.includes(char);
  const lying = (
    height: number,
    draw: (near: number, far: number) => ReadonlyArray<PathSegment>,
  ): MathMark => {
    const [low, high] = [thick / 2, height * size - thick / 2];
    return stroke(height * size, over ? draw(low, high) : draw(high, low));
  };
  const end = w - thick / 2;
  switch (char) {
    case '\u23de':
    case '\u23df':
      // Two arms, each bent to the base at its end and away from it at the tip.
      return lying(0.315, (near, far) => {
        const arm = (near + far) / 2;
        const bend = Math.min(0.45 * size, end / 2);
        return [-1, 1].flatMap(
          (side): Array<PathSegment> => [
            { op: 'move', x: side * end, y: near },
            {
              op: 'cubic',
              x1: side * (end - 0.25 * bend),
              y1: arm,
              x2: side * (end - 0.5 * bend),
              y2: arm,
              x: side * (end - bend),
              y: arm,
            },
            { op: 'line', x: side * bend, y: arm },
            { op: 'cubic', x1: side * 0.4 * bend, y1: arm, x2: 0, y2: arm, x: 0, y: far },
          ],
        );
      });
    case '\u23dc':
    case '\u23dd':
      return lying(0.225, (near, far) => {
        const bend = Math.min(0.7 * size, end);
        return [
          { op: 'move', x: -end, y: near },
          {
            op: 'cubic',
            x1: 0.3 * bend - end,
            y1: far,
            x2: 0.6 * bend - end,
            y2: far,
            x: bend - end,
            y: far,
          },
          { op: 'line', x: end - bend, y: far },
          {
            op: 'cubic',
            x1: end - 0.6 * bend,
            y1: far,
            x2: end - 0.3 * bend,
            y2: far,
            x: end,
            y: near,
          },
        ];
      });
    case '\u23b4':
    case '\u23b5':
      return lying(0.215, (near, far) => [
        { op: 'move', x: -end, y: near },
        { op: 'line', x: -end, y: far },
        { op: 'line', x: end, y: far },
        { op: 'line', x: end, y: near },
      ]);
    case '':
      return { items: [], height: 0 };
    default: {
      const x = -measure(char, size, 'regular') / 2;
      // Its middle, on the axis in a line, in the middle of the mark.
      const height = 0.6 * size;
      const y = height / 2 - AXIS * size;
      return {
        items: [{ kind: 'glyph', x, y, text: char, variant: 'regular', sizePt: size }],
        height,
      };
    }
  }
}
