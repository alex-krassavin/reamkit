/**
 * How an underline of each §17.18.99 ST_Underline style is drawn, shared by
 * the PDF and SVG emitters: its weight against a plain rule's and the dash
 * pattern a patterned one is stroked with.
 *
 * @packageDocumentation
 */
import type { UnderlineStyle } from '@/core/document-model';

/** The heavy styles, drawn at twice a plain rule's weight. */
const HEAVY: ReadonlySet<UnderlineStyle> = new Set<UnderlineStyle>([
  'thick',
  'dottedHeavy',
  'dashHeavy',
  'dashLongHeavy',
  'dashDotHeavy',
  'dashDotDotHeavy',
  'wavyHeavy',
]);

/**
 * Whether an underline style is a heavy one.
 *
 * @param style The run's underline style.
 * @returns True for `thick` and the heavy patterns.
 */
export function isHeavyUnderline(style: UnderlineStyle): boolean {
  return HEAVY.has(style);
}

/**
 * Whether an underline style is drawn as a wave.
 *
 * @param style The run's underline style.
 * @returns True for `wave`, `wavyHeavy` and `wavyDouble`.
 */
export function isWavyUnderline(style: UnderlineStyle): boolean {
  return style === 'wave' || style === 'wavyHeavy' || style === 'wavyDouble';
}

/**
 * The dash pattern Word for Mac fills an underline style with, in points,
 * dashes and gaps alternating from a dash. Word lays these in whole dots of
 * 0.24 pt and at the same length whatever the size (our probes u1 at 12 and
 * 28 pt, u4 at 8 to 72): dotted 1.44 and 1.44, a dash 3.84 and 1.92, a long
 * dash 7.92 and 3.84, a dot-dash 2.88, 0.96, 0.96 and 0.96, a dot-dot-dash
 * 2.16 and then dots and gaps of 0.72; the heavy forms the same. Each
 * underlined run starts the pattern again with a dash (u3).
 *
 * @param style The run's underline style.
 * @returns The pattern in points, or undefined for a rule drawn solid.
 */
export function wordUnderlineDash(style: UnderlineStyle): Array<number> | undefined {
  switch (style) {
    case 'dotted':
    case 'dottedHeavy':
      return [1.44, 1.44];
    case 'dash':
    case 'dashHeavy':
      return [3.84, 1.92];
    case 'dashLong':
    case 'dashLongHeavy':
      return [7.92, 3.84];
    case 'dotDash':
    case 'dashDotHeavy':
      return [2.88, 0.96, 0.96, 0.96];
    case 'dotDotDash':
    case 'dashDotDotHeavy':
      return [2.16, 0.72, 0.72, 0.72, 0.72, 0.72];
    default:
      return undefined;
  }
}

/** Half a period of Word's underline wave, in points (u1, u4: 2.4 at every size). */
const WAVE_HALF = 1.2;

/**
 * The halves of a wavy underline that start between `x0` and `x1`, as Word
 * for Mac strokes it: a line 0.24 pt wide (0.96 for `wavyHeavy`), 2.4 pt from
 * crest to crest at every size, each half an S from one side of the band to
 * the other, its two control points 0.48 pt along; `wavyDouble` is two waves
 * a third as high, one at the band's top and one at its foot (u1, u4). The
 * wave runs from `from`, at the band's top, so that the halves a run's tokens
 * draw join up.
 *
 * @param from   Where the wave starts.
 * @param x0     The first x a half may start at.
 * @param x1     Where the halves stop starting.
 * @param top    The band's top edge, in the caller's y.
 * @param height How high the band is, signed in the caller's y.
 * @param style  The wave's kind.
 * @returns Each half as a start, two control points and an end.
 */
export function underlineWaveHalves(
  from: number,
  x0: number,
  x1: number,
  top: number,
  height: number,
  style: UnderlineStyle,
): Array<[number, number, number, number, number, number, number, number]> {
  const out: Array<[number, number, number, number, number, number, number, number]> = [];
  const waves: Array<[number, number]> =
    style === 'wavyDouble'
      ? [
          [top, height / 3],
          [top + (height * 2) / 3, height / 3],
        ]
      : [[top, height]];
  const first = Math.max(0, Math.floor((x0 - from) / WAVE_HALF - 1e-9));
  for (const [y, h] of waves) {
    for (let k = first; from + k * WAVE_HALF < x1; k++) {
      const sx = from + k * WAVE_HALF;
      if (sx < x0 - 1e-9) continue;
      const sy = k % 2 === 0 ? y : y + h;
      const ey = k % 2 === 0 ? y + h : y;
      out.push([sx, sy, sx + 0.48, sy, sx + 0.48, ey, sx + WAVE_HALF, ey]);
    }
  }
  return out;
}

/**
 * The dash pattern an underline style is stroked with, in multiples of the
 * rule's own weight: dashes and gaps alternating, starting with a dash. The
 * long dash and the dot-dash patterns are as Excel for Mac draws a text
 * box's (our probe x8y, at 20 and 28 pt): a long dash seven weights and a
 * gap four, a dot-dash three, two, one and two, a dot-dot-dash three, two,
 * one, two, one and two, the heavy forms the same at their own weight.
 *
 * @param style The run's underline style.
 * @param t     The weight the rule is drawn at.
 * @returns The pattern in points, or undefined for a rule drawn solid.
 */
/**
 * Where Word draws a plain rule (single, `words`, the dotted and dashed
 * kinds; not thick, double, a heavy kind or a wave): its top
 * underlinePosition below the baseline and its depth underlineThickness, each
 * the face's own `post` value times the size. Our probes u1–u4 rule Arial so
 * from 7.92 to 72 pt, to Word's PDF's nearest 0.24 dot; Ream's own 0.12 and
 * 0.06 of the size stood more than a dot off from 18 pt (a point at 72 pt).
 * The heavier kinds stand on a top of their own, which has no model yet.
 *
 * @param style The run's underline.
 * @param face  The face's `post` underline, in font units, and its em.
 * @param sizePt The run's size.
 * @returns The rule's top below the baseline and its depth, in points; or
 *   `undefined` for a kind that is not plain or a face that states no rule.
 */
export function wordPlainUnderline(
  style: UnderlineStyle,
  face: {
    readonly underline?: { readonly position: number; readonly thickness: number };
    readonly unitsPerEm: number;
  },
  sizePt: number,
): { readonly dropPt: number; readonly depthPt: number } | undefined {
  if (!face.underline || face.unitsPerEm <= 0) return undefined;
  if (style === 'none' || style === 'double' || isHeavyUnderline(style) || isWavyUnderline(style)) {
    return undefined;
  }
  const em = sizePt / face.unitsPerEm;
  return { dropPt: -face.underline.position * em, depthPt: face.underline.thickness * em };
}

export function underlineDash(style: UnderlineStyle, t: number): Array<number> | undefined {
  switch (style) {
    case 'dotted':
    case 'dottedHeavy':
      return [t, t * 2];
    case 'dash':
    case 'dashHeavy':
      return [t * 4, t * 3];
    case 'dashLong':
    case 'dashLongHeavy':
      return [t * 7, t * 4];
    case 'dotDash':
    case 'dashDotHeavy':
      return [t * 3, t * 2, t, t * 2];
    case 'dotDotDash':
    case 'dashDotDotHeavy':
      return [t * 3, t * 2, t, t * 2, t, t * 2];
    default:
      return undefined;
  }
}

/**
 * How opaque the lines of a run are: its letters' fill paints them too, so they
 * let through what it does and are not there where it is not; but the line under
 * the words is solid where it has a colour of its own (§21.1.2.3.12 `a:uFill`).
 *
 * @param run The run's resolved look.
 * @returns The line `under` the words and the one `through` them, each 0 to 1.
 */
export function ruleAlphas(run: {
  readonly textAlpha?: number;
  readonly underlineColorHex?: string;
}): { readonly under: number; readonly through: number } {
  const through = Math.min(1, Math.max(0, run.textAlpha ?? 1));
  return { under: run.underlineColorHex === undefined ? through : 1, through };
}
