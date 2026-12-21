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
