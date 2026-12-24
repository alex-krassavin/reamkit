/**
 * A length or a share as CSS and SVG write it, to two places.
 *
 * @param n The number.
 */
export function fmt(n: number): string {
  const r = Math.round(n * 100) / 100;
  return Object.is(r, -0) ? '0' : String(r);
}
