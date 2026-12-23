// The one colour that stands for a fill of several, where only one can be drawn.

/**
 * §20.1.8.47 — roughly how much of a tile the preset pattern inks, which is
 * what decides how strongly the foreground colour shows through. The families
 * carry the answer: `pctNN` states it outright, `lt*` is sparse, `dk*` dense,
 * and the woven ones cover about half.
 *
 * @param prst The `a:pattFill` `@prst` value.
 * @returns The ink coverage, 0..1.
 */
export function patternCoverage(prst: string | undefined): number {
  if (!prst) return 0.25;
  const pct = /^pct(\d+)$/u.exec(prst);
  if (pct) return Math.min(1, Number(pct[1]) / 100);
  if (prst.startsWith('lt')) return 0.15;
  if (prst.startsWith('dk')) return 0.5;
  if (prst.startsWith('wd')) return 0.2;
  if (prst.startsWith('nar')) return 0.35;
  if (prst.endsWith('Grid') || prst === 'divot' || prst === 'wave') return 0.15;
  if (DENSE_PATTERNS.has(prst)) return 0.5;
  return 0.25;
}

const DENSE_PATTERNS = new Set([
  'trellis',
  'weave',
  'plaid',
  'smCheck',
  'lgCheck',
  'solidDmnd',
  'sphere',
  'dkCross',
  'dkDiagCross',
]);

/**
 * Mix two colours.
 *
 * @param a One colour, as 6-hex.
 * @param b The other, as 6-hex.
 * @param t How much of `a` there is: 0 is all `b`, 1 all `a`.
 * @returns The mix, as 6-hex.
 */
export function blendHex(a: string, b: string, t: number): string {
  const from = channels(b);
  return hexOf(channels(a).map((c, i) => c * t + from[i]! * (1 - t)));
}

/**
 * The mean of several colours.
 *
 * @param parts Each colour, as 6-hex, and its share; the shares make up 1.
 * @returns The mean, as 6-hex.
 */
export function meanHex(parts: ReadonlyArray<readonly [hex: string, share: number]>): string {
  return hexOf(
    [0, 1, 2].map((i) => parts.reduce((sum, [hex, share]) => sum + channels(hex)[i]! * share, 0)),
  );
}

/** A colour's red, green and blue, 0..255. */
function channels(hex: string): Array<number> {
  return [0, 2, 4].map((i) => parseInt(hex.slice(i, i + 2), 16));
}

/** Red, green and blue as 6-hex. */
function hexOf(rgb: ReadonlyArray<number>): string {
  return rgb
    .map((c) => Math.round(c).toString(16).padStart(2, '0'))
    .join('')
    .toUpperCase();
}

/**
 * The mean colour of a gradient along its length: what is left of it where
 * text is to be read on it and it cannot itself be drawn.
 *
 * @param stops The gradient's stops, each at 0..1.
 * @returns The mean, or `undefined` for a gradient of no stops.
 */
export function meanOfStops(
  stops: ReadonlyArray<{ readonly at: number; readonly colorHex: string }>,
): string | undefined {
  const sorted = [...stops].sort((a, b) => a.at - b.at);
  const first = sorted[0];
  const last = sorted[sorted.length - 1];
  if (!first || !last) return undefined;
  // Beyond its outer stops a gradient keeps their colours.
  const line = [{ ...first, at: 0 }, ...sorted, { ...last, at: 1 }];
  const mean = [0, 0, 0];
  for (let i = 1; i < line.length; i++) {
    const from = line[i - 1]!;
    const to = line[i]!;
    const end = channels(to.colorHex);
    channels(from.colorHex).forEach((c, k) => {
      mean[k]! += ((c + end[k]!) / 2) * (to.at - from.at);
    });
  }
  return hexOf(mean);
}
