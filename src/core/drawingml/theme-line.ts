// §20.1.4.1.21 `a:lnStyleLst` — the lines of a theme, one of which a shape drawn from a
// gallery names by its place in the list (§20.1.4.2.19 `a:lnRef`) and in a colour of its own.

import type { ShapeDash, ShapeLine } from '@/core/document-model';
import type { PoNode } from '@/core/po-helpers';
import { poAttr, poChildren, poIntAttr, poIs, poPercentAttr } from '@/core/po-helpers';
import { emuToPt, pt } from '@/core/ir/units';

/** What a line of a theme says of itself, its colour aside. */
export type ThemeLine = LineLook & LineDash & { readonly widthPt: number };

/** The pattern a line is broken in: one of the named ones, or the author's own. */
export type LineDash = Pick<ShapeLine, 'dash' | 'customDash'>;

/** What a line is like but for its colour, its width and its dashes. */
export type LineLook = Pick<ShapeLine, 'cap' | 'compound'>;

/** The width a line has that states none, in points. */
const PLAIN_WIDTH_PT = 0.75;

const CAPS: Readonly<Record<string, ShapeLine['cap']>> = {
  rnd: 'round',
  sq: 'square',
  flat: 'flat',
};
const COMPOUNDS = ['sng', 'dbl', 'thickThin', 'thinThick', 'tri'] as const;

/**
 * How the ends of a line are cut (§20.1.10.31) and how many lines lie side by side in its
 * width (§20.1.10.15).
 *
 * @param ln An `a:ln`.
 * @returns What it states of the two.
 */
export function lineLook(ln: PoNode): LineLook {
  const cap = CAPS[poAttr(ln, 'cap') ?? ''];
  const cmpd = poAttr(ln, 'cmpd');
  const compound = COMPOUNDS.find((name) => name === cmpd);
  return { ...(cap ? { cap } : {}), ...(compound ? { compound } : {}) };
}

const DASHES: ReadonlySet<string> = new Set<ShapeDash>([
  'solid',
  'dot',
  'dash',
  'dashDot',
  'lgDash',
  'lgDashDot',
  'lgDashDotDot',
  'sysDash',
  'sysDot',
  'sysDashDot',
  'sysDashDotDot',
]);

/**
 * The pattern a line states: one of the eleven of §20.1.10.49 `a:prstDash`, or §20.1.8.21
 * `a:custDash`, whose lengths of a dash and of the space after it, in turn, are multiples of
 * the line's width here.
 *
 * @param ln An `a:ln`.
 */
export function lineDash(ln: PoNode): LineDash {
  const named = poChildren(ln).find((c) => poIs(c, 'a:prstDash'));
  const val = named && poAttr(named, 'val');
  const own = poChildren(ln).find((c) => poIs(c, 'a:custDash'));
  const customDash = (own ? poChildren(own) : []).flatMap((ds) => {
    if (!poIs(ds, 'a:ds')) return [];
    const [d = 0, sp = 0] = ['d', 'sp'].map((name) => (poPercentAttr(ds, name, 1000) ?? 0) / 1e5);
    return d <= 0 && sp <= 0 ? [] : [Math.max(0, d), Math.max(0, sp)];
  });
  return {
    ...(val !== undefined && DASHES.has(val) ? { dash: val as ShapeDash } : {}),
    ...(customDash.length > 0 ? { customDash } : {}),
  };
}

/**
 * A line of a theme. Of its dashes, its ends and its lines it says only what is not plain.
 *
 * @param ln An `a:ln` of the theme's list.
 */
export function themeLine(ln: PoNode): ThemeLine {
  // §20.1.2.1 ST_LineWidth is EMU; a width the theme omits is a hairline.
  const width = Number(poAttr(ln, 'w') ?? '');
  const { cap, compound } = lineLook(ln);
  const { dash, customDash } = lineDash(ln);
  return {
    widthPt: Number.isFinite(width) && width > 0 ? emuToPt(width) : PLAIN_WIDTH_PT,
    ...(dash && dash !== 'solid' ? { dash } : {}),
    ...(customDash ? { customDash } : {}),
    ...(cap && cap !== 'flat' ? { cap } : {}),
    ...(compound && compound !== 'sng' ? { compound } : {}),
  };
}

/**
 * The line an `a:lnRef` names.
 *
 * @param ref      The reference; its `@idx` counts from one.
 * @param colorHex The colour it gives the line.
 * @param lines    The theme's lines.
 * @returns The line: a hairline where the theme has none in that place.
 */
export function lineOfTheme(
  ref: PoNode | undefined,
  colorHex: string,
  lines: ReadonlyArray<ThemeLine> | undefined,
): ShapeLine & Required<Pick<ShapeLine, 'width'>> {
  const idx = ref ? poIntAttr(ref, 'idx') : undefined;
  const named = idx !== undefined && idx > 0 ? lines?.[idx - 1] : undefined;
  const { widthPt = PLAIN_WIDTH_PT, ...look } = named ?? {};
  return { colorHex, width: pt(widthPt), ...look };
}

/**
 * What a shape states of its line, over the line its style names: each part by itself, a
 * pattern of either kind over one of either kind.
 *
 * @param lent The style's.
 * @param own  The shape's own; what is `undefined` in it states nothing.
 */
export function lineOver(lent: ShapeLine | undefined, own: ShapeLine): ShapeLine {
  const stated = Object.entries(own).filter(([, value]) => value !== undefined);
  const { dash, customDash, ...rest } = lent ?? {};
  const pattern = {
    ...(dash !== undefined ? { dash } : {}),
    ...(customDash !== undefined ? { customDash } : {}),
  };
  const isPatterned = own.dash !== undefined || own.customDash !== undefined;
  return { ...rest, ...(isPatterned ? {} : pattern), ...Object.fromEntries(stated) };
}
