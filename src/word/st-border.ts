// ECMA-376 Part 1 §17.18.2 ST_Border — the line pattern a Word border names,
// as the model draws it, and back. One owner for the .docx parsers of table,
// table style and paragraph borders, the .doc reader, which names a Brc's
// brcType by the same patterns, and the .docx writer, so that no two of them
// can draw or write the same border two ways.

import type { BorderStyle } from '@/core/document-model';
import type { Pt } from '@/core/ir';
import { eighthPtToPt, pt } from '@/core/ir';

// The patterns the model draws as they are named.
const DRAWN = new Set<BorderStyle>([
  'none',
  'single',
  'double',
  'thick',
  'dotted',
  'dashed',
  'dashSmallGap',
]);

// …and the dash-dot pair, which the model names as a spreadsheet does. Word
// for Mac draws `dotDash` as a dash and a dot alternating and `dotDotDash` as
// a dash and two dots, at every width (our probe of every pattern in a cell).
const RENAMED: ReadonlyMap<string, BorderStyle> = new Map([
  ['dotDash', 'dashDot'],
  ['dotDotDash', 'dashDotDot'],
]);

// The patterns drawn as more than one parallel line. Each becomes a `double`:
// two rules of the stated total width, which is what they all are. `outset`
// and `inset` are not among them: Word for Mac draws each as one line of the
// stated width, exactly as `single`, in black and in an automatic colour (our
// probes at w:sz 4, 6, 12 and 24).
const MULTI_LINE = new Set([
  'triple',
  'doubleWave',
  'thinThickSmallGap',
  'thickThinSmallGap',
  'thinThickThinSmallGap',
  'thinThickMediumGap',
  'thickThinMediumGap',
  'thinThickThinMediumGap',
  'thinThickLargeGap',
  'thickThinLargeGap',
  'thinThickThinLargeGap',
]);

/**
 * The model's line style for an ST_Border pattern. §17.18.2 names some hundred
 * and eighty patterns and we draw a handful. `nil` and `none` are a rule that
 * is explicitly ABSENT, recorded so that it overrides the one a table or style
 * would otherwise lend the edge: all_gaps_word.docx spells its grid away that
 * way and dropping the edge boxed every cell. The patterns drawn as several
 * parallel lines read as a double rule: fdo76586.docx boxes its table in
 * `thickThinLargeGap`, and a single line is visibly one rule where the
 * reference draws two. Anything else (waves, art) is far closer to a solid
 * rule of the stated width than to nothing at all.
 *
 * @param val The pattern's name, as `w:val` spells it.
 * @returns The style the model draws it in.
 */
export function stBorderStyle(val: string): BorderStyle {
  if (val === 'nil') return 'none';
  if (DRAWN.has(val as BorderStyle)) return val as BorderStyle;
  return RENAMED.get(val) ?? (MULTI_LINE.has(val) ? 'double' : 'single');
}

// The patterns whose `w:sz` is the width of ONE of their lines: the rule as a
// whole is that line, a gap as wide and another line, and the `double` they
// are drawn as takes the three of them. A `double` itself is one of them: Word
// for Mac draws w:sz 4 as two 0.5 pt lines 0.5 pt apart, 1.5 pt in all, and
// w:sz 12 as two of 1.5 pt, 4.5 pt in all, as a table's border, a cell's, a
// paragraph's and a page's alike (our probes' PDFs), where a double 0.5 pt in
// all was drawn as one line.
const LINE_WIDTH_SZ = new Set([...MULTI_LINE, 'double']);

/**
 * The drawn width of an ST_Border pattern of `w:sz` eighths of a point: on a
 * double or compound pattern, three times `w:sz`.
 *
 * @param val The pattern's name, as `w:val` spells it.
 * @param sz Its `w:sz`, in eighths of a point.
 * @returns The width the model draws it at.
 */
export function stBorderWidth(val: string, sz: number): Pt {
  return eighthPtToPt(LINE_WIDTH_SZ.has(val) ? sz * 3 : sz);
}

/**
 * The §17.18.2 name a model border style is written as: the model's dash-dot
 * pair, named as a spreadsheet names it, is `dotDash` and `dotDotDash`, and
 * every other style is spelled as it is named.
 *
 * @param style The model's style.
 * @returns The `w:val` to write.
 */
export function stBorderName(style: BorderStyle): string {
  return style === 'dashDot' ? 'dotDash' : style === 'dashDotDot' ? 'dotDotDash' : style;
}

/**
 * The `w:sz` a border of the model's width is written with, in eighths of a
 * point: on a `double`, one of its two lines, a third of the width.
 *
 * @param style The model's style.
 * @param width The width the model draws it at.
 * @returns The `w:sz` to write.
 */
export function stBorderSz(style: BorderStyle, width: Pt): number {
  return Math.round((style === 'double' ? width / 3 : width) * 8);
}

// The compound patterns' parts as Word for Mac draws them: lines and gaps,
// alternately, from the top or left edge, for a pattern whose `w:sz` line is
// `w` points (see stBorderParts).
const PARTS: ReadonlyMap<string, (w: number) => ReadonlyArray<number>> = new Map([
  ['triple', (w: number) => [w, w, w, w, w]],
  ['thinThickSmallGap', (w: number) => [w, 0.75, 0.75]],
  ['thickThinSmallGap', (w: number) => [0.75, 0.75, w]],
  ['thinThickThinSmallGap', (w: number) => [0.75, 0.75, w, 0.75, 0.75]],
  ['thinThickMediumGap', (w: number) => [w, w / 2, w / 2]],
  ['thickThinMediumGap', (w: number) => [w / 2, w / 2, w]],
  ['thinThickThinMediumGap', (w: number) => [w / 2, w / 2, w, w / 2, w / 2]],
  ['thinThickLargeGap', (w: number) => [1.5, w, 0.75]],
  ['thickThinLargeGap', (w: number) => [0.75, w, 1.5]],
  ['thinThickThinLargeGap', (w: number) => [0.75, w, 1.5, w, 0.75]],
]);

/**
 * §17.18.2 — the lines and gaps of a compound pattern, alternately, across its
 * depth from its top or left edge, as Word for Mac draws a paragraph's box in
 * them (our probes of each pattern at `w:sz` 4, 12 and 24, every side of the
 * box measured): `w:sz` is one line, `w`. A small-gap pattern pairs it with a
 * 0.75 pt line 0.75 pt off; a medium-gap one with a line and a gap of half
 * `w`; a large-gap one sets a 1.5 pt and a 0.75 pt line `w` apart; a triple
 * is three lines of `w`, `w` apart. A `thinThick` pattern puts its first line
 * over or left of the rest on every side, so a box in `thinThickSmallGap` has
 * its `w` line outside on the top and left and inside on the bottom and
 * right; `thickThin` the reverse. The rule is as deep as its parts together,
 * and a paragraph keeps that room for it.
 *
 * @param val The pattern's name, as `w:val` spells it.
 * @param sz Its `w:sz`, in eighths of a point.
 * @returns The widths of its lines and gaps, in points, or `undefined` for a pattern of one line or a double.
 */
export function stBorderParts(val: string, sz: number): ReadonlyArray<Pt> | undefined {
  const parts = PARTS.get(val);
  return parts ? parts(eighthPtToPt(sz)).map(pt) : undefined;
}
