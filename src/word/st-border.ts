// ECMA-376 Part 1 §17.18.2 ST_Border — the line pattern a Word table border
// names, as the model draws it. One owner for the .docx table parser and the
// .doc reader, which names a Brc's brcType by the same patterns, so that the
// two formats cannot draw the same border two ways.

import type { BorderStyle } from '@/core/document-model';
import type { Pt } from '@/core/ir';
import { eighthPtToPt } from '@/core/ir';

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

/**
 * The drawn width of an ST_Border pattern of `w:sz` eighths of a point. On a
 * compound pattern `w:sz` is the width of ONE of its lines; the rule as a whole
 * is that line, a gap and another line, and the `double` it is drawn as takes
 * the three of them.
 *
 * @param val The pattern's name, as `w:val` spells it.
 * @param sz Its `w:sz`, in eighths of a point.
 * @returns The width the model draws it at.
 */
export function stBorderWidth(val: string, sz: number): Pt {
  return eighthPtToPt(MULTI_LINE.has(val) ? sz * 3 : sz);
}
