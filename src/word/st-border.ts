// ECMA-376 Part 1 §17.18.2 ST_Border — the line pattern a Word border names,
// as the model draws it, and back. One owner for the .docx parsers of table,
// table style and paragraph borders, the .doc reader, which names a Brc's
// brcType by the same patterns, and the .docx writer, so that no two of them
// can draw or write the same border two ways.

import type { Border, BorderStyle } from '@/core/document-model';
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
  ['threeDEmboss', (w: number) => threeD(w)],
  ['threeDEngrave', (w: number) => threeD(w)],
]);

/**
 * §17.18.2 `threeDEmboss` and `threeDEngrave` — three lines with no gaps
 * between them: an outer and an inner one of 0.75 pt, of 1.5 pt from w:sz 24
 * on, about a middle one of `w` (our probes sp d3/d4 at w:sz 2 to 48: 0.75 +
 * 0.25 + 0.75 at 2, 0.75 + 2.25 + 0.75 at 18, 1.5 + 3 + 1.5 at 24, 1.5 + 6 +
 * 1.5 at 48). Between 18 and 24 we have not measured.
 *
 * @param w The pattern's `w:sz` in points.
 * @returns Its lines and their empty gaps.
 */
function threeD(w: number): Array<number> {
  const edge = w >= 3 ? 1.5 : 0.75;
  return [edge, 0, w, 0, edge];
}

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

/**
 * §17.18.2 — whether Word for Mac draws a pattern in hairline strokes rather
 * than in lines: `wave` and `doubleWave` as zigzags, `dashDotStroked` as
 * hatching (our probes sp d0–d2; see strokedRuleItem).
 *
 * @param val The pattern's name, as `w:val` spells it.
 * @returns The pattern, or `undefined` for one drawn in lines.
 */
export function stBorderStrokes(val: string): 'wave' | 'doubleWave' | 'dashDotStroked' | undefined {
  return val === 'wave' || val === 'doubleWave' || val === 'dashDotStroked' ? val : undefined;
}

/**
 * §17.18.2 — how deep a pattern drawn in strokes is, as a paragraph keeps room
 * for it in Word for Mac (our probes sp d0–d2 at w:sz 2, 4, 6, 8, 12, 16, 18,
 * 24, 36 and 48): whatever its w:sz, a `wave` 3 pt, a `doubleWave` 5.25 and a
 * `dashDotStroked` 3. Only a wave of w:sz 12 is deeper, 3.75 pt, and drawn
 * larger.
 *
 * @param strokes The pattern.
 * @param sz Its `w:sz`, in eighths of a point, if it states one.
 * @returns Its depth.
 */
export function stBorderStrokesDepth(
  strokes: 'wave' | 'doubleWave' | 'dashDotStroked',
  sz: number | undefined,
): Pt {
  if (strokes === 'doubleWave') return pt(5.25);
  return pt(strokes === 'wave' && sz === 12 ? 3.75 : 3);
}

/**
 * §17.18.2 — the colours of a 3-D pattern's three lines from its top or left
 * edge, as Word for Mac draws them in black or an automatic colour (our probes
 * sp d3/d4, e3): `threeDEmboss` light grey C0C0C0, mid grey 606060, black;
 * `threeDEngrave` the reverse. So on every side of a box the emboss's light
 * line is over or left of its dark one: outside on the top and left, inside on
 * the bottom and right. Word shades any other colour by a rule we have not
 * found (FF0000 as FF0000, 6B0000, 550000; 1F4E79 as 317BBD, 122E47, 0E2336:
 * e0–e2), and such a rule is drawn in its colour alone.
 *
 * @param val The pattern's name, as `w:val` spells it.
 * @param colorHex Its `w:color`, or `undefined` for none or `auto`.
 * @returns The three colours, or `undefined` where its lines are all its colour.
 */
export function stBorderPartColors(
  val: string,
  colorHex: string | undefined,
): ReadonlyArray<string> | undefined {
  if (val !== 'threeDEmboss' && val !== 'threeDEngrave') return undefined;
  if (colorHex !== undefined && colorHex.toUpperCase() !== '000000') return undefined;
  const emboss = ['C0C0C0', '606060', '000000'];
  return val === 'threeDEmboss' ? emboss : [...emboss].reverse();
}

/**
 * §17.18.2 — a rule in an ST_Border pattern as the model draws it, from the
 * pattern's name, `w:sz` and colour, whichever reader read them: a .docx
 * paragraph's `w:pBdr` side or a .doc paragraph's Brc, which names its
 * brcType by the same patterns and gives its dptLineWidth as `w:sz` (Word for
 * Mac saves the one as the other, our probes dpat). A compound pattern is
 * drawn line by line, as deep as its lines and gaps together
 * (stBorderParts), a 3-D one in its three greys (stBorderPartColors), a wave
 * or a hatched rule in strokes, as deep as Word keeps it whatever its `w:sz`
 * (stBorderStrokesDepth); each keeps the pattern as spelled, to be written
 * back as it was read.
 *
 * @param val The pattern's name, as `w:val` spells it.
 * @param sz Its `w:sz`, in eighths of a point, if it states one.
 * @param colorHex Its colour, or `undefined` for none or `auto`.
 * @returns Its style, width, parts, part colours, strokes and spelling.
 */
export function stBorderRule(
  val: string,
  sz: number | undefined,
  colorHex: string | undefined,
): Pick<Border, 'style' | 'width' | 'parts' | 'partColorsHex' | 'strokes' | 'spelled'> {
  const strokes = stBorderStrokes(val);
  const drawn = strokes ? 'single' : stBorderStyle(val);
  const parts = sz !== undefined ? stBorderParts(val, sz) : undefined;
  const compound = drawn === 'double' && val !== 'double' && !parts;
  const partColors = parts ? stBorderPartColors(val, colorHex) : undefined;
  const width = (size: number): Pt =>
    parts
      ? pt(parts.reduce((sum, w) => sum + w, 0))
      : compound
        ? eighthPtToPt(size)
        : stBorderWidth(val, size);
  return {
    style: compound ? 'single' : drawn,
    ...(strokes
      ? { width: stBorderStrokesDepth(strokes, sz), strokes }
      : sz !== undefined
        ? { width: width(sz) }
        : {}),
    ...(parts ? { parts } : {}),
    ...(partColors ? { partColorsHex: partColors } : {}),
    ...(parts || strokes || compound
      ? { spelled: { val, ...(sz !== undefined ? { sz } : {}) } }
      : {}),
  };
}
