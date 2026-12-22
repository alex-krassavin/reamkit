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
 * edge, as Word for Mac draws them: `threeDEmboss` light, middle and dark,
 * `threeDEngrave` the reverse. So on every side of a box the emboss's light
 * line is over or left of its dark one: outside on the top and left, inside on
 * the bottom and right (our probes sp d3/d4, e0–eC; the shades, threeDShades).
 *
 * @param val The pattern's name, as `w:val` spells it.
 * @param colorHex Its `w:color`, or `undefined` for none or `auto`.
 * @returns The three colours, or `undefined` for a pattern of another kind.
 */
export function stBorderPartColors(
  val: string,
  colorHex: string | undefined,
): ReadonlyArray<string> | undefined {
  if (val !== 'threeDEmboss' && val !== 'threeDEngrave') return undefined;
  const emboss = threeDShades(colorHex);
  return val === 'threeDEmboss' ? emboss : [...emboss].reverse();
}

// Windows' HLS, its lightness and saturation from 0 to 240, in which Word
// shades a 3-D rule's colour.
const HLS_MAX = 240;
const RGB_MAX = 255;

/**
 * A colour in Windows' HLS, as its integer RGB-to-HLS gives it (the KB29240
 * sample, the arithmetic Word's shades follow to the step).
 *
 * @param hex The colour, six hex digits.
 * @returns Its hue, lightness and saturation, each 0–240.
 */
function rgbToHls(hex: string): readonly [number, number, number] {
  const [r, g, b] = [0, 2, 4].map((i) => parseInt(hex.slice(i, i + 2), 16)) as [
    number,
    number,
    number,
  ];
  const max = Math.max(r, g, b);
  const min = Math.min(r, g, b);
  const l = Math.floor(((max + min) * HLS_MAX + RGB_MAX) / (2 * RGB_MAX));
  if (max === min) return [(HLS_MAX * 2) / 3, l, 0];
  const d = max - min;
  const rest = l <= HLS_MAX / 2 ? max + min : 2 * RGB_MAX - max - min;
  const s = Math.floor((d * HLS_MAX + Math.floor(rest / 2)) / rest);
  const off = (c: number): number =>
    Math.floor(((max - c) * (HLS_MAX / 6) + Math.floor(d / 2)) / d);
  const h =
    r === max
      ? off(b) - off(g)
      : g === max
        ? HLS_MAX / 3 + off(r) - off(b)
        : (2 * HLS_MAX) / 3 + off(g) - off(r);
  return [((h % HLS_MAX) + HLS_MAX) % HLS_MAX, l, s];
}

/**
 * A colour from Windows' HLS, as its integer HLS-to-RGB gives it.
 *
 * @param h Its hue, 0–240.
 * @param l Its lightness, 0–240.
 * @param s Its saturation, 0–240.
 * @returns The colour, six upper-case hex digits.
 */
function hlsToHex(h: number, l: number, s: number): string {
  const hex = (v: number): string => v.toString(16).toUpperCase().padStart(2, '0');
  if (s === 0) return hex(Math.floor((l * RGB_MAX) / HLS_MAX)).repeat(3);
  const m2 =
    l <= HLS_MAX / 2
      ? Math.floor((l * (HLS_MAX + s) + HLS_MAX / 2) / HLS_MAX)
      : l + s - Math.floor((l * s + HLS_MAX / 2) / HLS_MAX);
  const m1 = 2 * l - m2;
  const hue = (at: number): number => {
    const t = ((at % HLS_MAX) + HLS_MAX) % HLS_MAX;
    if (t < HLS_MAX / 6) return m1 + Math.floor(((m2 - m1) * t + HLS_MAX / 12) / (HLS_MAX / 6));
    if (t < HLS_MAX / 2) return m2;
    if (t < (HLS_MAX * 2) / 3)
      return m1 + Math.floor(((m2 - m1) * ((HLS_MAX * 2) / 3 - t) + HLS_MAX / 12) / (HLS_MAX / 6));
    return m1;
  };
  return [h + HLS_MAX / 3, h, h - HLS_MAX / 3]
    .map((at) => hex(Math.floor((hue(at) * RGB_MAX + HLS_MAX / 2) / HLS_MAX)))
    .join('');
}

/**
 * §17.18.2 — the light, middle and dark shades of a 3-D rule's colour, as Word
 * for Mac draws them (our probes sp e0–eC: 36 colours, every line measured,
 * each shade within one step of 255 of Word's and 24 of the colours exactly).
 * Black or an automatic colour is drawn in greys, C0C0C0, 606060 and black;
 * white in FFFFFF, A0A0A0 and 808080. Any other keeps its hue and saturation in
 * Windows' HLS and takes lightnesses 80 apart: a light colour (L 120 and up)
 * is the light shade itself, a middling one (L 60 and up) is lightened and
 * darkened by 40, and a dark one is the dark shade itself. The middle shade
 * stands 10 over the dark one, or near black halfway from it to 40, and is no
 * more than three quarters as vivid as can be (FFFF99 as FFFF99, E2E222,
 * EEEE00; 1F4E79 as 317ABD, 122E47, 0E2336; 333333 as 888888, 3D3D3D, 333333).
 *
 * @param colorHex The rule's `w:color`, or `undefined` for none or `auto`.
 * @returns The three shades, light first.
 */
function threeDShades(colorHex: string | undefined): ReadonlyArray<string> {
  const hex = (colorHex ?? '000000').toUpperCase();
  if (hex === '000000') return ['C0C0C0', '606060', '000000'];
  if (hex === 'FFFFFF') return ['FFFFFF', 'A0A0A0', '808080'];
  const [h, l, s] = rgbToHls(hex);
  const [light, dark] = l >= 120 ? [l, l - 80] : l >= 60 ? [l + 40, l - 40] : [l + 80, l];
  const mid = Math.max(dark + 10, Math.floor(dark / 2) + 20);
  // How vivid a colour of that lightness can be, and three quarters of it.
  const room = mid <= HLS_MAX / 2 ? 2 * mid : 2 * (HLS_MAX - mid);
  const midS = Math.min(s, Math.floor((((HLS_MAX * 3) / 4) * HLS_MAX) / room));
  return [hlsToHex(h, light, s), hlsToHex(h, mid, midS), hlsToHex(h, dark, s)];
}

/**
 * §17.18.2 — a rule in an ST_Border pattern as the model draws it, from the
 * pattern's name, `w:sz` and colour, whichever reader read them: a .docx
 * paragraph's `w:pBdr` side or a .doc paragraph's Brc, which names its
 * brcType by the same patterns and gives its dptLineWidth as `w:sz` (Word for
 * Mac saves the one as the other, our probes dpat). A compound pattern is
 * drawn line by line, as deep as its lines and gaps together
 * (stBorderParts), a 3-D one in three shades of its colour (stBorderPartColors), a wave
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
