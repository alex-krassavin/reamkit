// What drawing a laid-out page asks of every writer that draws one — the PDF
// emitter and the SVG writer alike: the order a line's tokens stand in, how
// far each of its spaces stretches, whether one matrix sets the whole of it,
// the lean of a faked italic and the pattern of a dashed rule. One owner, so
// the two pages cannot draw the same layout two ways.

import type { BorderStyle } from '@/core/document-model';
import type { BidiStretch, BorderItem, Line, SyntheticFace } from '@/layout/page-doc';
import { reorderVisual } from '@/core/bidi';
import { runBackgroundHex } from '@/core/style-cascade';

/** The slant of a faked italic — tan(12°), the angle a text italic leans at. */
export const FAUX_ITALIC_SHEAR = 0.2126;

/**
 * How far a token's glyphs lean: its faked italic's own shear, else
 * {@link FAUX_ITALIC_SHEAR}; nothing where its face is not faked italic.
 *
 * @param synthetic What the token's face fakes, if anything.
 * @returns The shear, the `c` of the text matrix.
 */
export function italicShear(synthetic: SyntheticFace | undefined): number {
  return synthetic?.italic === true ? (synthetic.shear ?? FAUX_ITALIC_SHEAR) : 0;
}

/**
 * How far a space may be squeezed below its natural width — the shrink the
 * line breaker offers when it weighs a line, and therefore the shrink the
 * emitter owes it back when it draws one.
 */
export const GLUE_SHRINK_RATIO = 0.3;

/**
 * §18.18.3 — the dash pattern of a rule that is not solid, in points: dashes
 * and gaps alternating, from a dash.
 */
export const BORDER_DASHES: ReadonlyMap<BorderStyle, ReadonlyArray<number>> = new Map([
  ['dashed', [8, 2.5]],
  // The SMALL-gap dash is a pattern of its own — Word spells it
  // `dashSmallGap`, Excel calls the same thing a thin `dashed` rule.
  ['dashSmallGap', [3, 1]],
  ['dotted', [0.5, 1]],
  // …and a dash-dot alternates the two, which is the whole difference
  // between it and a dash on the page (cell-borders.xlsx names five of them).
  ['dashDot', [8, 2.5, 2.5, 2.5]],
  ['dashDotDot', [8, 2.5, 2.5, 2.5, 2.5, 2.5]],
]);

/**
 * §17.18.2 — the dashes of a PARAGRAPH's rule as Word for Mac draws them, in
 * widths of the rule, from a dash: unlike a table's (BORDER_DASHES) they grow
 * with the rule, as a page's do (pgb8 k0–k6: half a point dashed is 1.92 on
 * and off, three points 11.52, each in its whole-dot depth). Our probe dash f0–f4 boxes a paragraph in each
 * pattern at `w:sz` 2 to 48, and at every size a dashed rule is four widths on
 * and four off (24 and 24 at 6 pt), a dotted one a width and a width, a
 * dashSmallGap four and one; a dotDash a dash of seven and a dot of three with
 * gaps of three, a dotDotDash a dash of six and two dots of two with gaps of
 * two.
 */
const PARAGRAPH_RULE_DASHES: ReadonlyMap<BorderStyle, ReadonlyArray<number>> = new Map([
  ['dashed', [4, 4]],
  ['dotted', [1, 1]],
  ['dashSmallGap', [4, 1]],
  ['dashDot', [7, 3, 3, 3]],
  ['dashDotDot', [6, 2, 2, 2, 2, 2]],
]);

/**
 * A paragraph rule's pattern scaled to its width (PARAGRAPH_RULE_DASHES), and
 * the white Word paints its gaps in: over a cell shaded yellow the gaps of a
 * box's dashed and dotted rules are white (dash g0, g1). Spread into the rule's
 * BorderItem; nothing for a solid rule.
 *
 * @param style The rule's pattern.
 * @param widthPt How wide the rule is.
 * @returns The item's `dashPt` and `gapColorHex`, or nothing.
 */
export function paragraphRuleDash(
  style: BorderStyle | undefined,
  widthPt: number,
): { readonly dashPt?: ReadonlyArray<number>; readonly gapColorHex?: string } {
  const units = style !== undefined ? PARAGRAPH_RULE_DASHES.get(style) : undefined;
  if (!units || !(widthPt > 0)) return {};
  return { dashPt: units.map((u) => u * widthPt), gapColorHex: 'FFFFFF' };
}

/**
 * How far into its pattern (BorderItem.dashPt) a rule starts. Word counts a
 * paragraph rule's dashes from the page's left edge across and from its top
 * down: in dash f0–f4 a dash of every rule starts a whole number of periods
 * from there, across and down alike. A rule across is stroked from its left
 * end, one down from its top. A DrawingML rule (BorderItem.dashFromStart)
 * starts its pattern there instead.
 *
 * @param b The rule.
 * @returns The offset into the pattern at its start, in points.
 */
export function ruleDashPhase(b: BorderItem): number {
  if (b.dashFromStart) return 0;
  const period = (b.dashPt ?? []).reduce((sum, len) => sum + len, 0);
  if (!(period > 0)) return 0;
  const from = b.side === 'top' || b.side === 'bottom' ? b.x : b.y;
  return ((from % period) + period) % period;
}

/**
 * UAX #9 rule L2 over a line's tokens: the token indices in visual order. Each
 * token carries a single embedding level (the tokenizer split runs at level
 * boundaries), so reordering tokens is equivalent to reordering their
 * characters.
 *
 * Where Word keeps its paragraph's stretches apart (`Token.bidiStretch`), the
 * paragraph's own level stands between two of them, so that nothing of one is
 * reversed with the other above it: "ab" after "אב 12" marked `w:rtl` in a
 * `w:bidi` paragraph stands left of the "12", not right of it.
 *
 * @param line The laid-out line.
 * @returns Its token indices, left to right as they are drawn.
 */
export function lineVisualOrder(line: Line): Array<number> {
  const levels: Array<number> = [];
  // For each level, the token it stands for, or -1 between two stretches.
  const tokenAt: Array<number> = [];
  let stretch: BidiStretch | undefined;
  line.tokens.forEach((tok, i) => {
    const own = tok.bidiStretch;
    if (own !== undefined) {
      if (stretch !== undefined && own.index !== stretch.index) {
        levels.push(own.apartLevel ?? own.paragraphLevel);
        tokenAt.push(-1);
      }
      stretch = own;
    }
    levels.push(tok.bidiLevel);
    tokenAt.push(i);
  });
  return reorderVisual(levels)
    .map((k) => tokenAt[k]!)
    .filter((i) => i >= 0);
}

/**
 * Where each token of a line stands along it, as the writers set them: in the
 * order they are drawn, a justified line's spaces stretched.
 *
 * @param line The laid-out line.
 * @returns How far right of the line's origin each begins, by its index.
 */
export function tokenPlaces(line: Line): Array<number> {
  const extraPerSpace = computeJustifyExtra(line);
  const places: Array<number> = [];
  let x = 0;
  for (const i of lineReorders(line) ? lineVisualOrder(line) : line.tokens.keys()) {
    const tok = line.tokens[i]!;
    places[i] = x;
    x += tok.widthPt + (tok.kind === 'text' && tok.isSpace ? extraPerSpace : 0);
  }
  return places;
}

/**
 * Whether a line is drawn in an order of its own: a token of it runs right to
 * left, or it holds two stretches Word keeps apart in a right-to-left
 * paragraph, which it sets from the right (see {@link lineVisualOrder}).
 *
 * @param line The laid-out line.
 * @returns Whether {@link lineVisualOrder} may differ from the logical order.
 */
export function lineReorders(line: Line): boolean {
  let first: BidiStretch | undefined;
  for (const tok of line.tokens) {
    if (tok.bidiLevel % 2 === 1) return true;
    const own = tok.bidiStretch;
    if (own === undefined || own.paragraphLevel % 2 === 0) continue;
    if (first === undefined) first = own;
    else if (own.index !== first.index) return true;
  }
  return false;
}

/**
 * The extra width each space of a justified line takes — 0 for a line that is
 * not justified. The last line of a paragraph stays flush by convention: it is
 * never stretched, only pulled in where the breaker packed it past the measure.
 *
 * @param line The laid-out line.
 * @returns Points added to (or, squeezed, taken from) each space token.
 */
export function computeJustifyExtra(line: Line): number {
  const alignment = line.resolved.alignment;
  if (alignment !== 'both' && alignment !== 'distribute') return 0;
  // §17.3.1.13 — `distribute` justifies EVERY line, the last one included;
  // `both` leaves the last alone. para-adjust-distribute.docx sets one of each
  // and we wrote both flush left. Left alone means not STRETCHED: the breaker
  // weighed the last line with the same squeeze as the others, and one it
  // packed that tight is still pulled in, or it runs past the margin.
  const flush = line.noJustify === true || (line.isLastInParagraph && alignment !== 'distribute');
  // A space at the END of a line justifies nothing: there is no glyph after it
  // to push, and counted in it left the line short of the measure by its own
  // width. Word and LibreOffice both hang it past the margin instead.
  let last = line.tokens.length - 1;
  while (last >= 0 && line.tokens[last]!.kind === 'text' && line.tokens[last]!.isSpace) last--;
  let spaces = 0;
  let narrowest = Infinity;
  let spaceWidthPt = 0;
  let contentWidthPt = 0;
  for (let i = 0; i <= last; i++) {
    const tok = line.tokens[i]!;
    contentWidthPt += tok.widthPt;
    if (tok.kind !== 'text' || !tok.isSpace) continue;
    spaces++;
    // What a squeezed line may give up is its spaces' share, not a tab's.
    if (tok.tab !== true) spaceWidthPt += tok.widthPt;
    if (tok.widthPt < narrowest) narrowest = tok.widthPt;
  }
  if (spaces === 0) return 0;
  // Both ways. A line's spaces stretch to fill it out, and they SHRINK to pull
  // it in — the breaker weighs a line knowing it may squeeze each space by up
  // to {@link GLUE_SHRINK_RATIO}, so a line it packed that tight is one whose
  // natural width is over the measure. Drawn at that natural width it ran past
  // the right margin: IllustrativeCases.docx put three of its four opening
  // lines 1 to 10pt into the margin while the fourth sat short of it, which
  // reads as no justification at all.
  const extra = (line.availableWidthPt - contentWidthPt) / spaces;
  if (extra < 0) {
    // A line Word's squeeze broke may give up as much as the breaker counted
    // on — a share of every space it holds — and the last line of the
    // paragraph with the rest: Word pulls that one in too.
    if (line.spaceShrink !== undefined) {
      return Math.max(extra, -(spaceWidthPt * line.spaceShrink) / spaces);
    }
    return Math.max(extra, -narrowest * GLUE_SHRINK_RATIO);
  }
  return flush ? 0 : extra;
}

/**
 * Whether a line is ONE text matrix and a run of glyphs: nothing in it placed
 * on its own — a tab, a list marker's space, a stretched space, a picture, a
 * formula, a right-to-left run, a rise, a faked italic — and nothing drawn
 * beside its glyphs, a run's shading, a highlight or a rule. Only such a line
 * can be turned by its matrix alone; any other is placed token by token in
 * page space.
 *
 * @param line The laid-out line.
 * @returns True when a single text matrix sets the whole of it.
 */
export function settableInOneMatrix(line: Line): boolean {
  return (
    computeJustifyExtra(line) === 0 &&
    !lineReorders(line) &&
    line.tokens.every(
      (t) =>
        t.kind === 'text' &&
        t.tab !== true &&
        t.listMarkerSpace !== true &&
        t.gap !== true &&
        t.fill === undefined &&
        t.formCheckBox === undefined &&
        t.bidiLevel % 2 === 0 &&
        t.risePt === undefined &&
        t.synthetic?.italic !== true &&
        t.highlight !== true &&
        runBackgroundHex(t.resolvedRun) === undefined &&
        t.resolvedRun.underline === 'none' &&
        !t.resolvedRun.strike,
    )
  );
}

/** The contrast and brightness a picture is drawn through (§14.1.2.10, §20.1.8.42). */
export interface PictureWash {
  /** `@gain` — the contrast: 1 leaves the picture as it is. */
  readonly gain: number;
  /** `@blacklevel` — half the brightness: 0 leaves the picture as it is. */
  readonly black: number;
}

/**
 * §14.1.2.10 / §20.1.8.42 — a wash as the straight line it puts each channel
 * through, cut off at 0 and 1. Half the brightness goes on before the contrast
 * and half after: `out = (in - 0.5 + black) * gain + 0.5 + black`. Word for Mac
 * prints a grey ramp so at 25 pairs of the two, and LibreOffice does for an
 * `a:lum` (our probe wash15).
 *
 * @param wash The picture's wash.
 * @returns The line: `out = in * slope + offset`.
 */
export function washLine(wash: PictureWash): { slope: number; offset: number } {
  return { slope: wash.gain, offset: 0.5 * (1 - wash.gain) + wash.black * (1 + wash.gain) };
}

/**
 * A wash as the flat veil nearest to it, for a picture whose own samples cannot
 * be put through {@link washLine}: a colour `c` at opacity `a` over the picture
 * gives `in * (1 - a) + c * a`. It cannot go beyond white, so a washout comes
 * out darker than it should.
 *
 * @param wash The picture's wash, if it has one.
 * @returns The grey (0…1) and opacity of the veil laid over the picture, or
 *          nothing where a veil can do nothing.
 */
export function washVeil(
  wash: PictureWash | undefined,
): { alpha: number; grey: number } | undefined {
  if (!wash) return undefined;
  const alpha = 1 - wash.gain;
  if (!(alpha > 0.004)) return undefined;
  const { offset } = washLine(wash);
  return { alpha: Math.min(1, alpha), grey: Math.max(0, Math.min(1, offset / alpha)) };
}
