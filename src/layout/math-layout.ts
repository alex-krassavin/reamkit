// From-scratch math typesetting engine (ECMA-376 §22 OfficeMathML → boxes).
//
// layoutMath recursively turns a MathNode into a MathBox: a width plus ascent
// (above the baseline) and descent (below), and a flat list of positioned draw
// items in a LOCAL frame (origin = box left, baseline at y=0, y up). Ordinary
// symbols become glyph items (rendered from the font); structural elements
// (fraction rules now; radicals, big operators, stretchy delimiters later)
// become rule/path items drawn as vector graphics — so no math font is needed.
//
// Pure: text widths arrive through an injected measure fn, mirroring
// chart-geometry. The renderer maps variants to fonts and emits the items.

import type {
  MathAccent,
  MathBar,
  MathBorderBox,
  MathDelimiter,
  MathEqArray,
  MathFraction,
  MathFunc,
  MathGroupChr,
  MathLimit,
  MathMatrix,
  MathNary,
  MathNode,
  MathPhantom,
  MathRadical,
  MathRun,
  MathScript,
} from '@/core/document-model';
import type { PathSegment } from '@/core/vector';
import type { MathKind } from '@/layout/math-spacing';
import { mathChars } from '@/core/document-model/math-text';
import { isMathSign, mathKind, mathRoom } from '@/layout/math-spacing';
import {
  AXIS,
  RULE,
  accentMark,
  bigOperator,
  bracketHeight,
  bracketSign,
  isBar,
  rootSign,
  spanMark,
} from '@/layout/math-shapes';

/** Font variant a math glyph renders in (drives the auto-italic of letters). */
export type MathVariant = 'regular' | 'italic' | 'bold' | 'boldItalic';

/**
 * An ordinary symbol drawn from the font: a string positioned in the box's local
 * frame (origin = box left, baseline at `y = 0`, y up).
 */
export interface MathGlyphItem {
  readonly kind: 'glyph';
  readonly x: number;
  /** Baseline offset, up positive. */
  readonly y: number;
  readonly text: string;
  readonly variant: MathVariant;
  readonly sizePt: number;
}
/** A filled rectangle (fraction bars, accent rules); `(x, y)` is its bottom-left edge. */
export interface MathRuleItem {
  readonly kind: 'rule';
  readonly x: number;
  readonly y: number;
  readonly w: number;
  readonly h: number;
}
/**
 * A vector path drawn instead of a math-font glyph (radicals, stretchy
 * delimiters, big operators) — so no math font is needed.
 */
export interface MathPathItem {
  readonly kind: 'path';
  readonly segments: ReadonlyArray<PathSegment>;
  /** Present ⇒ stroked at this width. */
  readonly strokeWidthPt?: number;
  /** `true` ⇒ filled. */
  readonly fill?: boolean;
}
/** A positioned draw item in a {@link MathBox}'s local frame. */
export type MathDrawItem = MathGlyphItem | MathRuleItem | MathPathItem;

/**
 * A laid-out math box: a width plus ascent (above the baseline) and descent
 * (below), and a flat list of positioned {@link MathDrawItem}s in a LOCAL frame
 * (origin = box left, baseline at `y = 0`, y up).
 */
export interface MathBox {
  readonly width: number;
  readonly ascent: number;
  readonly descent: number;
  readonly items: ReadonlyArray<MathDrawItem>;
}

/** Injected text-measure: the advance width of `text` at `sizePt` in `variant`. */
export type MeasureMath = (text: string, sizePt: number, variant: MathVariant) => number;

/** How a formula is set. */
export interface MathCtx {
  /** The size of its characters, in points. */
  readonly sizePt: number;
  /**
   * Whether it stands on a line of its own (`m:oMathPara`): its sums and integrals are
   * large, with their limits over and under a sum, and the parts of a fraction are as
   * large as the formula. In a line of text they are the size of a script.
   */
  readonly own?: boolean;
}

/** The setting of a part of a formula. */
interface MathStyle extends Required<MathCtx> {
  /** The size of the formula itself. */
  readonly fullPt: number;
  /** How many times smaller it has become: a script, and a script's script. */
  readonly level: number;
  /** Whether operators are large here: in a formula of its own, not in a fraction's part. */
  readonly large: boolean;
  /** Whether an ampersand is a point the lines of an array are aligned at. */
  readonly aligned: boolean;
  /** Whether something is over it, as a root's rule is: what is raised rises less. */
  readonly cramped: boolean;
}

/** The sizes of a formula, its scripts and theirs, which grow no smaller. */
const LEVELS = [1, 0.73, 0.58] as const;

/** The setting of a script, a limit, or a part of a fraction in a line of text. */
function smaller(style: MathStyle, by = 1): MathStyle {
  const level = Math.min(style.level + by, 2);
  return { ...style, level, large: false, sizePt: style.fullPt * LEVELS[level]! };
}

/** A place a formula too long for its line may be broken at. */
interface MathBreak {
  /** How many of the items stand before it. */
  readonly items: number;
  /** Where what stands before it ends, and where what follows begins. */
  readonly end: number;
  readonly start: number;
  /** What reaches how far between the place before this one and this one. */
  readonly reach: MathReach;
  /** Whether a relation follows it: `=`, `<`, an arrow. */
  readonly relation?: true;
}

/** How far a stretch reaches over the baseline and under it. */
interface MathReach {
  readonly ascent: number;
  readonly descent: number;
}

const reachOf = (...of: ReadonlyArray<MathReach>): MathReach => ({
  ascent: Math.max(0, ...of.map((box) => box.ascent)),
  descent: Math.max(0, ...of.map((box) => box.descent)),
});

/** A part of a row, and the kind of its last character. */
interface MathPart extends MathBox {
  readonly last?: MathKind;
  readonly breaks?: ReadonlyArray<MathBreak>;
  /** The reach of what stands after the last of them. */
  readonly rest?: MathReach;
  /** Where its points of alignment are. */
  readonly marks?: ReadonlyArray<number>;
}

// What Word for Mac prints, in ems: Cambria Math of 24pt (probes fml1 and fml2).
/** The least step from a line of an array or a matrix to the next: Cambria Math's own line. */
const ROW_STEP = 1.1724;
/** The room after an operator with limits, and between a function and what it is of. */
const THIN = 3 / 18;
/** How wide a part left empty is: Word shows a dotted box there, and prints its room. */
const EMPTY_WIDTH = 0.918;

/**
 * How far the ink of a character reaches over the baseline and under it, in ems, by the
 * kind of its shape: with ascender or without, with descender or without.
 */
function inkOf(ch: string): readonly [ascent: number, descent: number] {
  if (/[acemnorsuvwxz\u03b1\u03b5\u03b9\u03ba\u03bd\u03bf\u03c0\u03c3-\u03c5\u03c9:]/u.test(ch))
    return [0.48, 0.01];
  if (/[gpqy\u03b3\u03b7\u03bc\u03c1\u03c2\u03c7]/u.test(ch)) return [0.48, 0.22];
  if (/[fj\u03b2\u03b6\u03be\u03c6\u03c8]/u.test(ch)) return [0.7, 0.22];
  if (/[\dt]/u.test(ch)) return [0.64, 0.01];
  if (/[A-Zbdhikl\u0391-\u03a9\u03b4\u03b8\u03bb!?\u2032-\u2034\u221e]/u.test(ch))
    return [0.7, 0.01];
  if (/[,;.\u2026]/u.test(ch))
    return [ch === ';' ? 0.48 : 0.12, ch === ',' || ch === ';' ? 0.14 : 0.01];
  if (/[=\u2212\u2248\u223c\u22ef]/u.test(ch)) return [0.42, 0];
  if (isMathSign(ch)) return [0.6, 0.04];
  return ch === ' ' ? [0, 0] : [0.72, 0.2];
}

/** Decompose a {@link MathVariant} into its independent bold / italic flags. */
export function variantStyle(v: MathVariant): { bold: boolean; italic: boolean } {
  return {
    bold: v === 'bold' || v === 'boldItalic',
    italic: v === 'italic' || v === 'boldItalic',
  };
}

const variantOf = (italic: boolean, bold: boolean): MathVariant =>
  bold ? (italic ? 'boldItalic' : 'bold') : italic ? 'italic' : 'regular';

// Auto-italic: Latin letters and Greek letters render italic in math by default.
function isAutoItalic(ch: string): boolean {
  return /[A-Za-z]/.test(ch) || (ch >= 'α' && ch <= 'ω') || (ch >= 'Α' && ch <= 'Ω');
}

// The characters of a run as they are drawn: a letter of Unicode's mathematical
// alphabets says its own weight and slant, any other has the run's. Letters alone
// slant.
function runChars(
  run: MathRun,
): ReadonlyArray<{ readonly text: string; readonly variant: MathVariant }> {
  return mathChars(run).map(({ text, italic, bold }) => ({
    text,
    variant: variantOf(
      italic ?? (!run.nor && run.italic !== false && isAutoItalic(text)),
      bold ?? run.bold ?? false,
    ),
  }));
}

/**
 * Recursively lay out an ECMA-376 §22 OfficeMath node into a {@link MathBox}.
 * Ordinary symbols become {@link MathGlyphItem}s (rendered from the font);
 * structural elements (fraction rules, radicals, big operators, stretchy
 * delimiters) become rule/path items drawn as vector graphics. Pure: text widths
 * arrive through the injected `measure` fn.
 *
 * @param node    The math tree node to lay out.
 * @param ctx     The layout context (em size).
 * @param measure The injected advance-width measurer.
 * @returns The positioned box; constructs added in later milestones render empty.
 */
export function layoutMath(node: MathNode, ctx: MathCtx, measure: MeasureMath): MathBox {
  const { width, ascent, descent, items } = layoutNode(node, styleOf(ctx), measure);
  return { width, ascent, descent, items };
}

const styleOf = ({ sizePt, own = false }: MathCtx): MathStyle => ({
  sizePt,
  own,
  fullPt: sizePt,
  level: 0,
  large: own,
  aligned: false,
  cramped: false,
});

/** A stretch of a formula a line may end after, and the room before the next. */
export interface MathPiece extends MathBox {
  readonly roomAfter: number;
  /** Whether it begins with a relation: `=`, `<`, an arrow. */
  readonly relation?: true;
}

/**
 * A formula in the stretches it may be broken into: after an operator or a relation in a
 * line of text, before one on a line of its own, and never within a part of it.
 *
 * @param node    The formula.
 * @param ctx     How it is set.
 * @param measure What a text is wide.
 */
export function layoutMathPieces(
  node: MathNode,
  ctx: MathCtx,
  measure: MeasureMath,
): ReadonlyArray<MathPiece> {
  const style = styleOf(ctx);
  const { breaks = [], rest, ...box } = layoutNode(node, style, measure);
  const cuts = breaks.filter((b) => b.items > 0 && b.items < box.items.length);
  return [...cuts, undefined].map((cut, k) => {
    const from = cuts[k - 1];
    const x = from?.start ?? 0;
    return {
      width: (cut?.end ?? box.width) - x,
      ...(cut?.reach ?? rest ?? reachOf(box)),
      items: shiftItems(box.items.slice(from?.items ?? 0, cut?.items), -x, 0),
      roomAfter: cut ? cut.start - cut.end : 0,
      ...(from?.relation ? { relation: true as const } : {}),
    };
  });
}

/** The box of a part, each kind of which has its own way of being set. */
function layoutNode(node: MathNode, ctx: MathStyle, measure: MeasureMath): MathPart {
  switch (node.type) {
    case 'run':
      return layoutRun(node, ctx, measure);
    case 'row':
      return layoutRow(node, ctx, measure);
    case 'fraction':
      return layoutFraction(node, ctx, measure);
    case 'script':
      return layoutScript(node, ctx, measure);
    case 'radical':
      return layoutRadical(node, ctx, measure);
    case 'nary':
      return layoutNary(node, ctx, measure);
    case 'func':
      return layoutFunc(node, ctx, measure);
    case 'limit':
      return layoutLimit(node, ctx, measure);
    case 'delimiter':
      return layoutDelimiter(node, ctx, measure);
    case 'matrix':
      return layoutMatrix(node, ctx, measure);
    case 'eqArr':
      return layoutEqArray(node, ctx, measure);
    case 'accent':
      return layoutAccent(node, ctx, measure);
    case 'borderBox':
      return layoutBorderBox(node, ctx, measure);
    case 'phantom':
      return layoutPhantom(node, ctx, measure);
    case 'bar':
      return layoutBar(node, ctx, measure);
    case 'groupChr':
      return layoutGroupChr(node, ctx, measure);
    default:
      // Constructs added in later milestones — render as empty until then.
      return emptyBox();
  }
}

const emptyBox = (): MathBox => ({ width: 0, ascent: 0, descent: 0, items: [] });

function layoutRun(
  run: MathRun,
  ctx: MathStyle,
  measure: MeasureMath,
  before?: MathKind,
): MathPart {
  const size = ctx.sizePt;
  const chars = runChars(run);
  if (chars.length === 0) return emptyBox();
  let last = before;
  // The kind of each character, and the room before it.
  const set = chars.map(({ text }, k): { readonly kind?: MathKind; readonly room: number } => {
    // A typed space is as wide as it is, and leaves the room beside it alone; a point of
    // alignment is not drawn.
    if (text === ' ' || (ctx.aligned && text === '&')) return { room: 0 };
    const kind = run.nor ? 'ord' : mathKind(text, last, chars[k - 1]?.text, chars[k + 1]?.text);
    const room = ctx.level > 0 ? 0 : mathRoom(last, kind) * size;
    last = kind;
    return { kind, room };
  });
  const items: Array<MathDrawItem> = [];
  const breaks: Array<MathBreak> = [];
  const marks: Array<number> = [];
  let x = 0;
  // Where the stretch after the last place to break at begins, and its reach.
  let from = 0;
  const inks = chars.map(({ text }): MathReach => {
    const [over, under] = ctx.aligned && text === '&' ? [0, 0] : inkOf(text);
    return { ascent: over * size, descent: under * size };
  });
  let kindBefore = before;
  // Neighbours in one face with no room between them are one text.
  let text = '';
  const flush = (variant: MathVariant): void => {
    if (text === '') return;
    items.push({ kind: 'glyph', x, y: 0, text, variant, sizePt: size });
    x += measure(text, size, variant);
    text = '';
  };
  const breaksAt = (kind: MathKind | undefined): boolean => kind === 'binary' || kind === 'rel';
  chars.forEach(({ text: ch, variant }, k) => {
    const { kind, room } = set[k]!;
    if (ctx.aligned && ch === '&') {
      if (k > 0) flush(chars[k - 1]!.variant);
      marks.push(x);
      return;
    }
    if (k > 0 && (room > 0 || variant !== chars[k - 1]!.variant)) flush(chars[k - 1]!.variant);
    // On a line of its own a formula is broken before an operator, in a text after it.
    if (room > 0 && breaksAt(ctx.own ? kind : kindBefore)) {
      breaks.push({
        items: items.length,
        end: x,
        start: x + room,
        reach: reachOf(...inks.slice(from, k)),
        ...(kind === 'rel' ? { relation: true as const } : {}),
      });
      from = k;
    }
    kindBefore = kind ?? kindBefore;
    x += room;
    text += ch;
  });
  flush(chars[chars.length - 1]!.variant);
  return {
    width: x,
    ...reachOf(...inks),
    items,
    breaks,
    rest: reachOf(...inks.slice(from)),
    marks,
    ...(last ? { last } : {}),
  };
}

function layoutRow(
  node: { readonly children: ReadonlyArray<MathNode> },
  ctx: MathStyle,
  measure: MeasureMath,
  before?: MathKind,
): MathPart {
  let x = 0;
  let last = before;
  let rest: MathReach = { ascent: 0, descent: 0 };
  const items: Array<MathDrawItem> = [];
  const breaks: Array<MathBreak> = [];
  const marks: Array<number> = [];
  for (const child of node.children) {
    const box = layoutPart(child, ctx, measure, last);
    last = box.last ?? last;
    for (const b of box.breaks ?? []) {
      breaks.push({
        items: items.length + b.items,
        end: x + b.end,
        start: x + b.start,
        reach: reachOf(rest, b.reach),
        ...(b.relation ? { relation: true as const } : {}),
      });
      rest = { ascent: 0, descent: 0 };
    }
    rest = reachOf(rest, box.rest ?? box);
    for (const mark of box.marks ?? []) marks.push(x + mark);
    for (const it of shiftItems(box.items, x, 0)) items.push(it);
    x += box.width;
  }
  return {
    width: x,
    ...reachOf(rest, ...breaks.map((b) => b.reach)),
    items,
    breaks,
    rest,
    marks,
    ...(last ? { last } : {}),
  };
}

// A part of a row where it stands: the characters of a run look at what is
// beside them; any other part is an operand, but for an operator with a script,
// a limit or a text over it, which stays one.
function layoutPart(
  node: MathNode,
  ctx: MathStyle,
  measure: MeasureMath,
  before: MathKind | undefined,
): MathPart {
  if (node.type === 'run') return layoutRun(node, ctx, measure, before);
  if (node.type === 'row') return layoutRow(node, ctx, measure, before);
  const { width, ascent, descent, items } = layoutNode(node, { ...ctx, aligned: false }, measure);
  const box: MathBox = { width, ascent, descent, items };
  if (items.length === 0 && width === 0) return box;
  const sign = operatorOf(node);
  const kind = sign
    ? mathKind(sign, before, undefined, undefined)
    : node.type === 'fraction' && !node.slanted
      ? 'inner'
      : 'ord';
  const room = ctx.level > 0 ? 0 : mathRoom(before, kind) * ctx.sizePt;
  if (room === 0) return { ...box, last: kind };
  return {
    ...box,
    width: room + width,
    items: shiftItems(items, room, 0),
    last: kind,
    // The room of an operator beside it is a place to break the line as one within a run.
    ...(!ctx.own && (before === 'binary' || before === 'rel')
      ? { breaks: [{ items: 0, end: 0, start: room, reach: { ascent: 0, descent: 0 } }] }
      : {}),
  };
}

/** A part of a construct: a row of its own, or, left empty, the room of a placeholder. */
function layoutArgument(node: MathNode, ctx: MathStyle, measure: MeasureMath): MathPart {
  if (node.type === 'row' && node.children.length === 0)
    return { width: EMPTY_WIDTH * ctx.sizePt, ascent: 0.79 * ctx.sizePt, descent: 0, items: [] };
  return layoutNode(node, { ...ctx, aligned: false }, measure);
}

function operatorOf(node: MathNode): string | undefined {
  switch (node.type) {
    case 'groupChr':
      return mathKind(node.char, 'ord', undefined, undefined) === 'rel' ? node.char : undefined;
    case 'script':
    case 'limit':
    case 'accent':
    case 'bar':
      return operatorOf(node.base);
    case 'row':
      return node.children.length === 1 ? operatorOf(node.children[0]!) : undefined;
    case 'run': {
      const [only, more] = mathChars(node);
      return only && !more && !node.nor ? only.text : undefined;
    }
    default:
      return undefined;
  }
}

// How far the parts of a fraction stand from the baseline, and the least gap to its
// rule: on a line of its own, and in a line of text or in another fraction. The last two
// are a stack without a rule, and the least gap between its parts.
const FRACTION = { up: 0.59, down: 0.5, gap: 0.06, stackUp: 0.46, stackDown: 0.38, stackGap: 0.18 };
// Without a rule on a line of its own: not measured.
const LARGE_FRACTION = {
  up: 0.76,
  down: 0.67,
  gap: 0.12,
  stackUp: 0.76,
  stackDown: 0.67,
  stackGap: 0.42,
};

function layoutFraction(node: MathFraction, ctx: MathStyle, measure: MeasureMath): MathBox {
  if (node.slanted) return layoutSlanted(node, node.slanted, ctx, measure);
  const size = ctx.sizePt;
  const part = ctx.own ? { ...ctx, large: false } : smaller(ctx);
  const num = layoutArgument(node.num, part, measure);
  // Under a rule as under a root's: The TeXbook's, measured under a root alone.
  const den = layoutArgument(node.den, { ...part, cramped: true }, measure);
  const width = Math.max(num.width, den.width);
  const at = ctx.large ? LARGE_FRACTION : FRACTION;
  const [axis, rule] = [AXIS * size, RULE * size];
  let up: number;
  let down: number;
  if (node.barless) {
    [up, down] = [at.stackUp * size, at.stackDown * size];
    const lacks = at.stackGap * size - (up - num.descent - (den.ascent - down));
    if (lacks > 0) [up, down] = [up + lacks / 2, down + lacks / 2];
  } else {
    up = Math.max(at.up * size, axis + rule / 2 + at.gap * size + num.descent);
    down = Math.max(at.down * size, den.ascent + at.gap * size + rule / 2 - axis);
  }
  return {
    width,
    ascent: Math.max(up + num.ascent, axis),
    descent: Math.max(down + den.descent, -axis),
    items: [
      ...shiftItems(num.items, (width - num.width) / 2, up),
      ...shiftItems(den.items, (width - den.width) / 2, -down),
      ...(node.barless
        ? []
        : [{ kind: 'rule' as const, x: 0, y: axis - rule / 2, w: width, h: Math.max(rule, 0.5) }]),
    ],
  };
}

// A fraction set along a solidus: on the line, or the first part raised and the second
// lowered, and both reaching over the solidus' ends.
function layoutSlanted(
  node: MathFraction,
  type: 'lin' | 'skw',
  ctx: MathStyle,
  measure: MeasureMath,
): MathBox {
  const size = ctx.sizePt;
  const num = layoutArgument(node.num, ctx, measure);
  const den = layoutArgument(node.den, ctx, measure);
  const skewed = type === 'skw';
  const [up, down] = skewed ? [0.33 * size, 0.45 * size] : [0, 0];
  const ascent = Math.max(num.ascent + up, den.ascent - down, 0.745 * size);
  const descent = Math.max(num.descent - up, den.descent + down, 0.165 * size);
  const [top, foot] = skewed ? [ascent - 0.05 * size, 0.08 * size - descent] : [ascent, -descent];
  const lean = Math.min(0.48 * (top - foot), 0.9 * size);
  const beside = skewed ? -0.055 * size : 0.04 * size;
  const x = num.width + beside;
  return {
    width: x + lean + beside + den.width,
    ascent,
    descent,
    items: [
      ...shiftItems(num.items, 0, up),
      {
        kind: 'path',
        segments: [
          { op: 'move', x, y: foot },
          { op: 'line', x: x + lean, y: top },
        ],
        strokeWidthPt: Math.max(RULE * size, 0.5),
      },
      ...shiftItems(den.items, x + lean + beside, -down),
    ],
  };
}

/**
 * How far a base's scripts stand from its baseline, in points: over a letter always the
 * same; at anything taller, a little within its top and past its foot. Where both would
 * come closer to each other than a seventh of an em, each gives way by half.
 */
function scriptShifts(
  base: { readonly ascent: number; readonly descent: number; readonly letter: boolean },
  sup: MathBox | undefined,
  sub: MathBox | undefined,
  { sizePt: size, cramped }: MathStyle,
): { readonly up: number; readonly down: number } {
  let up = (cramped ? 0.3 : 0.37) * size;
  let down = 0.2 * size;
  if (!base.letter) {
    up = Math.max(up, base.ascent - 0.217 * size);
    down = Math.max(down, base.descent + 0.157 * size);
  }
  if (sup && sub) {
    const lacks = 0.147 * size - (up - sup.descent - (sub.ascent - down));
    if (lacks > 0) return { up: up + lacks / 2, down: down + lacks / 2 };
  }
  return { up, down };
}

/** Whether a base takes its scripts as a letter does: letters, and brackets no larger. */
function isLetter(node: MathNode, box: MathBox, size: number): boolean {
  if (node.type === 'run') return true;
  if (node.type === 'row')
    return node.children.length === 1 && isLetter(node.children[0]!, box, size);
  return node.type === 'delimiter' && box.ascent <= 0.8 * size && box.descent <= 0.26 * size;
}

// m:sSup / m:sSub / m:sSubSup / m:sPre — a base with sub/superscripts.
function layoutScript(node: MathScript, ctx: MathStyle, measure: MeasureMath): MathBox {
  const size = ctx.sizePt;
  const base = layoutArgument(node.base, ctx, measure);
  const sup = node.sup && layoutArgument(node.sup, smaller(ctx), measure);
  const sub = node.sub && layoutArgument(node.sub, smaller(ctx), measure);
  const letter = isLetter(node.base, base, size);
  const { up, down } = scriptShifts({ ...base, letter }, sup, sub, ctx);
  // A letter leans into the room of what is raised beside it.
  const kern = !node.pre && letter && node.base.type !== 'delimiter' ? 0.05 * size : 0;
  const scripts = Math.max(sup ? kern + sup.width : 0, sub?.width ?? 0);
  const baseX = node.pre ? scripts : 0;
  const x = node.pre ? 0 : base.width;
  return {
    width: base.width + scripts + (node.pre ? 0 : 0.04 * size),
    ascent: Math.max(base.ascent, sup ? up + sup.ascent : 0, sub ? sub.ascent - down : 0),
    descent: Math.max(base.descent, sub ? down + sub.descent : 0, sup ? sup.descent - up : 0),
    items: [
      ...shiftItems(base.items, baseX, 0),
      ...(sup ? shiftItems(sup.items, x + kern, up) : []),
      ...(sub ? shiftItems(sub.items, x, -down) : []),
    ],
  };
}

// m:rad — a root, whose degree stands on the sign's shoulder.
function layoutRadical(node: MathRadical, ctx: MathStyle, measure: MeasureMath): MathBox {
  const size = ctx.sizePt;
  const inside = layoutArgument(node.radicand, { ...ctx, cramped: true }, measure);
  const sign = rootSign(inside, size);
  const degree = node.degree && layoutNode(node.degree, smaller(ctx, 2), measure);
  const x = degree ? Math.max(0, degree.width - 0.238 * size) : 0;
  const up = 0.655 * sign.height - sign.descent;
  return {
    width: x + sign.width,
    ascent: Math.max(sign.ascent + 0.05 * size, degree ? up + degree.ascent : 0),
    descent: Math.max(sign.descent, inside.descent),
    items: [
      ...(degree ? shiftItems(degree.items, 0.075 * size, up) : []),
      ...shiftItems(sign.items, x, 0),
      ...shiftItems(inside.items, x + sign.insideX, 0),
    ],
  };
}

/** How far over the top of a base, and under its foot, the text set there is. */
function limitShifts(
  base: { readonly ascent: number; readonly descent: number },
  over: MathBox | undefined,
  under: MathBox | undefined,
  size: number,
): { readonly up: number; readonly down: number } {
  return {
    up: base.ascent + 0.25 * size + (over?.descent ?? 0),
    down: base.descent + Math.max(0.6 * size, (under?.ascent ?? 0) + 0.1 * size),
  };
}

/** The operators whose limits stand over and under them, where the file does not say. */
const SUM_LIKE = new Set(['∑', '∏', '∐', '⋃', '⋂', '⋁', '⋀', '⨀', '⨁', '⨂']);

function layoutNary(node: MathNary, ctx: MathStyle, measure: MeasureMath): MathBox {
  const size = ctx.sizePt;
  const op = bigOperator(node.op, size, ctx.large, measure);
  const sub = node.sub && layoutArgument(node.sub, smaller(ctx), measure);
  const sup = node.sup && layoutArgument(node.sup, smaller(ctx), measure);
  const body = layoutArgument(node.body, ctx, measure);
  // In a line of text limits stand beside their operator, whatever is asked for.
  const stacked =
    ctx.large && (node.limLoc === 'undOvr' || (node.limLoc === undefined && SUM_LIKE.has(node.op)));
  const { up, down } = stacked
    ? limitShifts(op, sup, sub, size)
    : scriptShifts({ ...op, letter: !ctx.large && !op.integral }, sup, sub, ctx);
  // An integral leans: its upper limit stands further right than its lower one.
  const [supX, subX] = stacked
    ? [(op.width + op.lean - (sup?.width ?? 0)) / 2, (op.width - op.lean - (sub?.width ?? 0)) / 2]
    : [op.width, op.width - op.lean];
  const left = Math.min(0, sup ? supX : 0, sub ? subX : 0);
  const right = Math.max(op.width, sup ? supX + sup.width : 0, sub ? subX + sub.width : 0);
  const bodyX = right - left + THIN * size;
  return {
    width: bodyX + body.width,
    ascent: Math.max(op.ascent, body.ascent, sup ? up + sup.ascent : 0),
    descent: Math.max(op.descent, body.descent, sub ? down + sub.descent : 0),
    items: [
      ...shiftItems(op.items, -left, 0),
      ...(sup ? shiftItems(sup.items, supX - left, up) : []),
      ...(sub ? shiftItems(sub.items, subX - left, -down) : []),
      ...shiftItems(body.items, bodyX, 0),
    ],
  };
}

// m:func — a function name then a thin space then its argument.
function layoutFunc(node: MathFunc, ctx: MathStyle, measure: MeasureMath): MathBox {
  const name = layoutArgument(node.name, ctx, measure);
  const body = layoutArgument(node.body, ctx, measure);
  const x = name.width + THIN * ctx.sizePt;
  return {
    width: x + body.width,
    ascent: Math.max(name.ascent, body.ascent),
    descent: Math.max(name.descent, body.descent),
    items: [...name.items, ...shiftItems(body.items, x, 0)],
  };
}

// m:limLow / m:limUpp — a limit centred below/above the base.
function layoutLimit(node: MathLimit, ctx: MathStyle, measure: MeasureMath): MathBox {
  const base = layoutArgument(node.base, ctx, measure);
  const lim = layoutArgument(node.lim, smaller(ctx), measure);
  const width = Math.max(base.width, lim.width);
  const low = node.pos === 'low';
  const { up, down } = limitShifts(base, lim, lim, ctx.sizePt);
  const y = low ? -down : up;
  return {
    width,
    ascent: Math.max(base.ascent, y + lim.ascent),
    descent: Math.max(base.descent, lim.descent - y),
    items: [
      ...shiftItems(base.items, (width - base.width) / 2, 0),
      ...shiftItems(lim.items, (width - lim.width) / 2, y),
    ],
  };
}

/** Whether a part is itself in brackets, and nothing else. */
const isBracketed = (node: MathNode): boolean =>
  node.type === 'delimiter' ||
  (node.type === 'row' && node.children.length === 1 && isBracketed(node.children[0]!));

function layoutDelimiter(node: MathDelimiter, ctx: MathStyle, measure: MeasureMath): MathBox {
  const size = ctx.sizePt;
  const boxes = node.children.map((child) => layoutArgument(child, ctx, measure));
  let ascent = Math.max(0, ...boxes.map((box) => box.ascent));
  let descent = Math.max(0, ...boxes.map((box) => box.descent));
  const height = bracketHeight(ascent, descent, size, node.children.some(isBracketed));

  const items: Array<MathDrawItem> = [];
  let x = 0;
  const put = (box: MathBox): void => {
    for (const it of shiftItems(box.items, x, 0)) items.push(it);
    x += box.width;
    ascent = Math.max(ascent, box.ascent);
    descent = Math.max(descent, box.descent);
  };
  const room = (from: MathKind, to: MathKind): void => {
    if (ctx.level === 0) x += mathRoom(from, to) * size;
  };
  const kindOf = (child: MathNode | undefined): MathKind =>
    child?.type === 'fraction' ||
    (child?.type === 'row' && child.children.length === 1 && child.children[0]!.type === 'fraction')
      ? 'inner'
      : 'ord';
  // §22.1.2.95 m:sepChr — a bar where none is named. A bar grows with the brackets,
  // any other separator is set as in a row: a comma has room after it.
  const { sepChr = '\u2502' } = node;
  put(bracketSign(node.begChr, height, size, measure));
  boxes.forEach((box, k) => {
    if (k > 0 && sepChr !== '') {
      const kind = isBar(sepChr) ? 'ord' : mathKind(sepChr, 'ord', undefined, undefined);
      room(kindOf(node.children[k - 1]), kind);
      put(
        isBar(sepChr)
          ? bracketSign(sepChr, height, size, measure)
          : layoutRun({ type: 'run', text: sepChr }, ctx, measure),
      );
      room(kind, kindOf(node.children[k]));
    }
    put(box);
  });
  put(bracketSign(node.endChr, height, size, measure));
  return { width: x, ascent, descent, items };
}

/**
 * The lines of a matrix or an array about the axis: how far each stands over the
 * baseline. A line follows another at a line of the face, or further where they would
 * come closer than a third of an em.
 */
function stackRows(
  rows: ReadonlyArray<{ readonly ascent: number; readonly descent: number }>,
  size: number,
): { readonly at: ReadonlyArray<number>; readonly ascent: number; readonly descent: number } {
  let y = 0;
  const from = rows.map((row, k) => {
    const above = rows[k - 1];
    if (above) y -= Math.max(ROW_STEP * size, above.descent + row.ascent + 0.32 * size);
    return y;
  });
  const top = rows[0]?.ascent ?? 0;
  const foot = y - (rows[rows.length - 1]?.descent ?? 0);
  const lift = AXIS * size - (top + foot) / 2;
  return { at: from.map((row) => row + lift), ascent: top + lift, descent: -(foot + lift) };
}

// m:m — a matrix: its columns centred, an em apart.
function layoutMatrix(node: MathMatrix, ctx: MathStyle, measure: MeasureMath): MathBox {
  const size = ctx.sizePt;
  const rows = node.rows.map((row) => row.map((cell) => layoutArgument(cell, ctx, measure)));
  const widths: Array<number> = [];
  for (const row of rows)
    row.forEach((box, k) => (widths[k] = Math.max(widths[k] ?? 0, box.width)));
  const lefts = widths.map((_, k) => widths.slice(0, k).reduce((sum, w) => sum + w + size, 0));
  const { at, ...box } = stackRows(
    rows.map((row) => reachOf(...row)),
    size,
  );
  return {
    ...box,
    width: (lefts[lefts.length - 1] ?? 0) + (widths[widths.length - 1] ?? 0),
    items: rows.flatMap((row, r) =>
      row.flatMap((cell, k) =>
        shiftItems(cell.items, lefts[k]! + (widths[k]! - cell.width) / 2, at[r]!),
      ),
    ),
  };
}

// m:eqArr — lines one under another, each centred, or, where they hold ampersands, set so
// that the first of each line are above one another. What stands between that one and the
// next is flushed left, what follows the next right, and so on by turns.
function layoutEqArray(node: MathEqArray, ctx: MathStyle, measure: MeasureMath): MathBox {
  const rows = node.rows.map((row) =>
    row.type === 'row' && row.children.length === 0
      ? layoutArgument(row, ctx, measure)
      : layoutNode(row, { ...ctx, aligned: true }, measure),
  );
  const { at, ...box } = stackRows(rows, ctx.sizePt);
  // Each line's stretches between its points, and the column each stretch has.
  const stops = rows.map((row) => [0, ...(row.marks ?? []), row.width]);
  const columns: Array<number> = [];
  for (const row of stops)
    if (row.length > 2)
      for (let k = 0; k + 1 < row.length; k++)
        columns[k] = Math.max(columns[k] ?? 0, row[k + 1]! - row[k]!);
  const total = columns.reduce((sum, w) => sum + w, 0);
  const width = Math.max(total, ...rows.map((row) => row.width));
  return {
    ...box,
    width,
    items: rows.flatMap((row, r) => {
      const points = stops[r]!;
      if (points.length === 2) return shiftItems(row.items, (width - row.width) / 2, at[r]!);
      // Where each stretch goes from where it was set.
      let left = (width - total) / 2;
      const moves = columns.slice(0, points.length - 1).map((column, k) => {
        const own = points[k + 1]! - points[k]!;
        const move = left + (k % 2 === 0 ? column - own : 0) - points[k]!;
        left += column;
        return move;
      });
      return row.items.flatMap((item) => {
        const x = itemX(item);
        const k = points.findIndex((stop, i) => i > 0 && x < stop - 1e-6);
        return shiftItems([item], moves[(k < 0 ? points.length - 1 : k) - 1]!, at[r]!);
      });
    }),
  };
}

/** Where an item begins. */
function itemX(item: MathDrawItem): number {
  if (item.kind !== 'path') return item.x;
  return Math.min(...item.segments.flatMap((s) => (s.op === 'close' ? [] : [s.x])));
}

// §22.1.2.2 m:accPr — the mark over a base: as wide as the base where it is a
// rule or an arrow, no wider than a letter where it is a letter's accent.
function layoutAccent(node: MathAccent, ctx: MathStyle, measure: MeasureMath): MathBox {
  const base = layoutArgument(node.base, ctx, measure);
  const mark = accentMark(node.char, base.width, ctx.sizePt, measure);
  const y = base.ascent + (mark.gap ?? 0.05) * ctx.sizePt;
  return {
    width: base.width,
    ascent: y + mark.height,
    descent: base.descent,
    items: [...base.items, ...shiftItems(mark.items, base.width / 2, y)],
  };
}

function layoutBar(node: MathBar, ctx: MathStyle, measure: MeasureMath): MathBox {
  const base = layoutArgument(node.base, ctx, measure);
  const size = ctx.sizePt;
  const [rule, gap] = [Math.max(RULE * size, 0.5), 0.17 * size];
  const over = node.pos === 'top';
  const y = over ? base.ascent + gap : -base.descent - gap - rule;
  return {
    width: base.width,
    ascent: over ? y + rule : base.ascent,
    descent: over ? base.descent : -y,
    items: [...base.items, { kind: 'rule', x: 0, y, w: base.width, h: rule }],
  };
}

// m:borderBox — rules about the base at a little distance, and strokes from edge
// to edge of the frame, drawn or not.
function layoutBorderBox(node: MathBorderBox, ctx: MathStyle, measure: MeasureMath): MathBox {
  const base = layoutArgument(node.base, ctx, measure);
  const size = ctx.sizePt;
  const thick = Math.max(0.05 * size, 0.6);
  const has = (side: 'top' | 'bot' | 'left' | 'right'): boolean => !node.open?.includes(side);
  const pad = (side: 'top' | 'bot' | 'left' | 'right'): number => (has(side) ? 0.23 * size : 0);
  const width = pad('left') + base.width + pad('right');
  const top = base.ascent + pad('top');
  const foot = -base.descent - pad('bot');
  const rule = (x: number, y: number, w: number, h: number): MathDrawItem => ({
    kind: 'rule',
    x,
    y,
    w,
    h,
  });
  const strokes = (node.strikes ?? []).map((stroke): MathDrawItem => {
    if (stroke === 'h') return rule(0, (top + foot) / 2 - thick / 2, width, thick);
    if (stroke === 'v') return rule(width / 2 - thick / 2, foot, thick, top - foot);
    const [from, to] = stroke === 'bltr' ? [foot, top] : [top, foot];
    return {
      kind: 'path',
      segments: [
        { op: 'move', x: 0, y: from },
        { op: 'line', x: width, y: to },
      ],
      strokeWidthPt: thick,
    };
  });
  return {
    width,
    ascent: top,
    descent: -foot,
    items: [
      ...shiftItems(base.items, pad('left'), 0),
      ...(has('top') ? [rule(0, top - thick, width, thick)] : []),
      ...(has('bot') ? [rule(0, foot, width, thick)] : []),
      ...(has('left') ? [rule(0, foot, thick, top - foot)] : []),
      ...(has('right') ? [rule(width - thick, foot, thick, top - foot)] : []),
      ...strokes,
    ],
  };
}

// m:phant — the base's room without the base, or the base without some of its room.
function layoutPhantom(node: MathPhantom, ctx: MathStyle, measure: MeasureMath): MathBox {
  const base = layoutArgument(node.base, ctx, measure);
  const zero = new Set(node.zero);
  return {
    width: zero.has('width') ? 0 : base.width,
    ascent: zero.has('ascent') ? 0 : base.ascent,
    descent: zero.has('descent') ? 0 : base.descent,
    items: node.hidden ? [] : base.items,
  };
}

// §22.1.2.42 m:groupChrPr — m:pos puts the character over its base or under it,
// and m:vertJc says which end of the two stands on the baseline: with the base's
// (the default) the text stays on its line, with the character's own the
// character does, as an arrow with a word over it.
function layoutGroupChr(node: MathGroupChr, ctx: MathStyle, measure: MeasureMath): MathBox {
  const size = ctx.sizePt;
  const over = node.pos === 'top';
  if (!node.onChar) {
    const base = layoutArgument(node.base, ctx, measure);
    const mark = spanMark(node.char, base.width, size, measure);
    // An arrow stands as close under its text as over it, the others further off.
    const under = isMathSign(node.char) ? 0.065 : 0.155;
    const y = over ? base.ascent + 0.06 * size : -base.descent - under * size - mark.height;
    return {
      width: base.width,
      ascent: Math.max(base.ascent, y + mark.height),
      descent: Math.max(base.descent, -y),
      items: [...base.items, ...shiftItems(mark.items, base.width / 2, y)],
    };
  }
  // The character lies on the axis, where a relation of its own would, and its text is a
  // script over it or under it.
  const text = layoutArgument(node.base, smaller(ctx), measure);
  const mark = spanMark(node.char, text.width, size, measure);
  const y = AXIS * size - mark.height / 2;
  const [top, foot] = [y + mark.height, -y];
  // The same over an arrow, a double one and a sign that does not stretch.
  const lift = over
    ? -Math.max(0.58 * size, foot + 0.07 * size + text.ascent)
    : Math.max(0.78 * size, top + 0.07 * size + text.descent);
  return {
    width: text.width,
    ascent: Math.max(top, lift + text.ascent),
    descent: Math.max(foot, text.descent - lift),
    items: [...shiftItems(text.items, 0, lift), ...shiftItems(mark.items, text.width / 2, y)],
  };
}

/** Translate every item in a box by `(dx, dy)`, returning shifted copies. */
export function shiftItems(
  items: ReadonlyArray<MathDrawItem>,
  dx: number,
  dy: number,
): Array<MathDrawItem> {
  return items.map((it) => {
    if (it.kind === 'glyph') return { ...it, x: it.x + dx, y: it.y + dy };
    if (it.kind === 'rule') return { ...it, x: it.x + dx, y: it.y + dy };
    return { ...it, segments: it.segments.map((s) => shiftSegment(s, dx, dy)) };
  });
}

function shiftSegment(s: PathSegment, dx: number, dy: number): PathSegment {
  switch (s.op) {
    case 'move':
    case 'line':
      return { ...s, x: s.x + dx, y: s.y + dy };
    case 'cubic':
      return {
        ...s,
        x1: s.x1 + dx,
        y1: s.y1 + dy,
        x2: s.x2 + dx,
        y2: s.y2 + dy,
        x: s.x + dx,
        y: s.y + dy,
      };
    case 'close':
      return s;
  }
}

/**
 * What a formula draws with a face: the text of each of its glyph items and the
 * variant it is set in, for the subset of that face.
 */
export function mathGlyphs(node: MathNode): ReadonlyArray<Pick<MathGlyphItem, 'text' | 'variant'>> {
  return layoutMath(node, { sizePt: 1 }, () => 0).items.filter((it) => it.kind === 'glyph');
}
