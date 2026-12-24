// Knuth & Plass "Breaking Paragraphs into Lines" (Software—Practice and
// Experience, 1981). Total-fit dynamic programming over a stream of
// box/glue/penalty items.
//
// We deviate from the canonical paper in two minor ways:
//   - Only one fitness class transition penalty (γ) — matches TeX's defaults.
//   - Shrink ignored when stretch suffices; underset lines (r < -1) are
//     dropped from the active set rather than retried with shrink, since our
//     pipeline never asks for negative stretch.

/** A box: unbreakable content (a word or glyph cluster) of fixed `width`. */
export interface BoxItem {
  readonly type: 'box';
  readonly width: number;
  /**
   * How far a space that ends it can contract, for the first-fit breaker alone; a penalty
   * after the box that takes that space away (a negative width) takes this too.
   */
  readonly shrink?: number;
}

/** Glue: flexible inter-word space, a candidate breakpoint after a {@link BoxItem}. */
export interface GlueItem {
  readonly type: 'glue';
  /** Natural width. */
  readonly width: number;
  /** How far it can expand (positive). */
  readonly stretch: number;
  /** How far it can contract (positive). */
  readonly shrink: number;
}

/** A penalty: an optional breakpoint with a cost (e.g. a hyphenation point). */
export interface PenaltyItem {
  readonly type: 'penalty';
  /** Width added if the break is taken here (e.g. the hyphen char). */
  readonly width: number;
  /** Break cost: negative = forced, `+Infinity` = forbidden. */
  readonly penalty: number;
  /** True for hyphenation points — two flagged breaks in a row are penalized. */
  readonly flagged: boolean;
}

/** One item in the box/glue/penalty stream {@link breakLines} consumes. */
export type Item = BoxItem | GlueItem | PenaltyItem;

/**
 * The natural width of the line that runs from item `start` up to a break at
 * item `breakAt` — the penalty there included, as the breakers count it — for
 * a line whose items are not simply the sum of their widths. A tab is one: how
 * far it reaches depends on where its line begins. Undefined leaves the line
 * to the sum; `Infinity` is a line that cannot be.
 */
export type LineMeasure = (start: number, breakAt: number, line: number) => number | undefined;

/** The output of {@link breakLines}: where each line breaks and how it stretches. */
export interface BreakResult {
  /**
   * Indices into `items[]` where the line breaks happen (the last index is also
   * the final forced break / sentinel penalty).
   */
  readonly breaks: ReadonlyArray<number>;
  /**
   * Per-line adjustment ratio in `[-1, ∞]`. Used by the layout consumer to
   * distribute extra space across the glues on each line. `+Infinity` marks a
   * line short of the measure with no glue to stretch — one total-fit cannot
   * rate. A chosen line like that means EVERY way to break the paragraph had
   * one (a finite answer would have won), so the breaks are a tie-break among
   * equally infinite answers, not an optimum.
   */
  readonly ratios: ReadonlyArray<number>;
}

// Tuning knobs — match TeX's defaults closely enough for our needs.
/** A penalty `≤` this forces a break here; writers push the paragraph-final break with it. */
export const FORCED_BREAK = -10_000;
/** A penalty `≥` this forbids a break here (shared with the greedy breaker). */
export const FORBIDDEN_BREAK = 10_000;
const LINE_PENALTY = 10; // α — extra demerits per line
const FITNESS_PENALTY = 100; // γ — adjacent-line fitness mismatch
const FLAGGED_PENALTY = 100; // π — two flagged breakpoints in a row
// Max acceptable adjustment ratio for non-forced breaks. TeX's default is
// roughly equivalent to ratio ~ 1.3 (badness ≤ 200). We're more permissive
// because our paragraphs are typically short and stretch glue is generous.
const TOLERANCE_RATIO = 4;
// Cap on the number of simultaneously active nodes. The DP is O(items × active),
// so an unbounded active list degrades to O(n²) on long paragraphs. Empirically
// 200 is plenty — the optimal-fit path almost always lives near the
// lowest-demerit nodes, and worse nodes only matter when they win later via a
// large penalty discount (rare). When the list overflows, we drop the
// highest-demerit nodes first.
const MAX_ACTIVE_NODES = 200;

const FIT_VERY_TIGHT = 0;
const FIT_TIGHT = 1;
const FIT_LOOSE = 2;
const FIT_VERY_LOOSE = 3;

type FitnessClass = 0 | 1 | 2 | 3;

function fitnessClass(r: number): FitnessClass {
  if (r < -0.5) return FIT_VERY_TIGHT;
  if (r <= 0.5) return FIT_TIGHT;
  if (r <= 1) return FIT_LOOSE;
  return FIT_VERY_LOOSE;
}

interface ActiveNode {
  readonly itemIndex: number;
  readonly line: number;
  readonly fitness: FitnessClass;
  // Cumulative running sums up to (and not including) this node's break.
  readonly totalWidth: number;
  readonly totalStretch: number;
  readonly totalShrink: number;
  readonly totalDemerits: number;
  readonly previous: ActiveNode | null;
}

/**
 * Break a paragraph into lines using the Knuth-Plass total-fit algorithm:
 * dynamic programming over the box/glue/penalty stream that minimizes total
 * demerits across the whole paragraph.
 *
 * @param items      The box/glue/penalty stream.
 * @param lineWidths Target width: a number (uniform) or an array indexed by line
 *                   (0-based); a shorter array reuses its last entry for trailing
 *                   lines (the common "first line different, rest the same" case).
 * @param measure    The width of a line its items' sum does not give ({@link LineMeasure}).
 * @returns The break indices and per-line adjustment ratios ({@link BreakResult}).
 */
export function breakLines(
  items: ReadonlyArray<Item>,
  lineWidths: number | ReadonlyArray<number>,
  measure?: LineMeasure,
): BreakResult {
  if (items.length === 0) return { breaks: [], ratios: [] };

  const widthFor = (line: number): number => {
    if (typeof lineWidths === 'number') return lineWidths;
    if (line < lineWidths.length) return lineWidths[line]!;
    return lineWidths[lineWidths.length - 1]!;
  };

  const startNode: ActiveNode = {
    itemIndex: -1,
    line: 0,
    fitness: FIT_TIGHT,
    totalWidth: 0,
    totalStretch: 0,
    totalShrink: 0,
    totalDemerits: 0,
    previous: null,
  };

  let active: Array<ActiveNode> = [startNode];

  const isFeasibleBreakpoint = (i: number): boolean => {
    const item = items[i]!;
    if (item.type === 'penalty' && item.penalty < FORBIDDEN_BREAK) return true;
    if (item.type === 'glue') {
      // A glue can be a break point only if it follows a box.
      const prev = items[i - 1];
      return !!prev && prev.type === 'box';
    }
    return false;
  };

  // Snapshot cumulative widths up to (exclusive of) each item so we can
  // compute line widths between any two breakpoints in O(1).
  const widthBeforeItem: Array<number> = new Array(items.length + 1);
  const stretchBeforeItem: Array<number> = new Array(items.length + 1);
  const shrinkBeforeItem: Array<number> = new Array(items.length + 1);
  widthBeforeItem[0] = 0;
  stretchBeforeItem[0] = 0;
  shrinkBeforeItem[0] = 0;
  for (let i = 0; i < items.length; i++) {
    const it = items[i]!;
    const addW = it.type === 'penalty' ? 0 : it.width;
    const addSt = it.type === 'glue' ? it.stretch : 0;
    const addSh = it.type === 'glue' ? it.shrink : 0;
    widthBeforeItem[i + 1] = widthBeforeItem[i]! + addW;
    stretchBeforeItem[i + 1] = stretchBeforeItem[i]! + addSt;
    shrinkBeforeItem[i + 1] = shrinkBeforeItem[i]! + addSh;
  }

  // Line width for the run starting after node `a` and breaking at item `b`.
  // Per Knuth-Plass, a penalty at `b` contributes its own width (e.g. the
  // hyphen char); a glue at `b` is dropped (the line ends before it).
  const measureLine = (a: ActiveNode, b: number) => {
    // Start cumulative position is the item *after* the previous break.
    const startIdx = a.itemIndex + 1;
    let width = widthBeforeItem[b]! - widthBeforeItem[startIdx]!;
    const stretch = stretchBeforeItem[b]! - stretchBeforeItem[startIdx]!;
    const shrink = shrinkBeforeItem[b]! - shrinkBeforeItem[startIdx]!;
    const item = items[b]!;
    if (item.type === 'penalty') width += item.width;
    return { width: measure?.(startIdx, b, a.line) ?? width, stretch, shrink };
  };

  const computeRatio = (
    line: { width: number; stretch: number; shrink: number },
    target: number,
  ): number => {
    if (line.width < target) {
      // No stretch to fill the gap → line is underfull and cannot be made to
      // fit. Return Infinity so the caller marks the break infeasible.
      return line.stretch > 0 ? (target - line.width) / line.stretch : Infinity;
    }
    if (line.width > target) {
      // No shrink → overfull line, infeasible (r < -1).
      return line.shrink > 0 ? (target - line.width) / line.shrink : -Infinity;
    }
    return 0;
  };

  const lineDemerits = (
    r: number,
    penaltyAtBreak: number,
    lastItemPenalty: PenaltyItem | null,
  ): number => {
    const badness = 100 * Math.pow(Math.abs(r), 3);
    let d: number;
    if (penaltyAtBreak >= 0 && penaltyAtBreak < FORBIDDEN_BREAK) {
      d = Math.pow(LINE_PENALTY + badness + penaltyAtBreak, 2);
    } else if (penaltyAtBreak > FORCED_BREAK && penaltyAtBreak < 0) {
      d = Math.pow(LINE_PENALTY + badness, 2) - penaltyAtBreak * penaltyAtBreak;
    } else {
      d = Math.pow(LINE_PENALTY + badness, 2);
    }
    void lastItemPenalty;
    return d;
  };

  for (let i = 0; i < items.length; i++) {
    if (!isFeasibleBreakpoint(i)) continue;
    const item = items[i]!;
    const penaltyAtBreak = item.type === 'penalty' ? item.penalty : 0;

    // For each active node, see if breaking at i is feasible.
    const survivingActive: Array<ActiveNode> = [];
    // Bucket of best new candidate per (line, fitness) pair.
    const candidates = new Map<string, ActiveNode>();
    // The latest break among the nodes this item puts out of the running.
    let lastDropped: ActiveNode | null = null;

    for (const a of active) {
      const target = widthFor(a.line);
      const line = measureLine(a, i);
      const r = computeRatio(line, target);

      const isForced = penaltyAtBreak <= FORCED_BREAK;

      if (r < -1 && !isForced) {
        // Overfull line — adding more content only makes this worse, so the
        // node can never produce a feasible line ending later in the stream.
        // Deactivate (do not push to surviving).
        if (
          !lastDropped ||
          a.itemIndex > lastDropped.itemIndex ||
          (a.itemIndex === lastDropped.itemIndex && a.totalDemerits < lastDropped.totalDemerits)
        ) {
          lastDropped = a;
        }
        continue;
      }
      // A break within tolerance is feasible. A break that is underfull *beyond*
      // tolerance (r > TOLERANCE_RATIO) is too loose to be ideal, but a loose
      // line is still visually acceptable — unlike an overfull one, which spills
      // past the box and overlaps its neighbours. So we keep the node active for
      // a tighter break later AND record the loose break as a candidate. Its
      // badness (∝ r³, uncapped on the loose side) makes it a genuine last resort
      // that never wins when a within-tolerance break exists, but lets a narrow
      // column (where no tight break fits, e.g. long words in a thin table cell)
      // still wrap loosely instead of producing an overfull, overlapping line.
      // Forced breaks drain the active set per Knuth-Plass §3, so the node only
      // survives for non-forced breaks.
      if (!isForced) {
        survivingActive.push(a);
      }

      // Clamp r so demerits stay finite: overfull → -1; an underfull *forced*
      // break (a short, justified last line) keeps its historical tolerance clamp.
      // A non-forced too-loose break keeps its real (large) ratio so the looser
      // it is, the worse it scores.
      const effectiveR = r < -1 ? -1 : isForced && r > TOLERANCE_RATIO ? TOLERANCE_RATIO : r;
      const fc = fitnessClass(effectiveR);
      let demerits = lineDemerits(effectiveR, penaltyAtBreak, null);
      // Adjacent-line fitness mismatch penalty.
      if (Math.abs(fc - a.fitness) > 1) demerits += FITNESS_PENALTY;
      // Two consecutive hyphenated breaks add an extra π.
      if (item.type === 'penalty' && item.flagged) {
        const prevItem = a.itemIndex >= 0 ? items[a.itemIndex] : null;
        if (prevItem && prevItem.type === 'penalty' && prevItem.flagged)
          demerits += FLAGGED_PENALTY;
      }
      demerits += a.totalDemerits;

      const key = `${a.line + 1}:${fc}`;
      const existing = candidates.get(key);
      if (!existing || demerits < existing.totalDemerits) {
        candidates.set(key, {
          itemIndex: i,
          line: a.line + 1,
          fitness: fc,
          totalWidth: widthBeforeItem[i + 1]!,
          totalStretch: stretchBeforeItem[i + 1]!,
          totalShrink: shrinkBeforeItem[i + 1]!,
          totalDemerits: demerits,
          previous: a,
        });
      }
    }

    active = survivingActive;
    for (const c of candidates.values()) active.push(c);

    if (active.length === 0) {
      // Nothing fits: a box wider than any line (a picture set at its own
      // size, say) overflows whichever break the line starts from. As TeX
      // does, the line that overflows starts at the LATEST break that was still
      // in the running, so it holds the box and as little else as it can, and
      // the lines before it keep their breaks. Started from the paragraph's
      // first item instead, every line before the box ran on as one: a
      // paragraph of text and then a 600pt picture on a 468pt line came out
      // as one line of text with the picture after it.
      const from = lastDropped ?? startNode;
      active = [
        {
          itemIndex: i,
          line: from.line + 1,
          fitness: FIT_TIGHT,
          totalWidth: widthBeforeItem[i + 1]!,
          totalStretch: stretchBeforeItem[i + 1]!,
          totalShrink: shrinkBeforeItem[i + 1]!,
          totalDemerits: from.totalDemerits,
          previous: from,
        },
      ];
    } else if (active.length > MAX_ACTIVE_NODES) {
      // Trim the high-demerit tail; nodes with much worse cumulative cost are
      // unlikely to win the global minimum.
      active.sort((p, q) => p.totalDemerits - q.totalDemerits);
      active.length = MAX_ACTIVE_NODES;
    }
  }

  // Pick the active node with the lowest total demerits.
  let best: ActiveNode | null = null;
  for (const a of active) {
    if (!best || a.totalDemerits < best.totalDemerits) best = a;
  }
  if (!best) return { breaks: [], ratios: [] };

  // Walk back to reconstruct breakpoints in source order.
  const breaks: Array<number> = [];
  const ratios: Array<number> = [];
  let node: ActiveNode = best;
  while (node.previous) {
    breaks.unshift(node.itemIndex);
    const prev = node.previous;
    const target = widthFor(prev.line);
    const line = measureLine(prev, node.itemIndex);
    const r = computeRatio(line, target);
    ratios.unshift(r < -1 ? -1 : r);
    node = prev;
  }
  return { breaks, ratios };
}
