// Greedy first-fit line breaking (E-PARITY FP3).
//
// Word and LibreOffice break each line at the LAST box/glue/penalty breakpoint
// that still fits the target width, never looking ahead to balance the
// paragraph. This diverges from our Knuth-Plass total-fit (knuth-plass.ts) on
// purpose: under a renderer-compatibility `layoutProfile` we want the same line
// (and therefore page) count those tools produce, even where the typography is
// objectively worse. The default 'ream' profile keeps Knuth-Plass.
//
// The result is the same shape Knuth-Plass returns: indices into items[] where
// each line ends, the last being the paragraph-final forced-break sentinel —
// so the layout consumer (wrap) is identical for both breakers.

import type { Item, LineMeasure } from '@/core/line-breaker/knuth-plass';
import { FORBIDDEN_BREAK, FORCED_BREAK } from '@/core/line-breaker/knuth-plass';

/**
 * Break a paragraph into lines greedily (first-fit, E-PARITY FP3): each line
 * ends at the last feasible breakpoint that still fits the target width, never
 * looking ahead to balance the paragraph — matching Word/LibreOffice line (and
 * page) counts under a renderer-compatibility `layoutProfile`. An over-long run
 * with no earlier break gets an emergency break so it cannot merge forward.
 *
 * @param items      The box/glue/penalty stream, sharing the {@link Item} shape
 *                   and feasibility convention of {@link breakLines}.
 * @param lineWidths Target width: a single number (uniform) or a per-line array
 *                   (0-based), reusing the last entry for trailing lines.
 * @param options    `shrink`: a line fits when its natural width, less what
 *                   its glue and boxes may shrink, is within the target, and squeezing
 *                   it is the better fit than stretching the line one break
 *                   shorter — how Word 2013 and later fill a justified line, and
 *                   LibreOffice one of theirs, each by a weighing of its own
 *                   (see `WORD_SPACE_SHRINK` and {@link SQUEEZE_BEATS}).
 *                   Off, the glue's shrink is not looked at. `mayShrink`: whether
 *                   the line from `start` to a break is one that shrinks. `measure`: the
 *                   natural width of a line its items' sum does not give
 *                   ({@link LineMeasure}). `passes`: whether an opportunity is
 *                   none on the line begun at `start`, as one inside a word the
 *                   line does not open with: the word stands whole there or not
 *                   at all. `sides`: the lines that may hold nothing — a side of
 *                   a text frame or a drawing left blank when the next word does
 *                   not fit it; each one left so is added to `skipped` with the
 *                   width of that word, and has no break of its own.
 * @returns Indices into `items` where each line ends — the same shape
 *          {@link breakLines} returns, so the layout consumer is identical.
 */
export function greedyBreakLines(
  items: ReadonlyArray<Item>,
  lineWidths: number | ReadonlyArray<number>,
  options: {
    readonly shrink?: SqueezedBy;
    readonly mayShrink?: (start: number, breakAt: number) => boolean;
    readonly measure?: LineMeasure;
    readonly passes?: (start: number, breakAt: number, line: number) => boolean;
    readonly sides?: ReadonlySet<number>;
    readonly skipped?: Map<number, number>;
  } = {},
): ReadonlyArray<number> {
  if (items.length === 0) return [];

  const widthFor = (line: number): number =>
    typeof lineWidths === 'number'
      ? lineWidths
      : lineWidths[Math.min(line, lineWidths.length - 1)]!;

  // Cumulative natural width before each item (a penalty contributes 0; it only
  // adds its own width when the break is actually taken there).
  const widthBefore = new Array<number>(items.length + 1);
  // …and, where the line may shrink, the shrink of the glue and boxes before each item.
  const shrinkBefore = new Array<number>(items.length + 1);
  widthBefore[0] = 0;
  shrinkBefore[0] = 0;
  for (let i = 0; i < items.length; i++) {
    const it = items[i]!;
    widthBefore[i + 1] = widthBefore[i]! + (it.type === 'penalty' ? 0 : it.width);
    shrinkBefore[i + 1] =
      shrinkBefore[i]! + (options.shrink && it.type !== 'penalty' ? (it.shrink ?? 0) : 0);
  }

  // Natural width of the line [start, b): a penalty at b adds its own width
  // (the hyphen char); a glue at b is the breakpoint and is dropped
  // (widthBefore[b] already excludes item b), its shrink with it. The measure,
  // where it knows the line, gives it.
  const naturalWidth = (start: number, b: number, line: number): number => {
    let w = widthBefore[b]! - widthBefore[start]!;
    const item = items[b]!;
    if (item.type === 'penalty') w += item.width;
    return options.measure?.(start, b, line) ?? w;
  };
  // How much the line [start, b) may shrink, without the space that goes at its end.
  const shrinkOf = (start: number, b: number): number => {
    if (options.mayShrink?.(start, b) === false) return 0;
    const [last, item] = [items[b - 1], items[b]!];
    const cut = item.type === 'penalty' && item.width < 0 && last?.type === 'box';
    const dropped = cut && options.shrink ? (last.shrink ?? 0) : 0;
    return shrinkBefore[b]! - shrinkBefore[start]! - dropped;
  };
  // Whether the line [start, b) fits the target, as tight as it may be set; one
  // that fits only squeezed must also beat the line ending at the last break
  // that fit, stretched. A break no wider than that one (the paragraph's end
  // after its last glue) sets the same words, and fits as it did.
  const fitsAt = (start: number, b: number, line: number, before: number): boolean => {
    const target = widthFor(line);
    const natural = naturalWidth(start, b, line);
    const shrink = shrinkOf(start, b);
    if (natural - shrink > target) return false;
    if (natural <= target || before < 0) return true;
    const shorter = naturalWidth(start, before, line);
    if (shorter >= natural) return true;
    return SQUEEZE_BEATS[options.shrink ?? 'word'](
      natural - target,
      shrink,
      target - shorter,
      shrinkOf(start, before),
    );
  };

  // Same feasibility convention as Knuth-Plass: a non-forbidden penalty, or a
  // glue immediately following a box.
  const isFeasible = (i: number): boolean => {
    const item = items[i]!;
    if (item.type === 'penalty') return item.penalty < FORBIDDEN_BREAK;
    if (item.type === 'glue') {
      const prev = items[i - 1];
      return !!prev && prev.type === 'box';
    }
    return false;
  };

  const breaks: Array<number> = [];
  let lineStart = 0;
  let lineNo = 0;
  let lastGood = -1; // latest feasible breakpoint that still fit this line

  let i = 0;
  while (i < items.length) {
    if (!isFeasible(i)) {
      i++;
      continue;
    }
    const item = items[i]!;
    const forced = item.type === 'penalty' && item.penalty <= FORCED_BREAK;
    if (!forced && options.passes?.(lineStart, i, lineNo) === true) {
      i++;
      continue;
    }
    const fits = fitsAt(lineStart, i, lineNo, lastGood);

    // A side of a frame that cannot hold even the first word stays blank, and
    // the word goes on to the next line's width (see `sides`).
    if (!fits && lastGood < 0 && options.sides?.has(lineNo) === true) {
      options.skipped?.set(lineNo, naturalWidth(lineStart, i, lineNo));
      lineNo++;
      i = lineStart; // again, against the next line
      continue;
    }

    // The content up to here overflows but an earlier break fit — close the line
    // at that break and go on with the fresh line (also rescues an
    // overflowing forced/last line). Checked before `forced` so a too-wide final
    // word spills onto its own line instead of overrunning the box.
    if (!fits && lastGood >= 0) {
      breaks.push(lastGood);
      lineStart = lastGood + 1;
      lineNo++;
      lastGood = -1;
      // Again from its start: a break passed over above may be one on this line.
      i = lineStart;
      continue;
    }

    if (forced) {
      breaks.push(i);
      lineStart = i + 1;
      lineNo++;
      lastGood = -1;
      i++;
      continue;
    }

    if (fits) {
      lastGood = i; // remember and keep extending the line
    } else {
      // Overflow with no earlier break: a single over-long run (e.g. a URL in a
      // thin column). Emit an emergency break here so it can't merge forward.
      breaks.push(i);
      lineStart = i + 1;
      lineNo++;
      lastGood = -1;
    }
    i++;
  }
  return breaks;
}

/**
 * Whether Word 2013 and later keep the next word on a justified line by
 * squeezing its spaces, rather than break before it and stretch the shorter
 * line: when twice the squeeze each space takes is no more than the stretch
 * each space of the shorter line would need. Within the quarter of their width
 * the spaces may give at most (`WORD_SPACE_SHRINK`), the kept word's width W,
 * its space SP and the n spaces of the line give the limit
 * min(n·SP/4, n·(W + SP)/(3n − 2)): Word for Mac, Arial at 8, 11 and 22 pt, 5,
 * 11 and 20 spaces, words of 1.8 to 37 pt, each to a twip
 * (.git/wip-fn-band/probe-squeeze*.mts, ~/Pictures/ream-probe/fn-sq qA, qC).
 * The spaces are weighed by width, which their shrink is a fixed share of.
 *
 * @param over       How far the longer line's natural width is past the target.
 * @param shrink     How much the longer line's spaces may shrink.
 * @param room       How far the shorter line's natural width is short of it.
 * @param shortShrink How much the shorter line's spaces may shrink.
 * @returns True to keep the word on the line, squeezed.
 */
function squeezeBeatsStretch(
  over: number,
  shrink: number,
  room: number,
  shortShrink: number,
): boolean {
  return 2 * over * shortShrink <= room * shrink;
}

/**
 * The same choice as LibreOffice 26.8 makes it in a document of Word 2013 and
 * later: the stretch counts 1.7 times less than the squeeze. With a space of
 * the longer line giving up the share s of itself, and one of the shorter line
 * having the share e more, the word stays where 1 + e/1.7 is at least 1/(1 − s).
 * The same two probes, 22 sets, each within 0.1 pt. A line whose shorter part
 * has no space is not squeezed (our probe lsq1).
 *
 * @param over       How far the longer line's natural width is past the target.
 * @param shrink     How much its spaces may shrink, a quarter of their width.
 * @param room       How far the shorter line's natural width is short of it.
 * @param shortShrink How much the shorter line's spaces may shrink.
 * @returns True to keep the word on the line, squeezed.
 */
function squeezeBeatsWeighedStretch(
  over: number,
  shrink: number,
  room: number,
  shortShrink: number,
): boolean {
  const share = over / (4 * shrink);
  return shortShrink > 0 && room * (1 - share) >= 1.7 * 4 * share * shortShrink;
}

/** Whose weighing decides on a line that fits only squeezed. */
export type SqueezedBy = 'word' | 'libreoffice';

const SQUEEZE_BEATS: Readonly<Record<SqueezedBy, typeof squeezeBeatsStretch>> = {
  word: squeezeBeatsStretch,
  libreoffice: squeezeBeatsWeighedStretch,
};
