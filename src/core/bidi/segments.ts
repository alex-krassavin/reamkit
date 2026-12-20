// Paragraph-of-segments facade over the UAX #9 algorithm (stage 6 / A5).
//
// Consumers (layout engines) describe a paragraph as a flat list of segments —
// plain text runs and atomic objects (inline images, math boxes) — and get
// back one embedding level per "real" position: one per text code point, one
// per object. How a run's stated direction takes part stays in here (see
// {@link RunDirectionModel}), and objects participate as U+FFFC (Object
// Replacement Character).

import { computeBidi } from '@/core/bidi/algorithm';
import { bidiClass } from '@/core/bidi/char-types';

const OBJECT_REPLACEMENT = 0xfffc;
const RLE = 0x202b;
const PDF_FMT = 0x202c;

/**
 * One piece of a paragraph handed to {@link segmentLevels}: a plain text run, or
 * an atomic object (inline image / math box). A segment may carry a run-level
 * direction override, which takes part as {@link RunDirectionModel} says.
 */
export interface BidiSegment {
  /** Text content; ignored when `object` is true. */
  readonly text: string;
  /** Atomic neutral object (inline image / math box) — counts as ONE position. */
  readonly object?: boolean;
  /** Run-level direction override (`w:rtl`). */
  readonly rtl?: boolean;
}

/**
 * How a run's stated direction (`w:rtl`, {@link BidiSegment.rtl}) takes part
 * in resolving a paragraph's levels.
 *
 * - `'embedding'`: UAX #9 over the paragraph, a run that states its direction
 *   overriding it. In a left-to-right paragraph such a run is an embedding of
 *   its own (RLE…PDF). In a right-to-left one, whose way it runs, it stays at
 *   the paragraph's level, its neutral and weak characters resolved within it
 *   as right to left. A run that states nothing is left to the algorithm.
 * - `'word'`: Word's. Each stretch of consecutive runs that agree in `w:rtl`
 *   is resolved on its own, its ends taking its direction, at the paragraph's
 *   level where it runs the paragraph's way and one level up where it runs
 *   against it: a stretch without `w:rtl` in a right-to-left paragraph is a
 *   left-to-right embedding, whatever letters it holds.
 */
export type RunDirectionModel = 'embedding' | 'word';

/**
 * Resolve UAX #9 embedding levels for a paragraph described as a flat list of
 * {@link BidiSegment}s, returning one level per "real" position: one per text
 * code point, one per object. A segment that states its direction takes part
 * as `model` says (see {@link RunDirectionModel}), and each object participates
 * as U+FFFC (Object Replacement Character). Control characters inserted to
 * that end are not reflected in the output — their levels are projected back
 * onto the real positions only.
 *
 * A run that states the right-to-left direction of a right-to-left paragraph
 * is not raised a level. Wrapped in RLE…PDF it stood at level 3, Latin
 * without `w:rtl` at 2, and a line of Hebrew with an English word after it
 * came out in left-to-right order, the English word beside the line's start.
 * Word for Mac and LibreOffice both set the English word at the line's end
 * (our probes shy6 and bidi1, 17.12).
 *
 * @param segments The paragraph's segments, in logical order.
 * @param baseDir  The paragraph base direction.
 * @param model    How a segment's stated direction takes part.
 * @returns One embedding level per real position (text code point or object).
 */
export function segmentLevels(
  segments: ReadonlyArray<BidiSegment>,
  baseDir: 'ltr' | 'rtl',
  model: RunDirectionModel = 'embedding',
): Array<number> {
  if (model === 'word' || baseDir === 'rtl') return stretchLevels(segments, baseDir, model);
  const bidiCps: Array<number> = [];
  // For each bidi code point, the index of the "real" position it maps to,
  // or -1 for inserted control characters.
  const realIndexOfBidi: Array<number> = [];
  let realCount = 0;

  for (const seg of segments) {
    const isObject = seg.object === true;
    // Only a run that STATES its direction overrides the algorithm. Wrapping
    // every unmarked run of an RTL paragraph in LRE…PDF made its neutrals part
    // of the Latin run: fdo43093b.docx ends "in M$" inside an RTL paragraph,
    // and LibreOffice carries that trailing `$` to the far side of the line,
    // where the paragraph's own direction puts it. Word keeps it beside the M
    // (probe bidi2, the same paragraphs by script, 17.12): see 'word'.
    const wrap = seg.rtl === true ? RLE : 0;
    if (wrap) {
      bidiCps.push(wrap);
      realIndexOfBidi.push(-1);
    }
    if (isObject) {
      bidiCps.push(OBJECT_REPLACEMENT);
      realIndexOfBidi.push(realCount);
      realCount++;
    } else {
      for (const ch of seg.text) {
        bidiCps.push(ch.codePointAt(0)!);
        realIndexOfBidi.push(realCount);
        realCount++;
      }
    }
    if (wrap) {
      bidiCps.push(PDF_FMT);
      realIndexOfBidi.push(-1);
    }
  }

  const { levels } = computeBidi(bidiCps, baseDir);
  // Project levels back onto real positions.
  // Only a left-to-right paragraph comes this way (see above).
  const realLevels: Array<number> = new Array<number>(realCount).fill(0);
  for (let i = 0; i < bidiCps.length; i++) {
    const ri = realIndexOfBidi[i]!;
    if (ri >= 0) realLevels[ri] = levels[i]!;
  }
  return realLevels;
}

/**
 * What Word reads a solidus in a right-to-left stretch as: a plain neutral,
 * not the common separator (CS) of UAX #9 that keeps "17/12/2026" one number
 * (rule W4). In a `w:rtl` run Word draws it "2026/12/17", after Hebrew or
 * Arabic, in European or Arabic-Indic digits, with no letters at all (probe
 * armix2, 17.12), while a colon, a full stop or a comma keeps a number whole.
 * Any other neutral would do: `!` stands in for it.
 */
const SOLIDUS = 0x2f;
const WORD_RTL_SOLIDUS = 0x21;

/** A stretch of consecutive segments that agree in their stated direction. */
interface Stretch {
  readonly rtl: boolean;
  /** Its positions' code points (U+FFFC for an object). */
  readonly codePoints: Array<number>;
  /** The paragraph position its first one stands at. */
  readonly start: number;
}

/**
 * The levels of a paragraph whose stated directions are resolved stretch by
 * stretch: every stretch under `'word'`, the right-to-left ones of a
 * right-to-left paragraph under `'embedding'` (the rest of it by the algorithm
 * over the whole paragraph). A segment with no positions joins no stretch and
 * splits none.
 *
 * Under `'word'` a tab, and the blanks before it and at the paragraph's end,
 * stand at the paragraph's level (rule L1), not at their stretch's, and a
 * solidus in a right-to-left stretch is a neutral (see {@link SOLIDUS}).
 *
 * @param segments The paragraph's segments, in logical order.
 * @param baseDir  The paragraph base direction.
 * @param model    How a segment's stated direction takes part.
 * @returns One embedding level per real position.
 */
function stretchLevels(
  segments: ReadonlyArray<BidiSegment>,
  baseDir: 'ltr' | 'rtl',
  model: RunDirectionModel,
): Array<number> {
  const all: Array<number> = [];
  const stretches: Array<Stretch> = [];
  for (const seg of segments) {
    const cps =
      seg.object === true ? [OBJECT_REPLACEMENT] : [...seg.text].map((c) => c.codePointAt(0)!);
    if (cps.length === 0) continue;
    const rtl = seg.rtl === true;
    const last = stretches[stretches.length - 1];
    if (last?.rtl === rtl) last.codePoints.push(...cps);
    else stretches.push({ rtl, codePoints: [...cps], start: all.length });
    all.push(...cps);
  }
  const paragraphLevel = baseDir === 'rtl' ? 1 : 0;
  const levels =
    model === 'word'
      ? new Array<number>(all.length).fill(paragraphLevel)
      : computeBidi(all, baseDir).levels.slice();
  for (const stretch of stretches) {
    if (model !== 'word' && !stretch.rtl) continue;
    const cps =
      model === 'word' && stretch.rtl
        ? stretch.codePoints.map((cp) => (cp === SOLIDUS ? WORD_RTL_SOLIDUS : cp))
        : stretch.codePoints;
    const own = computeBidi(cps, stretch.rtl ? 'rtl' : 'ltr').levels;
    // Against a right-to-left paragraph, a left-to-right stretch is an
    // embedding: level 2, its right-to-left letters 3. Right to left against
    // a left-to-right paragraph, it is already one level up.
    const lift = !stretch.rtl && paragraphLevel === 1 ? 2 : 0;
    for (let i = 0; i < own.length; i++) levels[stretch.start + i] = own[i]! + lift;
  }
  if (model === 'word') resetToParagraphLevel(all, levels, paragraphLevel);
  return levels;
}

/**
 * Rule L1 at the paragraph's level: a tab or paragraph separator, the blanks
 * before it, and the blanks that end the paragraph.
 *
 * @param codePoints The paragraph's code points.
 * @param levels     Their levels, set in place.
 * @param paragraphLevel The paragraph's level.
 */
function resetToParagraphLevel(
  codePoints: ReadonlyArray<number>,
  levels: Array<number>,
  paragraphLevel: number,
): void {
  const blank = (i: number): boolean => bidiClass(codePoints[i]!) === 'WS';
  for (let i = 0; i < codePoints.length; i++) {
    const cls = bidiClass(codePoints[i]!);
    if (cls !== 'S' && cls !== 'B') continue;
    levels[i] = paragraphLevel;
    for (let j = i - 1; j >= 0 && blank(j); j--) levels[j] = paragraphLevel;
  }
  for (let j = codePoints.length - 1; j >= 0 && blank(j); j--) levels[j] = paragraphLevel;
}
