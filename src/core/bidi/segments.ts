// Paragraph-of-segments facade over the UAX #9 algorithm (stage 6 / A5).
//
// Consumers (layout engines) describe a paragraph as a flat list of segments —
// plain text runs and atomic objects (inline images, math boxes) — and get
// back one embedding level per "real" position: one per text code point, one
// per object. How a run's stated direction takes part stays in here (see
// {@link RunDirectionModel}), and objects participate as U+FFFC (Object
// Replacement Character).

import type { BidiResult } from '@/core/bidi/algorithm';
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
  /**
   * The language of the run's complex-script text (`w:lang w:bidi`), or none
   * stated: under `'word'`, how its right-to-left stretch reads a European
   * number before any letter (see {@link wordReadsNumbersAsArabic}) and a
   * solidus between two (see {@link wordRtlStretch}).
   */
  readonly lang?: string;
  /**
   * Whether the segment is a list's marker: under `'word'` a stretch of its
   * own, whatever direction the text after it states.
   */
  readonly marker?: boolean;
  /**
   * Whether the segment is a note's mark (`w:footnoteReference`,
   * `w:endnoteReference`, `w:footnoteRef`, `w:endnoteRef`): under `'word'` it
   * runs right to left after a right-to-left stretch, whatever its own run
   * states, and elsewhere only where its run is marked so in a right-to-left
   * paragraph (see {@link wordNoteMarkRtl}).
   */
  readonly noteMark?: boolean;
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
 * - `'plain'`: LibreOffice's. UAX #9 over the paragraph from its own direction
 *   alone, a run's stated direction read by nothing: `!?` marked right to
 *   left between "ab" and "cd" runs left to right with them, and Hebrew
 *   marked right to left with `!?` after it in a left-to-right paragraph ends
 *   the line with them (our probe bidi1, LibreOffice 26.8, 21.12).
 */
export type RunDirectionModel = 'embedding' | 'word' | 'plain';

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
  if (model === 'word' || (model === 'embedding' && baseDir === 'rtl'))
    return stretchLevels(segments, baseDir, model);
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
    const wrap = seg.rtl === true && model === 'embedding' ? RLE : 0;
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
  // Project levels back onto real positions: a left-to-right paragraph's, or
  // under 'plain' either direction's (see above).
  const realLevels: Array<number> = new Array<number>(realCount).fill(0);
  for (let i = 0; i < bidiCps.length; i++) {
    const ri = realIndexOfBidi[i]!;
    if (ri >= 0) realLevels[ri] = levels[i]!;
  }
  return realLevels;
}

/**
 * What Word reads an isolate's opening or closing character (LRI, RLI, FSI,
 * PDI, U+2066–2069) as: not an isolate, which it does not know, but a
 * character with no direction of its own that stands with the one before it,
 * as a boundary neutral does (UAX #9 §5.2), a ZWSP for it. Word's PDF of our
 * probe emb1 (21.12) draws "אב LRI גד 12 PDI הו" in a left-to-right paragraph
 * as "וה12 PDI דג LRI בא", the PDI after the number it follows and the LRI
 * inside the Hebrew, and "ab FSI גד ef PDI gh" with "דג" turned on its own
 * where an isolate would have carried "ef" with it; LibreOffice isolates them.
 *
 * @param cp The character.
 * @returns The character Word's levels are reckoned as.
 */
function wordReadsIsolate(cp: number): number {
  return cp >= 0x2066 && cp <= 0x2069 ? ZERO_WIDTH_SPACE : cp;
}

/** U+200B ZERO WIDTH SPACE, a boundary neutral (BN) to UAX #9. */
const ZERO_WIDTH_SPACE = 0x200b;

const RLO = 0x202e;
const PDF = 0x202c;

/**
 * What Word reads a right-to-left override (RLO) as in a stretch without
 * `w:rtl` of a right-to-left paragraph: nothing, where what it overrides, up
 * to its PDF or the stretch's end, holds no right-to-left letter (R or AL),
 * and its PDF with it; each a ZWSP, as {@link wordReadsIsolate} reads an
 * isolate. Word for Mac's PDFs of our probes emb1 to emb4 (21.12) set
 * "ab RLO cde PDF fg" in a `w:bidi` paragraph as written, and so digits, a
 * blank, an RLO at the run's start, one with no PDF, one inside an LRE, one
 * in a run of its own and one after Hebrew, in Arial and Times New Roman,
 * typed or a `w:bdo` around runs without `w:rtl`; where the override holds a
 * Hebrew letter ("c גד e") or stands in a `w:rtl` run, and in a left-to-right
 * paragraph, it reverses what it holds, as UAX #9 does. An RLE there is read
 * (emb3: "ab RLE 1 2 PDF cd" is "ab 2 1 cd").
 *
 * @param cps The stretch's characters, as {@link stretchLevels} reads them.
 * @returns The characters, the idle overrides and their PDFs read as ZWSPs.
 */
function wordIdleOverrides(cps: ReadonlyArray<number>): ReadonlyArray<number> {
  if (!cps.includes(RLO)) return cps;
  const out = [...cps];
  for (let i = 0; i < cps.length; i++) {
    if (cps[i] !== RLO) continue;
    // Its span: to the PDF that closes it, past the embeddings and overrides
    // opened inside it.
    let depth = 0;
    let end = cps.length;
    for (let j = i + 1; j < cps.length; j++) {
      const cp = cps[j]!;
      if (cp === PDF) {
        if (depth-- > 0) continue;
        end = j;
        break;
      }
      if (cp >= 0x202a && cp <= 0x202e) depth++;
    }
    const span = cps.slice(i + 1, end);
    if (span.some((cp) => bidiClass(cp) === 'R' || bidiClass(cp) === 'AL')) continue;
    out[i] = ZERO_WIDTH_SPACE;
    if (end < cps.length) out[end] = ZERO_WIDTH_SPACE;
  }
  return out;
}

/**
 * What Word reads a solidus in a right-to-left stretch as: a plain neutral,
 * not the common separator (CS) of UAX #9 that keeps "17/12/2026" one number
 * (rule W4). In a `w:rtl` run Word draws it "2026/12/17", after Hebrew or
 * Arabic, in European or Arabic-Indic digits, with no letters at all (probe
 * armix2, 17.12), while a colon, a full stop or a comma keeps a number whole,
 * and so do a fraction slash and a fullwidth solidus (ops, 22.12). It does so
 * under some languages only (see {@link wordSplitsAtSolidus}). Any other
 * neutral would do: `!` stands in for it.
 */
const SOLIDUS = 0x2f;
const WORD_RTL_NEUTRAL = 0x21;

/**
 * …and a no-break space, a common separator to UAX #9 too: "1 2" with one
 * between stayed one number, where Word draws it "2 1", under Arabic and
 * Hebrew alike (probes cd2 and cd3, 20.12), and any other language (ops2,
 * 22.12).
 */
const NO_BREAK_SPACE = 0xa0;

/** The languages written in Arabic, Syriac or Thaana letters that Word splits a number at a solidus under. */
const SOLIDUS_SPLITTING: ReadonlySet<string> = new Set([
  'ar',
  'dv',
  'fa',
  'ks',
  'pa-arab',
  'ps',
  'sd',
  'syr',
  'ug',
  'ur',
]);

/**
 * Whether Word splits a number at a solidus in a right-to-left stretch: where
 * the language of its first run's complex-script text (`w:lang w:bidi`) is one
 * written in Arabic, Syriac or Thaana letters, or none is stated. Word draws
 * "17/12/2026" in a `w:rtl` run "2026/12/17" under no language, ar-SA, ar-EG,
 * fa-IR, ur-PK, ps-AF, sd-Arab-PK, pa-Arab-PK, ks-Arab, ug-CN, dv-MV and
 * syr-SY, and whole under he-IL, yi, en-US, fr-FR, de-DE, ru-RU, tr-TR, kk-KZ,
 * th-TH, hi-IN, ja-JP and ckb-IQ, whatever letter stands before it (our probes
 * ops2 and ops3, 22.12).
 *
 * @param lang The run's complex-script language, if stated.
 * @returns Whether a solidus splits it.
 */
function wordSplitsAtSolidus(lang: string | undefined): boolean {
  if (lang === undefined || lang === '') return true;
  const [primary, second] = lang.toLowerCase().split(/[-_]/);
  return SOLIDUS_SPLITTING.has(primary!) || SOLIDUS_SPLITTING.has(`${primary!}-${second ?? ''}`);
}

/**
 * The letter Word reads a right-to-left stretch as opening after, where its
 * first run's complex-script language is Arabic or unstated (see
 * {@link wordReadsNumbersAsArabic}): an Arabic one, so that a European number
 * before any letter of the stretch is an Arabic one (rule W2), which neither a
 * sign before or after it (W5) nor a plus or minus between (W4) keep whole.
 */
const ALEF = 0x0627;

/** The primary subtag of a language tag, in lower case: `"he"` of `"he-IL"`. */
function primaryLanguage(lang: string): string {
  return lang.split(/[-_]/)[0]!.toLowerCase();
}

/**
 * Whether Word reads a European number at the start of a right-to-left
 * stretch as an Arabic one: where the language of its first run's
 * complex-script text (`w:lang w:bidi`) is Arabic, or none is stated. Word
 * draws "4-5" "5-4", "50%" "%50" and "$50" "50$" in a `w:rtl` run under
 * ar-SA, ar-EG and no language, and "4-5", "50%" and "$50" under he-IL, yi,
 * fa-IR, ur-PK, ps-AF, syr-SY, dv-MV, ug-CN, ckb-IQ, en-US and fr-FR; after a
 * Hebrew letter, under any of them (our probes cd3 and cd4, 20.12).
 *
 * @param lang The run's complex-script language, if stated.
 * @returns Whether it is read so.
 */
export function wordReadsNumbersAsArabic(lang: string | undefined): boolean {
  return lang === undefined || lang === '' || primaryLanguage(lang) === 'ar';
}

/**
 * Whether Word reads two consecutive right-to-left runs as one stretch: where
 * their complex-script languages (`w:lang w:bidi`) are the same, none stated
 * reading as ar-SA. Where the language changes, Word reads the stretch anew,
 * opening as the new language says (see {@link wordReadsNumbersAsArabic}) and
 * forgetting what came before: "12-34" under ar-SA is drawn "34-12" after a
 * run "ש " under he-IL or ar-EG, "12-34" after one under ar-SA or none; under
 * he-IL "12-34" after a run "ع " under ar-SA or yi, "34-12" after one under
 * he-IL (our probes ml1 and ml2, 20.12).
 *
 * @param a The complex-script language of the run before, if stated.
 * @param b That of the run after, if stated.
 * @returns Whether Word reads them as one stretch.
 */
export function wordSameRtlStretch(a: string | undefined, b: string | undefined): boolean {
  const key = (lang: string | undefined): string =>
    (lang === undefined || lang === '' ? 'ar-SA' : lang).toLowerCase().replaceAll('_', '-');
  return key(a) === key(b);
}

/**
 * Whether Word draws a right-to-left run's European digits in the run's
 * ascii face: where the language of its complex-script text is any but Hebrew
 * and Yiddish, or none is stated. "0123456789" in a `w:rtl` run whose ascii
 * font is Courier New and whose cs one is Arial is drawn in Courier New under
 * ar-SA, fa-IR, ur-PK, syr-SY, dv-MV, en-US and no language, in Arial under
 * he-IL and yi, whatever `w:lang @w:val` says (our probes cd1 and cd2, 20.12).
 *
 * @param lang The run's complex-script language, if stated.
 * @returns Whether they are drawn so.
 */
export function wordSetsDigitsApart(lang: string | undefined): boolean {
  if (lang === undefined || lang === '') return true;
  const primary = primaryLanguage(lang);
  return primary !== 'he' && primary !== 'iw' && primary !== 'yi' && primary !== 'ji';
}

/**
 * UAX #9 over a right-to-left stretch as Word reads it: its no-break spaces
 * plain neutrals, its solidus one where its first run's language says so
 * ({@link wordSplitsAtSolidus}), and, where that language says so too
 * ({@link wordReadsNumbersAsArabic}), opening after an Arabic letter.
 *
 * A list's marker keeps its solidus a common separator, as UAX #9 has it:
 * Word draws a right-to-left paragraph's "%1/%2/%3" "3/12/45" whole, its "/"
 * in the ascii face with the digits, where it splits "17/12/2026" of a run
 * (our probe lv1, 20.12).
 *
 * @param codePoints The stretch's code points, in logical order.
 * @param lang       The complex-script language of its first run, if stated.
 * @param marker     Whether the stretch is a list's marker.
 * @returns One level and one resolved type per code point.
 */
export function wordRtlStretch(
  codePoints: ReadonlyArray<number>,
  lang: string | undefined,
  marker = false,
): Pick<BidiResult, 'levels' | 'types'> {
  const splits = !marker && wordSplitsAtSolidus(lang);
  const cps = codePoints.map((cp) =>
    (cp === SOLIDUS && splits) || cp === NO_BREAK_SPACE ? WORD_RTL_NEUTRAL : cp,
  );
  if (!wordReadsNumbersAsArabic(lang)) return computeBidi(cps, 'rtl');
  const { levels, types } = computeBidi([ALEF, ...cps], 'rtl');
  return { levels: levels.slice(1), types: types.slice(1) };
}

/**
 * The direction Word sets a note's mark in: right to left after a stretch that
 * runs so, whatever the mark's own run states, so that it stands inside the
 * stretch; elsewhere, right to left only where its run is marked so and the
 * paragraph runs right to left. Word for Mac draws a footnote's "12" after
 * "نص " and before " نص" between them, from their right, whether or not its
 * own run is marked `w:rtl`, and at the end of "نص نص" to its left; a mark
 * marked `w:rtl` at the start of a left-to-right paragraph or after "ab ", to
 * the left of the right-to-left text after it; in a right-to-left paragraph
 * one marked `w:rtl` between "ab " and " cd" splits them, one not marked joins
 * them (our probes nf1 to nf4, 20.12).
 *
 * @param before    The direction of the stretch before it, if any: right to left.
 * @param own       Whether its own run is marked right to left.
 * @param paragraph The paragraph's base direction.
 * @returns Whether it runs right to left.
 */
export function wordNoteMarkRtl(
  before: boolean | undefined,
  own: boolean,
  paragraph: 'ltr' | 'rtl',
): boolean {
  return before === true || (own && paragraph === 'rtl');
}

/**
 * The direction a segment runs in among its paragraph's stretches: as its run
 * states, but under `'word'` a note's mark runs as what stands before it says
 * (see {@link wordNoteMarkRtl}).
 *
 * @param seg    The segment.
 * @param before The direction of the stretch before it, if any: right to left.
 * @param baseDir The paragraph's base direction.
 * @param model  How a segment's stated direction takes part.
 * @returns Whether it runs right to left.
 */
function segmentRtl(
  seg: BidiSegment,
  before: boolean | undefined,
  baseDir: 'ltr' | 'rtl',
  model: RunDirectionModel,
): boolean {
  return model === 'word' && seg.noteMark === true
    ? wordNoteMarkRtl(before, seg.rtl === true, baseDir)
    : seg.rtl === true;
}

/**
 * Under Word's model, where the last runs of a left-to-right paragraph stand
 * inside the right-to-left stretch a note's mark ends. Word for Mac sets the
 * " ab" after "نص " and a footnote's mark inside their stretch, to
 * the mark's left ("ab 12 صن"), and " ab cd" and "ab" so too,
 * whether or not the mark's own run is marked `w:rtl`, in Arabic and in
 * Hebrew; where a run marked `w:rtl` follows later in the paragraph, or
 * digits stand where the mark does, the Latin stays outside (our probes nf3
 * and nf4, 20.12). A right-to-left paragraph was not measured. The runs stand
 * apart from the mark, as two stretches do, at the stretch's level: "ab"
 * straight after a footnote's "13" is "ab 13 صن", not "13ab صن".
 *
 * @param segments The paragraph's segments, in logical order.
 * @param baseDir  The paragraph base direction.
 * @returns The index of the first segment that joins the mark's stretch, or
 *          the number of segments where none does.
 */
export function wordMarkTail(segments: ReadonlyArray<BidiSegment>, baseDir: 'ltr' | 'rtl'): number {
  if (baseDir !== 'ltr') return segments.length;
  let tail = segments.length;
  let rtl: boolean | undefined;
  segments.forEach((seg, i) => {
    if (seg.object !== true && seg.text.length === 0) return;
    const segRtl = segmentRtl(seg, rtl, baseDir, 'word');
    if (seg.noteMark === true) {
      if (rtl === true) tail = i + 1;
    } else if (seg.rtl === true) {
      tail = segments.length;
    }
    rtl = segRtl;
  });
  return tail;
}

/**
 * Under Word's model, which of its paragraph's stretches each segment stands
 * in, where Word keeps two stretches apart: a stretch ends where the stated
 * direction changes (a note's mark running as {@link wordNoteMarkRtl} says) and
 * where a list's marker ends, but not where only the language of right-to-left
 * runs changes. Word lays each such stretch out on its own and sets them in the
 * paragraph's order, as if the paragraph's own level stood between them: "אב 12"
 * marked `w:rtl` and "ab" in a `w:bidi` paragraph are "ab 12 בא", where UAX #9
 * reads the number and the Latin after it as one run at level 2, "12ab בא";
 * "ab אב" and "גד" marked `w:rtl` in a left-to-right paragraph are "ab באדג",
 * not "ab דגבא"; a list's "3.12.45" stands at a `w:bidi` line's start, its
 * Latin label to its left. Two `w:rtl` runs in Hebrew and in Arabic, "אב 12"
 * and "34 نص", are one stretch here: Word reads "1234" as one number (our
 * probes iso1, iso2 and lv1, 20–21.12). A segment with no positions takes the
 * stretch before it.
 *
 * @param segments The paragraph's segments, in logical order.
 * @param baseDir  The paragraph base direction.
 * @returns For each segment, the index of its stretch, from 0.
 */
export function wordSegmentStretches(
  segments: ReadonlyArray<BidiSegment>,
  baseDir: 'ltr' | 'rtl',
): Array<number> {
  const out: Array<number> = [];
  const tail = wordMarkTail(segments, baseDir);
  let index = -1;
  let rtl: boolean | undefined;
  let marker: boolean | undefined;
  let inTail = false;
  for (const [i, seg] of segments.entries()) {
    const empty = seg.object !== true && seg.text.length === 0;
    if (!empty) {
      const segRtl = i >= tail || segmentRtl(seg, rtl, baseDir, 'word');
      const segMarker = seg.marker === true;
      // The runs after a note's mark that ends its stretch stand apart from
      // it (see `wordMarkTail`): a stretch of their own.
      const opensTail = i >= tail && !inTail;
      if (index < 0 || segRtl !== rtl || segMarker !== marker || opensTail) index++;
      if (opensTail) inTail = true;
      rtl = segRtl;
      marker = segMarker;
    }
    out.push(Math.max(index, 0));
  }
  return out;
}

/** A stretch of consecutive segments that agree in their stated direction. */
interface Stretch {
  readonly rtl: boolean;
  /** Whether it is a list's marker (see {@link BidiSegment.marker}). */
  readonly marker: boolean;
  /** Its positions' code points (U+FFFC for an object). */
  readonly codePoints: Array<number>;
  /** The paragraph position its first one stands at. */
  readonly start: number;
  /** The complex-script language of its first segment, if stated. */
  lang?: string;
  /** Whether a note's mark alone opened it: the next segment gives its language. */
  markOnly: boolean;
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
 * right-to-left stretch is read as Word reads it (see {@link wordRtlStretch}),
 * anew where its runs' language changes (see {@link wordSameRtlStretch}).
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
  const tail = model === 'word' ? wordMarkTail(segments, baseDir) : segments.length;
  for (const [i, seg] of segments.entries()) {
    const read =
      seg.object === true ? [OBJECT_REPLACEMENT] : [...seg.text].map((c) => c.codePointAt(0)!);
    const cps = model === 'word' ? read.map(wordReadsIsolate) : read;
    if (cps.length === 0) continue;
    const last = stretches[stretches.length - 1];
    const noteMark = model === 'word' && seg.noteMark === true;
    // A run after a note's mark that ends a stretch may stand inside it (see
    // `wordMarkTail`), in its language, as the mark does.
    const joined = i >= tail;
    const rtl = joined || segmentRtl(seg, last?.rtl, baseDir, model);
    const marker = seg.marker === true;
    // Under 'word' a change of language starts a right-to-left stretch anew;
    // a note's mark takes the language of what it stands in.
    const anew =
      model === 'word' &&
      rtl &&
      !noteMark &&
      !joined &&
      last !== undefined &&
      !last.markOnly &&
      !wordSameRtlStretch(last.lang, seg.lang);
    if (last?.rtl === rtl && last.marker === marker && !anew) {
      last.codePoints.push(...cps);
      if (last.markOnly && !noteMark && !joined) {
        last.markOnly = false;
        if (seg.lang !== undefined) last.lang = seg.lang;
      }
    } else {
      stretches.push({
        rtl,
        marker,
        codePoints: [...cps],
        start: all.length,
        markOnly: noteMark,
        ...(seg.lang !== undefined && !noteMark ? { lang: seg.lang } : {}),
      });
    }
    all.push(...cps);
  }
  const paragraphLevel = baseDir === 'rtl' ? 1 : 0;
  const levels =
    model === 'word'
      ? new Array<number>(all.length).fill(paragraphLevel)
      : computeBidi(all, baseDir).levels.slice();
  for (const stretch of stretches) {
    if (model !== 'word' && !stretch.rtl) continue;
    // Under 'word', a left-to-right stretch of a right-to-left paragraph
    // reads an override of its own text alone as nothing (see
    // `wordIdleOverrides`).
    const ltrOfRtl = model === 'word' && !stretch.rtl && paragraphLevel === 1;
    const own =
      model === 'word' && stretch.rtl
        ? wordRtlStretch(stretch.codePoints, stretch.lang, stretch.marker).levels
        : computeBidi(
            ltrOfRtl ? wordIdleOverrides(stretch.codePoints) : stretch.codePoints,
            stretch.rtl ? 'rtl' : 'ltr',
          ).levels;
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
