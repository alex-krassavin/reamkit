// Which writing system a character belongs to, and which of them a document
// needs a face for.
//
// The curated substitutes are Latin families. Greek and Cyrillic ride along in
// all but Caladea, which borrows them (see `companionsInFlow`); Hebrew in the
// Croscore three. Han, Kana, Hangul, Arabic, Thai, the scripts of India, the
// geometric symbols and most of mathematics do not, and 2145 characters of the
// corpus are exactly those — a notdef box every one. A face for them is fetched only when a
// document holds such a character (see `fetchScriptFont`), so the question
// this answers is: which ones.

import type { BodyElement, Run, ShapeBlock } from '@/core/document-model';
import type { FlowDoc } from '@/core/ir/flow';
import type { FamilyKey, ScriptKey } from '@/core/fonts/remote-fonts';
import { companionOf } from '@/core/fonts/remote-fonts';

// The blocks each face covers. Ordered: the first range that contains the code
// point wins, and HAN is deliberately last because which of the three CJK faces
// draws it is a property of the run's LANGUAGE, not of the character (see below).
const RANGES: ReadonlyArray<readonly [number, number, ScriptKey | 'han']> = [
  [0x0590, 0x05ff, 'hebrew'],
  [0x0600, 0x06ff, 'arabic'],
  [0x0750, 0x077f, 'arabic'],
  [0x08a0, 0x08ff, 'arabic'],
  // The scripts of India, a block each. The two dandas, U+0964 and U+0965, are
  // in the Devanagari block and are the full stop of Bengali, Gurmukhi and
  // Odia too, so they name no face of their own: every one of these carries
  // them, and a Bengali document that ends a sentence with one is not sent
  // for Devanagari as well.
  [0x0900, 0x0963, 'devanagari'],
  [0x0966, 0x097f, 'devanagari'],
  [0x0980, 0x09ff, 'bengali'],
  [0x0a00, 0x0a7f, 'gurmukhi'],
  [0x0a80, 0x0aff, 'gujarati'],
  [0x0b00, 0x0b7f, 'oriya'],
  [0x0b80, 0x0bff, 'tamil'],
  [0x0c00, 0x0c7f, 'telugu'],
  [0x0c80, 0x0cff, 'kannada'],
  [0x0d00, 0x0d7f, 'malayalam'],
  [0x0e00, 0x0e7f, 'thai'],
  [0x1100, 0x11ff, 'kr'], // Hangul Jamo
  [0x1cd0, 0x1cff, 'devanagari'], // Vedic extensions
  // Both symbol faces are fetched whenever either is called for, so these say
  // only which one is TRIED first — the other answers for what it lacks.
  // Arrows. Word for Mac draws those a run's face lacks in Cambria Math, all
  // 112 of which Noto Sans Math stands in for; Noto Sans Symbols has only ←
  // to ↙ and the second symbol face the white arrows the Wingdings bytes are
  // read as (⇦ ⇧ ⇨ ⇩ ⇪ ⇳), which keep the shape they had.
  [0x2190, 0x2199, 'symbols1'],
  [0x219a, 0x21ae, 'math'],
  [0x21af, 0x21af, 'symbols2'],
  [0x21b0, 0x21e5, 'math'],
  [0x21e6, 0x21f0, 'symbols2'],
  [0x21f1, 0x21f2, 'math'],
  [0x21f3, 0x21f3, 'symbols2'],
  [0x21f4, 0x21ff, 'math'],
  [0x2200, 0x22ff, 'math'], // mathematical operators
  [0x2300, 0x23ff, 'symbols1'], // technical
  [0x2400, 0x243f, 'symbols2'], // control pictures
  [0x2460, 0x24ff, 'symbols1'], // enclosed alphanumerics
  [0x2500, 0x27bf, 'symbols2'], // box drawing, geometric shapes, dingbats
  [0x27c0, 0x27ff, 'math'], // miscellaneous mathematical symbols A, arrows A
  // Arrows B, mathematical symbols B, supplemental operators: Noto Sans Math
  // draws all 640 of them, the two symbol faces five.
  [0x2900, 0x2aff, 'math'],
  [0x2b00, 0x2bff, 'symbols2'],
  [0x3000, 0x303f, 'han'], // CJK punctuation
  [0x3040, 0x30ff, 'jp'], // Hiragana + Katakana
  [0x3130, 0x318f, 'kr'], // Hangul compatibility Jamo
  [0x3400, 0x4dbf, 'han'],
  [0x4e00, 0x9fff, 'han'],
  [0xa8e0, 0xa8ff, 'devanagari'], // Devanagari extended
  [0xac00, 0xd7af, 'kr'], // Hangul syllables
  [0xf900, 0xfaff, 'han'],
  [0xfb1d, 0xfb4f, 'hebrew'],
  [0xfb50, 0xfdff, 'arabic'],
  [0xfe70, 0xfeff, 'arabic'],
  [0xff00, 0xffef, 'han'], // halfwidth + fullwidth forms
  // The pictures of Wingdings and Webdings Unicode encoded (see `fromSymbolFont`),
  // which Noto's two symbol faces draw, as they do most of these blocks.
  [0x1f100, 0x1f1ff, 'symbols1'], // enclosed alphanumeric supplement
  [0x1f300, 0x1f8ff, 'symbols2'], // pictographs, ornaments, shapes, arrows
];

// The mathematical operators every Latin substitute draws (Arimo, Tinos,
// Cousine and Carlito alike: ∂ ∆ ∏ ∑ − ∕ √ ∞ ∟ ∩ ∫ ≈ ≠ ≡ ≤ ≥, and the arrow ↨),
// which send for no face of their own: a minus sign is in most documents with
// a number.
const LATIN_MATH: ReadonlySet<number> = new Set([
  0x21a8, 0x2202, 0x2206, 0x220f, 0x2211, 0x2212, 0x2215, 0x221a, 0x221e, 0x221f, 0x2229, 0x222b,
  0x2248, 0x2260, 0x2261, 0x2264, 0x2265,
]);

/** The three faces unified Han is drawn in: Japanese, Korean, Chinese. */
export type HanFace = Extract<ScriptKey, 'jp' | 'kr' | 'sc'>;

/**
 * The face unified Han is drawn in for text in a language: Noto Sans JP for
 * Japanese, KR for Korean, SC for Chinese.
 *
 * Traditional Chinese (`zh-TW`, `zh-HK`) is drawn in SC as well, for want of
 * a Traditional face among the ones fetched. Noto Sans SC draws 這 個 們, in
 * the mainland's forms, and the simplified 这 应 们 beside them, which neither
 * Noto Sans JP nor KR has at all (`hb-shape` gives glyph 0 for each).
 *
 * @param lang A language tag (`"zh-CN"`, `"ja-JP"`, `"ko"`), any case.
 * @returns The face, or `undefined` when the language is none of the three.
 */
export function hanFaceOfLang(lang: string | undefined): HanFace | undefined {
  const primary = lang?.trim().toLowerCase().split(/[-_]/)[0];
  if (primary === 'ja') return 'jp';
  if (primary === 'ko') return 'kr';
  if (primary === 'zh') return 'sc';
  return undefined;
}

/**
 * The East Asian language a font's Windows character set is for — §18.4.1
 * `charset`, the one place a spreadsheet says which language its text is in.
 * Of poi-xlsx and lo-xlsx, the workbooks that hold Kana write 128 on their
 * fonts (50299.xlsx, 51519.xlsx) and the Chinese ones 134 (49273.xlsx,
 * tdf130104_indent.xlsx).
 *
 * @param charset The character set: 128 Shift-JIS, 129 Hangul, 130 Johab,
 *                134 GB 2312, 136 Big5.
 * @returns The language, or `undefined` for a character set of no East Asian one.
 */
export function langOfCharset(charset: number | undefined): string | undefined {
  switch (charset) {
    case 128:
      return 'ja-JP';
    case 129:
    case 130:
      return 'ko-KR';
    case 134:
      return 'zh-CN';
    case 136:
      return 'zh-TW';
    default:
      return undefined;
  }
}

/**
 * The writing system a character needs a face for, or `undefined` when a Latin
 * family covers it.
 *
 * @param cp       The code point.
 * @param hanFace  Which face draws unified Han here — the run's language's, else
 *                 the document's (see {@link scriptsInFlow}); defaults to Simplified.
 */
export function scriptForCodepoint(cp: number, hanFace: ScriptKey = 'sc'): ScriptKey | undefined {
  for (const [lo, hi, key] of RANGES) {
    if (cp < lo) break;
    if (cp <= hi) return key === 'han' ? hanFace : key;
  }
  return undefined;
}

/**
 * §17.3.2.26 — the slot of `w:rFonts` a character is set in: `ascii`,
 * `hAnsi` (high ANSI), `eastAsia` or `cs` (complex script).
 */
export type FontSlot = 'ascii' | 'hAnsi' | 'eastAsia' | 'cs';

// The blocks Word sets in a run's `ascii` font when the run is not complex
// script (see `fontSlotOf`): Hebrew, Arabic, Syriac, Arabic Supplement and
// Thaana, and the Hebrew and Arabic presentation forms. NKo (U+07C0) and what
// follows it, Arabic Extended-A (U+08A0) and the Latin ligatures before the
// Hebrew forms (U+FB01) are not among them: Word sets those in `hAnsi`, as it
// does Thai, Lao, Tibetan, Myanmar, Ethiopic, Khmer, Sinhala and the scripts
// of India.
const ASCII_SLOT_BLOCKS: ReadonlyArray<readonly [number, number]> = [
  [0x0590, 0x07bf],
  [0xfb1d, 0xfb4f],
  [0xfb50, 0xfdff],
  [0xfe70, 0xfeff],
];

// The blocks Word sets in `cs` when they stand in a list marker, whatever the
// marker's run says (see `fontSlotOf`): Hebrew through Arabic Extended-A, the
// scripts of India, Sinhala, Thai, Lao, Tibetan, Khmer, and the Hebrew and
// Arabic presentation forms. Cyrillic and Greek in a marker keep the text's
// slots. (Syriac, Thaana and NKo lie among them; with one face each at hand,
// as wide as Word's fallback, they could not be told apart.)
const MARKER_CS_BLOCKS: ReadonlyArray<readonly [number, number]> = [
  [0x0590, 0x08ff],
  [0x0900, 0x0dff],
  [0x0e00, 0x0eff],
  [0x0f00, 0x0fff],
  [0x1780, 0x17ff],
  [0xfb1d, 0xfdff],
  [0xfe70, 0xfeff],
];

/** Whether a code point falls in one of the sorted, disjoint blocks. */
function inBlocks(cp: number, blocks: ReadonlyArray<readonly [number, number]>): boolean {
  for (const [lo, hi] of blocks) {
    if (cp < lo) return false;
    if (cp <= hi) return true;
  }
  return false;
}

/**
 * §17.3.2.26 — the slot of a run's fonts Word sets a character in. A run that
 * is complex script — `w:rtl` (§17.3.2.30) or `w:cs` (§17.3.2.7) — is set in
 * `cs` whole, its digits and Latin too. Any other run sets ASCII in `ascii`,
 * East Asian text in `eastAsia`, Hebrew and Arabic in `ascii` as well (see
 * `ASCII_SLOT_BLOCKS`), and the rest above ASCII — Cyrillic, Greek, accented
 * Latin, curly quotes, Thai, NKo, the scripts of India and South-East Asia — in
 * `hAnsi`.
 *
 * Measured in Word for Mac by where the word after ten letters stood, and
 * where its line broke, with each slot naming a face of its own width. A run
 * whose ascii font is Verdana and whose hAnsi one is Courier New sets "split"
 * in Verdana and "Кириллица" in Courier New. Ten Arabic or Hebrew letters in
 * a run naming `w:ascii="Courier New" w:hAnsi="Tahoma" w:cs="Arial"` take
 * Courier New's 120pt at 20pt, and ten Thaana ones Noto Sans Thaana's when it
 * is the ascii font and Word's fallback's when any other slot names it; Thai,
 * Devanagari, Bengali, Gujarati, Oriya, Tamil, Telugu, Kannada, Malayalam,
 * Sinhala, Lao, Khmer and Tibetan ones take the hAnsi face's width, each
 * between two faces of its script that differ; under `w:rtl` or `w:cs` every
 * one of them takes the cs face's. (Gurmukhi, Myanmar, Ethiopic, NKo,
 * Samaritan and Mandaic have no two faces at hand that differ; Word names the
 * hAnsi face for them.)
 * `w:hint="cs"`, `w:hint="eastAsia"`, a `w:lang w:bidi` and a right-to-left
 * paragraph change none of it.
 *
 * A list marker (§17.9.6) is set otherwise: its Hebrew, Arabic, Indic, Thai,
 * Lao, Tibetan and Khmer letters go to `cs` though nothing in the mark or the
 * level says `w:rtl` (see `MARKER_CS_BLOCKS`). Four letters of each in a
 * level's `w:lvlText`, its fonts naming one face in `ascii` and `hAnsi` and
 * another in `cs`, take the cs face's width, and swap when the faces swap;
 * so do the letters `hebrew1`, `arabicAlpha`, `thaiLetters` and
 * `hindiConsonants` count in, and literal ones under `decimal` or `bullet`.
 * The marker's Latin, digits, Cyrillic and Greek keep the text's slots: "1"
 * and "HHHHH" in `ascii`, "ЖЖЖЖ" and "ΩΩΩΩ" in `hAnsi`, a `hebrew1` level's
 * Latin too.
 *
 * @param cp      The code point.
 * @param complex Whether the run is complex script: `w:rtl` or `w:cs`.
 * @param marker  Whether the character is a list marker's.
 * @returns The slot.
 */
export function fontSlotOf(cp: number, complex = false, marker = false): FontSlot {
  if (complex) return 'cs';
  if (cp <= 0x7f) return 'ascii';
  if (marker && inBlocks(cp, MARKER_CS_BLOCKS)) return 'cs';
  if (inBlocks(cp, ASCII_SLOT_BLOCKS)) return 'ascii';
  const script = scriptForCodepoint(cp);
  return script === 'kr' || script === 'jp' || script === 'sc' ? 'eastAsia' : 'hAnsi';
}

/**
 * The writing systems a document holds text in, beside the Latin one.
 *
 * Unified Han is written the same in Japanese, Korean and Chinese and drawn
 * differently in each, and the character does not say which. The run's
 * language does, where it names one of the three ({@link hanFaceOfLang}); a
 * deck with one Chinese slide and one Japanese needs both faces, and drawn in
 * Noto Sans JP alone its simplified 这 应 该 came out blank — that face has no
 * glyph for them. A run whose language names none of the three is left to the
 * document: Kana anywhere in it means Japanese, Hangul means Korean.
 *
 * @param flow The parsed document.
 * @returns The scripts to fetch a face for, and the face Han is drawn in where
 *          the run's language does not say.
 */
export function scriptsInFlow(flow: FlowDoc): {
  scripts: Set<ScriptKey>;
  hanFace: HanFace;
} {
  const scripts = new Set<ScriptKey>();
  // The face each run that holds unified Han asks for by its language, and
  // `undefined` for a run whose language names none.
  const asked = new Set<HanFace | undefined>();
  const read = (text: string, run: Run): void => {
    let han = false;
    for (const ch of text) {
      const cp = ch.codePointAt(0) ?? 0;
      if (cp < 0x0590) continue;
      // 'sc' here means "unified Han", the placeholder the default resolves
      // to — which face draws it is decided per run, below.
      const key = scriptForCodepoint(cp, 'sc');
      if (key === undefined) continue;
      if (key === 'sc') {
        han = true;
        continue;
      }
      // One symbol calls for both symbol faces. Neither covers the other's
      // half — ZapfDingbats.pdf prints the whole repertory, and read with the
      // second face alone its crosses and its circled numbers came out boxes —
      // and which of the two holds a given character is not something the
      // ranges above can say block by block.
      if (key === 'symbols1' || key === 'symbols2') {
        scripts.add('symbols1');
        scripts.add('symbols2');
        continue;
      }
      if (key === 'math' && LATIN_MATH.has(cp)) continue;
      scripts.add(key);
    }
    // The body carries the cascade's final properties (FlowDoc stage 6), so
    // a language a style or the document's defaults state is on the run.
    if (han) asked.add(hanFaceOfLang(run.properties.eastAsianLang));
  };

  forEachTextInFlow(flow, read);

  // Kana wins over Hangul: a Japanese document quotes Korean far less often
  // than the other way round, and either face draws the Han it shares. A run
  // in Japanese counts as Kana does, and one in Korean as Hangul: JP is then
  // fetched exactly when the answer is JP, and KR when it is KR, so the
  // layout — which is handed the faces, not this answer — reads it back from
  // which of them it was given (see `fallbackFaceKey`).
  const hanFace: HanFace =
    scripts.has('jp') || asked.has('jp')
      ? 'jp'
      : scripts.has('kr') || asked.has('kr')
        ? 'kr'
        : 'sc';
  for (const face of asked) scripts.add(face ?? hanFace);
  return { scripts, hanFace };
}

/**
 * Hand every run's text in a document to `read`: the body, the bands, the
 * notes and the comments, the cells of a table, the text of every shape and
 * of the drawings over a spreadsheet grid.
 *
 * @param flow The parsed document.
 * @param read Called with each run's text, and the run itself.
 */
export function forEachTextInFlow(flow: FlowDoc, read: (text: string, run: Run) => void): void {
  const shapeText = (shape: ShapeBlock): void => {
    if (shape.text) visit(shape.text.content);
    for (const child of shape.children ?? []) shapeText(child.shape);
  };
  const visit = (elements: ReadonlyArray<BodyElement>): void => {
    for (const el of elements) {
      if (el.kind === 'paragraph') {
        for (const run of el.paragraph.runs) read(run.text, run);
      } else if (el.kind === 'table') {
        for (const row of el.table.rows) for (const cell of row.cells) visit(cell.content);
        // …and the drawings over a spreadsheet grid (TableOverlay).
        visit(el.table.overlay?.drawings ?? []);
      } else if (el.kind === 'shape') {
        shapeText(el.shape);
      }
    }
  };
  visit(flow.body);
  for (const band of flow.headersFooters?.values() ?? []) visit(band);
  for (const note of flow.footnotes?.values() ?? []) visit(note);
  for (const separator of flow.footnoteSeparators?.values() ?? []) visit(separator);
  for (const separator of flow.endnoteSeparators?.values() ?? []) visit(separator);
  for (const note of flow.endnotes?.values() ?? []) visit(note);
  for (const comment of flow.comments?.values() ?? []) visit(comment.content);
}

/**
 * The companions a document's families need: those whose blocks its text
 * holds a character of (see `companionOf`). A Cambria document in Russian
 * needs Noto Serif for its letters; one in English does not, and is not sent
 * for it.
 *
 * @param flow     The parsed document.
 * @param families The substitute families it names.
 * @returns The companion families to fetch.
 */
export function companionsInFlow(flow: FlowDoc, families: Iterable<FamilyKey>): Set<FamilyKey> {
  const wanted = [...families].flatMap((key) => {
    const companion = companionOf(key);
    return companion ? [companion] : [];
  });
  const out = new Set<FamilyKey>();
  if (wanted.length === 0) return out;
  forEachTextInFlow(flow, (text) => {
    if (out.size === wanted.length) return;
    for (const ch of text) {
      const cp = ch.codePointAt(0) ?? 0;
      if (cp < 0x0370) continue;
      for (const c of wanted)
        if (c.ranges.some(([lo, hi]) => cp >= lo && cp <= hi)) out.add(c.family);
    }
  });
  return out;
}
