// Which writing system a character belongs to, and which of them a document
// needs a face for.
//
// The curated substitutes are Latin families. Greek and Cyrillic ride along in
// all but Caladea and Gelasio, which borrow them (see `companionsInFlow`); Hebrew in the
// Croscore three. Han, Kana, Hangul, Arabic, Thai, the scripts of India, the
// geometric symbols and most of mathematics do not, and 2145 characters of the
// corpus are exactly those — a notdef box every one. A face for them is fetched only when a
// document holds such a character (see `fetchScriptFont`), so the question
// this answers is: which ones.

import type { ChartTextStyle, Run, RunProperties, ScriptType } from '@/core/document-model';
import type { FlowDoc } from '@/core/ir/flow';
import type { FamilyKey, ScriptKey } from '@/core/fonts/remote-fonts';
import { metafileTexts } from '@/core/metafile/read';
import { forEachChartText } from '@/core/drawingml/chart-strings';
import { companionOf } from '@/core/fonts/remote-fonts';
import { forEachElementInFlow } from '@/core/ir/walk-flow';
import { mathText } from '@/core/document-model/math-text';
import { isEmojiGap } from '@/core/fonts/emoji-gap';
import { emojiUnits, hasEmojiSequence, isTextPresentation } from '@/core/font/emoji-sequences';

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
  // to ↙. The white arrows the Wingdings bytes are read as (⇦ ⇧ ⇨ ⇩ ⇪ ⇳)
  // keep the second symbol face's shape, which they had.
  [0x2190, 0x2199, 'symbols1'],
  [0x219a, 0x21e5, 'math'],
  [0x21e6, 0x21ea, 'symbols2'],
  [0x21eb, 0x21f2, 'math'],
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

// East Asian faces by name, lower-cased, full-width letters folded (NFKC):
// a name is one of them when it is the key whole or the key followed by more
// words (`MS PGothic`, `Yu Gothic UI`, `MingLiU_HKSCS`, `HiraKakuProN-W3`).
// Traditional Chinese faces draw in SC, as their language does (see
// {@link hanFaceOfLang}). Longest keys first, so `Hiragino Sans GB` is
// Chinese before `Hiragino Sans` is Japanese.
const HAN_FACE_NAMES: ReadonlyArray<readonly [string, HanFace]> = (
  [
    ...[
      'ms mincho',
      'ms pmincho',
      'ms gothic',
      'ms pgothic',
      'ms ui gothic',
      'ms 明朝',
      'ms p明朝',
      'meiryo',
      'yu mincho',
      'yumincho',
      'yu gothic',
      'yugothic',
      '游明朝',
      'hiragino mincho',
      'hiragino kaku gothic',
      'hiragino maru gothic',
      'hiragino sans',
      'hiraminpro',
      'hiraminpron',
      'hirakakupro',
      'hirakakupron',
      'hiramarupro',
      'hiramarupron',
      'osaka',
      'kozuka mincho',
      'kozuka gothic',
      'klee',
      'tsukushi',
      'toppan bunkyu',
      'ud digi kyokasho',
      'ipamincho',
      'ipagothic',
      'ipapmincho',
      'ipapgothic',
      'ipaexmincho',
      'ipaexgothic',
      'noto sans jp',
      'noto serif jp',
      'noto sans cjk jp',
      'noto serif cjk jp',
      'source han sans jp',
      'source han serif jp',
    ].map((name) => [name, 'jp'] as const),
    ...[
      'simsun',
      'nsimsun',
      'simhei',
      'kaiti',
      'fangsong',
      'microsoft yahei',
      'dengxian',
      'stsong',
      'stzhongsong',
      'stkaiti',
      'stfangsong',
      'stheiti',
      'stxihei',
      'songti sc',
      'songti tc',
      'heiti sc',
      'heiti tc',
      'kaiti sc',
      'kaiti tc',
      'pingfang sc',
      'pingfang tc',
      'pingfang hk',
      'lantinghei sc',
      'lantinghei tc',
      'hiragino sans gb',
      'pmingliu',
      'mingliu',
      'microsoft jhenghei',
      'dfkai-sb',
      'biaukai',
      'apple lisung',
      'apple ligothic',
      'lihei pro',
      'lisong pro',
      'noto sans sc',
      'noto serif sc',
      'noto sans tc',
      'noto serif tc',
      'noto sans hk',
      'noto sans cjk sc',
      'noto serif cjk sc',
      'noto sans cjk tc',
      'noto serif cjk tc',
      'source han sans sc',
      'source han sans cn',
      'source han sans tc',
      'source han sans tw',
      'source han serif sc',
      'source han serif cn',
      'source han serif tc',
      'wenquanyi',
      '宋体',
      '新宋体',
      '黑体',
      '楷体',
      '仿宋',
      '微软雅黑',
      '等线',
      '华文',
      '方正',
      '苹方',
      '新細明體',
      '細明體',
      '微軟正黑體',
      '標楷體',
      '蘋方',
      '儷黑',
      '儷宋',
    ].map((name) => [name, 'sc'] as const),
    ...[
      'batang',
      'batangche',
      'gungsuh',
      'gungsuhche',
      'gulim',
      'gulimche',
      'dotum',
      'dotumche',
      'malgun gothic',
      'applegothic',
      'applemyungjo',
      'apple sd gothic neo',
      'nanumgothic',
      'nanummyeongjo',
      'nanum gothic',
      'nanum myeongjo',
      'noto sans kr',
      'noto serif kr',
      'noto sans cjk kr',
      'noto serif cjk kr',
      'source han sans kr',
      'source han serif kr',
    ].map((name) => [name, 'kr'] as const),
  ] as Array<readonly [string, HanFace]>
).sort((a, b) => b[0].length - a[0].length);

// Families whose faces run their names straight on: the Japanese HG faces
// (`HGGothicE`, `HGPMinchoB`) and BIZ UD faces (`BIZ UDPGothic`).
const HAN_FACE_PREFIXES: ReadonlyArray<readonly [RegExp, HanFace]> = [
  [/^hg[a-z]/u, 'jp'],
  [/^biz ud/u, 'jp'],
];

/**
 * The face unified Han is drawn in for a run whose East Asian font is a face
 * of one of the three languages: Word draws the run's Han in that face, in its
 * own forms, whatever the run's language says, so the name says more than the
 * language does. A name holding Kana is Japanese, one holding Hangul Korean;
 * any other is read from a list of the Japanese, Chinese and Korean faces of
 * Office, macOS, Adobe and Noto, by Latin name or the script's own.
 *
 * @param name The run's East Asian font name, as the document writes it.
 * @returns The face, or `undefined` for a name of no East Asian face.
 */
export function hanFaceOfName(name: string | undefined): HanFace | undefined {
  if (name === undefined) return undefined;
  const folded = name.normalize('NFKC').trim().toLowerCase().replace(/\s+/gu, ' ');
  if (folded === '') return undefined;
  if (/[\u3040-\u30ff\u31f0-\u31ff]/u.test(folded)) return 'jp';
  if (/[\u1100-\u11ff\u3130-\u318f\uac00-\ud7af]/u.test(folded)) return 'kr';
  for (const [key, face] of HAN_FACE_NAMES) {
    if (!folded.startsWith(key)) continue;
    const next = folded.charAt(key.length);
    if (next === '' || next === ' ' || next === '-' || next === '_') return face;
    // A name in the script's own letters runs on without a blank: `华文宋体`,
    // `方正小标宋简体`.
    if (/[\u3400-\u9fff]/u.test(key)) return face;
  }
  for (const [re, face] of HAN_FACE_PREFIXES) if (re.test(folded)) return face;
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

// The blocks Word sets in `eastAsia` beside Han, Kana and Hangul (see
// `fontSlotOf`): the radicals and the signs describing an ideograph, Bopomofo,
// kanbun, strokes, ㇰ to ㇿ, the enclosed and the squared letters (㈱ ㊙ ㎡), old
// Hangul, and the forms of vertical and small punctuation (︱ ﹅ ﹪). The signs of
// the Book of Changes (䷀) are not among them. By the face Word for Mac's PDF
// names for 48 of them, MS Mincho or MS Gothic in `eastAsia` (our probe slot1,
// 24.12): ㇰ ㈠ ㈱ ㊙ ㋐ ㌀ ㎡ ﹅ in that face, the ones it has no glyph for in an East
// Asian fallback, an em wide. ﹐ and ﹪ come out in Apple Symbols, and Yi in a face
// of its own, which tells no slot: the first go with their block here.
const EAST_ASIAN_SLOT_BLOCKS: ReadonlyArray<readonly [number, number]> = [
  [0x2e80, 0x2fff],
  [0x3100, 0x312f],
  [0x3190, 0x33ff],
  [0xa960, 0xa97f],
  [0xd7b0, 0xd7ff],
  [0xfe10, 0xfe1f],
  [0xfe30, 0xfe6f],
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

/**
 * §17.3.2.26 `w:hint="eastAsia"` — how far a run's hint moves characters to its
 * eastAsia slot: `eastAsia` for the blocks Western and East Asian text share,
 * `chinese` for those and the Latin letters Chinese writes pinyin in, where the
 * run's East Asian language is Chinese (see {@link fontSlotOf}).
 */
export type SlotHint = 'eastAsia' | 'chinese';

/** The layout profile a character's slot is chosen under (the layout's `LayoutProfile`). */
export type SlotProfile = 'ream' | 'word' | 'libreoffice';

// The characters `w:hint="eastAsia"` moves to the eastAsia slot: the signs of
// Latin-1 the spec lists (¡ ¤ § ¨ ª, the soft hyphen, ¯ to ´, ¶ to º, ¼ to ¿,
// × and ÷), the spacing modifier letters, Greek to U+03CF, Cyrillic, and
// U+2000 to U+27BF — punctuation and its blanks, super- and subscripts,
// currency, letterlike signs, number forms, arrows, mathematical operators,
// technical signs, enclosed alphanumerics, box drawing, shapes, symbols and
// dingbats — the private use area and the Latin ligatures.
const HINT_BLOCKS: ReadonlyArray<readonly [number, number]> = [
  [0xa1, 0xa1],
  [0xa4, 0xa4],
  [0xa7, 0xa8],
  [0xaa, 0xaa],
  [0xad, 0xad],
  [0xaf, 0xb4],
  [0xb6, 0xba],
  [0xbc, 0xbf],
  [0xd7, 0xd7],
  [0xf7, 0xf7],
  [0x02b0, 0x02ff],
  [0x0370, 0x03cf],
  [0x0400, 0x04ff],
  [0x2000, 0x27bf],
  [0xe000, 0xf8ff],
  [0xfb00, 0xfb1c],
];

// …and, where the run's East Asian language is Chinese, the letters of pinyin:
// à á è é ê ì í ò ó ù ú ü, Latin Extended-A and -B, IPA, Latin Extended
// Additional and Extended-C.
const CHINESE_HINT_BLOCKS: ReadonlyArray<readonly [number, number]> = [
  [0xe0, 0xe1],
  [0xe8, 0xea],
  [0xec, 0xed],
  [0xf2, 0xf3],
  [0xf9, 0xfa],
  [0xfc, 0xfc],
  [0x0100, 0x02af],
  [0x1e00, 0x1eff],
  [0x2c60, 0x2c7f],
];

/** Whether a code point falls in one of the sorted, disjoint blocks. */
function inBlocks(cp: number, blocks: ReadonlyArray<readonly [number, number]>): boolean {
  for (const [lo, hi] of blocks) {
    if (cp < lo) return false;
    if (cp <= hi) return true;
  }
  return false;
}

/** A character's script class as LibreOffice reads it: a type, or weak. */
export type ScriptClass = ScriptType | 'weak';

// LibreOffice's script class of a character (i18nutil's `GetScriptClass`,
// libreoffice-26-8), by code point: its table of Unicode blocks where it names
// the block, and the class of the character's Unicode script where not (weak
// for Common, Inherited and unassigned; Latin for Latin, Greek, Cyrillic,
// Armenian, Georgian, Cherokee, Coptic, Runic, Ogham, Braille and a few more;
// Asian for Han, Hangul, Kana, Bopomofo and Yi; complex for the rest). Basic
// Latin to the spacing modifier letters is Latin whole, its digits and signs
// with it, but for the weak blank, no-break space, ² ³ ¹ and the tone marks
// ˇ ˊ ˋ ˙; a block of East Asian text is Asian whole, its punctuation too.
// Sorted, disjoint; what lies between is weak, and in the supplementary
// planes complex.
const LIBREOFFICE_CLASSES: ReadonlyArray<readonly [number, number, ScriptClass]> = [
  [0x0000, 0x02ff, 'latin'],
  [0x0300, 0x036f, 'weak'],
  [0x0370, 0x058f, 'latin'],
  [0x0590, 0x109f, 'complex'],
  [0x10a0, 0x10ff, 'latin'],
  [0x1100, 0x11ff, 'asian'],
  [0x1200, 0x139f, 'complex'],
  [0x13a0, 0x16ff, 'latin'],
  [0x1700, 0x18af, 'complex'],
  [0x18b0, 0x18ff, 'latin'],
  [0x1900, 0x1aaf, 'complex'],
  [0x1ab0, 0x1aff, 'weak'],
  [0x1b00, 0x1c7f, 'complex'],
  [0x1c80, 0x1cbf, 'latin'],
  [0x1cc0, 0x1ccf, 'complex'],
  [0x1cd0, 0x1cff, 'weak'],
  [0x1d00, 0x1dbf, 'latin'],
  [0x1dc0, 0x1dff, 'weak'],
  [0x1e00, 0x1fff, 'latin'],
  [0x2071, 0x2071, 'latin'],
  [0x207f, 0x207f, 'latin'],
  [0x2090, 0x209c, 'latin'],
  [0x2126, 0x2126, 'latin'],
  [0x212a, 0x212b, 'latin'],
  [0x2132, 0x2132, 'latin'],
  [0x214e, 0x214e, 'latin'],
  [0x2800, 0x28ff, 'latin'],
  [0x2c00, 0x2d2f, 'latin'],
  [0x2d30, 0x2ddf, 'complex'],
  [0x2de0, 0x2dff, 'latin'],
  [0x2e80, 0x4dbf, 'asian'],
  [0x4e00, 0xa4cf, 'asian'],
  [0xa4d0, 0xa63f, 'complex'],
  [0xa640, 0xa69f, 'latin'],
  [0xa6a0, 0xa6ff, 'complex'],
  [0xa720, 0xa7ff, 'latin'],
  [0xa800, 0xa95f, 'complex'],
  [0xa960, 0xa97f, 'asian'],
  [0xa980, 0xab2f, 'complex'],
  [0xab30, 0xabbf, 'latin'],
  [0xabc0, 0xabff, 'complex'],
  [0xac00, 0xd7ff, 'asian'],
  [0xf900, 0xfaff, 'asian'],
  [0xfb00, 0xfb1c, 'latin'],
  [0xfb1d, 0xfdff, 'complex'],
  [0xfe30, 0xfe4f, 'asian'],
  [0xfe70, 0xfeff, 'complex'],
  [0xff00, 0xffef, 'asian'],
  [0xfff0, 0xffff, 'weak'],
  [0x10100, 0x1013f, 'weak'],
  [0x10140, 0x1018f, 'latin'],
  [0x10190, 0x101ff, 'weak'],
  [0x10300, 0x1034f, 'latin'],
  [0x10450, 0x104af, 'latin'],
  [0x10780, 0x107bf, 'latin'],
  [0x10800, 0x1083f, 'latin'],
  [0x1d000, 0x1d7ff, 'weak'],
  [0x1df00, 0x1dfff, 'latin'],
  [0x1e000, 0x1e08f, 'latin'],
  [0x1f000, 0x1fbff, 'weak'],
  [0x20000, 0x3ffff, 'asian'],
  [0xe0000, 0x10ffff, 'weak'],
];

/**
 * LibreOffice's script class of a character: the type it is set by (see
 * `RunProperties.scriptType`), or weak, a character that takes its
 * neighbours' (see `withLibreOfficeScriptTypes`). By the table of Unicode
 * blocks of LibreOffice 26.8's i18nutil (`scriptclass.cxx`) and the script
 * of the character where the table names none: "abc", "123", "." and "(" are
 * Latin, "αβγ" and "ЖЗИ" too; Arabic, Hebrew, Thai and Devanagari complex,
 * Arabic-Indic digits among them; Han, Kana, Hangul, "。" and "１" Asian; the
 * blank, the no-break space, "—", "“", "€", "⅓" and combining marks weak.
 * LibreOffice's PDFs of our probes loscript1 to loscript3 set each so (21.12).
 *
 * @param cp The code point.
 * @returns Its class.
 */
export function libreOfficeScriptClass(cp: number): ScriptClass {
  if (cp === 0x01 || cp === 0x02 || cp === 0x20 || cp === 0xa0) return 'weak';
  if (cp === 0xb2 || cp === 0xb3 || cp === 0xb9) return 'weak';
  if (cp === 0x2c7 || cp === 0x2ca || cp === 0x2cb || cp === 0x2d9) return 'weak';
  let lo = 0;
  let hi = LIBREOFFICE_CLASSES.length - 1;
  while (lo <= hi) {
    const mid = (lo + hi) >> 1;
    const [from, to, type] = LIBREOFFICE_CLASSES[mid]!;
    if (cp < from) hi = mid - 1;
    else if (cp > to) lo = mid + 1;
    else return type;
  }
  return cp > 0xffff ? 'complex' : 'weak';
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
 * `w:hint="eastAsia"` sets the characters Western and East Asian text share in
 * `eastAsia` (see `HINT_BLOCKS`): ¡ § ° × ÷, Greek, Cyrillic, curly quotes,
 * dashes and blanks, arrows, mathematical signs, shapes; and, where the run's
 * East Asian language is Chinese, the letters of pinyin as well (see
 * `CHINESE_HINT_BLOCKS`). Measured in Word for Mac by the face its PDF names
 * for each of some 600 characters, the run naming Arial in `ascii` and `hAnsi`
 * and MS Gothic, Arial Unicode MS or another face in `eastAsia` (our probes
 * hint1 to hint6, 16.12): under the hint ¡ α — → ① take the eastAsia face,
 * ϐ Ԁ ἀ à keep Arial, and à ā ǎ ɑ ḿ go over with `w:lang w:eastAsia` zh-CN or
 * zh-TW but not ja-JP or ko-KR. ASCII and combining marks never go. Where the
 * slot is unset or names Times New Roman Word moves nothing: the caller passes
 * no hint then (see `wordSlotHint` in the layout).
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
 * LibreOffice sets a character by its own script instead (see
 * {@link libreOfficeScriptClass}), whatever its run says: a Latin letter in
 * `ascii`, `w:rtl` or not, and an Arabic one in `cs`, `w:rtl` or not; Cyrillic,
 * Greek and accented Latin in `ascii` too, for it reads no `w:hAnsi` ("ЖЗИ é"
 * in a run naming Courier New and Verdana comes out in Courier New, our probe
 * loscript2); East Asian text in `eastAsia`. A weak character, a blank or a
 * dash, is its neighbours' (see `withLibreOfficeScriptTypes`), `ascii` alone.
 *
 * @param cp      The code point.
 * @param complex Whether the run is complex script: `w:rtl` or `w:cs`; under
 *                `'libreoffice'`, whether the character is (see
 *                `RunProperties.scriptType`).
 * @param marker  Whether the character is a list marker's.
 * @param hint    The run's `w:hint="eastAsia"`, where it moves characters.
 * @param profile The layout profile whose rule sets it: Word's, which
 *                `'ream'` follows too, or LibreOffice's.
 * @returns The slot.
 */
export function fontSlotOf(
  cp: number,
  complex = false,
  marker = false,
  hint?: SlotHint,
  profile: SlotProfile = 'word',
): FontSlot {
  if (complex) return 'cs';
  if (profile === 'libreoffice') {
    const type = libreOfficeScriptClass(cp);
    return type === 'complex' ? 'cs' : type === 'asian' ? 'eastAsia' : 'ascii';
  }
  if (cp <= 0x7f) return 'ascii';
  if (marker && inBlocks(cp, MARKER_CS_BLOCKS)) return 'cs';
  if (
    hint !== undefined &&
    (inBlocks(cp, HINT_BLOCKS) || (hint === 'chinese' && inBlocks(cp, CHINESE_HINT_BLOCKS)))
  ) {
    return 'eastAsia';
  }
  if (inBlocks(cp, ASCII_SLOT_BLOCKS)) return 'ascii';
  if (inBlocks(cp, EAST_ASIAN_SLOT_BLOCKS)) return 'eastAsia';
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
    // An emoji written as several characters (a keycap, ❤️, a family) is
    // drawn whole in Noto Emoji, where it draws it as one picture, whatever
    // face draws its characters alone (see `emojiSequences`).
    if (
      hasEmojiSequence(text) &&
      emojiUnits(text).some((u) => [...u].length > 1 && !isTextPresentation(u))
    ) {
      scripts.add('emoji');
    }
    for (const ch of text) {
      const cp = ch.codePointAt(0) ?? 0;
      if (cp < 0x0590) continue;
      // An emoji no other face draws calls for Noto Emoji; one a symbol face
      // draws (👍 🀄) calls for those, below.
      if (isEmojiGap(cp)) {
        scripts.add('emoji');
        continue;
      }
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
    // a face or language a style or the document's defaults state is on the
    // run. The face's name speaks first (see `hanFaceOfName`).
    if (han) {
      asked.add(
        hanFaceOfName(run.properties.fontFamily?.eastAsia) ??
          hanFaceOfLang(run.properties.eastAsianLang),
      );
    }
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
 * of the drawings over a spreadsheet grid, and every string of a chart or a
 * metafile, as a run that states what either says of its face.
 *
 * @param flow The parsed document.
 * @param read Called with each run's text, and the run itself.
 */
export function forEachTextInFlow(flow: FlowDoc, read: (text: string, run: Run) => void): void {
  const chartText = (text: string, style: ChartTextStyle | undefined): void => {
    read(text, { text, properties: chartRunProperties(style) });
  };
  forEachElementInFlow(flow, (el) => {
    if (el.kind === 'paragraph') {
      for (const run of el.paragraph.runs) read(run.math ? mathText(run.math) : run.text, run);
    } else if (el.kind === 'chart') {
      const chart = flow.charts?.get(el.chart.chartRelId);
      if (chart) forEachChartText(chart, chartText);
    }
  });
  for (const { text, fontFamily } of metafileTexts(flow.resources)) {
    chartText(text, fontFamily ? { family: fontFamily, eastAsia: fontFamily } : undefined);
  }
}

/**
 * A chart's text as the run properties its faces are picked by.
 *
 * @param style The style of one part of the chart, if it states any.
 * @returns The run's fonts, weight, slant and East Asian language.
 */
export function chartRunProperties(
  style: Omit<ChartTextStyle, 'sizePt' | 'colorHex'> | undefined,
): Pick<RunProperties, 'fontFamily' | 'eastAsianLang' | 'bold' | 'italic'> {
  if (!style) return {};
  const { family, eastAsia, eastAsianLang, bold, italic } = style;
  return {
    ...(family !== undefined || eastAsia !== undefined
      ? {
          fontFamily: {
            ...(family !== undefined ? { ascii: family } : {}),
            ...(eastAsia !== undefined ? { eastAsia } : {}),
          },
        }
      : {}),
    ...(eastAsianLang !== undefined ? { eastAsianLang } : {}),
    ...(bold ? { bold } : {}),
    ...(italic ? { italic } : {}),
  };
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
  const count = new Set(wanted.map(({ family }) => family)).size;
  if (count === 0) return out;
  forEachTextInFlow(flow, (text) => {
    if (out.size === count) return;
    for (const ch of text) {
      const cp = ch.codePointAt(0) ?? 0;
      if (cp < 0x0370) continue;
      for (const c of wanted)
        if (c.ranges.some(([lo, hi]) => cp >= lo && cp <= hi)) out.add(c.family);
    }
  });
  return out;
}
