// Word's own bold of a face it has no bold of.
//
// Word for Mac makes the bold of such a face itself, and that bold is wider: in
// the PDF Word saves, a plain run is set at the face's own advances and every
// glyph of a bold one a fiftieth of the face's em wider, to the nearest unit of
// the face, half a unit up. That is 41/2048 em in a face of 2048 units
// (Century, Lucida Console, Stencil, Arial Unicode MS) and of 4096 (Gabriola),
// 40/2048 in one of 256 or 1024 (MS Gothic, SimHei, Gulim, Batang), 20/1000 in
// one of 1000 (Haettenschweiler, PT Serif Caption), 21/1025 in AppleMyungjo,
// 18/905 in Chalkduster, at any size (our probes, one line per face, plain and
// bold, of 47 faces, 16.12). An italic adds nothing. The blanks keep their
// width: the space, the no-break space, the thin space and the ideographic
// space. The en and em spaces are widened as any glyph, by the face Word draws
// them in, which for a face that has neither is Times New Roman, Arial or
// Cambria Math (see `WORD_MAC_BLANKS_FROM`): the first two have a bold of
// their own and widen nothing, Cambria Math has none. A face with a bold of
// its own sets its bold at that face's widths and no wider: Arial, Times New
// Roman, Calibri and Yu Gothic, Yu Gothic's Han too, and Helvetica Neue and
// STIX Two Text, the system's.
//
// What decides is the face Word DRAWS a character in. Han and Kana in a face
// without them (Arial, Times New Roman, Calibri) fall to MS Mincho, which has
// no bold, so a bold Arial run's 日 is 40/2048 em wider too; Hangul falls to
// Malgun Gothic, which has one. Where no layer names the eastAsia slot at all,
// the run's Latin face decides by its class (see `wordEastAsianFace`): Hangul
// after Times New Roman falls to Batang, which has no bold either.

import { isSymbolFace } from '@/core/metafile/symbol-fonts';
import { resolveFamilyKey } from '@/core/fonts/remote-fonts';
import { scriptForCodepoint } from '@/core/fonts/scripts';
import { wordSymbolFaceIsEastAsian, wordSymbolFallbackOf } from '@/core/fonts/word-symbol-fallback';
import {
  WORD_MAC_ARROW_COVER,
  WORD_MAC_BLANKS_FROM,
  WORD_MAC_BOLD_FACE_BLANKS_FROM,
  WORD_MAC_HANGUL_EM,
  WORD_MAC_HANGUL_FACES,
  WORD_MAC_HANGUL_FROM,
  WORD_MAC_HAN_FACES,
  WORD_MAC_HAN_FROM,
  WORD_MAC_LATIN_CLASS,
  WORD_MAC_LATIN_FROM,
  WORD_MAC_NO_BOLD,
  WORD_MAC_NO_BOLD_UNITS_PER_EM,
} from '@/core/fonts/word-mac-fonts';

/**
 * The blanks Word's own bold leaves as wide as they are: the space, the
 * no-break space, the thin space, the hair space and the ideographic space, in
 * MS Gothic, MS PGothic, Century and Lucida Console alike (our probes, 16.12).
 */
export const WORD_BOLD_UNWIDENED: ReadonlySet<number> = new Set([
  0x20, 0xa0, 0x2009, 0x200a, 0x3000,
]);

// …and the en and em spaces, where Word draws them in a face with a bold.
const UNWIDENED_EN_EM: ReadonlySet<number> = new Set([...WORD_BOLD_UNWIDENED, 0x2002, 0x2003]);

// The face Word draws Han and Kana in where a run's face has none, and Hangul.
const HAN_FALLBACK = 'ms mincho';
const HANGUL_FALLBACK = 'malgun gothic';
// …and, where the eastAsia slot is unset, after a sans and a roman Latin face.
const HAN_AFTER_SANS = 'ms gothic';
const HANGUL_AFTER_ROMAN = 'batang';

/**
 * The class Word gives a Latin face (see `WORD_MAC_LATIN_CLASS`): one of its
 * own by its PANOSE, one it has no file of by the class of the face that stands
 * in for it here (Courier is Courier New's, Segoe UI a sans), and an unnamed
 * one by Times New Roman's, the face Word sets it in.
 *
 * @param name The face's name.
 * @returns `mono`, `sans` or `roman`.
 */
function wordLatinClass(name: string | undefined): 'mono' | 'sans' | 'roman' {
  const key = name?.trim().toLowerCase();
  if (key === undefined || key === '') return 'roman';
  const known = WORD_MAC_LATIN_CLASS.get(key);
  if (known !== undefined) return known;
  const standIn = resolveFamilyKey(name);
  return standIn === 'cousine'
    ? 'mono'
    : standIn === 'arimo' || standIn === 'carlito' || standIn === 'comicrelief'
      ? 'sans'
      : 'roman';
}

/**
 * The face Word for Mac draws a symbol in where the face the run names lacks
 * it (see `word-symbol-fallback.ts`): Segoe UI Symbol's ☒, Cambria Math's ⦸,
 * Apple Color Emoji's ☀, and a box-drawing ━ in MS Gothic after a sans face,
 * in MS Mincho after another (our probe symfall1, 16.12) and after an East
 * Asian face of either class (cells1).
 *
 * @param cp    The code point.
 * @param latin The face the run names for it.
 * @returns The face's name, or `undefined` where Word's choice is not
 *          measured.
 */
export function wordSymbolFallback(cp: number, latin: string | undefined): string | undefined {
  const face = wordSymbolFallbackOf(cp);
  if (face === undefined) return undefined;
  if (face !== 'east-asian') return face;
  if (wordSymbolFaceIsEastAsian(latin)) return 'MS Mincho';
  return wordLatinClass(latin) === 'sans' ? 'MS Gothic' : 'MS Mincho';
}

/** The faces of `WORD_MAC_LATIN_FROM`, by the names a run gives them. */
const LATIN_FROM_NAMES: ReadonlyMap<string, string> = new Map([
  ['cambria', 'Cambria'],
  ['calibri', 'Calibri'],
  ['calibri light', 'Calibri Light'],
]);

/**
 * The face Word draws in what a face it has without Latin letters lacks (see
 * {@link wordLatinFrom}), whatever the character: the face a document naming
 * Geeza Pro asks for beside it.
 *
 * @param name A face a run names.
 * @returns `Cambria`, `Calibri` or `Calibri Light`, or `undefined`.
 */
export function wordLatinFromFace(name: string): string | undefined {
  const entry = WORD_MAC_LATIN_FROM.get(name.trim().toLowerCase());
  return entry === undefined ? undefined : LATIN_FROM_NAMES.get(entry[0]);
}

/**
 * Whether a character is one `wordLatinFrom` judges: the Latin, Latin-1,
 * Latin Extended and general punctuation characters, and the currency and
 * letterlike signs.
 */
function latinJudged(cp: number): boolean {
  return (
    (cp >= 0x20 && cp <= 0x7e) ||
    (cp >= 0xa0 && cp <= 0x24f) ||
    (cp >= 0x1e00 && cp <= 0x1eff) ||
    (cp >= 0x2010 && cp <= 0x204f) ||
    (cp >= 0x20a0 && cp <= 0x20cf) ||
    (cp >= 0x2100 && cp <= 0x214f)
  );
}

/**
 * Whether a character is of the script of a face Word has without Latin
 * letters (see `WORD_MAC_LATIN_FROM`): one `wordLatinFrom` does not judge,
 * Geeza Pro's ء, not its `x` or its digits. Word sets such a character on the
 * line it sets that face's script at (`wordFaceLine`), whatever face draws it.
 *
 * @param name The face the character's slot names.
 * @param cp   The code point.
 * @returns `true` where the name is such a face and the character is not one
 *          `wordLatinFrom` judges.
 */
export function wordNoLatinScript(name: string | undefined, cp: number): boolean {
  if (name === undefined || cp < 0x20 || latinJudged(cp)) return false;
  return WORD_MAC_LATIN_FROM.has(name.trim().toLowerCase());
}

/**
 * The face Word draws a character in where the face the run names is one it
 * has without Latin letters (see `WORD_MAC_LATIN_FROM`) and lacks that
 * character: Geeza Pro's `x` and `0` in Cambria, Noto Sans Javanese's in
 * Calibri. Only the Latin, Latin-1, Latin Extended and general punctuation
 * characters are judged, and the currency and letterlike signs; the face's
 * own space, full stop or digits stay its own.
 *
 * @param name The face the character's slot names.
 * @param cp   The code point.
 * @returns The face's name (`Cambria`, `Calibri`, `Calibri Light`), or
 *          `undefined` where Word draws the character as it would anyway.
 */
export function wordLatinFrom(name: string | undefined, cp: number): string | undefined {
  if (name === undefined || !latinJudged(cp)) return undefined;
  const entry = WORD_MAC_LATIN_FROM.get(name.trim().toLowerCase());
  if (entry === undefined) return undefined;
  const [face, kept] = entry;
  if (kept.some(([a, z]) => cp >= a && cp <= z)) return undefined;
  return LATIN_FROM_NAMES.get(face);
}

/**
 * The face Word draws a Han, Kana or Hangul character in where the face the
 * run's eastAsia slot names has none of it. A slot that names a face, or that
 * a theme pointer leaves empty, falls to MS Mincho, and Hangul to Malgun
 * Gothic, but where Word's measured lists say otherwise, by the name
 * (`WORD_MAC_HANGUL_FROM`: Batang after Times New Roman and the proportional
 * Mincho, Song and Ming faces; `WORD_MAC_HAN_FROM`). A slot no layer names
 * falls by the class of the run's Latin face (see {@link wordLatinClass}):
 * after a monospaced one to MS Mincho and Malgun Gothic, after a sans one to
 * MS Gothic and Malgun Gothic, after any other to MS Mincho and Batang.
 * Helvetica's is roman. Measured in Word for Mac's PDF of our probes (hangul4,
 * eaunset1, named1; 16.12), Word's own Office theme among them.
 *
 * @param name  The face the eastAsia slot names: `''` for an empty theme
 *              pointer, `undefined` where no layer names one.
 * @param cp    The code point, Han, Kana or Hangul.
 * @param latin The face the run's ascii slot names.
 * @returns The face, lower-cased.
 */
export function wordEastAsianFace(
  name: string | undefined,
  cp: number,
  latin: string | undefined,
): string {
  const hangul = scriptForCodepoint(cp) === 'kr';
  if (name !== undefined) {
    const key = name.trim().toLowerCase();
    if (!hangul) return WORD_MAC_HAN_FROM.get(key) ?? HAN_FALLBACK;
    return WORD_MAC_HANGUL_FROM.get(key) ?? HANGUL_FALLBACK;
  }
  const kind = wordLatinClass(latin);
  if (hangul) return kind === 'roman' ? HANGUL_AFTER_ROMAN : HANGUL_FALLBACK;
  return kind === 'sans' ? HAN_AFTER_SANS : HAN_FALLBACK;
}

/**
 * The face Word draws a Han, Kana or Hangul character in: the face the run's
 * eastAsia slot names where it has the script (MS Mincho's Han, Batang's
 * Hangul), else the one Word falls back to (see {@link wordEastAsianFace}). A
 * line holding the character stands on this face's line: Hangul in a run that
 * names MS Mincho on Malgun Gothic's, not on MS Mincho's (our probe named1).
 *
 * @param name  The face the eastAsia slot names, if any.
 * @param cp    The code point, Han, Kana or Hangul.
 * @param latin The face the run's ascii slot names.
 * @returns The face, lower-cased.
 */
export function wordEastAsianDrawingFace(
  name: string | undefined,
  cp: number,
  latin: string | undefined,
): string {
  return wordDrawingFace(name, cp, latin) ?? wordEastAsianFace(name, cp, latin);
}

/**
 * §17.3.2.26 — the face Word draws the characters a run's `w:hint="eastAsia"`
 * moves to its eastAsia slot in (see `fontSlotOf`): the face the slot names
 * where Word has it with Han or Hangul — MS Gothic, SimSun, Batang, Arial
 * Unicode MS — else the one it falls to for Han, MS Mincho. Arial's,
 * Georgia's, Calibri's, Courier New's, Consolas's, Symbol's and Apple
 * Symbols' ¡ α – → ① ★ ° and their blanks are MS Mincho's under the hint, and
 * so are an empty theme pointer's (Word for Mac's PDF of our probes hint4 and
 * hint6, 16.12).
 *
 * @param name The face the eastAsia slot names, `''` for an empty theme pointer.
 * @returns The face's name, lower-cased where Word falls back.
 */
export function wordHintFace(name: string): string {
  const key = name.trim().toLowerCase();
  if (WORD_MAC_HAN_FACES.has(key) || WORD_MAC_HANGUL_FACES.has(key)) return name;
  return wordEastAsianFace(name, 0x6f22, undefined);
}

/**
 * Whether Word has no bold of a face, and makes its own: a family among Word
 * for Mac's own fonts with no face whose style says Bold and none of weight 600
 * or more, by any of its names (see {@link WORD_MAC_NO_BOLD}).
 *
 * @param name The family's name.
 * @returns `true` where Word makes the bold itself.
 */
export function wordHasNoBold(name: string): boolean {
  return WORD_MAC_NO_BOLD.has(name.trim().toLowerCase());
}

/**
 * The face Word draws a character in, for a run naming `name` in the
 * character's slot: that face, but for Han, Kana and Hangul it has no glyphs
 * for, which fall to MS Mincho and Malgun Gothic, and for the en and em spaces
 * of a face with neither (see the head of this module). Lower-cased.
 *
 * @param name  The face the character's slot names, if any.
 * @param cp    The code point.
 * @param latin The face the run's ascii slot names, by whose class East Asian
 *              text falls where the eastAsia slot is unset (see
 *              {@link wordEastAsianFace}).
 * @returns The face, or `undefined` where the slot names none and the
 *          character is not East Asian.
 */
function wordDrawingFace(name: string | undefined, cp: number, latin?: string): string | undefined {
  const key = name?.trim().toLowerCase();
  const script = scriptForCodepoint(cp);
  if (script === 'kr')
    return key !== undefined && WORD_MAC_HANGUL_FACES.has(key)
      ? key
      : wordEastAsianFace(name, cp, latin);
  if (script === 'jp' || script === 'sc')
    return key !== undefined && WORD_MAC_HAN_FACES.has(key)
      ? key
      : wordEastAsianFace(name, cp, latin);
  if ((cp === 0x2002 || cp === 0x2003) && key !== undefined)
    return WORD_MAC_BLANKS_FROM.get(key) ?? WORD_MAC_BOLD_FACE_BLANKS_FROM.get(key) ?? key;
  return key;
}

// MS Gothic and MS Mincho, by both their names: Word sets the en, thin and hair
// spaces at the half-em cell of their Latin, and the em space at a whole em,
// but at the cell in a bold, which its own bold then widens (our probes, 8 to
// 48 pt, plain and bold, with and without Japanese in the document, 16.12).
// The three-, four- and six-per-em spaces are a third, a quarter and a sixth
// of the half em of their em dash, the figure and punctuation spaces the cell
// (our probe hint4, 16.12).
const CELL_BLANKS: ReadonlySet<string> = new Set([
  'ms gothic',
  'ms mincho',
  'ｍｓ ゴシック',
  'ｍｓ 明朝',
]);

// MS PGothic, MS PMincho and MS UI Gothic: Word sets the en and em spaces at
// the width of the face's en and em dashes, 129 and 171 of its 256 units, not
// at its own 128 and 256, and the thin, hair and ideographic spaces at its own.
const PROPORTIONAL_BLANKS: ReadonlySet<string> = new Set([
  'ms pgothic',
  'ms pmincho',
  'ms ui gothic',
  'ｍｓ ｐゴシック',
  'ｍｓ ｐ明朝',
]);
const CELL_SPACE_WIDTHS: ReadonlyMap<number, number> = new Map([
  [0x2004, 1 / 6],
  [0x2005, 1 / 8],
  [0x2006, 1 / 12],
  [0x2007, 1 / 2],
  [0x2008, 1 / 2],
]);
// The three-, four- and six-per-em spaces are a third, a quarter and a sixth of
// the em dash's 171, the figure space as wide as a digit, 160, and the
// punctuation space as a full stop, 80 (our probe hint4, 16.12).
const PROPORTIONAL_BLANK_WIDTHS: ReadonlyMap<number, number> = new Map([
  [0x2002, 129 / 256],
  [0x2003, 171 / 256],
  [0x2004, 171 / 768],
  [0x2005, 171 / 1024],
  [0x2006, 171 / 1536],
  [0x2007, 160 / 256],
  [0x2008, 80 / 256],
  [0x2009, 32 / 256],
  [0x200a, 16 / 256],
  [0x3000, 170 / 256],
]);

// Consolas: every blank at the cell of the face, 1126 of 2048 units, bold or not.
const CONSOLAS_BLANKS: ReadonlySet<number> = new Set([0x2002, 0x2003, 0x2009, 0x200a]);

/**
 * The width, in ems, Word sets a blank at in a face whose blanks Ream's
 * stand-in sets at other widths, before its own bold widens it: MS Gothic's and
 * MS Mincho's en, thin and hair spaces at half an em, their em space at one em
 * but half in a bold, their three-, four- and six-per-em spaces at a sixth, an
 * eighth and a twelfth; MS PGothic's, MS PMincho's and MS UI Gothic's en and
 * em spaces at the width of their dashes; Consolas's en, em, thin and hair
 * spaces at its cell (see the constants above).
 *
 * @param name The face the blank's slot names, if any.
 * @param cp   The code point.
 * @param bold Whether the run is bold.
 * @returns The width, or `undefined` where Word sets the stand-in's.
 */
export function wordBlankWidth(
  name: string | undefined,
  cp: number,
  bold: boolean,
): number | undefined {
  const key = name?.trim().toLowerCase();
  if (key === undefined) return undefined;
  if (key === 'consolas') return CONSOLAS_BLANKS.has(cp) ? 1126 / 2048 : undefined;
  if (CELL_BLANKS.has(key)) {
    if (cp === 0x2003) return bold ? 0.5 : 1;
    return cp === 0x2002 || cp === 0x2009 || cp === 0x200a ? 0.5 : CELL_SPACE_WIDTHS.get(cp);
  }
  return PROPORTIONAL_BLANKS.has(key) ? PROPORTIONAL_BLANK_WIDTHS.get(cp) : undefined;
}

/**
 * The width, in ems, Word sets a Hangul character at, for a run naming `name`
 * in its slot: one em in Malgun Gothic, which it falls to, and in Batang,
 * Gulim, Dotum, Gungsuh and Arial Unicode MS, less in the system's Apple SD
 * Gothic Neo and AppleMyungjo (see `WORD_MAC_HANGUL_EM`); a halfwidth jamo
 * (U+FFA0–FFDC) half an em, in Malgun Gothic, the faces without one falling to
 * it. Noto Sans KR, which stands in for them all, sets each at 0.92 em.
 *
 * @param name  The face the character's slot names, if any.
 * @param cp    The code point.
 * @param latin The face the run's ascii slot names (see {@link wordEastAsianFace}).
 * @returns The width, or `undefined` where `cp` is not Hangul.
 */
export function wordHangulWidth(
  name: string | undefined,
  cp: number,
  latin?: string,
): number | undefined {
  if (cp >= 0xffa0 && cp <= 0xffdc) return 0.5;
  if (scriptForCodepoint(cp) !== 'kr') return undefined;
  return WORD_MAC_HANGUL_EM.get(wordDrawingFace(name, cp, latin) ?? HANGUL_FALLBACK) ?? 1;
}

/**
 * How much wider, in ems, Word's own bold of a face sets each glyph it widens:
 * a fiftieth of the face's em, to the nearest unit of the face (see the head
 * of this module).
 *
 * @param name The face's name.
 * @returns The widening in ems, or 0 where Word has a bold of the face.
 */
export function wordOwnBoldWidening(name: string | undefined): number {
  const key = name?.trim().toLowerCase();
  if (key === undefined || !WORD_MAC_NO_BOLD.has(key)) return 0;
  const unitsPerEm = WORD_MAC_NO_BOLD_UNITS_PER_EM.get(key) ?? 2048;
  return Math.round(unitsPerEm / 50) / unitsPerEm;
}

/**
 * The face Word for Mac draws the emoji arrows in (↔ ↕ ↖ ↗ ↘ ↙ ↩ ↪) where it
 * does not draw them in the run's face (see {@link wordEmojiStretches}): Apple
 * Color Emoji, at its 1 em and on its line (our probes arrows1 and emoji1,
 * 16.12).
 */
export const WORD_EMOJI_FACE = 'Apple Color Emoji';

/** The emoji arrows, in the order of the bits of `WORD_MAC_ARROW_COVER`. */
const WORD_EMOJI_ARROWS: ReadonlyArray<number> = [
  0x2194, 0x2195, 0x2196, 0x2197, 0x2198, 0x2199, 0x21a9, 0x21aa,
];

/** Whether a character is one of the emoji arrows. */
export function isWordEmojiArrow(cp: number): boolean {
  return WORD_EMOJI_ARROWS.includes(cp);
}

/**
 * Whether the cut of a face Word has maps an emoji arrow (see
 * `WORD_MAC_ARROW_COVER`): Arial's ↔ and ↕, Calibri's ↔ to ↙, all eight of
 * regular Cambria's. A symbol face draws its own glyph at the arrow's byte
 * (Symbol's AB is ↔) and is never sent to Apple Color Emoji, so it counts as
 * mapping it.
 *
 * @param name   The face the character's slot names.
 * @param cp     The code point, an emoji arrow.
 * @param bold   Whether the run is bold.
 * @param italic Whether the run is italic.
 */
export function wordFaceHasArrow(
  name: string | undefined,
  cp: number,
  bold: boolean,
  italic: boolean,
): boolean {
  if (name !== undefined && isSymbolFace(name)) return true;
  const bit = WORD_EMOJI_ARROWS.indexOf(cp);
  if (bit < 0 || name === undefined) return false;
  const masks = WORD_MAC_ARROW_COVER.get(name.trim().toLowerCase());
  if (masks === undefined) return false;
  const mask = masks[bold ? (italic ? 3 : 1) : italic ? 2 : 0];
  return (mask & (1 << bit)) !== 0;
}

/**
 * Whether the cut of a face Word has maps every arrow of U+2190–21FF (see
 * `WORD_MAC_ARROW_COVER`): regular Cambria, whose stand-in lacks most of them.
 */
function wordFaceHasArrowBlock(name: string | undefined, bold: boolean, italic: boolean): boolean {
  const masks =
    name === undefined ? undefined : WORD_MAC_ARROW_COVER.get(name.trim().toLowerCase());
  return masks !== undefined && (masks[bold ? (italic ? 3 : 1) : italic ? 2 : 0] & 0x100) !== 0;
}

/**
 * Whether Word for Mac sets a character as an emoji: the emoji arrows, `‼`,
 * and every character from U+2000 up it draws in {@link WORD_EMOJI_FACE}
 * where a face lacks it (`FALLBACK_RANGES`, which from U+2300 to U+2BFF are
 * Unicode's emoji, `☺ ♀ ♠ ♥ ▪` the faces have among them). Not `©` or `®`,
 * which Word keeps in the run's face before a character it lacks, where `™`
 * and `‼` go to Apple Color Emoji (our probe pull5, 20.12).
 */
export function isWordEmoji(cp: number): boolean {
  return isWordEmojiArrow(cp) || cp === 0x203c || wordSymbolFallbackOf(cp) === WORD_EMOJI_FACE;
}

const PICTOGRAPHIC = /\p{Extended_Pictographic}/u;

/**
 * Whether Word for Mac draws a character of the supplementary planes that the
 * run's face lacks in {@link WORD_EMOJI_FACE}, an em wide: a pictograph from
 * U+1F000 on (😀 🎉 🧡 🫠, and 🀄 🃏 🅰, which Ream draws from a symbol
 * face) or a regional indicator alone, in Arial, Calibri and Times New Roman
 * alike, 12.0 pt at 12 pt (our probes emo2 and emoseq1, 21.12). Not a skin
 * tone alone, nor 𝄞, which Word draws as the face's missing glyph.
 *
 * @param cp The code point.
 */
export function isWordSupplementaryEmoji(cp: number): boolean {
  if (cp < 0x1f000) return false;
  return (cp >= 0x1f1e6 && cp <= 0x1f1ff) || PICTOGRAPHIC.test(String.fromCodePoint(cp));
}

/**
 * The emoji of a run Word draws in {@link WORD_EMOJI_FACE} (see
 * {@link isWordEmoji}). Word takes each unbroken stretch of them together:
 * the whole stretch to Apple Color Emoji where the face the run names lacks
 * any emoji of it, or lacks the character right after it, and the whole
 * stretch in that face otherwise. A lone ↔ in Arial is Arial's; ↔ before ↖, ↚
 * or ∈, which Arial lacks, is an emoji, but not after them, nor before a
 * space, a letter or ←; and Calibri, which maps ↔ to ↙, draws `↔↕↖↗↘↙` itself
 * and sends it to Apple Color Emoji before ↚ (our probe arrowctx1, Arial,
 * Calibri and Courier New, 16.12). So is every emoji Arial has: a ♥ alone,
 * after ☿ or ⌟, before a space, `a` or another ♥ is Arial's, and an emoji
 * before ☿ or ⌟, or beside ☹, which Arial lacks, as `♥♥☿` and `☹♥` (our
 * probes pull1 and pull5, Arial, Calibri and Times New Roman, 20.12). One
 * emoji is drawn one way throughout a run: where it stands twice, the first
 * decides.
 *
 * @param text   The run's text.
 * @param nameOf The face the slot of a character names.
 * @param bold   Whether the run is bold.
 * @param italic Whether the run is italic.
 * @param lacks  Whether the face a character other than an emoji arrow is set
 *               in lacks it. An arrow of U+2190–21FF is one Word's face has
 *               where it maps them all (regular Cambria's ↚), whatever its
 *               stand-in lacks.
 * @returns The emoji drawn in Apple Color Emoji.
 */
export function wordEmojiStretches(
  text: string,
  nameOf: (cp: number) => string | undefined,
  bold: boolean,
  italic: boolean,
  lacks: (cp: number) => boolean,
): ReadonlySet<number> {
  const out = new Set<number>();
  const decided = new Set<number>();
  const cps = Array.from(text, (ch) => ch.codePointAt(0) ?? 0);
  for (let i = 0; i < cps.length; ) {
    if (!isWordEmoji(cps[i]!)) {
      i++;
      continue;
    }
    let end = i;
    while (end < cps.length && isWordEmoji(cps[end]!)) end++;
    const stretch = cps.slice(i, end);
    const after = cps[end];
    const block =
      after !== undefined &&
      after >= 0x2190 &&
      after <= 0x21ff &&
      wordFaceHasArrowBlock(nameOf(after), bold, italic);
    const emoji =
      stretch.some((cp) =>
        isWordEmojiArrow(cp) ? !wordFaceHasArrow(nameOf(cp), cp, bold, italic) : lacks(cp),
      ) ||
      (after !== undefined && !block && lacks(after));
    for (const cp of stretch) {
      if (decided.has(cp)) continue;
      decided.add(cp);
      // A symbol face's arrow is the glyph at its byte, never an emoji.
      const named = nameOf(cp);
      if (emoji && !(named !== undefined && isSymbolFace(named))) out.add(cp);
    }
    i = end;
  }
  return out;
}

/**
 * The faces that draw all eight of their emoji arrows at one width, and that
 * width in ems: Menlo's cell (1233 of 2048 units), Arial Unicode MS's 1460,
 * MS Gothic's and MS Mincho's half an em. One value a face, as wide as Word
 * draws every arrow of it in its PDF of our probe arrows2 (16.12), regular
 * and bold, and as the face's own program has them; the faces whose arrows
 * differ in width (Cambria Math, Segoe UI Symbol, Apple Symbols, Meiryo...)
 * have none, and Ream draws theirs at its stand-ins' widths.
 */
const WORD_OWN_ARROW_EM: ReadonlyMap<string, number> = new Map([
  ['menlo', 1233 / 2048],
  ['arial unicode ms', 1460 / 2048],
  ['ms gothic', 1 / 2],
  ['ms mincho', 1 / 2],
]);

/**
 * The width Word draws an emoji arrow at where the face the character's slot
 * names draws it itself (see {@link wordEmojiStretches}) at one width for all
 * eight: Menlo's `↖` 0.6 em, where Ream's stand-in for it, the math face's,
 * is 0.75. Word's own bold of the face widens it as any glyph.
 *
 * @param name   The face the character's slot names.
 * @param cp     The code point.
 * @param bold   Whether the run is bold.
 * @param italic Whether the run is italic.
 * @returns The width in ems before any bold, or `undefined` where the face
 *          draws it at a width of its own or does not draw it.
 */
export function wordOwnArrowEm(
  name: string | undefined,
  cp: number,
  bold: boolean,
  italic: boolean,
): number | undefined {
  if (name === undefined || !isWordEmojiArrow(cp) || !wordFaceHasArrow(name, cp, bold, italic))
    return undefined;
  return WORD_OWN_ARROW_EM.get(name.trim().toLowerCase());
}

/**
 * The blanks Word for Mac stands on a line as it does any character, at their
 * own size, in the face it draws them in: every blank but the space, the en,
 * em and four-per-em spaces of its own list and the ideographic space, which
 * it sets the line's height without. A 72 pt no-break space lifts a line of
 * 12 pt Arial to 82.8 pt, where a 72 pt space or em space leaves it 13.9 (our
 * probes blankline1, blanks2 and blanks3, 16.12).
 */
export const WORD_LINE_BLANKS: ReadonlySet<number> = new Set([
  0xa0, 0x1680, 0x2000, 0x2001, 0x2004, 0x2006, 0x2007, 0x2008, 0x2009, 0x200a, 0x202f, 0x205f,
]);

/**
 * The face whose line a blank of {@link WORD_LINE_BLANKS} stands on: where
 * Word draws a face's en and em spaces in another face (see
 * `WORD_MAC_BLANKS_FROM`), it draws its quads, thin, hair, figure,
 * punctuation and narrow no-break spaces there too, and a thin space of
 * Courier New, Lucida Console or Andale Mono stands on Cambria Math's line;
 * the no-break space stays in the face. The Ogham space mark Word draws in
 * Segoe UI Historic whatever the face, and the medium mathematical space in
 * Cambria Math where the face has none (Arial, Aptos, Georgia, Courier New
 * among 24 faces; our probes blankline1, blanks3 and blanks4, 16.12).
 *
 * @param name The face the run names for the blank.
 * @param cp   The code point.
 * @returns The face, lower-cased, or `undefined` where Word draws the blank
 *          in the run's own face.
 */
export function wordBlankLineFace(name: string | undefined, cp: number): string | undefined {
  if (cp === 0x1680) return 'segoe ui historic';
  const key = name?.trim().toLowerCase();
  if (cp === 0x205f)
    return key !== undefined && MATH_SPACE_FACES.has(key) ? undefined : 'cambria math';
  if (key === undefined || !((cp >= 0x2000 && cp <= 0x200a) || cp === 0x202f)) return undefined;
  return WORD_MAC_BLANKS_FROM.get(key) ?? WORD_MAC_BOLD_FACE_BLANKS_FROM.get(key);
}

// The faces of Word's that draw the medium mathematical space themselves, of
// the 24 our probe blanks4 set it in (16.12).
const MATH_SPACE_FACES: ReadonlySet<string> = new Set([
  'calibri',
  'cambria',
  'cambria math',
  'consolas',
  'helvetica',
  'helvetica neue',
  'menlo',
  'segoe ui',
  'tahoma',
  'times',
  'times new roman',
]);

/**
 * The characters Word's own bold of a face leaves as wide as they are: the
 * blanks of {@link WORD_BOLD_UNWIDENED}, and the en and em spaces of a face
 * that has neither where Word draws them in a face with a bold of its own
 * (Times New Roman, Arial; see `WORD_MAC_BLANKS_FROM`). Those it draws in
 * Cambria Math are widened, by Cambria Math's 41/2048 em.
 *
 * @param name The face's name.
 * @returns The code points.
 */
export function wordBoldUnwidened(name: string | undefined): ReadonlySet<number> {
  const from = WORD_MAC_BLANKS_FROM.get(name?.trim().toLowerCase() ?? '');
  return from !== undefined && !WORD_MAC_NO_BOLD.has(from) ? UNWIDENED_EN_EM : WORD_BOLD_UNWIDENED;
}

/**
 * How much wider, in ems, Word sets a character of a bold run than a plain
 * one: the widening of the face it draws the character in where it makes the
 * bold of that face itself (see {@link wordOwnBoldWidening}), none where the
 * face has a bold or the character is a blank Word's bold leaves alone (see
 * the head of this module).
 *
 * @param name  The face the character's slot names in the run, as Word reads
 *              it (its substitute, where Word has no font of the name).
 * @param cp    The code point.
 * @param latin The face the run's ascii slot names (see {@link wordEastAsianFace}).
 * @returns The widening in ems, or 0.
 */
export function wordBoldWidening(name: string | undefined, cp: number, latin?: string): number {
  if (WORD_BOLD_UNWIDENED.has(cp)) return 0;
  return wordOwnBoldWidening(wordDrawingFace(name, cp, latin));
}
