// ECMA-376 Part 1 §17.8.3 — the face Word for Mac sets a font name in that it
// does not have, which a document's font table (`word/fontTable.xml`) decides.
//
// Measured in Word for Mac 16 on our own probes (`.git/wip-unk-font/word`,
// `.git/wip-unk-font2/word`), by where ten characters at 20pt put the word after
// them ("abcdefghij", "WWWWWiiiii" and "ABCDE01234", strings no two faces of the
// probe set alike). Word keeps the face it first found for a name for as long as
// it runs, whatever a later document's font table says, so every probe name was
// one Word had not met before.
//
// What Word for Mac has is a lot (`word-mac-fonts.ts`): the families its own
// font list names (Office's faces and the system's), the faces it finds by their
// own names (`Gill Sans Light`, `Helvetica Neue Light`), macOS's families, and
// Office's cloud fonts, which it downloads when a document asks for one. Each
// name of Word's and the system's lists was probed, and those Word did not set
// in a face of that name are cut: it lists Heiti SC and PingFang SC and finds
// neither, and of macOS's Hiragino Kaku Gothic ProN it finds only the faces
// (`Hiragino Kaku Gothic ProN W3`). A name
// the document's own fonts or a font provider answer — a face embedded in the
// document, or installed where Ream renders it — is taken as one Word would have
// had too. Such a name is set in its own face, its entry unread.
//
// Any other name Word reads first as it reads names it has no font of:
// - a name of its lists it set in another face is that face, by a table of its
//   own (`WORD_READINGS`): `Courier` Courier New, `Times` Times New Roman,
//   `Avenir Roman` Avenir Book;
// - a name it has (a family, a face found by its own name, one of Office's
//   cloud fonts) with Bold, Italic, Oblique, Regular, Normal or BoldItalic
//   after it, by a space or a comma, is that name's upright face, the style
//   the run's to set: `Georgia Italic`, `Calibri,Bold`, `Arial Narrow,BoldItalic`,
//   `Avenir Next Medium Italic` and `Open Sans Bold` drew in Georgia, Calibri,
//   Arial Narrow, Avenir Next Medium and Open Sans, where `Georgia Light` and
//   `Georgia Roman` were Cambria (our probes italname1, italname2 and namevar1
//   to namevar7, 16.12, of about 450 names Word had not met; a probe of 921
//   names on 15.12 had drawn most of these in Cambria and some in another
//   family's face, which Word's later probes did not repeat). After one of the
//   names Word aliases, it is the alias (`Adobe Garamond Pro Bold` is
//   Garamond);
// - a name whose part before a hyphen is a family Word has is that family
//   (`Verdana-Bold`, `Calibri-Light`, `Optima-Bold`) — no other PostScript
//   name: Office's own `CenturySchoolbook-Bold` and `BookAntiqua-Italic` were
//   Cambria;
// - any name opening with "Arial" is Arial, "Times" Times New Roman, "Courier"
//   Courier New, "Helvetica" Arial, "Palatino" Palatino Linotype and "Segoe"
//   Segoe UI, however it goes on (`Arial CYR`, `Arialish`,
//   `TimesNewRomanPSMT`, `Courier-Bold`, `HelveticaNeueLT Std Lt`, `SegoeUI`);
// - any opening with "Liberation Serif" is Times New Roman, "Liberation Sans"
//   Arial and "DejaVu Sans" Verdana (`Liberation Sans Narrow`, `DejaVu Sans
//   Mono`; not `LiberationSans`);
// - a few names are Word's own fonts: Tms Rmn, CG Times, New York and
//   Thorndale Times New Roman; Helv and Albany Arial; MS Sans Serif Microsoft
//   Sans Serif; Myriad Pro Segoe UI; Adobe Garamond Pro Garamond;
// - and a name it lacks with Bold Italic, BoldItalic, Bold Oblique or Italic
//   Bold after it, by a space, is Arial, whatever its entry's family (our
//   invented names in probes namevar8 to namevar10, 16.12): the same name
//   with a comma, a hyphen or one style word is a name Word lacks.
// Every other name is one Word lacks, whatever face Ream's substitute tables
// would have drawn it in: Liberation Mono, Carlito, Caladea, Arimo, Tinos,
// Cousine, DejaVu Serif, Linux Libertine G, OpenSymbol, Frutiger and Minion Pro
// were all set as the unknown names were. So is a name in another script than
// Latin, but for Office's faces' names in their languages (メイリオ, 宋体, 바탕,
// `WORD_MAC_LOCAL_NAMES`): the system's (ヒラギノ角ゴシック, 宋體-簡, بغداد) are
// names Word lacks, and one with a font table entry is set as the entry says,
// as any name is (our probes named1, nonascii1 and namedline3, 16.12).
//
// Where Word has no font of a name, the font table decides:
// - an entry of a Shift-JIS, Hangul, GB2312 or Big5 character set is set in a
//   face of that script, by its family, ahead of any reading of the name: Yu
//   Gothic for Shift-JIS whatever the family; Batang for a roman Hangul entry
//   and Malgun Gothic for any other; SimSun or Microsoft YaHei for GB2312;
//   PMingLiU or Microsoft JhengHei for Big5. An entry naming an alternative
//   Word has is set in that alternative where it is an East Asian face (Arial
//   Unicode MS and MS Gothic were, for Shift-JIS), and otherwise in the face
//   Word pairs with a Latin one, by the character set and the family alone —
//   the alternative's kind (Verdana, Georgia, Courier New) and the pitch play
//   no part (`EAST_ASIAN_CHARSETS`): a roman entry in Hiragino Mincho ProN,
//   Batang, SimSun or PMingLiU, a swiss one in Yu Gothic, Dotum, Microsoft
//   YaHei Light or Microsoft JhengHei, a modern one in a face of fixed
//   half-width Latin, and the rest as the table has it. LibreOffice's
//   "Liberation Serif" with Times New Roman for its alternative and a
//   Shift-JIS character set is so Hiragino Mincho ProN, not Times;
// - an entry of the symbol character set is read as text in the symbol
//   encoding, which Word draws in a symbol font only: one whose alternative is
//   a symbol font Word has (Symbol, Wingdings, Wingdings 2, Webdings) is set in
//   that font, its Latin letters drawing its symbols (`a` is Symbol's α); any
//   other draws every character, spaces too, as the missing-glyph box of the
//   alternative where Word has it (Georgia's, Times New Roman's, Courier New's,
//   even Segoe UI Symbol's) and of Arial otherwise, whatever the family
//   (`wordBoxFace`);
// - else Word's reading of the name above, where it has one;
// - else, with no entry, Yu Gothic for a name holding Han, Kana, Hangul or a
//   full-width letter (宋體-簡, 存在しない書体, 없는글꼴, Ｚｚｑｘ, `Zzqx 漢`),
//   its Latin and its Han, and Cambria for any other, in Cyrillic, Greek,
//   Arabic or Thai letters alike (our probes namedline1 and namedline2);
// - else the entry's `w:altName`, when Word has a font of that very name — an
//   alternative it lacks too, one it only reads as its own (`Tms Rmn`), or
//   one written as a list (`Georgia,Arial`) is passed over, and an
//   alternative's own entry is not read;
// - else an entry of the Vietnamese character set is set in Arial; a Hebrew one
//   in Times New Roman if roman, Tahoma if modern, Arial otherwise; an Arabic
//   one in Sakkal Majalla, Tahoma or Arial alike; a Thai one in Angsana New if
//   roman and Browallia New otherwise;
// - and any other — Latin, Greek, Cyrillic, Turkish, Baltic, central European,
//   Mac, OEM, Johab, or none stated — in Cambria for `w:family` roman and in
//   Calibri for every other family (swiss, modern, script, decorative, auto, or
//   none written);
// - `w:panose1` and `w:pitch` play no part: a swiss entry carrying Arial's
//   PANOSE, Times New Roman's or Impact's is Calibri alike, a roman one with
//   Arial's or Georgia's is Cambria, a fixed pitch changes neither.

import {
  MAC_SYSTEM_FAMILIES,
  OFFICE_CLOUD_FONTS,
  WORD_MAC_FACES,
  WORD_MAC_FAMILIES,
  WORD_MAC_LOCAL_NAMES,
  WORD_READINGS,
} from '@/core/fonts/word-mac-fonts';
import { isZapfDingbatsCharacter } from '@/core/fonts/dingbats';
import { windowsCodePageByte } from '@/core/fonts/windows-code-pages';
import { fromSymbolFont, symbolFaceLacks } from '@/core/metafile/symbol-fonts';

/** What a document's font table says of one font (§17.8.3), as far as Word reads it for a font it lacks. */
export interface WordFontEntry {
  /** §17.8.3.1 `w:altName`, as written. */
  readonly altName?: string;
  /** §17.8.3.6 `w:family`, lower-cased; absent where the entry writes none. */
  readonly family?: string;
  /** §17.8.3.2 `w:charset`, in upper-case hex; absent where the entry writes none. */
  readonly charset?: string;
}

/**
 * The openings that make any longer name one of Word's own families to it,
 * however it goes on (`Arial Kursiv`, `Arialish`, `Times-Roman`,
 * `TimesNewRoman`, `Courier Newer`, `HelveticaNeue`, `PalatinoLinotype-Roman`,
 * `SegoeUI`), lower-cased, by the family: Helvetica's is Arial, its metric
 * twin, as `Helvetica Neue LT Std` and `Helvetica-Bold` were.
 */
const WORD_FAMILY_PREFIXES: ReadonlyArray<readonly [string, string]> = [
  ['arial', 'Arial'],
  ['times', 'Times New Roman'],
  ['courier', 'Courier New'],
  ['helvetica', 'Arial'],
  ['palatino', 'Palatino Linotype'],
  ['segoe', 'Segoe UI'],
];

/** Names Word reads as one of its own fonts, lower-cased, by that font. */
const WORD_ALIASES: ReadonlyMap<string, string> = new Map([
  ['tms rmn', 'Times New Roman'],
  ['cg times', 'Times New Roman'],
  ['new york', 'Times New Roman'],
  ['thorndale', 'Times New Roman'],
  ['thorndale amt', 'Times New Roman'],
  ['helv', 'Arial'],
  ['albany', 'Arial'],
  ['albany amt', 'Arial'],
  ['ms sans serif', 'Microsoft Sans Serif'],
  ['segoe', 'Segoe UI'],
  // The PDF's name of the face, read in Zapf Dingbats' encoding as that is
  // (Word for Mac's PDF of our probe, 16.12; see `READ_BY_BYTE`).
  ['zapfdingbats', 'Zapf Dingbats'],
  ['system', 'Calibri'],
  ['calibri (body)', 'Calibri'],
  ['calibri (headings)', 'Calibri'],
  ['myriad pro', 'Segoe UI'],
  ['myriad pro cond', 'Segoe UI'],
  ['myriad pro semibold', 'Segoe UI'],
  ['myriad pro light', 'Segoe UI Light'],
  ['adobe garamond pro', 'Garamond'],
]);

/**
 * The openings of the names Word sets in one of its faces, however they go on
 * (`Liberation Sans Narrow`, `Liberation Sansx`, `DejaVu Sans Mono`; not
 * `LiberationSans`), lower-cased, by that face.
 */
const WORD_ALIAS_PREFIXES: ReadonlyArray<readonly [string, string]> = [
  ['liberation serif', 'Times New Roman'],
  ['liberation sans', 'Arial'],
  ['dejavu sans', 'Verdana'],
];

/** The families (§17.18.30) Word pairs a face by; `auto` stands for no family too. */
type PairFamily = 'roman' | 'swiss' | 'modern' | 'script' | 'decorative' | 'auto';

/**
 * The East Asian character sets (§17.8.3.2), by the face Word sets an entry of
 * one in: with no alternative it has, roman and otherwise; with one (a Latin
 * face), by the entry's family. Measured in Word for Mac with Verdana, Georgia
 * and Courier New for the alternative, which set the same face; an entry with
 * no family is set as an `auto` one.
 */
const EAST_ASIAN_CHARSETS: ReadonlyMap<
  string,
  {
    readonly roman: string;
    readonly other: string;
    readonly paired: Readonly<Record<PairFamily, string>>;
  }
> = new Map([
  [
    '80', // SHIFTJIS
    {
      roman: 'Yu Gothic',
      other: 'Yu Gothic',
      paired: {
        roman: 'Hiragino Mincho ProN',
        swiss: 'Yu Gothic',
        modern: 'MS Mincho',
        script: 'MS Mincho',
        decorative: 'MS Mincho',
        auto: 'Heiti TC Light',
      },
    },
  ],
  [
    '81', // HANGUL
    {
      roman: 'Batang',
      other: 'Malgun Gothic',
      paired: {
        roman: 'Batang',
        swiss: 'Dotum',
        modern: 'BatangChe',
        script: 'Batang',
        decorative: 'Batang',
        auto: 'AppleGothic',
      },
    },
  ],
  [
    '86', // GB2312
    {
      roman: 'SimSun',
      other: 'Microsoft YaHei',
      paired: {
        roman: 'SimSun',
        swiss: 'Microsoft YaHei Light',
        modern: 'SimHei',
        script: 'Brush Script MT',
        decorative: 'SimSun',
        auto: 'SimSun',
      },
    },
  ],
  [
    '88', // CHINESEBIG5
    {
      roman: 'PMingLiU',
      other: 'Microsoft JhengHei',
      paired: {
        roman: 'PMingLiU',
        swiss: 'Microsoft JhengHei',
        modern: 'MingLiU',
        script: 'PMingLiU',
        decorative: 'PMingLiU',
        auto: 'Songti TC Light',
      },
    },
  ],
]);

/** The family an entry is paired by: its own where Word knows it, else `auto`. */
function pairFamily(family: string | undefined): PairFamily {
  return family === 'roman' ||
    family === 'swiss' ||
    family === 'modern' ||
    family === 'script' ||
    family === 'decorative'
    ? family
    : 'auto';
}

/**
 * The East Asian faces Word has that an entry of an East Asian character set
 * takes as its alternative as written, lower-cased. Arial Unicode MS and MS
 * Gothic were measured; the rest are faces of the same scripts.
 */
const EAST_ASIAN_FACES: ReadonlySet<string> = new Set([
  'arial unicode ms',
  'ms gothic',
  'ms pgothic',
  'ms ui gothic',
  'ms mincho',
  'ms pmincho',
  'meiryo',
  'meiryo ui',
  'yu gothic',
  'yu gothic ui',
  'yu mincho',
  'hiragino mincho pron',
  'hiragino kaku gothic pron',
  'hiragino sans',
  'malgun gothic',
  'batang',
  'batangche',
  'gulim',
  'gulimche',
  'dotum',
  'dotumche',
  'gungsuh',
  'gungsuhche',
  'apple sd gothic neo',
  'applegothic',
  'applemyungjo',
  'microsoft yahei',
  'microsoft yahei ui',
  'simsun',
  'nsimsun',
  'simhei',
  'dengxian',
  'fangsong',
  'kaiti',
  'pingfang sc',
  'songti sc',
  'stsong',
  'pmingliu',
  'mingliu',
  'microsoft jhenghei',
  'microsoft jhenghei ui',
  'pingfang tc',
  'songti tc',
]);

/**
 * Whether Word knows a face as an East Asian one (see `EAST_ASIAN_FACES`):
 * where it draws a U+00AD typed in the text with the face's own glyph, as
 * MS Gothic, MS Mincho, SimSun, BatangChe, MS PGothic and Malgun Gothic draw
 * theirs, where a Latin face draws its hyphen (our probe shy1, 17.12).
 *
 * @param name The face's name.
 * @returns Whether it is one.
 */
export function wordEastAsianName(name: string): boolean {
  return EAST_ASIAN_FACES.has(name.trim().toLowerCase());
}

/** The other character sets Word sets an entry of in a face of their script, by family. */
const SCRIPT_CHARSETS: ReadonlyMap<
  string,
  { readonly roman: string; readonly modern: string; readonly other: string }
> = new Map([
  ['A3', { roman: 'Arial', modern: 'Arial', other: 'Arial' }], // VIETNAMESE
  ['B1', { roman: 'Times New Roman', modern: 'Tahoma', other: 'Arial' }], // HEBREW
  ['B2', { roman: 'Sakkal Majalla', modern: 'Tahoma', other: 'Arial' }], // ARABIC
  ['DE', { roman: 'Angsana New', modern: 'Browallia New', other: 'Browallia New' }], // THAI
]);

/** The character set of symbol fonts (§17.8.3.2). */
const SYMBOL_CHARSET = '02';

/**
 * The symbol fonts Word has, lower-cased: an entry of the symbol character
 * set naming one for its alternative is set in it. Measured for all but
 * Wingdings 3, which is of their kind.
 */
const SYMBOL_FACES: ReadonlySet<string> = new Set([
  'symbol',
  'wingdings',
  'wingdings 2',
  'wingdings 3',
  'webdings',
]);

/**
 * The faces of pictures Word reads a run's text in by byte, besides
 * {@link SYMBOL_FACES}: Monotype Sorts, which it has, as its glyph at the byte
 * or at its own code U+F0xx; Zapf Dingbats, which it has no face of, as the
 * character ITC Zapf Dingbats' encoding gives the byte, drawn in a face that
 * has it — `l` is ● in Times New Roman, `x` ❘ in Segoe UI Symbol — and not at
 * U+F0xx, which it draws as U+FFFD (Word for Mac's PDF of our probe, 16.12).
 * Neither stands in for a font Word lacks.
 */
const READ_BY_BYTE: ReadonlySet<string> = new Set([
  'monotype sorts',
  'zapf dingbats',
  'zapfdingbats',
]);

/** Of {@link READ_BY_BYTE}, the names Word reads no U+F0xx code in. */
const NO_OWN_CODES: ReadonlySet<string> = new Set(['zapf dingbats', 'zapfdingbats']);

/**
 * Whether Word reads a face's text by byte and has no face of it, Zapf
 * Dingbats (see {@link READ_BY_BYTE}): it sets the pictures as Cambria's text
 * (see `wordZapfDingbatsFace`).
 *
 * @param face The family a run names.
 * @returns Whether it is one.
 */
export function wordPicturesWithoutFace(face: string): boolean {
  return NO_OWN_CODES.has(face.trim().toLowerCase());
}

/**
 * Whether Word draws `text`, set in `face`, in that face: the pictures of a
 * face Word reads by byte and has (Monotype Sorts, see {@link READ_BY_BYTE}),
 * which the layout draws in a face it falls back to. Word sets Monotype Sorts'
 * ❘, its `x`, at Monotype Sorts' line, 1648 of 2048 above and 407 below
 * (probe lines3, 16.12); Zapf Dingbats', which it has no face of, in a face
 * that has the picture.
 *
 * @param face The family the text's slot names.
 * @param text The text as the layout has it, the pictures read.
 */
export function wordDrawsPictures(face: string, text: string): boolean {
  const key = face.trim().toLowerCase();
  if (!READ_BY_BYTE.has(key) || NO_OWN_CODES.has(key)) return false;
  let pictures = false;
  for (const ch of text) {
    const cp = ch.codePointAt(0) ?? 0;
    if (cp === 0x20) continue;
    if (!isZapfDingbatsCharacter(cp)) return false;
    pictures = true;
  }
  return pictures;
}

/** The face whose missing-glyph box Word draws a symbol entry in with no alternative it has. */
const BOX_FACE = 'Arial';

/**
 * The style words Word reads past after a name it has, by a space or a comma,
 * taking that name's upright face (the run sets the style): `Georgia Italic`,
 * `Calibri,Bold`, `Georgia BoldItalic`, `Tahoma Oblique`, `Skia Normal` and
 * `Avenir Next Medium,Italic` were drawn in Georgia, Calibri, Tahoma, Skia and
 * Avenir Next Medium. Other words are not read: `Georgia Light`, `Georgia
 * Roman`, `Georgia Book` and `Georgia Kursiv` were Cambria, as a name Word
 * lacks (our probes italname1, italname2 and namevar1 to namevar7, 16.12).
 * One word is read past before two: `Avenir Next Demi Bold Bold` was Avenir
 * Next Demi Bold.
 */
const STYLE_SUFFIXES: ReadonlyArray<RegExp> = [
  /(?:,\s*|\s+)(?:bolditalic|bold|italic|oblique|regular|normal)$/,
  /(?:,\s*|\s+)(?:bold\s+italic|bold\s+oblique|italic\s+bold|bold\s+bold)$/,
];

/**
 * A bold and italic style after a name Word lacks, by a space: Word sets the
 * name in Arial whatever its font table entry's family, roman or swiss
 * (`Qorvane Bold Italic`, `Qorvanf BoldItalic`, `Qorvang Bold Oblique`), where
 * the same name with a comma (`Qorvanh,BoldItalic`), a hyphen or one style
 * word is read as any name it lacks (our probes namevar8 to namevar10, 16.12).
 */
const BOLD_ITALIC_SUFFIX = /\s(?:bold\s*italic|bold\s+oblique|italic\s+bold)$/;

/** Whether a lower-cased name is a family Word has, by any list of them. */
function isWordFamily(key: string): boolean {
  return WORD_MAC_FAMILIES.has(key) || MAC_SYSTEM_FAMILIES.has(key) || OFFICE_CLOUD_FONTS.has(key);
}

/**
 * Whether a font name holds a character of the East Asian scripts, Han, Kana
 * or Hangul, or a full-width or half-width form: the names Word sets in Yu
 * Gothic where it lacks them and the font table has no entry (see
 * {@link wordSubstituteFont}).
 */
function eastAsianName(name: string): boolean {
  for (const ch of name) {
    const cp = ch.codePointAt(0) ?? 0;
    if (
      (cp >= 0x1100 && cp <= 0x11ff) ||
      (cp >= 0x3000 && cp <= 0x30ff) ||
      (cp >= 0x3130 && cp <= 0x318f) ||
      (cp >= 0x31f0 && cp <= 0x31ff) ||
      (cp >= 0x3400 && cp <= 0x4dbf) ||
      (cp >= 0x4e00 && cp <= 0x9fff) ||
      (cp >= 0xac00 && cp <= 0xd7af) ||
      (cp >= 0xf900 && cp <= 0xfaff) ||
      (cp >= 0xff00 && cp <= 0xffef) ||
      (cp >= 0x20000 && cp <= 0x3ffff)
    )
      return true;
  }
  return false;
}

/** Whether Word has a font of a lower-cased name: a family, or a face found by its own name. */
function hasExactly(key: string): boolean {
  return isWordFamily(key) || WORD_MAC_FACES.has(key) || WORD_MAC_LOCAL_NAMES.has(key);
}

/**
 * Whether Word for Mac has a font of this very name: one of its own families
 * or cloud fonts, one of the system's families, or a face it finds by its own
 * name (`Gill Sans Light`). A name only Ream's substitute tables know
 * (Liberation Mono, Carlito) is not one, nor one Word only reads as one of its
 * own (`Arial CYR`, `Liberation Sans`).
 *
 * @param name The family name, as a document writes it.
 * @returns `true` where Word sets the name in a face of that name.
 */
export function wordHasFont(name: string): boolean {
  return hasExactly(name.trim().toLowerCase());
}

/**
 * The face Word reads a name it has no font of as (see the head of this
 * module): its measured reading of a name it lists, one of Word's aliases, a
 * name it has with style words after it, the family before a hyphen, or a
 * family a name opens with; and Arial for a name it lacks with a bold and
 * italic style after it.
 *
 * @param name The name, trimmed.
 * @param key  The same, lower-cased.
 * @returns The face, or `undefined` where Word does not read the name as one.
 */
function wordReadingOf(name: string, key: string): string | undefined {
  const measured = WORD_READINGS.get(key);
  if (measured !== undefined) return measured;
  const alias = WORD_ALIASES.get(key);
  if (alias !== undefined) return alias;
  for (const [prefix, face] of WORD_ALIAS_PREFIXES) if (key.startsWith(prefix)) return face;
  for (const suffix of STYLE_SUFFIXES) {
    const style = suffix.exec(key);
    if (style === null) continue;
    const base = key.slice(0, style.index);
    if (hasExactly(base) || OFFICE_CLOUD_FONTS.has(base)) return name.slice(0, style.index);
    const aliased = WORD_ALIASES.get(base);
    if (aliased !== undefined) return aliased;
  }
  // 宋体-简 and 宋体-繁 are SimSun's 宋体 so (our probe named1, 16.12).
  const hyphen = key.indexOf('-');
  const before = key.slice(0, hyphen);
  if (hyphen > 0 && (isWordFamily(before) || WORD_MAC_LOCAL_NAMES.has(before)))
    return name.slice(0, hyphen);
  // Longer only: `Segoe` alone is one of Word's aliases.
  for (const [prefix, face] of WORD_FAMILY_PREFIXES)
    if (key.length > prefix.length && key.startsWith(prefix)) return face;
  if (BOLD_ITALIC_SUFFIX.test(key)) return 'Arial';
  return undefined;
}

/** A name Word has no font of, with what the document's font table says of it. */
interface UnknownName {
  /** The name, trimmed. */
  readonly trimmed: string;
  /** The same, lower-cased. */
  readonly key: string;
  readonly entry: WordFontEntry | undefined;
  /** The entry's character set; Latin (`00`) where it states none. */
  readonly charset: string;
  /** The entry's alternative, where Word or the document has a font of that very name. */
  readonly alt: string | undefined;
}

/**
 * A name as Word meets it in a document: `undefined` where it has a face of
 * its own (Word's, embedded, or a font provider's); else its font table
 * entry, read as far as Word reads it.
 */
function unknownName(
  name: string,
  table: ReadonlyMap<string, WordFontEntry>,
  own: (name: string) => boolean,
): UnknownName | undefined {
  const trimmed = name.trim();
  if (trimmed === '' || own(trimmed)) return undefined;
  const key = trimmed.toLowerCase();
  if (hasExactly(key)) return undefined;
  const entry = table.get(key);
  const rawAlt = entry?.altName?.trim();
  const alt =
    rawAlt !== undefined &&
    rawAlt !== '' &&
    !/[,;]/.test(rawAlt) &&
    (own(rawAlt) || hasExactly(rawAlt.toLowerCase()))
      ? rawAlt
      : undefined;
  return { trimmed, key, entry, charset: entry?.charset ?? '00', alt };
}

/**
 * §17.8.3 — the face Word sets a font name in, where it has no font of that
 * name: by an entry of an East Asian character set, a face of its script; by
 * one of the symbol set, the symbol font its alternative names; else the face
 * Word reads the name as; else the font table entry's alternative name where
 * Word has a font of it; else by the entry's character set and family —
 * Cambria for roman and Calibri for any other where the set is Latin; where
 * the table has no entry for it, Yu Gothic for a name in an East Asian script
 * and Cambria for any other.
 *
 * @param name  The family name, as the document writes it.
 * @param table The document's font table, by lower-cased name.
 * @param own   Whether the document has a face of its own for a name, embedded
 *              or answered by a font provider (asked with the name as written).
 * @returns The face to set the name in, or `undefined` where the name has a
 *          face of its own or is a symbol font Word draws as boxes (see
 *          {@link wordBoxFace}).
 */
export function wordSubstituteFont(
  name: string,
  table: ReadonlyMap<string, WordFontEntry>,
  own: (name: string) => boolean,
): string | undefined {
  const unknown = unknownName(name, table, own);
  if (unknown === undefined) return undefined;
  const { trimmed, key, entry, charset, alt } = unknown;
  const roman = entry?.family === 'roman';
  if (entry !== undefined) {
    if (charset === SYMBOL_CHARSET) {
      return alt !== undefined && SYMBOL_FACES.has(alt.toLowerCase()) ? alt : undefined;
    }
    const eastAsian = EAST_ASIAN_CHARSETS.get(charset);
    if (eastAsian !== undefined) {
      if (alt === undefined) return roman ? eastAsian.roman : eastAsian.other;
      if (EAST_ASIAN_FACES.has(alt.toLowerCase())) return alt;
      return eastAsian.paired[pairFamily(entry.family)];
    }
  }
  const reading = wordReadingOf(trimmed, key);
  if (reading !== undefined) return reading;
  if (entry === undefined) return eastAsianName(trimmed) ? 'Yu Gothic' : 'Cambria';
  if (alt !== undefined) return alt;
  const script = SCRIPT_CHARSETS.get(charset);
  if (script !== undefined)
    return roman ? script.roman : entry.family === 'modern' ? script.modern : script.other;
  return roman ? 'Cambria' : 'Calibri';
}

/**
 * §17.8.3 — the face whose missing-glyph box Word draws every character of a
 * font name in: a name it has no font of, whose entry is of the symbol
 * character set and names no symbol font Word has for its alternative. Word
 * reads such text in the symbol encoding and finds none of it in a text face,
 * so each character, a space too, is the box of the alternative where Word has
 * a font of it and of Arial otherwise, as wide as that face's box (0.75 em of
 * Arial's, 1 em of Georgia's), whatever the entry's family. Only a character
 * the symbol encoding can hold is read so (see `inWindowsCodePage`); any
 * other is looked for elsewhere, as for a font without it. A list marker set
 * in such a name is not read so at all: Word draws it in the face itself.
 *
 * @param name  The family name, as the document writes it.
 * @param table The document's font table, by lower-cased name.
 * @param own   Whether the document has a face of its own for a name.
 * @returns The face, or `undefined` where Word draws the name otherwise.
 */
export function wordBoxFace(
  name: string,
  table: ReadonlyMap<string, WordFontEntry>,
  own: (name: string) => boolean,
): string | undefined {
  const unknown = unknownName(name, table, own);
  if (unknown?.entry === undefined || unknown.charset !== SYMBOL_CHARSET) return undefined;
  const { alt } = unknown;
  if (alt === undefined) return BOX_FACE;
  return SYMBOL_FACES.has(alt.toLowerCase()) ? undefined : alt;
}

/**
 * §17.8.3 — the character Word draws `cp` as where its slot names a symbol
 * font Word has, as text in that font's glyphs: a code of the font's own
 * encoding (0x20 to 0xFF, or U+F020 to U+F0FF) is its glyph at that byte. In
 * Symbol, and in any symbol font standing in for a font Word lacks (the entry's
 * alternative), every other character Windows' code pages hold is read as its
 * byte there too ({@link windowsCodePageByte}): `α` is ⟨, the glyph at byte E1
 * of code page 1253, and `Ą` ¥, at byte A5 of 1250; U+FFFD, which no code
 * page holds, Symbol reads as byte FD, its brace's middle (our probe wsym3,
 * 16.12). Wingdings, Wingdings 2 and
 * 3 and Webdings named by the document itself read no further than Latin-1,
 * and Word looks for every other character elsewhere, as for a font without
 * it; so do Monotype Sorts and Zapf Dingbats (see {@link READ_BY_BYTE}). Measured in Word for Mac's PDFs of our probes: the document's language
 * plays no part, nor whether the font table has an entry for the font, of the
 * symbol character set or another.
 *
 * @param cp          The character as the document writes it.
 * @param face        The family its slot names, as Word sets it.
 * @param substituted Whether `face` stands in for a font Word lacks.
 * @returns The character its glyph stands for, or `undefined` where Word does
 *          not read `cp` so, or the glyph has no counterpart we know: then the
 *          character is drawn as written (where the face has no glyph at the
 *          byte, as Symbol at 80 for `€` or Wingdings 2 at FA for `ú`, Word
 *          draws the face's missing glyph: the character is read as the face's
 *          own code there, U+F080, which the layout draws so (see
 *          {@link wordSymbolBox})).
 */
export function wordSymbolChar(cp: number, face: string, substituted: boolean): string | undefined {
  const key = face.trim().toLowerCase();
  if (!SYMBOL_FACES.has(key) && !READ_BY_BYTE.has(key)) return undefined;
  let byte: number | undefined;
  if ((cp >= 0x20 && cp < 0x7f) || (cp >= 0xa0 && cp <= 0xff)) byte = cp;
  else if (cp >= 0xf020 && cp <= 0xf0ff) byte = NO_OWN_CODES.has(key) ? undefined : cp - 0xf000;
  else if (key === 'symbol' || substituted)
    byte = cp === 0xfffd && key === 'symbol' ? 0xfd : windowsCodePageByte(cp);
  if (byte === undefined) return undefined;
  const own = String.fromCharCode(0xf000 + byte);
  // The face has no glyph at the byte: its own code, which the layout draws
  // as the face's missing glyph (see `wordSymbolBox`).
  if (SYMBOL_FACES.has(key) && symbolFaceLacks(key, byte))
    return own.codePointAt(0) === cp ? undefined : own;
  const drawn = fromSymbolFont(own, key);
  const code = drawn.codePointAt(0) ?? 0;
  return code === cp || (code >= 0xf000 && code <= 0xf0ff) ? undefined : drawn;
}

/**
 * §17.8.3 — whether Word draws `cp` as a face's missing glyph where its slot
 * names `face`, a blank in Word's PDF as wide as that glyph (see
 * {@link wordMissingGlyphEm}):
 *
 * - in a symbol face Word has (Symbol, Wingdings, Wingdings 2 and 3,
 *   Webdings), a code of its own (U+F020 to U+F0FF) at a byte it has no glyph
 *   at (`symbolFaceLacks`), and U+FFFD, which Word draws as the face's own
 *   missing glyph, looking for it nowhere else (but for one typed in Symbol,
 *   which Word reads as byte FD before, see {@link wordSymbolChar}; the one a
 *   `w:sym` is read as stays). Word reads `€`, `–`, `’` and
 *   the other characters of code page 1252's upper rows into Symbol's empty
 *   bytes (see {@link wordSymbolChar}), and a `w:sym` a face cannot draw is
 *   read as U+FFFD (`symbolFontChar`);
 * - in any other face, a symbol face's code (U+F020 to U+F0FF), which Word
 *   draws as that face's missing glyph, in text and in a `w:sym` alike, and
 *   does not look for in a symbol font: a bullet U+F0B7 pasted into Arial
 *   text is Arial's missing glyph. The layout asks only where the face it
 *   sets the slot in has no glyph there;
 * - in any other face, U+FFFD, which Word draws in the face alone: its own
 *   glyph where it has one ({@link WORD_REPLACEMENT_FACES}), else its missing
 *   glyph, and never in another face (Arial's is a blank 0.75 em wide, where
 *   Ream's stand-in has a visible one). For a face Word does not have, the
 *   layout asks the face in hand.
 *
 * Monotype Sorts and Zapf Dingbats, read byte by byte, are neither. Measured
 * in Word for Mac's PDFs of our probes (symbox1, wsym1 to wsym3, 16.12).
 *
 * @param cp   The character as the layout has it.
 * @param face The family its slot names, as Word sets it.
 * @returns `true` where Word draws the face's missing glyph.
 */
export function wordSymbolBox(cp: number, face: string | undefined): boolean {
  const key = face?.trim().toLowerCase();
  if (key === undefined || key === '' || READ_BY_BYTE.has(key)) return false;
  const own = cp >= 0xf020 && cp <= 0xf0ff;
  if (!SYMBOL_FACES.has(key)) return own || (cp === 0xfffd && !WORD_REPLACEMENT_FACES.has(key));
  return cp === 0xfffd || (own && symbolFaceLacks(key, cp - 0xf000));
}

/**
 * The faces Word has whose own glyph for U+FFFD Word draws (see
 * {@link wordSymbolBox}), lower-cased: those its cmap maps, as Word for Mac's
 * PDF of our probe symline1 draws them, each at its own width (16.12). Every
 * other face of Word's draws its missing glyph there.
 */
const WORD_REPLACEMENT_FACES: ReadonlySet<string> = new Set([
  'verdana',
  'tahoma',
  'lucida grande',
  'menlo',
  'arial unicode ms',
  'malgun gothic',
  'apple symbols',
]);

/**
 * Whether a character opens or closes an isolate: LRI, RLI, FSI or PDI
 * (U+2066–2069).
 *
 * @param cp The code point.
 */
export function isIsolateMark(cp: number): boolean {
  return cp >= 0x2066 && cp <= 0x2069;
}

/**
 * The faces Word has whose own glyphs for the isolates' characters (see
 * {@link isIsolateMark}) Word draws, lower-cased: those whose cmap maps them,
 * of the faces Word for Mac ships and the system's, Times New Roman and Tahoma,
 * each an em wide in every style. Every other face of Word's draws its missing
 * glyph there, as for U+FFFD (see {@link wordTextMissingGlyphEm}).
 */
const WORD_ISOLATE_FACES: ReadonlySet<string> = new Set(['times new roman', 'tahoma']);

/**
 * Whether Word draws an isolate's character (see {@link isIsolateMark}) in a
 * face with the face's own glyph, an em wide, and reads it back as itself:
 * in Times New Roman and Tahoma, regular, bold and italic, 12.0 pt at 12 pt,
 * where Ream's stand-in Tinos has none. Word does not know the character as
 * an isolate (see `wordReadsIsolate`), and every other face it has draws its
 * missing glyph there, read back as U+FFFD, at the width it draws that glyph
 * at for any character the face lacks (Arial 9.0 pt at 12 pt, Calibri 6.1,
 * Courier New 7.2, Georgia and Verdana 12.0, Cambria 7.9, Helvetica 7.6 and
 * 8.7 bold), where Arimo draws them as blanks 0.8 em wide (our probes iso1
 * and emb1, 21.12).
 *
 * @param face The family its slot names, as Word sets it.
 */
export function wordDrawsIsolate(face: string | undefined): boolean {
  return face !== undefined && WORD_ISOLATE_FACES.has(face.trim().toLowerCase());
}

/**
 * The width of a text face's missing glyph as Word draws it, in ems, regular
 * and bold, where Ream's stand-in's is another: one value of the face, read
 * from the faces Word sets (Cambria's 1348 of 2048 units, Georgia's an em),
 * not a glyph's. Measured in Word for Mac's PDFs of our probes wsym3 and
 * symline1 on the regular of each (Arial 9.0 pt at 12 pt, Calibri 6.08,
 * Times New Roman 9.33, Courier New 7.2, Georgia 12.0, Cambria 7.9, Aptos
 * 5.65, Helvetica 7.61, Segoe UI Symbol 7.75; 16.12), and of iso1 on the
 * regular, bold and italic of each, Verdana's an em (21.12).
 */
const WORD_MISSING_GLYPH_EM: ReadonlyMap<string, readonly [number, number]> = new Map([
  ['arial', [1536 / 2048, 1536 / 2048]],
  ['calibri', [1038 / 2048, 1038 / 2048]],
  ['times new roman', [1593 / 2048, 1593 / 2048]],
  ['courier new', [1229 / 2048, 1229 / 2048]],
  ['georgia', [1, 1]],
  ['verdana', [1, 1]],
  ['cambria', [1348 / 2048, 1348 / 2048]],
  ['aptos', [965 / 2048, 965 / 2048]],
  ['helvetica', [1298 / 2048, 1479 / 2048]],
  ['segoe ui symbol', [1322 / 2048, 1322 / 2048]],
]);

/**
 * The width of a text face's missing glyph as Word draws it (see
 * {@link wordSymbolBox}), in ems.
 *
 * @param face The family.
 * @param bold Whether the run is bold.
 * @returns The width, or `undefined` for a face whose missing glyph is its
 *          stand-in's own.
 */
export function wordTextMissingGlyphEm(face: string, bold: boolean): number | undefined {
  return WORD_MISSING_GLYPH_EM.get(face.trim().toLowerCase())?.[bold ? 1 : 0];
}

/** SymbolMT's missing-glyph box, in ems: 1229 of 2048 units. */
export const SYMBOL_BOX_EM = 1229 / 2048;

/**
 * The width of a symbol face's missing glyph, in ems, as Word draws it (see
 * {@link wordSymbolBox}): SymbolMT's 1229 of 2048 units, and half an em in
 * Wingdings, Wingdings 2 and 3 and Webdings (6 pt at 12 pt, our probes wsym2
 * and wsym3, 16.12).
 *
 * @param face The family.
 * @returns The width, or `undefined` for any other face, whose missing glyph
 *          is its stand-in's own (Arimo's is Arial's 0.75 em).
 */
export function wordMissingGlyphEm(face: string): number | undefined {
  const key = face.trim().toLowerCase();
  if (key === 'symbol') return SYMBOL_BOX_EM;
  return SYMBOL_FACES.has(key) ? 0.5 : undefined;
}

/**
 * {@link wordSubstituteFont} bound to one document: its font table, and the
 * faces it has of its own (embedded in it, or answered by a font provider by
 * name).
 *
 * @param table The document's font table; `undefined` for a document that
 *              keeps none (its fonts are then not substituted at all).
 * @param own   Whether the document has a face of its own for a name, asked
 *              with the name in lower case.
 * @returns The substitute, or `undefined` where there is no font table.
 */
export function wordFontSubstitute(
  table: ReadonlyMap<string, WordFontEntry> | undefined,
  own?: (name: string) => boolean,
): ((name: string) => string | undefined) | undefined {
  if (table === undefined) return undefined;
  const has = (name: string): boolean => own?.(name.trim().toLowerCase()) === true;
  const memo = new Map<string, string | undefined>();
  return (name) => {
    if (memo.has(name)) return memo.get(name);
    const face = wordSubstituteFont(name, table, has);
    memo.set(name, face);
    return face;
  };
}

/**
 * {@link wordBoxFace} bound to one document, as {@link wordFontSubstitute} is.
 *
 * @param table The document's font table; `undefined` for a document that
 *              keeps none.
 * @param own   Whether the document has a face of its own for a name, asked
 *              with the name in lower case.
 * @returns The face of boxes for a name, or `undefined` where there is no
 *          font table.
 */
export function wordBoxFaces(
  table: ReadonlyMap<string, WordFontEntry> | undefined,
  own?: (name: string) => boolean,
): ((name: string) => string | undefined) | undefined {
  if (table === undefined) return undefined;
  const has = (name: string): boolean => own?.(name.trim().toLowerCase()) === true;
  const memo = new Map<string, string | undefined>();
  return (name) => {
    if (memo.has(name)) return memo.get(name);
    const face = wordBoxFace(name, table, has);
    memo.set(name, face);
    return face;
  };
}
