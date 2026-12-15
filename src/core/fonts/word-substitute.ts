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
//   own (`WORD_READINGS`): `Arial Bold`, `Georgia Bold` and `Calibri Light
//   Italic` the family's upright face (the style is the run's to set), `Futura
//   Bold` Century Gothic, `PT Sans Bold` Arial, `Courier` Courier New. Most of
//   the face names it lists are no reading at all: `Georgia Italic`, `Calibri
//   Italic`, `Garamond Bold` and `Avenir Next Regular` were Cambria, as 95 of
//   the 130 Bold names of a family it has were;
// - a face's name with Bold, Italic or Regular after one of Office's cloud
//   fonts is that font's upright face (`Open Sans Bold`, `Segoe UI Bold` and
//   `Noto Sans Bold` drew at their upright widths), and after one of the names
//   Word aliases, the alias (`Adobe Garamond Pro Bold` is Garamond);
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
// - and a few names are Word's own fonts: Tms Rmn, CG Times, New York and
//   Thorndale Times New Roman; Helv and Albany Arial; MS Sans Serif Microsoft
//   Sans Serif; Myriad Pro Segoe UI; Adobe Garamond Pro Garamond.
// Every other name is one Word lacks, whatever face Ream's substitute tables
// would have drawn it in: Liberation Mono, Carlito, Caladea, Arimo, Tinos,
// Cousine, DejaVu Serif, Linux Libertine G, OpenSymbol, Frutiger and Minion Pro
// were all set as the unknown names were.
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
// - else, with no entry, Cambria;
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
  WORD_READINGS,
} from '@/core/fonts/word-mac-fonts';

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

/** The face whose missing-glyph box Word draws a symbol entry in with no alternative it has. */
const BOX_FACE = 'Arial';

/** A face word Word reads past after a cloud font's name, taking its upright face. */
const STYLE_SUFFIX = / (?:bold italic|bold|italic|regular)$/;

/** Whether a lower-cased name is a family Word has, by any list of them. */
function isWordFamily(key: string): boolean {
  return WORD_MAC_FAMILIES.has(key) || MAC_SYSTEM_FAMILIES.has(key) || OFFICE_CLOUD_FONTS.has(key);
}

/** Whether Word has a font of a lower-cased name: a family, or a face found by its own name. */
function hasExactly(key: string): boolean {
  return isWordFamily(key) || WORD_MAC_FACES.has(key);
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
 * module): its measured reading of a name it lists, a cloud font's upright
 * face for a face's name, one of Word's aliases, the family before a hyphen,
 * or a family a name opens with.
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
  const style = STYLE_SUFFIX.exec(key);
  if (style !== null) {
    const base = key.slice(0, style.index);
    if (OFFICE_CLOUD_FONTS.has(base)) return name.slice(0, style.index);
    const aliased = WORD_ALIASES.get(base);
    if (aliased !== undefined) return aliased;
  }
  const hyphen = key.indexOf('-');
  if (hyphen > 0 && isWordFamily(key.slice(0, hyphen))) return name.slice(0, hyphen);
  // Longer only: `Segoe` alone is one of Word's aliases.
  for (const [prefix, face] of WORD_FAMILY_PREFIXES)
    if (key.length > prefix.length && key.startsWith(prefix)) return face;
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
 * its own (Word's, embedded, or a font provider's) or is not written in Latin
 * letters; else its font table entry, read as far as Word reads it.
 */
function unknownName(
  name: string,
  table: ReadonlyMap<string, WordFontEntry>,
  own: (name: string) => boolean,
): UnknownName | undefined {
  const trimmed = name.trim();
  // A name in another script (ＭＳ 明朝, 宋体) names an East Asian face, which
  // Word finds by that name and picks by its script; only names in Latin
  // letters were probed.
  if (trimmed === '' || !/^[\x20-\x7e]+$/.test(trimmed) || own(trimmed)) return undefined;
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
 * Cambria for roman and Calibri for any other where the set is Latin; Cambria
 * where the table has no entry for it.
 *
 * @param name  The family name, as the document writes it.
 * @param table The document's font table, by lower-cased name.
 * @param own   Whether the document has a face of its own for a name, embedded
 *              or answered by a font provider (asked with the name as written).
 * @returns The face to set the name in, or `undefined` where the name has a
 *          face of its own, is not written in Latin letters, or is a symbol
 *          font Word draws as boxes (see {@link wordBoxFace}).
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
  if (entry === undefined) return 'Cambria';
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
 * the symbol encoding can hold is read so (see {@link inWindowsCodePage}); any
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
 * The characters above ASCII that have a byte in one of Windows' single-byte
 * code pages Word converts text with: 874 (Thai) and 1250 to 1257, not 1258.
 * As `[first, last]` pairs.
 */
// prettier-ignore
const WINDOWS_CODE_PAGE_RANGES: ReadonlyArray<number> = [
  0x00a0, 0x0107, 0x010c, 0x0113, 0x0116, 0x011b, 0x011e, 0x011f, 0x0122, 0x0123, 0x012a, 0x012b,
  0x012e, 0x0131, 0x0136, 0x0137, 0x0139, 0x013e, 0x0141, 0x0148, 0x014c, 0x014d, 0x0150, 0x015b,
  0x015e, 0x0165, 0x016a, 0x016b, 0x016e, 0x0173, 0x0178, 0x017e, 0x0192, 0x0192, 0x02c6, 0x02c7,
  0x02d8, 0x02d9, 0x02db, 0x02dd, 0x0384, 0x0386, 0x0388, 0x038a, 0x038c, 0x038c, 0x038e, 0x03a1,
  0x03a3, 0x03ce, 0x0401, 0x040c, 0x040e, 0x044f, 0x0451, 0x045c, 0x045e, 0x045f, 0x0490, 0x0491,
  0x05b0, 0x05b9, 0x05bb, 0x05c3, 0x05d0, 0x05ea, 0x05f0, 0x05f4, 0x060c, 0x060c, 0x061b, 0x061b,
  0x061f, 0x061f, 0x0621, 0x063a, 0x0640, 0x0652, 0x0679, 0x0679, 0x067e, 0x067e, 0x0686, 0x0686,
  0x0688, 0x0688, 0x0691, 0x0691, 0x0698, 0x0698, 0x06a9, 0x06a9, 0x06af, 0x06af, 0x06ba, 0x06ba,
  0x06be, 0x06be, 0x06c1, 0x06c1, 0x06d2, 0x06d2, 0x0e01, 0x0e3a, 0x0e3f, 0x0e5b, 0x200c, 0x200f,
  0x2013, 0x2015, 0x2018, 0x201a, 0x201c, 0x201e, 0x2020, 0x2022, 0x2026, 0x2026, 0x2030, 0x2030,
  0x2039, 0x203a, 0x20aa, 0x20aa, 0x20ac, 0x20ac, 0x2116, 0x2116, 0x2122, 0x2122,
];

/**
 * Whether Word reads `cp` into the symbol encoding of a font of the symbol
 * character set: whether it has a byte in a Windows code page, ASCII and those
 * of {@link WINDOWS_CODE_PAGE_RANGES}. Measured in Word for Mac's PDFs of our
 * probes, in such a font it has no face of: Latin, Latin-1, Greek, Cyrillic,
 * Hebrew, Arabic, Thai, `đ`, `№`, `€`, `‰`, `™` and the no-break space are
 * boxes; `ơ` and `ư` (code page 1258 alone), `ŵ`, `ǎ`, `≤`, `←`, `■`, `─`, `∀`,
 * `①`, `☐`, `✓`, Han, Kana, Hangul, the full-width forms, Armenian, Georgian,
 * Devanagari and emoji are drawn by the faces Word looks to for a character a
 * font lacks.
 *
 * @param cp A code point.
 * @returns Whether Word draws it in the symbol encoding.
 */
export function inWindowsCodePage(cp: number): boolean {
  if (cp < 0x80) return cp >= 0x20;
  for (let i = 0; i < WINDOWS_CODE_PAGE_RANGES.length; i += 2) {
    if (cp < WINDOWS_CODE_PAGE_RANGES[i]!) return false;
    if (cp <= WINDOWS_CODE_PAGE_RANGES[i + 1]!) return true;
  }
  return false;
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
