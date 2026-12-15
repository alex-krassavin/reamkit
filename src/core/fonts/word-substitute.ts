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
//   Unicode MS and MS Gothic were, for Shift-JIS), and in the face Word pairs
//   with a Latin one otherwise — a roman entry in Hiragino Mincho ProN, Batang,
//   SimSun or PMingLiU, any other in Yu Gothic, Dotum or Microsoft JhengHei
//   (for GB2312 in a face the probe did not identify, and a modern one in a
//   half-width face it could not tell apart, neither modelled). LibreOffice's
//   "Liberation Serif" with Times New Roman for its alternative and a
//   Shift-JIS character set is so Hiragino Mincho ProN, not Times;
// - an entry of the symbol character set is drawn as boxes of one width, the
//   face's glyphs not found, which is not modelled: such a name is left;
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

/**
 * The East Asian character sets (§17.8.3.2), by the face Word sets an entry of
 * one in: with no alternative it has, roman and otherwise; with one (a Latin
 * face), roman and otherwise. `undefined` where the face was not identified.
 */
const EAST_ASIAN_CHARSETS: ReadonlyMap<
  string,
  {
    readonly roman: string;
    readonly other: string;
    readonly pairedRoman: string;
    readonly pairedOther: string | undefined;
  }
> = new Map([
  [
    '80', // SHIFTJIS
    {
      roman: 'Yu Gothic',
      other: 'Yu Gothic',
      pairedRoman: 'Hiragino Mincho ProN',
      pairedOther: 'Yu Gothic',
    },
  ],
  [
    '81', // HANGUL
    { roman: 'Batang', other: 'Malgun Gothic', pairedRoman: 'Batang', pairedOther: 'Dotum' },
  ],
  [
    '86', // GB2312
    { roman: 'SimSun', other: 'Microsoft YaHei', pairedRoman: 'SimSun', pairedOther: undefined },
  ],
  [
    '88', // CHINESEBIG5
    {
      roman: 'PMingLiU',
      other: 'Microsoft JhengHei',
      pairedRoman: 'PMingLiU',
      pairedOther: 'Microsoft JhengHei',
    },
  ],
]);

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

/**
 * §17.8.3 — the face Word sets a font name in, where it has no font of that
 * name: by an entry of an East Asian character set, a face of its script; else
 * the face Word reads the name as; else the font table entry's alternative
 * name where Word has a font of it; else by the entry's character set and
 * family — Cambria for roman and Calibri for any other where the set is Latin;
 * Cambria where the table has no entry for it.
 *
 * @param name  The family name, as the document writes it.
 * @param table The document's font table, by lower-cased name.
 * @param own   Whether the document has a face of its own for a name, embedded
 *              or answered by a font provider (asked with the name as written).
 * @returns The face to set the name in, or `undefined` where the name has a
 *          face of its own, is not written in Latin letters, or its entry's
 *          substitute is not modelled (a symbol font's, or a face the probe did
 *          not identify).
 */
export function wordSubstituteFont(
  name: string,
  table: ReadonlyMap<string, WordFontEntry>,
  own: (name: string) => boolean,
): string | undefined {
  const trimmed = name.trim();
  // A name in another script (ＭＳ 明朝, 宋体) names an East Asian face, which
  // Word finds by that name and picks by its script; only names in Latin
  // letters were probed.
  if (trimmed === '' || !/^[\x20-\x7e]+$/.test(trimmed) || own(trimmed)) return undefined;
  const key = trimmed.toLowerCase();
  if (hasExactly(key)) return undefined;
  const entry = table.get(key);
  const charset = entry?.charset ?? '00';
  const roman = entry?.family === 'roman';
  const rawAlt = entry?.altName?.trim();
  const alt =
    rawAlt !== undefined &&
    rawAlt !== '' &&
    !/[,;]/.test(rawAlt) &&
    (own(rawAlt) || hasExactly(rawAlt.toLowerCase()))
      ? rawAlt
      : undefined;
  if (entry !== undefined) {
    if (charset === SYMBOL_CHARSET) return undefined;
    const eastAsian = EAST_ASIAN_CHARSETS.get(charset);
    if (eastAsian !== undefined) {
      if (alt === undefined) return roman ? eastAsian.roman : eastAsian.other;
      if (EAST_ASIAN_FACES.has(alt.toLowerCase())) return alt;
      if (roman) return eastAsian.pairedRoman;
      return entry.family === 'modern' ? undefined : eastAsian.pairedOther;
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
