// Remote font provider — downloads open-licensed fonts so the converters can
// "just work" without the caller supplying font bytes.
//
// Word/Excel documents reference fonts by name (Calibri, Arial, Times…), most
// of which are proprietary and can't be bundled. We map each referenced family
// to an open substitute hosted on a CDN and fetch the raw TrueType file at
// runtime. Source: @expo-google-fonts packages served as static .ttf via
// jsDelivr (full character sets — Latin, Cyrillic, Greek — in a single file,
// parseable directly by our TTF parser).
//
// Two tiers, mirroring LibreOffice's substitution:
//   • Metric-compatible twins — open fonts engineered to reproduce a specific
//     proprietary font's advance widths 1:1, so text breaks into lines at the
//     same points and visual parity is much closer:
//       Calibri → Carlito   Cambria → Caladea
//       Arial   → Arimo     Times New Roman → Tinos   Courier New → Cousine
//     (the Croscore + Carlito/Caladea set LibreOffice bundles for this purpose)
//       Georgia → Gelasio   Comic Sans MS → Comic Relief
//   • Class fallback — for families without a known twin, a reasonable style
//     match (serif → Tinos, mono → Cousine, else → Arimo). Widths are only
//     approximate here; the twins above are width-exact.
//
// fetch() is used (universal in Node 18+, browsers, and edge runtimes); a
// custom implementation can be injected for tests / offline use.

import type { FontBytesByVariant, FontVariant } from '@/core/font';

const CDN_BASE = 'https://cdn.jsdelivr.net/npm/@expo-google-fonts';

const VARIANT_SUFFIX: Record<FontVariant, string> = {
  regular: '400Regular',
  bold: '700Bold',
  italic: '400Regular_Italic',
  boldItalic: '700Bold_Italic',
};

/**
 * A curated open substitute family (the Croscore + Carlito/Caladea set, like
 * LibreOffice, and the twins of Georgia and Comic Sans MS), or the family a twin
 * borrows the letters it lacks from (see {@link companionOf}).
 */
export type FamilyKey =
  | 'arimo'
  | 'tinos'
  | 'cousine'
  | 'carlito'
  | 'caladea'
  | 'gelasio'
  | 'comicrelief'
  | 'notoserif';

/**
 * A WRITING SYSTEM the curated families cannot draw at all. They are Latin
 * (Greek, Cyrillic and Hebrew ride along, everything else is a notdef box),
 * and 2145 characters of the corpus fall outside them: Han, Kana, Hangul,
 * Arabic, the geometric symbols a form's checkbox is made of. The scripts of
 * India are outside them too, and a line of Hindi, Tamil or Bengali came out
 * as a row of boxes.
 *
 * These are fetched only when a document actually holds such a character, and
 * only in the regular weight: Noto Sans SC is ten megabytes, and a bold run in
 * it is better stroked (see `SyntheticFace`) than downloaded four times over.
 */
export type ScriptKey =
  | 'jp'
  | 'kr'
  | 'sc'
  | 'arabic'
  | 'hebrew'
  | 'thai'
  | 'devanagari'
  | 'bengali'
  | 'gurmukhi'
  | 'gujarati'
  | 'oriya'
  | 'tamil'
  | 'telugu'
  | 'kannada'
  | 'malayalam'
  | 'symbols1'
  | 'symbols2'
  | 'math'
  | 'emoji';

/** Either kind of substitute — a Latin family or a per-script face. */
export type SubstituteKey = FamilyKey | ScriptKey;

interface ScriptFamily {
  readonly pkg: string;
  readonly file: string;
}

const SCRIPTS: Record<ScriptKey, ScriptFamily> = {
  jp: { pkg: 'noto-sans-jp', file: 'NotoSansJP' },
  kr: { pkg: 'noto-sans-kr', file: 'NotoSansKR' },
  sc: { pkg: 'noto-sans-sc', file: 'NotoSansSC' },
  arabic: { pkg: 'noto-sans-arabic', file: 'NotoSansArabic' },
  hebrew: { pkg: 'noto-sans-hebrew', file: 'NotoSansHebrew' },
  thai: { pkg: 'noto-sans-thai', file: 'NotoSansThai' },
  // One face per script of India, 59 to 217 KB each. Their letters are drawn
  // from these, but not yet SHAPED: a vowel sign that stands before its
  // consonant is set after it, and two consonants joined by a virama keep the
  // virama instead of forming a conjunct.
  devanagari: { pkg: 'noto-sans-devanagari', file: 'NotoSansDevanagari' },
  bengali: { pkg: 'noto-sans-bengali', file: 'NotoSansBengali' },
  gurmukhi: { pkg: 'noto-sans-gurmukhi', file: 'NotoSansGurmukhi' },
  gujarati: { pkg: 'noto-sans-gujarati', file: 'NotoSansGujarati' },
  oriya: { pkg: 'noto-sans-oriya', file: 'NotoSansOriya' },
  tamil: { pkg: 'noto-sans-tamil', file: 'NotoSansTamil' },
  telugu: { pkg: 'noto-sans-telugu', file: 'NotoSansTelugu' },
  kannada: { pkg: 'noto-sans-kannada', file: 'NotoSansKannada' },
  malayalam: { pkg: 'noto-sans-malayalam', file: 'NotoSansMalayalam' },
  // The symbol repertory did not fit in one file, and Noto ships two that
  // barely overlap: of the dingbats U+2700–27BF, 145 are in the second face and
  // 35 — the crosses U+271D–2721 among them — only in the first, and the
  // circled numbers U+2460–24FF are the first face's alone. So a document that
  // holds one symbol is given BOTH (see `scriptsInFlow`): whichever is tried
  // first, the other answers for what it lacks.
  symbols1: { pkg: 'noto-sans-symbols', file: 'NotoSansSymbols' },
  symbols2: { pkg: 'noto-sans-symbols-2', file: 'NotoSansSymbols2' },
  // The mathematical operators, brackets and alphabets the Latin faces lack
  // (∈ ∀ ⟨ ⟩, 𝑥): Word draws them in Cambria Math, a face of the same kind.
  math: { pkg: 'noto-sans-math', file: 'NotoSansMath' },
  // The emoji no face above draws (😀 🎉 🧡, the skin tones, the letters of a
  // flag), in black and white: Noto Emoji's regular cut, fetched only for a
  // document that holds one (see `isEmojiGap`) and tried after every other
  // face. Wired against @expo-google-fonts/noto-emoji 0.4.8, whose
  // NotoEmoji_400Regular.ttf is 886,572 bytes, sha256 24aaa2a20c9c06ff…
  // (jsDelivr's listing), OFL-1.1 (the package's LICENSE_FONT). A sequence
  // whose parts fall to different faces — 👍, Noto Sans Symbols 2's, and its
  // skin tone — is drawn part by part.
  emoji: { pkg: 'noto-emoji', file: 'NotoEmoji' },
};

/** Whether a substitute key names a writing system rather than a Latin family. */
export function isScriptKey(key: SubstituteKey): key is ScriptKey {
  return key in SCRIPTS;
}

/**
 * Fetch the ONE face a writing system is drawn with.
 *
 * @param script The writing system.
 * @param fetchImpl Injectable `fetch` (defaults to the global one).
 * @returns The regular face, or `undefined` when the download fails.
 */
export async function fetchScriptFont(
  script: ScriptKey,
  fetchImpl: FetchLike = globalThis.fetch.bind(globalThis),
): Promise<FontBytesByVariant | undefined> {
  const family = SCRIPTS[script];
  const url = `${CDN_BASE}/${family.pkg}/400Regular/${family.file}_400Regular.ttf`;
  const bytes = await fetchTtf(url, fetchImpl, false);
  return bytes ? { regular: bytes } : undefined;
}

interface CuratedFamily {
  readonly pkg: string; // @expo-google-fonts package name
  readonly file: string; // capitalised file prefix
  // Newer @expo-google-fonts packages nest each variant in its own folder
  // (`/400Regular/Carlito_400Regular.ttf`) rather than flat at the package root.
  readonly nested?: boolean;
  /** The family has no italic: none is asked for, and its uprights are slanted. */
  readonly uprightOnly?: boolean;
}

const FAMILIES: Record<FamilyKey, CuratedFamily> = {
  arimo: { pkg: 'arimo', file: 'Arimo' },
  tinos: { pkg: 'tinos', file: 'Tinos' },
  cousine: { pkg: 'cousine', file: 'Cousine' },
  carlito: { pkg: 'carlito', file: 'Carlito', nested: true },
  caladea: { pkg: 'caladea', file: 'Caladea' },
  gelasio: { pkg: 'gelasio', file: 'Gelasio', nested: true },
  comicrelief: { pkg: 'comic-relief', file: 'ComicRelief', nested: true, uprightOnly: true },
  notoserif: { pkg: 'noto-serif', file: 'NotoSerif', nested: true },
};

/**
 * Whether a name is a curated substitute's own key (`'tinos'`, `'notoserif'`)
 * rather than a family a document names — the spelling {@link fetchFontSet}
 * takes as it stands.
 *
 * @param name The name to test.
 * @returns `true` for one of the {@link FamilyKey}s.
 */
export function isFamilyKey(name: string | undefined): name is FamilyKey {
  return name !== undefined && Object.hasOwn(FAMILIES, name);
}

/**
 * The letters a metric twin does not draw, and the family it borrows them
 * from — squeezed, per writing system and face, to the width of the face the
 * twin stands in for.
 */
export interface Companion {
  /** The family that draws them. */
  readonly family: FamilyKey;
  /**
   * The blocks it is borrowed for (inclusive ranges), each with the factor
   * its advances are multiplied by in each face.
   */
  readonly ranges: ReadonlyArray<readonly [number, number, Readonly<Record<FontVariant, number>>]>;
}

// Caladea, Cambria's twin, is a Latin face: its cmap stops at U+017F and a few
// more (fc-query, 2026-11-06), with no Greek and no Cyrillic, so every Russian,
// Kazakh, Uzbek or Greek letter of a Cambria run fell to whichever family was
// loaded first — Arimo, a grotesque, beside the roman Latin around it.
//
// Noto Serif is the roman that comes closest to Cambria's Cyrillic. Against
// Cambria 6.90 (Microsoft Office for Mac), letter by letter over the Russian
// and the 52 Turkic letters, Tinos is off by 8.0 % on average and Arimo by
// 8.6 %; Noto Serif by 11.6 %, but almost all of it is one factor — it is 12 %
// wider throughout — and with that taken out it is off by 4.2 % (3.5 % bold,
// 4.6 % italic, 5.0 % bold italic). The factors are the width of Cambria's
// letters over Noto Serif's, measured on running Russian and Turkic text
// (Cyrillic) and Greek text, so that a line holds about as much as Word's.
//
// Each factor is kept to a tenth of a percent; the PDF writer sets horizontal
// scaling (`Tz`) to a thousandth of one, so it draws what was measured.
const CAMBRIA_CYRILLIC: Readonly<Record<FontVariant, number>> = {
  regular: 0.894,
  bold: 0.918,
  italic: 0.9,
  boldItalic: 0.915,
};
const CAMBRIA_GREEK: Readonly<Record<FontVariant, number>> = {
  regular: 0.932,
  bold: 0.953,
  italic: 0.909,
  boldItalic: 0.938,
};

// Gelasio, Georgia's twin, has every Latin letter, figure and sign of Georgia at Georgia's
// width in all four cuts, but no Cyrillic, and of Greek only the letters used as signs.
// Noto Serif is the nearest here too: with the one factor of each cut taken out its Russian
// and Turkic letters are 1.8 to 3.1 % off Georgia's, letter by letter, and Tinos' 3.4 to
// 5.3 %. Measured as Cambria's were, on 165 000 letters of a Russian contract, a line of
// each Turkic language and a paragraph of Greek.
const GEORGIA_CYRILLIC: Readonly<Record<FontVariant, number>> = {
  regular: 0.918,
  bold: 1.024,
  italic: 0.969,
  boldItalic: 1.055,
};
const GEORGIA_GREEK: Readonly<Record<FontVariant, number>> = {
  regular: 0.951,
  bold: 1.011,
  italic: 0.95,
  boldItalic: 1.012,
};

const COMPANIONS: Partial<Record<FamilyKey, Companion>> = {
  caladea: {
    family: 'notoserif',
    ranges: [
      [0x0370, 0x03ff, CAMBRIA_GREEK],
      [0x0400, 0x052f, CAMBRIA_CYRILLIC],
      [0x1f00, 0x1fff, CAMBRIA_GREEK],
    ],
  },
  gelasio: {
    family: 'notoserif',
    ranges: [
      [0x0370, 0x03ff, GEORGIA_GREEK],
      [0x0400, 0x052f, GEORGIA_CYRILLIC],
      [0x1f00, 0x1fff, GEORGIA_GREEK],
    ],
  },
};

/**
 * The family a substitute borrows the letters it lacks from, if it borrows any.
 *
 * @param key The substitute.
 * @returns Its companion, or `undefined`.
 */
export function companionOf(key: string): Companion | undefined {
  return Object.hasOwn(COMPANIONS, key) ? COMPANIONS[key as FamilyKey] : undefined;
}

/**
 * How much a companion squeezes a character it draws in a face.
 *
 * @param companion The companion.
 * @param cp        The code point.
 * @param variant   The face it is drawn in.
 * @returns The factor, or `undefined` when the companion is not borrowed for it.
 */
export function companionScale(
  companion: Companion,
  cp: number,
  variant: FontVariant,
): number | undefined {
  for (const [lo, hi, scale] of companion.ranges) if (cp >= lo && cp <= hi) return scale[variant];
  return undefined;
}

// The Hebrew of Times New Roman and Arial, which Word draws in the face the
// run names, at that face's widths (Word for Mac's own `DFonts`): its drawn
// lines in our probe shy6 stand within 0.02 pt of those faces' advances, where
// Tinos and Arimo, whose Latin is metric-compatible, set their Hebrew 13 % and
// 8 % wider (17.12). Each cut is the width of Word's face over the twin's,
// summed over running Hebrew (the strings of the system's and Word's Hebrew
// localisations, 559 715 letters; each half of it within 0.2 % of the whole,
// `.git/wip-wsym/ratio-he.mts`), kept to a tenth of a
// percent. Arial's italics draw the upright Hebrew, as Arimo's do;
// Courier New's Hebrew is Cousine's, 1229 of 2048 units a letter.
const HEBREW_BLOCKS: ReadonlyArray<readonly [number, number]> = [
  [0x0590, 0x05ff],
  [0xfb1d, 0xfb4f],
];
const hebrewAt = (
  scale: Readonly<Record<FontVariant, number>>,
): ReadonlyArray<readonly [number, number, Readonly<Record<FontVariant, number>>]> =>
  HEBREW_BLOCKS.map(([lo, hi]) => [lo, hi, scale] as const);
const SCRIPT_WIDTH_SCALES: ReadonlyMap<
  string,
  ReadonlyArray<readonly [number, number, Readonly<Record<FontVariant, number>>]>
> = new Map([
  ['times new roman', hebrewAt({ regular: 0.883, bold: 0.939, italic: 0.851, boldItalic: 0.923 })],
  ['arial', hebrewAt({ regular: 0.918, bold: 0.895, italic: 0.918, boldItalic: 0.895 })],
]);

/**
 * How much a face's metric twin is squeezed in one writing system, where its
 * letters are not as wide as the face's: the Hebrew of Times New Roman, which
 * Tinos draws 13 % wider.
 *
 * @param name    The family the run names for the character (its slot's).
 * @param cp      The code point.
 * @param variant The cut the twin draws it in.
 * @returns The factor, or `undefined` when the twin draws it at the face's width.
 */
export function scriptWidthScale(
  name: string | undefined,
  cp: number,
  variant: FontVariant,
): number | undefined {
  const ranges =
    name === undefined ? undefined : SCRIPT_WIDTH_SCALES.get(name.trim().toLowerCase());
  if (!ranges) return undefined;
  for (const [lo, hi, scale] of ranges) if (cp >= lo && cp <= hi) return scale[variant];
  return undefined;
}

// The Arabic of Arial, Times New Roman and Courier New, which Word draws in
// the face the run names, joined, at that face's own widths: each line of our
// probe arw1 stands within 0.07 pt of those faces' shaped advances (Word for
// Mac's `DFonts` and the system's Courier New, 20.12). Their metric twins have
// no Arabic, so it is drawn in Noto Sans Arabic, whose one cut runs a fifth
// wider than Arial's letters and narrower than Courier New's. Each cut is the
// face's width over Noto's, each word shaped by our own shaper in both and
// summed over running Arabic (the strings of the system's and Word's Arabic
// localisations, 632 249 letters; each half within 0.4 % of the whole,
// `.git/wip-wsym/ratio-ar.mts`). Times New Roman draws Arial's Arabic letters,
// and Word draws an italic run's Arabic in the upright face: the italic cuts
// have none.
const ARABIC_BLOCKS: ReadonlyArray<readonly [number, number]> = [
  [0x0600, 0x06ff],
  [0x0750, 0x077f],
  [0x08a0, 0x08ff],
  [0xfb50, 0xfdff],
  [0xfe70, 0xfeff],
];
const ARIAL_ARABIC = { regular: 0.79, bold: 0.807, italic: 0.79, boldItalic: 0.807 } as const;
const SCRIPT_FACE_WIDTH_SCALES: ReadonlyMap<
  string,
  Readonly<Record<FontVariant, number>>
> = new Map([
  ['arial', ARIAL_ARABIC],
  ['times new roman', ARIAL_ARABIC],
  ['courier new', { regular: 1.283, bold: 1.283, italic: 1.283, boldItalic: 1.283 }],
]);

/**
 * How much the face a writing system is drawn in is squeezed or stretched to
 * the width of the face the run names, where Word draws that system in the
 * named face and its metric twin has none: the Arabic of Arial, which Noto
 * Sans Arabic draws a fifth wider.
 *
 * @param name    The family the run names for the character (its slot's).
 * @param cp      The code point.
 * @param variant The cut the run is drawn in.
 * @returns The factor, or `undefined` when the named face has no such letters
 *   or the character is not one of them.
 */
export function scriptFaceWidthScale(
  name: string | undefined,
  cp: number,
  variant: FontVariant,
): number | undefined {
  const scale =
    name === undefined ? undefined : SCRIPT_FACE_WIDTH_SCALES.get(name.trim().toLowerCase());
  if (!scale) return undefined;
  for (const [lo, hi] of ARABIC_BLOCKS) if (cp >= lo && cp <= hi) return scale[variant];
  return undefined;
}

// Metric-compatible twins: an open font engineered to reproduce the named
// proprietary font's advance widths 1:1. Matched before the class fallback so
// e.g. Cambria resolves to its exact twin Caladea, not the generic serif Tinos.
const EXACT: Record<string, FamilyKey> = {
  calibri: 'carlito',
  // A theme's HEADING font in 240 of the corpus's documents. It is Calibri's
  // own light weight, so Carlito is its twin too — read as an unknown name it
  // went to the generic sans and set every heading in Arial's widths.
  'calibri light': 'carlito',
  cambria: 'caladea',
  georgia: 'gelasio',
  'comic sans ms': 'comicrelief',
  'comic sans': 'comicrelief',
  arial: 'arimo',
  helvetica: 'arimo',
  'liberation sans': 'arimo',
  'times new roman': 'tinos',
  times: 'tinos',
  'liberation serif': 'tinos',
  'courier new': 'cousine',
  courier: 'cousine',
  'liberation mono': 'cousine',
  // The faces themselves, where a document names them: LibreOffice writes the
  // name of the one it has into what it saves.
  arimo: 'arimo',
  tinos: 'tinos',
  cousine: 'cousine',
  carlito: 'carlito',
  caladea: 'caladea',
  gelasio: 'gelasio',
  'comic relief': 'comicrelief',
  comicrelief: 'comicrelief',
  'noto serif': 'notoserif',
  notoserif: 'notoserif',
};

// Class fallback for families without an exact twin — a style match only
// (widths approximate). Anything not serif/mono falls through to sans (Arimo).
const SERIF = new Set([
  'garamond',
  'book antiqua',
  'palatino',
  'pt serif',
  'constantia',
  'perpetua',
  'minion pro',
  'serif',
  // The Hebrew faces of Windows whose letters have serifs, and whose Latin is
  // Times New Roman's: David's Hebrew is 4 % narrower than Tinos' and 13 % than
  // Arimo's. (Miriam, Gisha, Rod, Aharoni and Levenim MT have none.)
  'david',
  'frankruehl',
  'narkisim',
]);

// Sans families whose name also starts a mono or serif cut's, matched whole.
const SANS = new Set([
  'roboto',
  'noto sans',
  'notosans',
  'dejavu sans',
  'dejavusans',
  'lucida sans',
  'lucidasans',
  'ubuntu',
  'lato',
  'inter',
  'din',
  'sans',
  'sans serif',
]);

const MONO = new Set([
  // The word a family is named for its fixed pitch by, standing last:
  // `Roboto Mono`, `IBM Plex Mono`, `Arial Monospaced`.
  'mono',
  'monospaced',
  'consolas',
  'monaco',
  'menlo',
  'lucida console',
  'dejavu sans mono',
  'monospace',
]);

// How the East Asian faces Word has set their Latin letters, where not as a
// sans in proportion (the Gothic, Hei and Dotum faces, which the sans default
// already is): the Mincho, Myeongjo, Ming and Song faces of Japanese, Korean
// and Chinese in a serif, and the faces that set every letter half an em wide,
// each named as Word, its PostScript name or its own script writes it. Ream has
// no face of these scripts in a serif — Han, Kana and Hangul stay on the Noto
// Sans faces — but their Latin set in the sans default put a roman document's
// text in a grotesque: LibreOffice writes Liberation Serif with a Shift-JIS
// character set, which Word sets in Hiragino Mincho ProN.
//
// Measured in the PDF Word for Mac saves of a probe setting one Latin line in
// each face, which embeds each face by its PostScript name. Hiragino Mincho, Yu
// Mincho, MS PMincho, HGPMinchoE, HGSMinchoE, Batang, PMingLiU, Songti, STSong,
// STZhongsong, STKaiti, STFangsong and AppleMyungjo set it proportionally in a
// roman, some as wide as Arial and some as Times New Roman, so in Tinos. MS
// Mincho, HGMinchoE, BatangChe, GungsuhChe, MingLiU, SimSun, NSimSun and
// FangSong set every letter half an em wide in a serif (29 at 20 pt in 294.98
// pt), and MS Gothic, HGGothicE, HGSoeiKakugothicUB, UD Digi Kyokasho N-R,
// GulimChe, DotumChe, SimHei and KaiTi (whose Latin is SimHei's) in a sans:
// all in Cousine squeezed to half an em, the one fixed-pitch face Ream has.
//
// A name matches a key whole or followed by more words: `Yu Mincho Demibold`,
// `MingLiU_HKSCS`, `HiraMinProN-W3`. A trailing `Pro` is already read off as a
// face word, so `Hiragino Mincho` covers Pro and ProN alike.
const EAST_ASIAN_LATIN: ReadonlyMap<string, 'proportional' | 'half-width'> = new Map([
  ['hiragino mincho', 'proportional'],
  ['hiraminpron', 'proportional'],
  ['hiraminpro', 'proportional'],
  ['ヒラギノ明朝', 'proportional'],
  ['yu mincho', 'proportional'],
  ['yumincho', 'proportional'],
  ['游明朝', 'proportional'],
  ['ms pmincho', 'proportional'],
  ['ｍｓ ｐ明朝', 'proportional'],
  ['hgpminchoe', 'proportional'],
  ['hgsminchoe', 'proportional'],
  ['batang', 'proportional'],
  ['바탕', 'proportional'],
  ['pmingliu', 'proportional'],
  ['新細明體', 'proportional'],
  ['songti sc', 'proportional'],
  ['songti tc', 'proportional'],
  ['stsongti sc', 'proportional'],
  ['stsongti tc', 'proportional'],
  ['stsong', 'proportional'],
  ['stzhongsong', 'proportional'],
  ['stkaiti', 'proportional'],
  ['stfangsong', 'proportional'],
  ['applemyungjo', 'proportional'],
  ['ms mincho', 'half-width'],
  ['ｍｓ 明朝', 'half-width'],
  ['hgminchoe', 'half-width'],
  ['batangche', 'half-width'],
  ['바탕체', 'half-width'],
  ['gungsuhche', 'half-width'],
  ['궁서체', 'half-width'],
  ['mingliu', 'half-width'],
  ['細明體', 'half-width'],
  ['simsun', 'half-width'],
  ['宋体', 'half-width'],
  ['nsimsun', 'half-width'],
  ['新宋体', 'half-width'],
  ['fangsong', 'half-width'],
  ['fangsong gb2312', 'half-width'],
  ['仿宋', 'half-width'],
  ['仿宋 gb2312', 'half-width'],
  ['ms gothic', 'half-width'],
  ['ｍｓ ゴシック', 'half-width'],
  ['hggothice', 'half-width'],
  ['hgsoeikakugothicub', 'half-width'],
  ['ud digi kyokasho n r', 'half-width'],
  ['uddigikyokashon r', 'half-width'],
  ['gulimche', 'half-width'],
  ['굴림체', 'half-width'],
  ['dotumche', 'half-width'],
  ['돋움체', 'half-width'],
  ['simhei', 'half-width'],
  ['黑体', 'half-width'],
  ['kaiti', 'half-width'],
  ['kaiti gb2312', 'half-width'],
  ['楷体', 'half-width'],
  ['楷体 gb2312', 'half-width'],
]);

// Keys a name matches whole only: Apple's Heiti SC is `黑体-简` and its Kaiti
// SC `楷体-简` or `Kaiti SC`, proportional faces that share SimHei's and KaiTi's
// first word.
const WHOLE_NAME_ONLY: ReadonlySet<string> = new Set([
  'fangsong',
  '仿宋',
  'simhei',
  '黑体',
  'kaiti',
  '楷体',
]);

/** Cousine's advance (1229 of 2048 units) squeezed to the half em of a half-width face. */
const HALF_WIDTH_SCALE = 1024 / 1229;

/** How an East Asian face sets its Latin, by a name's family words; `undefined` for any other name. */
function eastAsianLatinOf(words: ReadonlyArray<string>): 'proportional' | 'half-width' | undefined {
  const whole = words.join(' ');
  for (const [key, kind] of EAST_ASIAN_LATIN)
    if (whole === key || (!WHOLE_NAME_ONLY.has(key) && whole.startsWith(`${key} `))) return kind;
  return undefined;
}

// The families a PDF names, which are not the families a document names.
//
// A word processor asks for "Times New Roman"; a PDF carries the face it was
// SET in, and TeX and PostScript producers set pages in families whose names
// are a stem and a size: `LMRoman10-Regular`, `CMR7`, `NimbusRomNo9L-Regu`,
// `CMTT10`. None of them matches a name in the tables above, so every one of
// those pages — every paper, every preprint, every LaTeX document there is —
// came back set in a grotesque. The descriptor cannot help: TeX marks its
// faces `/Flags 4`, which is Symbolic and says nothing about the shape.
//
// These are the stems of the free families that carry the world's typesetting:
// Latin Modern and Computer Modern (Knuth's own, and the LaTeX default), the
// URW clones of the PostScript 35 (Nimbus, Palladio, Schoolbook, Bookman), and
// the serif names a producer writes in full. No stem here starts another, so
// the order they are tried in does not matter.
const STEMS: ReadonlyArray<readonly [string, FamilyKey]> = [
  // Computer Modern and Latin Modern: `R` roman, `BX` bold extended, `TI`
  // text italic, `SL` slanted, `CSC` small caps, `SS` sans, `TT` typewriter.
  ['latinmodernroman', 'tinos'],
  ['latinmodernmath', 'tinos'],
  ['latinmodernmono', 'cousine'],
  ['latinmodernsans', 'arimo'],
  ['lmroman', 'tinos'],
  ['lmmath', 'tinos'],
  ['lmmono', 'cousine'],
  ['lmsans', 'arimo'],
  ['cmbx', 'tinos'],
  ['cmcsc', 'tinos'],
  ['cmti', 'tinos'],
  ['cmsl', 'tinos'],
  ['cmmi', 'tinos'],
  ['cmsy', 'tinos'],
  ['cmss', 'arimo'],
  ['cmtt', 'cousine'],
  ['cmr', 'tinos'],
  // URW's clones of the PostScript 35, which every PostScript producer embeds.
  ['nimbusrom', 'tinos'],
  ['nimbussan', 'arimo'],
  ['nimbusmon', 'cousine'],
  ['urwpalladio', 'tinos'],
  ['urwbookman', 'tinos'],
  ['centuryschlbk', 'tinos'],
  ['centuryschoolbook', 'tinos'],
  ['newcenturyschlbk', 'tinos'],
  ['bookman', 'tinos'],
  ['palatino', 'tinos'],
  // Serif families a producer names in full.
  ['utopia', 'tinos'],
  ['charter', 'tinos'],
  ['baskerville', 'tinos'],
  ['caslon', 'tinos'],
  // `Minion Pro` loses its `Pro` as a face word, so the stem is the family's.
  ['minion', 'tinos'],
  ['stix', 'tinos'],
  ['stoneserif', 'tinos'],
  // The sans families a producer names, which a descriptor can mislabel:
  // bug898853.pdf flags its FrutigerLTStd-Light Serif, and read off the flag
  // "Canadian" came back in a roman. None of these starts a mono or serif
  // cut's name — Roboto Mono and DejaVu Sans Mono are why those two are
  // matched whole instead (see SANS).
  ['stonesans', 'arimo'],
  ['myriad', 'arimo'],
  ['arial', 'arimo'],
  ['helvetica', 'arimo'],
  ['frutiger', 'arimo'],
  ['univers', 'arimo'],
  ['futura', 'arimo'],
  ['gillsans', 'arimo'],
  ['optima', 'arimo'],
  ['avenir', 'arimo'],
  ['verdana', 'arimo'],
  ['tahoma', 'arimo'],
  ['trebuchet', 'arimo'],
  ['segoeui', 'arimo'],
  ['franklingothic', 'arimo'],
  ['newsgothic', 'arimo'],
  ['tradegothic', 'arimo'],
  ['centurygothic', 'arimo'],
  ['akzidenz', 'arimo'],
  ['eurostile', 'arimo'],
  ['avantgarde', 'arimo'],
  ['gotham', 'arimo'],
  ['proximanova', 'arimo'],
  ['opensans', 'arimo'],
  ['sourcesans', 'arimo'],
  ['ptsans', 'arimo'],
  ['firasans', 'arimo'],
  ['montserrat', 'arimo'],
  // Humanist sans faces as narrow as Calibri. Over the words of the corpus' decks Arimo is
  // 4 to 14 % wider than their cuts and Carlito within 3 % of each.
  ['candara', 'carlito'],
  ['corbel', 'carlito'],
  // PostScript's `ComicSansMS`.
  ['comicsans', 'comicrelief'],
  ['lucidagrande', 'arimo'],
  ['mssansserif', 'arimo'],
  ['microsoftsansserif', 'arimo'],
  ['dinpro', 'arimo'],
  ['dinnext', 'arimo'],
  // Typewriter faces whose name runs the fixed pitch into the family's:
  // `Monospace821BT`, `LucidaTypewriter`, `LucidaSans-Typewriter`.
  ['monospace', 'cousine'],
  ['lucidatypewriter', 'cousine'],
  ['lucidasanstypewriter', 'cousine'],
];

/** The family a name STARTS with, for the families named by stem and size. */
function familyFromStem(name: string): FamilyKey | undefined {
  for (const [stem, key] of STEMS) {
    if (!name.startsWith(stem)) continue;
    // A sans family's cut that names another class is that class's: Arial
    // Monospaced is a typewriter face and Fira Sans Slab a serif one.
    if (key === 'arimo') {
      const cut = name.slice(stem.length);
      if (/mono|typewriter/u.test(cut)) return 'cousine';
      if (/serif|slab/u.test(cut)) return 'tinos';
    }
    return key;
  }
  return undefined;
}

// The words a family name ends with to say which MEMBER of the family it is —
// a weight, a width or a slant. Each maps to what the substitute can do about
// it: take its bold cut, take its italic, squeeze it. `none` is a face no
// curated family ships (light, medium, thin), and the regular one is the honest
// answer there — which is what LibreOffice does with them too.
const WEIGHT_WORDS: ReadonlyMap<string, 'bold' | 'italic' | 'narrow' | 'none'> = new Map([
  ['black', 'bold'],
  ['heavy', 'bold'],
  ['bold', 'bold'],
  ['semibold', 'bold'],
  ['demibold', 'bold'],
  ['demi', 'bold'],
  ['italic', 'italic'],
  ['oblique', 'italic'],
  ['light', 'none'],
  ['thin', 'none'],
  ['medium', 'none'],
  ['regular', 'none'],
  ['book', 'none'],
  ['narrow', 'narrow'],
  ['condensed', 'narrow'],
  ['cond', 'narrow'],
  ['expanded', 'none'],
  ['extra', 'none'],
  ['ultra', 'none'],
  ['pro', 'none'],
]);

/** A family name, read: which substitute it maps to and what it says about the face. */
export interface FamilyStyle {
  readonly key: FamilyKey;
  /** The NAME asks for a heavy face (`Arial Black`, `DIN-Bold`). */
  readonly bold?: boolean;
  /** …or a slanted one (`Frutiger Oblique`). */
  readonly italic?: boolean;
  /**
   * …or a narrow one (`Arial Narrow`), as the fraction of the normal advance it
   * sets at. No curated family ships a condensed cut, so the substitute is
   * squeezed instead — Arial Narrow's own widths are 82 % of Arial's, which is
   * also what LibreOffice's Liberation Sans Narrow reproduces.
   */
  readonly widthScale?: number;
  /**
   * …or a face of its own width, wider or narrower than the substitute in each
   * of its four cuts, as the fraction of the substitute cut's advance it sets
   * at (see {@link OWN_WIDTH_SCALES}); a cut that is left out is as wide as the
   * substitute's, or nearly. Read before {@link widthScale}, by the cut the
   * substitute draws, and only where the substitute draws it (see
   * {@link isSubstituteFace}).
   */
  readonly widthScales?: WidthScales;
}

/** By the cut that draws: a face's widths, as a fraction of the substitute's. */
export type WidthScales = Readonly<Partial<Record<FontVariant, number>>>;

/** Arial Narrow's advance widths, as a fraction of Arial's. */
const NARROW_SCALE = 0.82;

/** The same fraction in every cut. */
const everyCut = (scale: number): WidthScales => ({
  regular: scale,
  bold: scale,
  italic: scale,
  boldItalic: scale,
});

// The Lucida faces, which no open face matches: Lucida Sans Unicode, Lucida
// Sans and Lucida Grande set a line of English 9.8 to 10 % wider than Arimo,
// their bolds and italics 8.5 to 9.3 % wider, so a table of contents in Lucida
// Sans Unicode ran short of Word's and its tab stopped at a hanging indent
// Word's text had passed (fdo69649.docx). Each cut is the width of the face
// Word draws that style in, over the Arimo cut Ream draws it with, summed over
// running English (`.git/wip-symtext/lucida2.mts`): Lucida Sans Unicode has one
// face, which Word draws every style in, so its bold is Arimo Bold squeezed to
// the regular's width; Lucida Grande's italics are its uprights slanted.
// Lucida Console and Lucida Sans Typewriter are fixed-pitch, every glyph 1234
// of 2048 units where Cousine's are 1229. Word for Mac's own files
// (`DFonts`) and the system's `LucidaGrande.ttc`.
//
// Consolas, fixed-pitch at 1126 of 2048 units in every cut where Cousine's
// are 1229, so a line of code ran 9 % longer than Word's (Word for Mac's
// `DFonts`: Consola, Consolab, Consolai, Consolaz).
//
// AppleMyungjo, whose Latin Word sets in the face itself, proportionally in a
// roman (see `EAST_ASIAN_LATIN`): 17 % wider than Tinos, its space 819 of 2048
// units where Tinos has 512, its figures 1309 where Tinos has 1024. Word has
// no bold of it and sets its italic as the upright slanted, so every cut is
// the face's own widths over the Tinos cut that draws it, summed over the
// prose of the guides (`.git/wip-myungjo/ratio2.mts`, 105 000 characters):
// Word for Mac's PDF of our probe set each cut of two English lines at those
// widths, and its bold 21 of 1025 units wider a glyph (16.12).
//
// AppleGothic and STSong, whose Latin Word sets in the face itself too, by the
// same measure (`.git/wip-latin-ea/ratio3.mts`, 92 675 characters):
// AppleGothic 4 % wider than Arimo, its figures wider still, and STSong 2 %
// wider than Tinos, its figures narrower. Word has no bold or italic of
// either: our probes agothic2 and stsong2 set the italic at the upright's
// width and the bold a fiftieth of an em wider a glyph (16.12).
//
// Verdana and those after it, for which no open face of their widths is
// carried: one number a cut, the width of 23 600 words of English prose in the
// face over their width in the cut that stands in for it. It leaves a word 3
// to 6 % off, where Verdana's were 12 and 16 % too narrow and Garamond's
// italic 26 % too wide; Word breaks its lines by the bare widths of the face
// (probe wid1, 24.12). A cut is left out where the number wins nothing: within
// a hundredth of one, or as in Tahoma's regular, whose widths differ letter by
// letter and not as a whole; and so are Trebuchet MS and Century Gothic's
// italic, better in English and worse in Russian. Franklin Gothic Book and
// Medium have no bold: theirs is the regular made heavier, and as wide.
const OWN_WIDTH_SCALES: ReadonlyMap<string, WidthScales> = new Map<string, WidthScales>([
  ['lucida sans unicode', { regular: 1.0997, bold: 1.0325, italic: 1.0997, boldItalic: 1.0325 }],
  ['lucida sans', { regular: 1.0979, bold: 1.0846, italic: 1.0923, boldItalic: 1.0857 }],
  ['lucida grande', { regular: 1.0997, bold: 1.0932, italic: 1.0997, boldItalic: 1.0932 }],
  ['lucida console', everyCut(1234 / 1229)],
  ['lucida sans typewriter', everyCut(1234 / 1229)],
  ['consolas', everyCut(1126 / 1229)],
  ['applemyungjo', { regular: 1.1711, bold: 1.1011, italic: 1.1658, boldItalic: 1.1383 }],
  ['applegothic', { regular: 1.0414, bold: 0.9692, italic: 1.0414, boldItalic: 0.9692 }],
  ['stsong', { regular: 1.018, bold: 0.9569, italic: 1.0132, boldItalic: 0.9894 }],
  ['verdana', { regular: 1.1529, bold: 1.1919, italic: 1.1527, boldItalic: 1.1918 }],
  ['tahoma', { bold: 1.0604 }],
  ['garamond', { regular: 0.9684, italic: 0.825, boldItalic: 0.9597 }],
  ['book antiqua', { regular: 1.1019, bold: 1.0638, boldItalic: 1.0768 }],
  ['palatino linotype', { regular: 1.1006, bold: 1.0637, boldItalic: 1.0768 }],
  ['century gothic', { regular: 1.0888 }],
  ['century schoolbook', { regular: 1.1553, bold: 1.2147, italic: 1.136, boldItalic: 1.2383 }],
  ['constantia', { regular: 1.0791, bold: 1.1021, italic: 1.047, boldItalic: 1.1267 }],
  ['gill sans mt', { regular: 0.924, bold: 0.9826, italic: 0.8543, boldItalic: 0.9242 }],
  ['franklin gothic book', { regular: 0.9492, bold: 0.8831, italic: 0.9535, boldItalic: 0.8871 }],
  ['franklin gothic medium', { regular: 0.9634, bold: 0.8963, italic: 0.962, boldItalic: 0.8949 }],
  ['rockwell', { regular: 1.0345, bold: 1.0267 }],
  ['perpetua', { regular: 0.9054, italic: 0.8011, boldItalic: 0.9471 }],
  ['news gothic mt', { regular: 1.0593 }],
  ['lucida bright', { regular: 1.1018, bold: 1.0636, italic: 1.0827, boldItalic: 1.0592 }],
  ['impact', { regular: 0.9098, bold: 0.8464, italic: 0.9098, boldItalic: 0.8464 }],
]);

/**
 * The widths a name has of its own ({@link OWN_WIDTH_SCALES}), read with only
 * the words for bold and italic taken off its end: `Franklin Gothic Medium` and
 * `Rockwell Extra Bold` are families beside `Franklin Gothic Book` and
 * `Rockwell`, and of other widths.
 */
function ownWidthsOf(name: string): WidthScales | undefined {
  const words = wordsOf(name);
  while (words.length > 1 && CUT_WORDS.has(words[words.length - 1]!)) words.pop();
  return OWN_WIDTH_SCALES.get(words.join(' '));
}
const CUT_WORDS: ReadonlySet<string> = new Set([
  'bold',
  'semibold',
  'demibold',
  'italic',
  'oblique',
  'regular',
]);

/**
 * Whether a face is one of a curated family, or the one its widths were drawn
 * to: what {@link FamilyStyle.widthScales} are measured against. A caller's own
 * font is not, and is drawn as wide as it is.
 *
 * @param postScriptName The face's PostScript name.
 * @param key            The family.
 */
export function isSubstituteFace(postScriptName: string, key: FamilyKey): boolean {
  const alike = { arimo: 'LiberationSans', tinos: 'LiberationSerif', cousine: 'LiberationMono' };
  const names = [FAMILIES[key].file, ...(key in alike ? [alike[key as keyof typeof alike]] : [])];
  const [family] = postScriptName.split('-');
  return names.includes(family!);
}

/**
 * Map a document-referenced font family to a curated open substitute: an exact
 * metric twin when one is known (e.g. Calibri → Carlito), otherwise a
 * serif/mono/sans style fallback.
 *
 * The name may also carry the FACE — `Times New Roman Bold` is the Times
 * family, and read whole it matches no twin at all and fell through to the
 * generic sans, which is how a Times heading came out in a grotesque.
 *
 * @param name The referenced family name (case-insensitive); empty ⇒ Arimo.
 * @returns The chosen family and what the name said about the face.
 */
export function resolveFamilyStyle(name: string | undefined): FamilyStyle {
  if (!name) return { key: 'arimo' };
  const { words, bold, italic, narrow } = readName(name);
  const halfWidth = eastAsianLatinOf(words) === 'half-width';
  const widthScales = ownWidthsOf(name);
  return {
    key: familyOfWords(words) ?? 'arimo',
    ...(bold ? { bold } : {}),
    ...(italic ? { italic } : {}),
    ...(halfWidth ? { widthScale: HALF_WIDTH_SCALE } : narrow ? { widthScale: NARROW_SCALE } : {}),
    ...(widthScales ? { widthScales } : {}),
  };
}

/**
 * Whether the tables KNOW a family name — so the substitute it maps to is the
 * name's own answer, and not the sans that every name nobody knows falls to.
 *
 * @param name The referenced family or face name.
 * @returns `true` where the name matched a twin, a class or a stem.
 */
export function knowsFamily(name: string | undefined): boolean {
  return name !== undefined && name !== '' && familyOfWords(readName(name).words) !== undefined;
}

/** The twins themselves, by their own names. */
const TWIN_NAMES: ReadonlySet<string> = new Set(Object.values(EXACT));

/** The families one factor brings to their own widths, letter for letter: the fixed-pitch ones. */
const EXACTLY_SCALED: ReadonlySet<string> = new Set([
  'consolas',
  'lucida console',
  'lucida sans typewriter',
]);

/**
 * Whether text named in a family is measured as in the face itself: a metric
 * twin stands in for it, or the name is the twin's own, or the stand-in is
 * squeezed to the face's widths letter for letter, as Arimo is to Arial
 * Narrow's.
 *
 * @param name The referenced family or face name.
 * @returns `false` for a name whose stand-in's letters are of other widths.
 */
export function hasMetricTwin(name: string): boolean {
  const { words, narrow } = readName(name);
  const whole = words.join(' ');
  if (narrow) return EXACT[whole] === 'arimo';
  return Object.hasOwn(EXACT, whole) || TWIN_NAMES.has(whole) || EXACTLY_SCALED.has(whole);
}

/** The words of a font name, in small letters. */
const wordsOf = (name: string): Array<string> =>
  name
    .trim()
    .toLowerCase()
    .split(/[\s\-_,]+/u)
    .filter((w) => w !== '');

/** A name's family words, with the face words that ended it taken off and read. */
function readName(name: string): {
  words: Array<string>;
  bold: boolean;
  italic: boolean;
  narrow: boolean;
} {
  // PostScript spells the face with a hyphen (`CenturySchoolbook-Bold`), and a
  // stray comma is how some producers separate it (`Arial,Bold`).
  const words = wordsOf(name);
  let bold = false;
  let italic = false;
  let narrow = false;
  // Strip the face words off the END — a family may be NAMED for one of them
  // (Book Antiqua), and only a trailing word is the face.
  while (words.length > 1) {
    const word = WEIGHT_WORDS.get(words[words.length - 1]!);
    if (word === undefined) break;
    if (word === 'bold') bold = true;
    if (word === 'italic') italic = true;
    if (word === 'narrow') narrow = true;
    words.pop();
  }
  return { words, bold, italic, narrow };
}

/** The substitute a family's words name, or `undefined` where no table knows them. */
function familyOfWords(words: ReadonlyArray<string>): FamilyKey | undefined {
  if (words.length === 0) return undefined;
  // Ahead of the tries: `MS Mincho`'s last word must not read it as something else.
  const eastAsian = eastAsianLatinOf(words);
  if (eastAsian !== undefined) return eastAsian === 'half-width' ? 'cousine' : 'tinos';
  // The whole name first, then the words a foundry prefix or a modifier may be
  // hiding the family behind: `Adobe Garamond Pro` is a Garamond.
  const whole = words.join(' ');
  const tries = [whole, words[words.length - 1]!, words[0]!];
  for (const n of tries) {
    const found =
      EXACT[n] ??
      (MONO.has(n) ? 'cousine' : SERIF.has(n) ? 'tinos' : undefined) ??
      // Whole only: `Roboto` is a sans and `Roboto Mono` is not.
      (n === whole && SANS.has(n) ? 'arimo' : undefined) ??
      familyFromStem(n.replace(/[^a-z]/gu, ''));
    if (found) return found;
  }
  return undefined;
}

/**
 * The curated substitute for a family name — {@link resolveFamilyStyle} without
 * the face it also carries.
 *
 * @param name The referenced family name (case-insensitive); empty ⇒ Arimo.
 * @returns The chosen {@link FamilyKey}.
 */
export function resolveFamilyKey(name: string | undefined): FamilyKey {
  return resolveFamilyStyle(name).key;
}

function fontUrl(family: CuratedFamily, variant: FontVariant): string {
  const suffix = VARIANT_SUFFIX[variant];
  const leaf = `${family.file}_${suffix}.ttf`;
  // Nested packages place each variant under its own suffix-named folder.
  return family.nested
    ? `${CDN_BASE}/${family.pkg}/${suffix}/${leaf}`
    : `${CDN_BASE}/${family.pkg}/${leaf}`;
}

/** A minimal `fetch`-like function (injectable for tests / offline use). */
export type FetchLike = (
  url: string,
) => Promise<{ ok: boolean; arrayBuffer: () => Promise<ArrayBuffer> }>;

// Cache by URL so repeated conversions (and the four variants of one family)
// don't re-download. Stores the in-flight promise to dedupe concurrent fetches.
const cache = new Map<string, Promise<Uint8Array | undefined>>();

async function fetchTtf(
  url: string,
  fetchImpl: FetchLike,
  required: boolean,
): Promise<Uint8Array | undefined> {
  let pending = cache.get(url);
  if (!pending) {
    pending = (async () => {
      const res = await fetchImpl(url);
      if (!res.ok) return undefined;
      const buf = await res.arrayBuffer();
      const bytes = new Uint8Array(buf);
      // Guard against CDN error pages masquerading as 200: a real sfnt starts
      // with 0x00010000 (TrueType) or 'OTTO'/'true'/'ttcf'.
      if (bytes.length < 4) return undefined;
      const sig = (bytes[0]! << 24) | (bytes[1]! << 16) | (bytes[2]! << 8) | bytes[3]!;
      const ok =
        sig === 0x00010000 || sig === 0x4f54544f || sig === 0x74727565 || sig === 0x74746366;
      return ok ? bytes : undefined;
    })();
    cache.set(url, pending);
  }
  let result: Uint8Array | undefined;
  try {
    result = await pending;
  } catch (cause) {
    // The request itself failed: offline, a failed DNS lookup, a dropped
    // connection. That says nothing about the font, only about the network at
    // that moment, yet cached it answered every later call with the same error
    // without asking again, for as long as the process ran. So it is forgotten,
    // unless a newer download already stands in its place, and a best-effort
    // face goes missing, as it does when the CDN answers with an error.
    if (cache.get(url) === pending) cache.delete(url);
    if (!required) return undefined;
    throw new Error(`Failed to download font from ${url}`, { cause });
  }
  if (!result && required) {
    cache.delete(url);
    throw new Error(`Failed to download font from ${url}`);
  }
  return result;
}

/** Options for {@link fetchFontSet}. */
export interface FetchFontSetOptions {
  /** Document font family name to substitute, or a curated {@link FamilyKey} directly. */
  readonly family?: string | FamilyKey;
  /** Injectable fetch (defaults to the global `fetch`); lets tests run offline. */
  readonly fetch?: FetchLike;
}

/**
 * Download a full variant set (regular required; bold/italic/bold-italic
 * best-effort) for the open family that best matches the requested name.
 *
 * @param options The family to substitute and an optional fetch override.
 * @returns The downloaded font bytes per variant.
 * @throws Error when the required regular face cannot be downloaded.
 */
export async function fetchFontSet(options: FetchFontSetOptions = {}): Promise<FontBytesByVariant> {
  const fetchImpl: FetchLike = options.fetch ?? ((url) => fetch(url));
  const key: FamilyKey = isFamilyKey(options.family)
    ? options.family
    : resolveFamilyKey(options.family);
  const family = FAMILIES[key];

  const regular = await fetchTtf(fontUrl(family, 'regular'), fetchImpl, true);
  const [bold, italic, boldItalic] = await Promise.all(
    (['bold', 'italic', 'boldItalic'] as const).map((variant) =>
      variant === 'bold' || family.uprightOnly !== true
        ? fetchTtf(fontUrl(family, variant), fetchImpl, false)
        : undefined,
    ),
  );

  return {
    regular: regular!,
    ...(bold ? { bold } : {}),
    ...(italic ? { italic } : {}),
    ...(boldItalic ? { boldItalic } : {}),
  };
}

/**
 * Whether a downloaded set has every face its family has.
 *
 * @param key   The family.
 * @param fonts Its faces, as {@link fetchFontSet} gave them.
 */
export function isWholeFontSet(key: FamilyKey, fonts: FontBytesByVariant): boolean {
  const { bold, italic, boldItalic } = fonts;
  if (bold === undefined) return false;
  return FAMILIES[key].uprightOnly === true || (italic !== undefined && boldItalic !== undefined);
}

/** Test / diagnostic helper: clear the in-memory font-download cache. */
export function clearFontCache(): void {
  cache.clear();
}
