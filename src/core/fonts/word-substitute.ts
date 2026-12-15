// ECMA-376 Part 1 §17.8.3 — the face Word for Mac sets a font name in that it
// does not have, which a document's font table (`word/fontTable.xml`) decides.
//
// Measured in Word for Mac 16 on our own probes (`.git/wip-unk-font/word`), by
// where ten letters at 20pt put the word after them ("abcdefghij" and
// "WWWWWiiiii", two strings no two faces of the probe set alike):
// - a name Word lacks with no entry in the font table is set in Cambria;
// - an entry's `w:altName` names the face, when Word has that face — an
//   alternative it lacks too, or one written as a list (`Georgia,Arial`), is
//   passed over, and an alternative's own entry is not read;
// - else, for an entry of a Latin, Greek, Cyrillic, Turkish, Baltic, central
//   European, Mac or OEM character set (or none stated), `w:family` roman sets
//   Cambria and every other family — swiss, modern, script, decorative, auto,
//   or none written — Calibri;
// - `w:panose1` and `w:pitch` play no part: a swiss entry carrying Arial's
//   PANOSE, Times New Roman's or Impact's is Calibri alike, a roman one with
//   Arial's or Georgia's is Cambria, a fixed pitch changes neither;
// - an entry of an East Asian, Hebrew, Arabic, Thai, Vietnamese or symbol
//   character set is set in a face of that script (Yu Gothic for Shift-JIS,
//   Malgun Gothic for Hangul, Microsoft YaHei or SimSun for GB2312, Arial or
//   Times New Roman for Hebrew…), which is not modelled: such a name is left
//   as it is.
// Before any of that Word reads a few names as its own fonts: Tms Rmn, CG
// Times, New York and Thorndale are Times New Roman to it, Helv and Albany
// Arial — a font-table entry beside them does not change that.
//
// Which names it lacks is the part Ream cannot know: the author's Word may have
// had any font at all. What Word for Mac itself has is known, and it is a lot:
// the families its own font list names (Office's faces and the system's), and
// Office's cloud fonts, which it downloads when a document asks for one and
// which no file of Word's lists (Algerian, Castellar, Sylfaen and Aptos Display
// were drawn in faces of their own on the probe). Ream sets a name as one Word
// lacks only when Ream has no face for it either — not embedded, not answered
// by a font provider, unknown to the substitute tables — and neither Word's own
// list nor the cloud fonts the probe drew name it. Any other cloud font Ream
// does not know is then set as one Word lacks.

import { knowsFamily } from '@/core/fonts/remote-fonts';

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
 * The families Word for Mac has, by every Latin name its own font list gives
 * them (`Microsoft Word.app/Contents/Resources/fontsInfo.plist`: Office's
 * bundled faces and the system's), lower-cased.
 */
const WORD_MAC_FAMILIES: ReadonlySet<string> = new Set(
  `
abadi mt condensed extra bold
abadi mt condensed light
academy engraved let
al bayan
al nile
al tarikh
american typewriter
andale mono
angsana new
apple braille
apple chancery
apple color emoji
apple sd gothic neo
apple symbols
applegothic
applemyungjo
aptos
aptos narrow
arial
arial black
arial hebrew
arial hebrew scholar
arial narrow
arial rounded mt bold
arial unicode ms
avenir
avenir next
avenir next condensed
ayuthaya
baghdad
bangla mn
bangla sangam mn
baskerville
baskerville old face
batang
batangche
bauhaus 93
beirut
bell mt
bernard mt condensed
big caslon
bodoni 72
bodoni 72 oldstyle
bodoni 72 smallcaps
bodoni ornaments
book antiqua
bookman old style
bookshelf symbol 7
bradley hand
braggadocio
britannic bold
brush script mt
calibri
calisto mt
cambria
cambria math
candara
century
century gothic
century schoolbook
chalkboard
chalkboard se
chalkduster
charter
cochin
colonna mt
comic sans ms
consolas
constantia
cooper black
copperplate
copperplate gothic bold
corbel
cordia new
cordiaupc
corsiva hebrew
courier new
curlz mt
damascus
david
decotype naskh
dengxian
desdemona
devanagari mt
devanagari sangam mn
didot
din alternate
din condensed
diwan kufi
diwan thuluth
dotum
dotumche
dubai
edwardian script itc
engravers mt
euphemia ucas
eurostile
fangsong
farah
farisi
footlight mt light
franklin gothic book
franklin gothic demi
franklin gothic demi cond
franklin gothic heavy
franklin gothic medium
franklin gothic medium cond
futura
gabriola
galvji
garamond
gautami
gb18030 bitmap
geeza pro
geneva
georgia
gill sans
gill sans mt
gill sans mt condensed
gill sans mt ext condensed bold
gill sans ultra bold
gloucester mt extra condensed
goudy old style
grantha sangam mn
gujarati mt
gujarati sangam mn
gulim
gulimche
gungsuh
gungsuhche
gurmukhi mn
gurmukhi mt
gurmukhi sangam mn
haettenschweiler
harrington
heiti sc
heiti tc
helvetica
helvetica neue
herculanum
hggothice
hgmarugothicmpro
hgminchoe
hgpgothice
hgpminchoe
hgpsoeikakugothicub
hgsgothice
hgsminchoe
hgsoeikakugothicub
hgssoeikakugothicub
hiragino maru gothic pron
hiragino mincho pron
hiragino sans
hiragino sans gb
hoefler text
impact
imprint mt shadow
inaimathi
itf devanagari
itf devanagari marathi
kailasa
kaiti
kannada mn
kannada sangam mn
kartika
kefa iii
khmer mn
khmer sangam mn
kino mt
kohinoor bangla
kohinoor devanagari
kohinoor gujarati
kohinoor telugu
kokonor
krungthep
kufistandardgk
lao mn
lao sangam mn
latha
lucida blackletter
lucida bright
lucida calligraphy
lucida console
lucida fax
lucida grande
lucida handwriting
lucida sans
lucida sans typewriter
lucida sans unicode
luminari
malayalam mn
malayalam sangam mn
malgun gothic
mangal
marker felt
marlett
matura mt script capitals
meiryo
meiryo ui
menlo
microsoft himalaya
microsoft jhenghei
microsoft new tai lue
microsoft sans serif
microsoft tai le
microsoft yahei
microsoft yahei ui
microsoft yi baiti
mingliu
mingliu-extb
mingliu_hkscs
mingliu_hkscs-extb
mishafi
mishafi gold
mistral
modern no. 20
monaco
mongolian baiti
monotype corsiva
monotype sorts
ms gothic
ms mincho
ms pgothic
ms pmincho
ms reference sans serif
ms reference specialty
ms ui gothic
mshtakan
mt extra
mukta mahee
muna
myanmar mn
myanmar sangam mn
myanmar text
nadeem
new peninim mt
news gothic mt
noteworthy
noto nastaliq urdu
noto sans batak
noto sans kannada
noto sans myanmar
noto sans nko
noto sans oriya
noto sans syriac
noto sans tagalog
noto serif myanmar
nsimsun
nyala
onyx
optima
oriya mn
oriya sangam mn
palatino
palatino linotype
papyrus
party let
perpetua
perpetua titling mt
phosphate
pingfang hk
pingfang mo
pingfang sc
pingfang tc
plantagenet cherokee
pmingliu
pmingliu-extb
pt mono
pt sans
pt sans caption
pt sans narrow
pt serif
pt serif caption
raanana
rockwell
rockwell condensed
rockwell extra bold
sana
sathu
savoye let
segoe print
segoe script
segoe ui historic
segoe ui symbol
shree devanagari 714
signpainter
silom
simhei
simsun
simsun-extb
sinhala mn
sinhala sangam mn
skia
snell roundhand
songti sc
songti tc
stencil
sthupo
stix two math
stix two text
stliti
stsong
stxingkai
stxinwei
stzhongsong
sukhumvit set
symbol
tahoma
tamil mn
tamil sangam mn
telugu mn
telugu sangam mn
th sarabunpsk
thonburi
times new roman
trattatello
trebuchet ms
tunga
tw cen mt
tw cen mt condensed
tw cen mt condensed extra bold
verdana
waseem
webdings
wide latin
wingdings
wingdings 2
wingdings 3
yu gothic
yu gothic ui
yu mincho
zapf dingbats
zapfino
`
    .trim()
    .split('\n'),
);

/**
 * Office cloud fonts Word for Mac drew in a face of their own on the probe,
 * which its own font list does not name, lower-cased. Office has hundreds more
 * that no file of Word's lists.
 */
const WORD_CLOUD_FAMILIES: ReadonlySet<string> = new Set([
  'agency fb',
  'algerian',
  'aptos display',
  'castellar',
  'gisha',
  'sylfaen',
]);

/** Names Word sets in a face of its own before reading the font table, lower-cased, by that face. */
const WORD_ALIASES: ReadonlyMap<string, string> = new Map([
  ['tms rmn', 'Times New Roman'],
  ['cg times', 'Times New Roman'],
  ['new york', 'Times New Roman'],
  ['thorndale', 'Times New Roman'],
  ['thorndale amt', 'Times New Roman'],
  ['helv', 'Arial'],
  ['albany', 'Arial'],
  ['albany amt', 'Arial'],
  ['segoe', 'Segoe UI'],
  ['system', 'Calibri'],
]);

/** The character sets whose entries Word substitutes by family alone (§17.8.3.2). */
const LATIN_CHARSETS: ReadonlySet<string> = new Set([
  '00', // ANSI
  '01', // DEFAULT
  '4D', // MAC
  'A1', // GREEK
  'A2', // TURKISH
  'BA', // BALTIC
  'CC', // RUSSIAN
  'EE', // EASTEUROPE
  'FF', // OEM
]);

/**
 * Whether Ream counts a font as one Word for Mac has: one of Word's own
 * families or of the cloud fonts it was seen to draw, or a name Ream's
 * substitute tables know (an open twin or a face of the same class stands in
 * for it).
 *
 * @param name The family name, as a document writes it.
 * @returns `true` where the name is not to be set as a font Word lacks.
 */
export function wordHasFont(name: string): boolean {
  const key = name.trim().toLowerCase();
  return WORD_MAC_FAMILIES.has(key) || WORD_CLOUD_FAMILIES.has(key) || knowsFamily(name);
}

/**
 * §17.8.3 — the face Word sets a font name in, where it has no font by that
 * name: its own alias for the name, else the font table entry's alternative
 * name where Word has that face, else by the entry's family, Cambria for roman
 * and Calibri for any other; Cambria where the table has no entry for it.
 *
 * @param name  The family name, as the document writes it.
 * @param table The document's font table, by lower-cased name.
 * @param has   Whether there is a face for a name: the document's own, one a
 *              font provider answered, one Word has ({@link wordHasFont}).
 * @returns The face to set the name in, or `undefined` where the name has a
 *          face, is not written in Latin letters, or names a font of a
 *          character set whose substitute is not modelled.
 */
export function wordSubstituteFont(
  name: string,
  table: ReadonlyMap<string, WordFontEntry>,
  has: (name: string) => boolean,
): string | undefined {
  const trimmed = name.trim();
  // A name in another script (ＭＳ 明朝, 宋体) names an East Asian face, which
  // Word finds by that name and picks by its script; only names in Latin
  // letters were probed.
  if (trimmed === '' || !/^[\x20-\x7e]+$/.test(trimmed) || has(trimmed)) return undefined;
  const key = trimmed.toLowerCase();
  const alias = WORD_ALIASES.get(key);
  if (alias !== undefined) return alias;
  const entry = table.get(key);
  if (entry === undefined) return 'Cambria';
  const alt = entry.altName?.trim();
  if (alt !== undefined && alt !== '' && !/[,;]/.test(alt) && has(alt)) return alt;
  if (!LATIN_CHARSETS.has(entry.charset ?? '00')) return undefined;
  return entry.family === 'roman' ? 'Cambria' : 'Calibri';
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
  const has = (name: string): boolean =>
    own?.(name.trim().toLowerCase()) === true || wordHasFont(name);
  const memo = new Map<string, string | undefined>();
  return (name) => {
    if (memo.has(name)) return memo.get(name);
    const face = wordSubstituteFont(name, table, has);
    memo.set(name, face);
    return face;
  };
}
