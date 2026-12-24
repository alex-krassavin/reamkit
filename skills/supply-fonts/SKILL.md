---
name: supply-fonts
description: >
  Use when a reamkit (Ream) PDF or SVG conversion has to run without network
  access (offline, air-gapped, a serverless function without egress, a strict
  Content-Security-Policy), must use the organisation's own typefaces or the
  fonts installed on the user's machine, or comes out with empty boxes, the
  wrong typeface or a font loss in its report. Not needed for HTML, Markdown,
  DOCX or XLSX output, which use no fonts.
metadata:
  purpose: >
    Decide where the font bytes for Ream's PDF and SVG layout come from: the
    automatic CDN substitutes, a self-hosted mirror of them, the caller's own
    files, or the fonts installed on the user's machine, and diagnose missing
    glyphs and failed downloads from the loss report.
  type: core
  library: reamkit
  library_version: '1.40.1'
sources:
  - src/core/converter/ream.ts
  - src/core/converter/facade.ts
  - src/core/converter/project.ts
  - src/core/style-cascade/word-default-font.ts
  - src/core/fonts/word-substitute.ts
  - src/core/fonts/word-mac-fonts.ts
  - src/core/fonts/provider.ts
  - src/core/fonts/chain-faces.ts
  - src/core/fonts/remote-fonts.ts
  - src/layout/undrawn.ts
---

# Supply fonts for PDF and SVG output

Only `convert('pdf')` and `convert('svg')` lay out pages, and only they need
font bytes. HTML, Markdown, DOCX and XLSX never load a font; if the output can
be one of those, no font setup is needed.

## How Ream picks fonts by default

With none of `fonts`, `fontBytes` or `fontProviders` passed:

1. A font the document embeds (a `.docx` `w:embed` font, a deck's embedded
   font, a PDF's own font programs) is used for its own runs, by exact name.
2. Each family the document names gets an open metric-compatible substitute:
   Calibri → Carlito, Cambria → Caladea and Georgia → Gelasio (both with Noto
   Serif for their Cyrillic and Greek), Comic Sans MS → Comic Relief (no italic:
   its upright, slanted), Arial → Arimo, Times New Roman → Tinos, Courier New →
   Cousine. Any
   other family goes by class: serif → Tinos, monospace → Cousine, else Arimo.
   Corbel and Candara are set in Carlito, within 3 % of their widths.
   An East Asian Mincho, Myeongjo, Ming or Song face (Hiragino Mincho, Batang,
   PMingLiU) sets its Latin in Tinos, and one whose Latin is half-width
   (MS Mincho, SimSun, MingLiU, and the Gothics MS Gothic, SimHei, GulimChe)
   in Cousine squeezed to half an em; its Han, Kana and Hangul stay in the
   Noto Sans faces of step 3. Lucida Sans Unicode, Lucida Sans and Lucida
   Grande are set in Arimo widened to their own width (about a tenth, cut by
   cut), and Lucida Console and Lucida Sans Typewriter in Cousine widened to
   their 1234 of 2048 units, and Consolas in Cousine narrowed to its 1126, so
   their lines end where Word ends them. Verdana, Garamond, Impact and
   thirteen more take one factor a cut over Arimo or Tinos, a word staying 3 to
   6 % off; a font you supply is never scaled. AppleMyungjo's Latin is set in
   Tinos, wider by about a sixth, cut by cut; AppleGothic's in Arimo
   widened by 4 %, STSong's in Tinos by 2 %. Times New Roman's and Arial's
   Hebrew is set in Tinos and Arimo narrowed to those faces' widths, by about
   12 % and 8 %, cut by cut, in every profile. Their Arabic and Courier New's,
   which the twins lack, is set in Noto Sans Arabic at those faces' widths,
   about a fifth narrower for Times New Roman and Arial and a quarter wider for
   Courier New, cut by cut, an italic run's at the upright's. On a slide and in
   a sheet's shape the letters of a complex script are set in the face `a:cs`
   names, or the one the theme names for their script. A `.docx` or
   `.doc` run marked right to left or complex script (`w:rtl`, `w:cs`) is
   set bold, italic and at the size its `w:bCs`, `w:iCs` and `w:szCs` give,
   10 pt where nothing states one, in `'ream'` and `'word'`. Under
   `'libreoffice'` each character is set by its own script, as LibreOffice
   sets it, whatever its run states: a Latin letter in the ascii face
   (`w:hAnsi` unread) by `w:b`, `w:i` and `w:sz`, an East Asian one in the
   eastAsia face by the same, an Arabic, Hebrew or Thai one in the cs face by
   `w:bCs`, `w:iCs` and `w:szCs`, and a blank, a sign or a digit as the
   letter before it, or as the run's `w:hint`; and a paragraph is ordered
   by its own direction alone, no run's `w:rtl` read. Under `'word'` an
   italic one marked `w:rtl` is drawn in its upright faces, leaning, as Word
   draws it, and the European numbers of one marked `w:rtl` are drawn in its
   ascii face, unless its `w:lang w:bidi` is Hebrew or Yiddish. Under
   `'word'` a right-to-left paragraph's list number is set as a run marked
   right to left, at the line's start, and a bullet is bold and italic only
   as its level states; a left-to-right paragraph's number under a mark
   marked right to left is set left to right, bold and italic by `w:b` and
   `w:i`, at the `w:szCs` size. A number is set by the script its level's
   `w:numFmt` writes, whatever letters it shows: an Arabic or Hebrew
   level's digits and signs are regular at the `w:sz` size in a
   left-to-right paragraph, a Thai level's number is set by its
   complex-script properties whole, and in a right-to-left paragraph an
   Arabic or Thai level's digits are drawn in the ascii face and a Hebrew
   level's in the complex-script one, whatever the language.
   Text that names no font is set in Arimo. Under `layoutProfile: 'word'`, a
   Word document's text that names no font (no `w:rFonts` on the run, in its
   styles or in `w:docDefaults`) is Times New Roman, as Word sets it: Tinos is
   fetched for it, and a `fontProviders` chain is asked for Times New Roman.
   A document that writes no run defaults at all (no styles part, or no
   `w:rPrDefault` in it) is set as Word's own template sets it instead: in
   its theme's minor font, Aptos where it has no theme, at 12 pt.
   Arimo still draws what the run's face lacks, such as ₸. A
   default-ignorable character no face on hand draws (the U+FE0F of ❤️, a
   subdivision flag's tags, a word joiner) takes no room and is not drawn;
   the soft hyphen is not one of them. An emoji none of the fetched faces
   draws (😀 🎉 🧡) is set in Noto Emoji, in black and white, tried after
   every other face and fetched only for a document that holds one. An emoji
   written as several characters (a flag's two letters, a skin tone after
   its emoji, a keycap `1️⃣`, a family joined by U+200D, `❤️`) is one
   picture, and a document that holds one fetches Noto Emoji too: it is
   Noto Emoji's single glyph where Noto Emoji draws it as one, else its
   parts in one face, never split between two (👍 and its tone); `❤︎`, with
   U+FE0E, stays in the face that draws the heart alone. A character a
   face maps to a hairline with no advance (Carlito's ♩) is one it lacks.
   A face Word has without Latin letters (Geeza Pro, Al Bayan, Arial
   Hebrew, the Noto faces of other scripts) sets the letters it lacks, and
   the digits and punctuation it lacks, in Cambria (Caladea), Calibri
   (Carlito) or Calibri Light by its name, as Word does, on the line of the
   face it lends them to; a `fontProviders` chain is asked for that face
   beside it. Its own
   script, and what it keeps, stand on the line Word sets that face at,
   whichever face draws them: Al Bayan's Arabic, drawn in Noto Sans Arabic,
   on Al Bayan's line, 54 pt apart at 36 pt, not Noto Sans Arabic's 76. Under
   `'word'` too, a `.docx` or `.doc` family that the document does not embed, no
   `fontProviders` chain answers by name and Word for Mac does not have (its
   own fonts, Office's cloud fonts and the system's, as Word found each name
   on a probe: not Heiti SC or PingFang SC) is set in the face Word
   substitutes, even one the tables above know (Liberation Mono, Carlito):
   by an East Asian character set in the font table, a face of that script
   (Yu Gothic for Shift-JIS); else Word's own reading of the name
   (Liberation Sans is Arial; a name Word has with Bold, Italic, Oblique,
   Regular, Normal or BoldItalic after it, by a space or a comma, that
   name's upright face, so `Georgia Italic` and `Calibri,Bold` ask for
   Georgia and Calibri, and `Georgia Light` is a name Word lacks; a name it
   lacks with Bold Italic after it, by a space, Arial); else the entry's
   `w:altName` (a `.doc` font's
   alternate name) where Word has it, Cambria (Caladea) for a `w:family` of
   roman or a family with no entry, and Calibri (Carlito) for any other.
   A name in another script is Word's only where it names an Office face so
   (メイリオ, 宋体, 바탕, ＭＳ 明朝); the system's faces' names in theirs
   (ヒラギノ角ゴシック, 宋體-簡, بغداد) are names Word lacks. With no entry, one
   holding Han, Kana, Hangul or full-width letters is set in Yu Gothic, its
   Han too, and any other in Cambria; 宋体-简 is SimSun's 宋体.
   A font of the symbol character set (`w:charset` 02) Word lacks is set in
   the symbol font its `w:altName` names (Symbol, Wingdings); with none, each
   character a Windows code page holds (Latin, Greek, Cyrillic, Hebrew,
   Arabic) is drawn as a missing-glyph box, as Word draws it, and reported as
   a loss; any other (Han, Hangul, arrows) and a list marker are drawn in a
   face that has them. Pass the font through `fontProviders` to draw it.
   Text in a symbol font Word has (Symbol, Wingdings, or the one a
   `w:altName` names) is drawn as the characters its glyphs stand for, as
   Word reads it: Symbol's `a` is α, and in Symbol every other character a
   Windows code page holds is the glyph at its byte there (α is ⟨, at byte
   E1); Wingdings named by the document reads no further than Latin-1.
   Under `'ream'` only a symbol font's own code (U+F020 to U+F0FF) is read
   so (Symbol's U+F0A7 is ♣); its other text is drawn as written.
   Wingdings, Wingdings 2 and 3 and Webdings are read glyph by glyph as the
   characters Unicode encoded for their pictures (Wingdings `J` is ☺, the
   list arrowhead `Ø` ⮚, Webdings `!` the spider), drawn in Noto Sans
   Symbols and Symbols 2; the Windows logo, Wingdings `ÿ`, has none. A
   `w:sym`, and a `.doc`'s `(` under `sprmCSymbol`, is read through the same
   tables, its code the font's own (U+F0xx or the byte); one that names an
   ordinary face is the character it is, set in that face. A `w:sym` of
   Symbol outside its bytes is read through the code pages as Symbol's text
   is (`03B1` is ⟨); one a symbol font cannot draw (no code page holds it,
   or a picture face has no glyph for it) is that font's missing glyph. A
   `w:sym` of a symbol face is set in that face, on its line, as its text
   is, under either profile, and that face is what `fontProviders` is asked
   for. Under `'word'` a character read out of a symbol face stands on that
   face's line whichever face draws it: Webdings `x`, ⦸, drawn in Noto Sans
   Math, on Webdings' line, not on Cambria Math's.
   Monotype Sorts and Zapf Dingbats are read byte by byte through ITC Zapf
   Dingbats' encoding, the table the PDF reader reads ZapfDingbats with
   (`o` is ❏, `s` ▲); Word reads no U+F0xx code in Zapf Dingbats. Under
   `'word'` Monotype Sorts' pictures stand on its line, whatever face draws
   them; Zapf Dingbats', which Word has no face of, on the line of the face
   Word draws each in, as Cambria's text: Cambria where it has the picture
   (❶, ♠), the face a missing symbol falls to where not (✁ Segoe UI
   Symbol's), Times New Roman for `●` `■` `▲` `▼`; and MT Extra and Marlett
   on the lines Word sets them at (0.8 of an em over 0.5, and Marlett's
   `hhea` line with nothing below).
   Where Symbol has no glyph at the byte (`€`, `–`, `’` and the rest of code
   page 1252's upper rows, the no-break space, `ð`, `ÿ`), Word draws Symbol's
   missing glyph, 0.6 em wide; where Wingdings 2 or 3 has none (`ú` to `ÿ`,
   `ñ` to `ÿ`), or Wingdings or Webdings (byte 7F), half an em; and a symbol
   font's code (U+F0xx) in an ordinary face, typed or a `w:sym`, is that
   face's missing glyph (Arial's 0.75 em), looked for nowhere else. Word's
   PDF draws a missing glyph blank, and so does Ream, at Word's widths under
   `'word'`; under `'ream'` a symbol font's is blank at its stand-in's width.
   A U+FFFD in the text is the face's own glyph where Word's face has one
   (Verdana, Menlo), else, under `'word'`, that face's missing glyph (Arial's
   0.75 em, Georgia's an em); in Symbol it is the glyph at byte FD. Under
   `'word'` the text layer reads every missing glyph as U+FFFD, as Word's PDF
   does; under `'ream'` and `'libreoffice'` as the character it stands for
   (an `/ActualText`), as LibreOffice's PDF does. A symbol font's code
   (U+F020–F0FF, typed or a `w:sym`) is drawn as what its font draws there,
   and read back as that character, but under `'libreoffice'`, where it reads
   as the code itself, as LibreOffice's PDF names it. Under `'word'` the bidi
   marks (LRM, RLM, ALM) and the embeddings and overrides (U+202A–202E)
   order the text and are then neither drawn nor measured, as Word's PDF has
   none of them (but for an RLO in a `w:bidi` paragraph's run without
   `w:rtl`, which orders nothing where what it holds has no right-to-left
   letter, as Word sets it), and an isolate (U+2066–2069), which Word does
   not know, isolates nothing and is drawn blank as wide as Word's face draws
   it: Times New Roman's and Tahoma's own glyph an em wide, any other face of
   Word's its missing glyph (Arial's 0.75 em, Calibri's 0.507), a face Word
   does not have its own glyph, else its missing glyph; it reads back as
   itself, where Word's PDF reads a missing glyph as U+FFFD; under
   `'libreoffice'` RLM, LRM and the embeddings are left out and ALM and the
   isolates are drawn at no width, as LibreOffice's PDF has them; `'ream'`
   draws them all blank in the glyphs the face has for them, at its widths
   (Noto Sans Arabic's ALM 0.6 em).
   A bold run in a face Word has no bold of (MS PGothic, Gulim, MS Gothic,
   Century, KaiTi, and the system's AppleMyungjo, AppleGothic, Arial Unicode
   MS, Impact) is set as Word makes the bold itself: the substitute's
   regular, stroked, each glyph a fiftieth of the face's em wider (41/2048 em
   in most faces, 40/2048 in MS Gothic or Gulim), but the spaces, and the en
   and em spaces of a face that has none, which Word sets in Times New Roman
   or Arial. So is the Han and Kana Word draws in MS Mincho, which a bold
   Arial run's are, and the Hangul it draws in Batang, which a bold Times New
   Roman run's is.
   The blanks of MS Gothic and MS Mincho are set at Word's widths too: the en,
   thin and hair spaces at their half-em cell, the em space at one em but
   half in a bold; those of MS PGothic, MS PMincho and MS UI Gothic at the
   face's own, the en and em spaces at its dashes' 129 and 171 of 256;
   those of Consolas at its cell, 1126 of 2048 units. The en and em spaces of
   Courier New, Lucida Sans Typewriter and PT Mono, which Word draws in
   Cambria Math, are widened in a bold run as Cambria Math's own bold.
   Under `'word'` MS Gothic, MS Mincho, SimSun, NSimSun, SimHei, BatangChe
   and GulimChe set what their code page (Shift_JIS, GBK, EUC-KR) writes in
   two bytes an em wide, as Word does: `α → “ ① ★` are drawn at their own
   width in the middle of a cell of one em (`° ′ ″` and the raised and
   lowered figures at its start), in the Noto Sans face of the run's Han
   where it has them, where the substitute's Cousine has them at half; SimSun's
   letters of pinyin stay at half an em. MS PGothic, MS PMincho and MS UI
   Gothic, whose Latin is proportional, set them as MS Gothic does, but
   `¨ ´ ¶ ‐ ‘ ’ “ ” † ‡` at half an em, and the suits, `☹ ☺ ☻` and
   `♩ ♫ ♬ ♮` at their own widths. A run's `w:hint="eastAsia"` sets
   `¡ ° × α Ж – “ → ①` and the private use area in its eastAsia face, and the
   letters of pinyin too where its East Asian language is Chinese: in MS
   Mincho where that slot names a Latin face, and nowhere else where it names
   Times New Roman or nothing; a `w:sym` in it stays in its own font. A list
   marker takes the hint of its level's run, not its paragraph mark's, and
   moves where the slot is unset or names Times New Roman too, to MS Mincho.
   A document with such a
   run or marker asks `fontProviders` for MS Mincho.
3. A writing system those Latin faces cannot draw gets a Noto face, regular
   weight only, and only when the document holds it: Japanese, Korean, Chinese,
   Arabic, Hebrew, Thai, the scripts of India (Devanagari, Bengali, Gurmukhi,
   Gujarati, Oriya, Tamil, Telugu, Kannada, Malayalam), geometric symbols,
   the pictures of the symbol fonts, and the mathematical operators, brackets
   and arrows Word draws in Cambria Math (`∈ ∀ ⟨ ⨁ ⇒ ↦`, Noto Sans Math, on
   Cambria Math's line under `'word'`, as are the white arrows `⇦` to `⇰`
   and `⇳`, whichever Noto face draws them). Unified Han is drawn in the
   Japanese, Chinese or Korean face by the run's East Asian font where that
   is a face of one of them (MS Mincho, Yu Gothic, SimSun, PMingLiU, Batang,
   by Latin name or their own: Word draws a run's Han in it, whatever its
   language), else by the run's East Asian language (`w:lang w:eastAsia`, a
   slide run's `lang` or `altLang`, a workbook font's character set, read
   from a `.doc`, `.ppt` or `.xls` as from its OOXML twin), else by the
   document: Japanese where it holds Kana, Korean where it holds Hangul,
   Chinese otherwise; Traditional Chinese is drawn in the Chinese face.
   Word draws every emoji, the emoji arrows `↔ ↕ ↖ ↗ ↘ ↙ ↩ ↪`, `‼`, `™`
   and the symbols that are emoji (Arial's `♥ ☺ ♠`, not `©` or `®`), in
   Apple Color Emoji by the stretch they stand in: where the run's face
   lacks an emoji of it, or the character right after it (Arial's lone `↔`
   or `♥` is Arial's, `↔↖`,
   `↔↚` and `♥☿` are emoji). Those are an em wide under `'word'`, on that
   face's line, in whatever face draws them, and so is each emoji written as
   several characters, one picture an em wide.
   Any other symbol the run's face lacks stands, under `'word'`, on the line
   of the face Word draws it in, whichever Noto face draws it: Segoe UI
   Symbol, Cambria Math, Apple Color Emoji, or MS Gothic after a sans face
   and MS Mincho after another (Arial's `☐` 15.96 pt apart at 12 pt, not
   Arial's 13.80; Arial's `━` on MS Gothic's line, though its stand-in Arimo
   has it). So does punctuation, a currency or letterlike sign or a number
   form Word's Arial, Calibri or Times New Roman lacks (Arial's `ⁱ` on Cambria
   Math's line, its `※` on MS Gothic's, though Arimo has both), a few in
   Tahoma, Microsoft YaHei, Malgun Gothic, Segoe UI or Yu Gothic; and one
   Word draws in an East Asian face is set in that face's cells (Arial's `※`
   and `Ⅻ` an em wide). A legacy form checkbox Word draws itself, not as a
   glyph, on the line of the run's face.
   Under `'word'` Hangul is set as wide
   as in the face Word draws it in, Noto Sans KR's 0.92 em widened to Malgun
   Gothic's, Batang's or Gulim's one em (Apple SD Gothic Neo's 0.865). Where
   no layer names a run's eastAsia slot, its Han, Kana and Hangul stand on
   the line of the face Word picks by the Latin face's class: Batang and MS
   Mincho after a roman face (Times New Roman, Helvetica), MS Gothic and
   Malgun Gothic after a sans one, MS Mincho and Malgun Gothic after a
   monospaced one. Where the slot names a face Word has with them (Apple SD
   Gothic Neo, AppleMyungjo), they stand on its line, whatever face draws
   them; where it names a face without them, they stand on
   the line of the face Word draws them in, by Word's own list of names:
   Batang's after Times New Roman, SimSun or Yu Mincho, Malgun Gothic's after
   MS Mincho or Georgia.

Steps 2 and 3 download `.ttf` files from
`https://cdn.jsdelivr.net/npm/@expo-google-fonts/…` with the global `fetch` and
keep them in memory per URL for the life of the process. A download that fails
is not cached, so the next conversion tries again.

## Choose the approach

| Situation                                                   | Do this                                             |
| ----------------------------------------------------------- | --------------------------------------------------- |
| Network allowed, no typeface requirement                    | Nothing: the default above                          |
| No network (or a CSP), but the automatic choice is wanted   | `fontFetch` serving a mirror of the CDN files       |
| All text must use your typeface                             | `fonts: { regular, bold, italic, boldItalic }`      |
| A Chromium page; use the family where the user has it installed | `fontProviders: [localFontProvider(), remoteFontProvider()]` |
| A browser page with `connect-src` restrictions             | Allow `https://cdn.jsdelivr.net`, or `fontFetch` to your own origin |

## Core patterns

### Keep the automatic choice, serve the files yourself

`fontFetch` replaces `fetch` for every font download and keeps the per-family
and per-script selection. It receives the CDN URL and must resolve to an object
with `ok` and `arrayBuffer()`, which a `Response` already is.

Browser or edge, from a mirror on your own origin:

```ts
import { Ream } from 'reamkit';

const CDN = 'https://cdn.jsdelivr.net/npm/@expo-google-fonts/';

const pdf = await Ream.parse(bytes).convert('pdf', {
  fontFetch: (url) => fetch(url.replace(CDN, '/fonts/expo-google-fonts/')),
});
```

Node.js with no network, from files on disk:

```ts
import { readFile } from 'node:fs/promises';
import { join } from 'node:path';
import { Ream, type FetchLike } from 'reamkit';

const CDN = 'https://cdn.jsdelivr.net/npm/@expo-google-fonts/';
const FONT_DIR = '/srv/fonts/expo-google-fonts';

const fontFetch: FetchLike = async (url) => {
  try {
    const file = await readFile(join(FONT_DIR, url.slice(CDN.length)));
    const bytes = new Uint8Array(file); // a copy that owns its whole ArrayBuffer
    return { ok: true, arrayBuffer: async () => bytes.buffer };
  } catch {
    return { ok: false, arrayBuffer: async () => new ArrayBuffer(0) };
  }
};

const pdf = await Ream.parse(bytes).convert('pdf', { fontFetch });
```

To learn which files to mirror, run representative documents once with the
network on and a `fontFetch` that logs each `url` before calling `fetch(url)`;
keep the same relative paths under the mirror. A missing regular face makes the
conversion reject; a missing bold or italic face or a missing script face does
not (see Common mistakes).

### Use your own typeface for everything

```ts
import { readFile } from 'node:fs/promises';
import { Ream } from 'reamkit';

const load = async (path: string) => new Uint8Array(await readFile(path));

const fonts = {
  regular: await load('fonts/NotoSans-Regular.ttf'),
  bold: await load('fonts/NotoSans-Bold.ttf'),
  italic: await load('fonts/NotoSans-Italic.ttf'),
  boldItalic: await load('fonts/NotoSans-BoldItalic.ttf'),
};

const pdf = await Ream.parse(bytes).convert('pdf', { fonts }); // zero network I/O
```

Every run is set in these faces whatever family it names; fonts the document
embeds still draw their own runs. Only `regular` is required: a missing variant
falls back to the nearest face given. `fontBytes: regularTtf` is shorthand for
`fonts: { regular: regularTtf }`. Pass TrueType bytes (`.ttf`); WOFF and WOFF2
containers are not unpacked.

### Use the fonts installed on the user's machine

In Chromium (Local Font Access), a provider chain draws each family the
document names in the installed face of that name, and the rest in the
automatic substitutes:

```ts
import { Ream, localFontProvider, remoteFontProvider } from 'reamkit';

const { bytes: pdf, losses } = await Ream.parse(bytes).convertWithReport('pdf', {
  fontProviders: [localFontProvider(), remoteFontProvider()],
});
```

The chain is asked for the document's default faces, then once per family the
document names (and does not embed), then for the face of each writing system
its text holds; the first provider that answers a request wins it. Chromium asks
the user for permission to read local fonts; until it is granted, and where the
API is missing (Safari, Firefox, Node), every local request falls through to the
next provider, as does a family that is not installed. A face whose OS/2
`fsType` forbids embedding is never used.
`remoteFontProvider({ fetch })` takes the same function as `fontFetch`. Each
face below your own records a `substituted` `fonts.substitution` loss naming
the family, the face and the provider:
`Calibri rendered with Calibri (provider: local)`.

### Find out what went wrong from the report

```ts
const { bytes: pdf, losses } = await Ream.parse(bytes).convertWithReport('pdf', { fonts });
const fontLosses = losses.filter(
  (l) => l.feature === 'text' || l.feature === 'font' || l.feature === 'fonts.substitution',
);
```

- `dropped` on `text`: characters no face on hand has a glyph for. They are
  drawn as empty boxes and are missing from the PDF's text layer.
- `substituted` on `font`: a script face or a companion face could not be
  downloaded; that text falls to another face, or to boxes.
- `substituted` on `fonts.substitution`: a `fontProviders` chain answered with a
  remote or local face instead of yours, once for the default faces and once
  per family (`Times New Roman rendered with tinos (provider: remote)`).

## Common mistakes

### HIGH: Passing `fonts` for a document in a script those fonts lack

`fonts` and `fontBytes` replace the whole automatic selection, the per-script
Noto faces included, and so does a `fontProviders` chain that starts with
`callerFontProvider`. A Japanese, Arabic or Hindi paragraph rendered with a
Latin-only `fonts` set comes out as boxes, reported as a `dropped` `text` loss.
Pass fonts that cover the document's scripts, or use `fontFetch` to keep the
automatic per-script faces offline. Source: `resolveFonts` in
`src/core/converter/ream.ts`, `src/layout/undrawn.ts`.

### HIGH: Deploying the default path where egress is blocked

A server, sandbox or function without network access rejects every PDF and SVG
conversion with `Failed to download font from https://cdn.jsdelivr.net/…` (the
network error is its `cause`). It works on a developer machine and fails in
production. Choose `fonts` or `fontFetch` before deploying. Source:
`fetchTtf` in `src/core/fonts/remote-fonts.ts`.

### MEDIUM: Putting `callerFontProvider` before other providers

`fontProviders` is asked per family the document names and per writing system,
and the first provider that answers a request wins it. `callerFontProvider`
answers every request with your bytes, so no provider after it is ever asked:
in `[callerFontProvider(myFonts), localFontProvider(), remoteFontProvider()]`
the installed faces and the substitutes are never used, and the document is
set in `myFonts` as `fonts: myFonts` would set it. Put it last:

```ts
import { Ream, callerFontProvider, localFontProvider } from 'reamkit';

const pdf = await Ream.parse(bytes).convert('pdf', {
  // The installed face where the family is installed, your bytes for the rest.
  fontProviders: [localFontProvider(), callerFontProvider({ regular: brandRegular })],
});
```

Source: `resolveFacesViaChain` in `src/core/fonts/chain-faces.ts`,
`callerFontProvider` in `src/core/fonts/provider.ts`.

### MEDIUM: Expecting a missing variant or script face to fail loudly

Only the regular face of the main substitute family is required. A bold or
italic face that does not download is simply absent, and a script face that
does not download records a `substituted` `font` loss and leaves its text in
boxes. Read the losses, or use `strict: true` to turn them into a
`ConversionLossError`.

### MEDIUM: Supplying an Arabic face Ream cannot join

Ream joins Arabic letters from the face's own single substitutions
(`init`, `medi`, `fina`, `isol`) and, where those give none, from the
presentation forms its `cmap` reaches (U+FE70–FEFC, and U+FB50–FDFF for
Persian and Urdu letters), lam and alef as one ligature. A face that builds
its forms only by multiple or contextual substitutions and maps no
presentation forms has its letters drawn isolated. The automatic Noto Sans
Arabic maps them. Vowel marks are not moved by GPOS anchors: they sit where
the face draws them by default. Source: `shapeText` in
`src/core/font/opentype-layout.ts`, `src/core/font/arabic-joining.ts`.

## Completion

- Run the conversion with the network disabled (or a `fontFetch` that throws on
  unexpected URLs) and confirm it resolves.
- `losses` contains no `dropped` `text` entry; if it does, its `detail` names
  the code points (`U+0928, …`) and its `where` the page the first is on.
- With `localFontProvider`, `losses` has a `(provider: local)` entry for each
  installed family; none means the permission was not granted, the family is
  not installed under that name, or a provider before it answered.
- Open the PDF and check the typeface and that every script renders as letters,
  not boxes.
