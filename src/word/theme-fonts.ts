// ECMA-376 §17.3.2.26 `w:rFonts` + §17.18.88 ST_Theme — the typeface a document
// names by pointing at its theme instead of spelling it out.
//
// WordprocessingML has its own spelling of the indirection DrawingML writes as
// `+mn-lt`: a slot name in a parallel attribute (`w:asciiTheme="minorHAnsi"`)
// beside the literal one. It resolves against the same `a:fontScheme` — the
// theme's two fonts, each in three scripts — so this is only the vocabulary,
// and `resolveThemeFont` is where the DrawingML half lives.
//
// It is not a corner: 828 of the corpus's 1121 .docx name a font this way and
// 414 name it NO other way, their theme reading Calibri. Left unresolved they
// come out in whatever the default is — a sans where LibreOffice sets Carlito,
// which is a wider line, a different break and a different page.

import type { ColorResolver } from '@/core/drawingml/colors';
import type { ThemeFontSlot, ThemeFontSlots, ThemeFonts } from '@/core/drawingml/theme-parser';
import type { ThemeFontLanguages } from '@/word/settings-parser';
import { isThemeFontToken, resolveThemeFont } from '@/core/drawingml/theme-parser';

// §17.18.88 — the eight values, and the (font, script) each one names. `Ascii`
// and `HAnsi` are both the latin slot: the theme has one latin font and Word
// spends two attributes pointing at it.
const THEME_SLOTS: ReadonlyMap<string, readonly ['major' | 'minor', ThemeFontSlot]> = new Map([
  ['majorascii', ['major', 'latin']],
  ['majorhansi', ['major', 'latin']],
  ['majoreastasia', ['major', 'ea']],
  ['majorbidi', ['major', 'cs']],
  ['minorascii', ['minor', 'latin']],
  ['minorhansi', ['minor', 'latin']],
  ['minoreastasia', ['minor', 'ea']],
  ['minorbidi', ['minor', 'cs']],
]);

/**
 * Resolve a `w:rFonts` theme attribute to the typeface it stands for.
 *
 * @param value The attribute as written (`minorHAnsi`, `majorBidi`, …).
 * @param fonts The theme's font scheme, when the part was read.
 * @returns The typeface, or `undefined` for an unknown slot, a missing theme,
 *          or a slot the theme leaves empty.
 */
export function resolveWordThemeFont(
  value: string | undefined,
  fonts: ThemeFonts | undefined,
): string | undefined {
  if (value === undefined || !fonts) return undefined;
  const slot = THEME_SLOTS.get(value.trim().toLowerCase());
  if (!slot) return undefined;
  const [which, script] = slot;
  return fonts[which][script];
}

/**
 * §17.3.2.26 — the typeface one slot of a `w:rFonts` names, from the slot's
 * literal attribute (`w:cs`) and its theme one (`w:cstheme`).
 *
 * The theme attribute wins where an element writes both: the literal "shall be
 * ignored", and Word ignores it. A theme font the document's languages leave
 * empty (see {@link themeFontsForLanguages}) names no typeface, yet it states
 * the slot all the same: Word sets the text in Times New Roman, not in the
 * font a lower layer of the cascade or the literal beside it names. Measured in
 * Word for Mac on our own probe, a character style naming Comic Sans MS, Georgia
 * and Tahoma under runs that point at the theme of a document stating no
 * theme language: `w:cstheme="minorBidi"` set ten letters where Times New
 * Roman's widths put the next word (168.55 pt), not Tahoma's (174.85), and so
 * did `w:cs="Courier New"` beside it; `w:asciiTheme="minorBidi"` likewise, not
 * Comic Sans MS (185.15); `w:eastAsiaTheme` reported the empty theme font, not
 * Georgia; and `w:ascii="Courier New" w:asciiTheme="minorHAnsi"` set the
 * theme's Verdana (187.50), not Courier New (204.15).
 *
 * A literal written as a DrawingML token (`w:cs="+mn-cs"`, as LibreOffice saves
 * fdo74605.docx) is not a pointer to Word: it is the name of a font Word does
 * not have, and it sets the text in the face it substitutes for it
 * (`wordTokenFaces` in font-table.ts), Cambria unless the font table says otherwise. On
 * the probe, `+mn-lt`, `+mj-lt` and `+mn-cs` were set alike under a theme
 * whose minor latin font was Verdana and one whose was Calibri, and Word
 * reported the token itself as the run's font name. A pointer that cannot be
 * read, an unknown value or one in a document with no theme part, leaves the
 * slot to the literal.
 *
 * @param literal The literal attribute, as written.
 * @param pointer The theme attribute, as written.
 * @param fonts   The theme's fonts as the document's languages pick them, when it
 *                has a theme, and the faces its font table gives the tokens.
 * @returns The typeface; `''` for a slot stated by a pointer at an empty theme
 *          font; `undefined` where the element states nothing for the slot.
 */
export function rFontsSlotFont(
  literal: string | undefined,
  pointer: string | undefined,
  fonts: WordThemeFonts | undefined,
): string | undefined {
  if (
    fonts !== undefined &&
    pointer !== undefined &&
    THEME_SLOTS.has(pointer.trim().toLowerCase())
  ) {
    return resolveWordThemeFont(pointer, fonts) ?? '';
  }
  if (literal !== undefined && isThemeFontToken(literal)) {
    return fonts?.tokenFaces?.get(literal.trim().toLowerCase()) ?? 'Cambria';
  }
  return resolveThemeFont(literal, fonts) || undefined;
}

/**
 * The theme as one document's runs read it ({@link themeFontsForLanguages}),
 * and the faces Word sets the DrawingML tokens that document writes into
 * `w:rFonts` in, by its font table (`wordTokenFaces` in font-table.ts).
 */
export interface WordThemeFonts extends ThemeFonts {
  readonly tokenFaces?: ReadonlyMap<string, string>;
  /** The theme's colours, which a run's text effects are stated in. */
  readonly resolveColor?: ColorResolver;
}

/**
 * §17.15.1.88 `w:themeFontLang` — the theme as one document sees it: each
 * font's three typefaces chosen by the language the document states for that
 * slot, which is how Word reads a theme.
 *
 * Every Office theme leaves `a:ea` and `a:cs` empty and names its East Asian
 * and complex-script faces per writing system (`<a:font script="Arab"
 * typeface="Arial"/>`); the document's language says which one it means.
 * Measured in Word for Mac 16 on our own probes, reading the face Word reports
 * and the position of the word that follows:
 * - The language is the DOCUMENT's: a run's own `w:lang` changes nothing. Under
 *   `w:bidi="ar-SA"` every `minorBidi` run is in the theme's Arab face, the
 *   ones in Hebrew, Thai or English too; under `he-IL` in its Hebr face.
 * - A script the font has no entry for takes `a:ea` / `a:cs` (th-TH in a
 *   major font naming no Thai face set Trebuchet MS, its `a:cs`).
 * - No language (absent, empty, `x-none`) and the East Asian and
 *   complex-script typefaces name nothing, even where `a:ea` / `a:cs` are
 *   filled in: Word sets the slot in its own default, Times New Roman.
 * - The latin typeface is picked the same way by `@w:val` (vi-VN takes the
 *   Viet entry, ka-GE the Geor one, ru-RU a Cyrl one) and is `a:latin`
 *   whenever no entry matches.
 *
 * @param fonts The theme's font scheme.
 * @param langs The document's theme font languages, when its settings state them.
 * @returns The scheme with each slot's typeface chosen, or absent where it names none.
 */
export function themeFontsForLanguages(
  fonts: ThemeFonts,
  langs: ThemeFontLanguages | undefined,
): ThemeFonts {
  const { latin: latinLang, eastAsia: eastAsiaLang, bidi: bidiLang } = langs ?? {};
  const pick = (slots: ThemeFontSlots): ThemeFontSlots => {
    const inScript = (lang: string | undefined): string | undefined => {
      const script = themeScriptOfLanguage(lang);
      return script === undefined ? undefined : slots.scripts?.get(script);
    };
    const latin = inScript(latinLang) ?? slots.latin;
    const ea = statesLanguage(eastAsiaLang) ? (inScript(eastAsiaLang) ?? slots.ea) : undefined;
    const cs = statesLanguage(bidiLang) ? (inScript(bidiLang) ?? slots.cs) : undefined;
    return {
      ...(latin !== undefined ? { latin } : {}),
      ...(ea !== undefined ? { ea } : {}),
      ...(cs !== undefined ? { cs } : {}),
      ...(slots.scripts !== undefined ? { scripts: slots.scripts } : {}),
    };
  };
  return { major: pick(fonts.major), minor: pick(fonts.minor) };
}

/** `x-none` is how Word writes "no language" (§17.15.1.88 leaves the value open). */
function statesLanguage(lang: string | undefined): lang is string {
  const tag = lang?.trim().toLowerCase();
  return tag !== undefined && tag !== '' && tag !== 'x-none';
}

// The writing system of a language, by its primary subtag, as an Office
// theme's `a:font @script` names it (ISO 15924). Chinese and Mongolian
// depend on the rest of the tag and are decided below.
const SCRIPT_OF_LANGUAGE: ReadonlyMap<string, string> = new Map(
  (
    [
      ['Arab', 'ar fa ur ps sd ckb prs ks'],
      ['Uigh', 'ug'],
      ['Hebr', 'he iw yi'],
      ['Thai', 'th'],
      ['Ethi', 'am ti'],
      ['Beng', 'bn as'],
      ['Gujr', 'gu'],
      ['Khmr', 'km'],
      ['Knda', 'kn'],
      ['Guru', 'pa'],
      ['Cans', 'iu'],
      ['Cher', 'chr'],
      ['Yiii', 'ii'],
      ['Tibt', 'bo dz'],
      ['Thaa', 'dv'],
      ['Deva', 'hi mr ne sa kok mai'],
      ['Telu', 'te'],
      ['Taml', 'ta'],
      ['Syrc', 'syr'],
      ['Orya', 'or'],
      ['Mlym', 'ml'],
      ['Laoo', 'lo'],
      ['Sinh', 'si'],
      ['Mymr', 'my'],
      ['Viet', 'vi'],
      ['Geor', 'ka'],
      ['Armn', 'hy'],
      ['Jpan', 'ja'],
      ['Hang', 'ko'],
      ['Cyrl', 'ru uk be bg mk kk ky tg tt ba'],
      ['Grek', 'el'],
    ] as const
  ).flatMap(([script, langs]) => langs.split(' ').map((lang) => [lang, script] as const)),
);

/**
 * The writing system a language tag is written in, as an Office theme names
 * it in `a:font @script` (ISO 15924: `Arab`, `Hans`, …). A script subtag
 * (`zh-Hant`, `sr-Cyrl-RS`) says so outright; otherwise the language decides,
 * and Chinese its region: zh-TW, zh-HK and zh-MO are Traditional, the rest
 * Simplified (measured in Word, with zh-SG).
 *
 * @param lang A language tag as a document writes it (`ar-SA`, `zh_TW`).
 * @returns The script code, or `undefined` for a tag that names none.
 */
export function themeScriptOfLanguage(lang: string | undefined): string | undefined {
  if (!statesLanguage(lang)) return undefined;
  const [primary = '', ...rest] = lang.trim().toLowerCase().split(/[-_]/);
  const subtag = rest.find((s) => s.length === 4 && /^[a-z]+$/.test(s));
  if (subtag) return subtag[0]!.toUpperCase() + subtag.slice(1);
  if (primary === 'zh')
    return rest.some((s) => s === 'tw' || s === 'hk' || s === 'mo') ? 'Hant' : 'Hans';
  if (primary === 'mn') return rest.includes('cn') ? 'Mong' : 'Cyrl';
  return SCRIPT_OF_LANGUAGE.get(primary);
}
