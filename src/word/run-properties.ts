// ECMA-376 Part 1 §17.3.2 — Run Properties (rPr).

import type {
  FontFamilyMap,
  Ligatures,
  RunProperties,
  UnderlineStyle,
  VerticalAlign,
} from '@/core/document-model';
import type { WordThemeFonts } from '@/word/theme-fonts';
import { defaultColorResolver } from '@/core/drawingml/colors';
import { halfPtToPt, twipsToPt } from '@/core/ir';

import {
  asElement,
  foldRepeatedProperties,
  getAttr,
  getVal,
  parseHalfPointAttr,
  parseToggle,
} from '@/word/xml-helpers';
import { readShadowEdge, readTextFill, readTextOutline } from '@/word/text-effects';
import { readLetterForms } from '@/word/letter-forms';
import { rFontsSlotFont } from '@/word/theme-fonts';
import { shadingFillHex } from '@/word/shading';

/**
 * §17.18.99 ST_Underline — every kind a .docx may name, as the model's style:
 * `dashedHeavy` is the model's `dashHeavy` (a DrawingML run's spelling, also
 * taken here). We kept nine, and a run in any other — `words`, the long dash,
 * the dot-dash kinds, `dashedHeavy`, the heavy and double waves — lost its
 * underline outright.
 */
const UNDERLINE_STYLES: ReadonlyMap<string, UnderlineStyle> = new Map<string, UnderlineStyle>([
  ['none', 'none'],
  ['single', 'single'],
  ['words', 'words'],
  ['double', 'double'],
  ['thick', 'thick'],
  ['dotted', 'dotted'],
  ['dottedHeavy', 'dottedHeavy'],
  ['dash', 'dash'],
  ['dashedHeavy', 'dashHeavy'],
  ['dashHeavy', 'dashHeavy'],
  ['dashLong', 'dashLong'],
  ['dashLongHeavy', 'dashLongHeavy'],
  ['dotDash', 'dotDash'],
  ['dashDotHeavy', 'dashDotHeavy'],
  ['dotDotDash', 'dotDotDash'],
  ['dashDotDotHeavy', 'dashDotDotHeavy'],
  ['wave', 'wave'],
  ['wavyHeavy', 'wavyHeavy'],
  ['wavyDouble', 'wavyDouble'],
]);

const VERTICAL_ALIGNS = new Set<VerticalAlign>(['baseline', 'superscript', 'subscript']);

const LIGATURES = new Set<Ligatures>([
  'none',
  'standard',
  'contextual',
  'historical',
  'discretional',
  'standardContextual',
  'standardHistorical',
  'contextualHistorical',
  'standardDiscretional',
  'contextualDiscretional',
  'historicalDiscretional',
  'standardContextualHistorical',
  'standardContextualDiscretional',
  'standardHistoricalDiscretional',
  'contextualHistoricalDiscretional',
  'all',
]);

/**
 * §17.18.40 ST_HighlightColor — the marker pen's colours by name. `none` is
 * the absence of one, so it maps to nothing rather than to a colour.
 */
export const HIGHLIGHT_COLORS: ReadonlyMap<string, string> = new Map([
  ['black', '000000'],
  ['blue', '0000FF'],
  ['cyan', '00FFFF'],
  ['darkBlue', '000080'],
  ['darkCyan', '008080'],
  ['darkGray', '808080'],
  ['darkGreen', '008000'],
  ['darkMagenta', '800080'],
  ['darkRed', '800000'],
  ['darkYellow', '808000'],
  ['green', '00FF00'],
  ['lightGray', 'C0C0C0'],
  ['magenta', 'FF00FF'],
  ['red', 'FF0000'],
  ['white', 'FFFFFF'],
  ['yellow', 'FFFF00'],
]);

/**
 * Parse a run-properties element (`w:rPr`, ECMA-376 Part 1 §17.3.2) into the
 * typed {@link RunProperties}. Reads the character formatting the renderer needs:
 * style reference, bold/italic/strike toggles, underline style, size, colour,
 * font family map, vertical alignment, RTL, and language; sizes convert from
 * half-points to points and colours normalize to uppercase hex.
 *
 * @param rPr        The flat-tree `w:rPr` element (or `undefined`/non-element).
 * @param themeFonts The document theme's font scheme, for the fonts a run names
 *                   by slot rather than by name (§17.3.2.26 `w:asciiTheme`).
 * @returns The parsed properties; an empty object when `rPr` is absent.
 */
export function parseRunProperties(rPr: unknown, themeFonts?: WordThemeFonts): RunProperties {
  const el = foldRepeatedProperties(rPr);
  if (!el) return {};

  const out: Mutable<RunProperties> = {};

  if ('w:rStyle' in el) {
    const v = getVal(el['w:rStyle']);
    if (v) out.styleId = v;
  }

  if ('w:b' in el) {
    const v = parseToggle(el['w:b']);
    if (v !== undefined) out.bold = v;
  }
  if ('w:i' in el) {
    const v = parseToggle(el['w:i']);
    if (v !== undefined) out.italic = v;
  }
  // §17.3.2.2 / §17.3.2.17 / §17.3.2.39 — bold, italic and the size of a run
  // marked w:rtl or w:cs, which Word sets it in instead of w:b, w:i and w:sz
  // (see `withComplexScriptForm`).
  if ('w:bCs' in el) {
    const v = parseToggle(el['w:bCs']);
    if (v !== undefined) out.boldCs = v;
  }
  if ('w:iCs' in el) {
    const v = parseToggle(el['w:iCs']);
    if (v !== undefined) out.italicCs = v;
  }
  if ('w:szCs' in el) {
    const v = parseHalfPointAttr(el['w:szCs'], 'val');
    if (v !== undefined) out.fontSizeCsPt = halfPtToPt(v);
  }
  if ('w:strike' in el) {
    const v = parseToggle(el['w:strike']);
    if (v !== undefined) out.strike = v;
  }
  // §17.3.2.9 — two lines through the words, in place of the one.
  if ('w:dstrike' in el) {
    const v = parseToggle(el['w:dstrike']);
    if (v !== undefined) out.doubleStrike = v;
    if (v === true) out.strike = true;
  }

  // §17.3.2.5 / §17.3.2.33 — the run is DISPLAYED in capitals, whatever it
  // stores. Read nowhere, capitalized.docx printed its word in lower case
  // where every other reader shouts it.
  if ('w:caps' in el) {
    const v = parseToggle(el['w:caps']);
    if (v !== undefined) out.caps = v;
  }
  if ('w:smallCaps' in el) {
    const v = parseToggle(el['w:smallCaps']);
    if (v !== undefined) out.smallCaps = v;
  }

  // §17.3.2.41 / §17.3.2.44 / §17.3.2.36 — hidden text, text hidden on a web
  // page, and the mark of a style separator. Read nowhere, the text an author
  // had hidden was printed (see `withoutHiddenText`).
  if ('w:vanish' in el) {
    const v = parseToggle(el['w:vanish']);
    if (v !== undefined) out.hidden = v;
  }
  if ('w:webHidden' in el) {
    const v = parseToggle(el['w:webHidden']);
    if (v !== undefined) out.webHidden = v;
  }
  if ('w:specVanish' in el) {
    const v = parseToggle(el['w:specVanish']);
    if (v !== undefined) out.specVanish = v;
  }

  if ('w:u' in el) {
    const v = getVal(el['w:u']);
    const style = v !== undefined ? UNDERLINE_STYLES.get(v) : undefined;
    if (style !== undefined) out.underline = style;
    // §17.3.2.40 — the rule under the text has a colour of its own. A themed
    // one is written alongside the RESOLVED hex it stands for (`w:color`), so
    // reading that is enough: Test_CharUnderlineThemeColor.docx asks for a gold
    // rule under black text and we drew it black.
    const c = getAttr(el['w:u'], 'color');
    if (c && /^[0-9A-Fa-f]{6}$/u.test(c)) out.underlineColorHex = c.toUpperCase();
  }

  if ('w:sz' in el) {
    const v = parseHalfPointAttr(el['w:sz'], 'val');
    if (v !== undefined) out.fontSizePt = halfPtToPt(v);
  }

  if ('w:color' in el) {
    const v = getVal(el['w:color']);
    if (v && /^[0-9A-Fa-f]{6}$/.test(v)) {
      out.colorHex = v.toUpperCase();
    } else if (v === 'auto') {
      // §17.3.2.6 — `auto` is a COLOUR, the automatic one, and a run that names
      // it overrides whatever its style lends: fdo77887.docx writes its Normal
      // style in blue and every run back to auto, and we printed the whole
      // form blue where the reference prints it black.
      out.colorHex = '000000';
      // …and it is not black: Word turns it white over a dark background
      // (`resolveAutoTextColors`), where a stated 000000 stays black.
      out.colorAuto = true;
    }
  }

  if ('w:rFonts' in el) {
    const ff = parseFontFamily(el['w:rFonts'], themeFonts);
    if (ff) out.fontFamily = ff;
    const hint = getAttr(el['w:rFonts'], 'hint');
    if (hint === 'eastAsia' || hint === 'cs' || hint === 'default') out.fontHint = hint;
  }

  // §17.3.2.24 — half-points, signed.
  if ('w:position' in el) {
    const v = Number(getVal(el['w:position']));
    if (Number.isFinite(v)) out.raisePt = halfPtToPt(v);
  }

  if ('w:vertAlign' in el) {
    const v = getVal(el['w:vertAlign']);
    if (v && VERTICAL_ALIGNS.has(v as VerticalAlign)) {
      out.verticalAlign = v as VerticalAlign;
    }
  }

  // ECMA-376 §17.3.2.30 — w:rtl is a toggle property.
  if ('w:rtl' in el) {
    const v = parseToggle(el['w:rtl']);
    if (v !== undefined) out.rtl = v;
  }

  // §17.3.2.7 — w:cs: the run is complex script whole, whatever its characters.
  if ('w:cs' in el) {
    const v = parseToggle(el['w:cs']);
    if (v !== undefined) out.complexScript = v;
  }

  // §17.3.2.35 — the space added between characters, in twentieths of a point.
  // The paragraph's `w:spacing` is a different element with different
  // attributes; this one carries `w:val`. fdo71302.docx tracks out its
  // Subtitle style that way and we set it solid.
  if ('w:spacing' in el) {
    const v = getVal(el['w:spacing']);
    const n = v === undefined ? Number.NaN : Number(v);
    if (Number.isFinite(n) && n !== 0) out.letterSpacingPt = twipsToPt(n);
  }

  // §17.3.2.43 `w:w` — the share of its width each glyph is set at, in whole
  // percent (ST_TextScale, 1 to 600); later editions also write it with a
  // percent sign. Our own writer writes it, from a .doc's scale
  // (sprmCCharScale) or a PDF's narrowed spaces, and it was never read back:
  // a run condensed to 80 % in Word came out at the face's full width.
  if ('w:w' in el) {
    const m = /^(\d+)%?$/u.exec((getVal(el['w:w']) ?? '').trim());
    const percent = m ? Number(m[1]) : Number.NaN;
    if (percent >= 1 && percent <= 600) out.widthScale = percent / 100;
  }

  // §17.3.2.19 — the size from which the run's glyph pairs are kerned, in
  // half-points; 0 turns kerning off, which a style may need to say.
  if ('w:kern' in el) {
    const n = Number(getVal(el['w:kern']));
    if (Number.isFinite(n) && n >= 0) out.kerningMinPt = halfPtToPt(n);
  }

  // [MS-DOCX] `w14:textFill`, `w14:textOutline` — the letters' own fill, which
  // Word draws them in whatever `w:color` says, and the line round them.
  const resolveColor = themeFonts?.resolveColor ?? defaultColorResolver;
  const fill = readTextFill(el['w14:textFill'], resolveColor);
  if (fill?.alpha !== undefined) out.textAlpha = fill.alpha;
  if (fill?.colorHex !== undefined) {
    const { colorHex, colorAuto } = out;
    out.plainColor = {
      ...(colorHex !== undefined ? { colorHex } : {}),
      ...(colorAuto === true ? { colorAuto } : {}),
    };
    out.colorHex = fill.colorHex;
    delete out.colorAuto;
  }
  const stated = readTextOutline(el['w14:textOutline'], resolveColor);
  const outline = readShadowEdge(el, fill, stated, resolveColor) ?? stated;
  if (outline) out.textOutline = outline;

  // [MS-DOCX] `w14:ligatures` — which of the face's ligatures the run is set
  // with; the attribute is the Word 2010 namespace's own `w14:val`.
  if ('w14:ligatures' in el) {
    const v = asElement(el['w14:ligatures'])?.['@_w14:val'];
    if (typeof v === 'string' && LIGATURES.has(v as Ligatures)) out.ligatures = v as Ligatures;
  }
  const letterForms = readLetterForms(el);
  if (letterForms) out.letterForms = letterForms;

  // §17.3.2.32 — the run's own background. Unlike a paragraph's, this one is
  // usually a PATTERN over a fill (`pct15` of black on white is Word's "light
  // shading"), so the two are blended rather than the fill taken alone:
  // fdo65400.docx shades two words that way and we painted neither.
  //
  // White is a background too. Skipped as if it were none, a run shaded white
  // in a dark-blue cell kept the cell's blue behind it, where Word paints it
  // white (and sets its automatic text black on it; issue #137's probe).
  if ('w:shd' in el) {
    const shd = el['w:shd'];
    const hex = shadingFillHex(getVal(shd), getAttr(shd, 'color'), getAttr(shd, 'fill'));
    if (hex !== undefined) out.shadingColorHex = hex;
  }

  // §17.3.2.15 `w:highlight` — the marker pen: one of seventeen named colours
  // painted behind the run, over its shading where it has both. fdo76591.docx
  // sets its "IMPORTANT NOTICE" in white on a black highlight, and unread it
  // was white on white. Kept apart from the shading, because Word judges an
  // automatic colour by the shading alone: a run highlighted yellow and shaded
  // white in a dark-blue cell is set black, and one only highlighted, white.
  if ('w:highlight' in el) {
    const hex = HIGHLIGHT_COLORS.get(getVal(el['w:highlight']) ?? '');
    if (hex !== undefined) out.highlightColorHex = hex;
  }

  // ECMA-376 §17.3.2.20 — w:lang @w:val (the Latin language, e.g. "en-US").
  // Surfaced for the tagged-PDF per-element /Lang (a paragraph whose language
  // differs from the document default is tagged so AT switches pronunciation).
  if ('w:lang' in el) {
    const v = getAttr(el['w:lang'], 'val');
    if (v) out.lang = v;
    // …and @w:eastAsia, the language of the run's East Asian text: Word keeps
    // one per slot, and the Latin one says nothing about which drawing of an
    // ideograph the run is in.
    const eastAsia = getAttr(el['w:lang'], 'eastAsia');
    if (eastAsia) out.eastAsianLang = eastAsia;
    // …and @w:bidi, the language of its complex-script text, which Word reads
    // a right-to-left run's numbers by (see `withWordRtlNumbers`).
    const bidi = getAttr(el['w:lang'], 'bidi');
    if (bidi) out.bidiLang = bidi;
  }

  return out;
}

function parseFontFamily(node: unknown, themeFonts?: WordThemeFonts): FontFamilyMap | undefined {
  const ff: Mutable<FontFamilyMap> = {};
  // §17.3.2.26 — each slot may be spelled out or pointed at in the theme, and
  // the pointer wins when a document states both (see rFontsSlotFont). A
  // pointer at a theme font the document leaves empty is kept as '': it hides
  // what the layers below name, and the cascade hands the slot on unnamed.
  const slot = (literal: string, theme: string): string | undefined =>
    rFontsSlotFont(getAttr(node, literal), getAttr(node, theme), themeFonts);
  const ascii = slot('ascii', 'asciiTheme');
  const hAnsi = slot('hAnsi', 'hAnsiTheme');
  // The bidi slot's attribute is the one Word spells with a small `t`.
  const cs = slot('cs', 'cstheme');
  const eastAsia = slot('eastAsia', 'eastAsiaTheme');
  if (ascii !== undefined) ff.ascii = ascii;
  if (hAnsi !== undefined) ff.hAnsi = hAnsi;
  if (cs !== undefined) ff.cs = cs;
  if (eastAsia !== undefined) ff.eastAsia = eastAsia;
  return Object.keys(ff).length > 0 ? ff : undefined;
}

type Mutable<T> = { -readonly [K in keyof T]: T[K] };
