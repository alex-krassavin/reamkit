// ECMA-376 Part 1 §17.3.2.26 — a run's font is named per slot (`w:ascii`,
// `w:hAnsi`, `w:cs`, `w:eastAsia`), each slot inherited on its own through the
// document defaults, the style chains and the run's own properties. A slot no
// layer names is left to the application: "any default font which supports
// each type of content". Word's is Times New Roman, measured on our own probes
// in Word for Mac 16 with a styles part that has no `w:rFonts` anywhere:
// - the words report Times New Roman and break where its widths put them;
// - each slot falls to it on its own: a run naming only `w:ascii="Courier
//   New"` sets ten Ж in Times New Roman, the word after them at 179.60 pt as
//   with `w:hAnsi` named Times New Roman, against 144.00 for Courier New.
//
// §17.3.2.38 — a size no layer states (no `w:sz` in the run, its styles, the
// table style or `w:docDefaults`) is the application's too, and Word's is
// 10 pt. The same probe's words report 10 pt, and "Mother’s:" fits on one line
// of a 1080-twip fixed cell, which it overruns at 11 pt. The cascade's root is
// 11 pt; it marks a size it gave (`fontSizeDefault`) for this step to tell from
// a stated 11 pt.
//
// The documents that rely on it are the ones a program writes, such as a
// contract generator or an accounting export that states the size and the
// language in `w:docDefaults` and no font at all (PT-1755). Word itself always
// writes a font into the defaults or the styles.
//
// §17.7.5 — all of the above holds where the package writes a `w:rPrDefault`,
// even an empty one. Where it writes none (or no styles part at all, as
// form_footnotes.docx and the receipt our old converter wrote), Word sets the
// text in its own template's run defaults instead: the theme's minor font,
// Aptos where the package has no theme, at 12 pt; and where it writes no
// `w:pPrDefault`, its paragraphs in the template's 8 pt after and lines of
// 278/240 (our probe dn, 16.12; see `StyleSheet.wordTemplate`).
//
// The complex-script slot falls to it as well: an rtl run naming only
// `w:ascii` and `w:hAnsi` Courier New sets its ten letters in Times New Roman.
// So does any slot pointed at a theme font the document's languages leave
// empty (`w:cstheme="minorBidi"` where `w:themeFontLang` states no `w:bidi`, as
// in tdf87533_bidi.docx), whatever a lower layer or the literal beside it names:
// the cascade hands such a slot on unnamed (see `rFontsSlotFont`). Under a
// stated language the pointer names the theme's face for that script, Arial for
// Arabic in every Office theme.
//
// A FlowDoc transform, on a copy, for laying a Word document out as Word does
// (layoutProfile 'word'). The ASCII, high-ANSI and complex-script slots are
// named here; the East Asian one follows the language, and the layout already
// picks the Han face by the run's language.
// The sans face the layout falls back to for a character the run's own face
// lacks stays as it is (₸ is not in Tinos), and so do maths and chart labels,
// which are not text runs of the cascade.

import type {
  BodyElement,
  ChartBlock,
  Comment,
  FontFamilyMap,
  ImageBlock,
  Paragraph,
  ParagraphProperties,
  Run,
  RunProperties,
  ShapeBlock,
  StyleSheet,
  Table,
} from '@/core/document-model';
import type { Pt } from '@/core/ir';
import { halfPtToPt } from '@/core/ir';
import { fontSlotOf } from '@/core/fonts/scripts';
import { withWordListMarkers } from '@/core/style-cascade/word-list-markers';
import { withWordRtlNumbers } from '@/core/style-cascade/word-rtl-numbers';
import { withLibreOfficeScriptTypes } from '@/core/style-cascade/libreoffice-scripts';
import { wordMissingGlyphEm, wordSymbolChar } from '@/core/fonts/word-substitute';
import { bulletText } from '@/core/numbering/state';

/** The face Word sets a slot in that no layer of the cascade names (§17.3.2.26). */
export const WORD_DEFAULT_FONT = 'Times New Roman';

/** The size Word sets a run in that no layer of the cascade states one for (§17.3.2.38). */
export const WORD_DEFAULT_FONT_SIZE_PT: Pt = halfPtToPt(20);

// §17.3.2.17 — Word draws the italic of a run marked right to left (w:rtl) in
// the run's upright faces, leaning: every character of it, the Arabic, which
// no italic cut of Arial, Times New Roman or Courier New has, and the Latin and
// the digits, which they have, alike, at this shear (0.3398 in every slanted
// span of our probe cs1, Word for Mac, 20.12; arw1 the same). A run marked
// w:cs alone is set in its italic faces, as a run marked neither is.
const WORD_RTL_ITALIC_SHEAR = 0.34;

/** The languages under which Word sets a right-to-left run's italic in its faces' own italic. */
const OWN_ITALIC: ReadonlySet<string> = new Set(['he', 'iw', 'yi', 'ji', 'syr', 'dv']);

/**
 * Whether Word leans the upright faces for a right-to-left run's italic: under
 * any complex-script language (`w:lang w:bidi`) but Hebrew, Yiddish, Syriac and
 * Divehi, whose runs it sets in Arial Italic and Times New Roman Italic
 * themselves, every character, a list's number too. It leans them under none
 * stated, ar-SA, fa-IR, ur-PK, ug-CN, ckb-IQ, lad-IL, en-US, fr-FR, th-TH and
 * ja-JP (our probes lang1 and lang3, 22.12).
 *
 * @param lang The run's complex-script language, if stated.
 * @returns Whether its italic leans.
 */
function wordLeansItalic(lang: string | undefined): boolean {
  return lang === undefined || !OWN_ITALIC.has(lang.split(/[-_]/)[0]!.toLowerCase());
}

/** The slots given {@link WORD_DEFAULT_FONT}; the East Asian one follows the language. */
const FILLED_SLOTS = ['ascii', 'hAnsi', 'cs'] as const;

/**
 * The face a slot that names a font no face is had for is set in under
 * `'word'`: `wordSubstituteFont` bound to the document's font table and the
 * faces on hand. `undefined` keeps the name the slot gives.
 */
export type WordFontSubstitute = (name: string) => string | undefined;

/**
 * Word's template defaults for the halves of `w:docDefaults` a package leaves
 * out, as its style sheet carries them (`StyleSheet.wordTemplate`).
 */
export type WordTemplateDefaults = StyleSheet['wordTemplate'];

/**
 * Word's default font made explicit: every run, paragraph mark and list marker
 * of a resolved Word body whose ASCII, high-ANSI or complex-script slot names no font is given
 * {@link WORD_DEFAULT_FONT} in that slot (§17.3.2.26), and every one whose size
 * no layer stated (`fontSizeDefault`) is set in {@link WORD_DEFAULT_FONT_SIZE_PT}
 * (§17.3.2.38). Recurses into tables and shape text. Returns a new tree where anything
 * changed and the same objects where nothing did; the input is not touched.
 *
 * An italic run marked right to left is set upright and leaning, as Word
 * draws it under most languages (`italicShear`), and a run marked right to left is split where its
 * European numbers stand, which Word draws in its ascii face (see
 * `withWordRtlNumbers`). A list's bullet is bold and italic as its level
 * states, and a right-to-left paragraph's number is set as a run marked right
 * to left (see `withWordListMarkers`).
 *
 * Given `substitute`, a slot that names a font Word would not have a face for
 * either is set in the face Word substitutes for it (§17.8.3), in the same
 * three slots: the East Asian one names a face Word picks by script, which is
 * not modelled.
 *
 * A bullet (`listMarkerCode`) is read again in the faces its slots are set
 * in now: Word draws a symbol face's code as that face's character, and the
 * code itself in a font of the symbol character set it has no face of (given
 * `boxes`, see `wordBoxFace`), where Arial's missing glyph stands for a
 * private-use one.
 *
 * A run's text in a symbol font Word has is read as that font's glyphs (see
 * `wordSymbolChar`): Symbol's `a` is α, and a Greek α set in Symbol is the
 * glyph at its code-page byte, ⟨. A run read so is marked `symbolsRead`, and is
 * read no more: the same body filled twice draws the same text.
 *
 * Given `template` (a package that leaves a half of `w:docDefaults` out),
 * those slots and sizes are its template's instead, and a paragraph that no
 * layer states its space after or its line spacing for takes the template's.
 *
 * @param body       The body, its properties already resolved by the reader.
 * @param substitute The face for a name no face is had for, under `'word'`.
 * @param boxes      The face of boxes a name is drawn in, if any.
 * @param template   Word's template defaults for the package, if it needs any.
 * @returns The body with those slots named and those sizes stated.
 */
export function withWordDefaultFont(
  body: ReadonlyArray<BodyElement>,
  substitute?: WordFontSubstitute,
  boxes?: WordFontSubstitute,
  template?: WordTemplateDefaults,
): ReadonlyArray<BodyElement> {
  return fillerFor(substitute, boxes, template).body(body);
}

/**
 * {@link withWordDefaultFont} over each body of a set: a document's notes, or
 * its header and footer bands, or its notes band's separators.
 *
 * @param bodies     The bodies, by id.
 * @param substitute The face for a name no face is had for, under `'word'`.
 * @param boxes      The face of boxes a name is drawn in, if any.
 * @param template   Word's template defaults for the package, if it needs any.
 * @returns The same ids, each body with its unnamed slots named; the map itself
 *          when no body changed.
 */
export function withWordDefaultFontOfEach<TKey extends string>(
  bodies: ReadonlyMap<TKey, ReadonlyArray<BodyElement>>,
  substitute?: WordFontSubstitute,
  boxes?: WordFontSubstitute,
  template?: WordTemplateDefaults,
): ReadonlyMap<TKey, ReadonlyArray<BodyElement>> {
  let changed = false;
  const out = new Map<TKey, ReadonlyArray<BodyElement>>();
  for (const [id, body] of bodies) {
    const next = withWordDefaultFont(body, substitute, boxes, template);
    if (next !== body) changed = true;
    out.set(id, next);
  }
  return changed ? out : bodies;
}

/**
 * {@link withWordDefaultFont} for one run the body does not hold: the run a
 * section prints its line numbers as (§17.6.8).
 *
 * @param properties The run, resolved.
 * @param substitute The face for a name no face is had for, under `'word'`.
 * @param template   Word's template defaults for the package, if it needs any.
 * @returns The run with its unnamed slots named; the same object when none was.
 */
export function withWordDefaultFontOfRun(
  properties: RunProperties,
  substitute?: WordFontSubstitute,
  template?: WordTemplateDefaults,
): RunProperties {
  return fillerFor(substitute, undefined, template).run(properties);
}

/**
 * {@link withWordDefaultFont} over a document's review comments, each body of
 * which is Word text like any other.
 *
 * @param comments   The comments, by id.
 * @param substitute The face for a name no face is had for, under `'word'`.
 * @param boxes      The face of boxes a name is drawn in, if any.
 * @param template   Word's template defaults for the package, if it needs any.
 * @returns The same ids, each comment with its unnamed slots named; the map
 *          itself when no comment changed.
 */
export function withWordDefaultFontInComments(
  comments: ReadonlyMap<string, Comment>,
  substitute?: WordFontSubstitute,
  boxes?: WordFontSubstitute,
  template?: WordTemplateDefaults,
): ReadonlyMap<string, Comment> {
  let changed = false;
  const out = new Map<string, Comment>();
  for (const [id, comment] of comments) {
    const content = withWordDefaultFont(comment.content, substitute, boxes, template);
    if (content !== comment.content) changed = true;
    out.set(id, content === comment.content ? comment : { ...comment, content });
  }
  return changed ? out : comments;
}

/**
 * Under a profile other than `'word'`, a Word document's text read only where
 * a symbol font's own code (U+F020 to U+F0FF) stands in a slot set in a symbol
 * font Word has: the glyph its byte names there, as under `'word'` (see
 * `wordSymbolChar`), U+F0A7 of Symbol ♣. Text as written stays as it is (a
 * Symbol `a` is `a`), and no slot is filled. Under `'libreoffice'` each run
 * is cut and set by LibreOffice's script type of its characters too (see
 * `withLibreOfficeScriptTypes`).
 *
 * @param body        The body, its properties already resolved by the reader.
 * @param libreOffice Whether to set the runs by LibreOffice's script types.
 * @returns The body with those codes read; `body` itself when none was.
 */
export function withSymbolCodesRead(
  body: ReadonlyArray<BodyElement>,
  libreOffice = false,
): ReadonlyArray<BodyElement> {
  return (libreOffice ? LIBREOFFICE_CODES : CODES).body(body);
}

/**
 * {@link withSymbolCodesRead} over each body of a set: a document's notes, its
 * header and footer bands, or its notes band's separators.
 *
 * @param bodies      The bodies, by id.
 * @param libreOffice Whether to set the runs by LibreOffice's script types.
 * @returns The same ids, each body with its codes read; the map itself when no
 *          body changed.
 */
export function withSymbolCodesReadOfEach<TKey extends string>(
  bodies: ReadonlyMap<TKey, ReadonlyArray<BodyElement>>,
  libreOffice = false,
): ReadonlyMap<TKey, ReadonlyArray<BodyElement>> {
  const filler = libreOffice ? LIBREOFFICE_CODES : CODES;
  let changed = false;
  const out = new Map<TKey, ReadonlyArray<BodyElement>>();
  for (const [id, body] of bodies) {
    const next = filler.body(body);
    if (next !== body) changed = true;
    out.set(id, next);
  }
  return changed ? out : bodies;
}

/**
 * {@link withSymbolCodesRead} over a document's review comments.
 *
 * @param comments    The comments, by id.
 * @param libreOffice Whether to set the runs by LibreOffice's script types.
 * @returns The same ids, each comment with its codes read; the map itself when
 *          no comment changed.
 */
export function withSymbolCodesReadInComments(
  comments: ReadonlyMap<string, Comment>,
  libreOffice = false,
): ReadonlyMap<string, Comment> {
  const filler = libreOffice ? LIBREOFFICE_CODES : CODES;
  let changed = false;
  const out = new Map<string, Comment>();
  for (const [id, comment] of comments) {
    const content = filler.body(comment.content);
    if (content !== comment.content) changed = true;
    out.set(id, content === comment.content ? comment : { ...comment, content });
  }
  return changed ? out : comments;
}

function named(name: string | undefined): name is string {
  return name !== undefined && name.trim() !== '';
}

/** One way of filling a body, with the objects it filled kept per input. */
interface Filler {
  readonly body: (body: ReadonlyArray<BodyElement>) => ReadonlyArray<BodyElement>;
  readonly run: (props: RunProperties) => RunProperties;
}

// One filled object per distinct input: the reader shares one resolved
// properties object across every run the cascade gave the same result. The
// filler with no substitute is shared by every document; one with a
// substitute lives as long as its substitute does.
const PLAIN = makeFiller(undefined);
const CODES = makeFiller(undefined, undefined, true);
const LIBREOFFICE_CODES = makeFiller(undefined, undefined, true, undefined, true);
const fillers = new WeakMap<
  WordFontSubstitute,
  {
    readonly boxes: WordFontSubstitute | undefined;
    readonly template: WordTemplateDefaults;
    readonly filler: Filler;
  }
>();

function fillerFor(
  substitute: WordFontSubstitute | undefined,
  boxes?: WordFontSubstitute,
  template?: WordTemplateDefaults,
): Filler {
  if (!substitute) return template ? makeFiller(undefined, undefined, false, template) : PLAIN;
  const hit = fillers.get(substitute);
  if (hit && hit.boxes === boxes && hit.template === template) return hit.filler;
  const filler = makeFiller(substitute, boxes, false, template);
  fillers.set(substitute, { boxes, template, filler });
  return filler;
}

function makeFiller(
  substitute: WordFontSubstitute | undefined,
  boxes?: WordFontSubstitute,
  codesOnly = false,
  template?: WordTemplateDefaults,
  libreOffice = false,
): Filler {
  const filledRuns = new WeakMap<RunProperties, RunProperties>();
  const filledParagraphs = new WeakMap<ParagraphProperties, ParagraphProperties>();

  const filledFamily = (family: FontFamilyMap | undefined): FontFamilyMap | undefined => {
    let out: { -readonly [K in keyof FontFamilyMap]: FontFamilyMap[K] } | undefined;
    for (const slot of FILLED_SLOTS) {
      const name = family?.[slot];
      // A slot no layer names is the template's where the package leaves its
      // run defaults out, a face Word may lack like any other.
      const own = template?.run?.fontFamily?.[slot];
      const face = named(name)
        ? substitute?.(name)
        : named(own)
          ? (substitute?.(own) ?? own)
          : WORD_DEFAULT_FONT;
      if (face === undefined || face === name) continue;
      out ??= { ...family };
      out[slot] = face;
    }
    // …and the East Asian one the template's theme names for the document's
    // East Asian language, where it names one.
    const ownEastAsia = template?.run?.fontFamily?.eastAsia;
    if (!named(family?.eastAsia) && named(ownEastAsia)) {
      out ??= { ...family };
      out.eastAsia = ownEastAsia;
    }
    // An eastAsia slot naming a font in another script than Latin that Word
    // lacks is set in the face Word substitutes, as the other slots are: Han
    // in 宋體-簡 is Yu Gothic's, in 微软雅黑-粗 Microsoft YaHei's, and Hangul
    // in 宋体-简 SimSun's Batang (our probes namedline1 and namedline3, 16.12).
    // A Latin name there keeps its own, which Word's fallbacks are read by
    // (see `wordEastAsianFace`).
    const eastAsia = family?.eastAsia;
    if (named(eastAsia) && !/^[\x20-\x7e]+$/.test(eastAsia)) {
      const face = substitute?.(eastAsia);
      if (face !== undefined && face !== eastAsia) {
        out ??= { ...family };
        out.eastAsia = face;
      }
    }
    return out;
  };

  // Of a run's text effects LibreOffice draws one, how far the page shows
  // through it, and that in its `w:color`: neither the fill's colour nor the
  // line round the letters, nor letters without a fill as such (our probe tof15
  // in LibreOffice 26.8). WordArt it does draw by them.
  let inWordArt = false;
  const plainRuns = new WeakMap<RunProperties, RunProperties>();
  const plainRun = (props: RunProperties): RunProperties => {
    const { textOutline, textAlpha, plainColor, ...rest } = props;
    if (textOutline === undefined && textAlpha === undefined && plainColor === undefined) {
      return props;
    }
    const hit = plainRuns.get(props);
    if (hit) return hit;
    const out: RunProperties = {
      ...rest,
      ...(textAlpha !== undefined && textAlpha > 0 ? { textAlpha } : {}),
      ...plainColor,
    };
    plainRuns.set(props, out);
    return out;
  };

  const fillRun = (props: RunProperties): RunProperties => {
    if (codesOnly) return libreOffice && !inWordArt ? plainRun(props) : props;
    const hit = filledRuns.get(props);
    if (hit) return hit;
    const family = filledFamily(props.fontFamily);
    let out = family ? { ...props, fontFamily: family } : props;
    if (out.fontSizeDefault === true) {
      // The size is Word's now, as if stated: the run is set in it, and a
      // second pass finds nothing left to fill.
      const { fontSizeDefault: _default, ...stated } = out;
      out = { ...stated, fontSizePt: template?.run?.fontSizePt ?? WORD_DEFAULT_FONT_SIZE_PT };
    }
    // Upright, leaning; its italic stated off twice over, so that the cascade,
    // which sets such a run's italic by its w:iCs, finds it so again.
    if (out.rtl === true && out.italic === true && wordLeansItalic(out.bidiLang)) {
      out = { ...out, italic: false, italicCs: false, italicShear: WORD_RTL_ITALIC_SHEAR };
    }
    filledRuns.set(props, out);
    return out;
  };

  const fillParagraph = (props: ParagraphProperties): ParagraphProperties => {
    const hit = filledParagraphs.get(props);
    if (hit) return hit;
    // §17.3.1.29 — the mark is a run of the cascade too, and an empty paragraph
    // stands as tall as its face.
    const mark = props.runProperties ? fillRun(props.runProperties) : undefined;
    let out = mark && mark !== props.runProperties ? { ...props, runProperties: mark } : props;
    // The space after and the line spacing no layer states (the cascade's
    // root marks them) are the template's where the package leaves its
    // paragraph defaults out; the template states nothing before. Stated now,
    // as a run's size is: a second pass finds nothing left to fill.
    const own = codesOnly ? undefined : template?.paragraph;
    const after = own?.spacingAfter !== undefined && props.spacingAfterDefault === true;
    const line = own?.spacingLine !== undefined && props.spacingLineDefault === true;
    if (after || line) {
      const { spacingAfterDefault: _after, spacingLineDefault: _line, ...stated } = out;
      out = {
        ...stated,
        ...(!after && props.spacingAfterDefault === true ? { spacingAfterDefault: true } : {}),
        ...(!line && props.spacingLineDefault === true ? { spacingLineDefault: true } : {}),
        ...(after ? { spacingAfter: own.spacingAfter } : {}),
        ...(line ? { spacingLine: own.spacingLine } : {}),
      };
    }
    filledParagraphs.set(props, out);
    return out;
  };

  const body = (elements: ReadonlyArray<BodyElement>): ReadonlyArray<BodyElement> =>
    mapShared(elements, visitElement);

  /** A drawing with the paragraph and the run it stands in filled. */
  function standsOn<T extends ImageBlock | ShapeBlock | ChartBlock>(drawing: T): T {
    const paragraphProperties = fillParagraph(drawing.paragraphProperties);
    const runProperties = drawing.runProperties && fillRun(drawing.runProperties);
    if (
      paragraphProperties === drawing.paragraphProperties &&
      runProperties === drawing.runProperties
    ) {
      return drawing;
    }
    return { ...drawing, paragraphProperties, ...(runProperties ? { runProperties } : {}) };
  }

  function visitElement(el: BodyElement): BodyElement {
    switch (el.kind) {
      case 'paragraph': {
        const paragraph = visitParagraph(el.paragraph);
        return paragraph === el.paragraph ? el : { ...el, paragraph };
      }
      case 'table': {
        const table = visitTable(el.table);
        return table === el.table ? el : { ...el, table };
      }
      case 'shape': {
        const shape = visitShape(el.shape);
        const own = standsOn(shape);
        return own === el.shape ? el : { ...el, shape: own };
      }
      case 'image': {
        const image = standsOn(el.image);
        return image === el.image ? el : { ...el, image };
      }
      case 'chart': {
        const chart = standsOn(el.chart);
        return chart === el.chart ? el : { ...el, chart };
      }
    }
  }

  // A bullet read again in the faces Word sets it in: the same text unless a
  // slot now names a symbol face or a face of boxes.
  const asCode = (name: string): boolean => boxes?.(name) !== undefined;
  const bullet = (run: Run, properties: RunProperties): string => {
    const code = run.listMarkerCode;
    if (code === undefined || substitute === undefined) return run.text;
    const before = bulletText(code, run.properties.fontFamily);
    const after = bulletText(code, properties.fontFamily, asCode);
    if (after === before || !run.text.startsWith(before)) return run.text;
    return after + run.text.slice(before.length);
  };

  // A run's text read in the symbol fonts its slots name now, Word's glyphs of
  // them (see `wordSymbolChar`), and the text it was read from where each
  // character read as one (see `Run.writtenAs`); `undefined` where none of it
  // reads otherwise. A slot standing in for another font reads further than
  // one the document names itself.
  const symbols = (
    run: Run,
    properties: RunProperties,
  ): { readonly text: string; readonly writtenAs?: string } | undefined => {
    const family = properties.fontFamily;
    if (!family || run.text === '' || run.symbolsRead === true || run.listMarker === true) {
      return undefined;
    }
    const complex = properties.rtl === true || properties.complexScript === true;
    let out = '';
    let read = false;
    let aligned = true;
    for (const ch of run.text) {
      const cp = ch.codePointAt(0) ?? 0;
      if (codesOnly && (cp < 0xf020 || cp > 0xf0ff)) {
        out += ch;
        continue;
      }
      const slot =
        properties.europeanNumber === true
          ? 'ascii'
          : fontSlotOf(cp, complex && properties.eastAsianNumber !== true);
      const face = family[slot];
      const drawn =
        face === undefined
          ? undefined
          : wordSymbolChar(cp, face, run.properties.fontFamily?.[slot] !== face);
      out += drawn ?? ch;
      if (drawn !== undefined) read = true;
      if (drawn !== undefined && [...drawn].length !== 1) aligned = false;
    }
    if (!read) return undefined;
    return aligned ? { text: out, writtenAs: run.text } : { text: out };
  };

  // §17.3.3.30 — a `w:sym` read as Unicode in a run that keeps its own faces
  // is set in the symbol face Word draws it in, on that face's line (our probe
  // symline1, 16.12): Wingdings' ● stood on the run's Calibri line, 14.65 pt
  // at 12 pt, where Word stands it on Wingdings', 13.32. Only the symbol
  // faces Word has: one it lacks would be its boxes.
  const inSymbolFace = (run: Run): RunProperties => {
    const face = run.symbolFont;
    if (face === undefined || wordMissingGlyphEm(face) === undefined) return run.properties;
    const now = run.properties.fontFamily;
    if (now?.ascii === face && now.hAnsi === face && now.eastAsia === face && now.cs === face) {
      return run.properties;
    }
    const fontFamily = { ascii: face, hAnsi: face, eastAsia: face, cs: face };
    return { ...run.properties, fontFamily };
  };

  // §17.3.3.30 — a `w:sym` is its own font's character whatever the run's
  // `w:hint` says (our probe hintline1, 16.12): Wingdings' smiley and Arial's
  // arrow in a run hinted eastAsia stood in Wingdings and Arial, where the
  // arrow typed beside them went to MS Mincho. Its run says `default`, over
  // any style's hint.
  const unhinted = (run: Run, props: RunProperties): RunProperties =>
    run.symbolsRead === true && props.fontHint !== 'default'
      ? { ...props, fontHint: 'default' }
      : props;

  function visitParagraph(p: Paragraph): Paragraph {
    const marked = codesOnly ? p.runs : withWordListMarkers(p.runs, p.properties.bidi === true);
    const filled = mapShared(marked, (run) => {
      const properties = fillRun(unhinted(run, inSymbolFace(run)));
      const read = symbols(run, properties);
      if (read !== undefined) return { ...run, properties, ...read, symbolsRead: true as const };
      const text = bullet(run, properties);
      if (properties === run.properties && text === run.text) return run;
      return { ...run, properties, text };
    });
    // Under 'libreoffice', each run cut and set by LibreOffice's script type
    // of its characters (see `withLibreOfficeScriptTypes`).
    const runs = !codesOnly
      ? withWordRtlNumbers(filled)
      : libreOffice
        ? withLibreOfficeScriptTypes(filled, p.properties.bidi === true)
        : filled;
    const properties = fillParagraph(p.properties);
    if (runs === p.runs && properties === p.properties) return p;
    return { ...p, runs, properties };
  }

  function visitTable(table: Table): Table {
    const rows = mapShared(table.rows, (row) => {
      const cells = mapShared(row.cells, (cell) => {
        const content = body(cell.content);
        return content === cell.content ? cell : { ...cell, content };
      });
      return cells === row.cells ? row : { ...row, cells };
    });
    return rows === table.rows ? table : { ...table, rows };
  }

  // Whether words of a box name a font Word would set in another.
  function namesLackingFont(content: ReadonlyArray<BodyElement>): boolean {
    return content.some((el) => {
      if (el.kind === 'table') {
        return el.table.rows.some((row) => row.cells.some((c) => namesLackingFont(c.content)));
      }
      if (el.kind !== 'paragraph') return false;
      return el.paragraph.runs.some((r) => {
        const { ascii, hAnsi } = r.properties.fontFamily ?? {};
        return (
          r.text.trim() !== '' &&
          [ascii, hAnsi].some((name) => named(name) && substitute?.(name) !== undefined)
        );
      });
    });
  }

  function visitShape(shape: ShapeBlock): ShapeBlock {
    const text = shape.text;
    const outer = inWordArt;
    inWordArt = text?.warp !== undefined;
    const content = text ? body(text.content) : undefined;
    inWordArt = outer;
    const children = shape.children
      ? mapShared(shape.children, (child) => {
          const next = visitShape(child.shape);
          return next === child.shape ? child : { ...child, shape: next };
        })
      : undefined;
    const newText =
      text && content && content !== text.content
        ? {
            ...text,
            content,
            ...(namesLackingFont(text.content) ? { inStandInFace: true as const } : {}),
          }
        : undefined;
    const newChildren = children !== shape.children ? children : undefined;
    if (!newText && !newChildren) return shape;
    return {
      ...shape,
      ...(newText ? { text: newText } : {}),
      ...(newChildren ? { children: newChildren } : {}),
    };
  }

  return { body, run: fillRun };
}

/** `items` mapped by `f`, or `items` itself when `f` gave every item back unchanged. */
function mapShared<T>(items: ReadonlyArray<T>, f: (item: T) => T): ReadonlyArray<T> {
  let out: Array<T> | undefined;
  for (const [i, item] of items.entries()) {
    const next = f(item);
    if (next !== item) out ??= items.slice(0, i);
    out?.push(next);
  }
  return out ?? items;
}
