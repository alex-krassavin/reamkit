// Style cascade resolver.
//
// ECMA-376 Part 1 §17.7.2 — order of resolution (lowest priority first):
//   1. Document defaults (docDefaults.rPrDefault / pPrDefault)
//   2. Paragraph style chain (resolved via basedOn) — runProperties become
//      the implicit default for runs in that paragraph; paragraphProperties
//      apply to the paragraph itself.
//   3. Character (run) style chain (basedOn) — runProperties only.
//   4. Direct properties on the paragraph / run.
//
// Higher priority overrides lower; an `undefined` field at the higher tier
// inherits from the lower one.

import type {
  BodyElement,
  FontFamilyMap,
  FrameProperties,
  LatinForm,
  Paragraph,
  ParagraphProperties,
  RunProperties,
  ScriptType,
  ShapeBlock,
  SpacingInLines,
  Style,
  StyleSheet,
  TabStop,
} from '@/core/document-model';

import type { Pt } from '@/core/ir';
import type {
  ResolvedParagraphProperties,
  ResolvedRunProperties,
} from '@/core/style-cascade/types';
import { pt } from '@/core/ir';
import { isTextFrame } from '@/core/style-cascade/text-frame';
import {
  DEFAULT_RESOLVED_PARAGRAPH,
  DEFAULT_RESOLVED_RUN,
  TEMPLATE_RESOLVED_PARAGRAPH,
} from '@/core/style-cascade/types';

interface StyleChainResult {
  readonly rPr: RunProperties;
  readonly pPr: ParagraphProperties;
}

/**
 * Null Object for {@link StyleSheet} — parsers fall back to it when a package has
 * no styles part, and grid-based formats (xlsx) render with it outright.
 */
export const EMPTY_STYLE_SHEET: StyleSheet = {
  defaultRunProperties: {},
  defaultParagraphProperties: {},
  styles: new Map(),
};

// The renderer resolves the same (run, paragraph) pair in several phases
// (font collection, tokenization, table measuring) — memoize by identity.
// Model objects are readonly and rebuilt per parse, and the outer key is the
// sheet itself, so entries can never leak across documents (oop-design §4.2).
const runCascadeCache = new WeakMap<
  StyleSheet,
  WeakMap<RunProperties, WeakMap<ParagraphProperties, ResolvedRunProperties>>
>();

/**
 * Whether a run asks for its pairs to be kerned: it is as large as the size it,
 * or a style under it, is kerned from (§21.1.2.3.9 `a:rPr@kern`, §17.3.2.19
 * `w:kern`). A size of 0 is none, as in Word (our probe kern1); of a slide's no
 * program was asked.
 *
 * @param run The run's resolved properties.
 */
export function asksForKerning(run: ResolvedRunProperties): boolean {
  const from = run.kerningMinPt ?? 0;
  return from > 0 && run.fontSizePt >= from;
}

/**
 * Whether a run of a Word document asks for the ligatures of its face
 * ([MS-DOCX] `w14:ligatures`): its standard ones, alone or with others. One
 * that states none, or `none`, has none in Word (our probe kern1), and neither
 * has any run of a document Word opens in its Compatibility Mode, one for a
 * version before 2013: Calibri's fi, ti and tt stay two letters each there under
 * every value there is (kern3a, mode 14), while its pairs are kerned.
 *
 * @param run               The run's resolved properties.
 * @param compatibilityMode The version of Word the document is for
 *                          (`FlowDoc.compatibilityMode`).
 */
export function asksForLigatures(
  run: ResolvedRunProperties,
  compatibilityMode: number | undefined,
): boolean {
  if ((compatibilityMode ?? 0) < 15) return false;
  return run.ligatures === 'all' || run.ligatures?.startsWith('standard') === true;
}

/**
 * Resolve a run's effective properties (ECMA-376 §17.7.2): document defaults →
 * paragraph-style run layer → run-style layer → direct run properties.
 * Memoized by the identity of `(sheet, runDirect, paragraphDirect)`.
 *
 * @param runDirect       The run's direct properties (its `styleId` drives the run-style layer).
 * @param paragraphDirect The owning paragraph's direct properties (its `styleId` drives the paragraph-style layer).
 * @param sheet           The stylesheet supplying defaults and style chains.
 */
export function resolveRunProperties(
  runDirect: RunProperties,
  paragraphDirect: ParagraphProperties,
  sheet: StyleSheet,
): ResolvedRunProperties {
  let bySheet = runCascadeCache.get(sheet);
  if (!bySheet) {
    bySheet = new WeakMap();
    runCascadeCache.set(sheet, bySheet);
  }
  let byRun = bySheet.get(runDirect);
  if (!byRun) {
    byRun = new WeakMap();
    bySheet.set(runDirect, byRun);
  }
  const hit = byRun.get(paragraphDirect);
  if (hit) return hit;
  const resolved = computeRunProperties(runDirect, paragraphDirect, sheet);
  byRun.set(paragraphDirect, resolved);
  return resolved;
}

/**
 * Resolve a paragraph mark's effective properties (§17.3.1.29, the `w:rPr` of
 * the `w:pPr`): a run's (see {@link resolveRunProperties}), set as a run marked
 * right to left where the paragraph is right to left (§17.3.1.6 `w:bidi`), bold,
 * italic and at the size its complex-script properties give. Word stands an
 * empty paragraph of a right-to-left paragraph on its mark's `w:szCs` whether
 * or not the mark is marked `w:rtl`: four of a mark of 7 pt and `w:szCs` 24
 * take 124.08 pt in Word for Mac, as four marked `w:rtl` take 124.32 (our probe
 * csm1, 20.12), where the paragraph's runs are set by their `w:sz` (csm2).
 *
 * LibreOffice sets a mark by the script of its text, as it sets every
 * character (see `withLibreOfficeScriptTypes`), and an empty paragraph has
 * none: it takes the script of LibreOffice's own language, Latin for an English
 * one, and the mark its `w:b`, `w:i`, `w:sz` and ascii face, marked `w:rtl` or
 * `w:cs` or not, in a `w:bidi` paragraph or not. The four empty paragraphs of
 * csm1 take 46.00 pt in LibreOffice 26.8 in every one of those, as unmarked
 * (21.12).
 *
 * @param markDirect      The mark's direct properties.
 * @param paragraphDirect The paragraph's direct properties.
 * @param sheet           The stylesheet supplying defaults and style chains.
 * @param byScript        Whether to set the mark as LibreOffice does, in its
 *   Latin form; Word's otherwise.
 * @returns The mark's resolved properties.
 */
export function resolveMarkProperties(
  markDirect: RunProperties,
  paragraphDirect: ParagraphProperties,
  sheet: StyleSheet,
  byScript = false,
): ResolvedRunProperties {
  const resolved = resolveRunProperties(markDirect, paragraphDirect, sheet);
  if (byScript) return withScriptType(resolved, 'latin');
  if (resolved.rtl || resolved.complexScript === true) return resolved;
  if (!resolveParagraphProperties(paragraphDirect, sheet).bidi) return resolved;
  const formed = withComplexScriptForm({ ...resolved, complexScript: true });
  if (formed.complexScript === resolved.complexScript) return formed;
  const { complexScript: _complex, ...rest } = formed;
  return resolved.complexScript === undefined
    ? rest
    : { ...rest, complexScript: resolved.complexScript };
}

function computeRunProperties(
  runDirect: RunProperties,
  paragraphDirect: ParagraphProperties,
  sheet: StyleSheet,
): ResolvedRunProperties {
  let acc = mergeRun(DEFAULT_RESOLVED_RUN, sheet.defaultRunProperties);
  // §17.7.2 — the table style sits between the document defaults and the
  // paragraph's own style, on the run side as on the paragraph side.
  if (paragraphDirect.inheritedRun) acc = mergeRun(acc, paragraphDirect.inheritedRun);

  // §17.7.4.17 — a paragraph that names no style is written in the DEFAULT
  // one, and its runs inherit that style's rPr exactly as the paragraph
  // inherits its pPr. Read as "no style at all", defaultStyle.docx set its
  // unstyled paragraph in 12pt body text where every reader uses the 28pt bold
  // of the Title style the file marks default.
  const styleId = paragraphDirect.styleId ?? defaultParagraphStyleId(sheet);
  if (styleId) {
    const chain = resolveStyleChain(styleId, sheet);
    const { fontSizePt, ...unsized } = chain.rPr;
    const yields =
      fontSizePt === 12 &&
      paragraphDirect.tableStyle !== undefined &&
      (paragraphDirect.inheritedRun?.fontSizePt ?? sheet.defaultRunProperties.fontSizePt) !==
        undefined &&
      yieldsToTableStyle(styleId, sheet, (style) => style.runProperties.fontSizePt);
    acc = mergeRun(acc, yields ? unsized : chain.rPr);
  }
  if (runDirect.styleId) {
    const chain = resolveStyleChain(runDirect.styleId, sheet);
    const under = acc.hidden === true;
    acc = mergeRun(acc, chain.rPr);
    // §17.7.3 — a toggle a paragraph's style and a run's both state is off:
    // text in a hidden character style shows in a paragraph of a hidden
    // paragraph style (Word for Mac, our probe vb, 22.12).
    if (under && chain.rPr.hidden === true) acc = mergeRun(acc, { hidden: false });
  }
  return withComplexScriptForm(withoutEmptyFontSlots(mergeRun(acc, runDirect)));
}

// §17.3.2.2 `w:bCs`, §17.3.2.17 `w:iCs`, §17.3.2.39 `w:szCs` — Word sets a run
// marked right to left or complex script (`w:rtl`, `w:cs`) bold, italic and at
// the size these give, every character of it, its Latin and its digits as well
// as its Arabic, and its `w:b`, `w:i` and `w:sz` play no part; a run marked
// neither is set by those, its Arabic and Hebrew too (our probe cs1, Word for
// Mac, 20.12). An unstated `w:bCs` or `w:iCs` is off whatever `w:b` and `w:i`
// say, at any layer: a paragraph style's `w:b` leaves such a run upright and
// regular, its `w:bCs` sets it bold. An unstated `w:szCs` is 10 pt whatever
// `w:sz` says, 12 in a package that writes no `w:rPrDefault` (cs2a, cs2b,
// cs2c); the Word readers state that size at the root of their cascade, so
// a run of any other source, which states none, keeps its own. Set so, a run
// resolves to itself again.
//
// LibreOffice goes by the letters instead: an Arabic or Hebrew letter takes the
// complex-script properties whatever its run says, and a Latin one takes
// `w:b`, `w:i` and `w:sz` in a `w:rtl` run too (cs1); the two agree on the
// Arabic of a right-to-left run, the most of what such runs hold. A run
// LibreOffice's script type is stated for is set by that (see
// `RunProperties.scriptType`), and a run set so keeps the `w:b`, `w:i` and
// `w:sz` it no longer shows (`RunProperties.latinForm`), which its Latin
// letters take there.
function withComplexScriptForm(r: ResolvedRunProperties): ResolvedRunProperties {
  const size = r.fontSizeCsPt;
  const complex =
    r.scriptType === undefined ? r.rtl || r.complexScript === true : r.scriptType === 'complex';
  if (size === undefined || !complex) return r;
  const bold = r.boldCs === true;
  const italic = r.italicCs === true;
  if (bold === r.bold && italic === r.italic && size === r.fontSizePt && !r.fontSizeDefault) {
    return r;
  }
  const { fontSizeDefault: _default, ...stated } = r;
  const latinForm: LatinForm = r.latinForm ?? {
    bold: r.bold,
    italic: r.italic,
    fontSizePt: r.fontSizePt,
    ...(r.fontSizeDefault === true ? { fontSizeDefault: true } : {}),
  };
  return { ...stated, bold, italic, fontSizePt: size, latinForm };
}

/**
 * A Word run's resolved properties as LibreOffice sets characters of the
 * script type given (see `RunProperties.scriptType`): a complex one in its
 * `w:bCs`, `w:iCs` and `w:szCs`, a Latin or East Asian one in its `w:b`,
 * `w:i` and `w:sz`, whether or not it is marked `w:rtl` or `w:cs`. Set so, it
 * resolves to itself again.
 *
 * @param r    The run's resolved properties.
 * @param type The script type.
 * @returns The properties set so; `r` itself where they are already.
 */
export function withScriptType(r: ResolvedRunProperties, type: ScriptType): ResolvedRunProperties {
  if (r.scriptType === type) return r;
  const latin = r.latinForm;
  const { fontSizeDefault: _default, ...rest } = r;
  const own: ResolvedRunProperties =
    latin === undefined
      ? r
      : {
          ...rest,
          bold: latin.bold,
          italic: latin.italic,
          fontSizePt: latin.fontSizePt,
          ...(latin.fontSizeDefault === true ? { fontSizeDefault: true } : {}),
        };
  return withComplexScriptForm({ ...own, scriptType: type });
}

// §17.3.2.26 — a layer that points a font slot at a theme font the document
// leaves empty states the slot as '' (see rFontsSlotFont): the merge lets it
// hide what the layers below name, as Word does, and here the slot leaves the
// cascade unnamed, the application's to fill (withWordDefaultFont). An eastAsia
// slot so stated is marked: Word does not set its text as where no layer
// states the slot (see `eastAsiaEmpty`).
function withoutEmptyFontSlots(r: ResolvedRunProperties): ResolvedRunProperties {
  const f = r.fontFamily;
  if (f.ascii !== '' && f.hAnsi !== '' && f.eastAsia !== '' && f.cs !== '') return r;
  const named = (name: string | undefined): name is string => name !== undefined && name !== '';
  const fontFamily: FontFamilyMap = {
    ...(named(f.ascii) ? { ascii: f.ascii } : {}),
    ...(named(f.hAnsi) ? { hAnsi: f.hAnsi } : {}),
    ...(named(f.eastAsia) ? { eastAsia: f.eastAsia } : {}),
    ...(named(f.cs) ? { cs: f.cs } : {}),
  };
  return f.eastAsia === '' ? { ...r, fontFamily, eastAsiaEmpty: true } : { ...r, fontFamily };
}

// Paragraph-side memo, the symmetric half of runCascadeCache: keyed by the
// direct-properties object identity. Producers that share properties objects
// across paragraphs (the xlsx grid mapper) collapse to one resolved object
// per distinct input instead of one per paragraph.
const paragraphCascadeCache = new WeakMap<
  StyleSheet,
  WeakMap<ParagraphProperties, ResolvedParagraphProperties>
>();

/**
 * Resolve a paragraph's effective properties (ECMA-376 §17.7.2): document
 * defaults → paragraph-style chain → direct properties. Memoized by the
 * identity of `(sheet, paragraphDirect)`.
 *
 * @param paragraphDirect The paragraph's direct properties (its `styleId` drives the style chain).
 * @param sheet           The stylesheet supplying defaults and style chains.
 */
export function resolveParagraphProperties(
  paragraphDirect: ParagraphProperties,
  sheet: StyleSheet,
): ResolvedParagraphProperties {
  let bySheet = paragraphCascadeCache.get(sheet);
  if (!bySheet) {
    bySheet = new WeakMap();
    paragraphCascadeCache.set(sheet, bySheet);
  }
  const hit = bySheet.get(paragraphDirect);
  if (hit) return hit;
  const resolved = computeParagraphProperties(paragraphDirect, sheet);
  bySheet.set(paragraphDirect, resolved);
  return resolved;
}

function computeParagraphProperties(
  paragraphDirect: ParagraphProperties,
  sheet: StyleSheet,
): ResolvedParagraphProperties {
  // A package that leaves its paragraph defaults out has the root mark the
  // spacing it gives, for the profile that sets Word's template's instead.
  const root = sheet.wordTemplate?.paragraph
    ? TEMPLATE_RESOLVED_PARAGRAPH
    : DEFAULT_RESOLVED_PARAGRAPH;
  let acc = mergePar(root, sheet.defaultParagraphProperties);
  // §17.7.2 — the table style ranks between the document defaults and the
  // paragraph's own style. Applied over the style instead, a table style's
  // `w:spacing` overruled the heading the cell is written in: tdf119054.docx
  // sets 18pt after every Heading 2 and its table style sets none, and we
  // packed the headings together.
  // The mark's own formatting comes from the same layer: an empty cell has
  // nothing but its mark, and the row is as tall as the mark is
  // (conditionalstyles-tbllook.docx sets its first column in 36pt).
  if (paragraphDirect.tableStyle ?? paragraphDirect.inheritedRun) {
    acc = mergePar(acc, {
      ...paragraphDirect.tableStyle,
      ...(paragraphDirect.inheritedRun ? { runProperties: paragraphDirect.inheritedRun } : {}),
    });
  }
  // §17.7.4.17 `w:default="1"` — the style a paragraph that names none is
  // written in. Skipping it left such a paragraph with the document defaults
  // alone: Bug51170.docx sets ten points after every paragraph in its Normal
  // style, and reading none of it packed a seven-page deed into four.
  const styleId = paragraphDirect.styleId ?? defaultParagraphStyleId(sheet);
  if (styleId) {
    const { pPr } = resolveStyleChain(styleId, sheet);
    const { alignment, ...unaligned } = pPr;
    const yields =
      alignment === 'left' &&
      paragraphDirect.tableStyle !== undefined &&
      yieldsToTableStyle(styleId, sheet, (style) => style.paragraphProperties.alignment);
    acc = mergePar(acc, yields ? unaligned : pPr);
  }
  const merged = mergePar(acc, paragraphDirect);
  // §17.3.1.31 — a layer whose shading paints nothing took the style's away;
  // what it leaves is no shading at all.
  const shaded: ResolvedParagraphProperties =
    merged.shading?.colorHex === 'auto' ? withoutShading(merged) : merged;
  // §17.3.1.11 — nor is a frame that makes none, whichever way it is read.
  const { frame, ...unframed } = shaded;
  const resolved: ResolvedParagraphProperties =
    frame === undefined || paragraphDirect.frame !== undefined
      ? frame && !isTextFrame(frame) && !isTextFrame(frame, true)
        ? unframed
        : shaded
      : isTextFrame(frame)
        ? { ...shaded, frame: { ...frame, fromStyle: true } }
        : unframed;
  // A built-in heading style fixes the level of every paragraph written in it
  // (see `Style.builtInOutlineLevel`): Word reads a Heading 2 paragraph whose
  // own `w:outlineLvl` says body text as level 2 all the same.
  const fixed = styleId !== undefined ? sheet.styles.get(styleId)?.builtInOutlineLevel : undefined;
  const spaced = sheet.statesSpacing === true ? withStatedSpacing(resolved) : resolved;
  return fixed !== undefined && spaced.outlineLevel !== fixed
    ? { ...spaced, outlineLevel: fixed }
    : spaced;
}

/** A line a space is stated in, where no grid gives another (see {@link SpacingInLines}). */
const SPACING_LINE_PT = 12;

/**
 * A space stated in lines, over the one a layer below states.
 *
 * @param own    The lines this layer states.
 * @param length The length it states beside them.
 * @param below  The layer below's.
 * @param stated The length that stands where no lines do.
 */
function spacingInLines(
  own: SpacingInLines | undefined,
  length: Pt | undefined,
  below: SpacingInLines | undefined,
  stated: Pt,
): SpacingInLines | undefined {
  const lines = own ?? below;
  if (!lines) return undefined;
  const inOwn = own && pt((own.hundredths / 100) * SPACING_LINE_PT);
  const byLength = own?.byLength ?? length ?? inOwn ?? below?.byLength ?? stated;
  return { hundredths: lines.hundredths, byLength };
}

/** What a space stated in lines comes to with a line `linePt` high; none for 0 lines. */
export function lengthOfLines(
  lines: SpacingInLines | undefined,
  linePt: number = SPACING_LINE_PT,
): Pt | undefined {
  return lines && lines.hundredths > 0 ? pt((lines.hundredths / 100) * linePt) : undefined;
}

/** The lengths stated in place of the automatic spaces (see `StyleSheet.statesSpacing`). */
function withStatedSpacing(p: ResolvedParagraphProperties): ResolvedParagraphProperties {
  const { spacingBeforeAuto, spacingAfterAuto, ...own } = p;
  if (spacingBeforeAuto === undefined && spacingAfterAuto === undefined) return p;
  const { spacingBeforeLines, spacingBeforeStated, spacingAfterLines, spacingAfterStated } = own;
  return {
    ...own,
    spacingBefore: lengthOfLines(spacingBeforeLines) ?? spacingBeforeStated ?? p.spacingBefore,
    spacingAfter: lengthOfLines(spacingAfterLines) ?? spacingAfterStated ?? p.spacingAfter,
    ...(spacingBeforeAuto !== undefined ? { spacingBeforeAutoIdle: true } : {}),
    ...(spacingAfterAuto !== undefined ? { spacingAfterAutoIdle: true } : {}),
  };
}

/**
 * §17.3.1.11 — a `w:framePr` over the one it inherits: Word takes each attribute
 * by itself, a place (`w:x` or `w:xAlign`, `w:y` or `w:yAlign`) and a height
 * with its rule as one (for Mac, our probe tez, 19 cases in modes 14 and 15).
 * So does LibreOffice.
 */
function mergedFrame(
  base: FrameProperties | undefined,
  over: FrameProperties | undefined,
): FrameProperties | undefined {
  if (!base || !over) return over ?? base;
  const { xPt, xAlign, yPt, yAlign, heightPt, heightRule, ...rest } = base;
  const across = over.xPt === undefined && over.xAlign === undefined;
  const down = over.yPt === undefined && over.yAlign === undefined;
  return {
    ...rest,
    ...(across && xPt !== undefined ? { xPt } : {}),
    ...(across && xAlign !== undefined ? { xAlign } : {}),
    ...(down && yPt !== undefined ? { yPt } : {}),
    ...(down && yAlign !== undefined ? { yAlign } : {}),
    ...(over.heightPt === undefined && heightPt !== undefined ? { heightPt } : {}),
    ...(over.heightPt === undefined && heightRule !== undefined ? { heightRule } : {}),
    ...over,
  };
}

/** `p` with no shading (see `ParagraphProperties.shading`). */
function withoutShading(p: ResolvedParagraphProperties): ResolvedParagraphProperties {
  const { shading: _none, ...rest } = p;
  return rest;
}

/**
 * §17.6.8 — the run Word prints a section's line numbers as: its built-in
 * "line number" character style (known by its name, whatever its id) over the
 * default paragraph style and the document defaults. Measured in Word for Mac:
 * the numbers of a Courier 24 line, of an Arial 8 line and of a line in a
 * paragraph style of its own are all set in Normal's 14 pt Georgia; a "line
 * number" style naming 8 pt Courier New sets them in that; a Normal naming
 * nothing leaves them to the defaults' 11 pt Verdana.
 *
 * @param sheet The document's styles.
 * @returns The resolved run.
 */
export function resolveLineNumberRun(sheet: StyleSheet): ResolvedRunProperties {
  let styleId: string | undefined;
  for (const style of sheet.styles.values()) {
    if (style.type === 'character' && style.name?.trim().toLowerCase() === 'line number') {
      styleId = style.id;
    }
  }
  return resolveRunProperties(styleId !== undefined ? { styleId } : {}, {}, sheet);
}

/** The id of the `w:default="1"` paragraph style, cached per sheet. */
const defaultParagraphStyleCache = new WeakMap<StyleSheet, string | null>();

export function defaultParagraphStyleId(sheet: StyleSheet): string | undefined {
  const hit = defaultParagraphStyleCache.get(sheet);
  if (hit !== undefined) return hit ?? undefined;
  // §17.7.4.17 — a document may mark several styles default, and the LAST one
  // wins. defaultStyle.docx marks both Normal and Title, and taking the first
  // set its unstyled paragraph in body text where every reader sets it in the
  // title's 28pt bold.
  let found: string | null = null;
  for (const style of sheet.styles.values()) {
    if (style.type === 'paragraph' && style.isDefault) found = style.id;
  }
  defaultParagraphStyleCache.set(sheet, found);
  return found ?? undefined;
}

/**
 * Whether what a paragraph's style says of a property is the default style's
 * word, in a document where that gives way under a table's style (see
 * `StyleSheet.tableStyleOverNormal`).
 *
 * @param styleId The paragraph's style.
 * @param sheet   The document's styles.
 * @param stated  What a style itself states of the property.
 */
function yieldsToTableStyle(
  styleId: string,
  sheet: StyleSheet,
  stated: (style: Style) => unknown,
): boolean {
  if (sheet.tableStyleOverNormal !== true) return false;
  const visited = new Set<string>();
  let cursor: string | undefined = styleId;
  while (cursor && !visited.has(cursor)) {
    visited.add(cursor);
    const style = sheet.styles.get(cursor);
    if (!style) return false;
    if (stated(style) !== undefined) return cursor === defaultParagraphStyleId(sheet);
    cursor = style.basedOn;
  }
  return false;
}

function resolveStyleChain(styleId: string, sheet: StyleSheet): StyleChainResult {
  const chain: Array<{ rPr: RunProperties; pPr: ParagraphProperties }> = [];
  const visited = new Set<string>();
  let cursor: string | undefined = styleId;
  while (cursor && !visited.has(cursor)) {
    visited.add(cursor);
    const style = sheet.styles.get(cursor);
    if (!style) break;
    chain.unshift({ rPr: style.runProperties, pPr: style.paragraphProperties });
    cursor = style.basedOn;
  }
  let rPr: RunProperties = {};
  let pPr: ParagraphProperties = {};
  for (const link of chain) {
    rPr = mergeRunPartial(rPr, link.rPr);
    pPr = mergeParPartial(pPr, link.pPr);
  }
  return { rPr, pPr };
}

function mergeRun(base: ResolvedRunProperties, override: RunProperties): ResolvedRunProperties {
  const lang = override.lang ?? base.lang;
  const eastAsianLang = override.eastAsianLang ?? base.eastAsianLang;
  const bidiLang = override.bidiLang ?? base.bidiLang;
  const hint = override.fontHint ?? base.fontHint;
  const scriptRise = override.verticalAlign !== undefined ? override.scriptRise : base.scriptRise;
  const scriptType = override.scriptType ?? base.scriptType;
  const latinForm = override.latinForm ?? base.latinForm;
  const textOutline = override.textOutline ?? base.textOutline;
  const letterShadow = override.letterShadow ?? base.letterShadow;
  // Two lines through the words that a layer takes away again leave none.
  const undone = override.doubleStrike === false && base.doubleStrike === true;
  const doubleStrike = override.doubleStrike ?? base.doubleStrike;
  // §17.3.2.38 — whether the size is the root's goes with it, as with the
  // automatic colour: a layer that states a size says it is not.
  const sizeDefault =
    override.fontSizePt !== undefined ? override.fontSizeDefault : base.fontSizeDefault;
  const fontFamily = mergeFontFamily(base.fontFamily, override.fontFamily);
  // §17.3.2.26 — an eastAsia slot stated empty stays so until a layer names it.
  const eastAsiaEmpty =
    fontFamily.eastAsia === undefined &&
    (override.fontFamily?.eastAsia !== undefined
      ? override.eastAsiaEmpty
      : (override.eastAsiaEmpty ?? base.eastAsiaEmpty)) === true;
  return {
    bold: override.bold ?? base.bold,
    italic: override.italic ?? base.italic,
    underline: override.underline ?? base.underline,
    ...((override.underlineColorHex ?? base.underlineColorHex)
      ? { underlineColorHex: override.underlineColorHex ?? base.underlineColorHex }
      : {}),
    ...(override.accountsUnderlinePt !== undefined
      ? { accountsUnderlinePt: override.accountsUnderlinePt }
      : {}),
    strike: override.strike ?? (base.strike && !undone),
    ...(doubleStrike === true ? { doubleStrike } : {}),
    caps: override.caps ?? base.caps,
    smallCaps: override.smallCaps ?? base.smallCaps,
    ...((override.hidden ?? base.hidden) === true ? { hidden: true } : {}),
    ...((override.webHidden ?? base.webHidden) === true ? { webHidden: true } : {}),
    ...((override.specVanish ?? base.specVanish) === true ? { specVanish: true } : {}),
    fontSizePt: override.fontSizePt ?? base.fontSizePt,
    ...(sizeDefault === true ? { fontSizeDefault: true } : {}),
    colorHex: override.colorHex ?? base.colorHex,
    // §17.3.2.6 — whether that colour is the automatic one goes with it: a
    // layer that states a colour states which (see `RunProperties.colorAuto`).
    ...((override.colorHex !== undefined ? override.colorAuto : base.colorAuto) === true
      ? { colorAuto: true }
      : {}),
    ...textFillOver(base, override),
    fontFamily,
    ...(eastAsiaEmpty ? { eastAsiaEmpty: true } : {}),
    ...(hint === 'eastAsia' || hint === 'cs' ? { fontHint: hint } : {}),
    verticalAlign: override.verticalAlign ?? base.verticalAlign,
    // …and its distance goes with it: a layer that states one states both.
    ...(scriptRise !== undefined ? { scriptRise } : {}),
    ...((override.raisePt ?? base.raisePt) !== undefined
      ? { raisePt: override.raisePt ?? base.raisePt }
      : {}),
    rtl: override.rtl ?? base.rtl,
    ...((override.complexScript ?? base.complexScript) === true ? { complexScript: true } : {}),
    ...((override.boldCs ?? base.boldCs) !== undefined
      ? { boldCs: override.boldCs ?? base.boldCs }
      : {}),
    ...((override.italicCs ?? base.italicCs) !== undefined
      ? { italicCs: override.italicCs ?? base.italicCs }
      : {}),
    ...((override.fontSizeCsPt ?? base.fontSizeCsPt) !== undefined
      ? { fontSizeCsPt: override.fontSizeCsPt ?? base.fontSizeCsPt }
      : {}),
    ...((override.italicShear ?? base.italicShear) !== undefined
      ? { italicShear: override.italicShear ?? base.italicShear }
      : {}),
    ...((override.europeanNumber ?? base.europeanNumber) === true ? { europeanNumber: true } : {}),
    ...((override.eastAsianNumber ?? base.eastAsianNumber) === true
      ? { eastAsianNumber: true }
      : {}),
    ...(scriptType !== undefined ? { scriptType } : {}),
    ...(latinForm !== undefined ? { latinForm } : {}),
    ...(lang !== undefined ? { lang } : {}),
    ...(eastAsianLang !== undefined ? { eastAsianLang } : {}),
    ...(bidiLang !== undefined ? { bidiLang } : {}),
    ...((override.shadingColorHex ?? base.shadingColorHex) !== undefined
      ? { shadingColorHex: override.shadingColorHex ?? base.shadingColorHex }
      : {}),
    ...((override.highlightColorHex ?? base.highlightColorHex) !== undefined
      ? { highlightColorHex: override.highlightColorHex ?? base.highlightColorHex }
      : {}),
    ...(textOutline !== undefined && textOutline.widthPt > 0 ? { textOutline } : {}),
    ...(letterShadow !== undefined ? { letterShadow } : {}),
    ...((override.letterSpacingPt ?? base.letterSpacingPt) !== undefined
      ? { letterSpacingPt: override.letterSpacingPt ?? base.letterSpacingPt }
      : {}),
    ...((override.widthScale ?? base.widthScale) !== undefined
      ? { widthScale: override.widthScale ?? base.widthScale }
      : {}),
    ...((override.kerningMinPt ?? base.kerningMinPt) !== undefined
      ? { kerningMinPt: override.kerningMinPt ?? base.kerningMinPt }
      : {}),
    ...((override.ligatures ?? base.ligatures) !== undefined
      ? { ligatures: override.ligatures ?? base.ligatures }
      : {}),
    ...(override.letterForms || base.letterForms
      ? { letterForms: { ...base.letterForms, ...override.letterForms } }
      : {}),
  };
}

/**
 * §17.3.1.37 — the stops a layer leaves a paragraph with: its own join the
 * ones it inherits, one at the same place replacing the inherited one, and a
 * `clear` stop (§17.18.90) takes an inherited one away. Word writes `clear`
 * for exactly that: FDO77715.docx's Header style sets a centre stop at 4680
 * twips and a right one at 9360, and its header paragraphs clear 9360 and set
 * a right stop at 10440, keeping the centre one. Replaced whole, the centre
 * stop was lost, and the first of the two tabs between the halves of the
 * header ran to the right stop and left the second none on the line.
 *
 * A paragraph that holds a `w:ptab` keeps its own stops alone: the absolute
 * tab is carried as a stop of the paragraph's (see `collectPositionTabs`),
 * and it reaches for the edge or the middle of the column whatever stops the
 * style sets.
 */
function mergeTabs(
  inherited: ReadonlyArray<TabStop>,
  own: ReadonlyArray<TabStop> | undefined,
  cleared: ReadonlyArray<number> | undefined,
): ReadonlyArray<TabStop> {
  if (own === undefined && cleared === undefined) return inherited;
  if (own?.some((t) => t.relativeTo !== undefined) === true) return own;
  const at = (p: number) => (t: TabStop) => Math.abs(t.positionPt - p) < 0.01;
  const gone = [...(cleared ?? []), ...(own ?? []).map((t) => t.positionPt)];
  return [...inherited.filter((t) => !gone.some((p) => at(p)(t))), ...(own ?? [])].sort(
    (a, b) => a.positionPt - b.positionPt,
  );
}

function mergePar(
  base: ResolvedParagraphProperties,
  override: ParagraphProperties,
): ResolvedParagraphProperties {
  // outlineLevel / styleId are optional (most paragraphs have neither); carry
  // the higher-priority one through, omitting the key entirely when undefined
  // (exactOptionalPropertyTypes).
  const outlineLevel = override.outlineLevel ?? base.outlineLevel;
  const styleId = override.styleId ?? base.styleId;
  // §17.9.4 — a `w:numPr` naming only a LEVEL keeps the instance it inherits
  // and changes the level alone (Word's Heading 2 is based on Heading 1 and
  // says exactly that).
  const numbering =
    override.numbering ??
    (override.numberingLevel !== undefined && base.numbering !== undefined
      ? { ...base.numbering, ilvl: override.numberingLevel }
      : base.numbering);
  // The paragraph mark's own formatting: the higher-priority one wins whole,
  // the way a paragraph's tabs do.
  const runProperties = override.runProperties ?? base.runProperties;
  const frame = mergedFrame(base.frame, override.frame);
  const sectionBreak = override.sectionBreak ?? base.sectionBreak;
  const textDirection = override.textDirection ?? base.textDirection;
  const snapToGrid = override.snapToGrid ?? base.snapToGrid;
  const spaceBesideLatin = override.spaceBesideLatin ?? base.spaceBesideLatin;
  const spaceBesideDigits = override.spaceBesideDigits ?? base.spaceBesideDigits;
  const suppressLineNumbers = override.suppressLineNumbers ?? base.suppressLineNumbers;
  const defaultTabStopPt = override.defaultTabStopPt ?? base.defaultTabStopPt;
  // §17.3.1.33 — the automatic space before (after) and the stated one beside it
  // are inherited apart, and the automatic one beats the stated whichever layer
  // each comes from, until a layer turns it off.
  const beforeIdle = override.spacingBeforeAutoIdle ?? base.spacingBeforeAutoIdle;
  const afterIdle = override.spacingAfterAutoIdle ?? base.spacingAfterAutoIdle;
  const beforeAuto = (override.spacingBeforeAuto ?? base.spacingBeforeAuto) || undefined;
  const afterAuto = (override.spacingAfterAuto ?? base.spacingAfterAuto) || undefined;
  const before = override.spacingBefore ?? base.spacingBeforeStated ?? base.spacingBefore;
  const after = override.spacingAfter ?? base.spacingAfterStated ?? base.spacingAfter;
  const beforeLines = spacingInLines(
    override.spacingBeforeLines,
    override.spacingBefore,
    base.spacingBeforeLines,
    before,
  );
  const afterLines = spacingInLines(
    override.spacingAfterLines,
    override.spacingAfter,
    base.spacingAfterLines,
    after,
  );
  // Whether the space after (the line spacing) is still the root's: the layer
  // that states it says, as for a run's size.
  const afterStated =
    (override.spacingAfterAuto || (override.spacingAfterLines ?? override.spacingAfter)) !==
    undefined;
  const afterDefault = afterStated ? override.spacingAfterDefault : base.spacingAfterDefault;
  const lineDefault =
    override.spacingLine !== undefined ? override.spacingLineDefault : base.spacingLineDefault;
  return {
    alignment: override.alignment ?? base.alignment,
    spacingBefore: beforeAuto ?? lengthOfLines(beforeLines) ?? before,
    spacingAfter: afterAuto ?? lengthOfLines(afterLines) ?? after,
    spacingLine: override.spacingLine ?? base.spacingLine,
    spacingLineRule: override.spacingLineRule ?? base.spacingLineRule,
    indentLeft: override.indentLeft ?? base.indentLeft,
    indentRight: override.indentRight ?? base.indentRight,
    indentFirstLine: override.indentFirstLine ?? base.indentFirstLine,
    pageBreakBefore: override.pageBreakBefore ?? base.pageBreakBefore,
    keepNext: override.keepNext ?? base.keepNext,
    keepLines: override.keepLines ?? base.keepLines,
    widowControl: override.widowControl ?? base.widowControl,
    contextualSpacing: override.contextualSpacing ?? base.contextualSpacing,
    tabs: mergeTabs(base.tabs, override.tabs, override.tabsCleared),
    bidi: override.bidi ?? base.bidi,
    // …and so does a paragraph's own border set (§17.3.1.24).
    ...((override.borders ?? base.borders) ? { borders: override.borders ?? base.borders } : {}),
    ...((override.shading ?? base.shading) ? { shading: override.shading ?? base.shading } : {}),
    ...(outlineLevel !== undefined ? { outlineLevel } : {}),
    ...(styleId !== undefined ? { styleId } : {}),
    ...(numbering !== undefined ? { numbering } : {}),
    ...(runProperties !== undefined ? { runProperties } : {}),
    ...(frame !== undefined ? { frame } : {}),
    ...(sectionBreak !== undefined ? { sectionBreak } : {}),
    ...(textDirection !== undefined ? { textDirection } : {}),
    ...(snapToGrid !== undefined ? { snapToGrid } : {}),
    ...(spaceBesideLatin !== undefined ? { spaceBesideLatin } : {}),
    ...(spaceBesideDigits !== undefined ? { spaceBesideDigits } : {}),
    ...(suppressLineNumbers !== undefined ? { suppressLineNumbers } : {}),
    ...(defaultTabStopPt !== undefined ? { defaultTabStopPt } : {}),
    ...(beforeAuto !== undefined ? { spacingBeforeAuto: beforeAuto } : {}),
    ...(afterAuto !== undefined ? { spacingAfterAuto: afterAuto } : {}),
    ...(beforeLines ? { spacingBeforeLines: beforeLines } : {}),
    ...(afterLines ? { spacingAfterLines: afterLines } : {}),
    ...((beforeAuto ?? beforeLines) !== undefined ? { spacingBeforeStated: before } : {}),
    ...((afterAuto ?? afterLines) !== undefined ? { spacingAfterStated: after } : {}),
    ...(beforeIdle === true ? { spacingBeforeAutoIdle: true } : {}),
    ...(afterIdle === true ? { spacingAfterAutoIdle: true } : {}),
    ...(afterDefault === true ? { spacingAfterDefault: true } : {}),
    ...(lineDefault === true ? { spacingLineDefault: true } : {}),
  };
}

/**
 * What is painted behind a run's glyphs: its highlight (§17.3.2.15), which
 * shows over its shading, else its shading (§17.3.2.32).
 *
 * @param r The run's resolved properties.
 * @returns The 6-hex colour, or `undefined` when nothing is painted.
 */
export function runBackgroundHex(r: ResolvedRunProperties): string | undefined {
  return r.highlightColorHex ?? r.shadingColorHex;
}

/**
 * Lay one layer of run properties over another (§17.7.2): each property the
 * higher layer states wins, and each slot of its `w:rFonts` on its own.
 *
 * @param base     The lower layer.
 * @param override The higher layer.
 * @returns The two as one layer.
 */
export function mergeRunPartial(base: RunProperties, override: RunProperties): RunProperties {
  let out = copyDefined(base, override);
  // A colour and whether it is the automatic one are one property: a layer
  // that states the first states the second, and its silence on it is "no".
  if (override.colorHex !== undefined && override.colorAuto !== true && out.colorAuto === true) {
    const { colorAuto: _auto, ...rest } = out;
    out = rest;
  }
  // …and so are a colour and the fill that was in its place.
  if ((out.textAlpha ?? out.plainColor ?? out.textGradient) !== undefined) {
    const { textAlpha: _alpha, plainColor: _plain, textGradient: _sweep, ...rest } = out;
    out = { ...rest, ...textFillOver(base, override) };
  }
  // So are a size and whether it is the root's: a list level's `w:sz` over a
  // resolved mark that states none is a stated size.
  if (
    override.fontSizePt !== undefined &&
    override.fontSizeDefault !== true &&
    out.fontSizeDefault === true
  ) {
    const { fontSizeDefault: _default, ...rest } = out;
    out = rest;
  }
  const fontFamily = mergeFontFamily(base.fontFamily, override.fontFamily);
  return fontFamily === undefined || fontFamily === out.fontFamily ? out : { ...out, fontFamily };
}

// [MS-DOCX] `w14:textFill` — the letters' fill is drawn over their `w:color`, but
// a `w:color` nearer the run is over a fill further off: a run stated red in a
// style that fills green is red in Word, and one that states neither is green
// (our probe tof15, 20 to 22).
function textFillOver(
  base: RunProperties,
  override: RunProperties,
): Pick<RunProperties, 'textAlpha' | 'plainColor' | 'textGradient'> {
  const colored = override.colorHex !== undefined;
  const textAlpha = override.textAlpha ?? (colored ? undefined : base.textAlpha);
  const textGradient = override.textGradient ?? (colored ? undefined : base.textGradient);
  const { colorHex, colorAuto } = base;
  const under =
    base.plainColor ??
    (colorHex !== undefined ? { colorHex, ...(colorAuto === true ? { colorAuto } : {}) } : {});
  const plainColor =
    override.plainColor === undefined
      ? colored
        ? undefined
        : base.plainColor
      : (override.plainColor.colorHex ?? override.plainColor.textAlpha) !== undefined
        ? override.plainColor
        : under;
  return {
    ...(textAlpha !== undefined ? { textAlpha } : {}),
    ...(plainColor !== undefined ? { plainColor } : {}),
    ...(textGradient !== undefined ? { textGradient } : {}),
  };
}

// §17.3.2.26 — the four slots of `w:rFonts` are four properties, and a layer
// that states one leaves the other three to the layers under it; Word's binary
// format says so outright, with a sprm per slot (sprmCRgFtc0/1/2, sprmCFtcBi).
// Replaced as a whole, a run that says only `w:ascii="Verdana"` over defaults
// naming the theme's body font had its Cyrillic set in Verdana, where Word
// sets it in the body font.
function mergeFontFamily(base: FontFamilyMap, override: FontFamilyMap | undefined): FontFamilyMap;
function mergeFontFamily(
  base: FontFamilyMap | undefined,
  override: FontFamilyMap | undefined,
): FontFamilyMap | undefined;
function mergeFontFamily(
  base: FontFamilyMap | undefined,
  override: FontFamilyMap | undefined,
): FontFamilyMap | undefined {
  if (override === undefined) return base;
  if (base === undefined) return override;
  const ascii = override.ascii ?? base.ascii;
  const hAnsi = override.hAnsi ?? base.hAnsi;
  const eastAsia = override.eastAsia ?? base.eastAsia;
  const cs = override.cs ?? base.cs;
  // Nothing taken from below: the higher layer's own map, so a resolved run
  // re-resolved over the empty sheet keeps the object it had.
  if (
    ascii === override.ascii &&
    hAnsi === override.hAnsi &&
    eastAsia === override.eastAsia &&
    cs === override.cs
  ) {
    return override;
  }
  return {
    ...(ascii !== undefined ? { ascii } : {}),
    ...(hAnsi !== undefined ? { hAnsi } : {}),
    ...(eastAsia !== undefined ? { eastAsia } : {}),
    ...(cs !== undefined ? { cs } : {}),
  };
}

function mergeParPartial(
  base: ParagraphProperties,
  override: ParagraphProperties,
): ParagraphProperties {
  const out = copyDefined(base, override);
  // §17.9.4 — the derived style states a LEVEL and no instance, so it takes the
  // one it is based on and moves down a level. Word's Heading 2 is written this
  // way; without it num-parent-style.docx numbered every heading at level 0.
  if (override.numbering === undefined && override.numberingLevel !== undefined) {
    if (base.numbering !== undefined) {
      return { ...out, numbering: { ...base.numbering, ilvl: override.numberingLevel } };
    }
  }
  return out;
}

function copyDefined<T extends object>(base: T, override: T): T {
  const out = { ...base };
  for (const key of Object.keys(override) as Array<keyof T>) {
    const v = override[key];
    if (v !== undefined) out[key] = v;
  }
  return out;
}

// ---------------------------------------------------------------------------
// FlowDoc transform (ir-design stage 6, variant A): resolve the cascade for an
// entire body so the tree carries final effective properties. Readers run this
// after numbering; writers and the layout see resolved values. Resolving again
// over EMPTY_STYLE_SHEET is the identity (defaults are fully overwritten and
// style chains are empty), which keeps direct raw-body callers working.
//
// The transform mutates the tree IN PLACE and returns it. Readers own the
// freshly-parsed trees they pass in (nothing else holds a reference), and
// rebuilding the tree immutably doubles peak memory — a real 874 KB workbook
// with a huge grid (POI bug62181.xlsx) OOMed a 512 MB heap on the rebuild
// version. Only the `properties` fields are overwritten; the resolved objects
// themselves stay memo-shared via the resolveRunProperties WeakMap cache.
// ---------------------------------------------------------------------------

// Pre-seed the cascade cache with a resolved pair's fixpoint. Resolving an
// already-resolved (run, paragraph) pair over the empty sheet is the identity
// by value (the stage-6 contract) — registering it here makes the renderer's
// idempotent re-resolve a cache HIT returning the very same object, instead
// of allocating an equal copy per unique pair (on grid-shaped documents those
// copies double the resolved-property population).
function primeResolvedFixpoint(run: RunProperties, para: ParagraphProperties): void {
  let bySheet = runCascadeCache.get(EMPTY_STYLE_SHEET);
  if (!bySheet) {
    bySheet = new WeakMap();
    runCascadeCache.set(EMPTY_STYLE_SHEET, bySheet);
  }
  let byRun = bySheet.get(run);
  if (!byRun) {
    byRun = new WeakMap();
    bySheet.set(run, byRun);
  }
  if (!byRun.has(para)) byRun.set(para, run as ResolvedRunProperties);
}

// The paragraph-side fixpoint: same idea as primeResolvedFixpoint, for the
// renderer's re-resolve of an already-resolved paragraph over the empty sheet.
function primeParagraphFixpoint(para: ParagraphProperties): void {
  let bySheet = paragraphCascadeCache.get(EMPTY_STYLE_SHEET);
  if (!bySheet) {
    bySheet = new WeakMap();
    paragraphCascadeCache.set(EMPTY_STYLE_SHEET, bySheet);
  }
  if (!bySheet.has(para)) bySheet.set(para, para as ResolvedParagraphProperties);
}

// The mark-resolving half of resolveBodyStyles, keyed like paragraphCascadeCache.
const markCascadeCache = new WeakMap<
  StyleSheet,
  WeakMap<ParagraphProperties, ParagraphProperties>
>();

/**
 * Resolve the style cascade across an entire body so the tree carries final
 * effective run/paragraph properties (FlowDoc transform, ir-design stage 6).
 * Recurses into tables and shape text. Mutates the tree IN PLACE and returns it;
 * resolving again over {@link EMPTY_STYLE_SHEET} is the identity.
 */
export function resolveBodyStyles(
  body: ReadonlyArray<BodyElement>,
  sheet: StyleSheet,
): ReadonlyArray<BodyElement> {
  // §17.3.1.29 — the paragraph MARK is a run as well, formatted by the same
  // cascade, and it is what an empty paragraph stands as tall as and what the
  // extra lines of a spaced-out picture are lines of. Left as the bare `w:rPr`
  // the paragraph states, a document that sets 12pt Calibri in its defaults
  // stood every blank paragraph on Word's empty-document 11pt, in no family.
  // One result per distinct input, as the paragraph cascade keeps: the grid
  // mapper shares a properties object across a sheet's cells.
  let bySheet = markCascadeCache.get(sheet);
  if (!bySheet) {
    bySheet = new WeakMap();
    markCascadeCache.set(sheet, bySheet);
  }
  const marks = bySheet;
  const withResolvedMark = (pp: ParagraphProperties): ParagraphProperties => {
    const hit = marks.get(pp);
    if (hit) return hit;
    const resolved: ParagraphProperties = {
      ...resolveParagraphProperties(pp, sheet),
      runProperties: resolveRunProperties(pp.runProperties ?? {}, pp, sheet),
    };
    marks.set(pp, resolved);
    return resolved;
  };

  const visitParagraph = (p: Paragraph): void => {
    // Run resolution sees the RAW paragraph properties (its styleId drives
    // the paragraph-style rPr layer) — so resolve every run first, then
    // overwrite the paragraph's own properties. Same order the renderer used.
    for (const r of p.runs) {
      (r as { properties: RunProperties }).properties = resolveRunProperties(
        r.properties,
        p.properties,
        sheet,
      );
    }
    (p as { properties: ParagraphProperties }).properties = withResolvedMark(p.properties);
    primeParagraphFixpoint(p.properties);
    for (const r of p.runs) primeResolvedFixpoint(r.properties, p.properties);
  };

  const visit = (el: BodyElement): void => {
    if (el.kind === 'paragraph') {
      visitParagraph(el.paragraph);
    } else if (el.kind === 'table') {
      for (const row of el.table.rows) {
        for (const cell of row.cells) {
          for (const child of cell.content) visit(child);
        }
      }
      // The drawings over a spreadsheet grid carry text of their own.
      for (const drawing of el.table.overlay?.drawings ?? []) visit(drawing);
    } else if (el.kind === 'shape') {
      // §20.5.2.17 — a group's MEMBERS carry text of their own, and theirs
      // needs the cascade exactly as much: the caption of every grouped shape
      // in dml-groupshape-capitalization.docx kept the document's raw defaults,
      // so its paragraphs lost the 10pt they are spaced by.
      const shapeText = (sh: ShapeBlock): void => {
        for (const child of sh.text?.content ?? []) visit(child);
        for (const member of sh.children ?? []) shapeText(member.shape);
      };
      shapeText(el.shape);
      standsOn(el.shape);
    } else if (el.kind === 'image') {
      standsOn(el.image);
    } else {
      standsOn(el.chart);
    }
  };

  // §17.3.1 — a picture, chart or shape of its own in the flow stands on the
  // paragraph that held it, spaced and aligned by that paragraph's style as
  // much as by what it states itself: Bug51170.docx's header logo is a
  // paragraph of the Header style, 10pt after it from Normal, and read raw it
  // stood the body 10pt higher up the page than Word does. An anchored one
  // stands on no paragraph of its own and takes no room: resolved, the four
  // text boxes of tdf117843.docx's header took the document's 8pt each.
  const standsOn = (block: {
    paragraphProperties: ParagraphProperties;
    runProperties?: RunProperties;
    readonly float?: unknown;
  }): void => {
    if (block.float !== undefined) return;
    if (block.runProperties) {
      block.runProperties = resolveRunProperties(
        block.runProperties,
        block.paragraphProperties,
        sheet,
      );
    }
    block.paragraphProperties = withResolvedMark(block.paragraphProperties);
  };

  for (const el of body) visit(el);
  return body;
}

/**
 * Run {@link resolveBodyStyles} over every header/footer body in the map.
 * Mutates each body in place and returns the same map.
 */
export function resolveHeadersFootersStyles(
  hf: ReadonlyMap<string, ReadonlyArray<BodyElement>>,
  sheet: StyleSheet,
): ReadonlyMap<string, ReadonlyArray<BodyElement>> {
  for (const value of hf.values()) resolveBodyStyles(value, sheet);
  return hf;
}
