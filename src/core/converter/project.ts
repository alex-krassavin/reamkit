// FlowDoc → render options projection (oop-design §8, B2).
//
// One owner for the field-by-field mapping the converters and the facade all
// repeated by hand (and which had already drifted apart once). Key-presence
// matters downstream — conditional spreads are semantics, not style.

import type { BodyElement } from '@/core/document-model';
import type { FlowDoc } from '@/core/ir/flow';
import type { FontRegistry } from '@/core/font';
import type { StyledRenderOptions } from '@/pdf';
import { familyNamesInFlow } from '@/core/fonts/families';
import { wordBoxFaces, wordFontSubstitute } from '@/core/fonts/word-substitute';
import {
  EMPTY_STYLE_SHEET,
  documentWithoutHiddenText,
  hiddenTextRules,
  resolveRunProperties,
  withSymbolCodesRead,
  withSymbolCodesReadInComments,
  withSymbolCodesReadOfEach,
  withWordDefaultFont,
  withWordDefaultFontInComments,
  withWordDefaultFontOfEach,
} from '@/core/style-cascade';
import { withLibreOfficeLetters } from '@/core/style-cascade/libreoffice-letters';

/** Styled-render options projected from a {@link FlowDoc} (everything but the font `registry`). */
export type FlowRenderOptions = Omit<StyledRenderOptions, 'registry'>;

/**
 * Project a {@link FlowDoc} to the {@link StyledRenderOptions} the layout/PDF path
 * consumes (minus the font `registry`, which the caller supplies). This is the
 * single owner of the field-by-field mapping the converters and the facade used
 * to repeat by hand. Key presence is significant — the conditional spreads are
 * semantics, not style.
 *
 * @param flow The parsed interlayer.
 * @returns The render options, threading the document's own sections,
 *          header/footer bands, notes, resources, charts, fonts and language.
 */
export function flowRenderOptions(flow: FlowDoc): FlowRenderOptions {
  return {
    // flow.body already carries materialized list markers AND resolved
    // properties (stage-6 reader transforms) — projecting styles/numbering
    // here would make the renderer apply them a second time. Resolving over
    // the empty sheet is the identity, so the renderer's own cascade pass
    // degrades to a memoized no-op.
    styles: EMPTY_STYLE_SHEET,
    // …all but what Word's template gives where the document's defaults are
    // left out, which the 'word' profile sets in place of the root's.
    ...(flow.styles.wordTemplate ? { wordTemplate: flow.styles.wordTemplate } : {}),
    ...(flow.typesetBy === 'word' ? { defaultRun: resolveRunProperties({}, {}, flow.styles) } : {}),
    ...(flow.sections.length > 0 ? { sections: flow.sections } : {}),
    ...(flow.section ? { section: flow.section } : {}),
    ...(flow.headersFooters ? { headersFooters: flow.headersFooters } : {}),
    ...(flow.footnotes ? { footnotes: flow.footnotes } : {}),
    ...(flow.footnoteSeparators ? { footnoteSeparators: flow.footnoteSeparators } : {}),
    ...(flow.endnoteSeparators ? { endnoteSeparators: flow.endnoteSeparators } : {}),
    ...(flow.endnotes ? { endnotes: flow.endnotes } : {}),
    ...(flow.footnoteFormat ? { footnoteFormat: flow.footnoteFormat } : {}),
    ...(flow.endnoteFormat ? { endnoteFormat: flow.endnoteFormat } : {}),
    ...(flow.comments ? { comments: flow.comments } : {}),
    resources: flow.resources,
    ...(flow.charts ? { charts: flow.charts } : {}),
    ...(flow.embeddedFonts ? { embeddedFonts: flow.embeddedFonts } : {}),
    ...(flow.fontTable ? { fontTable: flow.fontTable } : {}),
    ...(flow.language ? { language: flow.language } : {}),
    ...(flow.doNotExpandShiftReturn ? { doNotExpandShiftReturn: true } : {}),
    ...(flow.footnoteLayoutLikeWW8 ? { footnoteLayoutLikeWW8: true } : {}),
    ...(flow.adjustLineHeightInTable ? { adjustLineHeightInTable: true } : {}),
    ...(flow.splitPgBreakAndParaMark ? { splitPgBreakAndParaMark: true } : {}),
    ...(flow.doNotUseHTMLParagraphAutoSpacing ? { doNotUseHTMLParagraphAutoSpacing: true } : {}),
    ...(flow.pageBackgroundColorHex ? { pageBackgroundColorHex: flow.pageBackgroundColorHex } : {}),
    ...(flow.pageBackgroundFill ? { pageBackgroundFill: flow.pageBackgroundFill } : {}),
    ...(flow.gutterAtTop ? { gutterAtTop: true } : {}),
    ...(flow.typesetBy ? { typesetBy: flow.typesetBy } : {}),
    ...(flow.markersStand === false ? { markersStand: false as const } : {}),
    ...(flow.directionStated ? { directionStated: true } : {}),
    ...(flow.floatsOverText ? { floatsOverText: flow.floatsOverText } : {}),
    ...(flow.compatibilityMode !== undefined ? { compatibilityMode: flow.compatibilityMode } : {}),
    ...(flow.defaultTabStopPt !== undefined ? { defaultTabStopPt: flow.defaultTabStopPt } : {}),
  };
}

/**
 * Fold the faces a font provider answered for a family by name (an installed
 * face) into the document's own embedded fonts: the layout looks both up the
 * same way, by the family's name in lower case, before any substitute. A font
 * the document embeds still draws its own runs.
 *
 * @param options    The projected render options.
 * @param exactFaces The faces by family name, when a provider gave any.
 * @returns The options, with `embeddedFonts` holding both.
 */
export function withExactFaces(
  options: FlowRenderOptions,
  exactFaces: ReadonlyMap<string, FontRegistry> | undefined,
): FlowRenderOptions {
  if (!exactFaces || exactFaces.size === 0) return options;
  const own = options.embeddedFonts;
  const embeddedFonts = own && own.size > 0 ? new Map([...exactFaces, ...own]) : exactFaces;
  return { ...options, embeddedFonts };
}

/**
 * The document as a layout profile sets it, for the steps that run before the
 * layout and ask what its text is drawn in: the font fetch and the provider
 * chain. Under `'word'`, a Word document's text in a slot no layer of its
 * cascade names a font for is Times New Roman (§17.3.2.26), its text that no
 * layer states a size for is 10 pt (§17.3.2.38, see `withWordDefaultFont`), and
 * a font that neither it, a font provider nor Word has a face for is set in
 * the face Word substitutes for it (§17.8.3, see `wordSubstituteFont`), as the
 * layout itself sets them. Under any other profile a Word document's symbol
 * font codes are read through its table (see `withSymbolCodesRead`); any other
 * source is returned as it is, but that `'libreoffice'` has the letters of its
 * shapes in one colour (see `withLibreOfficeLetters`). Hidden text is left out under each (§17.3.2.41,
 * see `withoutHiddenText`), so no face is asked for its sake.
 *
 * @param source  The parsed document.
 * @param profile The caller's `layoutProfile`.
 * @param own     The families a font provider answered with a face of their
 *                own, by name in lower case ({@link wordSubstitutedNames}).
 * @returns The document with those slots named, or `flow` itself.
 */
export function flowAsTypeset(
  source: FlowDoc,
  profile: StyledRenderOptions['layoutProfile'],
  own?: { has: (name: string) => boolean },
): FlowDoc {
  if (source.typesetBy !== 'word') {
    if (profile !== 'libreoffice') return source;
    const body = withLibreOfficeLetters(source.body);
    return body === source.body ? source : { ...source, body };
  }
  const { compatibilityMode } = source;
  const shown = documentWithoutHiddenText(
    source.body,
    source,
    hiddenTextRules({ layoutProfile: profile, compatibilityMode }),
  );
  const flow = shown.body === source.body ? shown.parts : { ...shown.parts, body: shown.body };
  if (profile !== 'word') return withSymbolCodesOfFlow(flow, profile === 'libreoffice');
  const substitute = wordFontSubstitute(
    flow.fontTable,
    (name) => flow.embeddedFonts?.has(name) === true || own?.has(name) === true,
  );
  // §17.7.5 — and Word's template's defaults where the package leaves a half
  // of `w:docDefaults` out (see `StyleSheet.wordTemplate`).
  const template = flow.styles.wordTemplate;
  const each = <TKey extends string>(bodies: ReadonlyMap<TKey, ReadonlyArray<BodyElement>>) =>
    withWordDefaultFontOfEach(bodies, substitute, undefined, template);
  return {
    ...flow,
    body: withWordDefaultFont(flow.body, substitute, undefined, template),
    ...(flow.headersFooters ? { headersFooters: each(flow.headersFooters) } : {}),
    ...(flow.footnotes ? { footnotes: each(flow.footnotes) } : {}),
    ...(flow.endnotes ? { endnotes: each(flow.endnotes) } : {}),
    ...(flow.comments
      ? { comments: withWordDefaultFontInComments(flow.comments, substitute, undefined, template) }
      : {}),
    ...(flow.footnoteSeparators ? { footnoteSeparators: each(flow.footnoteSeparators) } : {}),
    ...(flow.endnoteSeparators ? { endnoteSeparators: each(flow.endnoteSeparators) } : {}),
  };
}

/**
 * {@link flowAsTypeset} under a profile other than `'word'`: the symbol font
 * codes read, and under `'libreoffice'` each run set by LibreOffice's script
 * type of its characters (see `withLibreOfficeScriptTypes`); `flow` itself
 * when nothing changed.
 *
 * @param flow        The Word document.
 * @param libreOffice Whether the profile is `'libreoffice'`.
 * @returns The document so read.
 */
function withSymbolCodesOfFlow(flow: FlowDoc, libreOffice: boolean): FlowDoc {
  const each = <TKey extends string>(bodies: ReadonlyMap<TKey, ReadonlyArray<BodyElement>>) =>
    withSymbolCodesReadOfEach(bodies, libreOffice);
  const next: FlowDoc = {
    ...flow,
    body: withSymbolCodesRead(flow.body, libreOffice),
    ...(flow.headersFooters ? { headersFooters: each(flow.headersFooters) } : {}),
    ...(flow.footnotes ? { footnotes: each(flow.footnotes) } : {}),
    ...(flow.endnotes ? { endnotes: each(flow.endnotes) } : {}),
    ...(flow.comments
      ? { comments: withSymbolCodesReadInComments(flow.comments, libreOffice) }
      : {}),
    ...(flow.footnoteSeparators ? { footnoteSeparators: each(flow.footnoteSeparators) } : {}),
    ...(flow.endnoteSeparators ? { endnoteSeparators: each(flow.endnoteSeparators) } : {}),
  };
  const keys = Object.keys(next) as Array<keyof FlowDoc>;
  return keys.some((key) => next[key] !== flow[key]) ? next : flow;
}

/**
 * The families a document's text is drawn in that, under `'word'`, it would
 * set as fonts Word lacks for want of a face of its own (§17.8.3): the ones to
 * ask a font provider for by name before {@link flowAsTypeset} gives them
 * Word's substitute, so a face installed for one is still drawn.
 *
 * @param flow    The parsed document.
 * @param profile The caller's `layoutProfile`.
 * @returns The names as the document spells them; none under another profile.
 */
export function wordSubstitutedNames(
  flow: FlowDoc,
  profile: StyledRenderOptions['layoutProfile'],
): Array<string> {
  if (profile !== 'word' || flow.typesetBy !== 'word') return [];
  const own = (name: string): boolean => flow.embeddedFonts?.has(name) === true;
  const substitute = wordFontSubstitute(flow.fontTable, own);
  const boxes = wordBoxFaces(flow.fontTable, own);
  if (!substitute || !boxes) return [];
  // …a symbol font Word draws as boxes too (see `wordBoxFace`).
  return [...familyNamesInFlow(flow)].filter(
    (name) => substitute(name) !== undefined || boxes(name) !== undefined,
  );
}
