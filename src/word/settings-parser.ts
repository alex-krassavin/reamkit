// ECMA-376 Part 1 §17.15 — word/settings.xml. We only extract the few flags
// the renderer needs; everything else (compat, autoSpaceDE, ...) is ignored.

import { XMLParser } from 'fast-xml-parser';

import type { NoteNumberRestart, NumberingFormat } from '@/core/document-model';
import type { Pt } from '@/core/ir/units';
import type { PoNode } from '@/core/po-helpers';
import { twipsToPt } from '@/core/ir/units';
import { poAttr, poChildren, poFindByPath, poIntAttr, poIs } from '@/core/po-helpers';
import { FORMATS } from '@/word/numbering-parser';

const decoder = new TextDecoder('utf-8');

const parser = new XMLParser({
  // §4.1 of XML 1.0: a numeric character reference is not an entity — `&#10;`
  // IS a line feed and every parser must decode it. fast-xml-parser gates that
  // on `htmlEntities`, which defaults to false, so `&#10;` reached the page as
  // five literal characters (formats.xlsx writes "Hello,&#10;Calc!"). Named
  // HTML entities come along with the switch; in XML they are undefined anyway,
  // and reading `&nbsp;` as a space beats drawing it. Nested DOCTYPE entities
  // stay unexpanded either way — the parser never registers them (54764-2.xlsx).
  htmlEntities: true,
  ignoreAttributes: false,
  attributeNamePrefix: '@_',
  preserveOrder: true,
  parseAttributeValue: false,
  parseTagValue: false,
  trimValues: false,
});

/** The handful of `word/settings.xml` flags the renderer consumes. */
export interface DocumentSettings {
  /**
   * ECMA-376 §17.15.1.36 — `w:evenAndOddHeaders`. When `true`, even-numbered
   * pages use the `'even'` header/footer references instead of `'default'`.
   */
  readonly evenAndOddHeaders: boolean;
  /**
   * ECMA-376 §17.15.1.35 — `w:compat/w:doNotExpandShiftReturn`. When `true`, a
   * justified line that ends at a soft line break (`w:br`) is left at its
   * natural width instead of being stretched to the measure.
   */
  readonly doNotExpandShiftReturn: boolean;
  /**
   * ECMA-376 §17.15.3 — `w:compat/w:footnoteLayoutLikeWW8`: footnotes set as
   * Word 6 to 97 set them, which keep a continuous section on their page.
   */
  readonly footnoteLayoutLikeWW8?: true;
  /**
   * ECMA-376 §17.15.3 — `w:compat/w:adjustLineHeightInTable`: the lines of a
   * table's cells stand on the document grid too.
   */
  readonly adjustLineHeightInTable?: true;
  /**
   * ECMA-376 §17.15.3 — `w:compat/w:splitPgBreakAndParaMark`: the mark of a
   * paragraph that ends in a page break stands on the page after it.
   */
  readonly splitPgBreakAndParaMark?: true;
  /**
   * ECMA-376 §17.15.3 — `w:compat/w:doNotUseHTMLParagraphAutoSpacing`: the
   * space between paragraphs is not HTML's. An automatic one is none, and the
   * space after one paragraph and the space before the next add up.
   */
  readonly doNotUseHTMLParagraphAutoSpacing?: true;
  /**
   * ECMA-376 §17.15.1.28 — `w:displayBackgroundShape`. The page background
   * (§17.2.1 `w:background`) is drawn only when this is set; without it Word
   * keeps the colour but prints white.
   */
  readonly displayBackgroundShape: boolean;
  /**
   * ECMA-376 §17.15.1.38 — `w:gutterAtTop`. The binding space (`w:pgMar
   * @w:gutter`) is added to the TOP margin rather than the left.
   */
  readonly gutterAtTop: boolean;
  /**
   * `w:compat/w:compatSetting @w:name="compatibilityMode"` — the Word version
   * the document was saved for. Absent means the file predates the setting,
   * which is the only case where §17.3.1.1's automatic paragraph spacing is
   * still HTML's 14pt rather than nothing.
   */
  readonly compatibilityMode?: number;
  /**
   * [MS-DOCX] `overrideTableStyleFontSizeAndJustification` — whether the size
   * and the alignment of the default paragraph style go before a table style's
   * whatever they are. Absent where the document does not say.
   */
  readonly overrideTableStyle?: boolean;
  /**
   * ECMA-376 §17.15.1.25 — `w:defaultTabStop`: the interval of the automatic
   * tab stops a tab falls to once it is past every stop of its own paragraph,
   * in points. Absent where the document states none, which §17.15.1.25
   * reads as 720 twips — half an inch.
   */
  readonly defaultTabStopPt?: Pt;
  /**
   * ECMA-376 §17.15.1.88 — `w:themeFontLang`: the languages the document's
   * theme fonts are looked up by, one per slot. Absent where the document
   * states none.
   */
  readonly themeFontLang?: ThemeFontLanguages;
  /**
   * §17.11.12/§17.11.4 the numerals the settings name for the document's
   * footnotes and endnotes. Word for Mac prints its notes by the sections'
   * alone (see SectionProperties.footnoteFormat), and so does the layout.
   */
  readonly footnoteFormat?: NumberingFormat;
  readonly endnoteFormat?: NumberingFormat;
  /**
   * §17.11.11 `w:footnotePr/w:footnote` — the ids of the special footnotes the
   * document names: its separator, continuation separator and continuation
   * notice. Word takes a separator out of footnotes.xml only when its id is
   * listed here, and draws its own otherwise. Absent where none is named.
   */
  readonly footnoteSpecialIds?: ReadonlyArray<string>;
  /** §17.11.4 `w:endnotePr/w:endnote` — the same for the endnotes. */
  readonly endnoteSpecialIds?: ReadonlyArray<string>;
}

/**
 * §17.15.1.88 `w:themeFontLang` — the language that picks each slot's theme
 * font, as the file writes it (`"en-US"`, `"x-none"`, …). Each attribute is
 * absent where the element leaves it out.
 */
export interface ThemeFontLanguages {
  /** `@w:val` — for `minorHAnsi`/`majorHAnsi` and the ASCII ones. */
  readonly latin?: string;
  /** `@w:eastAsia` — for `minorEastAsia`/`majorEastAsia`. */
  readonly eastAsia?: string;
  /** `@w:bidi` — for `minorBidi`/`majorBidi`. */
  readonly bidi?: string;
}

/** The all-defaults {@link DocumentSettings}, returned when no `w:settings` root is found. */
export const EMPTY_SETTINGS: DocumentSettings = {
  evenAndOddHeaders: false,
  doNotExpandShiftReturn: false,
  displayBackgroundShape: false,
  gutterAtTop: false,
};

/**
 * Parse `word/settings.xml` (ECMA-376 §17.15), extracting only the flags the
 * renderer needs; everything else (compat, autoSpaceDE, …) is ignored.
 *
 * @param data The raw `word/settings.xml` bytes.
 * @returns The extracted {@link DocumentSettings}, or {@link EMPTY_SETTINGS} when the root is absent.
 */
export function parseSettings(data: Uint8Array): DocumentSettings {
  const xml = decoder.decode(data);
  const tree = parser.parse(xml) as Array<PoNode>;
  const settings = poFindByPath(tree, ['w:settings']);
  if (!settings) return EMPTY_SETTINGS;

  let evenAndOddHeaders = false;
  let doNotExpandShiftReturn = false;
  let footnoteLayoutLikeWW8 = false;
  let adjustLineHeightInTable = false;
  let splitPgBreakAndParaMark = false;
  let doNotUseHTMLParagraphAutoSpacing = false;
  let displayBackgroundShape = false;
  let gutterAtTop = false;
  let compatibilityMode: number | undefined;
  let overrideTableStyle: boolean | undefined;
  let defaultTabStopPt: Pt | undefined;
  let themeFontLang: ThemeFontLanguages | undefined;
  let footnoteFormat: NumberingFormat | undefined;
  let endnoteFormat: NumberingFormat | undefined;
  const footnoteSpecialIds: Array<string> = [];
  const endnoteSpecialIds: Array<string> = [];
  for (const child of poChildren(settings)) {
    if (poIs(child, 'w:evenAndOddHeaders')) {
      evenAndOddHeaders = onOff(child);
    } else if (poIs(child, 'w:displayBackgroundShape')) {
      displayBackgroundShape = onOff(child);
    } else if (poIs(child, 'w:gutterAtTop')) {
      gutterAtTop = onOff(child);
    } else if (poIs(child, 'w:themeFontLang')) {
      const [latin, eastAsia, bidi] = [
        poAttr(child, 'val'),
        poAttr(child, 'eastAsia'),
        poAttr(child, 'bidi'),
      ];
      themeFontLang = {
        ...(latin !== undefined ? { latin } : {}),
        ...(eastAsia !== undefined ? { eastAsia } : {}),
        ...(bidi !== undefined ? { bidi } : {}),
      };
    } else if (poIs(child, 'w:footnotePr')) {
      footnoteFormat = noteNumberFormat(child);
      for (const special of poChildren(child)) {
        const id = poIs(special, 'w:footnote') ? poAttr(special, 'id') : undefined;
        if (id !== undefined) footnoteSpecialIds.push(id);
      }
    } else if (poIs(child, 'w:endnotePr')) {
      endnoteFormat = noteNumberFormat(child);
      for (const special of poChildren(child)) {
        const id = poIs(special, 'w:endnote') ? poAttr(special, 'id') : undefined;
        if (id !== undefined) endnoteSpecialIds.push(id);
      }
    } else if (poIs(child, 'w:defaultTabStop')) {
      // §22.9.2.14 ST_TwipsMeasure — twips, or a number with a unit; never
      // negative. Zero is a value like any other (see the layout's tabs).
      const twips = poIntAttr(child, 'val');
      if (twips !== undefined && twips >= 0) defaultTabStopPt = twipsToPt(twips);
      // §17.15.1.35 lives one level down, inside w:compat — and a file may
      // carry more than one of those (fdo106029.docx writes the flag in the
      // first and an empty second one), so every compat block is read.
    } else if (poIs(child, 'w:compat')) {
      for (const flag of poChildren(child)) {
        if (poIs(flag, 'w:doNotExpandShiftReturn')) doNotExpandShiftReturn = onOff(flag);
        else if (poIs(flag, 'w:footnoteLayoutLikeWW8')) footnoteLayoutLikeWW8 = onOff(flag);
        else if (poIs(flag, 'w:adjustLineHeightInTable')) adjustLineHeightInTable = onOff(flag);
        else if (poIs(flag, 'w:splitPgBreakAndParaMark')) splitPgBreakAndParaMark = onOff(flag);
        else if (poIs(flag, 'w:doNotUseHTMLParagraphAutoSpacing'))
          doNotUseHTMLParagraphAutoSpacing = onOff(flag);
        else if (poIs(flag, 'w:compatSetting') && poAttr(flag, 'name') === 'compatibilityMode') {
          const n = Number(poAttr(flag, 'val'));
          if (Number.isFinite(n)) compatibilityMode = n;
        } else if (
          poIs(flag, 'w:compatSetting') &&
          poAttr(flag, 'name') === 'overrideTableStyleFontSizeAndJustification'
        ) {
          overrideTableStyle = onOff(flag);
        }
      }
    }
  }
  return {
    evenAndOddHeaders,
    doNotExpandShiftReturn,
    displayBackgroundShape,
    gutterAtTop,
    ...(footnoteLayoutLikeWW8 ? { footnoteLayoutLikeWW8: true as const } : {}),
    ...(adjustLineHeightInTable ? { adjustLineHeightInTable: true as const } : {}),
    ...(splitPgBreakAndParaMark ? { splitPgBreakAndParaMark: true as const } : {}),
    ...(doNotUseHTMLParagraphAutoSpacing
      ? { doNotUseHTMLParagraphAutoSpacing: true as const }
      : {}),
    ...(compatibilityMode !== undefined ? { compatibilityMode } : {}),
    ...(overrideTableStyle !== undefined ? { overrideTableStyle } : {}),
    ...(defaultTabStopPt !== undefined ? { defaultTabStopPt } : {}),
    ...(themeFontLang !== undefined ? { themeFontLang } : {}),
    ...(footnoteFormat !== undefined ? { footnoteFormat } : {}),
    ...(endnoteFormat !== undefined ? { endnoteFormat } : {}),
    ...(footnoteSpecialIds.length > 0 ? { footnoteSpecialIds } : {}),
    ...(endnoteSpecialIds.length > 0 ? { endnoteSpecialIds } : {}),
  };
}

/**
 * §17.11.17 `w:numFmt` of a `w:footnotePr` or `w:endnotePr`, in the settings or
 * in a section: the numerals its notes print in, when it names a format.
 *
 * @param props The `w:footnotePr` or `w:endnotePr` element.
 * @returns The format, or undefined when it names none (or one unknown).
 */
export function noteNumberFormat(props: PoNode): NumberingFormat | undefined {
  for (const child of poChildren(props)) {
    if (!poIs(child, 'w:numFmt')) continue;
    const val = poAttr(child, 'val');
    return val !== undefined && FORMATS.has(val as NumberingFormat)
      ? (val as NumberingFormat)
      : undefined;
  }
  return undefined;
}

/**
 * `w:numStart` and `w:numRestart` of a section's `w:footnotePr` or
 * `w:endnotePr`: the number its notes start at and where their count starts
 * again, where it states them (a start below 0, or a restart Word does not
 * name, is left out).
 *
 * @param props The `w:footnotePr` or `w:endnotePr` element.
 * @returns The start and the restart the element states.
 */
export function noteNumbering(props: PoNode): {
  readonly start?: number;
  readonly restart?: NoteNumberRestart;
} {
  let start: number | undefined;
  let restart: NoteNumberRestart | undefined;
  for (const child of poChildren(props)) {
    if (poIs(child, 'w:numStart')) {
      const n = poIntAttr(child, 'val');
      if (n !== undefined && n >= 0) start = n;
    } else if (poIs(child, 'w:numRestart')) {
      const val = poAttr(child, 'val');
      if (val === 'continuous' || val === 'eachSect' || val === 'eachPage') restart = val;
    }
  }
  return {
    ...(start !== undefined ? { start } : {}),
    ...(restart !== undefined ? { restart } : {}),
  };
}

/** §17.17.4 ST_OnOff: an absent or empty `w:val` means on; `0`/`false` mean off. */
function onOff(node: PoNode): boolean {
  const val = poAttr(node, 'val');
  return val === undefined || val === '' || (val !== '0' && val !== 'false');
}
