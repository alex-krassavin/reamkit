// Numbering as a FlowDoc transform (ECMA-376 §17.9, ir-design stage 6).
//
// Walks a body, advancing list counters and materializing each numbered
// paragraph's marker as a leading run (plus level-inherited indents). Format
// readers run this while building the FlowDoc, so writers see ready markers;
// the PDF renderer also accepts a raw body + numbering for direct callers.
// The header/footer bands share one count of their own, apart from the body's;
// the footnotes another, and the endnotes a third.

import type {
  BodyElement,
  HeaderFooterReference,
  Numbering,
  NumberingReference,
  Paragraph,
  ParagraphProperties,
  Run,
  RunProperties,
  ShapeBlock,
  StyleSheet,
} from '@/core/document-model';
import { pt } from '@/core/ir';
import { listIndents } from '@/core/numbering/indents';
import { NumberingState, effectiveAbstract } from '@/core/numbering/state';
import {
  mergeRunPartial,
  resolveParagraphProperties,
  resolveRunProperties,
} from '@/core/style-cascade';

/** The height a picture bullet takes when neither the level nor the paragraph
 * mark states a font size — Word's own default text size. */
const DEFAULT_BULLET_HEIGHT_PT = 11;

/** SOFT HYPHEN, which a `w:lvlText` may spell a dash bullet with (§17.9.11). */
const SOFT_HYPHEN = '­';

/**
 * Apply list numbering to a body as a FlowDoc transform (§17.9): walk the
 * elements (recursing into table cells), advancing list counters and prepending
 * each numbered paragraph's resolved marker as a leading `listMarker` run, with
 * level-inherited indents. Shapes and charts do not advance counters. The lists in
 * the text boxes count together, box after box as the document holds them, and apart
 * from the body's: so LibreOffice prints our probe lsg (Word, whose boxes are a story
 * of their own, is not asked yet). Returns the body unchanged when there is no
 * numbering.
 *
 * @param body      The body elements to transform.
 * @param numbering The parsed numbering definitions, or `undefined`.
 * @param styles    The style sheet, for a paragraph whose numbering comes from
 *                  its STYLE (§17.9.24) rather than its own `w:numPr`.
 * @param state     The counters to number with, when the body goes on from
 *                  another's count; a fresh count by default.
 * @param boxes     The counters of its text boxes, likewise.
 * @returns A new body with markers materialized.
 */
export function applyNumbering(
  body: ReadonlyArray<BodyElement>,
  numbering: Numbering | undefined,
  styles?: StyleSheet,
  state: NumberingState = new NumberingState(),
  boxes: NumberingState = new NumberingState(),
): Array<BodyElement> {
  if (!numbering || numbering.abstractNums.size === 0) return body.map((b) => b);

  // §17.9.24 — a heading is numbered by its style, not by a `w:numPr` of its
  // own: chtoutline.docx numbers Heading 1 "第 %1 章" that way, and reading the
  // paragraph alone dropped the chapter number from every heading.
  const numberingOf = (p: Paragraph): NumberingReference | undefined =>
    p.properties.numbering ??
    (styles ? resolveParagraphProperties(p.properties, styles).numbering : undefined);

  const transformParagraph = (paragraph: Paragraph): Paragraph => {
    const indents = listIndents(paragraph.properties, numbering, styles);
    const p: Paragraph =
      Object.keys(indents).length === 0
        ? paragraph
        : { ...paragraph, properties: { ...paragraph.properties, ...indents } };
    // §17.6.17 — a paragraph whose mark carries the `w:sectPr` and nothing else
    // IS the section break; it is not an item of the list its properties name.
    // Numbered anyway it also took a counter, so section_break_numbering.docx's
    // one real item came out "2." where every reader numbers it 1. One that holds
    // a drawing is an item like another: tdf118701.docx's picture is the second.
    if (p.properties.sectionBreak === true && p.runs.every(isEmpty)) return p;
    const ref = numberingOf(p);
    if (!ref) return p;
    const instance = numbering.numInstances.get(ref.numId);
    // §17.9.27 — an instance may redefine a level whole, and the marker's font
    // and indent come from the level it actually numbers by.
    const abstractNum = instance ? effectiveAbstract(numbering, instance) : undefined;
    const level = abstractNum?.levels.get(ref.ilvl);
    // §17.9.6 — the marker is formatted like the PARAGRAPH MARK, with the
    // level's own `w:rPr` on top. Taking the level's alone left the marker at
    // whatever size the paragraph's STYLE lends: fdo78420's bullets are 9pt
    // text under an 11pt list style, and an 11pt bullet made every one of its
    // lines 4pt taller — 41 pages against 23. A bullet stored in a symbol
    // face's code is read in these fonts too.
    // §17.3.2.26 — but its `w:hint` is the level's own: Word moves no marker
    // character under a hint the paragraph mark carries, though the marker
    // takes the mark's faces (Word for Mac's PDF of our probe mhint1, 17.12).
    // Stated `default` where the level has none, so that no layer under the
    // mark lends one either: a hint in the paragraph's style or the document's
    // defaults no probe has measured on a marker.
    const markerProps: RunProperties = {
      ...mergeRunPartial(p.properties.runProperties ?? {}, level?.runProperties ?? {}),
      fontHint: level?.runProperties.fontHint ?? 'default',
      // §17.3.2.41 — and so is whether it is hidden: Word prints the number of
      // a paragraph whose mark is hidden, and leaves out one whose level says
      // `w:vanish` (Word for Mac's PDF of our probe vb, 22.12).
      hidden: level?.runProperties.hidden === true,
      webHidden: level?.runProperties.webHidden === true,
      specVanish: false,
    };
    // §17.18.59 — Word spells an ordinal or a number in words in the language
    // of the PARAGRAPH MARK: the document default, the paragraph style, the
    // mark's own rPr. A w:lang in the level's rPr or on the text beside it
    // changes nothing (Word for Mac, ordinalText probes in ru-RU / de-DE).
    const markLang = styles
      ? resolveRunProperties(p.properties.runProperties ?? {}, p.properties, styles).lang
      : p.properties.runProperties?.lang;
    const marker = state.resolveMarker(numbering, ref, markerProps.fontFamily, markLang);
    if (marker === null) return p;
    // …and, where the cascade sets it by its complex-script properties, its
    // Latin ones (see `Run.listMarkerLatin`).
    const latin = styles
      ? latinForm(markerProps, level?.runProperties, p.properties, styles)
      : undefined;
    // …and the script whose letters its level writes (see `Run.listMarkerLetters`).
    const letters = level === undefined ? undefined : LETTERS_OF_FORMAT.get(level.format);

    // §17.9.9 — a level whose bullet is a PICTURE puts the image where the
    // glyph would go; the `w:lvlText` character beside it is only Word's
    // fallback. FDO74215 draws a bordered square and we drew a dot with the
    // level's double underline running out under the tab.
    const pic = level?.picBullet;
    // §17.9.21 — the size a `w:numPicBullet` states is the PICTURE's, not the
    // bullet's: Word writes 3in for one it draws at the height of the text
    // beside it, and both references draw a small mark whatever the file says.
    // Taken at face value, tdf106606.docx's 235×281pt penguin stood beside every
    // item of its list and turned one page into seven.
    const bulletCapPt =
      level?.runProperties.fontSizePt ??
      p.properties.runProperties?.fontSizePt ??
      DEFAULT_BULLET_HEIGHT_PT;
    const bulletScale = pic ? Math.min(1, bulletCapPt / Math.max(1, pic.heightPt)) : 1;
    // §17.9.29 — what parts the marker from the text: a tab unless the level
    // asks for one space or nothing. chtoutline.docx's chapters read "第 1 章
    // Test" with a single space in Word, and the tab we always put there stood
    // each heading's text off at the next stop.
    const suffix = level?.suffix ?? 'tab';
    const markerRuns: Array<Run> = pic
      ? [
          {
            text: '',
            properties: {},
            listMarker: true,
            inlineImage: {
              resource: pic.resource,
              width: pt(pic.widthPt * bulletScale),
              height: pt(pic.heightPt * bulletScale),
            },
          },
          ...(suffix === 'tab' ? [{ text: '\t', properties: {}, listMarker: true as const }] : []),
        ]
      : [
          {
            // §17.9.11 — the label is a whole word of its own; nothing breaks
            // inside it, so a SOFT HYPHEN written there is not an optional
            // break but the dash the author meant. Dropped as a break would be
            // (the page never takes one), tdf101626.docx's every bullet
            // vanished and its list read as unmarked text.
            text: `${marker.replaceAll(SOFT_HYPHEN, '-')}${suffix === 'tab' ? '\t' : ''}`,
            properties: markerProps,
            listMarker: true,
            ...(level?.format === 'bullet'
              ? { listMarkerCode: level.lvlText, listMarkerForm: bulletForm(level.runProperties) }
              : {}),
            ...(latin ? { listMarkerLatin: latin } : {}),
            ...(letters !== undefined ? { listMarkerLetters: letters } : {}),
          },
        ];
    // The space is a run of its own: Word sets it at a width of its own too
    // (see `listMarkerSpace`), not as a space of the marker's face.
    if (suffix === 'space') {
      markerRuns.push({
        text: ' ',
        properties: markerRuns[0]!.properties,
        listMarker: true,
        listMarkerSpace: true,
      });
    }
    return {
      ...p,
      properties: withLevelTabs(p.properties, level?.paragraphProperties),
      runs: [...markerRuns, ...p.runs],
    };
  };

  const inBox = (shape: ShapeBlock): ShapeBlock => ({
    ...shape,
    ...(shape.text
      ? {
          text: {
            ...shape.text,
            content: applyNumbering(shape.text.content, numbering, styles, boxes, boxes),
          },
        }
      : {}),
    ...(shape.children
      ? { children: shape.children.map((member) => ({ ...member, shape: inBox(member.shape) })) }
      : {}),
  });

  const visit = (el: BodyElement): BodyElement => {
    if (el.kind === 'paragraph') {
      return { kind: 'paragraph', paragraph: transformParagraph(el.paragraph) };
    }
    if (el.kind === 'image') return el;
    // A shape is no item of a list; the paragraphs of its text box may be.
    if (el.kind === 'shape') return { ...el, shape: inBox(el.shape) };
    if (el.kind === 'chart') return el;
    return {
      kind: 'table',
      table: {
        ...el.table,
        rows: el.table.rows.map((row) => ({
          ...row,
          cells: row.cells.map((cell) => ({ ...cell, content: cell.content.map(visit) })),
        })),
      },
    };
  };

  return body.map(visit);
}

/** Whether a run puts nothing in its line. */
function isEmpty(run: Run): boolean {
  return (
    run.text === '' &&
    run.inlineImage === undefined &&
    run.liftedDrawing !== true &&
    run.math === undefined
  );
}

/**
 * §17.18.59 — the levels whose format writes a right-to-left script's letters,
 * or Thai's or Devanagari's letters, digits or words, and the script (see
 * `Run.listMarkerLetters`). Measured on Word for Mac: `arabicAlpha`,
 * `arabicAbjad`, `hebrew1`, `hebrew2` and `thaiLetters` (our probes lvq1 and
 * lvq2, 21.12), the other Thai formats and the Hindi ones (opn, 22.12).
 */
const LETTERS_OF_FORMAT: ReadonlyMap<string, NonNullable<Run['listMarkerLetters']>> = new Map([
  ['arabicAlpha', 'arabic'],
  ['arabicAbjad', 'arabic'],
  ['hebrew1', 'hebrew'],
  ['hebrew2', 'hebrew'],
  ['thaiLetters', 'thai'],
  ['thaiNumbers', 'thai'],
  ['thaiCounting', 'thai'],
  ['hindiVowels', 'devanagari'],
  ['hindiConsonants', 'devanagari'],
  ['hindiNumbers', 'devanagari'],
  ['hindiCounting', 'devanagari'],
]);

/**
 * The bold and italic a bullet level's own `w:rPr` states (see
 * `Run.listMarkerForm`).
 *
 * @param level The level's run properties.
 * @returns Those it states.
 */
function bulletForm(level: RunProperties): NonNullable<Run['listMarkerForm']> {
  return {
    ...(level.bold !== undefined ? { bold: level.bold } : {}),
    ...(level.italic !== undefined ? { italic: level.italic } : {}),
    ...(level.boldCs !== undefined ? { boldCs: level.boldCs } : {}),
    ...(level.italicCs !== undefined ? { italicCs: level.italicCs } : {}),
  };
}

/**
 * The bold, italic and size a marker's Latin properties give, where the
 * cascade sets it by its complex-script ones: marked right to left or complex
 * script (see `Run.listMarkerLatin`).
 *
 * @param marker    The marker's properties: the mark's with the level's.
 * @param level     The level's own run properties.
 * @param paragraph The paragraph's properties.
 * @param styles    The stylesheet.
 * @returns Those, or `undefined` where the marker is set by them already.
 */
function latinForm(
  marker: RunProperties,
  level: RunProperties | undefined,
  paragraph: ParagraphProperties,
  styles: StyleSheet,
): Run['listMarkerLatin'] {
  const marked = (r: { rtl?: boolean; complexScript?: boolean }): boolean =>
    r.rtl === true || r.complexScript === true;
  if (!marked(resolveRunProperties(marker, paragraph, styles))) return undefined;
  const latin = resolveRunProperties(
    { ...marker, rtl: false, complexScript: false },
    paragraph,
    styles,
  );
  return {
    bold: latin.bold,
    italic: latin.italic,
    fontSizePt: latin.fontSizePt,
    mark: marked(resolveRunProperties(paragraph.runProperties ?? {}, paragraph, styles)),
    level: level !== undefined && marked(level),
  };
}

function withLevelTabs(
  paragraphProps: ParagraphProperties,
  levelProps: ParagraphProperties | undefined,
): ParagraphProperties {
  if (!levelProps) return paragraphProps;
  const out: { -readonly [K in keyof ParagraphProperties]: ParagraphProperties[K] } = {
    ...paragraphProps,
  };
  // §17.9.6 — the level's stops are the paragraph's too: its `num` stop is
  // where the tab after the marker goes (§17.18.90). They join the ones the
  // paragraph inherits (see the cascade's `mergeTabs`), under the paragraph's
  // own: one of those at the same place, or a `clear` there, wins. Left out,
  // the marker's tab of 2120112713_OpenBrace.docx's numbered formula — a
  // `num` stop at 357 twips, a style with a centre and a right stop — ran to
  // the centre stop, and the formula's own tab went on to the right one. Its
  // "}" stood at 561pt; LibreOffice centres the formula, the "}" at 304.8.
  const levelTabs = levelProps.tabs ?? [];
  if (levelTabs.length > 0 || levelProps.tabsCleared !== undefined) {
    const own = out.tabs ?? [];
    const ownAt = [...(out.tabsCleared ?? []), ...own.map((t) => t.positionPt)];
    const kept = levelTabs.filter((t) => !ownAt.some((p) => Math.abs(p - t.positionPt) < 0.01));
    out.tabs = [...kept, ...own].sort((a, b) => a.positionPt - b.positionPt);
    if (levelProps.tabsCleared !== undefined) {
      out.tabsCleared = [...(out.tabsCleared ?? []), ...levelProps.tabsCleared];
    }
  }
  return out;
}

/**
 * Apply {@link applyNumbering} to the header/footer bands as Word numbers
 * them: in one count of their own, the body's apart, band after band in
 * `order` (see {@link wordBandOrder}), then any band no section names.
 *
 * Word for Mac numbers a list across a document's bands so: a section's even
 * header 1, its header 2–3, even footer 4, footer 5, first-page header 6 and
 * first-page footer 7; the next section's own header goes on with 8, and the
 * bands it takes from the section before print what they print there. The
 * body's items count 1, 2, 3 beside them. A .doc keeps its bands in the same
 * order, and Word numbers its own .doc of that document the same.
 *
 * @param hf        The header/footer bodies by key, or `undefined`.
 * @param numbering The parsed numbering definitions, or `undefined`.
 * @param styles    The style sheet, for a paragraph numbered by its style.
 * @param order     The bands' keys in the order Word counts them.
 * @returns A new map with numbering applied (empty when `hf` is empty/absent).
 */
export function applyNumberingToHeadersFooters(
  hf: ReadonlyMap<string, ReadonlyArray<BodyElement>> | undefined,
  numbering: Numbering | undefined,
  styles?: StyleSheet,
  order: ReadonlyArray<string> = [],
): ReadonlyMap<string, ReadonlyArray<BodyElement>> {
  return inOneCount(hf, numbering, styles, order);
}

/**
 * Apply {@link applyNumbering} to a document's footnotes, or to its endnotes,
 * as Word numbers them: all the notes of the kind in one count of their own,
 * the body's and the bands' apart, note after note in the order the body
 * refers to them (see {@link noteReferenceOrder}), then any note it does not.
 *
 * Word for Mac numbers a list across the footnotes so: of three footnotes
 * the body refers to as 1, 3 and 2, footnote 1's two items are 1 and 2, the
 * one of footnote 3 is 3, and footnote 2's is 4. The endnotes count 1, 2, 3
 * on their own, and the body and a header 1 beside them.
 *
 * @param notes     The notes' bodies by id, or `undefined`.
 * @param numbering The parsed numbering definitions, or `undefined`.
 * @param styles    The style sheet, for a paragraph numbered by its style.
 * @param order     The notes' ids in the order the body refers to them.
 * @returns A new map with numbering applied (empty when `notes` is empty/absent).
 */
export function applyNumberingToNotes(
  notes: ReadonlyMap<string, ReadonlyArray<BodyElement>> | undefined,
  numbering: Numbering | undefined,
  styles?: StyleSheet,
  order: ReadonlyArray<string> = [],
): ReadonlyMap<string, ReadonlyArray<BodyElement>> {
  return inOneCount(notes, numbering, styles, order);
}

// Number every story in one count, those `order` names first, in its order,
// then the rest; the map comes back in its own order.
function inOneCount(
  stories: ReadonlyMap<string, ReadonlyArray<BodyElement>> | undefined,
  numbering: Numbering | undefined,
  styles: StyleSheet | undefined,
  order: ReadonlyArray<string>,
): ReadonlyMap<string, ReadonlyArray<BodyElement>> {
  if (!stories || stories.size === 0) return new Map();
  if (!numbering || numbering.abstractNums.size === 0) return stories;
  const [state, boxes] = [new NumberingState(), new NumberingState()];
  const numbered = new Map<string, ReadonlyArray<BodyElement>>();
  for (const key of [...order, ...stories.keys()]) {
    const value = stories.get(key);
    if (value && !numbered.has(key)) {
      numbered.set(key, applyNumbering(value, numbering, styles, state, boxes));
    }
  }
  return new Map([...stories.keys()].map((key) => [key, numbered.get(key)!]));
}

/**
 * The ids of a document's footnotes, or of its endnotes, in the order its
 * body refers to them: in reading order, through table cells and the text of
 * shapes, each note where it is first referred to. Word numbers its notes so,
 * whatever their ids.
 *
 * @param body The document's body.
 * @param kind Which notes.
 * @returns The notes' ids, each once.
 */
export function noteReferenceOrder(
  body: ReadonlyArray<BodyElement>,
  kind: 'footnote' | 'endnote',
): Array<string> {
  const ids: Array<string> = [];
  const walk = (els: ReadonlyArray<BodyElement>): void => {
    for (const el of els) {
      if (el.kind === 'paragraph') {
        for (const r of el.paragraph.runs) {
          const id = kind === 'footnote' ? r.footnoteRef : r.endnoteRef;
          if (id !== undefined && !ids.includes(id)) ids.push(id);
        }
      } else if (el.kind === 'table') {
        for (const row of el.table.rows) for (const cell of row.cells) walk(cell.content);
      } else if (el.kind === 'shape' && el.shape.text) {
        walk(el.shape.text.content);
      }
    }
  };
  walk(body);
  return ids;
}

/** The order Word keeps a section's bands in: a .doc's PlcfHdd order. */
const BAND_ORDER: ReadonlyArray<readonly ['header' | 'footer', HeaderFooterReference['type']]> = [
  ['header', 'even'],
  ['header', 'default'],
  ['footer', 'even'],
  ['footer', 'default'],
  ['header', 'first'],
  ['footer', 'first'],
];

/**
 * The keys of a document's header/footer bands in the order Word counts their
 * list items: section by section, each section's even header, header, even
 * footer, footer, first-page header and first-page footer, a band two
 * sections name counted where it first appears.
 *
 * @param sections Each section's band references, in document order.
 * @returns The bands' keys (relationship ids), each once.
 */
export function wordBandOrder(
  sections: ReadonlyArray<{
    readonly headers?: ReadonlyArray<HeaderFooterReference>;
    readonly footers?: ReadonlyArray<HeaderFooterReference>;
  }>,
): Array<string> {
  const keys: Array<string> = [];
  for (const s of sections) {
    for (const [kind, type] of BAND_ORDER) {
      const refs = kind === 'header' ? s.headers : s.footers;
      const ref = refs?.find((r) => r.type === type);
      if (ref && !keys.includes(ref.relationshipId)) keys.push(ref.relationshipId);
    }
  }
  return keys;
}
