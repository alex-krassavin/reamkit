// §17.3.2.41 `w:vanish` — hidden text, left out of what is printed.
//
// The readers keep hidden text in the model, marked, so that a document
// written again still holds it; every renderer lays out, and the Markdown and
// HTML writers write, what is left once it is gone. Leaving a run out is the
// least of it: a hidden paragraph MARK makes one paragraph of two, a row of
// nothing hidden text goes whole, and a list still counts the item that is not
// there. Word's rules are measured (Word for Mac's PDFs of our probes va, vb,
// vc and vd in compatibility modes 14 and 15, 22.12); LibreOffice 26.8's are
// read off the same probes. What the later probes vf, vg and hsb show (style
// separators, a section's break under a hidden mark) is Word's in both modes.

import type {
  BodyElement,
  CellMerge,
  Comment,
  Paragraph,
  ParagraphProperties,
  Run,
  RunProperties,
  Section,
  ShapeBlock,
  Table,
  TableCell,
  TableRow,
} from '@/core/document-model';
import { pt } from '@/core/ir';
import { outlineTitleOf } from '@/core/outline';

/** Whose rules hidden text is left out by, and what for. */
export interface HiddenTextRules {
  /**
   * LibreOffice's rules instead of Word's: a joined paragraph is set as its
   * FIRST one, hidden pictures, equations, breaks and list numbers are printed,
   * a row goes when all its text is hidden whatever it says itself, and a
   * hidden note reference takes its note away.
   */
  readonly libreOffice?: boolean;
  /**
   * Word's up to compatibility mode 14: a joined paragraph's first line begins
   * where its first paragraph's would, under that one's number.
   */
  readonly byLine?: boolean;
  /**
   * For a medium without pages, Markdown or HTML: text hidden on a web page
   * (§17.3.2.44 `w:webHidden`) goes too, and a heading stays a paragraph of
   * its own where Word runs it in with the text after it.
   */
  readonly flowed?: boolean;
}

/** A body with its hidden text left out. */
export interface ShownBody {
  readonly body: ReadonlyArray<BodyElement>;
  /** Where each of the ends asked about falls in {@link body}, in the same order. */
  readonly ends: ReadonlyArray<number>;
  /** Which of those ends are none: a section's break that is hidden in Word with the mark it is on. */
  readonly hiddenEnds?: ReadonlySet<number>;
  /** The notes, by id, whose reference is hidden: LibreOffice prints none of them. */
  readonly hiddenNotes?: HiddenNotes;
}

/** Notes by id, footnotes and endnotes apart: an id may be one's and the other's. */
interface HiddenNotes {
  readonly footnotes: ReadonlySet<string>;
  readonly endnotes: ReadonlySet<string>;
}

/** What of a document holds text beside its body, as a `FlowDoc` and the layout's options state it. */
export interface HiddenTextParts {
  readonly sections?: ReadonlyArray<Section>;
  readonly headersFooters?: ReadonlyMap<string, ReadonlyArray<BodyElement>>;
  readonly footnotes?: ReadonlyMap<string, ReadonlyArray<BodyElement>>;
  readonly endnotes?: ReadonlyMap<string, ReadonlyArray<BodyElement>>;
  readonly footnoteSeparators?: ReadonlyMap<string, ReadonlyArray<BodyElement>>;
  readonly endnoteSeparators?: ReadonlyMap<string, ReadonlyArray<BodyElement>>;
  readonly comments?: ReadonlyMap<string, Comment>;
}

/**
 * What a hidden note reference holds its place in a line with: a character no
 * face draws, which a line does not break at in a word, and may after a space.
 */
const WORD_JOINER = '\u2060';
const ZERO_WIDTH_SPACE = '\u200b';

/** What a run says about itself, beside what it prints. */
const NOTHING_TO_PRINT: ReadonlySet<string> = new Set<keyof Run>([
  'native',
  'text',
  'properties',
  'href',
  'anchor',
  'commentRangeRefs',
]);

/**
 * A document's body with its hidden text left out (§17.3.2.41), as it is
 * printed: the runs marked hidden and the drawings they hold; a paragraph of
 * nothing else whose mark is hidden too, with its spacing, its breaks and its
 * number, which its list has counted; and the table rows of nothing else that
 * say so themselves. A paragraph whose mark alone is hidden runs on into the
 * next, set as the last of them, with the first one's space before and number.
 * A paragraph of hidden text under a mark that shows is an empty line.
 *
 * The properties must be resolved, and lists numbered, before: the text of a
 * hidden style is hidden, and a hidden item counts. The result is given back
 * unchanged, the same object, where nothing in the body is hidden.
 *
 * @param body  The body.
 * @param rules Whose rules to follow, and what for.
 * @param ends  Indices into the body to carry over: where its sections end. A
 *              paragraph is joined across one only where the break is hidden.
 * @returns The body without its hidden text, and those indices in it.
 */
export function withoutHiddenText(
  body: ReadonlyArray<BodyElement>,
  rules: HiddenTextRules = {},
  ends: ReadonlyArray<number> = [],
): ShownBody {
  if (!holdsHidden(body, rules)) return { body, ends };
  const filter = new HiddenTextFilter(rules);
  return { ...filter.story(body, false, ends), hiddenNotes: filter.hiddenNotes };
}

/**
 * {@link withoutHiddenText} over each body of a set: a document's notes, its
 * header and footer bands, or its notes band's separators.
 *
 * @param bodies The bodies, by id.
 * @param rules  Whose rules to follow, and what for.
 * @returns The same ids; the map itself where no body holds hidden text.
 */
export function withoutHiddenTextOfEach<TKey extends string>(
  bodies: ReadonlyMap<TKey, ReadonlyArray<BodyElement>>,
  rules: HiddenTextRules = {},
): ReadonlyMap<TKey, ReadonlyArray<BodyElement>> {
  let changed = false;
  const out = new Map<TKey, ReadonlyArray<BodyElement>>();
  for (const [id, body] of bodies) {
    const next = withoutHiddenText(body, rules).body;
    if (next !== body) changed = true;
    out.set(id, next);
  }
  return changed ? out : bodies;
}

/**
 * {@link withoutHiddenText} over a document's review comments.
 *
 * @param comments The comments, by id.
 * @param rules    Whose rules to follow, and what for.
 * @returns The same ids; the map itself where no comment holds hidden text.
 */
export function withoutHiddenTextInComments(
  comments: ReadonlyMap<string, Comment>,
  rules: HiddenTextRules = {},
): ReadonlyMap<string, Comment> {
  let changed = false;
  const out = new Map<string, Comment>();
  for (const [id, comment] of comments) {
    const content = withoutHiddenText(comment.content, rules).body;
    if (content !== comment.content) changed = true;
    out.set(id, content === comment.content ? comment : { ...comment, content });
  }
  return changed ? out : comments;
}

/**
 * {@link withoutHiddenText} over a whole document: its body, its header and
 * footer bands, its notes and their separators, and its comments, with its
 * sections ending where they did.
 *
 * @param body  The document's body.
 * @param parts What else of it holds text, among whatever else is stated.
 * @param rules Whose rules to follow, and what for.
 * @returns The same body and parts, themselves where nothing in them is hidden.
 */
export function documentWithoutHiddenText<TParts extends HiddenTextParts>(
  body: ReadonlyArray<BodyElement>,
  parts: TParts,
  rules: HiddenTextRules = {},
): { readonly body: ReadonlyArray<BodyElement>; readonly parts: TParts } {
  const { sections } = parts;
  const ends = (sections ?? []).map((s) => s.endIndex);
  const shown = withoutHiddenText(body, rules, ends);
  const changes: { -readonly [K in keyof HiddenTextParts]: HiddenTextParts[K] } = {};
  if (sections && shown.body !== body) {
    changes.sections = sectionsOf(sections, shown);
  }
  for (const key of [
    'headersFooters',
    'footnotes',
    'endnotes',
    'footnoteSeparators',
    'endnoteSeparators',
  ] as const) {
    const bodies = parts[key];
    if (!bodies) continue;
    const next = withoutHiddenTextOfEach(
      rules.libreOffice === true && (key === 'footnotes' || key === 'endnotes')
        ? without(bodies, shown.hiddenNotes?.[key])
        : bodies,
      rules,
    );
    if (next !== bodies) changes[key] = next;
  }
  if (parts.comments) {
    const comments = withoutHiddenTextInComments(parts.comments, rules);
    if (comments !== parts.comments) changes.comments = comments;
  }
  return {
    body: shown.body,
    parts: Object.keys(changes).length > 0 ? { ...parts, ...changes } : parts,
  };
}

/**
 * The sections of a body whose hidden text is gone. One whose break is hidden
 * runs on to the end of the next, which is no section any more: the text of
 * both is on the first one's pages, in its columns, whatever the type of the
 * break (Word for Mac's PDFs of our probe hsb in modes 14 and 15, 22.12).
 */
function sectionsOf(sections: ReadonlyArray<Section>, shown: ShownBody): ReadonlyArray<Section> {
  const out: Array<Section> = [];
  let joined: Section | undefined;
  for (const [i, section] of sections.entries()) {
    const kept = { ...(joined ?? section), endIndex: shown.ends[i]! };
    joined = undefined;
    if (shown.hiddenEnds?.has(section.endIndex) === true && i < sections.length - 1) joined = kept;
    else out.push(kept);
  }
  return out;
}

/** A document's notes but for those named; the map itself where it holds none of them. */
function without<TValue>(
  notes: ReadonlyMap<string, TValue>,
  ids: ReadonlySet<string> | undefined,
): ReadonlyMap<string, TValue> {
  if (!ids || ![...ids].some((id) => notes.has(id))) return notes;
  return new Map([...notes].filter(([id]) => !ids.has(id)));
}

/**
 * Whose rules a document's hidden text is left out by where it is printed:
 * Word's, up to compatibility mode 14 line by line, or LibreOffice's under its
 * profile.
 *
 * @param document The layout profile and the document's compatibility mode.
 * @returns The rules.
 */
export function hiddenTextRules(document: {
  readonly layoutProfile?: string | undefined;
  readonly compatibilityMode?: number | undefined;
}): HiddenTextRules {
  if (document.layoutProfile === 'libreoffice') return { libreOffice: true };
  return (document.compatibilityMode ?? 0) < 15 ? { byLine: true } : {};
}

function isHidden(properties: RunProperties, rules: HiddenTextRules): boolean {
  return properties.hidden === true || (rules.flowed === true && properties.webHidden === true);
}

function hasHiddenMark(p: Paragraph, rules: HiddenTextRules): boolean {
  const mark = p.properties.runProperties;
  return mark?.hidden === true || (rules.libreOffice === true && mark?.specVanish === true);
}

/** Whether anything in a body is hidden, in a table or a text box too. */
function holdsHidden(body: ReadonlyArray<BodyElement>, rules: HiddenTextRules): boolean {
  return body.some((el) => {
    switch (el.kind) {
      case 'paragraph':
        return (
          hasHiddenMark(el.paragraph, rules) ||
          el.paragraph.runs.some((r) => isHidden(r.properties, rules))
        );
      case 'table':
        return el.table.rows.some((row) => row.cells.some((c) => holdsHidden(c.content, rules)));
      case 'shape':
        return shapeHoldsHidden(el.shape, rules);
      case 'image':
        return el.image.hidden === true;
      default:
        return el.chart.hidden === true;
    }
  });
}

function shapeHoldsHidden(shape: ShapeBlock, rules: HiddenTextRules): boolean {
  return shape.hidden === true || shapeTextHoldsHidden(shape, rules);
}

function shapeTextHoldsHidden(shape: ShapeBlock, rules: HiddenTextRules): boolean {
  return (
    (shape.text !== undefined && holdsHidden(shape.text.content, rules)) ||
    (shape.children ?? []).some((member) => shapeHoldsHidden(member.shape, rules))
  );
}

/** Whether a run prints something, or stands for something that does. */
function prints(run: Run): boolean {
  if (run.listMarker === true || run.properties.hidden === true) return false;
  if (run.text !== '') return true;
  return Object.entries(run).some(
    ([key, value]) => value !== undefined && !NOTHING_TO_PRINT.has(key),
  );
}

/** Whether a run is a hidden note reference kept for its note's sake. */
function isKeptReference(run: Run): boolean {
  return (
    run.properties.hidden === true &&
    (run.footnoteRef !== undefined || run.endnoteRef !== undefined)
  );
}

/** A paragraph with its hidden runs left out. */
interface ShownParagraph {
  readonly paragraph: Paragraph;
  /** Its list number, as far as that shows, and the rest of what it prints. */
  readonly marker: ReadonlyArray<Run>;
  readonly runs: ReadonlyArray<Run>;
  /** Whether it prints anything of its own: its number and a hidden reference are none. */
  readonly prints: boolean;
  /** Whether any text of it was hidden. */
  readonly hid: boolean;
}

class HiddenTextFilter {
  /** The notes whose reference is hidden. */
  readonly hiddenNotes = { footnotes: new Set<string>(), endnotes: new Set<string>() };

  constructor(private readonly rules: HiddenTextRules) {}

  /**
   * One story's content, or a cell's, without its hidden text.
   *
   * @param content The content.
   * @param cell    Whether it is a table cell's, whose last mark, the cell's
   *                own, Word cannot hide.
   * @param ends    Indices to carry over (see {@link withoutHiddenText}).
   * @returns The content and those indices in it.
   */
  story(
    content: ReadonlyArray<BodyElement>,
    cell: boolean,
    ends: ReadonlyArray<number> = [],
  ): ShownBody {
    const out: Array<BodyElement> = [];
    const endsAt = new Set(ends);
    const placeOf = new Map<number, number>();
    // The paragraphs being joined, the drawings anchored between them, and
    // what the paragraphs left out hand on to the next that is not.
    let open: Array<ShownParagraph> = [];
    let between: Array<BodyElement> = [];
    // LibreOffice's hidden drawings, which go with the paragraph they are
    // anchored in, the next one.
    let held: Array<BodyElement> = [];
    let bookmarks: Array<string> = [];
    let references: Array<Run> = [];
    let breaks = false;
    const hiddenEnds = new Set<number>();
    const close = (): void => {
      out.push(...between);
      between = [];
      if (open.length === 0) return;
      let paragraph = this.join(open);
      open = [];
      if (bookmarks.length > 0) {
        paragraph = { ...paragraph, bookmarks: [...bookmarks, ...(paragraph.bookmarks ?? [])] };
      }
      if (references.length > 0) {
        paragraph = { ...paragraph, runs: [...references, ...paragraph.runs] };
      }
      if (breaks) {
        paragraph = {
          ...paragraph,
          properties: { ...paragraph.properties, pageBreakBefore: true },
        };
      }
      bookmarks = [];
      references = [];
      breaks = false;
      out.push({ kind: 'paragraph', paragraph: this.withPlacedReferences(paragraph) });
    };

    content.forEach((el, i) => {
      placeOf.set(i, out.length);
      if (el.kind === 'table') {
        close();
        const table = this.table(el.table);
        if (table) out.push(table === el.table ? el : { ...el, table });
        return;
      }
      if (el.kind !== 'paragraph') {
        const block = this.block(el);
        if (!block) return;
        if (isHiddenBlock(block) && isAnchored(block)) {
          held.push(block);
          return;
        }
        // A drawing anchored in the next paragraph stands ahead of it.
        if (open.length > 0 && isAnchored(block)) between.push(block);
        else {
          close();
          out.push(block);
        }
        return;
      }
      const own = this.paragraph(el.paragraph);
      // §17.6.17 — a mark that carries a section's break is the break, which
      // Word hides with it unless the paragraph is an empty one.
      const breakHidden =
        el.paragraph.properties.sectionBreak === true &&
        this.rules.libreOffice !== true &&
        hasHiddenMark(el.paragraph, this.rules) &&
        (own.prints || own.hid);
      if (breakHidden) hiddenEnds.add(i + 1);
      const shown = breakHidden ? { ...own, paragraph: withoutSectionBreak(el.paragraph) } : own;
      const endsHere = endsAt.has(i + 1) && !breakHidden;
      const anchored = held;
      held = [];
      const next = endsHere ? undefined : nextParagraph(content, i + 1);
      const last = !content.slice(i + 1).some((e) => e.kind === 'paragraph' || e.kind === 'table');
      // A frame's or a drop cap's paragraph stands apart from the text.
      const markHidden =
        hasHiddenMark(el.paragraph, this.rules) &&
        shown.paragraph.properties.sectionBreak !== true &&
        el.paragraph.properties.frame === undefined &&
        !endsHere;
      const leftOut = shown.prints
        ? false
        : markHidden
          ? !(last && (cell || (out.length === 0 && open.length === 0))) ||
            (this.rules.libreOffice === true && out.length > 0)
          : this.rules.libreOffice === true && cell && last && shown.hid && out.length > 0;
      if (leftOut) {
        bookmarks.push(...(el.paragraph.bookmarks ?? []));
        references.push(...shown.runs.filter(isKeptReference));
        if (this.rules.libreOffice === true) breaks ||= breaksPage(el.paragraph);
        return;
      }
      if (open.length > 0) between.push(...anchored);
      else out.push(...anchored);
      open.push(shown);
      if (markHidden && shown.prints && next && this.joins(shown.paragraph, next)) return;
      close();
    });
    close();
    out.push(...held);
    placeOf.set(content.length, out.length);
    return {
      body: out,
      ends: ends.map((end) => placeOf.get(end) ?? out.length),
      ...(hiddenEnds.size > 0 ? { hiddenEnds } : {}),
    };
  }

  /** Whether a paragraph whose mark is hidden runs on into the next. */
  private joins(first: Paragraph, next: Paragraph): boolean {
    if (next.properties.frame !== undefined || next.properties.pageBreakBefore === true)
      return false;
    if (this.rules.flowed !== true) return true;
    // A heading keeps its line where there is no page to run it in on: joined,
    // it would be a heading no more, or its text would be one.
    return first.properties.outlineLevel === next.properties.outlineLevel;
  }

  private paragraph(p: Paragraph): ShownParagraph {
    const marker: Array<Run> = [];
    const runs: Array<Run> = [];
    let hid = false;
    for (const run of p.runs) {
      if (!isHidden(run.properties, this.rules)) {
        (run.listMarker === true ? marker : runs).push(run);
        continue;
      }
      if (run.listMarker === true) {
        marker.push(...this.hiddenMarker(run));
        continue;
      }
      hid = true;
      const kept = this.hiddenRun(run);
      if (kept) runs.push(kept);
    }
    return { paragraph: p, marker, runs, prints: runs.some(prints), hid };
  }

  /**
   * A list number whose level is hidden: Word sets the text where it would
   * stand after the number, LibreOffice prints the number.
   */
  private hiddenMarker(run: Run): ReadonlyArray<Run> {
    if (this.rules.libreOffice === true) return [{ ...run, properties: shownRun(run.properties) }];
    if (!run.text.endsWith('\t')) return [];
    return [{ text: '\t', properties: shownRun(run.properties), listMarker: true }];
  }

  /** What is left of a hidden run, if anything is. */
  private hiddenRun(run: Run): Run | undefined {
    const { libreOffice, flowed } = this.rules;
    if (run.footnoteRef !== undefined || run.endnoteRef !== undefined) {
      // The note is numbered, and those after it, whoever prints it; Word
      // prints it, at the foot of the page its reference would stand on, and
      // LibreOffice does not. A medium without pages writes what is referred to.
      if (run.footnoteRef !== undefined) this.hiddenNotes.footnotes.add(run.footnoteRef);
      if (run.endnoteRef !== undefined) this.hiddenNotes.endnotes.add(run.endnoteRef);
      if (flowed === true) return undefined;
      return {
        text: '',
        properties: run.properties,
        ...(run.footnoteRef !== undefined ? { footnoteRef: run.footnoteRef } : {}),
        ...(run.endnoteRef !== undefined ? { endnoteRef: run.endnoteRef } : {}),
        ...(run.customMark === true ? { customMark: true } : {}),
        ...(run.placeId !== undefined ? { placeId: run.placeId } : {}),
      };
    }
    if (libreOffice !== true) return undefined;
    if (
      run.inlineImage !== undefined ||
      run.math !== undefined ||
      run.pageBreak === true ||
      run.columnBreak === true
    ) {
      return { ...run, properties: shownRun(run.properties) };
    }
    return undefined;
  }

  /**
   * A paragraph with each hidden note reference in it given the text that
   * holds its place, so that Word's note stands at the foot of the page the
   * reference is on: no wider than nothing and no taller than the text beside
   * it, or than the mark where there is none. LibreOffice prints no such note.
   */
  private withPlacedReferences(paragraph: Paragraph): Paragraph {
    const { runs } = paragraph;
    if (this.rules.libreOffice === true || !runs.some(isKeptReference)) return paragraph;
    const mark = paragraph.properties.runProperties ?? {};
    return {
      ...paragraph,
      runs: runs.map((run, i) => {
        if (!isKeptReference(run)) return run;
        const before = runs.slice(0, i).filter((r) => r.text !== '' && !isKeptReference(r));
        const last = before[before.length - 1];
        const beside = last ?? runs.slice(i + 1).find(prints);
        const { verticalAlign: _align, ...properties } = beside?.properties ?? mark;
        return {
          ...run,
          text: last && !/\s$/u.test(last.text) ? WORD_JOINER : ZERO_WIDTH_SPACE,
          properties: { ...properties, hidden: true },
        };
      }),
    };
  }

  /**
   * The paragraphs of a run of hidden marks as the one Word prints, each with
   * its hidden text already gone.
   *
   * In compatibility mode 15 it is the LAST of them, whose mark shows, in all
   * but the space before it and the number it opens with, which are the
   * first's; that number shows only where the last is a list's too. After a
   * style separator (§17.3.2.36) it is the FIRST in all but the space after it:
   * its indents, its alignment, its shading and its number or none (our probe
   * vf15, 22.12). Up to mode 14 Word sets each line by the paragraph it begins in: the first
   * line begins at the first one's indent, under its number and on its stops.
   * (Its alignment, shading and rules, which are that paragraph's in Word too,
   * are the last one's here.)
   *
   * @param parts The paragraphs, at least one.
   * @returns The joined paragraph.
   */
  private join(parts: ReadonlyArray<ShownParagraph>): Paragraph {
    const first = parts[0]!;
    const last = parts[parts.length - 1]!;
    if (parts.length === 1) return this.alone(first);
    const { libreOffice, byLine, flowed } = this.rules;
    const separator = first.paragraph.properties.runProperties?.specVanish === true;
    const a = first.paragraph.properties;
    const b = last.paragraph.properties;
    // LibreOffice sets a separator's heading as a frame in the line of the text
    // after it: that paragraph's own properties and number, then the frame's.
    const framed = libreOffice === true && separator;
    const numbered =
      libreOffice === true || byLine === true || separator || b.numbering !== undefined;
    const properties = framed
      ? { ...b, indentFirstLine: pt((b.indentFirstLine ?? 0) + startOf(a)) }
      : libreOffice === true
        ? a
        : separator && byLine !== true
          ? separatedLine(a, b)
          : { ...b, ...spaceBefore(a), ...(byLine === true ? firstLineOf(a, b) : {}) };
    const breaksBefore = a.pageBreakBefore === true;
    const level = flowed === true ? undefined : a.outlineLevel;
    const heading =
      level !== undefined && level < 9 && (b.outlineLevel ?? 9) === 9
        ? { title: outlineTitleOf([...first.marker, ...first.runs]), level: level + 1 }
        : undefined;
    const bookmarks = parts.flatMap((p) => p.paragraph.bookmarks ?? []);
    const entries = parts.flatMap((p) => p.paragraph.outlineEntries ?? []);
    return {
      properties: withShownMark(
        breaksBefore ? { ...properties, pageBreakBefore: true } : properties,
      ),
      runs: [
        ...(framed ? last.marker : []),
        ...(numbered ? first.marker : []),
        ...parts.flatMap((p) => p.runs),
      ],
      ...(bookmarks.length > 0 ? { bookmarks } : {}),
      ...(entries.length > 0 ? { outlineEntries: entries } : {}),
      ...(heading ? { runInHeading: heading } : {}),
    };
  }

  /** A paragraph not joined with another, its hidden runs gone and its mark shown. */
  private alone({ paragraph, marker, runs, prints: shows, hid }: ShownParagraph): Paragraph {
    if (!hid && !hasHiddenMark(paragraph, this.rules)) {
      return runs.length + marker.length === paragraph.runs.length &&
        marker.every((run) => paragraph.runs.includes(run))
        ? paragraph
        : { ...paragraph, runs: [...marker, ...runs] };
    }
    // A cell's last mark, hidden with all its text, leaves an empty line, and
    // no number on it.
    const markHidden = hasHiddenMark(paragraph, this.rules);
    const number = !shows && markHidden ? [] : marker;
    const { sectionBreak, ...properties } = withShownMark(paragraph.properties);
    // LibreOffice, and Word in mode 15, leave the line of a section break's
    // paragraph that held hidden text, where one that held none, or a hidden
    // mark, is no line.
    const isBreak = sectionBreak === true && !(this.rules.byLine !== true && hid && !markHidden);
    return {
      ...paragraph,
      properties: isBreak ? { ...properties, sectionBreak } : properties,
      runs: [...number, ...runs],
    };
  }

  /** A drawing, or `undefined` where it is hidden and so left out. */
  private block(
    el: Exclude<BodyElement, { kind: 'paragraph' | 'table' }>,
  ): Exclude<BodyElement, { kind: 'paragraph' | 'table' }> | undefined {
    const shown = this.rules.libreOffice === true;
    if (el.kind === 'image') return el.image.hidden === true && !shown ? undefined : el;
    if (el.kind === 'chart') return el.chart.hidden === true && !shown ? undefined : el;
    if (el.shape.hidden === true && !shown) return undefined;
    const shape = this.shape(el.shape);
    return shape === el.shape ? el : { ...el, shape };
  }

  private shape(shape: ShapeBlock): ShapeBlock {
    if (!shapeTextHoldsHidden(shape, this.rules)) return shape;
    return {
      ...shape,
      ...(shape.text
        ? { text: { ...shape.text, content: this.story(shape.text.content, false).body } }
        : {}),
      ...(shape.children
        ? { children: shape.children.map((m) => ({ ...m, shape: this.shape(m.shape) })) }
        : {}),
    };
  }

  /** A table without its hidden rows and text; `undefined` where no row is left. */
  private table(table: Table): Table | undefined {
    if (!table.rows.some((row) => row.cells.some((c) => holdsHidden(c.content, this.rules)))) {
      return table;
    }
    const gone = table.rows.map((row) => this.isHiddenRow(row));
    if (gone.every(Boolean)) return undefined;
    const merges = mergesWithout(table.rows, gone);
    const rows = table.rows.flatMap((row, i): Array<TableRow> => {
      if (gone[i]) return [];
      const cells = row.cells.map((c, k): TableCell => {
        const content = holdsHidden(c.content, this.rules)
          ? this.story(c.content, true).body
          : c.content;
        const merge = merges[i]?.[k];
        if (content === c.content && merge === c.properties.merge) return c;
        const { merge: _was, ...properties } = c.properties;
        return { ...c, properties: merge ? { ...properties, merge } : properties, content };
      });
      return [{ ...row, cells }];
    });
    return { ...table, rows };
  }

  /**
   * Whether a row is left out: in Word one that says so itself (§17.4.20) and
   * holds nothing but hidden text under hidden marks, however tall it is
   * stated to be; the same row without that is printed, empty. LibreOffice
   * goes by the text alone, and leaves a row stated a height.
   */
  private isHiddenRow(row: TableRow): boolean {
    const { libreOffice } = this.rules;
    if (libreOffice === true ? row.properties.height !== undefined : !row.properties.hidden) {
      return false;
    }
    return row.cells.every((cell) => this.isHiddenContent(cell.content));
  }

  private isHiddenContent(content: ReadonlyArray<BodyElement>): boolean {
    return content.every((el) => {
      if (el.kind === 'table') return el.table.rows.every((row) => this.isHiddenRow(row));
      if (el.kind !== 'paragraph') return this.block(el) === undefined;
      const shown = this.paragraph(el.paragraph);
      if (shown.prints) return false;
      return (
        hasHiddenMark(el.paragraph, this.rules) || (this.rules.libreOffice === true && shown.hid)
      );
    });
  }
}

/** The next paragraph of a content, where nothing but anchored drawings comes before it. */
function nextParagraph(content: ReadonlyArray<BodyElement>, from: number): Paragraph | undefined {
  for (let i = from; i < content.length; i++) {
    const el = content[i]!;
    if (el.kind === 'paragraph') return el.paragraph;
    if (el.kind === 'table' || !isAnchored(el)) return undefined;
  }
  return undefined;
}

function isHiddenBlock(el: BodyElement): boolean {
  if (el.kind === 'image') return el.image.hidden === true;
  if (el.kind === 'shape') return el.shape.hidden === true;
  return el.kind === 'chart' && el.chart.hidden === true;
}

function isAnchored(el: BodyElement): boolean {
  if (el.kind === 'image') return el.image.float !== undefined;
  if (el.kind === 'shape') return el.shape.float !== undefined;
  return el.kind === 'chart' && el.chart.float !== undefined;
}

/** Whether a paragraph left out had a page break in it, or before it. */
function breaksPage(p: Paragraph): boolean {
  return p.properties.pageBreakBefore === true || p.runs.some((run) => run.pageBreak === true);
}

/** A run's properties without its being hidden. */
function shownRun(properties: RunProperties): RunProperties {
  const { hidden: _hidden, webHidden: _web, specVanish: _spec, ...rest } = properties;
  return rest;
}

/** A paragraph's properties with its mark shown. */
function withShownMark(properties: ParagraphProperties): ParagraphProperties {
  const mark = properties.runProperties;
  if (mark?.hidden !== true && mark?.specVanish !== true) return properties;
  return { ...properties, runProperties: shownRun(mark) };
}

/** A paragraph's space before, as the properties that state it. */
function spaceBefore(p: ParagraphProperties): Partial<ParagraphProperties> {
  return {
    ...(p.spacingBefore !== undefined ? { spacingBefore: p.spacingBefore } : {}),
    ...(p.spacingBeforeAuto !== undefined ? { spacingBeforeAuto: p.spacingBeforeAuto } : {}),
    ...(p.spacingBeforeAutoIdle === true ? { spacingBeforeAutoIdle: true } : {}),
    ...(p.spacingBeforeLines !== undefined ? { spacingBeforeLines: p.spacingBeforeLines } : {}),
  };
}

function withoutSectionBreak(paragraph: Paragraph): Paragraph {
  const { sectionBreak: _break, ...properties } = paragraph.properties;
  return { ...paragraph, properties };
}

/**
 * The line a style separator makes of a heading and the text after it, in
 * compatibility mode 15: the heading's, with the text's space after, and no
 * heading as a whole.
 */
function separatedLine(
  heading: ParagraphProperties,
  text: ParagraphProperties,
): ParagraphProperties {
  const {
    spacingAfter: _after,
    spacingAfterAuto: _auto,
    spacingAfterAutoIdle: _idle,
    spacingAfterLines: _lines,
    outlineLevel: _level,
    ...line
  } = heading;
  return {
    ...line,
    ...(text.spacingAfter !== undefined ? { spacingAfter: text.spacingAfter } : {}),
    ...(text.spacingAfterAuto !== undefined ? { spacingAfterAuto: text.spacingAfterAuto } : {}),
    ...(text.spacingAfterAutoIdle === true ? { spacingAfterAutoIdle: true } : {}),
    ...(text.spacingAfterLines !== undefined ? { spacingAfterLines: text.spacingAfterLines } : {}),
    ...(text.outlineLevel !== undefined ? { outlineLevel: text.outlineLevel } : {}),
  };
}

/** How far in from the margin a paragraph's first line begins. */
function startOf(p: ParagraphProperties): number {
  return (p.indentLeft ?? 0) + (p.indentFirstLine ?? 0);
}

/**
 * What sets a joined paragraph's first line as its first paragraph's, up to
 * compatibility mode 14: the indent it begins at, and the stops, the hanging
 * indent's among them, that its number and its tabs run to.
 */
function firstLineOf(
  first: ParagraphProperties,
  last: ParagraphProperties,
): Partial<ParagraphProperties> {
  const left = first.indentLeft ?? 0;
  const start = startOf(first);
  const own = last.tabs ?? [];
  const hanging = start < left ? [{ positionPt: pt(left), alignment: 'left' as const }] : [];
  const added = [...(first.tabs ?? []), ...hanging].filter(
    (tab) => !own.some((o) => Math.abs(o.positionPt - tab.positionPt) < 0.01),
  );
  return {
    indentFirstLine: pt(start - (last.indentLeft ?? 0)),
    ...(added.length > 0
      ? { tabs: [...own, ...added].sort((x, y) => x.positionPt - y.positionPt) }
      : {}),
  };
}

/**
 * §17.4.85 — each cell's place in its vertical merge once some rows are gone:
 * the first cell left of a merge opens it, the last closes it, and one left
 * alone is merged with nothing.
 *
 * @param rows The table's rows.
 * @param gone Whether each is left out.
 * @returns Each row's cells' merges.
 */
function mergesWithout(
  rows: ReadonlyArray<TableRow>,
  gone: ReadonlyArray<boolean>,
): ReadonlyArray<ReadonlyArray<CellMerge | undefined>> {
  const out = rows.map((row) => row.cells.map((c) => c.properties.merge));
  if (!gone.some(Boolean)) return out;
  // The open merge of each column, as the cells of it that are left.
  const groups = new Map<number, Array<readonly [number, number]>>();
  const settle = (column: number): void => {
    const cells = groups.get(column) ?? [];
    groups.delete(column);
    cells.forEach(([r, c], i) => {
      out[r]![c] =
        cells.length === 1
          ? undefined
          : i === 0
            ? 'start'
            : i === cells.length - 1
              ? 'end'
              : 'middle';
    });
  };
  rows.forEach((row, r) => {
    let column = row.properties.gridBefore ?? 0;
    row.cells.forEach((cell, c) => {
      const { merge, colSpan } = cell.properties;
      if (merge === undefined || merge === 'start') settle(column);
      if (merge !== undefined) {
        const group = groups.get(column) ?? [];
        if (!gone[r]) group.push([r, c]);
        groups.set(column, group);
        if (merge === 'end') settle(column);
      }
      column += colSpan ?? 1;
    });
  });
  for (const column of [...groups.keys()]) settle(column);
  return out;
}
