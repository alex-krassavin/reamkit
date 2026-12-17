// What a footnote or an endnote prints, at its reference and at its own mark,
// as Word prints it: the PDF layout and the HTML writer both label notes so.
//
// ECMA-376 Part 1 §17.11 — footnotes and endnotes each keep their own count,
// in the order the body refers to them, whatever their ids. Word for Mac,
// measured on fn2.docx and on the .doc Word saves of it: a document that names
// no numerals prints its footnotes 1, 2, 3 and its endnotes i, ii, iii, and a
// note with a mark of its own (§17.11.14) prints the mark and takes no number,
// so fn2.docx's footnotes read 1, *, 2, 3.

import type { BodyElement, NumberingFormat } from '@/core/document-model';
import { formatCounter } from '@/core/numbering/formats';

/** The two kinds of note, each with a count of its own. */
export type NoteKind = 'footnote' | 'endnote';

/** The numerals each kind of note prints its numbers in. */
export interface NoteFormats {
  readonly footnote: NumberingFormat;
  readonly endnote: NumberingFormat;
}

/** What each note's reference and its own mark print, by kind and id. */
export interface NoteLabels {
  readonly footnote: ReadonlyMap<string, string>;
  readonly endnote: ReadonlyMap<string, string>;
}

/**
 * §17.11.17 — Word's numerals for a document that names none: footnotes 1, 2,
 * 3 and endnotes i, ii, iii.
 */
export const WORD_NOTE_FORMATS: NoteFormats = { footnote: 'decimal', endnote: 'lowerRoman' };

/**
 * The numerals a document's notes print in: its own (`w:footnotePr` /
 * `w:endnotePr`, a .doc section's `sprmSNfcFtnRef` / `sprmSNfcEdnRef`), or
 * Word's where it names none.
 *
 * @param doc The document, or the render options that carry its formats.
 * @returns The numerals of each kind of note.
 */
export function noteFormatsOf(doc: {
  readonly footnoteFormat?: NumberingFormat;
  readonly endnoteFormat?: NumberingFormat;
}): NoteFormats {
  return {
    footnote: doc.footnoteFormat ?? WORD_NOTE_FORMATS.footnote,
    endnote: doc.endnoteFormat ?? WORD_NOTE_FORMATS.endnote,
  };
}

/**
 * Notes counted as their references come, in reading order: each note's place
 * among the notes of its kind, and the label its reference and its own mark
 * print — its number in the numerals of its kind, or nothing for a note with a
 * mark of its own, which takes no number.
 */
export class NoteCount {
  /** Each note's place in its count, by kind and id: the order the notes come in. */
  readonly places: {
    readonly footnote: Map<string, number>;
    readonly endnote: Map<string, number>;
  } = { footnote: new Map(), endnote: new Map() };

  /** What each note's reference and its own mark print, by kind and id. */
  readonly labels: {
    readonly footnote: Map<string, string>;
    readonly endnote: Map<string, string>;
  } = { footnote: new Map(), endnote: new Map() };

  // How many notes of each kind have printed a number so far.
  private readonly shown = { footnote: 0, endnote: 0 };

  /**
   * @param formats The numerals each kind of note prints in.
   */
  constructor(private readonly formats: NoteFormats = WORD_NOTE_FORMATS) {}

  /**
   * Count a reference to a note: the first reference to it gives the note its
   * place and its label, and every later one prints the same.
   *
   * @param kind       Which kind of note the reference is to.
   * @param id         The note's id.
   * @param customMark Whether the reference carries a mark of its own
   *                   (`Run.customMark`): the note then takes no number.
   * @returns The note's label: its number, or `''` for a note with a mark of
   *          its own.
   */
  take(kind: NoteKind, id: string, customMark: boolean): string {
    let label = this.labels[kind].get(id);
    if (label === undefined) {
      this.places[kind].set(id, this.places[kind].size + 1);
      label = customMark ? '' : formatCounter(this.formats[kind], ++this.shown[kind]);
      this.labels[kind].set(id, label);
    }
    return label;
  }
}

/**
 * A note's content with its own mark printed: the label replaces the note's
 * own-number placeholder (`Run.noteNumber`, `w:footnoteRef`), superscript, or
 * leads the note when the source omitted the placeholder. A note with a mark
 * of its own has no number to print (its label is empty): its text starts
 * with the mark.
 *
 * @param content The note's content.
 * @param label   The note's label (see {@link NoteCount.take}).
 * @returns The content with the label in place; the input when there is
 *          nothing to print.
 */
export function substituteNoteNumber(
  content: ReadonlyArray<BodyElement>,
  label: string,
): ReadonlyArray<BodyElement> {
  const hasPlaceholder = content.some(
    (el) => el.kind === 'paragraph' && el.paragraph.runs.some((r) => r.noteNumber),
  );
  const out = content.map((el) => {
    if (el.kind !== 'paragraph') return el;
    if (!el.paragraph.runs.some((r) => r.noteNumber)) return el;
    return {
      kind: 'paragraph' as const,
      paragraph: {
        ...el.paragraph,
        runs: el.paragraph.runs.map((r) =>
          r.noteNumber
            ? {
                ...r,
                text: label,
                properties: { ...r.properties, verticalAlign: 'superscript' as const },
              }
            : r,
        ),
      },
    };
  });
  if (hasPlaceholder || out.length === 0 || label === '') return out;
  const first = out[0]!;
  if (first.kind !== 'paragraph') return out;
  return [
    {
      kind: 'paragraph',
      paragraph: {
        ...first.paragraph,
        runs: [
          {
            text: `${label} `,
            properties: { verticalAlign: 'superscript' as const },
          },
          ...first.paragraph.runs,
        ],
      },
    },
    ...out.slice(1),
  ];
}
