// The spaces between two paragraphs, one under the other, that are left out.

import type { ResolvedParagraphProperties } from './types';

/** A paragraph as far as the spaces round it go. */
export interface SpacedParagraph {
  readonly resolved: ResolvedParagraphProperties;
  /** The style it names itself. */
  readonly styleId: string | undefined;
}

/** Which of the spaces between two paragraphs go (see {@link droppedSpaces}). */
export interface DroppedSpaces {
  /** The upper paragraph's space after. */
  readonly after: boolean;
  /** The lower paragraph's space before. */
  readonly before: boolean;
}

export const KEEP_BOTH: DroppedSpaces = { after: false, before: false };

/**
 * §17.3.1.1/§17.3.1.3 — no automatic space stands between two items of one
 * list, the upper one's or the lower one's. Two lists keep theirs. (Word for
 * Mac's PDFs of our probe at, 22.12. LibreOffice keeps the lower one's under an
 * item whose own space after is not automatic, and drops them in a document
 * that gives no automatic space too, where Word does not: atn.)
 *
 * @param above         The upper paragraph.
 * @param below         The lower one.
 * @param byLibreOffice Whether LibreOffice sets the document.
 * @returns Which of the two spaces go.
 */
export function droppedAutoSpaces(
  { resolved: above }: SpacedParagraph,
  { resolved: below }: SpacedParagraph,
  byLibreOffice: boolean,
): DroppedSpaces {
  const list = above.numbering?.numId;
  if (list === undefined || list !== below.numbering?.numId) return KEEP_BOTH;
  const idle = byLibreOffice && above.spacingAfterAutoIdle === true;
  const after = idle || above.spacingAfterAuto !== undefined;
  const automatic = byLibreOffice
    ? (below.spacingBeforeAuto ?? below.spacingBeforeAutoIdle)
    : below.spacingBeforeAuto;
  const before = automatic !== undefined && (after || !byLibreOffice);
  return after || before ? { after, before } : KEEP_BOTH;
}

/**
 * §17.3.1.9 `w:contextualSpacing` — which of the spaces between two paragraphs
 * set one under the other go. A paragraph that asks loses its space after when
 * the one below is in the same style, and its space before when the one above
 * is; the other paragraph keeps its own. It is how a list sits together while
 * keeping its distance from the text around it.
 *
 * Measured in Word for Mac on a probe of dash-bulleted items between headings,
 * all of one style, each gap read ±0.8pt: no space between the items, in the
 * body and in a table cell alike (12.65pt line to line, 19.8 after a heading);
 * an asking paragraph's 12pt after gone above a plain one (11.9), a plain
 * one's 12pt before kept under an asking one (23.75); both kept between two
 * styles (19.8). Word also takes a paragraph that names no style to be in the
 * one that is the default (12.7 between such a paragraph and one naming
 * Normal); the readers fold the styles into the body before layout, so that
 * pair still reads as two styles here.
 *
 * An automatic space between two items of one list goes as well (see
 * {@link droppedAutoSpaces}).
 *
 * @param above         The upper paragraph.
 * @param below         The lower one.
 * @param byLibreOffice Whether LibreOffice sets the document.
 * @returns Which of the two spaces go.
 */
export function droppedSpaces(
  above: SpacedParagraph,
  below: SpacedParagraph,
  byLibreOffice: boolean,
): DroppedSpaces {
  const automatic = droppedAutoSpaces(above, below, byLibreOffice);
  if (automatic.after || automatic.before) return automatic;
  const { contextualSpacing: after } = above.resolved;
  const { contextualSpacing: before } = below.resolved;
  if ((!after && !before) || above.styleId !== below.styleId) return KEEP_BOTH;
  return { after, before };
}
