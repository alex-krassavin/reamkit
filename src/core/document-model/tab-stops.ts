// §17.3.1.37 `w:tab` — which position a tab goes to. The page and HTML both ask here.

import type { Pt } from '@/core/ir';
import type { TabStop } from './types';

/**
 * The automatic tab stops' interval when a document names none: §17.15.1.25
 * reads an absent `w:defaultTabStop` as 720 twips, half an inch. A document
 * that names one is laid on its own (`ParagraphProperties.defaultTabStopPt`).
 */
export const DEFAULT_TAB_STOP_PT = 36;

/** §17.18.89 — the character a leader fills the way to its stop with. */
export const TAB_LEADER_CHARS: Readonly<Record<NonNullable<TabStop['leader']>, string>> = {
  dot: '.',
  hyphen: '-',
  underscore: '_',
  middleDot: '\u00b7',
};

/** What a paragraph says of its tabs, once its styles are resolved. */
export interface TabStops {
  readonly tabs: ReadonlyArray<TabStop>;
  readonly defaultTabStopPt?: Pt;
}

/** Where a tab goes. */
export interface TabTarget {
  /** Its distance from the text margin, in points. */
  readonly positionPt: number;
  /** The first of the paragraph's own stops past the tab, whether the tab goes there or not. */
  readonly stop: TabStop | undefined;
  /** Whether it does. */
  readonly isOwn: boolean;
}

/**
 * Where a tab stop stands, from the text margin. §17.3.3.23 — an absolute
 * position tab has no distance of its own: it reaches for the middle or the
 * far side of the column, wherever those fall.
 *
 * @param stop             The stop.
 * @param availableWidthPt The line's width.
 * @returns Its position, in points.
 */
export function tabStopAt(stop: TabStop, availableWidthPt: number): number {
  if (stop.relativeTo === 'center') return availableWidthPt / 2;
  if (stop.relativeTo === 'right') return availableWidthPt;
  return stop.positionPt;
}

/**
 * The position a tab goes to: the first of the paragraph's own past where it stands, the
 * hanging indent if that comes before, or the next of the document's automatic grid.
 *
 * @param resolved         The paragraph's resolved properties: its stops and its grid.
 * @param x                Where the tab stands, from the text margin.
 * @param hangingAt        Where the body of a paragraph with a hanging indent begins, on its
 *                         first line.
 * @param availableWidthPt The line's width.
 * @returns The position, and the stop.
 */
export function nextTabStop(
  resolved: TabStops,
  x: number,
  hangingAt: number | undefined,
  availableWidthPt: number,
): TabTarget {
  const stop = resolved.tabs.find((sp) => tabStopAt(sp, availableWidthPt) > x + 0.01);
  // A hanging indent is itself a tab stop (§17.3.1.12): the first line starts
  // out at the negative offset and the tab after the marker brings the text
  // back to the body indent. dont-add-new-styles.docx numbers three levels
  // that way — `w:ind w:left="360" w:hanging="360"` and no stop of its own —
  // and sending the tab to the default half-inch grid instead put every
  // caption 18pt past where Word and LibreOffice place it.
  const hangingStop = hangingAt !== undefined && hangingAt > x + 0.01 ? hangingAt : undefined;
  const ownAt = stop && tabStopAt(stop, availableWidthPt);
  if (ownAt !== undefined && (hangingStop === undefined || ownAt <= hangingStop)) {
    return { positionPt: ownAt, stop, isOwn: true };
  }
  if (hangingStop !== undefined) return { positionPt: hangingStop, stop, isOwn: false };
  // §17.15.1.25 — past every stop of its own, a tab falls to the document's
  // automatic grid, counted from the text margin, not the indent. Word lays
  // a 708-twip grid at 35.4pt steps (ten tabs end at 354pt where a 720-twip
  // one ends at 360), and twelve tabs and 42pt of Courier fit a 468pt line
  // on it where at 36pt they wrap; LibreOffice agrees. A grid of zero is no
  // grid: there both give a tab no width at all. A hair short of a stop of the
  // grid is at it, as at one of the paragraph's own: "Boeing: " on a slide of
  // 42474-2.ppt ends 0.009pt before one, and its two tabs reached no further
  // than the first of the rows' above it.
  const grid = resolved.defaultTabStopPt ?? DEFAULT_TAB_STOP_PT;
  const gridAt = grid > 0 ? (Math.floor((x + 0.01) / grid) + 1) * grid : x;
  return { positionPt: gridAt, stop, isOwn: false };
}
