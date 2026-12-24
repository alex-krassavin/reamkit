// §17.3.1.37 `w:tab` — a page of HTML has no tab stops. What stands before a tab goes into a
// box as wide as the way to its stop, so that what follows begins there in whatever face the
// reader has. The width of the words says only which stop that is.

import type { Paragraph, Run } from '@/core/document-model';
import type { Pt } from '@/core/ir';
import type { ResolvedParagraphProperties, ResolvedRunProperties } from '@/core/style-cascade';
import { isSmallCapital, smallCapitalPt } from '@/core/document-model/small-capitals';
import { TAB_LEADER_CHARS, nextTabStop } from '@/core/document-model/tab-stops';
import { aboutWideLetter } from '@/core/drawingml/words-room';

/** What a line with tabs is written as, piece by piece. */
export type TabPiece =
  /** Runs in line, as they are. */
  { readonly runs: ReadonlyArray<Run>; readonly box?: undefined } | { readonly box: TabBox };

/** The way to a tab stop. */
export interface TabBox {
  /** What stands before the tab. */
  readonly runs: ReadonlyArray<Run>;
  /** The run the tab is in, whose looks the gap has. */
  readonly tab: Run;
  /** How far the stop is from where the box begins, in points: `undefined` where it is out of reach. */
  readonly widePt: number | undefined;
  /** …and that from where the lines of the paragraph do: less than nothing in a hanging line. */
  readonly fromPt: number;
  /** The character the gap is filled with. */
  readonly leader?: string;
  /** What ends at the stop, where it aligns its text right. */
  readonly after?: ReadonlyArray<Run>;
}

/** What stands on a line up to a tab, or to the line's end. */
interface Stretch {
  readonly runs: Array<Run>;
  tab?: Run;
}

/** What the widths of a paragraph are told by. */
export interface TabRoom {
  /** The looks of a run, its styles resolved. */
  readonly lookOf: (run: Run) => ResolvedRunProperties;
  /** How wide the column is, where the page knows. */
  readonly columnPt: number | undefined;
  /** §17.15.1.25 — how far apart the automatic stops of a document are, where it says. */
  readonly gridPt: Pt | undefined;
  /** Whether Word sets the text. */
  readonly inWord: boolean;
}

/** The mark of a note, raised, in shares of its size. */
const NOTE_MARK = 0.35;

/** The lines of a paragraph, as its breaks part them, each cut at its tabs. */
function stretches(runs: ReadonlyArray<Run>): Array<Array<Stretch>> {
  const lines: Array<Array<Stretch>> = [[{ runs: [] }]];
  for (const run of runs) {
    // A part of the text each, a tab and a break one of their own.
    const isWhole = !/[\t\n]/u.test(run.text);
    const parts: Array<string | undefined> = isWhole ? [undefined] : run.text.split(/([\t\n])/u);
    // What parts a slide's bullet from its words may be a blank as well.
    if (run.listMarkerIndentPt !== undefined && !run.text.includes('\t')) parts.push('\t');
    for (const part of parts) {
      if (part === '') continue;
      const line = lines.at(-1)!;
      const at = line.at(-1)!;
      if (part === '\t') {
        at.tab = { ...run, text: part };
        line.push({ runs: [] });
        continue;
      }
      at.runs.push(part === undefined ? run : { ...run, text: part });
      if (part === '\n') lines.push([{ runs: [] }]);
    }
  }
  return lines;
}

/** About how wide runs are, in points, without the blanks at their end if asked. */
function widthOf(runs: ReadonlyArray<Run>, room: TabRoom, inkOnly = false): number {
  let [wide, ink] = [0, 0];
  for (const run of runs) {
    const look = room.lookOf(run);
    if (run.inlineImage) ink = wide += run.inlineImage.width;
    if (run.footnoteRef !== undefined || run.endnoteRef !== undefined) {
      ink = wide += NOTE_MARK * look.fontSizePt;
      continue;
    }
    const letter = aboutWideLetter(look);
    for (const ch of run.text) {
      if (ch === '\n') continue;
      const isSmall = look.smallCaps && !look.caps && isSmallCapital(ch, room.inWord);
      const sizePt = isSmall ? smallCapitalPt(look.fontSizePt, room.inWord) : look.fontSizePt;
      wide += letter(isSmall || look.caps ? ch.toUpperCase() : ch) * sizePt;
      if (ch !== ' ') ink = wide;
    }
  }
  return inkOnly ? ink : wide;
}

/** The part of runs that stands before the first decimal point, the whole where there is none. */
function beforePoint(runs: ReadonlyArray<Run>): ReadonlyArray<Run> {
  const at = runs.findIndex((run) => run.text.includes('.'));
  if (at < 0) return runs;
  const run = runs[at]!;
  return [...runs.slice(0, at), { ...run, text: run.text.slice(0, run.text.indexOf('.')) }];
}

/**
 * A paragraph with tabs, as boxes that reach to their stops.
 *
 * @param paragraph Its runs.
 * @param resolved  Its properties, its styles resolved.
 * @param room      What its widths are told by.
 * @returns The pieces, in order.
 */
export function tabPieces(
  { runs }: Pick<Paragraph, 'runs'>,
  resolved: ResolvedParagraphProperties,
  room: TabRoom,
): Array<TabPiece> {
  const pieces: Array<TabPiece> = [];
  const { indentLeft: bodyPt, indentRight, indentFirstLine, tabs } = resolved;
  const gridPt = resolved.defaultTabStopPt ?? room.gridPt;
  const stops = { tabs, ...(gridPt === undefined ? {} : { defaultTabStopPt: gridPt }) };
  const columnPt = room.columnPt ?? Infinity;
  const lineEnd = columnPt - Math.max(0, indentRight);
  stretches(runs).forEach((line, n) => {
    const hangingAt = n === 0 && indentFirstLine < 0 ? bodyPt : undefined;
    let x = bodyPt + (n === 0 ? indentFirstLine : 0);
    line.forEach((here, i) => {
      const { tab } = here;
      if (!tab) {
        if (here.runs.length > 0) pieces.push({ runs: here.runs });
        return;
      }
      const box = { runs: here.runs, tab, fromPt: x - bodyPt };
      // A slide's words begin so far from where their bullet does, or right behind it.
      const bulletPt = tab.listMarkerIndentPt;
      const end = x + widthOf(here.runs, room);
      if (bulletPt !== undefined) {
        pieces.push({ box: { ...box, widePt: Math.max(0, bulletPt) } });
        x = Math.max(end, x + bulletPt);
        return;
      }
      // Words that go on over more than one line: where the last of them ends.
      const lineWide = lineEnd - bodyPt;
      const isWrapped = end > lineEnd && lineWide > 0;
      let at = isWrapped ? bodyPt + ((end - bodyPt) % lineWide) : end;
      let isApart = isWrapped;
      let to = nextTabStop(stops, at, hangingAt, lineEnd);
      // A left stop of the paragraph's own may lie past its indent, one of the grid may not,
      // and none past the column: the tab goes to the next line, and there on from its start.
      const isLeft = (): boolean => !to.isOwn || to.stop?.alignment === 'left';
      const isReached = (): boolean =>
        !isLeft() || to.positionPt <= (to.isOwn ? columnPt : lineEnd) + 0.01;
      if (!isReached() && at > bodyPt + 0.01) {
        [at, isApart] = [bodyPt, true];
        to = nextTabStop(stops, at, undefined, lineEnd);
      }
      const { positionPt, stop, isOwn } = to;
      const leader = isOwn && stop?.leader ? { leader: TAB_LEADER_CHARS[stop.leader] } : {};
      const aligned = isOwn ? stop?.alignment : 'left';
      const next = line[i + 1]!;
      if (aligned === 'right') {
        const after = next.runs.splice(0, next.runs.length);
        const breaks = after.at(-1)?.text === '\n' ? after.splice(-1) : [];
        next.runs.push(...breaks);
        // Past the column's end a right stop is at the end of the line.
        const stopPt = positionPt > columnPt ? lineEnd : positionPt;
        pieces.push({ box: { ...box, widePt: stopPt - x, ...leader, after } });
        x = stopPt;
        return;
      }
      let target = positionPt;
      if (aligned === 'center') target -= widthOf(next.runs, room, true) / 2;
      else if (aligned === 'decimal') target -= widthOf(beforePoint(next.runs), room, true);
      if (isApart) pieces.push({ runs: here.runs });
      const from = isApart ? { runs: [], tab, fromPt: at - bodyPt } : box;
      const goesTo = isReached() ? Math.max(at, target) : undefined;
      const widePt = goesTo === undefined ? undefined : goesTo - (isApart ? at : x);
      pieces.push({ box: { ...from, widePt, ...leader } });
      x = goesTo ?? at;
    });
  });
  return pieces;
}
