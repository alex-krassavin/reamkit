// What a page shows of a line that is set in a box the page's edge cuts: a
// sheet is laid out whole and then cut into pages, so the words of one of its
// cells may stand on two of them.
import type { Line, TextLineItem, Token } from '@/layout/page-doc';
import { pt } from '@/core/ir';
import { computeJustifyExtra, tokenPlaces } from '@/layout/line-paint';

/**
 * The part of a page a box's words show in, down from the page's top. An edge the
 * page does not cut the box at is as far away as can be: what the box's own edge
 * hides stays with the words of the page that edge is on.
 */
export interface CutWindow {
  readonly left: number;
  readonly right: number;
  readonly top: number;
  readonly bottom: number;
}

/** How little of a letter may stand past an edge and be none of it: the noise of the sums. */
const HAIR_PT = 0.05;

/** What a word draws, from where it begins on its line and up and down from its baseline. */
interface Ink {
  readonly from: number;
  readonly to: number;
  readonly above: number;
  readonly below: number;
}

/**
 * What of a line stands in a window: its words that show there, each whole, at
 * the places they have in the whole line, behind a cut at the window's edge
 * where one of them crosses it. A word an edge goes through is so on both sides
 * of it, and one that is not to be seen on neither.
 *
 * @param item  The line, where it stands in its box.
 * @param shown What the page shows of the box.
 * @returns The line the page has, or undefined where none of its words show.
 */
export function lineInWindow(item: TextLineItem, shown: CutWindow): TextLineItem | undefined {
  const { tokens, maxFontSizePt } = item.line;
  const places = tokenPlaces(item.line);
  // Where the words that show stand, by their index.
  const seen = new Map<number, CutWindow>();
  for (const [i, token] of tokens.entries()) {
    if (isBlank(token)) continue;
    const box = onPage(item, inkOf(token, places[i]!, maxFontSizePt));
    if (meets(box, shown)) seen.set(i, box);
  }
  if (seen.size === 0) return undefined;
  // The blanks between them stay, and none before or after them.
  const starts = [...seen.keys()].map((i) => places[i]!);
  const [first, last] = [Math.min(...starts), Math.max(...starts)];
  const stays = tokens.map((token, i) =>
    isBlank(token) ? places[i]! > first && places[i]! < last : seen.has(i),
  );
  const part = stays.every(Boolean) ? item : partOf(item, stays, first);
  const boxes = [...seen.values()];
  if (!item.clip && boxes.every((box) => isInside(box, shown))) return part;
  return { ...part, clip: cutTo(item, shown, boxes) };
}

/** Where on a line its first word's ink begins and its last one's ends, or undefined for a blank one. */
export function inkSpan(line: Line): { readonly from: number; readonly to: number } | undefined {
  const places = tokenPlaces(line);
  const inks = line.tokens.flatMap((token, i) =>
    isBlank(token) ? [] : [inkOf(token, places[i]!, line.maxFontSizePt)],
  );
  if (inks.length === 0) return undefined;
  return {
    from: Math.min(...inks.map((ink) => ink.from)),
    to: Math.max(...inks.map((ink) => ink.to)),
  };
}

/** A line with some of its tokens, the first of them where it stood. */
function partOf(item: TextLineItem, stays: ReadonlyArray<boolean>, from: number): TextLineItem {
  const { line } = item;
  const tokens = line.tokens.filter((_, i) => stays[i]);
  const extra = computeJustifyExtra(line);
  const contentWidthPt = tokens.reduce((sum, t) => sum + t.widthPt, 0);
  const spaces = tokens.filter((t) => t.kind === 'text' && t.isSpace).length;
  const part: Line = {
    ...line,
    tokens,
    contentWidthPt,
    availableWidthPt: contentWidthPt + spaces * extra,
  };
  const turn = ((item.rotationDeg ?? 0) * Math.PI) / 180;
  return {
    ...item,
    line: part,
    originX: pt(item.originX + from * Math.cos(turn)),
    baselineY: pt(item.baselineY - from * Math.sin(turn)),
  };
}

/** Whether a token shows nothing: a blank, with no line under it or through it. */
function isBlank(token: Token): boolean {
  if (token.kind !== 'text' || !(token.isSpace || token.text.trim() === '')) return false;
  const { underline, strike } = token.resolvedRun;
  return underline === 'none' && !strike;
}

function inkOf(token: Token, place: number, sizePt: number): Ink {
  const end = place + token.widthPt;
  if (token.kind !== 'text') return { from: place, to: end, above: sizePt, below: 0 };
  const { above, below, left, right } = token.font.measure.textInkPt(token.text, token.fontSizePt);
  const { underline, strike } = token.resolvedRun;
  // A rule under or through a word is as long as it, and hangs under it.
  if (underline !== 'none' || strike) {
    return { from: place, to: end, above, below: Math.max(below, token.fontSizePt * 0.2) };
  }
  const scale = token.synthetic?.widthScale ?? 1;
  return { from: place + left * scale, to: end - right * scale, above, below };
}

/** Where a word's ink stands on the page, its line turned as it is. */
function onPage(item: TextLineItem, ink: Ink): CutWindow {
  const { originX: x, baselineY: y, rotationDeg = 0 } = item;
  const turn = (rotationDeg * Math.PI) / 180;
  const [cos, sin] = [Math.cos(turn), Math.sin(turn)];
  const corners = [ink.from, ink.to].flatMap((along) =>
    [ink.above, -ink.below].map((up) => [x + along * cos - up * sin, y - along * sin - up * cos]),
  );
  const xs = corners.map(([cx]) => cx!);
  const ys = corners.map(([, cy]) => cy!);
  return {
    left: Math.min(...xs),
    right: Math.max(...xs),
    top: Math.min(...ys),
    bottom: Math.max(...ys),
  };
}

/** Whether any of a box shows in the window. */
function meets(box: CutWindow, shown: CutWindow): boolean {
  return (
    box.right > shown.left + HAIR_PT &&
    box.left < shown.right - HAIR_PT &&
    box.bottom > shown.top + HAIR_PT &&
    box.top < shown.bottom - HAIR_PT
  );
}

/** Whether all of it does. */
function isInside(box: CutWindow, shown: CutWindow): boolean {
  return (
    box.left >= shown.left - HAIR_PT &&
    box.right <= shown.right + HAIR_PT &&
    box.top >= shown.top - HAIR_PT &&
    box.bottom <= shown.bottom + HAIR_PT
  );
}

/** The window as a cut of the page, within the one the line has already. */
function cutTo(
  item: TextLineItem,
  shown: CutWindow,
  words: ReadonlyArray<CutWindow>,
): NonNullable<TextLineItem['clip']> {
  const { clip } = item;
  if (clip?.turnDeg) return clip;
  // Where the page does not cut, as far as the words may reach.
  const spare = item.line.maxFontSizePt;
  const all = {
    left: Math.min(...words.map((w) => w.left)) - spare,
    right: Math.max(...words.map((w) => w.right)) + spare,
    top: Math.min(...words.map((w) => w.top)) - spare,
    bottom: Math.max(...words.map((w) => w.bottom)) + spare,
  };
  const own = clip
    ? { left: clip.x, right: clip.x + clip.width, top: clip.y, bottom: clip.y + clip.height }
    : all;
  const left = Math.max(shown.left, own.left);
  const top = Math.max(shown.top, own.top);
  return {
    x: pt(left),
    y: pt(top),
    width: pt(Math.max(0, Math.min(shown.right, own.right) - left)),
    height: pt(Math.max(0, Math.min(shown.bottom, own.bottom) - top)),
  };
}
