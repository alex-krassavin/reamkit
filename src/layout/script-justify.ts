// How a justified line is filled out to its measure where its blanks are not to be let out
// alike: they are of several widths, or its East Asian letters part too.

import type { Line, TextToken, Token } from '@/layout/page-doc';
import type { GapsBy } from '@/layout/script-gaps';
import { pt } from '@/core/ir';

/** What the layout tells of a token here, and does with it. */
export interface LetterSetting {
  /** Cuts it in two before a character, by its place among the characters. */
  readonly cut: (tok: TextToken, at: number) => readonly [TextToken, TextToken];
  /** Whether a character of it is set in the run's East Asian face. */
  readonly isEastAsian: (tok: TextToken, cp: number) => boolean;
}

/** The share of itself a space beside an East Asian letter may give up in a line Word pulls in. */
export const GAP_SHRINK = 1 / 3;
/** How much two East Asian letters part before all else in the line does, in sizes. */
const LETTERS_FIRST = 1 / 64;

/** Hangul, which is parted by its blanks alone (asp37). */
const HANGUL = /[\u1100-\u11ff\u3131-\u318e\ua960-\ua97f\uac00-\ud7ff\uffa0-\uffdc]/u;
const IDEOGRAPHIC_BLANK = '\u3000';
const MARKS = /\p{M}/u;

/** A place where a line can be let out. */
interface Joint {
  readonly kind: 'blank' | 'gap' | 'letters';
  /** The token it is in, and the character it comes after. */
  readonly token: number;
  readonly char: number;
  /** How wide it is by itself. */
  readonly widthPt: number;
  /** The size of the letter before it, as stretched. */
  readonly sizePt: number;
}

/** A character of the line, or something else in it that takes a place. */
interface Spot {
  readonly token: number;
  readonly char: number;
  readonly is: 'eastAsian' | 'blank' | 'other';
  /** Whether it is East Asian to the space between scripts, as Hangul is. */
  readonly isApart: boolean;
}

/**
 * A justified line, filled out to its measure, or pulled in to it where the breaker counted
 * on that. What it takes is put into the tokens themselves, into the space between the letters
 * and the one after a token.
 *
 * In Word (our probes asp33 and asp37; kern1 for a Latin one, whose kerned blanks
 * are of three widths) four things are let out in turn, each as
 * far as it goes: the blanks, by half of their width; the spaces beside East Asian letters,
 * by the whole of theirs; two East Asian letters, by a 64th of their size; and then all of
 * them alike. Within the first three each takes its share by its width or size. Punctuation
 * is a letter where it is set in the East Asian face; Hangul is not, and neither is the
 * border of 漢 and ( or that of 漢 and A where the paragraph has no space between them. A
 * line pulled in has its blanks give up a quarter, and those spaces a third.
 *
 * LibreOffice lets out every blank and every border with an East Asian letter on either
 * side of it, all alike.
 *
 * @param line The line, as broken.
 * @param by   Who sets the page.
 * @param how  What the layout tells of its letters.
 * @returns The line; the same one where its blanks alone are let out, and all alike.
 */
export function justifiedByLetters(line: Line, by: GapsBy, how: LetterSetting): Line {
  const { alignment } = line.resolved;
  if (alignment !== 'both' && alignment !== 'distribute') return line;
  const isBlank = (t: Token): boolean => t.kind === 'text' && t.isSpace && !isLetters(t);
  let end = line.tokens.length;
  while (end > 0 && isBlank(line.tokens[end - 1]!)) end--;
  // What stands before the last tab stands where it is.
  const tab = line.tokens.slice(0, end).map((t) => t.kind === 'text' && t.tab === true);
  const from = tab.lastIndexOf(true) + 1;
  const joints = jointsOf(line.tokens.slice(0, end), from, by, how);
  if (!joints.some((j) => j.kind !== 'blank')) {
    const differ = joints.some((j) => Math.abs(j.widthPt - joints[0]!.widthPt) > 1e-6);
    if (by !== 'word' || !differ || line.tokens.some(isTurned)) return line;
  }
  const widthPt = line.tokens.slice(0, end).reduce((sum, t) => sum + t.widthPt, 0);
  const slackPt = line.availableWidthPt - widthPt;
  if (slackPt >= 0) {
    if (line.noJustify === true) return line;
    if (line.isLastInParagraph && alignment !== 'distribute') return line;
  } else if (line.spaceShrink === undefined || by !== 'word') return line;
  const shares =
    by === 'libreoffice'
      ? joints.map(() => slackPt / joints.length)
      : slackPt >= 0
        ? letOut(joints, slackPt)
        : pulledIn(joints, -slackPt, line.spaceShrink ?? 0);
  const tokens = line.tokens.flatMap((tok, i) => {
    const own = joints.flatMap((j, k) => (j.token === i ? [[j, shares[k]!] as const] : []));
    return tok.kind === 'text' && own.length > 0 ? spread(tok, own, how) : [tok];
  });
  return {
    ...line,
    tokens,
    contentWidthPt: line.contentWidthPt + shares.reduce((sum, s) => sum + s, 0),
    isFilledOut: true,
  };
}

/** Whether a token runs from right to left. */
const isTurned = (tok: Token): boolean => tok.kind === 'text' && tok.bidiLevel % 2 !== 0;

/** A blank that is a letter to Word: the ideographic one, as wide as 漢 (asp37). */
const isLetters = (tok: TextToken): boolean =>
  tok.text !== '' && [...tok.text].every((ch) => ch === IDEOGRAPHIC_BLANK);

function jointsOf(
  tokens: ReadonlyArray<Token>,
  from: number,
  by: GapsBy,
  how: LetterSetting,
): Array<Joint> {
  const out: Array<Joint> = [];
  let last: Spot | undefined;
  const joint = (kind: Joint['kind'], { token, char }: Spot, widthPt = 0): void => {
    const tok = tokens[token] as TextToken;
    const sizePt = tok.fontSizePt * (tok.resolvedRun.widthScale ?? 1);
    out.push({ kind, token, char, widthPt, sizePt });
  };
  const meet = (spot: Spot): void => {
    if (last !== undefined) {
      const sides = [last.is, spot.is];
      const before = tokens[last.token] as TextToken;
      // What a kerned pair leaves between two runs is no space between scripts.
      const parts =
        last.token !== spot.token &&
        last.isApart !== spot.isApart &&
        !sides.includes('blank') &&
        (before.gapAfterPt ?? 0) > 0;
      if (by === 'libreoffice') {
        if (sides.includes('eastAsian')) joint('letters', last);
      } else if (parts) {
        joint('gap', last, before.gapAfterPt);
      } else if (sides.every((is) => is === 'eastAsian')) joint('letters', last);
    }
    last = spot;
  };
  for (const [token, tok] of tokens.entries()) {
    if (token < from) continue;
    if (tok.kind !== 'text' || tok.listMarker || tok.noteMark) {
      last = undefined;
      continue;
    }
    if (tok.isSpace && !isLetters(tok)) {
      const spot: Spot = { token, char: [...tok.text].length - 1, is: 'blank', isApart: false };
      meet(spot);
      joint('blank', spot, tok.widthPt);
      continue;
    }
    // A word with marks over its letters parts at its ends alone.
    const whole = MARKS.test(tok.text);
    const chars = [...tok.text];
    for (const [char, ch] of chars.entries()) {
      const hangul = HANGUL.test(ch);
      const letter = !hangul && how.isEastAsian(tok, ch.codePointAt(0)!);
      const is = letter ? 'eastAsian' : 'other';
      const spot: Spot = { token, char, is, isApart: letter || hangul };
      if (whole && char > 0) last = { ...last!, char };
      else meet(spot);
    }
  }
  return out;
}

/** What each joint of a line takes of what is to be filled. */
function letOut(joints: ReadonlyArray<Joint>, slackPt: number): Array<number> {
  const most = {
    blank: ({ widthPt }: Joint) => widthPt / 2,
    gap: ({ widthPt }: Joint) => widthPt,
    letters: ({ sizePt }: Joint) => sizePt * LETTERS_FIRST,
  };
  const [shares, rest] = inTurn(joints, slackPt, most);
  return shares.map((s) => s + rest / joints.length);
}

/** What each joint gives up, as a share below nought. */
function pulledIn(joints: ReadonlyArray<Joint>, overPt: number, blanks: number): Array<number> {
  const most = {
    blank: ({ widthPt }: Joint) => widthPt * blanks,
    gap: ({ widthPt }: Joint) => widthPt * GAP_SHRINK,
    letters: () => 0,
  };
  return inTurn(joints, overPt, most)[0].map((s) => -s);
}

/** Fills the blanks, then the gaps, then the letters, each by its share of what its kind takes. */
function inTurn(
  joints: ReadonlyArray<Joint>,
  toFillPt: number,
  most: Readonly<Record<Joint['kind'], (j: Joint) => number>>,
): readonly [Array<number>, number] {
  const shares = joints.map(() => 0);
  let rest = toFillPt;
  for (const kind of ['blank', 'gap', 'letters'] as const) {
    const room = joints.map((j) => (j.kind === kind ? most[kind](j) : 0));
    const all = room.reduce((sum, r) => sum + r, 0);
    if (all <= 0) continue;
    const part = Math.min(1, rest / all);
    for (const [i, r] of room.entries()) shares[i]! += r * part;
    rest = Math.max(0, rest - all);
  }
  return [shares, rest];
}

/** A token with what its joints take after its characters. */
function spread(
  tok: TextToken,
  joints: ReadonlyArray<readonly [Joint, number]>,
  how: LetterSetting,
): Array<TextToken> {
  const count = [...tok.text].length;
  const after = Array.from({ length: count }, () => 0);
  let tailPt = 0;
  for (const [{ kind, char }, pt] of joints) {
    // A blank's and a gap's stand after the token, with the space that is there already.
    if (kind === 'letters') after[char]! += pt;
    else tailPt += pt;
  }
  const out: Array<TextToken> = [];
  let rest = tok;
  let done = 0;
  for (let i = 1; i < count; i++) {
    const before = after[i - 1]!;
    if (Math.abs(before - after[i]!) < 1e-9) continue;
    const [head, own] = how.cut(rest, i - done);
    out.push(spaced(head, before, i - done));
    rest = own;
    done = i;
  }
  const last = spaced(rest, after[count - 1]!, count - done);
  const gapAfterPt = (last.gapAfterPt ?? 0) + tailPt;
  out.push(tailPt === 0 ? last : { ...last, gapAfterPt, widthPt: last.widthPt + tailPt });
  return out;
}

/** A token with this much more between its letters, and after the last. */
function spaced(tok: TextToken, morePt: number, count: number): TextToken {
  if (morePt === 0) return tok;
  const letterSpacingPt = pt((tok.resolvedRun.letterSpacingPt ?? 0) + morePt);
  return {
    ...tok,
    resolvedRun: { ...tok.resolvedRun, letterSpacingPt },
    widthPt: tok.widthPt + morePt * count,
  };
}
