// The space Word puts between East Asian letters and the Latin letters and digits beside
// them (`w:autoSpaceDE`, `w:autoSpaceDN`), which nothing in the text shows.

import type { TextToken, Token } from '@/layout/page-doc';
import { averageLetterWidth } from '@/core/fonts/letter-widths';
import { namedFamily } from '@/layout/letter-rules';

/** What a character is where two of them may stand apart. */
type Side = 'eastAsian' | 'letter' | 'digit';

/** Who sets the page, and so which characters have the space, and how much. */
export type GapsBy = 'word' | 'libreoffice';

/**
 * The East Asian letters that have the space beside them. Word's are by block, not by
 * script (our probe asp34): the squared signs ㌀ to ㏿ are, ㈠ ㊀ ㇰ ㆠ 々 〇 and the Han of
 * Extension A are not.
 */
const EAST_ASIAN: Readonly<Record<GapsBy, RegExp>> = {
  word: /[\u1100-\u11ff\u3031-\u3035\u3041-\u3096\u309f\u30a1-\u30fa\u30ff\u3105-\u312f\u3131-\u318e\u3300-\u33ff\u4e00-\u9fff\uac00-\ud7a3\uf900-\ufaff\uff66-\uff9f\u{20000}-\u{3ffff}]/u,
  libreoffice:
    /[\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}ー〆\uff10-\uff19\uff21-\uff3a\uff41-\uff5a]/u,
};
/** The letters that have it on their side: in Word no Hebrew, Arabic or Georgian, no Ⅳ, no ʰ. */
const LETTERS: Readonly<Record<GapsBy, RegExp>> = {
  word: /(?![\u02b0-\u02ff\u2160-\u2188\ua640-\ua7ff\uff00-\uffef])[µ\p{Script=Latin}\p{Script=Greek}\p{Script=Cyrillic}\p{Script=Armenian}\p{Script=Coptic}\p{Script=Thai}]/u,
  libreoffice: /(?![\uff00-\uffef])\p{L}/u,
};
/** The digits: in Word those of Thai, Khmer and Devanagari too, not of Arabic, Tamil or N'Ko. */
const DIGITS: Readonly<Record<GapsBy, RegExp>> = {
  word: /[0-9\u0966-\u096f\u0e50-\u0e59\u17e0-\u17e9]/u,
  libreoffice: /[0-9]/u,
};
/** Characters that take no part: what is on either side of them stands beside each other. */
const UNSEEN = /[\p{Cf}\p{Mn}\p{Me}]/u;

function sideOf(ch: string, by: GapsBy): Side | undefined {
  if (EAST_ASIAN[by].test(ch)) return 'eastAsian';
  if (DIGITS[by].test(ch)) return 'digit';
  return LETTERS[by].test(ch) ? 'letter' : undefined;
}

/** Which of its two spaces a paragraph has: both, unless it says otherwise. */
export interface ScriptGaps {
  readonly by: GapsBy;
  readonly besideLatin: boolean;
  readonly besideDigits: boolean;
}

/** What the layout does with a token where letters stand apart. */
export interface GapSetting {
  /** Cuts it in two before a character, by its place among the characters. */
  readonly cut: (tok: TextToken, at: number) => readonly [TextToken, TextToken];
  /** Gives it this much space after it. */
  readonly widen: (tok: TextToken, gapPt: number) => TextToken;
  /**
   * Whether `w:hint` sets a character of it in the East Asian face (§17.3.2.26): such an α
   * is neither side's (asp34).
   */
  readonly isMoved: (tok: TextToken, cp: number) => boolean;
}

/** Whether two characters that stand beside each other stand apart. */
function parted(a: Side | undefined, b: Side | undefined, gaps: ScriptGaps): boolean {
  if (a === undefined || b === undefined || a === b) return false;
  const other = a === 'eastAsian' ? b : b === 'eastAsian' ? a : undefined;
  if (other === undefined) return false;
  return other === 'digit' ? gaps.besideDigits : gaps.besideLatin;
}

/**
 * How wide the space after a letter is, in points. By Word's prints (asp31, asp32) an East
 * Asian letter has a quarter of its size after it, and any other half the average width of
 * its face's letters: at 24 pt 5.30 pt after Arial, 5.74 after its bold, 4.81 after Times
 * New Roman. It is stretched as the letters are (`w:w`), and has a quarter of what stands
 * between them (`w:spacing`). LibreOffice has a fifth of the size after either.
 *
 * @param tok  The token that ends with the letter.
 * @param side Which of the two it is.
 * @param by   Who sets the page.
 */
function gapAfterPt(tok: TextToken, side: Side, by: GapsBy): number {
  if (by === 'libreoffice') return tok.fontSizePt / 5;
  const { bold, italic, widthScale, letterSpacingPt } = tok.resolvedRun;
  const { averageWidth, unitsPerEm } = tok.font.parsed;
  const share =
    side === 'eastAsian'
      ? 0.25
      : (averageLetterWidth(namedFamily(tok), bold, italic) ??
          (averageWidth === undefined ? 1024 : (averageWidth * 2048) / unitsPerEm)) / 4096;
  return share * tok.fontSizePt * (widthScale ?? 1) + (letterSpacingPt ?? 0) / 4;
}

/**
 * Whether a token has no such space in it or beside it: a blank, a break, and the label of a
 * list, where 第1章 stands as close as the text after it (asp36, in LibreOffice too).
 */
function standsAlone(tok: TextToken): boolean {
  const { isSpace, tab, pageBreak, gap, listMarker } = tok;
  return isSpace || tab === true || pageBreak === true || gap !== undefined || listMarker === true;
}

/**
 * Give the letters of a paragraph the space Word puts between East Asian ones and those
 * beside them. It is part of the width of the token before it, which says how much
 * (`gapAfterPt`): at the end of a line there is none.
 *
 * @param tokens The paragraph's tokens, in the order they are read.
 * @param gaps   Which of the two spaces it has.
 * @param how    What the layout does with a token here.
 * @returns The tokens; the same ones where nothing stands apart.
 */
export function withScriptGaps(
  tokens: ReadonlyArray<Token>,
  gaps: ScriptGaps,
  how: GapSetting,
): ReadonlyArray<Token> {
  if (!gaps.besideLatin && !gaps.besideDigits) return tokens;
  const eastAsian = EAST_ASIAN[gaps.by];
  if (!tokens.some((t) => t.kind === 'text' && eastAsian.test(t.text))) return tokens;
  const out: Array<Token> = [];
  /** The last letter seen: which it is, the token it ends, and where the space after it goes. */
  let last:
    | { readonly side: Side | undefined; readonly ends: TextToken; readonly at: number }
    | undefined;
  const open = (side: Side | undefined): void => {
    const before = last && out[last.at];
    if (!last || before?.kind !== 'text' || !parted(last.side, side, gaps)) return;
    out[last.at] = how.widen(before, gapAfterPt(last.ends, last.side!, gaps.by));
  };
  for (const token of tokens) {
    if (token.kind !== 'text' || standsAlone(token)) {
      out.push(token);
      last = undefined;
      continue;
    }
    if (token.noteMark) {
      // LibreOffice looks past the mark, to the letter before it, and has the space after both.
      const at = out.push(token) - 1;
      last = gaps.by === 'libreoffice' && last ? { ...last, at } : undefined;
      continue;
    }
    let rest = token;
    let from = 0;
    let seen: { readonly side: Side | undefined } | undefined;
    for (const [i, ch] of [...token.text].entries()) {
      if (UNSEEN.test(ch)) {
        // LibreOffice parts nothing across a zero-width space.
        if (gaps.by === 'libreoffice') seen = { side: undefined };
        continue;
      }
      const side =
        gaps.by === 'word' && how.isMoved(token, ch.codePointAt(0)!)
          ? undefined
          : sideOf(ch, gaps.by);
      if (seen === undefined) open(side);
      else if (parted(seen.side, side, gaps)) {
        const [head, tail] = how.cut(rest, i - from);
        last = { side: seen.side, ends: head, at: out.push(head) - 1 };
        open(side);
        rest = tail;
        from = i;
      }
      seen = { side };
    }
    out.push(rest);
    if (seen) last = { side: seen.side, ends: rest, at: out.length - 1 };
  }
  return out;
}
