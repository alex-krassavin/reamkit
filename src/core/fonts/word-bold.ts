// Word's own bold of a face it has no bold of.
//
// Word for Mac makes the bold of such a face itself, and that bold is wider: in
// the PDF Word saves, every glyph of a bold run set in one is 40/2048 em wider
// than the same glyph in a plain run, at any size and in any face Word has with
// no bold cut, whatever the face's units per em (Century and Lucida Console at
// 2048, MS Gothic, MS PGothic, Gulim, SimHei, Batang, PMingLiU, KaiTi, Stencil,
// Gabriola and Segoe UI Symbol among them; our probes, one line per face,
// plain and bold, 16.12). An italic adds nothing. The blanks keep their width:
// the space, the no-break space, the thin space and the ideographic space. A
// face with a bold of its own sets its bold at that face's widths and no wider:
// Arial, Times New Roman, Calibri and Yu Gothic, Yu Gothic's Han too.
//
// What decides is the face Word DRAWS a character in. Han and Kana in a face
// without them (Arial, Times New Roman, Calibri) fall to MS Mincho, which has
// no bold, so a bold Arial run's 日 is 40/2048 em wider too; Hangul falls to
// Malgun Gothic, which has one.

import { scriptForCodepoint } from '@/core/fonts/scripts';
import {
  WORD_MAC_HANGUL_FACES,
  WORD_MAC_HAN_FACES,
  WORD_MAC_NO_BOLD,
} from '@/core/fonts/word-mac-fonts';

/** How much wider Word's own bold sets a glyph: 40/2048 em. */
export const WORD_BOLD_WIDENING_EM = 40 / 2048;

/**
 * The blanks Word's own bold leaves as wide as they are: the space, the
 * no-break space, the thin space and the ideographic space, in MS Gothic, MS
 * PGothic, Century and Lucida Console alike (our probe, 16.12).
 */
export const WORD_BOLD_UNWIDENED: ReadonlySet<number> = new Set([0x20, 0xa0, 0x2009, 0x3000]);

// The face Word draws Han and Kana in where a run's face has none, and Hangul.
const HAN_FALLBACK = 'ms mincho';
const HANGUL_FALLBACK = 'malgun gothic';

/**
 * Whether Word has no bold of a face, and makes its own: a family among Word
 * for Mac's own fonts with no face whose style says Bold and none of weight 600
 * or more, by any of its names (see {@link WORD_MAC_NO_BOLD}).
 *
 * @param name The family's name.
 * @returns `true` where Word makes the bold itself.
 */
export function wordHasNoBold(name: string): boolean {
  return WORD_MAC_NO_BOLD.has(name.trim().toLowerCase());
}

/**
 * The face Word draws a character in, for a run naming `name` in the
 * character's slot: that face, but for Han, Kana and Hangul it has no glyphs
 * for, which fall to MS Mincho and Malgun Gothic (see the head of this
 * module). Lower-cased.
 *
 * @param name The face the character's slot names, if any.
 * @param cp   The code point.
 * @returns The face, or `undefined` where the slot names none and the
 *          character is not East Asian.
 */
function wordDrawingFace(name: string | undefined, cp: number): string | undefined {
  const key = name?.trim().toLowerCase();
  const script = scriptForCodepoint(cp);
  if (script === 'kr')
    return key !== undefined && WORD_MAC_HANGUL_FACES.has(key) ? key : HANGUL_FALLBACK;
  if (script === 'jp' || script === 'sc')
    return key !== undefined && WORD_MAC_HAN_FACES.has(key) ? key : HAN_FALLBACK;
  return key;
}

/**
 * How much wider, in ems, Word sets a character of a bold run than a plain
 * one: 40/2048 em where it draws the character in a face it makes the bold of
 * itself, none where the face has a bold or the character is a blank Word's
 * bold leaves alone (see the head of this module).
 *
 * @param name The face the character's slot names in the run, as Word reads
 *             it (its substitute, where Word has no font of the name).
 * @param cp   The code point.
 * @returns The widening in ems: {@link WORD_BOLD_WIDENING_EM} or 0.
 */
export function wordBoldWidening(name: string | undefined, cp: number): number {
  if (WORD_BOLD_UNWIDENED.has(cp)) return 0;
  const face = wordDrawingFace(name, cp);
  return face !== undefined && WORD_MAC_NO_BOLD.has(face) ? WORD_BOLD_WIDENING_EM : 0;
}
