// MT Extra, MT Symbol and Fences — the faces MathType and Equation Editor set
// the signs of a formula in, which no computer without them has.
//
// The picture of a formula is a metafile, whose texts name these faces by their
// own codes: `$` of MT Extra is the hat over a letter and `L`, `M` and `N` of
// Fences are the top, the middle and the foot of a tall bracket. In any other
// face they are the letters.

import type { PicturePath, PictureText } from '@/core/metafile/picture';
import { fromSymbolFont } from '@/core/metafile/symbol-fonts';
import { PathBuilder } from '@/core/vector';

// MT Extra by its codes: the characters Mozilla's table of the face gives
// (www-archive.mozilla.org/projects/mathml/fonts/encoding/mtextra). The parts of
// long arrows and of lying braces, which stand for no character, are left out.
const MT_EXTRA: ReadonlyMap<string, string> = new Map(
  Object.entries({
    '#': '\u02cb',
    $: '\u02c6',
    '%': '\u02dc',
    '&': '\u02d9',
    '<': '\u25c3',
    '>': '\u25b9',
    C: '\u2210',
    D: '\u019b',
    I: '\u2229',
    K: '\u2026',
    L: '\u22ef',
    M: '\u22ee',
    N: '\u22f0',
    O: '\u22f1',
    Q: '\u2235',
    U: '\u222a',
    '`': '\u2035',
    a: '\u21a6',
    b: '\u2195',
    c: '\u21d5',
    f: '\u227b',
    h: '\u210f',
    l: '\u2113',
    m: '\u2213',
    o: '\u2218',
    p: '\u227a',
  }),
);

/** A sign of Fences set in Times: how large, and how far under its own baseline, in ems of Fences. */
interface Fence {
  readonly text: string;
  readonly size: number;
  readonly drop: number;
}

// Fences by its codes, as far as a file shows them. No table of the face was
// found: these are read off the 30 formulas of 23884_defense_FINAL_OOimport_edit.ppt,
// whose equation objects say in their own data what each picture draws. The face
// is drawn at half its size: the formulas set it twice as large as their
// letters, its pieces 0.48 em apart, where Symbol's box of a piece is 1.006 em.
// Its integral and its pieces lie about the axis of the formula as Symbol's do
// at half the size. How tall the higher parentheses and the braces are is
// reckoned from what they enclose there.
const FENCES: ReadonlyMap<string, Fence> = new Map([
  ['a', { text: '(', size: 0.5, drop: 0 }],
  ['f', { text: ')', size: 0.5, drop: 0 }],
  ['c', { text: '(', size: 0.645, drop: 0.087 }],
  ['h', { text: ')', size: 0.645, drop: 0.087 }],
  ['n', { text: '{', size: 0.584, drop: -0.066 }],
  ['s', { text: '}', size: 0.584, drop: -0.066 }],
  ['z', { text: '\u222b', size: 0.5, drop: 0 }],
]);

/** The pieces of tall brackets: the side the upright stands on and the ends a bar closes. */
const BRACKET_PIECES: ReadonlyMap<string, { right: boolean; end?: 'top' | 'foot' }> = new Map([
  ['L', { right: false, end: 'top' }],
  ['M', { right: false }],
  ['N', { right: false, end: 'foot' }],
  ['O', { right: true, end: 'top' }],
  ['P', { right: true }],
  ['Q', { right: true, end: 'foot' }],
]);

// The box of a piece in ems of Fences, half of Symbol's (Adobe's metrics of
// `bracketlefttp`: 24 -80 349 926), and the weight of its stroke.
const PIECE = { left: 0.012, right: 0.1745, up: 0.463, down: 0.04, stroke: 0.0425 };

/**
 * One piece of a tall bracket as an outline: pieces that stand over one another
 * join without a gap, which the glyphs of another face do not.
 *
 * @param piece Which side and end.
 * @param x     Where the piece begins.
 * @param y     Its baseline (y grows down, as a metafile has it).
 * @param em    The size Fences is set in.
 * @returns The closed outline.
 */
function piecePath(
  { right, end }: { right: boolean; end?: 'top' | 'foot' },
  x: number,
  y: number,
  em: number,
): PicturePath['paths'] {
  const box = (x1: number, y1: number, x2: number, y2: number): PicturePath['paths'][number] =>
    new PathBuilder()
      .moveTo(x + x1 * em, y + y1 * em)
      .lineTo(x + x2 * em, y + y1 * em)
      .lineTo(x + x2 * em, y + y2 * em)
      .lineTo(x + x1 * em, y + y2 * em)
      .close()
      .build();
  const { left, right: far, up, down, stroke } = PIECE;
  const upright = right ? box(far - stroke, -up, far, down) : box(left, -up, left + stroke, down);
  if (end === undefined) return [upright];
  return [
    upright,
    end === 'top' ? box(left, -up, far, stroke - up) : box(left, down - stroke, far, down),
  ];
}

/**
 * What a text of a metafile draws, its characters read out of the symbol face it
 * names (see {@link fromSymbolFont}): itself, or for the signs of a formula the
 * ones of a face there is.
 *
 * @param prim The text as the metafile states it.
 * @returns What to draw in its place.
 */
export function drawnText(prim: PictureText): PictureText | PicturePath {
  const face = prim.fontFamily?.trim().toLowerCase();
  if (face === 'mt symbol') {
    return { ...prim, text: fromSymbolFont(prim.text, 'Symbol'), fontFamily: 'Symbol' };
  }
  if (face === 'mt extra') {
    const text = [...prim.text].map((ch) => MT_EXTRA.get(byteOf(ch)) ?? ch).join('');
    return { ...prim, text, fontFamily: 'Times New Roman' };
  }
  if (face === 'fences' && prim.alignBaseline && prim.alignH === 'left') {
    const code = byteOf(prim.text);
    const [em, fence, piece] = [prim.sizeLu, FENCES.get(code), BRACKET_PIECES.get(code)];
    if (piece) {
      return {
        kind: 'path',
        paths: piecePath(piece, prim.x, prim.y, em),
        fillColorHex: prim.colorHex,
      };
    }
    if (fence) {
      return {
        ...prim,
        text: fence.text,
        y: prim.y + fence.drop * em,
        sizeLu: fence.size * em,
        fontFamily: 'Times New Roman',
      };
    }
  }
  return { ...prim, text: fromSymbolFont(prim.text, prim.fontFamily) };
}

/** A character of a symbol face as its byte: U+F0xx, as such a face's own table has it, is xx. */
function byteOf(ch: string): string {
  const code = ch.codePointAt(0) ?? 0;
  return code >= 0xf000 && code <= 0xf0ff ? String.fromCharCode(code - 0xf000) : ch;
}
