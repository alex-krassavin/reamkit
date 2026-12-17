// Wingdings, Webdings, Symbol — fonts whose letters are not letters.
//
// A metafile names a typeface and hands over a string; the caller finds a font
// and draws the characters. That breaks for the symbol fonts, where the byte
// `0x6E` is not "n" but a filled circle, and where the substitute font a
// document is rendered with has no such mapping at all — so an embedded
// diagram's bullets came out as rows of "n" and "g" (45541_Footer's feasibility
// table, where every cell is one).
//
// These fonts carry a (3,0) symbol cmap: the codes live at U+F020…U+F0FF and
// are the low byte plus 0xF000. What they DRAW is public knowledge: Unicode
// encoded the pictures of Wingdings, Wingdings 2 and 3 and Webdings, so every
// glyph of those four but the Windows logo is translated to its character,
// which Noto Sans Symbols and Symbols 2 draw (see `scriptForCodepoint`), and
// so is every glyph of Monotype Sorts and ZapfDingbats.
// What is left untranslated is drawn as it was, which is no worse than before.

import type { VectorPath } from '@/core/vector';
import { zapfDingbatsChar } from '@/core/fonts/dingbats';
import { windowsCodePageByte } from '@/core/fonts/windows-code-pages';
import { PathBuilder } from '@/core/vector';

/**
 * The geometry a symbol character DRAWS, for the handful that are plain shapes.
 *
 * Translating them to Unicode is not enough on its own: the substitute font a
 * document renders with has no `●` either, and a missing glyph is a box with
 * its code number in it — which is what 45541_Footer's table filled sixty-eight
 * cells with. A shape this simple is better drawn than spelled.
 *
 * Measured off the fonts themselves: both fill the em square, one unit wide,
 * from 0.2 em below the baseline to 0.8 em above it.
 */
export type SymbolGeometry = 'circle' | 'square' | 'diamond';

/** Half a circle's control-point distance for a cubic quarter-arc. */
const KAPPA = 0.5522847498307936;

/**
 * The shapes a symbol string draws, one per character, or `undefined` when any
 * character is not one of them — a string that mixes a pictogram with a circle
 * stays text, which is the safer half of the trade.
 *
 * @param text   The string as stored.
 * @param family The typeface it is drawn with.
 */
export function symbolGeometryOf(
  text: string,
  family: string | undefined,
): Array<SymbolGeometry> | undefined {
  const table = family === undefined ? undefined : GEOMETRY_TABLES.get(normalize(family));
  if (!table || text.length === 0) return undefined;
  const out: Array<SymbolGeometry> = [];
  for (const ch of text) {
    const code = ch.codePointAt(0) ?? 0;
    const key = code >= 0xf000 && code <= 0xf0ff ? code - 0xf000 : code;
    const shape = table.get(key);
    if (shape === undefined) return undefined;
    out.push(shape);
  }
  return out;
}

/**
 * The outline of one symbol in a box, as the path segments a picture draws.
 *
 * @param shape  Which symbol.
 * @param left   The box's left edge, in the metafile's logical units.
 * @param top    Its top edge (y grows DOWN, as a metafile has it).
 * @param size   The em, which is both the width and the height of the box.
 * @returns The closed outline.
 */
export function symbolOutline(
  shape: SymbolGeometry,
  left: number,
  top: number,
  size: number,
): VectorPath {
  const b = new PathBuilder();
  const r = size / 2;
  const [cx, cy] = [left + r, top + r];
  if (shape === 'circle') {
    const k = r * KAPPA;
    return b
      .moveTo(cx, top)
      .cubicTo(cx + k, top, left + size, cy - k, left + size, cy)
      .cubicTo(left + size, cy + k, cx + k, top + size, cx, top + size)
      .cubicTo(cx - k, top + size, left, cy + k, left, cy)
      .cubicTo(left, cy - k, cx - k, top, cx, top)
      .close()
      .build();
  }
  if (shape === 'diamond') {
    return b
      .moveTo(cx, top)
      .lineTo(left + size, cy)
      .lineTo(cx, top + size)
      .lineTo(left, cy)
      .close()
      .build();
  }
  return b
    .moveTo(left, top)
    .lineTo(left + size, top)
    .lineTo(left + size, top + size)
    .lineTo(left, top + size)
    .close()
    .build();
}

/** Whether a typeface's characters are symbols rather than letters. */
export function isSymbolFont(family: string | undefined): boolean {
  if (family === undefined) return false;
  return SYMBOL_TABLES.has(normalize(family));
}

/**
 * Translate a string drawn in a symbol font to the Unicode that means the same.
 *
 * @param text   The string as the metafile stored it.
 * @param family The typeface it was drawn with.
 * @returns The translated string; characters with no counterpart are kept.
 */
export function fromSymbolFont(text: string, family: string | undefined): string {
  const table = family === undefined ? undefined : SYMBOL_TABLES.get(normalize(family));
  if (!table) return text;
  let out = '';
  for (const ch of text) {
    const code = ch.codePointAt(0) ?? 0;
    // A (3,0) cmap puts the same characters at U+F0xx; both spellings arrive.
    const key = code >= 0xf000 && code <= 0xf0ff ? code - 0xf000 : code;
    out += table.get(key) ?? ch;
  }
  return out;
}

/**
 * §17.3.3.30 `w:sym` — the Unicode a character of a symbol font stands for:
 * `code` in the font's own encoding, the private-use code U+F020 to U+F0FF or
 * the byte itself (Word draws `w:char="00E0"` of Wingdings as it draws F0E0,
 * our probe wsym1, 16.12). A face of the tables reads through them (see
 * {@link fromSymbolFont}), by its family name or its PostScript one
 * (`SymbolMT`, `Wingdings-Regular`); any other code, or a code in any other
 * face, is the code point it is. Where Wingdings, Wingdings 2 or 3 or
 * Webdings has no glyph, at a byte it leaves empty (see
 * {@link symbolFaceLacks}) or for a code outside its bytes, Word draws the
 * face's missing glyph (our probes wsym2 and wsym3): that is U+FFFD, what
 * Word's PDF reads it as, and what the face draws its missing glyph for.
 * Symbol reads a code outside its bytes as the byte a Windows code page holds
 * the character at, as Word reads Symbol's text (`α` is ⟨, at byte E1 of code
 * page 1253; `•` its empty byte 95, of 1252), and one no code page holds is
 * its missing glyph (wsym2).
 *
 * @param family The font the character is taken from.
 * @param code   The character's code there.
 * @returns The character: U+FFFD where the face draws its missing glyph, the
 *          private-use code where the face has a glyph no character stands
 *          for (the Windows logo, Wingdings' FF) or Symbol none at the byte.
 */
export function symbolFontChar(family: string | undefined, code: number): string {
  const face = family === undefined ? undefined : SQUEEZED.get(squeeze(family));
  const byte =
    code >= 0xf020 && code <= 0xf0ff
      ? code - 0xf000
      : code >= 0x20 && code <= 0xff
        ? code
        : undefined;
  if (face === undefined) return String.fromCodePoint(code);
  const pictures = WORD_PICTURE_FACES.has(face);
  if (byte === undefined && face === 'symbol') {
    const read = windowsCodePageByte(code);
    return read === undefined ? MISSING : fromSymbolFont(String.fromCharCode(0xf000 + read), face);
  }
  if (byte === undefined) return pictures ? MISSING : String.fromCodePoint(code);
  if (pictures && symbolFaceLacks(face, byte)) return MISSING;
  return fromSymbolFont(String.fromCharCode(0xf000 + byte), face);
}

/**
 * Whether a character read out of a symbol face (see {@link symbolFontChar})
 * is a glyph of that face alone: its missing glyph (U+FFFD), or a private-use
 * code no table reads (Symbol's empty bytes, the Windows logo). Set in any
 * other face it would be another face's glyph, or none.
 *
 * @param text The character read.
 * @returns `true` for such a glyph.
 */
export function symbolOwnGlyph(text: string): boolean {
  const cp = text.codePointAt(0) ?? 0;
  return cp === 0xfffd || (cp >= 0xf000 && cp <= 0xf0ff);
}

/** The character a face's missing glyph is read as (U+FFFD). */
const MISSING = String.fromCharCode(0xfffd);

/** The picture faces Word draws a missing glyph of where it has none to give (see {@link symbolFontChar}). */
const WORD_PICTURE_FACES: ReadonlySet<string> = new Set([
  'wingdings',
  'wingdings 2',
  'wingdings 3',
  'webdings',
]);

/**
 * Whether a symbol face Word has leaves `byte` empty, drawing its missing
 * glyph there: Symbol's 7F, 80 to A0, F0 and FF, Wingdings 2's FA to FF,
 * Wingdings 3's F1 to FF, and Wingdings' and Webdings' 7F; the bytes the
 * tables give no character for (see {@link fromSymbolFont}), all but
 * Wingdings' FF, the Windows logo, which is a glyph Unicode has no character
 * for (our probes wsym1 and wsym3, 16.12).
 *
 * @param family The face, by its family name or its PostScript one.
 * @param byte   The byte, 0x20 to 0xFF.
 * @returns `true` where the face has no glyph at the byte; `false` for a face
 *          that is not one of Symbol, Wingdings, Wingdings 2 and 3 and Webdings.
 */
export function symbolFaceLacks(family: string, byte: number): boolean {
  const face = SQUEEZED.get(squeeze(family));
  if (face === undefined || (face !== 'symbol' && !WORD_PICTURE_FACES.has(face))) return false;
  if (face === 'wingdings' && byte === 0xff) return false;
  const code = fromSymbolFont(String.fromCharCode(0xf000 + byte), face).codePointAt(0) ?? 0;
  return code >= 0xf000 && code <= 0xf0ff;
}

/**
 * Whether a face is one of the symbol fonts' tables (see {@link symbolFontChar}),
 * by its family name or its PostScript one.
 *
 * @param family The face's name.
 * @returns `true` for Wingdings 1–3, Webdings, Symbol and the Sorts faces.
 */
export function isSymbolFace(family: string): boolean {
  return SQUEEZED.has(squeeze(family));
}

function normalize(family: string): string {
  return family.trim().toLowerCase();
}

/** A face's name squeezed to its letters and digits, a PostScript name's style dropped. */
function squeeze(family: string): string {
  return family
    .toLowerCase()
    .replace(/[^a-z0-9]/gu, '')
    .replace(/(?:regular|mt)$/u, '');
}

/**
 * A byte-indexed table of a symbol font: the code point each byte from 0x20
 * draws, 0 where the font has no glyph or the glyph no character.
 */
function symbolTable(codes: ReadonlyArray<number>): ReadonlyMap<number, string> {
  return new Map(
    codes.flatMap((code, i) =>
      code === 0 ? [] : [[0x20 + i, String.fromCodePoint(code)] as const],
    ),
  );
}

// Wingdings, Wingdings 2, Wingdings 3 and Webdings, every glyph, by byte from
// 0x20: the characters Unicode encoded for them, as the character tables of
// the fonts' Wikipedia articles give them (most came with Unicode 7.0, which
// encoded these fonts' pictures), checked byte by byte against the glyph names
// in Word for Mac's own copies of the four (Wingdings `l` is `circle6`, Unicode
// MEDIUM BLACK CIRCLE; Webdings `!` is `spider`, SPIDER). The plain circle and
// squares, which Unicode gives a size of their own, are the plain ones: the
// Latin faces draw those at the height of their line, where Noto Sans Symbols
// 2's line is half as tall again (1.7 em), and a web page does not paint them
// as emoji. So Wingdings `l`, `n` and `o`, the bullets of most decks, are ●, ■
// and □ (not ⚫, ◼ and MEDIUM WHITE SQUARE), and Webdings `g` and `c` ■ and □
// (not ⬛ and ⬜). Wingdings `ÿ` is the Windows logo, which Unicode has no
// character for; the last rows of Wingdings 2 and 3 have no glyphs.
// prettier-ignore
const WINGDINGS = symbolTable([
  0x20, 0x1f589, 0x2702, 0x2701, 0x1f453, 0x1f56d, 0x1f56e, 0x1f56f, 0x1f57f, 0x2706, 0x1f582, 0x1f583, 0x1f4ea, 0x1f4eb, 0x1f4ec, 0x1f4ed, // 0x20
  0x1f5c0, 0x1f5c1, 0x1f5ce, 0x1f5cf, 0x1f5d0, 0x1f5c4, 0x23f3, 0x1f5ae, 0x1f5b0, 0x1f5b2, 0x1f5b3, 0x1f5b4, 0x1f5ab, 0x1f5ac, 0x2707, 0x270d, // 0x30
  0x1f58e, 0x270c, 0x1f58f, 0x1f44d, 0x1f44e, 0x261c, 0x261e, 0x261d, 0x1f597, 0x1f590, 0x263a, 0x1f610, 0x2639, 0x1f4a3, 0x1f571, 0x1f3f3, // 0x40
  0x1f3f1, 0x2708, 0x263c, 0x1f322, 0x2744, 0x1f546, 0x271e, 0x1f548, 0x2720, 0x2721, 0x262a, 0x262f, 0x1f549, 0x2638, 0x2648, 0x2649, // 0x50
  0x264a, 0x264b, 0x264c, 0x264d, 0x264e, 0x264f, 0x2650, 0x2651, 0x2652, 0x2653, 0x1f670, 0x1f675, 0x25cf, 0x1f53e, 0x25a0, 0x25a1, // 0x60
  0x1f790, 0x2751, 0x2752, 0x1f79f, 0x29eb, 0x25c6, 0x2756, 0x1f799, 0x2327, 0x2bb9, 0x2318, 0x1f3f5, 0x1f3f6, 0x1f676, 0x1f677, 0, // 0x70
  0x1f10b, 0x2780, 0x2781, 0x2782, 0x2783, 0x2784, 0x2785, 0x2786, 0x2787, 0x2788, 0x2789, 0x1f10c, 0x278a, 0x278b, 0x278c, 0x278d, // 0x80
  0x278e, 0x278f, 0x2790, 0x2791, 0x2792, 0x2793, 0x1f662, 0x1f660, 0x1f661, 0x1f663, 0x1f65e, 0x1f65c, 0x1f65d, 0x1f65f, 0x2219, 0x2022, // 0x90
  0x2b1d, 0x2b58, 0x1f786, 0x1f788, 0x1f78a, 0x1f78b, 0x1f53f, 0x25aa, 0x1f78e, 0x1f7c1, 0x1f7c5, 0x2605, 0x1f7cb, 0x1f7cf, 0x1f7d3, 0x1f7d1, // 0xA0
  0x2bd0, 0x2316, 0x2bce, 0x2bcf, 0x2bd1, 0x272a, 0x2730, 0x1f550, 0x1f551, 0x1f552, 0x1f553, 0x1f554, 0x1f555, 0x1f556, 0x1f557, 0x1f558, // 0xB0
  0x1f559, 0x1f55a, 0x1f55b, 0x2bb0, 0x2bb1, 0x2bb2, 0x2bb3, 0x2bb4, 0x2bb5, 0x2bb6, 0x2bb7, 0x1f66a, 0x1f66b, 0x1f655, 0x1f654, 0x1f657, // 0xC0
  0x1f656, 0x1f650, 0x1f651, 0x1f652, 0x1f653, 0x232b, 0x2326, 0x2b98, 0x2b9a, 0x2b99, 0x2b9b, 0x2b88, 0x2b8a, 0x2b89, 0x2b8b, 0x1f868, // 0xD0
  0x1f86a, 0x1f869, 0x1f86b, 0x1f86c, 0x1f86d, 0x1f86f, 0x1f86e, 0x1f878, 0x1f87a, 0x1f879, 0x1f87b, 0x1f87c, 0x1f87d, 0x1f87f, 0x1f87e, 0x21e6, // 0xE0
  0x21e8, 0x21e7, 0x21e9, 0x2b04, 0x21f3, 0x2b01, 0x2b00, 0x2b03, 0x2b02, 0x1f8ac, 0x1f8ad, 0x1f5f6, 0x2713, 0x1f5f7, 0x1f5f9, 0, // 0xF0
]);

// prettier-ignore
const WINGDINGS_2 = symbolTable([
  0x20, 0x1f58a, 0x1f58b, 0x1f58c, 0x1f58d, 0x2704, 0x2700, 0x1f57e, 0x1f57d, 0x1f5c5, 0x1f5c6, 0x1f5c7, 0x1f5c8, 0x1f5c9, 0x1f5ca, 0x1f5cb, // 0x20
  0x1f5cc, 0x1f5cd, 0x1f4cb, 0x1f5d1, 0x1f5d4, 0x1f5b5, 0x1f5b6, 0x1f5b7, 0x1f5b8, 0x1f5ad, 0x1f5af, 0x1f5b1, 0x1f592, 0x1f593, 0x1f598, 0x1f599, // 0x30
  0x1f59a, 0x1f59b, 0x1f448, 0x1f449, 0x1f59c, 0x1f59d, 0x1f59e, 0x1f59f, 0x1f5a0, 0x1f5a1, 0x1f446, 0x1f447, 0x1f5a2, 0x1f5a3, 0x1f591, 0x1f5f4, // 0x40
  0x1f5f8, 0x1f5f5, 0x2611, 0x2bbd, 0x2612, 0x2bbe, 0x2bbf, 0x1f6c7, 0x29b8, 0x1f671, 0x1f674, 0x1f672, 0x1f673, 0x203d, 0x1f679, 0x1f67a, // 0x50
  0x1f67b, 0x1f666, 0x1f664, 0x1f665, 0x1f667, 0x1f65a, 0x1f658, 0x1f659, 0x1f65b, 0x24ea, 0x2460, 0x2461, 0x2462, 0x2463, 0x2464, 0x2465, // 0x60
  0x2466, 0x2467, 0x2468, 0x2469, 0x24ff, 0x2776, 0x2777, 0x2778, 0x2779, 0x277a, 0x277b, 0x277c, 0x277d, 0x277e, 0x277f, 0, // 0x70
  0x2609, 0x1f315, 0x263d, 0x263e, 0x2e3f, 0x271d, 0x1f547, 0x1f55c, 0x1f55d, 0x1f55e, 0x1f55f, 0x1f560, 0x1f561, 0x1f562, 0x1f563, 0x1f564, // 0x80
  0x1f565, 0x1f566, 0x1f567, 0x1f668, 0x1f669, 0x22c5, 0x1f784, 0x2981, 0x25cf, 0x25cb, 0x1f785, 0x1f787, 0x1f789, 0x2299, 0x29bf, 0x1f78c, // 0x90
  0x1f78d, 0x25fe, 0x25a0, 0x25a1, 0x1f791, 0x1f792, 0x1f793, 0x1f794, 0x25a3, 0x1f795, 0x1f796, 0x1f797, 0x1f798, 0x2b29, 0x2b25, 0x25c7, // 0xA0
  0x1f79a, 0x25c8, 0x1f79b, 0x1f79c, 0x1f79d, 0x1f79e, 0x2b2a, 0x2b27, 0x25ca, 0x1f7a0, 0x25d6, 0x25d7, 0x2bca, 0x2bcb, 0x2bc0, 0x2bc1, // 0xB0
  0x2b1f, 0x2bc2, 0x2b23, 0x2b22, 0x2bc3, 0x2bc4, 0x1f7a1, 0x1f7a2, 0x1f7a3, 0x1f7a4, 0x1f7a5, 0x1f7a6, 0x1f7a7, 0x1f7a8, 0x1f7a9, 0x1f7aa, // 0xC0
  0x1f7ab, 0x1f7ac, 0x1f7ad, 0x1f7ae, 0x1f7af, 0x1f7b0, 0x1f7b1, 0x1f7b2, 0x1f7b3, 0x1f7b4, 0x1f7b5, 0x1f7b6, 0x1f7b7, 0x1f7b8, 0x1f7b9, 0x1f7ba, // 0xD0
  0x1f7bb, 0x1f7bc, 0x1f7bd, 0x1f7be, 0x1f7bf, 0x1f7c0, 0x1f7c2, 0x1f7c4, 0x1f7c6, 0x1f7c9, 0x1f7ca, 0x2736, 0x1f7cc, 0x1f7ce, 0x1f7d0, 0x1f7d2, // 0xE0
  0x2739, 0x1f7c3, 0x1f7c7, 0x272f, 0x1f7cd, 0x1f7d4, 0x2bcc, 0x2bcd, 0x203b, 0x2042, 0, 0, 0, 0, 0, 0, // 0xF0
]);

// prettier-ignore
const WINGDINGS_3 = symbolTable([
  0x20, 0x2b60, 0x2b62, 0x2b61, 0x2b63, 0x2b66, 0x2b67, 0x2b69, 0x2b68, 0x2b70, 0x2b72, 0x2b71, 0x2b73, 0x2b76, 0x2b78, 0x2b7b, // 0x20
  0x2b7d, 0x2b64, 0x2b65, 0x2b6a, 0x2b6c, 0x2b6b, 0x2b6d, 0x2b4d, 0x2ba0, 0x2ba1, 0x2ba2, 0x2ba3, 0x2ba4, 0x2ba5, 0x2ba6, 0x2ba7, // 0x30
  0x2b90, 0x2b91, 0x2b92, 0x2b93, 0x2b80, 0x2b83, 0x2b7e, 0x2b7f, 0x2b84, 0x2b86, 0x2b85, 0x2b87, 0x2b8f, 0x2b8d, 0x2b8e, 0x2b8c, // 0x40
  0x2b6e, 0x2b6f, 0x238b, 0x2324, 0x2303, 0x2325, 0x2423, 0x237d, 0x21ea, 0x2bb8, 0x1f8a0, 0x1f8a1, 0x1f8a2, 0x1f8a3, 0x1f8a4, 0x1f8a5, // 0x50
  0x1f8a6, 0x1f8a7, 0x1f8a8, 0x1f8a9, 0x1f8aa, 0x1f8ab, 0x1f850, 0x1f852, 0x1f851, 0x1f853, 0x1f854, 0x1f855, 0x1f857, 0x1f856, 0x1f858, 0x1f859, // 0x60
  0x25b2, 0x25bc, 0x25b3, 0x25bd, 0x25c0, 0x25b6, 0x25c1, 0x25b7, 0x25e3, 0x25e2, 0x25e4, 0x25e5, 0x1f780, 0x1f782, 0x1f781, 0, // 0x70
  0x1f783, 0x2bc5, 0x2bc6, 0x2bc7, 0x2bc8, 0x2b9c, 0x2b9e, 0x2b9d, 0x2b9f, 0x1f810, 0x1f812, 0x1f811, 0x1f813, 0x1f814, 0x1f816, 0x1f815, // 0x80
  0x1f817, 0x1f818, 0x1f81a, 0x1f819, 0x1f81b, 0x1f81c, 0x1f81e, 0x1f81d, 0x1f81f, 0x1f800, 0x1f802, 0x1f801, 0x1f803, 0x1f804, 0x1f806, 0x1f805, // 0x90
  0x1f807, 0x1f808, 0x1f80a, 0x1f809, 0x1f80b, 0x1f820, 0x1f822, 0x1f824, 0x1f826, 0x1f828, 0x1f82a, 0x1f82c, 0x1f89c, 0x1f89d, 0x1f89e, 0x1f89f, // 0xA0
  0x1f82e, 0x1f830, 0x1f832, 0x1f834, 0x1f836, 0x1f838, 0x1f83a, 0x1f839, 0x1f83b, 0x1f898, 0x1f89a, 0x1f899, 0x1f89b, 0x1f83c, 0x1f83e, 0x1f83d, // 0xB0
  0x1f83f, 0x1f840, 0x1f842, 0x1f841, 0x1f843, 0x1f844, 0x1f846, 0x1f845, 0x1f847, 0x2ba8, 0x2ba9, 0x2baa, 0x2bab, 0x2bac, 0x2bad, 0x2bae, // 0xC0
  0x2baf, 0x1f860, 0x1f862, 0x1f861, 0x1f863, 0x1f864, 0x1f865, 0x1f867, 0x1f866, 0x1f870, 0x1f872, 0x1f871, 0x1f873, 0x1f874, 0x1f875, 0x1f877, // 0xD0
  0x1f876, 0x1f880, 0x1f882, 0x1f881, 0x1f883, 0x1f884, 0x1f885, 0x1f887, 0x1f886, 0x1f890, 0x1f892, 0x1f891, 0x1f893, 0x1f894, 0x1f896, 0x1f895, // 0xE0
  0x1f897, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, // 0xF0
]);

// prettier-ignore
const WEBDINGS = symbolTable([
  0x20, 0x1f577, 0x1f578, 0x1f572, 0x1f576, 0x1f3c6, 0x1f396, 0x1f587, 0x1f5e8, 0x1f5e9, 0x1f5f0, 0x1f5f1, 0x1f336, 0x1f397, 0x1f67e, 0x1f67c, // 0x20
  0x1f5d5, 0x1f5d6, 0x1f5d7, 0x23f4, 0x23f5, 0x23f6, 0x23f7, 0x23ea, 0x23e9, 0x23ee, 0x23ed, 0x23f8, 0x23f9, 0x23fa, 0x1f5da, 0x1f5f3, // 0x30
  0x1f6e0, 0x1f3d7, 0x1f3d8, 0x1f3d9, 0x1f3da, 0x1f3dc, 0x1f3ed, 0x1f3db, 0x1f3e0, 0x1f3d6, 0x1f3dd, 0x1f6e3, 0x1f50d, 0x1f3d4, 0x1f441, 0x1f442, // 0x40
  0x1f3de, 0x1f3d5, 0x1f6e4, 0x1f3df, 0x1f6f3, 0x1f56c, 0x1f56b, 0x1f568, 0x1f508, 0x1f394, 0x1f395, 0x1f5ec, 0x1f67d, 0x1f5ed, 0x1f5ea, 0x1f5eb, // 0x50
  0x2b94, 0x2714, 0x1f6b2, 0x25a1, 0x1f6e1, 0x1f4e6, 0x1f6f1, 0x25a0, 0x1f691, 0x1f6c8, 0x1f6e9, 0x1f6f0, 0x1f7c8, 0x1f574, 0x2b24, 0x1f6e5, // 0x60
  0x1f694, 0x1f5d8, 0x1f5d9, 0x2753, 0x1f6f2, 0x1f687, 0x1f68d, 0x26f3, 0x29b8, 0x2296, 0x1f6ad, 0x1f5ee, 0x23d0, 0x1f5ef, 0x1f5f2, 0, // 0x70
  0x1f6b9, 0x1f6ba, 0x1f6c9, 0x1f6ca, 0x1f6bc, 0x1f47d, 0x1f3cb, 0x26f7, 0x1f3c2, 0x1f3cc, 0x1f3ca, 0x1f3c4, 0x1f3cd, 0x1f3ce, 0x1f698, 0x1f5e0, // 0x80
  0x1f6e2, 0x1f4b0, 0x1f3f7, 0x1f4b3, 0x1f46a, 0x1f5e1, 0x1f5e2, 0x1f5e3, 0x272f, 0x1f584, 0x1f585, 0x1f583, 0x1f586, 0x1f5b9, 0x1f5ba, 0x1f5bb, // 0x90
  0x1f575, 0x1f570, 0x1f5bd, 0x1f5be, 0x1f4cb, 0x1f5d2, 0x1f5d3, 0x1f56e, 0x1f4da, 0x1f5de, 0x1f5df, 0x1f5c3, 0x1f5c2, 0x1f5bc, 0x1f3ad, 0x1f39c, // 0xA0
  0x1f398, 0x1f399, 0x1f3a7, 0x1f4bf, 0x1f39e, 0x1f4f7, 0x1f39f, 0x1f3ac, 0x1f4fd, 0x1f4f9, 0x1f4fe, 0x1f4fb, 0x1f39a, 0x1f39b, 0x1f4fa, 0x1f4bb, // 0xB0
  0x1f5a5, 0x1f5a6, 0x1f5a7, 0x1f579, 0x1f3ae, 0x1f57b, 0x1f57c, 0x1f4df, 0x1f581, 0x1f580, 0x1f5a8, 0x1f5a9, 0x1f5bf, 0x1f5aa, 0x1f5dc, 0x1f512, // 0xC0
  0x1f513, 0x1f5dd, 0x1f4e5, 0x1f4e4, 0x1f573, 0x1f323, 0x1f324, 0x1f325, 0x1f326, 0x2601, 0x1f328, 0x1f327, 0x1f329, 0x1f32a, 0x1f32c, 0x1f32b, // 0xD0
  0x1f31c, 0x1f321, 0x1f6cb, 0x1f6cf, 0x1f37d, 0x1f378, 0x1f6ce, 0x1f6cd, 0x24c5, 0x267f, 0x1f6c6, 0x1f588, 0x1f393, 0x1f5e4, 0x1f5e5, 0x1f5e6, // 0xE0
  0x1f5e7, 0x1f6ea, 0x1f43f, 0x1f426, 0x1f41f, 0x1f415, 0x1f408, 0x1f66c, 0x1f66e, 0x1f66d, 0x1f66f, 0x1f5fa, 0x1f30d, 0x1f30f, 0x1f30e, 0x1f54a, // 0xF0
]);

// Monotype Sorts and ZapfDingbats — ITC Zapf Dingbats' encoding, every byte of
// it, from the table the PDF reader reads the face with (see
// `zapfDingbatsChar`): `o` is ❏ and `s` ▲, not the white square and small
// square every symbol face was once read with.
const SORTS: ReadonlyMap<number, string> = new Map(
  Array.from({ length: 0xdf }, (_, i) => [0x21 + i, zapfDingbatsChar(0x21 + i)] as const).flatMap(
    ([code, ch]) => (ch === undefined ? [] : [[code, ch] as const]),
  ),
);

// Symbol — a Greek/mathematical face; the letters ARE Greek. Every glyph of the
// SymbolMT Word draws with, by byte from 0x20, read off its glyph names (the
// Adobe Glyph List): 0x2D is `minus`, not a hyphen (the dash a Word list in
// Symbol marks its items with, 0.549 em wide), 0xB4 is `multiply` and 0xD7
// `dotmath`. The names the list sends to the corporate-use area take what
// Unicode later gave them (the bracket pieces, the sans and serif marks), the
// angle brackets are the mathematical ones, and the suits the black ones. NUL
// where the face has no glyph.
// prettier-ignore
const SYMBOL_ROWS = [
  ' !\u2200#\u2203%&\u220b()\u2217+,\u2212./', // 0x20   !∀#∃%&∋()∗+,−./
  '0123456789:;<=>?', // 0x30  0123456789:;<=>?
  '\u2245\u0391\u0392\u03a7\u0394\u0395\u03a6\u0393\u0397\u0399\u03d1\u039a\u039b\u039c\u039d\u039f', // 0x40  ≅ΑΒΧΔΕΦΓΗΙϑΚΛΜΝΟ
  '\u03a0\u0398\u03a1\u03a3\u03a4\u03a5\u03c2\u03a9\u039e\u03a8\u0396[\u2234]\u22a5_', // 0x50  ΠΘΡΣΤΥςΩΞΨΖ[∴]⊥_
  '\u203e\u03b1\u03b2\u03c7\u03b4\u03b5\u03c6\u03b3\u03b7\u03b9\u03d5\u03ba\u03bb\u03bc\u03bd\u03bf', // 0x60  ‾αβχδεφγηιϕκλμνο
  '\u03c0\u03b8\u03c1\u03c3\u03c4\u03c5\u03d6\u03c9\u03be\u03c8\u03b6{|}\u223c\u0000', // 0x70  πθρστυϖωξψζ{|}∼·
  '\u0000\u0000\u0000\u0000\u0000\u0000\u0000\u0000\u0000\u0000\u0000\u0000\u0000\u0000\u0000\u0000', // 0x80  ················
  '\u0000\u0000\u0000\u0000\u0000\u0000\u0000\u0000\u0000\u0000\u0000\u0000\u0000\u0000\u0000\u0000', // 0x90  ················
  '\u0000\u03d2\u2032\u2264\u2044\u221e\u0192\u2663\u2666\u2665\u2660\u2194\u2190\u2191\u2192\u2193', // 0xA0  ·ϒ′≤⁄∞ƒ♣♦♥♠↔←↑→↓
  '\u00b0\u00b1\u2033\u2265\u00d7\u221d\u2202\u2022\u00f7\u2260\u2261\u2248\u2026\u23d0\u23af\u21b5', // 0xB0  °±″≥×∝∂•÷≠≡≈…⏐⎯↵
  '\u2135\u2111\u211c\u2118\u2297\u2295\u2205\u2229\u222a\u2283\u2287\u2284\u2282\u2286\u2208\u2209', // 0xC0  ℵℑℜ℘⊗⊕∅∩∪⊃⊇⊄⊂⊆∈∉
  '\u2220\u2207\u00ae\u00a9\u2122\u220f\u221a\u22c5\u00ac\u2227\u2228\u21d4\u21d0\u21d1\u21d2\u21d3', // 0xD0  ∠∇®©™∏√⋅¬∧∨⇔⇐⇑⇒⇓
  '\u25ca\u27e8\u00ae\u00a9\u2122\u2211\u239b\u239c\u239d\u23a1\u23a2\u23a3\u23a7\u23a8\u23a9\u23aa', // 0xE0  ◊⟨®©™∑⎛⎜⎝⎡⎢⎣⎧⎨⎩⎪
  '\u0000\u27e9\u222b\u2320\u23ae\u2321\u239e\u239f\u23a0\u23a4\u23a5\u23a6\u23ab\u23ac\u23ad\u0000', // 0xF0  ·⟩∫⌠⎮⌡⎞⎟⎠⎤⎥⎦⎫⎬⎭·
].join('');

const SYMBOL: ReadonlyMap<number, string> = new Map(
  [...SYMBOL_ROWS].flatMap((ch, i) => (ch === '\u0000' ? [] : [[0x20 + i, ch] as const])),
);

// What the geometric ones actually draw, measured off the fonts: Webdings `n`
// is one contour of four quadrant arcs filling the em, `g` is four corners.
// Only the filled ones: Wingdings `o` and `r` are white squares (two contours
// each) and `s` a lozenge half as wide as it is tall, and Webdings `l` is a
// pinwheel star of five contours. Wingdings 2 and 3 have other glyphs at these
// bytes altogether (`l` is ③ in one and an arrow in the other).
const WINGDINGS_GEOMETRY: ReadonlyMap<number, SymbolGeometry> = new Map([
  [0x6c, 'circle'],
  [0x6e, 'square'],
  [0x75, 'diamond'],
  [0x77, 'diamond'],
]);

const WEBDINGS_GEOMETRY: ReadonlyMap<number, SymbolGeometry> = new Map([
  [0x67, 'square'],
  [0x6e, 'circle'],
]);

// Monotype Sorts' `l`, `n` and `u` are one contour each, of 12, 4 and 4
// points; `o` to `r` are squares with a shadow, two contours, `s` and `t`
// triangles and `w` a half-filled circle.
const SORTS_GEOMETRY: ReadonlyMap<number, SymbolGeometry> = new Map([
  [0x6c, 'circle'],
  [0x6e, 'square'],
  [0x75, 'diamond'],
]);

const GEOMETRY_TABLES: ReadonlyMap<string, ReadonlyMap<number, SymbolGeometry>> = new Map([
  ['wingdings', WINGDINGS_GEOMETRY],
  ['webdings', WEBDINGS_GEOMETRY],
  ['monotype sorts', SORTS_GEOMETRY],
  ['zapfdingbats', SORTS_GEOMETRY],
  ['zapf dingbats', SORTS_GEOMETRY],
]);

const SYMBOL_TABLES: ReadonlyMap<string, ReadonlyMap<number, string>> = new Map([
  ['wingdings', WINGDINGS],
  ['wingdings 2', WINGDINGS_2],
  ['wingdings 3', WINGDINGS_3],
  ['webdings', WEBDINGS],
  ['symbol', SYMBOL],
  ['monotype sorts', SORTS],
  ['zapfdingbats', SORTS],
  ['zapf dingbats', SORTS],
]);

// The tables' faces by their squeezed names: `Wingdings 2` as `wingdings2`.
const SQUEEZED: ReadonlyMap<string, string> = new Map(
  [...SYMBOL_TABLES.keys()].map((name) => [squeeze(name), name] as const),
);
