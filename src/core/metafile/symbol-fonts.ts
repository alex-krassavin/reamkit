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
// are the low byte plus 0xF000. What they DRAW is public knowledge, so the
// handful that documents actually use are translated to the Unicode character
// that means the same thing, which any text font can draw. What is left
// untranslated is drawn as it was, which is no worse than before.

import type { VectorPath } from '@/core/vector';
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

function normalize(family: string): string {
  return family.trim().toLowerCase();
}

// Wingdings — the bullets, boxes and marks Office writes for lists and forms.
const WINGDINGS: ReadonlyMap<number, string> = new Map([
  [0x6c, '●'], // l — black circle
  [0x6d, '❍'], // m — shadowed circle
  [0x6e, '■'], // n — black square
  [0x6f, '□'], // o — white square
  [0x70, '❑'], // p — shadowed square
  [0x71, '❒'], // q — shadowed square
  [0x72, '▪'], // r — small black square
  [0x73, '▪'], // s
  [0x74, '▫'], // t — small white square
  [0x75, '◆'], // u — black diamond
  [0x76, '❖'], // v — diamond minus
  [0x77, '◇'], // w — white diamond
  [0x78, '✗'], // x — ballot X
  [0x9f, '•'], // Ÿ — bullet
  [0xa7, '▪'], // § — small square
  [0xfc, '✔'], // ü — check mark
  [0xfd, '✘'], // ý — heavy ballot X
  [0xfe, '☑'], // þ — boxed check
  [0xff, '☒'], // ÿ — boxed X
]);

// Webdings — a different assignment entirely; `n` is the filled circle the
// corpus deck fills eight rows of cells with.
const WEBDINGS: ReadonlyMap<number, string> = new Map([
  [0x67, '■'], // g — black square
  [0x6c, '■'], // l — black square
  [0x6e, '●'], // n — black circle
  [0x6f, '○'], // o — white circle
  [0x70, '□'], // p — white square
  [0x72, '◆'], // r — black diamond
  [0x73, '▲'], // s — black up triangle
  [0x74, '▼'], // t — black down triangle
  [0xa1, '●'], // ¡
]);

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
const WINGDINGS_GEOMETRY: ReadonlyMap<number, SymbolGeometry> = new Map([
  [0x6c, 'circle'],
  [0x6e, 'square'],
  [0x6f, 'square'],
  [0x72, 'square'],
  [0x73, 'square'],
  [0x75, 'diamond'],
  [0x77, 'diamond'],
]);

const WEBDINGS_GEOMETRY: ReadonlyMap<number, SymbolGeometry> = new Map([
  [0x67, 'square'],
  [0x6c, 'square'],
  [0x6e, 'circle'],
]);

const GEOMETRY_TABLES: ReadonlyMap<string, ReadonlyMap<number, SymbolGeometry>> = new Map([
  ['wingdings', WINGDINGS_GEOMETRY],
  ['wingdings 2', WINGDINGS_GEOMETRY],
  ['wingdings 3', WINGDINGS_GEOMETRY],
  ['webdings', WEBDINGS_GEOMETRY],
  ['monotype sorts', WINGDINGS_GEOMETRY],
  ['zapfdingbats', WINGDINGS_GEOMETRY],
]);

const SYMBOL_TABLES: ReadonlyMap<string, ReadonlyMap<number, string>> = new Map([
  ['wingdings', WINGDINGS],
  ['wingdings 2', WINGDINGS],
  ['wingdings 3', WINGDINGS],
  ['webdings', WEBDINGS],
  ['symbol', SYMBOL],
  ['monotype sorts', WINGDINGS],
  ['zapfdingbats', WINGDINGS],
]);
