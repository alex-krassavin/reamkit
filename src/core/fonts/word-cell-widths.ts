// The width Word sets a character at in an East Asian face that draws every
// letter of its Latin half an em wide: a whole em where the face's code page
// writes it in two bytes.
//
// MS Gothic, MS Mincho, SimSun, NSimSun, SimHei, BatangChe and GulimChe set
// each character at half an em or a whole one, and which by the code page they
// were made for: α → ① ★ ※ ‘ ” — … ° × are an em wide in MS Gothic, which
// Shift_JIS writes in two bytes, and é ¡ ‚ ½ half an em, which it writes in
// one or not at all. Measured in Word for Mac by the advance its PDF gives each
// character, the run naming the face in every slot: our probe cells1 (16.12)
// sampled 1023 characters in each face, and cells2 (16.12) every one that is
// not Han, Kana or Hangul which the code pages the WHATWG Encoding Standard
// decodes — Windows' 932, 936 and 949 — write in two bytes. MS Gothic draws all
// 310 of Shift_JIS's an em wide, BatangChe all 606 of EUC-KR's, and SimSun 565
// of GBK's 597: the letters of pinyin, à to ǜ, ɑ and ɡ, are half an em, and ḿ
// is Cambria Math's. MS Mincho, NSimSun, SimHei and GulimChe set what cells1
// sampled as their siblings do. MS Gothic sets more at an em that Shift_JIS has
// not: Ǎ to ǜ, ‖, the Roman numerals, the enclosed alphanumerics, and the
// symbols and dingbats it has (`JIS_CELLS`). MingLiU fits neither Big5 nor
// HKSCS and is left out.
//
// Next to a character the face lacks, Word may draw one it has in the face it
// falls back to: SimSun's ∈ and √ beside ∆ and ∊ are Cambria Math's (cells1),
// alone SimSun's own (cells2). That is not followed here.
//
// Ream's stand-ins for these faces draw their Latin in Cousine, squeezed to
// half an em (see `EAST_ASIAN_LATIN` in ./remote-fonts), and an α or a → in it
// stood half as wide as Word's.

import { scriptForCodepoint } from '@/core/fonts/scripts';

/** A code page the WHATWG Encoding Standard decodes. */
export type CodePage = 'shift_jis' | 'gbk' | 'euc-kr';

// The faces, by every name Word knows them by, lower-cased.
const CELL_FACES: ReadonlyMap<string, CodePage> = new Map([
  ['ms gothic', 'shift_jis'],
  ['ｍｓ ゴシック', 'shift_jis'],
  ['ms mincho', 'shift_jis'],
  ['ｍｓ 明朝', 'shift_jis'],
  ['simsun', 'gbk'],
  ['宋体', 'gbk'],
  ['nsimsun', 'gbk'],
  ['新宋体', 'gbk'],
  ['simhei', 'gbk'],
  ['黑体', 'gbk'],
  ['batangche', 'euc-kr'],
  ['바탕체', 'euc-kr'],
  ['gulimche', 'euc-kr'],
  ['굴림체', 'euc-kr'],
]);

// The bytes a lead byte of each code page is followed by in a character of
// two, and its lead bytes.
const PAIRS: Record<
  CodePage,
  readonly [ReadonlyArray<readonly [number, number]>, ReadonlyArray<readonly [number, number]>]
> = {
  shift_jis: [
    [
      [0x81, 0x9f],
      [0xe0, 0xfc],
    ],
    [
      [0x40, 0x7e],
      [0x80, 0xfc],
    ],
  ],
  gbk: [
    [[0x81, 0xfe]],
    [
      [0x40, 0x7e],
      [0x80, 0xfe],
    ],
  ],
  'euc-kr': [
    [[0x81, 0xfe]],
    [
      [0x41, 0x5a],
      [0x61, 0x7a],
      [0x81, 0xfe],
    ],
  ],
};

// What MS Gothic and MS Mincho set at an em that Shift_JIS has not: Ǎ to ǜ, ‖,
// the Roman numerals, the enclosed alphanumerics, the symbols and dingbats they
// draw themselves (not ☹ ☺ ☻ ☼, the suits, ♩ ♫ ♬ ♮, nor what Word draws in
// Segoe UI Symbol), with the emoji among them, which Word draws an em wide in
// Apple Color Emoji, and ￦ (our probe cells2, 16.12).
const JIS_CELLS: ReadonlyArray<readonly [number, number]> = [
  [0x01cd, 0x01dc],
  [0x2016, 0x2016],
  [0x2160, 0x217f],
  [0x2460, 0x24fe],
  [0x2600, 0x2618],
  [0x261d, 0x2638],
  [0x263d, 0x265f],
  [0x2668, 0x2668],
  [0x2700, 0x275e],
  [0x2763, 0x2767],
  [0x2776, 0x27bf],
  [0xffe6, 0xffe6],
];

// …and the symbols they set at half an em, which Ream's stand-ins draw in faces
// of other widths: ☹ ☺ ☻ ☼, the suits, ♩, ♫ ♬ and ♮ (cells2).
const JIS_HALF_CELLS: ReadonlyArray<readonly [number, number]> = [
  [0x2639, 0x263c],
  [0x2660, 0x2667],
  [0x2669, 0x2669],
  [0x266b, 0x266c],
  [0x266e, 0x266e],
];

// The Latin letters SimSun sets at half an em though GBK writes those of
// pinyin in two bytes, and ḿ, which Word draws in Cambria Math: all but × and ÷.
const GBK_HALF_LETTERS: ReadonlyArray<readonly [number, number]> = [
  [0x00c0, 0x00d6],
  [0x00d8, 0x00f6],
  [0x00f8, 0x02af],
  [0x1e00, 0x1eff],
];

/** Whether a code point falls in one of the blocks. */
function inBlocks(cp: number, blocks: ReadonlyArray<readonly [number, number]>): boolean {
  return blocks.some(([a, b]) => cp >= a && cp <= b);
}

const doubleBytes = new Map<CodePage, ReadonlySet<number>>();

/**
 * The characters a code page writes in two bytes, but those of the private use
 * area: every pair of bytes decoded at once, each followed by a line feed,
 * where a pair that is no character decodes to U+FFFD. Empty where the
 * platform's decoder lacks the code page.
 */
function doubleByte(page: CodePage): ReadonlySet<number> {
  const known = doubleBytes.get(page);
  if (known !== undefined) return known;
  const out = new Set<number>();
  let decoder: TextDecoder | undefined;
  try {
    decoder = new TextDecoder(page);
  } catch {
    decoder = undefined;
  }
  if (decoder !== undefined) {
    const [leads, trails] = PAIRS[page];
    const bytes: Array<number> = [];
    for (const [a, b] of leads) {
      for (let lead = a; lead <= b; lead++) {
        for (const [c, d] of trails) for (let t = c; t <= d; t++) bytes.push(lead, t, 0x0a);
      }
    }
    for (const piece of decoder.decode(Uint8Array.from(bytes)).split('\n')) {
      const cp = piece.codePointAt(0) ?? 0;
      if (piece.length !== (cp > 0xffff ? 2 : 1) || cp === 0xfffd) continue;
      if (cp >= 0xe000 && cp <= 0xf8ff) continue;
      out.add(cp);
    }
  }
  doubleBytes.set(page, out);
  return out;
}

const cellChars = new Map<CodePage, ReadonlyMap<number, 1 | 0.5>>();

/**
 * The characters a face of cells sets at a width Ream's stand-in does not,
 * with that width in ems: a whole em for what the code page writes in two
 * bytes and the blocks measured besides, half for MS Gothic's symbols of half
 * an em (see the notes above). Han, Kana and Hangul are left to the faces that
 * draw them, and the Latin Ream's Cousine already sets at half an em.
 *
 * @param page The face's code page (see {@link wordCellPage}).
 * @returns The width of each character, in ems.
 */
export function wordCellChars(page: CodePage): ReadonlyMap<number, 1 | 0.5> {
  const known = cellChars.get(page);
  if (known !== undefined) return known;
  const out = new Map<number, 1 | 0.5>();
  for (const cp of doubleByte(page)) {
    if (cp < 0xa0) continue;
    const script = scriptForCodepoint(cp);
    if (script === 'jp' || script === 'kr' || script === 'sc') continue;
    if (page === 'gbk' && inBlocks(cp, GBK_HALF_LETTERS)) continue;
    out.set(cp, 1);
  }
  const add = (blocks: ReadonlyArray<readonly [number, number]>, em: 1 | 0.5): void => {
    for (const [a, b] of blocks) for (let cp = a; cp <= b; cp++) out.set(cp, em);
  };
  if (page === 'shift_jis') {
    add(JIS_CELLS, 1);
    add(JIS_HALF_CELLS, 0.5);
  } else {
    // SimSun's and BatangChe's euro, and BatangChe's ®.
    out.set(0x20ac, 1);
    if (page === 'euc-kr') out.set(0xae, 1);
  }
  cellChars.set(page, out);
  return out;
}

/**
 * The code page a face of cells was made for, where Word sets its characters
 * by it (see the notes above).
 *
 * @param name The face's name.
 * @returns The code page, or `undefined` for any other face.
 */
export function wordCellPage(name: string | undefined): CodePage | undefined {
  return name === undefined ? undefined : CELL_FACES.get(name.trim().toLowerCase());
}

/**
 * The width, in ems, Word sets a character at in a face of cells, where Ream's
 * stand-in sets it at another (see {@link wordCellChars}).
 *
 * @param name The face Word draws the character in.
 * @param cp   The code point.
 * @returns 1 or 0.5, or `undefined` where Word sets the character otherwise.
 */
export function wordCellEm(name: string | undefined, cp: number): 1 | 0.5 | undefined {
  const page = wordCellPage(name);
  return page === undefined ? undefined : wordCellChars(page).get(cp);
}
