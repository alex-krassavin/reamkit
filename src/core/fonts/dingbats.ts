// §9.6.2.2 / Annex D.6 — the ZapfDingbats face, which is one of the fourteen a
// PDF may use without embedding anything.
//
// It is a font of PICTURES with an encoding of its own: code 0x4B is not the
// letter K but `a38`, the six-pointed star ✫, and the names run a1..a202 in an
// order Adobe published rather than any obvious one. Read through the standard
// Latin encoding — which is what a reader does when a font states none —
// ZapfDingbats.pdf's five hundred pictures came back as the alphabet.
//
// The table below is that encoding together with the glyph list: each entry is
// the code, the number in its `aNN` name, and the character it stands for. It
// was transcribed from ZapfDingbats.pdf itself, which is the XSL test suite's
// conformance test for exactly this repertory and prints all 201 of them —
// code, name and code point, one to a row.
//
// Monotype Sorts, which Word for Mac ships, is the same face under another
// name: its glyph names, byte by byte, are these `aNN` at these codes, all
// 201 (MonotypeSorts.ttf, post table). So the PDF reader reads ZapfDingbats
// with this table, and a document's text, bullets and metafiles in Monotype
// Sorts or Zapf Dingbats are read with it too (see `fromSymbolFont`).

/**
 * The character a ZapfDingbats code stands for, or `undefined` for an unused one.
 *
 * @param code The code, 0x21 to 0xFE.
 */
export function zapfDingbatsChar(code: number): string | undefined {
  const cp = BY_CODE.get(code);
  return cp === undefined ? undefined : String.fromCodePoint(cp);
}

/**
 * The character a dingbat's glyph NAME stands for — `a38` is ✫ — for a font
 * that names its glyphs through `/Differences` (§9.6.6.1).
 *
 * @param name The glyph name.
 */
export function dingbatChar(name: string): string | undefined {
  const found = /^a(\d{1,3})$/u.exec(name);
  const cp = found ? BY_NAME.get(Number(found[1])) : undefined;
  return cp === undefined ? undefined : String.fromCodePoint(cp);
}

/**
 * Whether a base font names the ZapfDingbats face (§9.6.2.2 Table 109).
 *
 * @param baseFont The `/BaseFont`, a subset's tag included.
 */
export function isZapfDingbats(baseFont: string): boolean {
  return /^(?:[a-z]{6}\+)?zapfdingbats$/u.test(baseFont.trim().toLowerCase());
}

/**
 * Whether a character is one of the ZapfDingbats encoding's: ❘ (U+2758), the
 * picture at `x`, is; `x` is not.
 *
 * @param cp The code point.
 */
export function isZapfDingbatsCharacter(cp: number): boolean {
  return CHARACTERS.has(cp);
}

/** Code, the number in its `aNN` name, the character. */
const DINGBATS: ReadonlyArray<readonly [number, number, number]> = [
  [33, 1, 0x2701],
  [34, 2, 0x2702],
  [35, 202, 0x2703],
  [36, 3, 0x2704],
  [37, 4, 0x260e],
  [38, 5, 0x2706],
  [39, 119, 0x2707],
  [40, 118, 0x2708],
  [41, 117, 0x2709],
  [42, 11, 0x261b],
  [43, 12, 0x261e],
  [44, 13, 0x270c],
  [45, 14, 0x270d],
  [46, 15, 0x270e],
  [47, 16, 0x270f],
  [48, 105, 0x2710],
  [49, 17, 0x2711],
  [50, 18, 0x2712],
  [51, 19, 0x2713],
  [52, 20, 0x2714],
  [53, 21, 0x2715],
  [54, 22, 0x2716],
  [55, 23, 0x2717],
  [56, 24, 0x2718],
  [57, 25, 0x2719],
  [58, 26, 0x271a],
  [59, 27, 0x271b],
  [60, 28, 0x271c],
  [61, 6, 0x271d],
  [62, 7, 0x271e],
  [63, 8, 0x271f],
  [64, 9, 0x2720],
  [65, 10, 0x2721],
  [66, 29, 0x2722],
  [67, 30, 0x2723],
  [68, 31, 0x2724],
  [69, 32, 0x2725],
  [70, 33, 0x2726],
  [71, 34, 0x2727],
  [72, 35, 0x2605],
  [73, 36, 0x2729],
  [74, 37, 0x272a],
  [75, 38, 0x272b],
  [76, 39, 0x272c],
  [77, 40, 0x272d],
  [78, 41, 0x272e],
  [79, 42, 0x272f],
  [80, 43, 0x2730],
  [81, 44, 0x2731],
  [82, 45, 0x2732],
  [83, 46, 0x2733],
  [84, 47, 0x2734],
  [85, 48, 0x2735],
  [86, 49, 0x2736],
  [87, 50, 0x2737],
  [88, 51, 0x2738],
  [89, 52, 0x2739],
  [90, 53, 0x273a],
  [91, 54, 0x273b],
  [92, 55, 0x273c],
  [93, 56, 0x273d],
  [94, 57, 0x273e],
  [95, 58, 0x273f],
  [96, 59, 0x2740],
  [97, 60, 0x2741],
  [98, 61, 0x2742],
  [99, 62, 0x2743],
  [100, 63, 0x2744],
  [101, 64, 0x2745],
  [102, 65, 0x2746],
  [103, 66, 0x2747],
  [104, 67, 0x2748],
  [105, 68, 0x2749],
  [106, 69, 0x274a],
  [107, 70, 0x274b],
  [108, 71, 0x25cf],
  [109, 72, 0x274d],
  [110, 73, 0x25a0],
  [111, 74, 0x274f],
  [112, 203, 0x2750],
  [113, 75, 0x2751],
  [114, 204, 0x2752],
  [115, 76, 0x25b2],
  [116, 77, 0x25bc],
  [117, 78, 0x25c6],
  [118, 79, 0x2756],
  [119, 81, 0x25d7],
  [120, 82, 0x2758],
  [121, 83, 0x2759],
  [122, 84, 0x275a],
  [123, 97, 0x275b],
  [124, 98, 0x275c],
  [125, 99, 0x275d],
  [126, 100, 0x275e],
  [128, 89, 0xf8d7],
  [129, 90, 0xf8d8],
  [130, 93, 0xf8d9],
  [131, 94, 0xf8da],
  [132, 91, 0xf8db],
  [133, 92, 0xf8dc],
  [134, 205, 0xf8dd],
  [135, 85, 0xf8de],
  [136, 206, 0xf8df],
  [137, 86, 0xf8e0],
  [138, 87, 0xf8e1],
  [139, 88, 0xf8e2],
  [140, 95, 0xf8e3],
  [141, 96, 0xf8e4],
  [161, 101, 0x2761],
  [162, 102, 0x2762],
  [163, 103, 0x2763],
  [164, 104, 0x2764],
  [165, 106, 0x2765],
  [166, 107, 0x2766],
  [167, 108, 0x2767],
  [168, 112, 0x2663],
  [169, 111, 0x2666],
  [170, 110, 0x2665],
  [171, 109, 0x2660],
  [172, 120, 0x2460],
  [173, 121, 0x2461],
  [174, 122, 0x2462],
  [175, 123, 0x2463],
  [176, 124, 0x2464],
  [177, 125, 0x2465],
  [178, 126, 0x2466],
  [179, 127, 0x2467],
  [180, 128, 0x2468],
  [181, 129, 0x2469],
  [182, 130, 0x2776],
  [183, 131, 0x2777],
  [184, 132, 0x2778],
  [185, 133, 0x2779],
  [186, 134, 0x277a],
  [187, 135, 0x277b],
  [188, 136, 0x277c],
  [189, 137, 0x277d],
  [190, 138, 0x277e],
  [191, 139, 0x277f],
  [192, 140, 0x2780],
  [193, 141, 0x2781],
  [194, 142, 0x2782],
  [195, 143, 0x2783],
  [196, 144, 0x2784],
  [197, 145, 0x2785],
  [198, 146, 0x2786],
  [199, 147, 0x2787],
  [200, 148, 0x2788],
  [201, 149, 0x2789],
  [202, 150, 0x278a],
  [203, 151, 0x278b],
  [204, 152, 0x278c],
  [205, 153, 0x278d],
  [206, 154, 0x278e],
  [207, 155, 0x278f],
  [208, 156, 0x2790],
  [209, 157, 0x2791],
  [210, 158, 0x2792],
  [211, 159, 0x2793],
  [212, 160, 0x2794],
  [213, 161, 0x2192],
  [214, 163, 0x2194],
  [215, 164, 0x2195],
  [216, 196, 0x2798],
  [217, 165, 0x2799],
  [218, 192, 0x279a],
  [219, 166, 0x279b],
  [220, 167, 0x279c],
  [221, 168, 0x279d],
  [222, 169, 0x279e],
  [223, 170, 0x279f],
  [224, 171, 0x27a0],
  [225, 172, 0x27a1],
  [226, 173, 0x27a2],
  [227, 162, 0x27a3],
  [228, 174, 0x27a4],
  [229, 175, 0x27a5],
  [230, 176, 0x27a6],
  [231, 177, 0x27a7],
  [232, 178, 0x27a8],
  [233, 179, 0x27a9],
  [234, 193, 0x27aa],
  [235, 180, 0x27ab],
  [236, 199, 0x27ac],
  [237, 181, 0x27ad],
  [238, 200, 0x27ae],
  [239, 182, 0x27af],
  [241, 201, 0x27b1],
  [242, 183, 0x27b2],
  [243, 184, 0x27b3],
  [244, 197, 0x27b4],
  [245, 185, 0x27b5],
  [246, 194, 0x27b6],
  [247, 198, 0x27b7],
  [248, 186, 0x27b8],
  [249, 195, 0x27b9],
  [250, 187, 0x27ba],
  [251, 188, 0x27bb],
  [252, 189, 0x27bc],
  [253, 190, 0x27bd],
  [254, 191, 0x27be],
];

const BY_CODE = new Map(DINGBATS.map(([code, , cp]) => [code, cp]));
const BY_NAME = new Map(DINGBATS.map(([, name, cp]) => [name, cp]));
const CHARACTERS: ReadonlySet<number> = new Set(DINGBATS.map(([, , cp]) => cp));
