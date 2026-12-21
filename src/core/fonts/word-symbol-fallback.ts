/**
 * The face Word for Mac draws a symbol in where the face that holds it lacks
 * it: whatever that face, one face a character. Measured on our probe
 * symfall1 (16.12): every assigned character of fifteen symbol blocks
 * (Miscellaneous Technical, Control Pictures, OCR, Enclosed Alphanumerics,
 * Box Drawing, Block Elements, Geometric Shapes, Miscellaneous Symbols,
 * Dingbats, the Miscellaneous Mathematical Symbols A and B, the Supplemental
 * Arrows A and B, Braille, Miscellaneous Symbols and Arrows), 2003 in all,
 * in Arial, Calibri and Times New Roman runs, read by the face Word's PDF
 * draws each in. Every character two or three of the faces lack Word drew in
 * the same face after each (1820 of them): Segoe UI Symbol (895), Cambria
 * Math (558), an East Asian face (162: MS Gothic after Arial and Calibri,
 * MS Mincho after Times New Roman), Apple Color Emoji (152) and Arial (45 that
 * Calibri lacks). A line holding one stands on that face's line, whatever face
 * draws it here: a ☐ in an Arial run on Segoe UI Symbol's, 15.96 pt at 12 pt
 * (in Word's PDF 15.84 and 16.08 on its 1/300-inch grid; formbox1) where
 * Arial's is 13.80. Not here: what Word drew in Roboto (8,
 * U+2B4E–2B5F), what its PDF names no character for (169, U+2B60–2BFF
 * among them), and what each face draws itself.
 *
 * The same over U+2000–218F (our probe symfall2, 17.12): General
 * Punctuation, Superscripts and Subscripts, Currency Symbols, Letterlike
 * Symbols and Number Forms, 282 characters, 200 of them Arial lacks, 165
 * Calibri and 2 Times New Roman (see {@link LATIN_HOLDS}). Again every one
 * two or three of the faces lack Word drew in the same face after each:
 * Cambria Math (90, ⁱ ₀ ℂ ⅕), Segoe UI Symbol (47, ‣ ⁂ ₕ), the East Asian
 * face (42, ※ ‥ Ⅻ), and a handful in Tahoma (₻ ₼ ₾ ₿ after Arial),
 * Microsoft YaHei (Ↄ ↅ to ↈ), Apple Color Emoji (⁉ ™ ℹ), Malgun Gothic (⁇
 * ⁈), Segoe UI (⃀ ⃁), Arial (₶ ₷ after Calibri) and Yu Gothic (↉). Not here:
 * ⅐ ⅑ ⅒ ⅟, which Word drew in a Roboto installed on our Mac, a face neither
 * Word nor macOS ships. U+2190–22FF Word draws as Ream did already (Cambria
 * Math, and the emoji arrows by their stretch; see `wordEmojiStretches`).
 *
 * Coverage only: by face, `S` Segoe UI Symbol, `M` Cambria Math, `E` Apple
 * Color Emoji, `J` the East Asian face, `A` Arial, `T` Tahoma, `Y` Microsoft
 * YaHei, `K` Malgun Gothic, `U` Segoe UI, `G` Yu Gothic; each
 * row a face's ranges of code points, in hex, unassigned ones between two of
 * the same face included.
 */
const FALLBACK_RANGES = `
M 2045-2046 2057 2071 207a-207e 2080-208e 20bd 2102-2104 2107-2112 2114-2115 2118-211d 2124-212d
M 212f-2138 213a 213d-214b 2155-215a
S 2023 2031 2038 203f-2043 204a-2056 2058-205d 2095-209c 2100-2101 2106 211e-2121 2123 213b-213c
S 214c 214f
E 2049 2122 2139
J 2024-2025 2027 2035-2037 203b 2160-2182
A 20b6-20b7
T 20bb-20bc 20be-20bf
Y 2183 2185-2188
K 2047-2048
U 20c0-20c1
G 2189
S 232b-232f 23d0-23db 23e1-23e8 23f4-23f7 2400-2426 2440-244a 24b6-24c1 24c3-24cf 24f5-24ff
S 254c-254f 256d-257f 2582-2583 2585-2587 2589-258b 258d-258f 2594-259f 25a2-25a9 25ae-25b1
S 25b4-25b5 25b7-25b9 25bb 25bd-25bf 25c1-25c3 25c5-25c9 25cd-25ce 25d0-25d7 25da-25e5 25e7-25fa
S 25ff 2605-260d 260f-2610 2612-2613 2616-2617 2619-261c 261e-261f 2621 2624-2625 2627-2629
S 262b-262d 2630-2637 263b-263f 2641 2643-2647 2654-265e 2661-2662 2664 2667 2669-267a 267c-267d
S 2680-2691 2698 269a 269d-269f 26a2-26a6 26a8-26a9 26ac-26af 26b2-26bc 26bf-26c3 26c6-26c7
S 26c9-26cd 26d0 26d2 26d5-26e8 26eb-26ef 26f6 26fb-26fc 26fe-26ff 2701 2703-2704 2706-2707 270e
S 2710-2711 2713 2715 2717-271c 271e-2720 2722-2727 2729-2732 2735-2743 2745-2746 2748-274b 274d
S 274f-2752 2756 2758-2762 2765-2775 2780-2794 2798-27a0 27a2-27af 27b1-27be 27c0-27c2 27c9-27ca
S 27ce-27cf 27ef 2800-28ff 2b00-2b03 2b08-2b0b 2b0e-2b19 2b1d-2b4c 2b51-2b54 2b56-2b59 2b7e
M 2300-2301 2303-230f 2311-2319 231c-2327 2329-232a 2330-23ce 23dc-23e0 2460-2473 24ea-24f4 2581
M 25ad 25b3 2776-277f 27c3-27c8 27cc 27d0-27ee 27f0-27ff 2900-2933 2936-29ff 2b04 2b0c-2b0d 2b1a
E 231a-231b 2328 23cf 23e9-23f3 23f8-23fa 24c2 25aa-25ab 25b6 25c0 25fb-25fe 2600-2604 260e 2611
E 2614-2615 2618 261d 2620 2622-2623 2626 262a 262e-262f 2638-263a 2640 2642 2648-2653 265f-2660
E 2663 2665-2666 2668 267b 267e-267f 2692-2697 2699 269b-269c 26a0-26a1 26a7 26aa-26ab 26b0-26b1
E 26bd-26be 26c4-26c5 26c8 26ce-26cf 26d1 26d3-26d4 26e9-26ea 26f0-26f5 26f7-26fa 26fd 2702 2705
E 2708-270d 270f 2712 2714 2716 271d 2721 2728 2733-2734 2744 2747 274c 274e 2753-2755 2757
E 2763-2764 2795-2797 27a1 27b0 27bf 2934-2935 2b05-2b07 2b1b-2b1c 2b50 2b55
J 2474-24b5 24d0-24e9 2501 2503-250b 250d-250f 2511-2513 2515-2517 2519-254b
A 2550-256c 2580 2584 2588 258c 2590-2593 25a0 25ac 25b2 25ba 25bc 25c4 25d8-25d9
`;

/** The face a symbol falls to (see {@link FALLBACK_RANGES}). */
export type WordSymbolFallback =
  | 'Segoe UI Symbol'
  | 'Cambria Math'
  | 'Apple Color Emoji'
  | 'Arial'
  | 'Tahoma'
  | 'Microsoft YaHei'
  | 'Malgun Gothic'
  | 'Segoe UI'
  | 'Yu Gothic'
  | 'east-asian';

const FACES: Readonly<Record<string, WordSymbolFallback>> = {
  S: 'Segoe UI Symbol',
  M: 'Cambria Math',
  E: 'Apple Color Emoji',
  J: 'east-asian',
  A: 'Arial',
  T: 'Tahoma',
  Y: 'Microsoft YaHei',
  K: 'Malgun Gothic',
  U: 'Segoe UI',
  G: 'Yu Gothic',
};

/** The ranges, sorted by their first code point: first, last, face. */
const RANGES: ReadonlyArray<readonly [number, number, WordSymbolFallback]> = (() => {
  const out: Array<readonly [number, number, WordSymbolFallback]> = [];
  for (const row of FALLBACK_RANGES.trim().split('\n')) {
    const [tag, ...ranges] = row.split(' ');
    const face = FACES[tag!]!;
    for (const range of ranges) {
      const [first, last] = range.split('-');
      const a = Number.parseInt(first!, 16);
      out.push([a, last === undefined ? a : Number.parseInt(last, 16), face]);
    }
  }
  return out.sort((x, y) => x[0] - y[0]);
})();

/**
 * What Word's own faces hold of U+2300–2BFF, the blocks of
 * {@link FALLBACK_RANGES}'s probe and the Supplemental Mathematical Operators
 * between them: the code points each face's cmap maps, read from the faces
 * Word for Mac ships. A face Word has draws what it holds itself, and what it
 * lacks in the face of {@link FALLBACK_RANGES} (symfall1 for Arial, Calibri
 * and Times New Roman; cells1 for MS Gothic, MS Mincho, SimSun, NSimSun,
 * SimHei, MingLiU, BatangChe, GulimChe and HGGothicE, all 393 characters of
 * these blocks it set for each, U+2700 aside, which no face holds and Word
 * draws as the face's .notdef). Ream's stand-ins hold other sets (Arimo all of
 * Box Drawing, which Word's Arial draws only the WGL4 part of; Noto Sans JP
 * not the ☒ MS Gothic holds). Where its neighbours fall to another face, Word
 * draws a character the face holds in theirs too (Arial's ♥ in Apple Color
 * Emoji beside ♤ and ♧, its ♪ in Segoe UI Symbol beside ♩ and ♬; a lone ♥
 * in Arial, arrowctx1); those neighbours carry that face's line already.
 *
 * Each row: the faces' names, comma separated, then `|` and the ranges they
 * hold, in hex, over as many lines as it takes.
 */
const OWN_RANGES = `
Arial,Times New Roman|
2302 2310 2320-2321 2500 2502 250c 2510 2514 2518 251c 2524 252c 2534 253c 2550-256c 2580 2584
2588 258c 2590-2593 25a0-25a1 25aa-25ac 25b2 25ba 25bc 25c4 25ca-25cc 25cf 25d8-25d9 25e6
263a-263c 2640 2642 2660 2663 2665-2666 266a-266b 266f
Calibri,Calibri Light|
2302 2310 2320-2321 2460-2473 24ea-24f4 24ff-2500 2502 250c 2510 2514 2518 25a1 25aa-25ab
25ca-25cc 25cf 25e6 2776-277f
Cambria|
2300-2307 230c-232a 2330-239a 23b8-23cf 2460-2473 24ea-24f4 24ff-2500 2502 250c 2510 2514 2518
251c 2524 252c 2534 2581 2588 2592 25ca-25cc 2660-2661 2776-277f 27d0-27e5 27f0-27ff 2900-29fb
29fe-2aff 2b04 2b06-2b07 2b0c-2b0d
MS Gothic,MS UI Gothic,MS PGothic,MS Mincho,MS PMincho|
2302 2305-2306 2310 2312 2318 2320-2321 23be-23cc 23ce 2423 2460-24fe 2500-2595 25a0-25ef
2600-2613 2616-2617 261a-266f 2701-2704 2706-2709 270c-2727 2729-274b 274d 274f-2752 2756
2758-275e 2761-2767 2776-2794 2798-27af 27b1-27be 2934-2935 2985-2986 29bf 29fa-29fb
SimSun,NSimSun,SimHei|
2312 2460-2469 2474-249b 2500-254b 2550-2573 2581-258f 2593-2595 25a0-25a1 25b2-25b3 25bc-25bd
25c6-25c7 25cb 25ce-25cf 25e2-25e5 2605-2606 2609 2640 2642
MingLiU,PMingLiU,MingLiU_HKSCS|
2307 23da-23db 2460-2469 2474-247d 2500-2502 250c 2510 2514 2518 251c-251d 2524-2525 252c 2534
253c 253f 2550-2574 2581-258f 2593-2595 25a0-25a1 25b2-25b3 25bc-25bd 25c6-25c7 25cb 25ce-25cf
25e2-25e5 2605-2606 2609 2640-2642 273d
Batang,BatangChe,Gungsuh,GungsuhChe,Gulim,GulimChe,Dotum,DotumChe|
2302 2310 2312 2320-2321 2460-246e 2474-2482 249c-24b5 24d0-24e9 2500-2503 250c-254b 2550-256c
2580 2584 2588 258c 2590-2593 25a0-25a1 25a3-25ac 25b2-25b3 25b6-25b7 25ba 25bc-25bd 25c0-25c1
25c4 25c6-25c8 25ca-25cb 25ce-25d1 25d8-25d9 25e6 2605-2606 260e-260f 261c 261e 263a-263c 2640
2642 2660-2661 2663-266d
HGGothicE,HGPGothicE,HGSGothicE,HGMinchoE,HGPMinchoE,HGSMinchoE,HGSoeiKakugothicUB,HGPSoeiKakugothicUB,HGSSoeiKakugothicUB|
2305-2306 2312 2318 23be-23cc 23ce 2423 2460-2473 24d0-24e9 24eb-24fe 2500-2503 250c 250f-2510
2513-2514 2517-2518 251b-251d 2520 2523-2525 2528 252b-252c 252f-2530 2533-2534 2537-2538
253b-253c 253f 2542 254b 25a0-25a1 25b1-25b3 25b6-25b7 25bc-25bd 25c0-25c1 25c6-25c7 25c9 25cb
25ce-25d3 25e6 25ef 2600-2603 2605-2606 260e 2616-2617 261e 2640 2642 2660-266f 2713 2756
2776-277f 2934-2935 29bf 29fa-29fb
`;

/**
 * What Word's Arial, Calibri and Times New Roman draw themselves of
 * U+2000–218F (`H`) and what they lack (`L`), read from Word for Mac's PDF of
 * our probe symfall2 (17.12): every assigned character of the blocks there
 * but the spaces, the format characters and the combining marks, which it
 * did not set, and those its PDF names no character for (‐ ‑ ‖ ′ ″ ↊ ↋ in
 * some). Arimo, Ream's Arial, holds superscripts, subscripts and fractions
 * Word's Arial lacks. Each row a face and its ranges, in hex, running on over
 * unassigned code points only.
 */
const LATIN_HOLDS = `
Arial|H 2012-2015 2017-2022 2026 2030 2032-2034 2039-203a 203c-203e 2044 205e 2070 2074-2079 207f
Arial|H 2090-2094 20a0-20ba 2105 2113 2116-2117 212e 214d-214e 2153-2154 215b-215e 2184
Arial|L 2023-2025 2027 2031 2035-2038 203b 203f-2043 2045-205d 2071 207a-207e 2080-208e 2095-209c
Arial|L 20bb-20c1 2100-2104 2106-2112 2114-2115 2118-212d 212f-214c 214f-2152 2155-215a 215f-2183
Arial|L 2185-2189
Calibri|H 2012-2022 2026 2030 2034 2038-203a 203c-203e 2044 205e 2070-2094 20a0-20b5 20b8-20bf 2105
Calibri|H 2113 2116-2117 2120 212e 2132 214d-214e 2153-215f 2183-2184
Calibri|L 2023-2025 2027 2031 2035-2037 203b 203f-2043 2045-205d 2095-209c 20b6-20b7 20c0-20c1
Calibri|L 2100-2104 2106-2112 2114-2115 2118-211f 2121-212d 212f-2131 2133-214c 214f-2152 2160-2182
Calibri|L 2185-2189
Times New Roman|H 2010-2015 2017-2027 2030-205e 2070-20bf 2100-218b
Times New Roman|L 20c0-20c1
`;

/** Ranges in hex, `a-b` or `a`, as first and last code points. */
function hexRanges(text: string): Array<readonly [number, number]> {
  return text.split(' ').map((range) => {
    const [first, last] = range.split('-');
    const a = Number.parseInt(first!, 16);
    return [a, last === undefined ? a : Number.parseInt(last, 16)] as const;
  });
}

/** {@link LATIN_HOLDS} by name, lower case: what each face holds and lacks. */
const LATIN_HELD: ReadonlyMap<
  string,
  { held: Array<readonly [number, number]>; lacks: Array<readonly [number, number]> }
> = (() => {
  const out = new Map<
    string,
    { held: Array<readonly [number, number]>; lacks: Array<readonly [number, number]> }
  >();
  for (const row of LATIN_HOLDS.trim().split('\n')) {
    // `Times New Roman|H 2010-2015 …`: the name, the tag, the ranges.
    const bar = row.indexOf('|');
    const key = row.slice(0, bar).toLowerCase();
    const entry = out.get(key) ?? { held: [], lacks: [] };
    const ranges = hexRanges(row.slice(bar + 3));
    (row[bar + 1] === 'H' ? entry.held : entry.lacks).push(...ranges);
    out.set(key, entry);
  }
  return out;
})();

/** Whether a code point falls in one of a list of ranges. */
function inRanges(ranges: ReadonlyArray<readonly [number, number]>, cp: number): boolean {
  return ranges.some(([a, b]) => cp >= a && cp <= b);
}

/** {@link OWN_RANGES} by name, lower case. */
const OWN_SYMBOLS: ReadonlyMap<string, ReadonlySet<number>> = (() => {
  const out = new Map<string, ReadonlySet<number>>();
  let names: ReadonlyArray<string> = [];
  let held = new Set<number>();
  for (const line of OWN_RANGES.trim().split('\n')) {
    if (line.endsWith('|')) {
      names = line.slice(0, -1).split(',');
      held = new Set<number>();
      for (const name of names) out.set(name.toLowerCase(), held);
      continue;
    }
    for (const range of line.split(' ')) {
      const [first, last] = range.split('-');
      const a = Number.parseInt(first!, 16);
      const b = last === undefined ? a : Number.parseInt(last, 16);
      for (let cp = a; cp <= b; cp++) held.add(cp);
    }
  }
  return out;
})();

/** The East Asian faces of {@link OWN_RANGES}. */
const EAST_ASIAN: ReadonlySet<string> = new Set(
  [...OWN_SYMBOLS.keys()].filter(
    (name) => !['arial', 'times new roman', 'calibri', 'calibri light', 'cambria'].includes(name),
  ),
);

/**
 * Whether a face is one of the East Asian faces whose holdings
 * {@link OWN_RANGES} lists: what they lack of the East Asian rows of
 * {@link FALLBACK_RANGES} Word draws in MS Mincho, whatever their class
 * (cells1: SimHei, HGGothicE and GulimChe as SimSun).
 *
 * @param name The face's name.
 * @returns Whether it is one.
 */
export function wordSymbolFaceIsEastAsian(name: string | undefined): boolean {
  return name !== undefined && EAST_ASIAN.has(name.trim().toLowerCase());
}

/**
 * Whether Word's own face of a name lacks a character of U+2300–2BFF (see
 * {@link OWN_RANGES}), whatever the face standing in for it here holds.
 *
 * @param name The face the run names.
 * @param cp   The code point.
 * @returns `true` or `false` for a face and block measured, else `undefined`.
 */
export function wordFaceLacksSymbol(name: string | undefined, cp: number): boolean | undefined {
  if (cp >= 0x2000 && cp <= 0x218f) {
    const latin = name === undefined ? undefined : LATIN_HELD.get(name.trim().toLowerCase());
    if (latin === undefined) return undefined;
    return inRanges(latin.lacks, cp) ? true : inRanges(latin.held, cp) ? false : undefined;
  }
  const own = name === undefined ? undefined : OWN_SYMBOLS.get(name.trim().toLowerCase());
  if (own === undefined || cp < 0x2300 || cp > 0x2bff) return undefined;
  return !own.has(cp);
}

/**
 * The face Word for Mac draws a symbol in where the face that holds it lacks
 * it (see {@link FALLBACK_RANGES}).
 *
 * @param cp The code point.
 * @returns The face, `east-asian` for the one the run's Latin class picks,
 *          or `undefined` where Word's choice is not measured.
 */
export function wordSymbolFallbackOf(cp: number): WordSymbolFallback | undefined {
  let lo = 0;
  let hi = RANGES.length - 1;
  while (lo <= hi) {
    const mid = (lo + hi) >> 1;
    const [a, b, face] = RANGES[mid]!;
    if (cp < a) hi = mid - 1;
    else if (cp > b) lo = mid + 1;
    else return face;
  }
  return undefined;
}

/**
 * The face Word for Mac draws a Zapf Dingbats picture in, which it reads by
 * byte and has no face of (see `wordPicturesWithoutFace`): it sets them as
 * Cambria's text, in Cambria where Cambria holds the picture (❶ to ➓, ♠, →,
 * ↔), in the face of {@link FALLBACK_RANGES} where it does not (✁ in Segoe
 * UI Symbol, ✂ and ♥ in Apple Color Emoji), and the shapes of Windows' WGL4
 * set it lacks (● ■ ▲ ▼) in Times New Roman, the face of its class, as it
 * draws what Calibri lacks of them in Arial. Our probe zapf2 (17.12): each of
 * the 188 pictures alone at 36 pt, every one drawn so.
 *
 * @param cp The picture's code point, as the byte reads.
 * @returns The face's name.
 */
export function wordZapfDingbatsFace(cp: number): string {
  if (wordFaceLacksSymbol('Cambria', cp) !== true) return 'Cambria';
  const face = wordSymbolFallbackOf(cp);
  return face === undefined || face === 'Arial'
    ? 'Times New Roman'
    : face === 'east-asian'
      ? 'MS Mincho'
      : face;
}
