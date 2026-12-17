// Arabic cursive joining (Unicode §9.2, "Arabic Cursive Joining"). Arabic
// letters take one of four contextual shapes — isolated, initial, medial,
// final — chosen from the joining types of the surrounding letters. This module
// is pure: it classifies code points and assigns each a form; the shaper then
// swaps in the matching glyph via the font's init/medi/fina GSUB lookups.
//
// Coverage: the standard Arabic block (U+0600–U+06FF) plus the tatweel and the
// ZWJ/ZWNJ controls — enough for ordinary Arabic text. Presentation-form blocks
// and the rarer extended letters fall back to dual-joining, which is correct for
// the vast majority of letters.

/**
 * A character's Arabic joining class (ArabicShaping.txt): Right-, Left-,
 * Dual-joining, join-Causing, Non-joining, or Transparent (combining marks).
 */
export type JoiningType = 'R' | 'L' | 'D' | 'C' | 'U' | 'T';
/** The contextual cursive form a letter takes: isolated, initial, medial or final. */
export type ArabicForm = 'isol' | 'init' | 'medi' | 'fina';

// Right-joining letters: they connect only to the preceding letter (so they can
// only ever be isolated or final). The canonical set from ArabicShaping.txt for
// the common Arabic letters (alef family, dal, dhal, reh, zain, waw, teh marbuta
// and a few extended forms).
const RIGHT_JOINING = new Set<number>([
  0x0622, 0x0623, 0x0624, 0x0625, 0x0627, 0x0629, 0x062f, 0x0630, 0x0631, 0x0632, 0x0648, 0x0671,
  0x0672, 0x0673, 0x0675, 0x0676, 0x0677, 0x0688, 0x0689, 0x068a, 0x068b, 0x068c, 0x068d, 0x068e,
  0x068f, 0x0690, 0x0691, 0x0692, 0x0693, 0x0694, 0x0695, 0x0696, 0x0697, 0x0698, 0x0699, 0x06c0,
  0x06c3, 0x06c4, 0x06c5, 0x06c6, 0x06c7, 0x06c8, 0x06c9, 0x06ca, 0x06cb, 0x06cd, 0x06cf, 0x06d2,
  0x06d3, 0x06d5, 0x06ee, 0x06ef,
]);

// Transparent (marks): skipped when looking at neighbours. The Arabic combining
// marks / harakat ranges plus the superscript alef.
function isTransparentMark(cp: number): boolean {
  return (
    (cp >= 0x0610 && cp <= 0x061a) ||
    (cp >= 0x064b && cp <= 0x065f) ||
    cp === 0x0670 ||
    (cp >= 0x06d6 && cp <= 0x06dc) ||
    (cp >= 0x06df && cp <= 0x06e4) ||
    cp === 0x06e7 ||
    cp === 0x06e8 ||
    (cp >= 0x06ea && cp <= 0x06ed)
  );
}

/**
 * Classify a code point's Arabic {@link JoiningType}. Covers the standard Arabic
 * block plus tatweel and the ZWJ/ZWNJ controls; everything else is non-joining.
 *
 * @param cp The Unicode code point.
 * @returns Its joining type.
 */
export function arabicJoiningType(cp: number): JoiningType {
  if (cp === 0x0640) return 'C'; // tatweel (kashida)
  if (cp === 0x0621 || cp === 0x0674) return 'U'; // hamza and high hamza join neither side
  if (cp === 0x200d) return 'C'; // ZWJ
  if (cp === 0x200c) return 'U'; // ZWNJ
  if (isTransparentMark(cp)) return 'T';
  if (RIGHT_JOINING.has(cp)) return 'R';
  // Remaining Arabic letters in the main block are dual-joining.
  if ((cp >= 0x0620 && cp <= 0x064a) || (cp >= 0x066e && cp <= 0x06d3) || cp === 0x06ff) {
    return 'D';
  }
  return 'U'; // non-Arabic / non-joining
}

const canJoinRight = (t: JoiningType): boolean => t === 'R' || t === 'D' || t === 'C'; // toward prev
const canJoinLeft = (t: JoiningType): boolean => t === 'L' || t === 'D' || t === 'C'; // toward next

/**
 * Assign a cursive {@link ArabicForm} to each code point in a run, from the
 * joining types of the surrounding letters (transparent marks are skipped).
 * Non-joining characters get `'isol'` — a harmless default, since their glyph is
 * never in the positional maps.
 *
 * @param cps The run's code points, in logical order.
 * @returns The per-code-point form, parallel to `cps`.
 */
export function assignArabicForms(cps: ReadonlyArray<number>): Array<ArabicForm> {
  const types = cps.map(arabicJoiningType);
  const forms: Array<ArabicForm> = new Array(cps.length).fill('isol');

  // Nearest non-transparent neighbour on each side.
  const prevNonT: Array<number> = new Array(cps.length).fill(-1);
  const nextNonT: Array<number> = new Array(cps.length).fill(-1);
  let last = -1;
  for (let i = 0; i < cps.length; i++) {
    prevNonT[i] = last;
    if (types[i] !== 'T') last = i;
  }
  let nxt = -1;
  for (let i = cps.length - 1; i >= 0; i--) {
    nextNonT[i] = nxt;
    if (types[i] !== 'T') nxt = i;
  }

  for (let i = 0; i < cps.length; i++) {
    const t = types[i]!;
    if (t === 'U' || t === 'T') continue; // not shaped
    const p = prevNonT[i]!;
    const n = nextNonT[i]!;
    const joinsPrev = canJoinRight(t) && p >= 0 && canJoinLeft(types[p]!);
    const joinsNext = canJoinLeft(t) && n >= 0 && canJoinRight(types[n]!);
    forms[i] = joinsPrev && joinsNext ? 'medi' : joinsPrev ? 'fina' : joinsNext ? 'init' : 'isol';
  }
  return forms;
}

// The Arabic Presentation Forms, A (U+FB50–FDFF) and B (U+FE70–FEFF): a
// letter's isolated, final, initial and medial shapes, each given a code point
// of its own, and the lam-alef ligatures. A face that sets its joined forms by
// substitutions Ream does not read still maps these in its `cmap` — Noto Sans
// Arabic builds them from a skeleton and its dots by multiple and contextual
// substitutions (GSUB types 2, 5 and 6), and its `cmap` reaches 140 of the 141
// of Forms-B — so the shaper falls back to them where the face's own GSUB
// gives a letter no form. Generated from the decompositions of UnicodeData
// 17.0 (`<isolated>`, `<final>`, `<initial>`, `<medial>` of one letter, by
// `.git/wip-wsym/gen-presforms.py`); where both blocks give a form, Forms-B's.
// Per letter: isolated, final, initial, medial; 0 where it has none.
const PRESENTATION_ROWS: ReadonlyArray<readonly [number, number, number, number, number]> = [
  [0x0621, 0xfe80, 0, 0, 0],
  [0x0622, 0xfe81, 0xfe82, 0, 0],
  [0x0623, 0xfe83, 0xfe84, 0, 0],
  [0x0624, 0xfe85, 0xfe86, 0, 0],
  [0x0625, 0xfe87, 0xfe88, 0, 0],
  [0x0626, 0xfe89, 0xfe8a, 0xfe8b, 0xfe8c],
  [0x0627, 0xfe8d, 0xfe8e, 0, 0],
  [0x0628, 0xfe8f, 0xfe90, 0xfe91, 0xfe92],
  [0x0629, 0xfe93, 0xfe94, 0, 0],
  [0x062a, 0xfe95, 0xfe96, 0xfe97, 0xfe98],
  [0x062b, 0xfe99, 0xfe9a, 0xfe9b, 0xfe9c],
  [0x062c, 0xfe9d, 0xfe9e, 0xfe9f, 0xfea0],
  [0x062d, 0xfea1, 0xfea2, 0xfea3, 0xfea4],
  [0x062e, 0xfea5, 0xfea6, 0xfea7, 0xfea8],
  [0x062f, 0xfea9, 0xfeaa, 0, 0],
  [0x0630, 0xfeab, 0xfeac, 0, 0],
  [0x0631, 0xfead, 0xfeae, 0, 0],
  [0x0632, 0xfeaf, 0xfeb0, 0, 0],
  [0x0633, 0xfeb1, 0xfeb2, 0xfeb3, 0xfeb4],
  [0x0634, 0xfeb5, 0xfeb6, 0xfeb7, 0xfeb8],
  [0x0635, 0xfeb9, 0xfeba, 0xfebb, 0xfebc],
  [0x0636, 0xfebd, 0xfebe, 0xfebf, 0xfec0],
  [0x0637, 0xfec1, 0xfec2, 0xfec3, 0xfec4],
  [0x0638, 0xfec5, 0xfec6, 0xfec7, 0xfec8],
  [0x0639, 0xfec9, 0xfeca, 0xfecb, 0xfecc],
  [0x063a, 0xfecd, 0xfece, 0xfecf, 0xfed0],
  [0x0641, 0xfed1, 0xfed2, 0xfed3, 0xfed4],
  [0x0642, 0xfed5, 0xfed6, 0xfed7, 0xfed8],
  [0x0643, 0xfed9, 0xfeda, 0xfedb, 0xfedc],
  [0x0644, 0xfedd, 0xfede, 0xfedf, 0xfee0],
  [0x0645, 0xfee1, 0xfee2, 0xfee3, 0xfee4],
  [0x0646, 0xfee5, 0xfee6, 0xfee7, 0xfee8],
  [0x0647, 0xfee9, 0xfeea, 0xfeeb, 0xfeec],
  [0x0648, 0xfeed, 0xfeee, 0, 0],
  [0x0649, 0xfeef, 0xfef0, 0xfbe8, 0xfbe9],
  [0x064a, 0xfef1, 0xfef2, 0xfef3, 0xfef4],
  [0x0671, 0xfb50, 0xfb51, 0, 0],
  [0x0677, 0xfbdd, 0, 0, 0],
  [0x0679, 0xfb66, 0xfb67, 0xfb68, 0xfb69],
  [0x067a, 0xfb5e, 0xfb5f, 0xfb60, 0xfb61],
  [0x067b, 0xfb52, 0xfb53, 0xfb54, 0xfb55],
  [0x067e, 0xfb56, 0xfb57, 0xfb58, 0xfb59],
  [0x067f, 0xfb62, 0xfb63, 0xfb64, 0xfb65],
  [0x0680, 0xfb5a, 0xfb5b, 0xfb5c, 0xfb5d],
  [0x0683, 0xfb76, 0xfb77, 0xfb78, 0xfb79],
  [0x0684, 0xfb72, 0xfb73, 0xfb74, 0xfb75],
  [0x0686, 0xfb7a, 0xfb7b, 0xfb7c, 0xfb7d],
  [0x0687, 0xfb7e, 0xfb7f, 0xfb80, 0xfb81],
  [0x0688, 0xfb88, 0xfb89, 0, 0],
  [0x068c, 0xfb84, 0xfb85, 0, 0],
  [0x068d, 0xfb82, 0xfb83, 0, 0],
  [0x068e, 0xfb86, 0xfb87, 0, 0],
  [0x0691, 0xfb8c, 0xfb8d, 0, 0],
  [0x0698, 0xfb8a, 0xfb8b, 0, 0],
  [0x06a4, 0xfb6a, 0xfb6b, 0xfb6c, 0xfb6d],
  [0x06a6, 0xfb6e, 0xfb6f, 0xfb70, 0xfb71],
  [0x06a9, 0xfb8e, 0xfb8f, 0xfb90, 0xfb91],
  [0x06ad, 0xfbd3, 0xfbd4, 0xfbd5, 0xfbd6],
  [0x06af, 0xfb92, 0xfb93, 0xfb94, 0xfb95],
  [0x06b1, 0xfb9a, 0xfb9b, 0xfb9c, 0xfb9d],
  [0x06b3, 0xfb96, 0xfb97, 0xfb98, 0xfb99],
  [0x06ba, 0xfb9e, 0xfb9f, 0, 0],
  [0x06bb, 0xfba0, 0xfba1, 0xfba2, 0xfba3],
  [0x06be, 0xfbaa, 0xfbab, 0xfbac, 0xfbad],
  [0x06c0, 0xfba4, 0xfba5, 0, 0],
  [0x06c1, 0xfba6, 0xfba7, 0xfba8, 0xfba9],
  [0x06c5, 0xfbe0, 0xfbe1, 0, 0],
  [0x06c6, 0xfbd9, 0xfbda, 0, 0],
  [0x06c7, 0xfbd7, 0xfbd8, 0, 0],
  [0x06c8, 0xfbdb, 0xfbdc, 0, 0],
  [0x06c9, 0xfbe2, 0xfbe3, 0, 0],
  [0x06cb, 0xfbde, 0xfbdf, 0, 0],
  [0x06cc, 0xfbfc, 0xfbfd, 0xfbfe, 0xfbff],
  [0x06d0, 0xfbe4, 0xfbe5, 0xfbe6, 0xfbe7],
  [0x06d2, 0xfbae, 0xfbaf, 0, 0],
  [0x06d3, 0xfbb0, 0xfbb1, 0, 0],
];
const PRESENTATION_FORMS: ReadonlyMap<number, readonly [number, number, number, number]> = new Map(
  PRESENTATION_ROWS.map(([cp, isol, fina, init, medi]) => [cp, [isol, fina, init, medi] as const]),
);

// The lam-alef ligatures, by the alef: isolated (the lam joins nothing before
// it) and final (it does).
const LAM_ALEF_ROWS: ReadonlyArray<readonly [number, number, number]> = [
  [0x0622, 0xfef5, 0xfef6],
  [0x0623, 0xfef7, 0xfef8],
  [0x0625, 0xfef9, 0xfefa],
  [0x0627, 0xfefb, 0xfefc],
];
const LAM_ALEF: ReadonlyMap<number, readonly [number, number]> = new Map(
  LAM_ALEF_ROWS.map(([alef, isol, fina]) => [alef, [isol, fina] as const]),
);

const FORM_INDEX: Readonly<Record<ArabicForm, 0 | 1 | 2 | 3>> = {
  isol: 0,
  fina: 1,
  init: 2,
  medi: 3,
};

/**
 * The presentation form of a letter in one of its joined shapes.
 *
 * @param cp   The letter.
 * @param form The shape it takes where it stands.
 * @returns The presentation form's code point, or `undefined` where Unicode gives none.
 */
export function presentationForm(cp: number, form: ArabicForm): number | undefined {
  const forms = PRESENTATION_FORMS.get(cp);
  const out = forms?.[FORM_INDEX[form]];
  return out === undefined || out === 0 ? undefined : out;
}

/**
 * The ligature a lam makes with the alef after it.
 *
 * @param alef   The alef: U+0622, U+0623, U+0625 or U+0627.
 * @param joined Whether the lam joins the letter before it.
 * @returns The ligature's code point, or `undefined` when `alef` is not one.
 */
export function lamAlefLigature(alef: number, joined: boolean): number | undefined {
  return LAM_ALEF.get(alef)?.[joined ? 1 : 0];
}

/**
 * The letters a presentation form stands for: ت for U+FE97, لا for U+FEFB.
 * What a reader copies out of a page drawn with them.
 *
 * @param cp The code point.
 * @returns The letters, or `undefined` when `cp` is not a letter's or a lam-alef's form.
 */
export function presentationLetters(cp: number): string | undefined {
  if (!((cp >= 0xfb50 && cp <= 0xfdff) || (cp >= 0xfe70 && cp <= 0xfefc))) return undefined;
  const letters = String.fromCodePoint(cp).normalize('NFKC');
  // A mark's isolated form decomposes to a space and the mark; a word ligature
  // (ﷲ) to its letters, which a reader copies as well.
  return letters === String.fromCodePoint(cp) || /\s/u.test(letters) ? undefined : letters;
}

/** Whether any of `cps` is a letter that joins: the text the forms are for. */
export function hasJoiningLetter(cps: ReadonlyArray<number>): boolean {
  for (const cp of cps) {
    if (cp < 0x0620 || cp > 0x06ff) continue;
    const t = arabicJoiningType(cp);
    if (t === 'D' || t === 'R') return true;
  }
  return false;
}
