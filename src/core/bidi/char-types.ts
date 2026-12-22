// Unicode UAX #9 — Bidirectional character types, and the mirrored glyphs of
// rule L4: every code point's, from the Unicode Character Database (see
// `bidi-table.ts`).
//
// The table had once only the ranges of Latin, Hebrew and Arabic and their
// punctuation, every other code point L: the mathematical operators, arrows,
// box drawing and other symbols (U+2100..U+2BFF, neutral to Unicode) were
// strong left-to-right letters, and "≤ט≥" in a Hebrew paragraph ran left to
// right inside it, where Word sets it right to left.

import { CLASS_LETTERS, CLASS_RANGES, MIRROR_PAIRS } from '@/core/bidi/bidi-table';

/**
 * Unicode UAX #9 Bidi_Class values, grouped as in the spec: strong (`L`, `R`,
 * `AL`), weak (`EN`/`ES`/`ET`/`AN`/`CS`/`NSM`/`BN`), neutral (`B`/`S`/`WS`/`ON`)
 * and explicit formatting (`LRE`…`PDI`).
 */
export type BidiClass =
  // Strong
  | 'L'
  | 'R'
  | 'AL'
  // Weak
  | 'EN'
  | 'ES'
  | 'ET'
  | 'AN'
  | 'CS'
  | 'NSM'
  | 'BN'
  // Neutral
  | 'B'
  | 'S'
  | 'WS'
  | 'ON'
  // Explicit formatting
  | 'LRE'
  | 'LRO'
  | 'RLE'
  | 'RLO'
  | 'PDF'
  | 'LRI'
  | 'RLI'
  | 'FSI'
  | 'PDI';

/** The ranges of {@link CLASS_RANGES}, decoded on first use: first and last code point, class. */
let ranges: { lo: Uint32Array; hi: Uint32Array; cls: Uint8Array } | undefined;

function decodeRanges(): { lo: Uint32Array; hi: Uint32Array; cls: Uint8Array } {
  const entries = CLASS_RANGES.split(',');
  const out = {
    lo: new Uint32Array(entries.length),
    hi: new Uint32Array(entries.length),
    cls: new Uint8Array(entries.length),
  };
  let next = 0;
  entries.forEach((entry, i) => {
    const at = /[A-Z]/u.exec(entry)!.index;
    const lo = next + parseInt(entry.slice(0, at), 36);
    const hi = lo + parseInt(entry.slice(at + 1), 36);
    out.lo[i] = lo;
    out.hi[i] = hi;
    out.cls[i] = entry.charCodeAt(at) - 65;
    next = hi + 1;
  });
  return out;
}

/** {@link MIRROR_PAIRS}, decoded on first use. */
let mirrors: Map<number, number> | undefined;

function decodeMirrors(): Map<number, number> {
  const out = new Map<number, number>();
  let cp = 0;
  for (const entry of MIRROR_PAIRS.split(',')) {
    const at = entry.search(/[+-]/u);
    cp += parseInt(entry.slice(0, at), 36);
    const off = parseInt(entry.slice(at + 1), 36);
    out.set(cp, entry[at] === '-' ? cp - off : cp + off);
  }
  return out;
}

/**
 * Classify a code point into its UAX #9 {@link BidiClass}, as the Unicode
 * Character Database gives it (DerivedBidiClass.txt): an unassigned code point
 * takes its block's default — R in the Hebrew blocks, AL in the Arabic ones.
 *
 * @param cp The Unicode code point.
 * @returns The character's bidirectional class.
 */
export function bidiClass(cp: number): BidiClass {
  ranges ??= decodeRanges();
  let a = 0;
  let b = ranges.lo.length - 1;
  while (a <= b) {
    const m = (a + b) >> 1;
    if (cp < ranges.lo[m]!) b = m - 1;
    else if (cp > ranges.hi[m]!) a = m + 1;
    else return CLASS_LETTERS[ranges.cls[m]!]!;
  }
  return 'L';
}

/**
 * The character UAX #9 rule L4 draws in place of `cp` where it stands at an
 * odd (right-to-left) level: its Bidi_Mirroring_Glyph (BidiMirroring.txt), so
 * an opening parenthesis set right to left still opens toward the text it
 * encloses. A character Unicode mirrors with no such counterpart (∑, ∛) has
 * none: its mirror image is a glyph of the font's own, not a character.
 *
 * @param cp The Unicode code point.
 * @returns The mirrored character, or `undefined` when it has none.
 */
export function mirroredCharacter(cp: number): number | undefined {
  mirrors ??= decodeMirrors();
  return mirrors.get(cp);
}
