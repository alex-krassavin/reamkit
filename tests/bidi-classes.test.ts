// Every code point's bidi class and mirror, from the Unicode Character
// Database (`src/core/bidi/bidi-table.ts`, generated from ICU 79.1, Unicode
// 18.0). The table had only Latin, Hebrew and Arabic and their punctuation,
// and every other code point was a strong left-to-right letter: in a Hebrew
// paragraph "≤ט≥ ⊂י" ran left to right inside it, where Word for Mac sets the
// signs right to left between the letters (our probe l4a, case c, 20.12).
import { describe, expect, it } from 'vitest';

import { analyzeString, bidiClass } from '@/core/bidi';
import { mirroredCharacter } from '@/core/bidi/char-types';

const cp = (ch: string): number => ch.codePointAt(0)!;

describe('bidiClass', () => {
  it('is Unicode’s for the symbols, the spaces and the marks it once took for letters', () => {
    // Mathematical operators, arrows, geometric shapes and dingbats are neutral.
    for (const ch of ['≤', '≥', '⊂', '∈', '∑', '→', '●', '✓', '⟨'])
      expect(bidiClass(cp(ch))).toBe('ON');
    // The en quad and the other spaces of General Punctuation are white space.
    expect(bidiClass(0x2000)).toBe('WS');
    expect(bidiClass(0x2003)).toBe('WS');
    // The soft hyphen is a boundary neutral, a combining mark outside the
    // Latin block a non-spacing mark.
    expect(bidiClass(0x00ad)).toBe('BN');
    expect(bidiClass(0x20d0)).toBe('NSM');
    expect(bidiClass(0x0900)).toBe('NSM');
    // The euro sign is a European terminator, as the dollar is.
    expect(bidiClass(cp('€'))).toBe('ET');
    // Samaritan is written right to left; the small high Farsi yeh is a mark.
    expect(bidiClass(0x0800)).toBe('R');
    expect(bidiClass(0x08ca)).toBe('NSM');
    // Outside the BMP: Adlam right to left, its digits too.
    expect(bidiClass(0x1e900)).toBe('R');
  });

  it('gives an unassigned code point its block’s default, and private use L', () => {
    // The Hebrew block's unassigned U+05FF is R, the Arabic Extended-B's
    // unassigned U+088F AL, a noncharacter BN.
    expect(bidiClass(0x05ff)).toBe('R');
    expect(bidiClass(0x088f)).toBe('AL');
    expect(bidiClass(0xfdd0)).toBe('BN');
    expect(bidiClass(0xffff)).toBe('BN');
    // Private use is L in Unicode (Apple's ICU gives U+F8FF a class of its own).
    expect(bidiClass(0xe000)).toBe('L');
    expect(bidiClass(0xf8ff)).toBe('L');
    // Letters stay what they were.
    expect(bidiClass(cp('a'))).toBe('L');
    expect(bidiClass(cp('漢'))).toBe('L');
    expect(bidiClass(cp('א'))).toBe('R');
    expect(bidiClass(cp('ب'))).toBe('AL');
    expect(bidiClass(cp('5'))).toBe('EN');
    expect(bidiClass(0x0663)).toBe('AN');
  });

  it('sets the signs between Hebrew letters right to left', () => {
    const text = 'אב ≤ט≥ ⊂י ∈כ';
    const { levels, codePoints } = analyzeString(text, 'rtl');
    // Every character stands at the paragraph's level, 1: none of them runs
    // left to right inside it.
    expect(codePoints.map((_, i) => levels[i])).toEqual(codePoints.map(() => 1));
  });
});

describe('mirroredCharacter', () => {
  it('is the Bidi_Mirroring_Glyph, both ways', () => {
    const pairs = ['()', '[]', '{}', '<>', '«»', '‹›', '≤≥', '⊂⊃', '∈∋', '（）', '⟨⟩'];
    for (const [a, b] of pairs.map((p) => [...p] as [string, string])) {
      expect(mirroredCharacter(cp(a))).toBe(cp(b));
      expect(mirroredCharacter(cp(b))).toBe(cp(a));
    }
  });

  it('is none for a character with no mirror, mirrored by Unicode or not', () => {
    // ∑ and ∛ are mirrored with no counterpart: their mirror is a glyph.
    for (const ch of ['∑', '∛', 'a', 'א', '"', '-', '/'])
      expect(mirroredCharacter(cp(ch))).toBeUndefined();
  });
});
