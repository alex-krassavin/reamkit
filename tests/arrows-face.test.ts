// The arrows (U+2190–21FF) a run's face lacks are drawn, in Word for Mac, in
// Cambria Math, all 112 of which Noto Sans Math stands in for. Ream sent them
// to the two symbol faces, which hold ← to ↙ and the white arrows and no more,
// so ↚ ↦ ⇒ ⇄ and 87 others of the block came out as boxes in an Arial,
// Calibri or Times New Roman run (Word for Mac's PDF of our probe arrows1,
// 16.12). The white arrows the Wingdings bytes are read as (⇦ ⇧ ⇨ ⇩ ⇪ ⇳)
// stay with the second symbol face, which drew them before; ↯ and the white
// arrows no symbol font has a byte of (⇫ to ⇰) are Cambria Math's, as the rest.

import { describe, expect, it } from 'vitest';

import { buildXlsx } from './fixtures/build-xlsx';
import { Ream } from '@/core/converter/ream';
import { scriptForCodepoint, scriptsInFlow } from '@/core/fonts/scripts';

const ch = (cp: number): string => String.fromCodePoint(cp);

describe('an arrow the run cannot draw', () => {
  it('is sent to the math face, but for those the symbol faces draw', () => {
    // ↚ ↦ ↯ ↵ ⇄ ⇐ ⇒ ⇔ ⇫ ⇬ ⇭ ⇮ ⇯ ⇰ ⇵ ⇿
    const math = [0x219a, 0x21a6, 0x21af, 0x21b5, 0x21c4, 0x21d0, 0x21d2, 0x21d4];
    for (const cp of [...math, 0x21eb, 0x21ec, 0x21ed, 0x21ee, 0x21ef, 0x21f0, 0x21f5, 0x21ff])
      expect(scriptForCodepoint(cp), cp.toString(16)).toBe('math');
    // ← ↓ ↖ ↙
    for (const cp of [0x2190, 0x2193, 0x2196, 0x2199])
      expect(scriptForCodepoint(cp), cp.toString(16)).toBe('symbols1');
    // The white arrows of Wingdings and Wingdings 3: ⇦ ⇧ ⇨ ⇩ ⇪ ⇳
    for (const cp of [0x21e6, 0x21e7, 0x21e8, 0x21e9, 0x21ea, 0x21f3])
      expect(scriptForCodepoint(cp), cp.toString(16)).toBe('symbols2');
  });

  it('fetches the math face only for what the Latin faces and symbol faces lack', () => {
    const asked = (text: string): ReadonlySet<string> =>
      scriptsInFlow(Ream.parse(buildXlsx([[text]])).flow).scripts;
    expect(asked(`a ${ch(0x21d2)} b`).has('math')).toBe(true);
    expect(asked(`f: x ${ch(0x21a6)} y`).has('math')).toBe(true);
    // ↨ is in Arimo, Tinos, Cousine and Carlito alike…
    expect(asked(`x ${ch(0x21a8)} y`).has('math')).toBe(false);
    // …and ← → in a symbol face.
    const arrows = asked(`${ch(0x2190)} ${ch(0x2192)}`);
    expect(arrows.has('math')).toBe(false);
    expect(arrows.has('symbols1')).toBe(true);
  });
});
