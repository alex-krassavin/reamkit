import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { parseTtf } from '@/core/font/ttf-parser';
import { subsetTtf } from '@/core/font/ttf-subset';

// Arimo carries glyphs that SHOW the format controls — ZWNJ, ZWJ, LRM, RLM as a
// bar with a sign on top — for editors that display them. No reader draws one.
const ARIMO = parseTtf(new Uint8Array(readFileSync('tests/fixtures/fonts/Arimo-Regular.ttf')));

// How many bytes of outline a glyph of a parsed font has.
function outlineBytes(font: ReturnType<typeof parseTtf>, gid: number): number {
  return font.glyphOffsets[gid + 1]! - font.glyphOffsets[gid]!;
}

// The same of a subset, which keeps no cmap for a parser to want: its `loca`,
// which the subset always writes in the long format, read from the directory.
function subsetOutlineBytes(bytes: Uint8Array, gid: number): number {
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const numTables = view.getUint16(4);
  for (let i = 0; i < numTables; i++) {
    const rec = 12 + i * 16;
    const tag = String.fromCharCode(...bytes.subarray(rec, rec + 4));
    if (tag !== 'loca') continue;
    const loca = view.getUint32(rec + 8);
    return view.getUint32(loca + (gid + 1) * 4) - view.getUint32(loca + gid * 4);
  }
  throw new Error('no loca');
}

describe('the glyphs a subset keeps (ISO/IEC 14496-22 glyf)', () => {
  it('keeps the format controls without an outline, and the letters beside them', () => {
    const a = ARIMO.glyphForCodepoint(0x61);
    const controls = [0x200c, 0x200d, 0x200e, 0x200f].map((cp) => ARIMO.glyphForCodepoint(cp));
    expect(controls.every((gid) => gid !== 0 && outlineBytes(ARIMO, gid) > 0)).toBe(true);

    const subset = subsetTtf(ARIMO, [a, ...controls]);
    expect(subsetOutlineBytes(subset, a)).toBe(outlineBytes(ARIMO, a));
    expect(controls.map((gid) => subsetOutlineBytes(subset, gid))).toEqual([0, 0, 0, 0]);
  });

  it('keeps the missing glyph without its outline where asked, as Word draws it', () => {
    // Arimo's missing glyph is a box; Word's PDFs leave Arial's blank.
    expect(outlineBytes(ARIMO, 0)).toBeGreaterThan(0);
    const a = ARIMO.glyphForCodepoint(0x61);
    expect(subsetOutlineBytes(subsetTtf(ARIMO, [0, a]), 0)).toBeGreaterThan(0);
    const blank = subsetTtf(ARIMO, [0, a], { blankNotdef: true });
    expect(subsetOutlineBytes(blank, 0)).toBe(0);
    expect(subsetOutlineBytes(blank, a)).toBeGreaterThan(0);
  });
});
