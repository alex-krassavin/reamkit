import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import type { PathSeg } from '@/pdf-reader/content';
import { parseTtf } from '@/core/font/ttf-parser';
import { subsetTtf } from '@/core/font/ttf-subset';
import { outlineSource } from '@/pdf-reader/glyf-outline';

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

// Where a table of a subset starts, read from its directory.
function subsetTable(bytes: Uint8Array, tag: string): number {
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  for (let i = 0; i < view.getUint16(4); i++) {
    const rec = 12 + i * 16;
    if (String.fromCharCode(...bytes.subarray(rec, rec + 4)) === tag)
      return view.getUint32(rec + 8);
  }
  throw new Error(`no ${tag}`);
}

// The x's of a glyph's outline, in a one-unit em.
function xsOf(path: ReadonlyArray<PathSeg> | undefined): Array<number> {
  return (path ?? []).flatMap((seg) =>
    seg.op === 'cubic' ? [seg.x1, seg.x2, seg.x] : seg.op === 'close' ? [] : [seg.x],
  );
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

describe('glyphs a face draws off their place (ParsedTtf.glyphShifts)', () => {
  it('moves a glyph, a composite and a composite whose component moves too', () => {
    const a = ARIMO.glyphForCodepoint(0x61);
    const b = ARIMO.glyphForCodepoint(0x62);
    const e = ARIMO.glyphForCodepoint(0x65);
    const x = ARIMO.glyphForCodepoint(0x78);
    // é: e and the acute, each placed by an offset.
    const eacute = ARIMO.glyphForCodepoint(0xe9);
    const acute = 141;
    const shifts = new Map([
      [a, 1000],
      [b, -40],
      [e, 100],
      [eacute, 300],
    ]);
    const subset = subsetTtf({ ...ARIMO, glyphShifts: shifts }, [a, b, eacute, x]);
    const before = outlineSource(ARIMO.raw)!;
    const after = outlineSource(subset)!;
    for (const [gid, dx] of [
      [a, 1000],
      [b, -40],
      [e, 100],
      [eacute, 300],
      [acute, 0],
      [x, 0],
    ] as const) {
      const moved = xsOf(before.path(gid)).map((v) => v + dx / ARIMO.unitsPerEm);
      const got = xsOf(after.path(gid));
      expect(got.length, String(gid)).toBe(moved.length);
      got.forEach((v, i) => expect(v, `${gid} ${i}`).toBeCloseTo(moved[i]!, 9));
    }
  });

  it('moves their left side bearings and boxes with them', () => {
    const a = ARIMO.glyphForCodepoint(0x61);
    const x = ARIMO.glyphForCodepoint(0x78);
    const subset = subsetTtf({ ...ARIMO, glyphShifts: new Map([[a, 250]]) }, [a, x]);
    const view = new DataView(subset.buffer, subset.byteOffset, subset.byteLength);
    const raw = new DataView(ARIMO.raw.buffer, ARIMO.raw.byteOffset, ARIMO.raw.byteLength);
    const bearing = (v: DataView, hmtx: number, gid: number): number =>
      v.getInt16(hmtx + gid * 4 + 2);
    const hmtx = subsetTable(subset, 'hmtx');
    const own = ARIMO.tables.get('hmtx')!.offset;
    expect(bearing(view, hmtx, a)).toBe(bearing(raw, own, a) + 250);
    expect(bearing(view, hmtx, x)).toBe(bearing(raw, own, x));
    // The glyph's xMin and xMax.
    const glyf = subsetTable(subset, 'glyf');
    const at = glyf + view.getUint32(subsetTable(subset, 'loca') + a * 4);
    const from = ARIMO.tables.get('glyf')!.offset + ARIMO.glyphOffsets[a]!;
    expect(view.getInt16(at + 2)).toBe(raw.getInt16(from + 2) + 250);
    expect(view.getInt16(at + 6)).toBe(raw.getInt16(from + 6) + 250);
  });
});
