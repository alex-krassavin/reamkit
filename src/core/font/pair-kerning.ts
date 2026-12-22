// A face's pair kerning, asked for pair by pair.
//
// `opentype-layout.ts` reads the pairs of a face into one flat map, and only
// those it finds in a plain PairPos lookup: Carlito keeps all of its own behind
// Extension lookups, as a face with many classes must, and had none. Written
// out glyph by glyph they would be tens of thousands. Here the face's own
// lookups are run on the two glyphs (see `opentype-lookups.ts`), so that the
// first subtable that covers a pair decides it, and the answer is kept.

import type { OtlGlyph, OtlStep } from '@/core/font/opentype-lookups';
import type { ParsedTtf } from '@/core/font/ttf-parser';
import { OtlFace, planLookups, position } from '@/core/font/opentype-lookups';

/** What a face adds to the first glyph's advance before the second, in font units. */
export type PairKerning = (first: number, second: number) => number;

const NONE: PairKerning = () => 0;

const cache = new WeakMap<ParsedTtf, Map<string, PairKerning>>();

/**
 * The script a face's layout is looked up by, for the letters of `text`: the
 * first Cyrillic, Greek or Latin one decides.
 *
 * @param text The text.
 * @returns The OpenType script tag.
 */
export function kerningScript(text: string): string {
  for (const ch of text) {
    const cp = ch.codePointAt(0)!;
    if (cp >= 0x0400 && cp <= 0x052f) return 'cyrl';
    if ((cp >= 0x0370 && cp <= 0x03ff) || (cp >= 0x1f00 && cp <= 0x1fff)) return 'grek';
    if ((cp >= 0x41 && cp <= 0x24f) || (cp >= 0x1e00 && cp <= 0x1eff)) return 'latn';
  }
  return 'latn';
}

/**
 * The pair kerning of a face, by its GPOS `kern` feature.
 *
 * @param parsed The face.
 * @param script The script whose feature is taken (see {@link kerningScript}).
 * @returns The adjustment between two glyphs, 0 for a pair the face leaves be.
 */
export function pairKerning(parsed: ParsedTtf, script: string): PairKerning {
  let byScript = cache.get(parsed);
  if (!byScript) cache.set(parsed, (byScript = new Map()));
  const known = byScript.get(script);
  if (known) return known;
  const face = OtlFace.of(parsed);
  const steps = planLookups(face.gpos, [script], [{ tag: 'kern', mask: 1 }]);
  const kerning = steps.length === 0 ? NONE : askedOf(face, steps);
  byScript.set(script, kerning);
  return kerning;
}

function askedOf(face: OtlFace, steps: ReadonlyArray<OtlStep>): PairKerning {
  const answers = new Map<number, number>();
  const glyph = (gid: number, cluster: number): OtlGlyph => ({
    gid,
    cluster,
    mask: 1,
    cls: face.glyphClass(gid) || 1,
    syllable: 0,
    ligId: 0,
    ligComp: 0,
  });
  return (first, second) => {
    const key = first * 0x10000 + second;
    const had = answers.get(key);
    if (had !== undefined) return had;
    const [placed] = position(face, steps, [glyph(first, 0), glyph(second, 1)]);
    const adjust = (placed?.xAdvance ?? 0) - (face.parsed.advanceWidths[first] ?? 0);
    answers.set(key, adjust);
    return adjust;
  };
}
