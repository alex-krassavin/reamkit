export { parseTtf } from '@/core/font/ttf-parser';
export type { ParsedTtf, TtfTableInfo } from '@/core/font/ttf-parser';
export { subsetTtf, glyphClosure, formatControlGlyphs, spareGlyph } from '@/core/font/ttf-subset';
export { FontRegistry } from '@/core/font/font-registry';
export type { FontVariant, FontBytesByVariant } from '@/core/font/font-registry';
export { pickVariant } from '@/core/font/font-registry';
export { parseGposKerning, parseGsubLigatures, shapeText } from '@/core/font/opentype-layout';
export type { KerningMap, LigatureMap, ShapedRun } from '@/core/font/opentype-layout';
export { hasSubstitutable, lettersForLigature, substituteLetters } from '@/core/font/ligatures';
export { presentationLetters } from '@/core/font/arabic-joining';
export { createFontMeasure, shapeGlyphs, sharedGlyphCodes } from '@/core/font/measure';
export type { BidiMarkGlyphs, FontMeasure } from '@/core/font/measure';
export { buildTrueType, editableEmbedding, MAX_BUILT_GLYPHS } from '@/core/font/ttf-build';
export type {
  BuiltFace,
  BuiltGlyph,
  BuiltKernPair,
  BuiltLigature,
  GlyphSeg,
} from '@/core/font/ttf-build';
