// Where each glyph of a line stands on the page, and its outline: one owner for the
// SVG writer, which draws the outlines, and for the shadow the letters cast.

import type { FontResource, TextLineItem, TextToken } from '@/layout/page-doc';
import type { PathSegment, VectorShape } from '@/core/vector';
import type { OutlineSource } from '@/pdf-reader/glyf-outline';
import { reverseByCodePoint } from '@/core/bidi';
import { warpDrop, warpGlyphRun, warpLetters } from '@/core/drawingml/text-warp';
import { formatControlGlyphs } from '@/core/font';
import { italicShear } from '@/layout/line-paint';
import { tokenStretch } from '@/layout/page-doc';
import { cffOutlineSource, openTypeCff } from '@/pdf-reader/cff-outline';
import { outlineSource } from '@/pdf-reader/glyf-outline';

type Matrix = VectorShape['transform'];

/** A glyph in the frame of its {@link GlyphGroup}. */
export interface PlacedGlyph {
  readonly gid: number;
  /** Where it stands, in ems, y up. */
  readonly x: number;
  readonly y: number;
  /** Its place among the glyphs of the text shaped together with it. */
  readonly index: number;
}

/** Glyphs that one matrix sets on the page. */
export interface GlyphGroup {
  /** From a one-unit em, y up, to the page, y down. */
  readonly matrix: Matrix;
  readonly glyphs: ReadonlyArray<PlacedGlyph>;
}

// By the font's bytes: a face drawn from another's program (Word's own bold of
// it, its boxes, a squeeze of it) draws the same outlines.
const sources = new WeakMap<Uint8Array, { readonly outlines: OutlineSource | undefined }>();

function sourceOf({ parsed }: FontResource): OutlineSource | undefined {
  let source = sources.get(parsed.raw);
  if (!source) {
    const cff = parsed.tables.has('CFF ') ? openTypeCff(parsed.raw) : undefined;
    source = { outlines: cff ? cffOutlineSource(cff) : outlineSource(parsed.raw) };
    sources.set(parsed.raw, source);
  }
  return source.outlines;
}

/** Whether a face carries outlines this reads. */
export const hasOutlines = (font: FontResource): boolean => sourceOf(font) !== undefined;

/**
 * The outline of a glyph in a one-unit em, y up.
 *
 * @param font The face.
 * @param gid  The glyph.
 * @returns Its path, empty where it has no ink.
 */
export function glyphOutline(font: FontResource, gid: number): ReadonlyArray<PathSegment> {
  // A glyph the face keeps only to show a format control (a ZWNJ's bar, a
  // ZWJ's crossed one) draws nothing, as the PDF's subset leaves it.
  if (formatControlGlyphs(font.parsed).has(gid)) return [];
  const path = sourceOf(font)?.path(gid) ?? [];
  // One a face draws off its program's place, in the middle of a cell.
  const shift = (font.parsed.glyphShifts?.get(gid) ?? 0) / font.parsed.unitsPerEm;
  return shift === 0 ? path : path.map((seg) => placedSegment(seg, [1, 0, 0, 1, shift, 0]));
}

/** A path segment where a matrix takes it. */
export function placedSegment(seg: PathSegment, [a, b, c, d, e, f]: Matrix): PathSegment {
  if (seg.op === 'close') return seg;
  const at = (x: number, y: number) => ({ x: a * x + c * y + e, y: b * x + d * y + f });
  if (seg.op !== 'cubic') return { ...seg, ...at(seg.x, seg.y) };
  const [one, two] = [at(seg.x1, seg.y1), at(seg.x2, seg.y2)];
  return { ...seg, ...at(seg.x, seg.y), x1: one.x, y1: one.y, x2: two.x, y2: two.y };
}

/** A token's text in the order its glyphs stand on the page. */
export const shownText = (tok: TextToken): string =>
  tok.bidiLevel % 2 === 1 ? reverseByCodePoint(tok.text) : tok.text;

/**
 * The glyphs of a token set along its baseline: the shaped glyphs of its text
 * (reversed for a right-to-left run, as the PDF shows it), each at the advance
 * the shaper gave it plus the run's letter spacing.
 *
 * @param tok      The token.
 * @param x        Where it begins on the page.
 * @param baseline Its line's baseline, down from the page's top.
 */
export function flatGlyphs(tok: TextToken, x: number, baseline: number): GlyphGroup {
  const size = tok.fontSizePt;
  // §9.3.3's horizontal scaling: a condensed face drawn from a regular one, and
  // a run the document sets narrower than its face (§17.3.2.43).
  const scale = tokenStretch(tok);
  const { measure, parsed } = tok.font;
  const text = shownText(tok);
  // A right-to-left word is shaped as written and drawn from its end, as the
  // PDF draws it (see `showTextRtl`).
  const run =
    tok.bidiLevel % 2 === 1 && !measure.clustered(text)
      ? measure.glyphRunRtl(tok.text, size)
      : measure.glyphRun(text, size);
  const upem = parsed.unitsPerEm;
  const spacingEm = (tok.resolvedRun.letterSpacingPt ?? 0) / (size * scale);
  let pen = 0;
  const glyphs = run.gids.map((gid, index): PlacedGlyph => {
    // A mark the shaper set by its anchor stands off the pen, and off the
    // baseline (the em is y-up inside the group).
    const at = pen + (run.xOffsets?.[index] ?? 0) / upem;
    // Spacing goes after each cluster of the scripts of India, not each glyph.
    const spaced = run.clusterEnds ? run.clusterEnds[index] === true : true;
    pen += (run.advances[index] ?? 0) / upem + (spaced ? spacingEm : 0);
    return { gid, x: at, y: (run.yOffsets?.[index] ?? 0) / upem, index };
  });
  // The PDF's text matrix in the page's y-down frame: the em scaled to the
  // size (and condensed), y flipped, leaned for a faked italic, set on the
  // baseline lifted by the run's rise.
  const slant = italicShear(tok.synthetic);
  return {
    matrix: [size * scale, 0, slant * size, -size, x, baseline - (tok.risePt ?? 0)],
    glyphs,
  };
}

/**
 * §20.1.9.10 — the glyphs of a token of WordArt, each letter at its own point on
 * the warp's curve with its own matrix. They are rescaled to the width the token
 * was measured at, as the PDF does, so the block still ends where the layout said.
 *
 * @param tok    The token.
 * @param item   The warped line it is in.
 * @param cursor Where it begins along it.
 */
export function warpedGlyphs(
  tok: TextToken,
  item: TextLineItem,
  cursor: number,
): ReadonlyArray<GlyphGroup> {
  const warp = item.warp!;
  const { measure, parsed } = tok.font;
  const size = tok.fontSizePt;
  const upem = parsed.unitsPerEm;
  const baseline = item.baselineY + warpDrop(warp, parsed, size);
  // The warp's matrix maps the glyph's text space (y up) into the page's
  // top-left frame; the em is the size.
  const ofEm = ([a, b, c, d, e, f]: Matrix): Matrix => [
    a * size,
    b * size,
    c * size,
    d * size,
    e,
    f,
  ];
  // The scripts of India go onto the curve as the shaper set them, glyph by
  // glyph in its order, a mark lifted off the baseline in its own matrix.
  if (measure.clustered(tok.text)) {
    const run = measure.glyphRun(tok.text);
    return warpGlyphRun(warp, run, cursor, tok.widthPt, size / upem, baseline).map(
      ({ gid, index, matrix }) => ({ matrix: ofEm(matrix), glyphs: [{ gid, x: 0, y: 0, index }] }),
    );
  }
  const chars = [...tok.text];
  const raw = chars.map((c) => measure.textWidthPt(c, size));
  const stretch = tokenStretch(tok);
  const places = warpLetters(warp, raw, stretch, cursor, tok.widthPt, baseline);
  return chars.flatMap((char, i) => {
    const m = places[i];
    if (!m) return [];
    const run = measure.glyphRun(char);
    let pen = 0;
    const glyphs = run.gids.map((gid, index): PlacedGlyph => {
      const at = pen;
      pen += (run.advances[index] ?? 0) / upem;
      return { gid, x: at, y: 0, index };
    });
    const [a, b, c, d, e, f] = m;
    return [{ matrix: ofEm([a * stretch, b * stretch, c, d, e, f]), glyphs }];
  });
}
