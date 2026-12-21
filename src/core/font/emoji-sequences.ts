// Emoji sequences: the emoji written as more than one character.
//
// A flag is two regional indicators (🇰🇿 is K and Z), a skin tone is a modifier
// after its emoji (👍🏽), a keycap is a digit, U+FE0F and U+20E3 (1️⃣), a family
// or a profession is a chain of emoji joined by U+200D (👨‍👩‍👧‍👦, 👩‍💻), a
// subdivision flag is a black flag and tags (England's), and U+FE0F after a
// symbol asks for its emoji (❤️). Each is ONE picture: Word for Mac draws every
// one of our probe emoseq1's as a single glyph of Apple Color Emoji an em wide
// (21.12), and an emoji face forms that glyph from the characters by its own
// `ccmp` ligatures (UTS #51 §2, Unicode Technical Standard #51). Set character
// by character, the flag came out as two letters in boxes, the family as four
// people, and 👍🏽 as Noto Sans Symbols' thumb beside Noto Emoji's swatch of
// brown — two faces for one picture.
//
// This finds the sequences in a text, and shapes text that holds one: each
// sequence one cluster, its variation selectors left out (a shaper skips a
// default-ignorable character when it matches a ligature, which is why Noto
// Emoji's keycap ligature is `1 U+20E3`, with no U+FE0F in it), then the face's
// own substitutions.

import type { IndicRun } from '@/core/font/indic-shaper';
import type { OtlFeature, OtlGlyph } from '@/core/font/opentype-lookups';
import type { ParsedTtf } from '@/core/font/ttf-parser';
import { isCombiningMark } from '@/core/font/mark-shaper';
import { OtlFace, planLookups, position, substitute } from '@/core/font/opentype-lookups';

const ZWJ = 0x200d;
const VS15 = 0xfe0e;
const VS16 = 0xfe0f;
const KEYCAP = 0x20e3;
const CANCEL_TAG = 0xe007f;

const PICTOGRAPHIC = /\p{Extended_Pictographic}/u;
const MODIFIER_BASE = /\p{Emoji_Modifier_Base}/u;
const IGNORABLE = /\p{Default_Ignorable_Code_Point}/u;

const isRegionalIndicator = (cp: number): boolean => cp >= 0x1f1e6 && cp <= 0x1f1ff;
const isModifier = (cp: number): boolean => cp >= 0x1f3fb && cp <= 0x1f3ff;
const isTag = (cp: number): boolean => cp >= 0xe0020 && cp <= 0xe007e;
const isKeycapBase = (cp: number): boolean =>
  (cp >= 0x30 && cp <= 0x39) || cp === 0x23 || cp === 0x2a;
const isPictographic = (cp: number): boolean => PICTOGRAPHIC.test(String.fromCodePoint(cp));

/**
 * Whether a character is one only an emoji sequence holds, or one that may
 * join two emoji into one: what a text must hold before {@link emojiSequences}
 * looks at it.
 */
function mayJoin(cp: number): boolean {
  return (
    cp === ZWJ ||
    cp === VS15 ||
    cp === VS16 ||
    cp === KEYCAP ||
    isRegionalIndicator(cp) ||
    isModifier(cp) ||
    isTag(cp) ||
    cp === CANCEL_TAG
  );
}

/**
 * Where an emoji element that starts at `i` ends: the emoji, then a variation
 * selector or, after an emoji a skin tone may modify, a skin tone, then any
 * tags and the tag that cancels them.
 */
function elementEnd(cps: ReadonlyArray<number>, i: number): number {
  let j = i + 1;
  const next = cps[j];
  if (next === VS15 || next === VS16) j++;
  else if (
    next !== undefined &&
    isModifier(next) &&
    MODIFIER_BASE.test(String.fromCodePoint(cps[i]!))
  )
    j++;
  while (j < cps.length && isTag(cps[j]!)) j++;
  if (cps[j] === CANCEL_TAG) j++;
  return j;
}

/**
 * The emoji sequences of a text, each as the code points it spans: a pair of
 * regional indicators (paired from the first of a row of them), a keycap with
 * its U+FE0F, and an emoji with a variation selector, a skin tone or tags,
 * or with more emoji joined to it by U+200D. An emoji written as one character
 * is not a sequence; neither is a keycap without U+FE0F (`1⃣`), which Word
 * sets as a digit and a combining mark.
 *
 * @param text The text.
 * @returns The sequences in order, as `[start, end)` in code points; empty
 *          where the text holds none.
 */
export function emojiSequences(text: string): Array<readonly [number, number]> {
  const out: Array<readonly [number, number]> = [];
  if (!hasJoiner(text)) return out;
  const cps = Array.from(text, (ch) => ch.codePointAt(0)!);
  for (let i = 0; i < cps.length; ) {
    const cp = cps[i]!;
    if (isRegionalIndicator(cp) && isRegionalIndicator(cps[i + 1] ?? 0)) {
      out.push([i, i + 2]);
      i += 2;
      continue;
    }
    if (isKeycapBase(cp) && cps[i + 1] === VS16 && cps[i + 2] === KEYCAP) {
      out.push([i, i + 3]);
      i += 3;
      continue;
    }
    if (!isPictographic(cp)) {
      i++;
      continue;
    }
    let end = elementEnd(cps, i);
    while (cps[end] === ZWJ && end + 1 < cps.length && isPictographic(cps[end + 1]!)) {
      end = elementEnd(cps, end + 1);
    }
    if (end - i >= 2) out.push([i, end]);
    i = Math.max(end, i + 1);
  }
  return out;
}

/** Whether a text holds a character only an emoji sequence would (see {@link emojiSequences}). */
function hasJoiner(text: string): boolean {
  for (const ch of text) if (mayJoin(ch.codePointAt(0)!)) return true;
  return false;
}

/**
 * Whether a text holds an emoji sequence (see {@link emojiSequences}).
 *
 * @param text The text.
 */
export function hasEmojiSequence(text: string): boolean {
  return emojiSequences(text).length > 0;
}

/**
 * The text cut into what a face is chosen for: each emoji sequence whole, and
 * every other character alone.
 *
 * @param text The text.
 * @returns The pieces in order; joined, they are `text`.
 */
export function emojiUnits(text: string): Array<string> {
  const chars = Array.from(text);
  const sequences = emojiSequences(text);
  if (sequences.length === 0) return chars;
  const out: Array<string> = [];
  let at = 0;
  for (const [start, end] of sequences) {
    for (; at < start; at++) out.push(chars[at]!);
    out.push(chars.slice(start, end).join(''));
    at = end;
  }
  for (; at < chars.length; at++) out.push(chars[at]!);
  return out;
}

/**
 * Whether an emoji sequence asks for the symbol as text: the symbol and U+FE0E,
 * and nothing more. It is drawn in the face that draws the symbol alone.
 *
 * @param sequence The sequence, as {@link emojiUnits} gives it.
 */
export function isTextPresentation(sequence: string): boolean {
  const cps = Array.from(sequence, (ch) => ch.codePointAt(0)!);
  return cps.length === 2 && cps[1] === VS15;
}

/**
 * The characters of an emoji sequence a face must draw for the sequence to be
 * drawn in it part by part: all but the joiners, the variation selectors and
 * the tags, which take no room.
 *
 * @param sequence The sequence.
 */
export function drawnParts(sequence: string): Array<number> {
  return Array.from(sequence, (ch) => ch.codePointAt(0)!).filter(
    (cp) => cp !== ZWJ && cp !== VS15 && cp !== VS16 && !isTag(cp) && cp !== CANCEL_TAG,
  );
}

const feature = (tag: string): OtlFeature => ({ tag, mask: 1 });

/** OpenType GDEF GlyphClassDef — the class a mark glyph is given. */
const MARK_CLASS = 3;

/**
 * Shape text that holds an emoji sequence, in one face: each sequence one
 * cluster with its variation selectors left out, a combining mark one cluster
 * with the character before it, and a default-ignorable character the face
 * has no glyph for left out; then the face's `ccmp`, `liga` and `clig`
 * substitutions, which make a sequence the face draws as one picture (🇰🇿,
 * 👍🏽, 👨‍👩‍👧‍👦, 1️⃣) that one glyph, and its positioning.
 *
 * @param parsed The face.
 * @param text   The text.
 * @param kern   Whether to apply the face's `kern` feature (the layout profile decides).
 * @returns The glyphs, or `undefined` when the text holds no emoji sequence.
 */
export function shapeEmoji(parsed: ParsedTtf, text: string, kern = true): IndicRun | undefined {
  const sequences = emojiSequences(text);
  if (sequences.length === 0) return undefined;
  const face = OtlFace.of(parsed);
  const cps = Array.from(text, (ch) => ch.codePointAt(0)!);
  const sequenceOf: Array<number | undefined> = [];
  for (const [start, end] of sequences) for (let k = start; k < end; k++) sequenceOf[k] = start;
  const buf: Array<OtlGlyph> = [];
  let base = 0;
  cps.forEach((cp, i) => {
    const start = sequenceOf[i];
    const gid = parsed.glyphForCodepoint(cp);
    // Left out: a variation selector inside a sequence, and a default-ignorable
    // character the face has no glyph for. No glyph stands for it: the word's
    // text is read from what was written (its /ActualText), and a thumb drawn
    // apart from the one it was joined to reads 👍, not 👍 and a joiner.
    const unseen =
      (start !== undefined && (cp === VS15 || cp === VS16)) ||
      (cp !== 0x00ad && gid === 0 && IGNORABLE.test(String.fromCodePoint(cp)));
    if (unseen) return;
    const mark = start === undefined && i > 0 && isCombiningMark(cp);
    if (start === undefined && !mark) base = i;
    const cluster = start ?? base;
    const cls = face.glyphClass(gid) || (mark ? MARK_CLASS : 1);
    buf.push({ gid, cluster, mask: 1, cls, syllable: 0, ligId: 0, ligComp: 0, sources: [i] });
  });
  const tags = ['DFLT'];
  substitute(face, planLookups(face.gsub, tags, ['ccmp', 'liga', 'clig'].map(feature)), buf);
  const gpos = planLookups(
    face.gpos,
    tags,
    [...(kern ? ['kern'] : []), 'mark', 'mkmk'].map(feature),
  );
  const pos = position(face, gpos, buf);
  const run: IndicRun = {
    gids: [],
    clusters: [],
    sources: [],
    advances: [],
    xOffsets: [],
    yOffsets: [],
  };
  buf.forEach((g, i) => {
    const p = pos[i]!;
    run.gids.push(g.gid);
    run.clusters.push(g.cluster);
    run.sources.push(g.sources ?? [g.cluster]);
    run.advances.push(g.cls === MARK_CLASS ? 0 : p.xAdvance);
    run.xOffsets.push(p.xOffset);
    run.yOffsets.push(p.yOffset);
  });
  return run;
}

/**
 * Whether a face draws an emoji sequence as one picture: its own substitutions
 * make the whole of it one glyph (a flag, a family, a skin tone on its emoji),
 * or, left without its variation selector, it is one character the face has
 * (❤️).
 *
 * @param parsed   The face.
 * @param sequence The sequence, as {@link emojiUnits} gives it.
 */
export function drawsAsOne(parsed: ParsedTtf, sequence: string): boolean {
  const run = shapeEmoji(parsed, sequence, false);
  return run !== undefined && run.gids.length === 1 && run.gids[0] !== 0;
}
