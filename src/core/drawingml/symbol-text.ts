// The text of a slide or of a sheet that a symbol font draws.
//
// PowerPoint keeps such a character as the font's own code, U+F020 to U+F0FF,
// in a run of ordinary words, and names the font beside the run's others:
// `a:sym` (§21.1.2.3.10) in a .pptx, `symbolFontRef` ([MS-PPT] §2.9.14) in a .ppt.
// A run may also name a symbol font as its own, and then its letters are the
// font's codes too: a Wingdings `ü` is a tick.

import type { Run } from '@/core/document-model/types';
import { isSymbolFace, symbolFontChar } from '@/core/metafile/symbol-fonts';

/**
 * A run with the characters a symbol font draws read as what they show, each
 * stretch of them a run of its own: ρ for U+F072 of Symbol. Left as they
 * were, no font has them and each is an empty box, so "ε8 = 4.0" said "□8 =
 * 4.0". A code whose font is unknown, or has no character we know, stays.
 *
 * @param run        The run, its own face its `fontFamily.ascii`.
 * @param symbolFace The font it names for its symbols, where it names one.
 * @returns The runs that stand for it, `run` itself alone when none is read.
 */
export function withSymbolsRead(run: Run, symbolFace: string | undefined): Array<Run> {
  const own = run.properties.fontFamily?.ascii;
  const ownSymbols = own !== undefined && isSymbolFace(own) ? own : undefined;
  const beside =
    symbolFace !== undefined && isSymbolFace(symbolFace) ? symbolFace.trim() : undefined;
  if (ownSymbols === undefined && beside === undefined) return [run];

  const pieces: Array<{ text: string; written: string; font: string | undefined }> = [];
  for (const char of run.text) {
    const code = char.codePointAt(0) ?? 0;
    const isCode = code >= 0xf020 && code <= 0xf0ff;
    const isByte = (code >= 0x20 && code < 0x7f) || (code >= 0xa0 && code <= 0xff);
    const font = isCode ? (beside ?? ownSymbols) : isByte ? ownSymbols : undefined;
    const read = font === undefined ? char : symbolFontChar(font, code);
    // One character for one, so that a writer can give the font its codes back.
    const known = font !== undefined && read !== '\ufffd' && [...read].length === 1;
    const last = pieces[pieces.length - 1];
    const piece =
      last !== undefined && last.font === (known ? font : undefined)
        ? last
        : { text: '', written: '', font: known ? font : undefined };
    if (piece !== last) pieces.push(piece);
    piece.text += known ? read : char;
    piece.written += char;
  }
  if (pieces.every((p) => p.font === undefined)) return [run];
  return pieces.map(({ text, written, font }) =>
    font === undefined
      ? { ...run, text }
      : { ...run, text, symbolsRead: true as const, writtenAs: written, symbolFont: font },
  );
}

/**
 * A line of a sheet's cell, note or header with what its symbol fonts draw, read
 * ({@link withSymbolsRead}): Excel names a font as the text's own, never one beside
 * it. A field (`&P`) stays, as what it says is not known yet.
 *
 * @param runs The line's runs.
 * @returns The runs that stand for them.
 */
export function withLineSymbolsRead(runs: ReadonlyArray<Run>): Array<Run> {
  return runs.flatMap((run) => (run.field === undefined ? withSymbolsRead(run, undefined) : [run]));
}
