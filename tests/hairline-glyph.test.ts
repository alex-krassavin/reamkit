/**
 * A glyph that is no drawing: a character a face maps to a hairline with no
 * advance is looked for in the next face, as one it lacks (Carlito's ♩).
 */
import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import type { SubstituteKey } from '@/core/fonts';
import type { TextLineItem, TextToken } from '@/layout/page-doc';
import { Ream } from '@/core/converter/ream';
import { flowRenderOptions } from '@/core/converter/project';
import { FontRegistry, parseTtf } from '@/core/font';
import { buildTrueType } from '@/core/font/ttf-build';
import { layoutStyledDocument } from '@/layout/styled-layout';

/** A box from `x0` to `x1` thousandths of an em, as tall as a letter. */
const box = (x0: number, x1: number) => [
  { op: 'move' as const, x: x0 / 1000, y: -0.15 },
  { op: 'line' as const, x: x1 / 1000, y: -0.15 },
  { op: 'line' as const, x: x1 / 1000, y: 0.7 },
  { op: 'close' as const },
];

/** A face as Carlito has ♩ — a bar 2 units of 1000 wide, with no advance — and a tie ‿ it draws over its neighbours. */
const CARLITO = buildTrueType({
  family: 'Test Carlito',
  bold: false,
  italic: false,
  postScriptName: 'TestCarlito',
  glyphs: [
    { codePoints: [0x20], outline: [], advance: 226 },
    { codePoints: [0x41], outline: box(20, 560), advance: 580 },
    { codePoints: [0x2669], outline: box(-1, 1), advance: 0 },
    { codePoints: [0x203f], outline: box(-370, 370), advance: 0 },
    { codePoints: [0x0301], outline: box(-1, 1), advance: 0 },
    { codePoints: [0x2028], outline: [], advance: 0 },
  ],
  ascent: 750,
  descent: -250,
  fsType: 0,
});

/** A symbol face that draws ♩, 600 units wide. */
const SYMBOLS = buildTrueType({
  family: 'Test Symbols',
  bold: false,
  italic: false,
  postScriptName: 'TestSymbols',
  glyphs: [
    { codePoints: [0x20], outline: [], advance: 260 },
    { codePoints: [0x2669], outline: box(50, 550), advance: 600 },
  ],
  ascent: 900,
  descent: -300,
  fsType: 0,
});

describe('a hairline with no advance', () => {
  it('is not the face’s glyph for a character that takes room of its own', () => {
    const face = parseTtf(CARLITO);
    expect(face.glyphForCodepoint(0x2669)).toBe(0);
    // A glyph drawn over its neighbours, a mark, a separator and a letter stay.
    expect(face.glyphForCodepoint(0x203f)).not.toBe(0);
    expect(face.glyphForCodepoint(0x0301)).not.toBe(0);
    expect(face.glyphForCodepoint(0x2028)).not.toBe(0);
    expect(face.glyphForCodepoint(0x41)).not.toBe(0);
  });

  it('sends the character to the next face that draws it', () => {
    const registry = FontRegistry.fromBytes({ regular: CARLITO });
    const registries = new Map<SubstituteKey, FontRegistry>([
      ['carlito', registry],
      ['symbols1', FontRegistry.fromBytes({ regular: SYMBOLS })],
    ]);
    const flow = Ream.parse(
      buildDocxFromBody(
        '<w:p><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:sz w:val="20"/></w:rPr>' +
          '<w:t>A♩A</w:t></w:r></w:p>',
      ),
    ).flow;
    for (const profile of ['ream', 'word'] as const) {
      const line = layoutStyledDocument(flow.body, {
        registry,
        registriesByFamily: registries,
        ...flowRenderOptions(flow),
        layoutProfile: profile,
      }).pages[0]!.commands.find((c): c is TextLineItem => c.type === 'line')!;
      const note = line.line.tokens.find(
        (t): t is TextToken => t.kind === 'text' && t.text === '♩',
      );
      expect(note?.font.parsed).toBe(
        registries.get('symbols1')!.resolveByStyle(false, false).parsed,
      );
      expect(note?.widthPt).toBeCloseTo(6, 5);
    }
  });
});
