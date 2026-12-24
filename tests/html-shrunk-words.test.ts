/**
 * The words of a diagram that nobody has fitted to their boxes: a layout part asks for 65 pt
 * and leaves the shrinking to who draws them (§20.1.10.42 `a:normAutofit`).
 */
import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import { buildPptx } from './fixtures/build-pptx';
import type { BodyElement, ShapeBlock, ShapeTextBody } from '@/core/document-model';
import { pt } from '@/core/ir';
import { EMPTY_STYLE_SHEET, resolveParagraphProperties } from '@/core/style-cascade';
import { Ream } from '@/core/converter/ream';
import { writeHtml } from '@/html/html-writer';

interface Words extends Partial<ShapeTextBody> {
  readonly face?: string;
  readonly bold?: boolean;
  readonly height?: number;
  readonly preset?: string;
  readonly inWord?: boolean;
}

const line = (text: string, face: string, bold: boolean): BodyElement => {
  const properties = { fontSizePt: pt(65), fontFamily: { ascii: face, hAnsi: face }, bold };
  const base = resolveParagraphProperties({}, EMPTY_STYLE_SHEET);
  const own = { ...base, spacingAfter: pt(0), runProperties: properties };
  return { kind: 'paragraph', paragraph: { properties: own, runs: [{ text, properties }] } };
};

/** A box 100 pt wide with these lines. */
function boxOf(lines: ReadonlyArray<string>, words: Words = {}): ShapeBlock {
  const { face = 'Arial', bold = false, height = 60, preset = 'rect', inWord: _, ...text } = words;
  return {
    geometry: { kind: 'preset', preset },
    fill: { kind: 'none' },
    width: pt(100),
    height: pt(height),
    paragraphProperties: {},
    text: {
      content: lines.map((each) => line(each, face, bold)),
      shrinkToFit: true,
      insetFromEdge: true,
      ...text,
    },
  };
}

/** The size in points of its lines, on a slide or in a Word document. */
function sizeOf(lines: ReadonlyArray<string>, words: Words = {}): number {
  const { flow } = Ream.parse(words.inWord ? buildDocxFromBody('<w:p/>') : buildPptx(['']));
  const box: BodyElement = { kind: 'shape', shape: boxOf(lines, words) };
  const html = new TextDecoder().decode(writeHtml({ ...flow, body: [box] }).bytes);
  const figure = html.slice(html.indexOf('<figure'), html.indexOf('</figure>'));
  const sizes = new Set([...figure.matchAll(/font-size:([\d.]+)pt/gu)].map((m) => Number(m[1])));
  expect(sizes.size).toBe(1);
  return [...sizes][0]!;
}

describe('words that nobody has fitted to their box in HTML', () => {
  it('are as large as the longest fits its width, by its face', () => {
    // "center" is 2.779 ems wide in Helvetica, and the box is 100 less 14.4 pt across.
    expect(sizeOf(['center'])).toBeCloseTo(85.6 / (2.779 * 1.02), 0);
    expect(sizeOf(['center'], { face: 'Calibri' })).toBeCloseTo(85.6 / (2.779 * 0.99), 0);
    expect(sizeOf(['center'], { face: 'Unheard Of' })).toBeCloseTo(85.6 / 2.779, 0);
    const insets = { insetLeft: pt(20), insetRight: pt(30) };
    expect(sizeOf(['center'], insets)).toBeCloseTo(50 / (2.779 * 1.02), 0);
    // …3.001 in its bold, which Calibri's is narrower than by more.
    const bold = { face: 'Calibri', bold: true };
    expect(sizeOf(['center'], bold)).toBeCloseTo(85.6 / (3.001 * 0.92), 0);
  });

  it('are as large as their lines fit its height, a slide’s or Word’s', () => {
    expect(sizeOf(['a', 'b', 'c'])).toBeCloseTo(52.8 / 3 / 1.2, 0);
    const insets = { insetTop: pt(0), insetBottom: pt(10) };
    expect(sizeOf(['a', 'b', 'c'], insets)).toBeCloseTo(50 / 3 / 1.2, 0);
    // Eight lines of Arial in Word, 1.1494 of their size each.
    const eight = [...'abcdefgh'];
    expect(sizeOf(eight, { height: 300, inWord: true })).toBeCloseTo(292.8 / 8 / 1.1494, 0);
    expect(sizeOf(eight, { height: 300 })).toBeCloseTo(292.8 / 8 / 1.2, 0);
  });

  it('are fitted to the rectangle a shape has for its text (§20.1.9.22)', () => {
    // An ellipse's is as wide as its box by the root of a half.
    const across = 100 * Math.SQRT1_2 - 14.4;
    const inEllipse = { preset: 'ellipse', insetFromEdge: false };
    expect(sizeOf(['center'], inEllipse)).toBeCloseTo(across / (2.779 * 1.02), 0);
  });

  it('are as small as those of the boxes that share their size', () => {
    const [long, short] = [sizeOf(['center']), sizeOf(['a'])];
    expect(short).toBeGreaterThan(long + 5);
    expect(sizeOf(['a'], { sizedWith: [boxOf(['center'])] })).toBeCloseTo(long, 6);
    expect(sizeOf(['center'], { sizedWith: [boxOf(['a'])] })).toBeCloseTo(long, 6);
  });

  it('keep the size they state where it fits, or where somebody has fitted them', () => {
    expect(sizeOf(['a'], { height: 90 })).toBe(65);
    expect(sizeOf(['center'], { shrinkToFit: 'in stand-in' })).toBe(65);
    expect(sizeOf(['center'], { shrinkToFit: false })).toBe(65);
  });
});
