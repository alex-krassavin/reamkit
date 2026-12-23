/**
 * A word wider than its line on a slide: PowerPoint cuts it after the last
 * character that fits, in a shape as in a table cell (probes i8r, i8s), and
 * never in a diagram, whose text it sets smaller instead.
 */
import { describe, expect, it } from 'vitest';

import { buildPpt } from './fixtures/build-ppt';
import { buildPptx } from './fixtures/build-pptx';
import type { BodyElement, ShapeTextBody } from '@/core/document-model';
import type { FlowDoc } from '@/core/ir/flow';
import type { LayoutProfile } from '@/layout/styled-layout';
import { FontRegistry, buildTrueType } from '@/core/font';
import { Ream } from '@/core/converter/ream';
import { flowRenderOptions } from '@/core/converter/project';
import { layoutStyledDocument } from '@/layout/styled-layout';

/** Every letter 600 of 1000 wide: 6 pt at 10 pt. */
const REGISTRY = FontRegistry.fromBytes({
  regular: buildTrueType({
    family: 'Even',
    bold: false,
    italic: false,
    postScriptName: 'Even',
    glyphs: [
      { codePoints: [0x20], outline: [], advance: 600 },
      {
        codePoints: Array.from({ length: 26 }, (_, i) => 0x61 + i),
        outline: [
          { op: 'move', x: 0.1, y: 0 },
          { op: 'line', x: 0.5, y: 0 },
          { op: 'line', x: 0.5, y: 0.7 },
          { op: 'close' },
        ],
        advance: 600,
      },
    ],
    kerning: [],
    ascent: 800,
    descent: -200,
    fsType: 0,
  }),
});

/** The lines a slide's words stand on, with the size of each. */
function linesOf(
  flow: FlowDoc,
  layoutProfile: LayoutProfile = 'ream',
  embeddedFonts: ReadonlyMap<string, FontRegistry> = new Map(),
) {
  const laid = layoutStyledDocument(flow.body, {
    ...flowRenderOptions(flow),
    registry: REGISTRY,
    embeddedFonts,
    layoutProfile,
  });
  return laid.pages[0]!.commands.flatMap((c) => (c.type === 'line' ? [c.line.tokens] : []))
    .map((tokens) => ({
      text: tokens
        .map((t) => (t.kind === 'text' ? t.text.replace(/\u200b/gu, '') : ''))
        .join('')
        .trim(),
      sizePt: Math.max(0, ...tokens.map((t) => (t.kind === 'text' ? t.fontSizePt : 0))),
    }))
    .filter((l) => l.text !== '');
}

/** A 10 pt text in a box `innerPt` wide inside its insets, in the deck's own font or `face`. */
const deck = (text: string, innerPt: number, face?: string): FlowDoc => {
  const cx = Math.round((innerPt + 14.4) * 12700);
  return Ream.parse(
    buildPptx([
      `<p:sp><p:nvSpPr><p:cNvPr id="4" name="Box"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>` +
        `<p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="${cx}" cy="2540000"/></a:xfrm>` +
        `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr wrap="square"/>` +
        `<a:p><a:r><a:rPr lang="en" sz="1000">${face ? `<a:latin typeface="${face}"/>` : ''}</a:rPr>` +
        `<a:t>${text}</a:t></a:r></a:p></p:txBody></p:sp>`,
    ]),
  ).flow;
};

/** The same with a part of its text body replaced. */
const withText = (flow: FlowDoc, extra: Partial<ShapeTextBody>): FlowDoc => ({
  ...flow,
  body: flow.body.map(
    (el): BodyElement =>
      el.kind === 'shape' && el.shape.text
        ? { ...el, shape: { ...el.shape, text: { ...el.shape.text, ...extra } } }
        : el,
  ),
});

const words = (
  flow: FlowDoc,
  profile?: LayoutProfile,
  own?: ReadonlyMap<string, FontRegistry>,
): Array<string> => linesOf(flow, profile, own).map((l) => l.text);

describe('a word wider than its line on a slide', () => {
  it("cuts a shape's word after the last letter that fits, in every profile", () => {
    for (const profile of ['ream', 'word', 'libreoffice'] as const) {
      expect(words(deck('abcdefghij', 60.1), profile)).toEqual(['abcdefghij']);
      expect(words(deck('abcdefghij', 59.8), profile)).toEqual(['abcdefghi', 'j']);
      expect(words(deck('xy abcdefghij', 59.8), profile)).toEqual(['xy', 'abcdefghi', 'j']);
    }
  });

  it('sets a word a letter a line in a box one letter wide', () => {
    expect(words(deck('press', 8))).toEqual(['p', 'r', 'e', 's', 's']);
  });

  it("cuts an old deck's the same way", () => {
    const old = (w: number): FlowDoc =>
      Ream.parse(
        buildPpt([
          {
            boxes: [
              {
                anchor: { x: 50, y: 50, w, h: 200 },
                text: 'support',
                charRuns: [{ length: 7, sizePt: 10 }],
              },
            ],
          },
        ]),
      ).flow;
    expect(words(old(60))).toEqual(['support']);
    expect(words(old(54))).toEqual(['suppor', 't']);
    expect(words(old(22))).toEqual([...'support']);
  });

  it('sets a text that is to fit its box at a size that leaves its words whole', () => {
    const fitted = linesOf(withText(deck('abcdefghijklmno', 45), { shrinkToFit: true }));
    expect(fitted.map((l) => l.text)).toEqual(['abcdefghijklmno']);
    // 3 pt a letter, which PowerPoint's eighths of a point make of 5.1 pt type.
    expect(fitted[0]!.sizePt).toBeGreaterThan(4.8);
    expect(fitted[0]!.sizePt).toBeLessThan(5.105);
  });

  it("leaves a diagram's word whole that is wider than its box by a hair", () => {
    const node = (innerPt: number): FlowDoc =>
      withText(deck('abcdefghij', innerPt), { insetFromEdge: true });
    expect(words(node(59.8))).toEqual(['abcdefghij']);
    expect(words(node(59.5))).toEqual(['abcdefghi', 'j']);
    // LibreOffice cuts it there as anywhere else.
    expect(words(node(59.8), 'libreoffice')).toEqual(['abcdefghi', 'j']);
  });

  it('leaves a word whole that is a tenth too wide in a stand-in for its font', () => {
    // Arimo's widths are not Segoe UI Light's; they are Arial's, and Arial Narrow's once squeezed.
    expect(words(deck('abcdefghij', 55, 'Segoe UI Light'))).toEqual(['abcdefghij']);
    expect(words(deck('xy abcdefghij', 55, 'Segoe UI Light'))).toEqual(['xy', 'abcdefghij']);
    expect(words(deck('abcdefghij', 54, 'Segoe UI Light'))).toEqual(['abcdefghi', 'j']);
    for (const face of ['Arial', 'Calibri Light']) {
      expect(words(deck('abcdefghij', 55, face))).toEqual(['abcdefghi', 'j']);
    }
    // 4.92 pt a letter, which PowerPoint's eighths of a point make 4.875.
    expect(words(deck('abcdefghij', 48.6, 'Arial Narrow'))).toEqual(['abcdefghi', 'j']);
    // A face of the caller's own is the font itself; LibreOffice cuts by the face it has.
    const own = new Map([['segoe ui light', REGISTRY]]);
    expect(words(deck('abcdefghij', 55, 'Segoe UI Light'), 'ream', own)).toEqual([
      'abcdefghi',
      'j',
    ]);
    expect(words(deck('abcdefghij', 55, 'Segoe UI Light'), 'libreoffice')).toEqual([
      'abcdefghi',
      'j',
    ]);
  });
});
