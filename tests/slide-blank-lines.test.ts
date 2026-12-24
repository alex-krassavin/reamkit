// A line of blanks alone on a slide is as tall as its tallest blank. It was 11 pt type's line,
// whatever the blanks' size: the paragraph's mark was kept for an empty paragraph only.

import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildPpt } from './fixtures/build-ppt';
import { buildPptx } from './fixtures/build-pptx';
import { Ream } from '@/core/converter/ream';
import { flowRenderOptions } from '@/core/converter/project';
import { FontRegistry } from '@/core/font';
import { layoutStyledDocument } from '@/layout/styled-layout';

const EMU = 12700;
const run = (text: string, size: number): string =>
  `<a:r><a:rPr lang="en-US" sz="${size * 100}"/><a:t>${text}</a:t></a:r>`;
const mark = (size: number): string => `<a:endParaRPr lang="en-US" sz="${size * 100}"/>`;
const slide = (middle: string): Uint8Array =>
  buildPptx([
    '<p:sp><p:nvSpPr><p:cNvPr id="3" name="S"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>' +
      `<a:xfrm><a:off x="0" y="0"/><a:ext cx="${300 * EMU}" cy="${300 * EMU}"/></a:xfrm>` +
      '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr/>' +
      `<a:p>${run('Top', 12)}</a:p>${middle}<a:p>${run('End', 12)}</a:p></p:txBody></p:sp>`,
  ]);

/** How far the words "End" stand under "Top", less a line of theirs: what is between them. */
function between(file: Uint8Array): number {
  const { flow } = Ream.parse(file);
  const laid = layoutStyledDocument(flow.body, {
    registry: FontRegistry.fromBytes({
      regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
    }),
    ...flowRenderOptions(flow),
  });
  const at = (word: string): number =>
    laid.pages[0]!.commands.flatMap((c) =>
      c.type === 'line' && c.line.tokens.some((t) => 'text' in t && t.text === word)
        ? [c.baselineY]
        : [],
    )[0]!;
  return at('End') - at('Top') - 12 * 1.2;
}
const paragraph = (inner: string): number => between(slide(`<a:p>${inner}</a:p>`));

describe('a line of blanks alone on a slide', () => {
  it('is as tall as the blanks, whatever the mark says', () => {
    expect(paragraph(run('   ', 32))).toBeCloseTo(32 * 1.2, 6);
    expect(paragraph(run('   ', 32) + mark(12))).toBeCloseTo(32 * 1.2, 6);
    expect(paragraph(run('   ', 12) + mark(32))).toBeCloseTo(12 * 1.2, 6);
    expect(paragraph(run('\t\t', 24))).toBeCloseTo(24 * 1.2, 6);
    expect(paragraph(run('\u00a0', 24))).toBeCloseTo(24 * 1.2, 6);
  });

  it('is as tall as the tallest of them', () => {
    expect(paragraph(run('  ', 18) + run('  ', 32) + run(' ', 12))).toBeCloseTo(32 * 1.2, 6);
  });

  it('is so after a break too, and what is before the break does not count', () => {
    const broken = run('x', 10) + '<a:br><a:rPr lang="en-US" sz="1000"/></a:br>';
    expect(paragraph(broken + run('  ', 28) + mark(12))).toBeCloseTo((10 + 28) * 1.2, 6);
    expect(paragraph(broken + mark(20))).toBeCloseTo((10 + 20) * 1.2, 6);
  });

  it('is as tall as the mark where it holds nothing', () => {
    expect(paragraph(mark(32))).toBeCloseTo(32 * 1.2, 6);
  });

  it('is so in a .ppt', () => {
    const file = buildPpt([
      {
        boxes: [
          {
            anchor: { x: 0, y: 0, w: 300, h: 300 },
            text: 'Top\r   \rEnd',
            charRuns: [
              { length: 4, sizePt: 12 },
              { length: 4, sizePt: 32 },
              { length: 3, sizePt: 12 },
            ],
          },
        ],
      },
    ]);
    expect(between(file)).toBeCloseTo(32 * 1.2, 6);
  });
});
