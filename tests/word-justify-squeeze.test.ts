// A justified line in a Word 2013+ document takes one more word when
// squeezing its spaces by up to a quarter makes it fit. F17-justified-text.docx
// (PT-1753) sets sixteen justified items Word fills in three lines each, on
// one page; broken at their natural width they took four lines and two pages.
// The quarter is Word's, measured by AppleScript in Word for Mac on probes of
// Times New Roman and Arial at 12 and 24pt (.git/wip-pt1751/word): ten 3pt
// spaces give up 7.50pt and not 7.55. Under compatibilityMode 14, and for a
// left-aligned line, Word squeezes nothing; nor in a Word 97 .doc, which Word
// opens in Compatibility Mode whatever its DOP says: probes saved by Word for
// Mac from a mode-15 .docx (2026-12-16, beside a drop cap, beside a frame and
// alone) keep the word the .docx squeezes in, and break where mode 14 breaks.

import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildDoc } from './fixtures/build-doc';
import { buildDocxFromBody } from './fixtures/build-docx';
import type { Line } from '@/layout/page-doc';
import type { Item } from '@/core/line-breaker';
import { Ream } from '@/core/converter/ream';
import { FontRegistry, createFontMeasure, parseTtf } from '@/core/font';
import { flowRenderOptions } from '@/core/converter/project';
import { greedyBreakLines } from '@/core/line-breaker';
import { computeJustifyExtra } from '@/layout/line-paint';
import { WORD_SPACE_SHRINK, layoutStyledDocument } from '@/layout/styled-layout';

const FONTS = { regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')) };
const registry = FontRegistry.fromBytes(FONTS);
const face = createFontMeasure(parseTtf(FONTS.regular), false);
// The size the paragraph's run states (under 'word', one that states none is 10 pt).
const SIZE = 11;
const measure = (text: string): number => face.textWidthPt(text, SIZE);

const settings = (mode: number): string =>
  `<w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="${mode}"/></w:compat>`;

/** Every line of the document (a .docx body, or a .doc), laid out under the 'word' profile. */
function lines(body: string | Uint8Array, mode = 15): Array<Line> {
  const flow = Ream.parse(
    typeof body === 'string' ? buildDocxFromBody(body, { settingsXml: settings(mode) }) : body,
  ).flow;
  const laid = layoutStyledDocument(flow.body, {
    registry,
    ...flowRenderOptions(flow),
    layoutProfile: 'word',
  });
  return laid.pages.flatMap((page) =>
    page.commands
      .filter((c) => c.type === 'line')
      .map((c) => (c as unknown as { line: Line }).line),
  );
}

const text = (line: Line): string =>
  line.tokens
    .map((t) => (t.kind === 'text' ? t.text : ''))
    .join('')
    .trim();

const K = 11;
const WORD = 'nnnn';
// The first line's K words at their natural width, and what their spaces may give up.
const natural = K * measure(WORD) + (K - 1) * measure(' ');
const spaces = (K - 1) * measure(' ');

/**
 * A paragraph of K words and a tail, whose first line is `short` points narrower
 * than the K words' natural width.
 */
function paragraph(jc: string, short: number): string {
  // The page's text is 451.3pt wide (A4 with 1-inch margins): the right indent takes the rest.
  const right = Math.round((451.3 - (natural - short)) * 20);
  const words = Array.from({ length: K + 12 }, () => WORD).join(' ');
  return (
    `<w:p><w:pPr><w:ind w:right="${right}"/><w:jc w:val="${jc}"/></w:pPr>` +
    `<w:r><w:rPr><w:sz w:val="${SIZE * 2}"/></w:rPr><w:t xml:space="preserve">${words}</w:t></w:r></w:p>` +
    `<w:sectPr><w:pgSz w:w="11906" w:h="16838"/>` +
    `<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr>`
  );
}

/** The same paragraph in a .doc: justified (sprmPJc 3), on the same page. */
function docParagraph(short: number): Uint8Array {
  const right = Math.round((451.3 - (natural - short)) * 20);
  const words = Array.from({ length: K + 12 }, () => WORD).join(' ') + '\r';
  return buildDoc([{ text: words, compressed: true }], {
    formatRuns: [{ length: words.length, sizeHalfPts: SIZE * 2 }],
    paraRuns: [{ length: words.length, jc: 3, indentRightTwips: right }],
    sections: [
      {
        length: words.length,
        pageSizeTwips: { width: 11906, height: 16838 },
        marginsTwips: { left: 1440, right: 1440, top: 1440, bottom: 1440 },
      },
    ],
  });
}

/** How many words the paragraph's first line holds. */
const firstLineWords = (body: string | Uint8Array, mode = 15): number =>
  text(lines(body, mode)[0]!).split(' ').length;

describe('greedy breaking that counts the shrink of its glue', () => {
  const box = (width: number): Item => ({ type: 'box', width });
  const glue = (width: number, shrink: number): Item => ({
    type: 'glue',
    width,
    stretch: 0,
    shrink,
  });
  const end: ReadonlyArray<Item> = [
    { type: 'glue', width: 0, stretch: 1e6, shrink: 0 },
    { type: 'penalty', width: 0, penalty: -10000, flagged: false },
  ];
  // Three 10pt words and two 4pt spaces that may give up 1pt each: 38pt, 36 at the tightest.
  const items = [box(10), glue(4, 1), box(10), glue(4, 1), box(10), ...end];

  it('keeps a word a squeeze makes room for', () => {
    expect(greedyBreakLines(items, 36, { shrink: true })).toHaveLength(1);
    expect(greedyBreakLines(items, 35.9, { shrink: true })).toHaveLength(2);
  });

  it('breaks at the natural width without it', () => {
    expect(greedyBreakLines(items, 37.9)).toHaveLength(2);
    expect(greedyBreakLines(items, 38)).toHaveLength(1);
  });
});

describe("a justified line under the 'word' profile (PT-1753)", () => {
  it('squeezes its spaces by up to a quarter in compatibilityMode 15', () => {
    expect(firstLineWords(paragraph('both', spaces * 0.2), 15)).toBe(K);
    expect(firstLineWords(paragraph('distribute', spaces * 0.2), 15)).toBe(K);
    // A quarter is all: past it, the word goes down, though Ream's 30% would keep it.
    expect(firstLineWords(paragraph('both', spaces * 0.28), 15)).toBe(K - 1);
  });

  it('squeezes nothing in compatibilityMode 14, nor on a left-aligned line', () => {
    expect(firstLineWords(paragraph('both', spaces * 0.2), 14)).toBe(K - 1);
    expect(firstLineWords(paragraph('left', spaces * 0.2), 15)).toBe(K - 1);
  });

  it('squeezes nothing in a Word 97 .doc', () => {
    expect(firstLineWords(docParagraph(spaces * 0.2))).toBe(K - 1);
    // Given its room, the line keeps all K words.
    expect(firstLineWords(docParagraph(-0.5))).toBe(K);
  });

  it('is drawn pulled in to the measure, no further than Word squeezes', () => {
    const short = spaces * 0.2;
    const line = lines(paragraph('both', short), 15)[0]!;
    expect(line.spaceShrink).toBe(WORD_SPACE_SHRINK);
    const extra = computeJustifyExtra(line);
    // The K words end exactly at the measure (the indent rounds `short` to a twip).
    expect(natural + extra * (K - 1)).toBeCloseTo(line.availableWidthPt, 6);
    expect(extra * (K - 1)).toBeCloseTo(-short, 1);
    expect(-extra).toBeLessThanOrEqual(measure(' ') * WORD_SPACE_SHRINK + 1e-9);
  });
});
