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
// Within that quarter Word keeps the word only where squeezing beats breaking
// before it: twice the squeeze each space takes against the stretch each space
// of the shorter line would need (probes qA, qC, qD, ~/Pictures/ream-probe/fn-sq,
// Word for Mac, 2026-12-16: Arial at 8, 11 and 22 pt, 5 to 20 spaces, words of
// 1.8 to 37 pt, each threshold to a twip).
// LibreOffice squeezes by the same quarter in such a document, and weighs the
// stretch 1.7 times less than the squeeze (its pages of the same probes, and of
// lsq1 for tabs, lists and lines of one space; 26.8, 2026-12-25).

import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildDoc } from './fixtures/build-doc';
import { buildDocxFromBody } from './fixtures/build-docx';
import type { LayoutProfile } from '@/layout/styled-layout';
import type { Line } from '@/layout/page-doc';
import type { Item, SqueezedBy } from '@/core/line-breaker';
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

/** Every line of the document (a .docx body, or a .doc), laid out under a profile. */
function lines(
  body: string | Uint8Array,
  mode = 15,
  layoutProfile: LayoutProfile = 'word',
): Array<Line> {
  const flow = Ream.parse(
    typeof body === 'string' ? buildDocxFromBody(body, { settingsXml: settings(mode) }) : body,
  ).flow;
  const laid = layoutStyledDocument(flow.body, {
    registry,
    ...flowRenderOptions(flow),
    layoutProfile,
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
const firstLineWords = (body: string | Uint8Array, mode = 15, profile?: LayoutProfile): number =>
  text(lines(body, mode, profile)[0]!).split(' ').length;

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
    expect(greedyBreakLines(items, 36, { shrink: 'word' })).toHaveLength(1);
    expect(greedyBreakLines(items, 35.9, { shrink: 'word' })).toHaveLength(2);
  });

  it('breaks at the natural width without it', () => {
    expect(greedyBreakLines(items, 37.9)).toHaveLength(2);
    expect(greedyBreakLines(items, 38)).toHaveLength(1);
  });
});

describe('a squeeze weighed against breaking before the word (6b)', () => {
  // Word's Arial at 11 pt: a space, "n" and "i" (569, 1139 and 455 of 2048 units).
  const SP = (569 / 2048) * 11;
  const N = (1139 / 2048) * 11;
  const I = (455 / 2048) * 11;
  const box = (width: number): Item => ({ type: 'box', width });
  const space: Item = {
    type: 'glue',
    width: SP,
    stretch: SP * 0.6,
    shrink: SP * WORD_SPACE_SHRINK,
  };
  const end: ReadonlyArray<Item> = [
    { type: 'glue', width: 0, stretch: 1e6, shrink: 0 },
    { type: 'penalty', width: 0, penalty: -10000, flagged: false },
  ];
  /**
   * `base` words of `filler`, the kept word and (unless it ends the paragraph)
   * a tail, on a line `over` points narrower than the line keeping the word.
   */
  function keeps(
    base: number,
    filler: number,
    kept: number,
    over: number,
    tail = true,
    shrink: SqueezedBy = 'word',
  ): boolean {
    const words = [...Array.from({ length: base }, () => filler), kept, ...(tail ? [2 * N] : [])];
    const items = words.flatMap((w, i) => (i === 0 ? [box(w)] : [space, box(w)]));
    const width = base * filler + kept + base * SP - over;
    const breaks = greedyBreakLines([...items, ...end], width, { shrink });
    // The first line ends at the glue after the kept word, or before it.
    return breaks[0] === 2 * base + 1 || (!tail && breaks.length === 1);
  }

  it('keeps a narrow word only as far as Word does, well inside the quarter (qC)', () => {
    // Eleven spaces may give up 8.40 pt; Word keeps "i" 1.94 pt over and not 1.99,
    // "nn" 5.38 and not 5.43: n·(W + SP)/(3n − 2) with n = 11.
    expect(keeps(11, 4 * N, I, 1.939)).toBe(true);
    expect(keeps(11, 4 * N, I, 1.989)).toBe(false);
    expect(keeps(11, 4 * N, 2 * N, 5.381)).toBe(true);
    expect(keeps(11, 4 * N, 2 * N, 5.431)).toBe(false);
  });

  it('weighs the spaces the line has: five give more room a space, twenty less (qC)', () => {
    expect(keeps(5, 4 * N, 2 * I, 3.022)).toBe(true);
    expect(keeps(5, 4 * N, 2 * I, 3.072)).toBe(false);
    expect(keeps(20, N, 5 * N, 11.565)).toBe(true);
    expect(keeps(20, N, 5 * N, 11.615)).toBe(false);
  });

  it('keeps a wide word up to the quarter, which still bounds it (qA)', () => {
    expect(keeps(11, 4 * N, 6 * N, 8.401)).toBe(true);
    expect(keeps(11, 4 * N, 6 * N, 8.501)).toBe(false);
  });

  it('weighs the paragraph’s last word the same way (qD)', () => {
    expect(keeps(11, 4 * N, 2 * N, 5.381, false)).toBe(true);
    expect(keeps(11, 4 * N, 2 * N, 5.431, false)).toBe(false);
  });

  it('is weighed by LibreOffice in a way of its own', () => {
    const kept = (...line: readonly [number, number, number, number]): boolean =>
      keeps(...line, true, 'libreoffice');
    // It keeps a narrow word longer than Word does, and a wide one less long.
    expect(kept(11, 4 * N, I, 2.06)).toBe(true);
    expect(kept(11, 4 * N, I, 2.14)).toBe(false);
    expect(kept(11, 4 * N, 3 * N, 7.2)).toBe(true);
    expect(kept(11, 4 * N, 3 * N, 7.3)).toBe(false);
    expect(kept(5, 4 * N, 2 * I, 2.93)).toBe(true);
    expect(kept(5, 4 * N, 2 * I, 3.02)).toBe(false);
    expect(kept(11, 4 * N, 6 * N, 8.401)).toBe(true);
    expect(kept(11, 4 * N, 6 * N, 8.501)).toBe(false);
    // The line left without it has no space to stretch.
    expect(kept(1, 4 * N, 4 * N, 0.1)).toBe(false);
    expect(keeps(1, 4 * N, 4 * N, 0.1)).toBe(true);
  });

  it('sets a docx paragraph’s narrow last word down where the squeeze would not beat breaking', () => {
    // K words, then "i": squeezing the K spaces by 1.1 × the limit is still
    // inside their quarter, but past what breaking before "i" would cost.
    const iWidth = measure('i');
    const limit = (K * (iWidth + measure(' '))) / (3 * K - 2);
    const over = 1.1 * limit;
    expect(over).toBeLessThan(WORD_SPACE_SHRINK * K * measure(' '));
    const lineWidth = K * measure(WORD) + iWidth + K * measure(' ') - over;
    const right = Math.round((451.3 - lineWidth) * 20);
    const body =
      `<w:p><w:pPr><w:ind w:right="${right}"/><w:jc w:val="both"/></w:pPr>` +
      `<w:r><w:rPr><w:sz w:val="${SIZE * 2}"/></w:rPr><w:t xml:space="preserve">` +
      `${Array.from({ length: K }, () => WORD).join(' ')} i nnnn nnnn</w:t></w:r></w:p>` +
      `<w:sectPr><w:pgSz w:w="11906" w:h="16838"/>` +
      `<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr>`;
    expect(firstLineWords(body)).toBe(K);
    // …and keeps it at 0.9 × the limit.
    const keptRight = Math.round((451.3 - (lineWidth + over - 0.9 * limit)) * 20);
    expect(firstLineWords(body.replace(`w:right="${right}"`, `w:right="${keptRight}"`))).toBe(
      K + 1,
    );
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

  it('is squeezed under the libreoffice profile too, but for one with a tab in it', () => {
    const kept = (body: string, mode = 15): number => firstLineWords(body, mode, 'libreoffice');
    expect(kept(paragraph('both', spaces * 0.2))).toBe(K);
    expect(kept(paragraph('distribute', spaces * 0.2))).toBe(K);
    expect(kept(paragraph('both', spaces * 0.28))).toBe(K - 1);
    expect(kept(paragraph('both', spaces * 0.2), 14)).toBe(K - 1);
    expect(kept(paragraph('left', spaces * 0.2))).toBe(K - 1);
    // A tab of 36pt before the words, and as much more room for them.
    const right = Math.round((451.3 - 36 - (natural - spaces * 0.2)) * 20);
    const tabbed = paragraph('both', 0)
      .replace(/w:right="-?\d+"\/>/, `w:right="${right}"/>`)
      .replace('<w:r>', '<w:r><w:tab/></w:r><w:r>');
    expect(kept(tabbed)).toBe(K - 1);
    expect(firstLineWords(tabbed)).toBe(K);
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
