import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import { flowRenderOptions } from '@/core/converter/project';
import { Ream } from '@/core/converter/ream';
import { FontRegistry } from '@/core/font';
import { layoutStyledDocument } from '@/layout/styled-layout';

// §17.3.1.24 w:pBdr — where Word for Mac sets a bordered paragraph in the body
// (probes fn-bdr pA–pX, Arial 11). Its rules make a box: the top rule stands
// where the paragraph begins, the text the rule's depth and its w:space below
// it; the bottom rule its w:space under the text, the next paragraph under the
// rule. The side rules stand 1.5 pt and their w:space out from the text,
// between the top and bottom rules, which run out to the side rules' outer
// edges. The band fills the box inside the rules. Paragraphs with the same
// rules and indents make one box, run through the space between them.

const FONTS = {
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
};

const SECT =
  '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>';
const NO_SPACE = '<w:spacing w:before="0" w:after="0"/>';
const t = (text: string): string => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const p = (text: string, pPr = ''): string =>
  `<w:p><w:pPr>${NO_SPACE}${pPr}</w:pPr>${text ? t(text) : ''}</w:p>`;
const SHD = '<w:shd w:val="clear" w:color="auto" w:fill="D9D9D9"/>';
const words = (tag: string, n: number): string =>
  Array.from({ length: n }, (_, i) => `${tag}${String(i + 1)} lorem ipsum dolor`).join(' ');
const side = (name: string, sz: number, space: number, color = '000000'): string =>
  `<w:${name} w:val="single" w:sz="${String(sz)}" w:space="${String(space)}" w:color="${color}"/>`;
/** Every side ruled 3 pt wide, 10 pt off the text: probe pB. */
const BOX =
  '<w:pBdr>' +
  ['top', 'left', 'bottom', 'right'].map((s) => side(s, 24, 10)).join('') +
  '</w:pBdr>';

interface Item {
  readonly type: string;
  readonly x: number;
  readonly y: number;
  readonly width: number;
  readonly height: number;
  readonly side?: string;
  readonly borderSizePt?: number;
  readonly borderColorHex?: string;
  readonly fillColorHex?: string;
  readonly baselineY?: number;
  readonly line?: { readonly tokens: ReadonlyArray<{ kind: string; text?: string }> };
}

function pagesOf(body: string): Array<ReadonlyArray<Item>> {
  const flow = Ream.parse(buildDocxFromBody(body + SECT)).flow;
  const laid = layoutStyledDocument(flow.body, {
    registry: FontRegistry.fromBytes(FONTS),
    ...flowRenderOptions(flow),
  });
  return laid.pages.map((page) => page.commands as unknown as ReadonlyArray<Item>);
}

const itemsOf = (body: string): ReadonlyArray<Item> => pagesOf(body)[0]!;

const textOf = (c: Item): string =>
  (c.line?.tokens ?? []).map((tok) => (tok.kind === 'text' ? tok.text : '')).join('');
const linesOf = (items: ReadonlyArray<Item>): Array<Item> => items.filter((c) => c.type === 'line');
/** The lines of the paragraph whose words are tagged `tag`, in order. */
const paragraphLines = (items: ReadonlyArray<Item>, tag: string): Array<Item> => {
  const lines = linesOf(items);
  const first = lines.findIndex((c) => textOf(c).startsWith(`${tag}1 `));
  const after = lines.findIndex(
    (c, i) => i > first && !/^[a-z]/u.test(textOf(c)) && !textOf(c).startsWith(tag),
  );
  return lines.slice(first, after < 0 ? undefined : after);
};
const bands = (items: ReadonlyArray<Item>): Array<Item> =>
  items.filter((c) => c.type === 'fill' && c.fillColorHex?.toUpperCase() === 'D9D9D9');
const rules = (items: ReadonlyArray<Item>, which: string): Array<Item> =>
  items.filter((c) => c.type === 'border' && c.side === which);

// The page's line: its pitch and where its baseline stands below its top.
const plain = linesOf(itemsOf(p(words('A', 40))));
const LINE = plain[1]!.baselineY! - plain[0]!.baselineY!;
const ASCENT = plain[0]!.baselineY! - 72;
/** The foot of a line, y down. */
const footOf = (line: Item): number => line.baselineY! - ASCENT + LINE;

describe('a bordered paragraph in the body (§17.3.1.24 w:pBdr)', () => {
  it('keeps its rules and their space around its text, the band reaching the rules', () => {
    // pB: the paragraph opens the page.
    const items = itemsOf(p(words('S', 30), BOX + SHD) + p(words('B', 6)));
    const s = paragraphLines(items, 'S');
    const textFoot = footOf(s.at(-1)!);
    // The text starts the top rule's 3 pt and its 10 pt below the top margin…
    expect(s[0]!.baselineY).toBeCloseTo(72 + 13 + ASCENT, 6);
    // …and the next paragraph 10 pt and 3 pt under its last line.
    expect(paragraphLines(items, 'B')[0]!.baselineY).toBeCloseTo(textFoot + 13 + ASCENT, 6);
    // The top and bottom rules run out to the side rules' outer edges: 1.5 pt
    // and 10 pt cut to whole dots of Word's 300 dpi grid, 1.44 and 9.84 (pB:
    // Word's left rule 57.84 to 60.72), and the rule's 3 pt past the text.
    const [top] = rules(items, 'top');
    const [bottom] = rules(items, 'bottom');
    expect(top!.y).toBeCloseTo(72 + 1.5, 6);
    expect(bottom!.y).toBeCloseTo(textFoot + 10 + 1.5, 6);
    for (const rule of [top!, bottom!]) {
      expect(rule.x).toBeCloseTo(72 - 14.28, 6);
      expect(rule.x + rule.width).toBeCloseTo(540 + 14.28, 6);
      expect(rule.borderSizePt).toBe(3);
    }
    // The side rules stand between them, their inner edges 11.28 pt off.
    const [left] = rules(items, 'left');
    const [right] = rules(items, 'right');
    expect(left!.x).toBeCloseTo(72 - 11.28 - 1.5, 6);
    expect(right!.x).toBeCloseTo(540 + 11.28 + 1.5, 6);
    for (const rule of [left!, right!]) {
      expect(rule.y).toBeCloseTo(75, 6);
      expect(rule.y + rule.height).toBeCloseTo(textFoot + 10, 6);
    }
    // The band fills the box inside the rules.
    const [band] = bands(items);
    expect(band!.x).toBeCloseTo(72 - 11.28, 6);
    expect(band!.x + band!.width).toBeCloseTo(540 + 11.28, 6);
    expect(band!.y).toBeCloseTo(75, 6);
    expect(band!.y + band!.height).toBeCloseTo(textFoot + 10, 6);
  });

  it('shades a paragraph no rule frames 1.44 pt past its text, on whole dots', () => {
    // sA: Word for Mac shades from 70.56 to 541.44 between 1-inch margins —
    // 1.5 pt cut to whole dots of its 300 dpi grid. We shaded 1.5 pt past.
    const [band] = bands(itemsOf(p(words('S', 30), SHD)));
    expect(band!.x).toBeCloseTo(70.56, 6);
    expect(band!.x + band!.width).toBeCloseTo(541.44, 6);
  });

  it('shades past a ruled side by 1.5 pt and the RIGHT rule’s space, on both sides', () => {
    // pK: ruled 6 pt off on the left and 12 pt on the right; the band runs
    // 13.44 pt past the text on both (1.5 pt cut to whole dots, 1.44, and
    // 12), under and past the left rule, whose inner edge stands 7.44 off.
    const mixed =
      '<w:pBdr>' +
      side('top', 4, 2, 'FF0000') +
      side('left', 16, 6, '0000FF') +
      side('bottom', 24, 0, '00B050') +
      side('right', 8, 12, '7030A0') +
      '</w:pBdr>';
    const items = itemsOf(p(words('S', 30), mixed + SHD) + p(words('B', 6)));
    const s = paragraphLines(items, 'S');
    expect(s[0]!.baselineY).toBeCloseTo(72 + 0.5 + 2 + ASCENT, 6);
    const [band] = bands(items);
    expect(band!.x).toBeCloseTo(72 - 13.44, 6);
    expect(band!.x + band!.width).toBeCloseTo(540 + 13.44, 6);
    expect(rules(items, 'left')[0]!.x).toBeCloseTo(72 - 7.44 - 1, 6);
    expect(rules(items, 'right')[0]!.x).toBeCloseTo(540 + 13.44 + 0.5, 6);
    // The bottom rule, 0 pt off, stands right under the text.
    expect(rules(items, 'bottom')[0]!.y).toBeCloseTo(footOf(s.at(-1)!) + 1.5, 6);
  });

  it('frames a hanging first line, not a first line indented further', () => {
    // pN, pO.
    const hanging = itemsOf(p(words('S', 30), '<w:ind w:left="720" w:hanging="360"/>' + BOX + SHD));
    expect(bands(hanging)[0]!.x).toBeCloseTo(90 - 11.28, 6);
    const indented = itemsOf(p(words('S', 30), '<w:ind w:firstLine="720"/>' + BOX + SHD));
    expect(bands(indented)[0]!.x).toBeCloseTo(72 - 11.28, 6);
  });

  it('makes one box of paragraphs with the same rules, run through the space between them', () => {
    // pI and pM: the second paragraph 12 pt below the first.
    for (const gap of [0, 12]) {
      const items = itemsOf(
        p(words('S', 12), `<w:spacing w:after="${String(gap * 20)}"/>` + BOX + SHD) +
          p(words('T', 12), BOX + SHD) +
          p(words('B', 6)),
      );
      const s = paragraphLines(items, 'S');
      const tl = paragraphLines(items, 'T');
      // No rule and no room between them: only their own space.
      expect(tl[0]!.baselineY! - footOf(s.at(-1)!)).toBeCloseTo(gap + ASCENT, 6);
      expect(rules(items, 'top')).toHaveLength(1);
      expect(rules(items, 'bottom')).toHaveLength(1);
      expect(rules(items, 'bottom')[0]!.y).toBeCloseTo(footOf(tl.at(-1)!) + 10 + 1.5, 6);
      // The band and the side rules run on through the space: the band from
      // under the top rule to the bottom one, with no gap.
      const shaded = bands(items);
      const shadedFoot = Math.max(...shaded.map((c) => c.y + c.height));
      expect(Math.min(...shaded.map((c) => c.y))).toBeCloseTo(75, 6);
      expect(shadedFoot).toBeCloseTo(footOf(tl.at(-1)!) + 10, 6);
      expect(shaded.reduce((sum, c) => sum + c.height, 0)).toBeCloseTo(shadedFoot - 75, 6);
      const [l1, l2] = rules(items, 'left');
      expect(l2!.y).toBeCloseTo(l1!.y + l1!.height, 6);
      expect(l2!.y + l2!.height).toBeCloseTo(footOf(tl.at(-1)!) + 10, 6);
    }
  });

  it('keeps a box apart from the next one whose rules or indents differ', () => {
    // pR: the second is indented; each has its own rules.
    const items = itemsOf(
      p(words('S', 12), BOX + SHD) + p(words('T', 12), '<w:ind w:left="360"/>' + BOX + SHD),
    );
    const s = paragraphLines(items, 'S');
    const tl = paragraphLines(items, 'T');
    expect(rules(items, 'top')).toHaveLength(2);
    expect(rules(items, 'bottom')).toHaveLength(2);
    expect(tl[0]!.baselineY! - footOf(s.at(-1)!)).toBeCloseTo(13 + 13 + ASCENT, 6);
  });

  it('sets a w:between rule its own space under the one paragraph and over the next', () => {
    // pQ: a red 1 pt rule 4 pt off, between the side rules.
    const between =
      '<w:pBdr>' +
      ['top', 'left', 'bottom', 'right'].map((s) => side(s, 24, 10)).join('') +
      side('between', 8, 4, 'FF0000') +
      '</w:pBdr>';
    const items = itemsOf(
      p(words('S', 12), between + SHD) + p(words('T', 12), between + SHD) + p(words('B', 6)),
    );
    const s = paragraphLines(items, 'S');
    const tl = paragraphLines(items, 'T');
    const red = items.find((c) => c.type === 'border' && c.borderColorHex === 'FF0000')!;
    expect(red.y).toBeCloseTo(footOf(s.at(-1)!) + 4 + 0.5, 6);
    expect(red.x).toBeCloseTo(72 - 11.28, 6);
    expect(red.x + red.width).toBeCloseTo(540 + 11.28, 6);
    expect(tl[0]!.baselineY! - footOf(s.at(-1)!)).toBeCloseTo(4 + 1 + 4 + ASCENT, 6);
    expect(rules(items, 'top').filter((c) => c.borderColorHex !== 'FF0000')).toHaveLength(1);
  });

  it('draws a w:between rule that is the paragraphs’ only rule, between each two of them', () => {
    // btw bA–bD: with no other side, Word still sets the rule its space under
    // each paragraph of the run and over the next, 1.44 pt past the text at
    // each end (bA: 70.56 to 541.44), the band reaching it; none under the last. It was not drawn,
    // and the paragraphs stood on together.
    const between = '<w:pBdr>' + side('between', 12, 4, 'FF0000') + '</w:pBdr>';
    const items = itemsOf(
      p(words('S', 3), between + SHD) +
        p(words('T', 3), between + SHD) +
        p(words('U', 3), between + SHD) +
        p(words('B', 2)),
    );
    const s = paragraphLines(items, 'S');
    const tl = paragraphLines(items, 'T');
    const u = paragraphLines(items, 'U');
    const b = paragraphLines(items, 'B');
    const red = items
      .filter((c) => c.type === 'border' && c.borderColorHex === 'FF0000')
      .sort((x, y) => x.y - y.y);
    expect(red).toHaveLength(2);
    expect(red[0]!.y).toBeCloseTo(footOf(s.at(-1)!) + 4 + 0.75, 6);
    expect(red[1]!.y).toBeCloseTo(footOf(tl.at(-1)!) + 4 + 0.75, 6);
    expect(red[0]!.x).toBeCloseTo(72 - 1.44, 6);
    expect(red[0]!.x + red[0]!.width).toBeCloseTo(540 + 1.44, 6);
    expect(tl[0]!.baselineY! - footOf(s.at(-1)!)).toBeCloseTo(4 + 1.5 + 4 + ASCENT, 6);
    expect(u[0]!.baselineY! - footOf(tl.at(-1)!)).toBeCloseTo(4 + 1.5 + 4 + ASCENT, 6);
    // Nothing under the last: the next paragraph stands on.
    expect(b[0]!.baselineY! - footOf(u.at(-1)!)).toBeCloseTo(ASCENT, 6);
    // The band runs from the first's top to the last's foot, to the rules.
    const band = bands(items).sort((x, y) => x.y - y.y);
    expect(band[0]!.y + band[0]!.height).toBeCloseTo(red[0]!.y - 0.75, 6);
    expect(band[1]!.y).toBeCloseTo(red[0]!.y + 0.75, 6);
  });

  it('breaks over a page with its top rule on the first and its bottom rule on the last', () => {
    // pP: the side rules and the band on both pages, no rule at the break.
    const fill = Array.from({ length: 3 }, (_, i) => p(words(`F${String(i)}x`, 40))).join('');
    const pages = pagesOf(fill + p(words('S', 80), BOX + SHD) + p(words('B', 6)));
    expect(pages.length).toBeGreaterThan(1);
    const [one, two] = pages;
    expect(rules(one!, 'top')).toHaveLength(1);
    expect(rules(one!, 'bottom')).toHaveLength(0);
    expect(rules(two!, 'top')).toHaveLength(0);
    expect(rules(two!, 'bottom')).toHaveLength(1);
    for (const page of [one!, two!]) {
      expect(rules(page, 'left')).toHaveLength(1);
      expect(rules(page, 'right')).toHaveLength(1);
    }
    // Page 2's part starts at the top margin, under no rule.
    expect(bands(two!)[0]!.y).toBeCloseTo(72, 6);
    expect(rules(two!, 'left')[0]!.y).toBeCloseTo(72, 6);
  });
});
