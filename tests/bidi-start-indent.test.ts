import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';
import { dirname, resolve } from 'node:path';

import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import type { Line, TextLineItem } from '@/layout/page-doc';
import { flowRenderOptions } from '@/core/converter/project';
import { Ream } from '@/core/converter/ream';
import { FontRegistry } from '@/core/font';
import { layoutStyledDocument } from '@/layout/styled-layout';

const here = dirname(fileURLToPath(import.meta.url));
const registry = FontRegistry.fromBytes({
  regular: new Uint8Array(readFileSync(resolve(here, 'fixtures/fonts/Roboto-Regular.ttf'))),
});

// Letter with inch margins: a 468pt column from 72pt to 540pt.
const section = (header: boolean): string =>
  '<w:sectPr>' +
  (header ? '<w:headerReference w:type="default" r:id="rId10"/>' : '') +
  '<w:pgSz w:w="12240" w:h="15840"/>' +
  '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>' +
  '</w:sectPr>';

const itemsOf = (body: string, headerXml?: string): Array<TextLineItem> => {
  const flow = Ream.parse(
    buildDocxFromBody(
      body + section(headerXml !== undefined),
      headerXml === undefined ? {} : { headerXml },
    ),
  ).flow;
  return layoutStyledDocument(flow.body, { registry, ...flowRenderOptions(flow) }).pages.flatMap(
    (page) => page.commands.filter((c): c is TextLineItem => c.type === 'line'),
  );
};
const para = (pPr: string, runs: string): string => `<w:p><w:pPr>${pPr}</w:pPr>${runs}</w:p>`;
const t = (text: string): string => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const TAB = '<w:r><w:tab/></w:r>';
const stops = (...s: ReadonlyArray<[string, number]>): string =>
  `<w:tabs>${s.map(([val, pos]) => `<w:tab w:val="${val}" w:pos="${String(pos)}"/>`).join('')}</w:tabs>`;
const tabWidths = (line: Line): Array<number> =>
  line.tokens.flatMap((tok) => (tok.kind === 'text' && tok.tab === true ? [tok.widthPt] : []));
/** Where a line's box ends on the right: the start of a right-to-left line. */
const boxRight = (item: TextLineItem): number => {
  const { alignment } = item.line.resolved;
  // As the layout aligns it: a line wider than its box starts at the box.
  const slack = Math.max(0, item.line.availableWidthPt - item.line.contentWidthPt);
  const offset = alignment === 'right' ? slack : alignment === 'center' ? slack / 2 : 0;
  return item.originX - offset + item.line.availableWidthPt;
};

const WORDS =
  'lorem ipsum dolor sit amet consectetur adipiscing elit sed do eiusmod tempor ' +
  'incididunt ut labore et dolore magna aliqua ut enim ad minim veniam quis nostrud';

// §17.3.1.12 — a `w:bidi` paragraph's lines start on the right, and its tab
// stops, its first-line indent and its hanging indent all count from there.
// The layout swaps the paragraph's indents into sides of the page, and then
// measured tabs and placed the first line from the LEFT one. Word for Mac
// (compatibility mode 15, Courier New, probed by which line each word lands
// on) wraps only as the start side has it.
describe('a right-to-left paragraph', () => {
  it('measures its tabs from the start side', () => {
    // An end indent of 100pt and a stop 200pt in: from the left indent, "aa"
    // and its tab came to 100pt and the line broke as if it had 100pt more.
    const lines = itemsOf(
      para(
        '<w:bidi/>' + stops(['left', 4000]) + '<w:ind w:right="2000"/>',
        t('aa') + TAB + t(WORDS),
      ),
    ).map((item) => item.line);
    const [aa, tab] = lines[0]!.tokens;
    expect(aa!.widthPt + tab!.widthPt).toBeCloseTo(200, 3);
    expect(lines.length).toBeGreaterThan(1);
    for (const l of lines) expect(l.contentWidthPt).toBeLessThanOrEqual(l.availableWidthPt + 0.01);
  });

  it('takes its hanging indent as a stop at the start side', () => {
    // tdf129659.docx's endnotes: a mark, two tabs, a label. The first tab goes
    // to the hanging indent, 16.95pt in, and the second on to the stop at
    // 35.45pt, 18.5pt further. From the left, the second went the whole way.
    const [line] = itemsOf(
      para(
        '<w:bidi/>' + stops(['left', 709]) + '<w:ind w:left="339" w:hanging="339"/>',
        t('2') + TAB + TAB + t('label'),
      ),
    ).map((item) => item.line);
    const [mark] = line!.tokens;
    const [first, second] = tabWidths(line!);
    expect(mark!.widthPt + first!).toBeCloseTo(16.95, 3);
    expect(second).toBeCloseTo(18.5, 3);
  });

  it('sets its first-line indent in from the right margin', () => {
    const [first, second] = itemsOf(para('<w:bidi/><w:ind w:firstLine="1440"/>', t(WORDS)));
    expect(boxRight(first!)).toBeCloseTo(540 - 72, 3);
    expect(boxRight(second!)).toBeCloseTo(540, 3);
    // The line's box still begins at the left margin.
    expect(boxRight(first!) - first!.line.availableWidthPt).toBeCloseTo(72, 3);
  });

  const hanging = (text: string, jc = ''): string =>
    para(`<w:bidi/>${jc}<w:ind w:left="1440" w:hanging="1440"/>`, t(`${text} ${WORDS}`));
  /** The first two lines of the paragraph that opens with `mark`. */
  const opening = (items: ReadonlyArray<TextLineItem>, mark: string): Array<TextLineItem> => {
    const at = items.findIndex((item) =>
      item.line.tokens.some((tok) => tok.kind === 'text' && tok.text === mark),
    );
    return [items[at]!, items[at + 1]!];
  };

  it('hangs its first line out to the right margin, in the body and in a header', () => {
    // The first line stands at the start indent less the hanging indent, the
    // rest at the start indent. From the left, the first line ended 72pt short
    // of the margin, level with the rest, and ran 72pt out past the left one.
    const [bodyFirst, bodyNext] = opening(itemsOf(hanging('BODY')), 'BODY');
    expect(boxRight(bodyFirst!)).toBeCloseTo(540, 3);
    expect(boxRight(bodyNext!)).toBeCloseTo(540 - 72, 3);
    expect(boxRight(bodyFirst!) - bodyFirst!.line.availableWidthPt).toBeCloseTo(72, 3);

    const header = itemsOf(para('', t('body')), hanging('HEADER'));
    const [headerFirst, headerNext] = opening(header, 'HEADER');
    expect(boxRight(headerFirst!)).toBeCloseTo(540, 3);
    expect(boxRight(headerNext!)).toBeCloseTo(540 - 72, 3);
  });

  it('keeps a hanging first line inside its table cell', () => {
    // An end-aligned line (`w:jc="right"` in a bidi paragraph) begins at the
    // left of its box, and the hanging indent belongs to the other end: the
    // first line begins where the rest do. From the left, it stood 72pt out
    // past the cell's edge.
    const cell = itemsOf(
      '<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/></w:tblPr>' +
        '<w:tblGrid><w:gridCol w:w="6000"/></w:tblGrid><w:tr><w:tc>' +
        `<w:tcPr><w:tcW w:w="6000" w:type="dxa"/></w:tcPr>${hanging('CELL', '<w:jc w:val="right"/>')}` +
        '</w:tc></w:tr></w:tbl><w:p/>',
    );
    const [first, next] = opening(cell, 'CELL');
    expect(first!.line.resolved.alignment).toBe('left');
    expect(first!.originX).toBeCloseTo(next!.originX, 3);
  });

  it('keeps room on a tabbed line for the space it breaks at', () => {
    // Word for Mac lets the spaces a line ends in hang past its end, except
    // on a w:bidi paragraph's line that holds a tab: given a tab to 36pt and
    // ten words that fill the line exactly, it sends the tenth word down
    // until the line has a space's width more (probes in .git/wip-rle/word/).
    const words = (n: number): string => Array.from({ length: n }, () => 'nnnn').join(' ');
    const naturalOf = (n: number): number => itemsOf(para('', t(words(n))))[0]!.line.contentWidthPt;
    const space = naturalOf(2) - 2 * naturalOf(1);
    const wordsOnFirstLine = (bidi: boolean, slack: number): number => {
      const room = 36 + naturalOf(10) + slack;
      const end = Math.round((468 - room) * 20);
      const [first] = itemsOf(
        para(
          (bidi ? '<w:bidi/>' : '') + stops(['left', 720]) + `<w:ind w:right="${String(end)}"/>`,
          TAB + t(words(14)),
        ),
      );
      return first!.line.tokens.filter((tok) => tok.kind === 'text' && !tok.isSpace).length;
    };
    expect(space).toBeGreaterThan(1);
    // Room for the words but not for the space after them.
    expect(wordsOnFirstLine(false, space / 2)).toBe(10);
    expect(wordsOnFirstLine(true, space / 2)).toBe(9);
    // Room for the space too.
    expect(wordsOnFirstLine(true, space + 0.5)).toBe(10);
    // Without its tab, a right-to-left line hangs its space like any other.
    const [untabbed] = itemsOf(
      para(
        `<w:bidi/><w:ind w:right="${String(Math.round((468 - naturalOf(10) - space / 2) * 20))}"/>`,
        t(words(14)),
      ),
    );
    expect(untabbed!.line.tokens.filter((tok) => tok.kind === 'text' && !tok.isSpace)).toHaveLength(
      10,
    );
  });
});
