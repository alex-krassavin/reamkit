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

// Letter with inch margins: a 468pt column.
const SECTION =
  '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/>' +
  '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>' +
  '</w:sectPr>';

const linesOf = (pPr: string, runs: string): Array<Line> => {
  const flow = Ream.parse(
    buildDocxFromBody(`<w:p><w:pPr>${pPr}</w:pPr>${runs}</w:p>${SECTION}`),
  ).flow;
  return layoutStyledDocument(flow.body, { registry, ...flowRenderOptions(flow) })
    .pages.flatMap((page) => page.commands.filter((c): c is TextLineItem => c.type === 'line'))
    .map((c) => c.line);
};
const t = (text: string): string => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const TAB = '<w:r><w:tab/></w:r>';
const stops = (...s: ReadonlyArray<[string, number]>): string =>
  `<w:tabs>${s.map(([val, pos]) => `<w:tab w:val="${val}" w:pos="${String(pos)}"/>`).join('')}</w:tabs>`;
// Each line as its words, a tab shown with the width it was given.
const shown = (lines: ReadonlyArray<Line>): Array<Array<string>> =>
  lines.map((l) =>
    l.tokens.flatMap((tok) =>
      tok.kind !== 'text'
        ? []
        : tok.tab === true
          ? [`TAB ${tok.widthPt.toFixed(1)}`]
          : tok.isSpace
            ? []
            : [tok.text],
    ),
  );

// §17.3.1.37 — a tab's width depends on where its line starts, so it was
// settled only once the breaker had chosen the line, and the breaker counted
// every tab but a paragraph's leading ones as nothing. A line whose tabs
// carried it far ran out of its column: tdf129659.docx's second endnote — a
// reference mark, two tabs, a Hebrew label, a tab and an address — was broken
// as 350pt of text and drawn 420pt wide in a 415pt column. Word for Mac (probed
// with Courier New in compatibility mode 15) counts each tab as it builds the
// line, and breaks BEFORE a tab, never after one.
describe('a tab inside a line', () => {
  const words =
    'lorem ipsum dolor sit amet consectetur adipiscing elit sed do eiusmod tempor ' +
    'incididunt ut labore et dolore magna aliqua ut enim ad minim veniam';

  it('wraps a line its tab carries past the measure', () => {
    const lines = linesOf(stops(['left', 4000]), t('aa') + TAB + t(words));
    expect(lines.length).toBeGreaterThan(1);
    for (const l of lines) expect(l.contentWidthPt).toBeLessThanOrEqual(l.availableWidthPt + 0.01);
    // …and the tab still takes the words to its stop, 200pt in.
    const [aa, tab] = lines[0]!.tokens;
    expect(aa!.widthPt + tab!.widthPt).toBeCloseTo(200, 3);
  });

  it('sends the tab down with what follows it, to reach for its stop again', () => {
    // From "bb" the next stop is 400pt in, and the word does not fit there; the
    // line breaks in front of the tab, which on the next line goes to 100pt.
    const lines = linesOf(
      stops(['left', 2000], ['left', 8000]),
      t('aa') + TAB + t('bb') + TAB + t('Supercalifragilisticexpialidocious'),
    );
    expect(shown(lines)).toEqual([
      ['aa', expect.stringMatching(/^TAB /), 'bb'],
      ['TAB 100.0', 'Supercalifragilisticexpialidocious'],
    ]);
  });

  it('keeps a tab that opens a line after a soft break', () => {
    // Word sets "bb" at the first default stop; dropped as the break's own
    // whitespace, it stood against the margin.
    const lines = linesOf('', t('aa') + '<w:r><w:br/></w:r>' + TAB + t('bb'));
    expect(shown(lines)).toEqual([['aa'], ['TAB 36.0', 'bb']]);
  });

  it('moves a tab down when its left stop lies past the margin', () => {
    // A stop at 480pt in a 468pt column: Word leaves "aa" alone on its line,
    // and a tab that opens a line has nowhere to go.
    const lines = linesOf(stops(['left', 9600]), t('aa') + TAB + t('PP'));
    expect(shown(lines)).toEqual([['aa'], ['TAB 0.0', 'PP']]);
  });

  it('ends the text at the line’s end when a right stop lies past the margin', () => {
    const [line, ...rest] = linesOf(stops(['right', 10080]), t('aa') + TAB + t('GG'));
    expect(rest).toEqual([]);
    expect(line!.contentWidthPt).toBeCloseTo(line!.availableWidthPt, 3);
  });

  it('keeps a stop of the paragraph’s own that lies past its right indent', () => {
    // n793998.docx: a right stop at 450pt, a right indent of 150pt. Word puts
    // "Over." at the stop, on the same line.
    const lines = linesOf(
      stops(['right', 9000]) + '<w:ind w:right="3000"/>',
      t('He heard quiet steps behind him.') + TAB + t('Over.'),
    );
    expect(lines).toHaveLength(1);
    expect(lines[0]!.contentWidthPt).toBeCloseTo(450, 3);
  });

  // Word for Mac, Courier New 12pt on a 468pt measure (.git/wip-widepic): a
  // word no line can hold goes down with whatever it is glued to since the last
  // break opportunity, and is broken after as many characters as fit there.
  describe('a word too long for any line, glued to what comes before it', () => {
    const word = '_'.repeat(300);
    const textOf = (lines: ReadonlyArray<Line>): string =>
      lines
        .flatMap((l) => l.tokens)
        .map((tok) => (tok.kind === 'text' && tok.tab !== true ? tok.text : ''))
        .join('');
    const fullAfter = (line: Line): void => {
      const last = line.tokens.at(-1)!;
      expect(line.contentWidthPt).toBeLessThanOrEqual(468 + 0.01);
      // One more of its characters would not have fit.
      expect(
        line.contentWidthPt + last.widthPt / [...(last.kind === 'text' ? last.text : '_')].length,
      ).toBeGreaterThan(468);
    };

    it('fills the first line after a tab at the paragraph start', () => {
      // 52420.doc: a tab, then 300 underscores. Cut into pieces as wide as a
      // whole line, the first ran 36pt past the margin.
      const lines = linesOf('', TAB + t(word));
      expect(shown(lines)[0]![0]).toBe('TAB 36.0');
      fullAfter(lines[0]!);
      for (const line of lines) expect(line.contentWidthPt).toBeLessThanOrEqual(468 + 0.01);
      expect(textOf(lines)).toBe(word);
    });

    it('sends a tab and the word down from text before them, then fills', () => {
      // Word: "ab" alone, then the tab and 59 x's.
      const lines = linesOf('', t('ab') + TAB + t(word));
      expect(shown(lines)[0]).toEqual(['ab']);
      expect(shown(lines)[1]![0]).toBe('TAB 36.0');
      fullAfter(lines[1]!);
      expect(textOf(lines)).toBe('ab' + word);
    });

    it('sends a word that starts in one run and goes on in the next down whole', () => {
      // Word: "Some words" alone, then "yyyyy" and the x's.
      const lines = linesOf('', t('Some words yyyyy') + t(word));
      expect(shown(lines)[0]).toEqual(['Some', 'words']);
      expect(shown(lines)[1]!.join('')).toMatch(/^yyyyy_/u);
      fullAfter(lines[1]!);
      expect(textOf(lines).replace(/ /g, '')).toBe('Somewordsyyyyy' + word);
    });
  });
});
