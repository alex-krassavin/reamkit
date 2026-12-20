// §17.3.2.33 w:smallCaps as Word for Mac sets it (our probes sc1 to sc3,
// 20.12): the letters that were lower case at four fifths of the run's size
// rounded to the nearest half point, 9.5 at 12 pt and 9 at 11, with every
// space of the run, between capitals too, and a "ß" kept a small "ß"; and the
// line they stand on as tall as the run's own size makes it. LibreOffice sets
// them at four fifths, and its spaces at the run's size.

import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import type { TextLineItem } from '@/layout/page-doc';
import { flowRenderOptions } from '@/core/converter/project';
import { Ream } from '@/core/converter/ream';
import { FontRegistry } from '@/core/font';
import { layoutStyledDocument } from '@/layout/styled-layout';

const registry = FontRegistry.fromBytes({
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Arimo-Regular.ttf')),
});

const paragraph = (text: string, halfPoints: number): string =>
  '<w:p><w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:smallCaps/>' +
  `<w:sz w:val="${halfPoints}"/></w:rPr><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;

const lines = (body: string, layoutProfile: 'word' | 'ream'): Array<TextLineItem> => {
  const flow = Ream.parse(buildDocxFromBody(body)).flow;
  return layoutStyledDocument(flow.body, {
    registry,
    ...flowRenderOptions(flow),
    layoutProfile,
  }).pages[0]!.commands.filter((c): c is TextLineItem => c.type === 'line');
};

/** Each text token of the first line: what it draws and at what size. */
const drawn = (body: string, layoutProfile: 'word' | 'ream'): Array<[string, number]> =>
  lines(body, layoutProfile)[0]!.line.tokens.flatMap((t) =>
    t.kind === 'text' ? [[t.text, Math.round(t.fontSizePt * 100) / 100] as [string, number]] : [],
  );

describe('small capitals as Word sets them', () => {
  it('sets the lower case and every space at four fifths of the size, to the half point', () => {
    expect(drawn(paragraph('ab CD 1x', 24), 'word')).toEqual([
      ['AB', 9.5],
      [' ', 9.5],
      ['CD', 12],
      [' ', 9.5],
      ['1', 12],
      ['X', 9.5],
    ]);
    expect(drawn(paragraph('ab', 22), 'word')).toEqual([['AB', 9]]);
    // A "ß" stays one, small; a no-break space keeps the run's size.
    expect(drawn(paragraph('\u00df\u00a0A', 24), 'word')).toEqual([
      ['\u00df', 9.5],
      ['\u00a0', 12],
      ['A', 12],
    ]);
  });

  it('leaves them as LibreOffice sets them under the other profiles', () => {
    expect(drawn(paragraph('ab CD', 24), 'ream')).toEqual([
      ['AB', 9.6],
      [' ', 12],
      ['CD', 12],
    ]);
  });

  it('stands a line of small capitals on the line of the run’s own size', () => {
    const words = Array.from({ length: 40 }, () => 'abcd').join(' ');
    const step = (text: string, layoutProfile: 'word' | 'ream'): number => {
      const [first, second] = lines(paragraph(text, 40), layoutProfile);
      return second!.baselineY - first!.baselineY;
    };
    expect(step(words, 'word')).toBeCloseTo(step(words.toUpperCase(), 'word'), 2);
    expect(step(words, 'ream')).toBeLessThan(step(words.toUpperCase(), 'ream') - 3);
  });
});
