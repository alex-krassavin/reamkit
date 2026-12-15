// A word with no break in it that is wider than its line: Word cuts it after as
// many characters as fit, one at the least. F16-narrow-columns.docx (PT-1751)
// sets a cost estimate whose 1 cm "№" column holds "1.10.12": Word reads it
// "1.10 / .12", "погонный" in the next narrow column "погон / ный", "компл."
// — a hair wider than its cell — "комп / л." (measured by AppleScript in Word
// for Mac, .git/wip-pt1751/word). We left all three whole and over the cell
// beside them: a word was cut only once six of its characters fit a line and
// it overran the line by a tenth.

import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import type { Line } from '@/layout/page-doc';
import type { LayoutProfile } from '@/layout/styled-layout';
import { Ream } from '@/core/converter/ream';
import { FontRegistry, createFontMeasure, parseTtf } from '@/core/font';
import { flowRenderOptions } from '@/core/converter/project';
import { layoutStyledDocument } from '@/layout/styled-layout';

const FONTS = { regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')) };
const registry = FontRegistry.fromBytes(FONTS);
// Kern-free, as the 'word' profile measures.
const face = createFontMeasure(parseTtf(FONTS.regular), false);
const measure = (text: string): number => face.textWidthPt(text, 10);

const STYLES =
  '<w:style w:type="table" w:default="1" w:styleId="a1"><w:name w:val="Normal Table"/>' +
  '<w:tblPr><w:tblCellMar><w:left w:w="108" w:type="dxa"/><w:right w:w="108" w:type="dxa"/>' +
  '</w:tblCellMar></w:tblPr></w:style>';

/** A fixed table of one row: each cell `[twips, text]`, set at 10pt. */
function table(cells: ReadonlyArray<readonly [number, string]>): string {
  const grid = cells.map(([w]) => `<w:gridCol w:w="${w}"/>`).join('');
  const tcs = cells
    .map(
      ([w, text]) =>
        `<w:tc><w:tcPr><w:tcW w:w="${w}" w:type="dxa"/></w:tcPr><w:p><w:r><w:rPr><w:sz w:val="20"/></w:rPr>` +
        `<w:t xml:space="preserve">${text}</w:t></w:r></w:p></w:tc>`,
    )
    .join('');
  return (
    `<w:tbl><w:tblPr><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid>${grid}</w:tblGrid>` +
    `<w:tr>${tcs}</w:tr></w:tbl><w:p/>`
  );
}

/** Every line of the document, laid out by `profile`. */
function lines(body: string, profile?: LayoutProfile): Array<Line> {
  const flow = Ream.parse(buildDocxFromBody(body, { stylesXml: STYLES })).flow;
  const laid = layoutStyledDocument(flow.body, {
    registry,
    ...flowRenderOptions(flow),
    ...(profile ? { layoutProfile: profile } : {}),
  });
  return laid.pages.flatMap((page) =>
    page.commands
      .filter((c) => c.type === 'line')
      .map((c) => (c as unknown as { line: Line }).line),
  );
}

const text = (line: Line): string =>
  line.tokens.map((t) => (t.kind === 'text' ? t.text : '')).join('');

/** The lines `word` was set on: the first that begins it, and as many after as spell it out. */
function cellLines(all: ReadonlyArray<Line>, word: string): Array<string> {
  const out = all.map(text);
  const from = out.findIndex((t) => word.startsWith(t) && t.length > 0);
  const pieces: Array<string> = [];
  let joined = '';
  for (let i = from; i >= 0 && i < out.length && joined.length < word.length; i++) {
    pieces.push(out[i]!);
    joined += out[i]!;
  }
  expect(joined).toBe(word);
  return pieces;
}

/** The pieces Word cuts `word` into for a line `widthPt` wide: as many characters as fit, one at least. */
function wordCut(word: string, widthPt: number): Array<string> {
  const chars = [...word];
  const out: Array<string> = [];
  let piece = '';
  for (const ch of chars) {
    if (piece.length > 0 && measure(piece + ch) > widthPt) {
      out.push(piece);
      piece = '';
    }
    piece += ch;
  }
  out.push(piece);
  return out;
}

// 567 twips less 108 a side: the text of a 1 cm column is 17.55pt wide.
const NARROW = 567;
const NARROW_TEXT = (NARROW - 216) / 20;

describe("a word wider than its line, under the 'word' profile (PT-1751)", () => {
  it('is cut after as many characters as fit, fewer than six', () => {
    const word = '1.10.12';
    // The case: fewer than six characters fit, so the old floor kept it whole.
    expect(measure(word.slice(0, 6))).toBeGreaterThan(NARROW_TEXT);
    const all = lines(
      table([
        [NARROW, word],
        [4400, 'Монтаж'],
      ]),
      'word',
    );
    const pieces = cellLines(all, word);
    expect(pieces).toEqual(wordCut(word, NARROW_TEXT));
    expect(pieces.length).toBeGreaterThan(1);
    for (const piece of pieces) expect(measure(piece)).toBeLessThanOrEqual(NARROW_TEXT + 0.01);
  });

  it('is cut when it overruns the line by less than a tenth', () => {
    // A word 5% wider than the cell's text: Word cuts it ("комп / л."), and it
    // is cut wherever six characters fit, so only the headroom kept it whole.
    const word = 'nnnnnnnnnnn';
    const twips = Math.round((measure(word) / 1.05) * 20) + 216;
    const width = (twips - 216) / 20;
    expect(measure(word)).toBeLessThan(width * 1.1);
    const pieces = cellLines(
      lines(
        table([
          [twips, word],
          [4400, 'x'],
        ]),
        'word',
      ),
      word,
    );
    expect(pieces).toEqual(wordCut(word, width));
    expect(pieces.length).toBe(2);
  });

  it('takes a character a line from a cell narrower than one', () => {
    const word = 'WWW';
    // 230 twips: 0.7pt of text, narrower than any W.
    const pieces = cellLines(
      lines(
        table([
          [230, word],
          [4400, 'x'],
        ]),
        'word',
      ),
      word,
    );
    expect(pieces).toEqual(['W', 'W', 'W']);
  });

  it('leaves one character over, and the words after it join it on the next line', () => {
    // Word for Mac, Courier New 12pt on a 75pt measure (.git/wip-widepic/
    // make-split.py): "1 abcdefghijk xyz" is "1" / "abcdefghij" / "k xyz", 21
    // letters 10 / 10 / "u". LibreOffice cuts bug65649's "1 оптический
    // кросс" the same way: "1" / "оптически" / "й кросс".
    const word = 'оптический';
    const fits = measure(word.slice(0, -1));
    // A cell whose text holds all but the last letter.
    const twips = Math.ceil(((fits + measure(word)) / 2) * 20) + 216;
    const width = (twips - 216) / 20;
    expect(measure(word)).toBeGreaterThan(width);
    expect(fits).toBeLessThanOrEqual(width);
    const all = lines(
      table([
        [twips, `1 ${word} кросс`],
        [4400, 'x'],
      ]),
      'word',
    ).map(text);
    const from = all.indexOf('1');
    expect(all.slice(from, from + 3).map((l) => l.trim())).toEqual(['1', 'оптически', 'й кросс']);
  });

  it('leaves a word that fits its line whole, and the default profile as it was', () => {
    // A wide column: nothing to cut.
    const wide = lines(
      table([
        [1800, '1.10.12'],
        [4400, 'x'],
      ]),
      'word',
    ).map(text);
    expect(wide).toContain('1.10.12');
    // Ream's own profile keeps its floor: a 1 cm column leaves the word whole.
    const ream = lines(
      table([
        [NARROW, '1.10.12'],
        [4400, 'x'],
      ]),
    ).map(text);
    expect(ream).toContain('1.10.12');
  });
});
