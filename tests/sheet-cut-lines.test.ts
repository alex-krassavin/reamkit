// The lines a sheet's row of a fixed height has no room for. Excel prints none
// of them, and neither do we, but the PDF's text layer has them: as words too
// small to see and not painted (ISO 32000-1 §9.3.6, mode 3), in their own cell.

import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildXlsx } from './fixtures/build-xlsx';
import type { TextLineItem } from '@/layout/page-doc';
import { flowRenderOptions } from '@/core/converter/project';
import { Ream } from '@/core/converter/ream';
import { FontRegistry } from '@/core/font';
import { layoutStyledDocument } from '@/layout/styled-layout';

const FONTS = {
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
};

const STYLES =
  '<fonts count="1"><font><u/><strike/><sz val="11"/><name val="Calibri"/></font></fonts>' +
  '<fills count="1"><fill/></fills><borders count="2"><border/><border><left style="thin"/>' +
  '<right style="thin"/><top style="thin"/><bottom style="thin"/></border></borders>' +
  '<cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="3"><xf/>' +
  '<xf borderId="1" applyBorder="1" applyAlignment="1"><alignment wrapText="1" vertical="top"/></xf>' +
  '<xf borderId="1" applyBorder="1" applyAlignment="1"><alignment wrapText="1" vertical="top" textRotation="255"/></xf>' +
  '</cellXfs>';

const NUMBERS = 'one two three four five six seven';
const COLOURS = 'red green blue pink grey';

/** At least how far under the row's top its first line's letters stand on. */
const UNDER_ROOF = 10.9;

const decode = (bytes: Uint8Array): string => new TextDecoder().decode(bytes);

/** Three rows of four bordered cells that wrap, the second `heightPt` high. */
function sheet(numbers = NUMBERS, heightPt = 30, styleIndex = 1): Uint8Array {
  const cell = (value: string) => ({ value, styleIndex: value === numbers ? styleIndex : 1 });
  return buildXlsx({
    rows: [
      ['A', 'B', 'C', 'D'].map(cell),
      ['name', numbers, COLOURS, 'end'].map(cell),
      ['under', 'below', 'beneath', 'last'].map(cell),
    ],
    rowHeights: [{ row: 1, heightPt, customHeight: true }],
    stylesXml: STYLES,
  });
}

function linesOf(bytes: Uint8Array): Array<TextLineItem> {
  const flow = Ream.parse(bytes).flow;
  return layoutStyledDocument(flow.body, {
    ...flowRenderOptions(flow),
    registry: FontRegistry.fromBytes(FONTS),
  }).pages.flatMap((p) => p.commands.filter((c): c is TextLineItem => c.type === 'line'));
}

const textOf = (item: TextLineItem): string =>
  item.line.tokens.map((t) => (t.kind === 'text' ? t.text : '')).join('');

const pdfOf = async (bytes: Uint8Array, options = {}): Promise<Uint8Array> =>
  Ream.parse(bytes).convert('pdf', { fonts: FONTS, ...options });

describe('the lines a row of a sheet has no room for', () => {
  it('stand after the cell’s own, as one line of words nobody sees', () => {
    const lines = linesOf(sheet());
    expect(lines.map(textOf)).toEqual([
      ...['A', 'B', 'C', 'D', 'name', 'one two', 'three', ' four five six seven'],
      ...['red', 'green', ' blue pink grey', 'end', 'under', 'below', 'beneath', 'last'],
    ]);
    const cut = lines.filter((l) => l.unseen);
    expect(cut.map(textOf)).toEqual([' four five six seven', ' blue pink grey']);
    for (const { line } of cut) {
      for (const t of line.tokens) {
        if (t.kind !== 'text') throw new Error('only words');
        expect(t.resolvedRun).toMatchObject({ textAlpha: 0, underline: 'none', strike: false });
      }
    }
  });

  it('are parted where they end at a blank or a break, and not where a word is cut', () => {
    const unseen = (value: string, style = 1): string =>
      textOf(linesOf(sheet(value, 16, style)).find((l) => l.unseen)!);
    expect(unseen('one\ntwo\n\nthree')).toBe(' two three');
    expect(unseen('Incomprehensibilities of it')).toMatch(/^[a-z]+ibilities of it$/);
    // Turned text is cut by its cell's sides and stays one text behind them.
    const stack = linesOf(sheet('one two three', 16, 2)).filter((l) => l.clip && !l.unseen);
    const reads = stack.flatMap((l) =>
      l.line.tokens.flatMap((t) => ('readsAs' in t ? [t.readsAs] : [])),
    );
    expect(reads.filter(Boolean)).toEqual(['one', 'two', 'three']);
  });

  it('keep to their own cell, however many they are', () => {
    const many = Array.from({ length: 4000 }, (_, i) => `w${i}`).join(' ');
    for (const text of [NUMBERS, many]) {
      const lines = linesOf(sheet(text));
      const at = (word: string): TextLineItem => lines.find((l) => textOf(l) === word)!;
      const [left, right] = [at('B').originX, at('C').originX];
      const cut = lines.filter((l) => l.unseen && !textOf(l).includes('grey'));
      expect(cut.map(textOf).join('')).toContain(text === NUMBERS ? 'seven' : 'w3999');
      for (const l of cut) {
        expect(l.originX).toBeGreaterThanOrEqual(left - 2);
        expect(l.originX + l.line.contentWidthPt).toBeLessThan(right - 2);
        expect(l.baselineY).toBeGreaterThan(at('name').baselineY);
        expect(l.baselineY).toBeLessThan(at('name').baselineY + 30 - UNDER_ROOF);
      }
    }
  });

  it('have room between them for a blank where their face has none on the page', () => {
    const one = { value: 'one\ntwo\nthree', styleIndex: 1 };
    const rowHeights = [{ row: 0, heightPt: 16, customHeight: true }];
    const cut = linesOf(buildXlsx({ rows: [[one]], rowHeights, stylesXml: STYLES }));
    expect(cut.map(textOf)).toEqual(['one', 'twothree']);
    const [first, two, gap] = cut[1]!.line.tokens;
    expect([first, two, gap].map((t) => t!.isSpace)).toEqual([true, false, true]);
    expect(gap!.widthPt).toBeGreaterThan(0.1);
  });

  it('are none where the row has room for all, or grows', () => {
    expect(linesOf(sheet(NUMBERS, 120)).filter((l) => l.unseen)).toEqual([]);
  });

  it('are those past the foot of all its rows in a cell merged down over them', () => {
    // Cut at the foot of the first, a heading of tdf118668.xlsx over three rows
    // showed one word of its three.
    const laid = (words: ReadonlyArray<string>, lastIsFixed = true): Array<string> => {
      const lines = linesOf(
        buildXlsx({
          rows: [
            [{ value: words.join('\n'), styleIndex: 1 }, 'a'],
            [{ value: '', styleIndex: 1 }, 'b'],
            [{ value: '', styleIndex: 1 }, 'c'],
            ['under', 'd'],
          ],
          mergeRefs: ['A1:A3'],
          rowHeights: [0, 1, 2, 3].map((row) => {
            return { row, heightPt: 16, customHeight: row !== 2 || lastIsFixed };
          }),
          stylesXml: STYLES,
        }),
      );
      const top = lines.find((l) => textOf(l) === 'a')!.baselineY;
      const down = Math.round(lines.find((l) => textOf(l) === 'under')!.baselineY - top);
      return [...lines.map((l) => (l.unseen ? `(${textOf(l)})` : textOf(l))), String(down)];
    };
    const others = ['a', 'b', 'c', 'under', 'd'];
    expect(laid(['one', 'two', 'three'])).toEqual(['one', 'two', 'three', ...others, '48']);
    // What the rows have no room for is cut, also where they may grow: no row
    // of Excel's does for a merged cell (our probe edge1).
    const six = ['one', 'two', 'three', 'four', 'five', 'six'];
    const cut = ['one', 'two', 'three', '(fourfivesix)', ...others, '48'];
    expect(laid(six)).toEqual(cut);
    expect(laid(six, false)).toEqual(cut);
  });

  it('are cut in a cell merged across, whose row does not grow, but in LibreOffice', () => {
    const laid = (vertical: string, layoutProfile: 'ream' | 'libreoffice'): Array<string> => {
      const alignment = `<alignment wrapText="1" vertical="${vertical}"/>`;
      const bytes = buildXlsx({
        rows: [[{ value: 'one\ntwo\nthree\nfour', styleIndex: 1 }, ''], ['under']],
        mergeRefs: ['A1:B1'],
        rowHeights: [{ row: 0, heightPt: 32, customHeight: false }],
        stylesXml: `<cellXfs count="2"><xf/><xf applyAlignment="1">${alignment}</xf></cellXfs>`,
      });
      const { flow } = Ream.parse(bytes);
      const { pages } = layoutStyledDocument(flow.body, {
        ...flowRenderOptions(flow),
        registry: FontRegistry.fromBytes(FONTS),
        layoutProfile,
      });
      return pages[0]!.commands
        .filter((c): c is TextLineItem => c.type === 'line' && !c.unseen)
        .map((l) => `${textOf(l)} ${l.baselineY.toFixed(1)}`);
    };
    const top = laid('top', 'ream');
    expect(top.map((l) => l.split(' ')[0])).toEqual(['one', 'two', 'under']);
    // What is left of them stands from the top, however the cell is aligned.
    expect(laid('center', 'ream')).toEqual(top);
    expect(laid('bottom', 'ream')).toEqual(top);
    const grown = laid('bottom', 'libreoffice').map((l) => l.split(' ')[0]);
    expect(grown).toEqual(['one', 'two', 'three', 'four', 'under']);
  });

  it('are none in a merged cell the edge of a page cuts, which no row was made for', () => {
    // Two columns, each wider than half a page: the words are squeezed into the first.
    const words = Array.from({ length: 24 }, (_, i) => `word${String(i)}`).join(' ');
    const bytes = buildXlsx({
      rows: [[{ value: words, styleIndex: 1 }, '']],
      mergeRefs: ['A1:B1'],
      columns: [{ min: 1, max: 2, widthChars: 60 }],
      rowHeights: [{ row: 0, heightPt: 32, customHeight: false }],
      stylesXml: STYLES,
    });
    const lines = linesOf(bytes);
    expect(lines.length).toBeGreaterThan(2);
    expect(lines.filter((l) => l.unseen)).toEqual([]);
  });

  it('read back in their own cell, and are no loss', async () => {
    const { bytes, losses } = await Ream.parse(sheet()).convertWithReport('pdf', {
      fonts: FONTS,
      tagged: true,
    });
    expect(losses).toEqual([]);
    // Nor is a character of theirs that no font has.
    const lacks = sheet(`${NUMBERS} \u2603`);
    const told = await Ream.parse(lacks).convertWithReport('pdf', { fonts: FONTS });
    expect(told.losses).toEqual([]);
    const md = decode(await Ream.parse(bytes).convert('md'));
    const row = md.split('\n').find((l) => l.includes('name'))!;
    expect(
      row
        .replace(/<br>/g, ' ')
        .replace(/<\/?u>|~~/g, '')
        .split('|')
        .map((c) => c.trim()),
    ).toEqual(['', 'name', NUMBERS, COLOURS, 'end', '']);
  });

  it('are not painted: no page we read back as it looks has them', async () => {
    const html = decode(await Ream.parse(await pdfOf(sheet())).convert('html'));
    expect(html).toContain('three');
    expect(html).not.toContain('four');
  });

  it('ask nothing PDF/A-1 lacks', async () => {
    const pdf = Buffer.from(await pdfOf(sheet(), { pdfA: 'PDF/A-1b' })).toString('latin1');
    expect(pdf).not.toMatch(/\/ca\b|\/CA\b/);
  });
});
