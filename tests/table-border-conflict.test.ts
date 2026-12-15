// ECMA-376 Part 1 §17.4.66 — a cell that takes a border away (`w:val="nil"`)
// takes away only its own side of the edge: the cell across it, stating no
// borders at all, still has the table's inside border there, and Word draws
// it. Measured in Word for Mac's PDFs of 3×3 tables under single borders,
// cells taking row and column edges away on one side or both.

import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import type { BorderItem, PageItem, TextLineItem } from '@/layout/page-doc';
import { Ream } from '@/core/converter/ream';
import { FontRegistry } from '@/core/font';
import { flowRenderOptions } from '@/core/converter/project';
import { layoutStyledDocument } from '@/layout/styled-layout';

const FONTS = {
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
  bold: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Bold.ttf')),
};

const SECTION =
  '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/>' +
  '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr>';

const nil = (side: string): string => `<w:${side} w:val="nil"/>`;

/** A 2×2 table under single borders; `cells[r][c]` is a cell's own tcBorders. */
function table(cells: ReadonlyArray<ReadonlyArray<string>>): string {
  const rule = 'w:val="single" w:sz="4" w:space="0" w:color="000000"';
  const sides = ['top', 'left', 'bottom', 'right', 'insideH', 'insideV'];
  const tc = (text: string, own: string): string =>
    `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/>${own ? `<w:tcBorders>${own}</w:tcBorders>` : ''}</w:tcPr>` +
    `<w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:tc>`;
  return (
    `<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/><w:tblBorders>` +
    sides.map((s) => `<w:${s} ${rule}/>`).join('') +
    '</w:tblBorders></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>' +
    cells
      .map(
        (row, r) => `<w:tr>${row.map((own, c) => tc(`R${r + 1}C${c + 1}`, own)).join('')}</w:tr>`,
      )
      .join('') +
    '</w:tbl>'
  );
}

function layout(body: string): ReadonlyArray<PageItem> {
  const flow = Ream.parse(buildDocxFromBody(body + SECTION)).flow;
  return layoutStyledDocument(flow.body, {
    registry: FontRegistry.fromBytes(FONTS),
    ...flowRenderOptions(flow),
  }).pages[0]!.commands;
}

/** The baseline of the line holding `text`. */
function baseline(items: ReadonlyArray<PageItem>, text: string): number {
  const hit = items.find(
    (c): c is TextLineItem =>
      c.type === 'line' && c.line.tokens.some((t) => t.kind === 'text' && t.text === text),
  );
  if (!hit) throw new Error(`no line "${text}"`);
  return hit.baselineY;
}

// A border item carries its cell's box; the rule stands on the side it names.
const rules = (items: ReadonlyArray<PageItem>): Array<BorderItem> =>
  items.filter((c): c is BorderItem => c.type === 'border');

/** Where the second column starts: the right-most cell box. */
const split = (items: ReadonlyArray<PageItem>): number => Math.max(...rules(items).map((b) => b.x));

/** The horizontal rules drawn between the rows, by the column they stand over. */
function between(items: ReadonlyArray<PageItem>): Array<'C1' | 'C2'> {
  const above = baseline(items, 'R1C1');
  const below = baseline(items, 'R2C1');
  const second = split(items);
  return rules(items)
    .filter((b) => b.side === 'top' || b.side === 'bottom')
    .filter((b) => {
      const y = b.side === 'top' ? b.y : b.y + b.height;
      return y > above && y < below;
    })
    .map((b) => (b.x < second - 1 ? 'C1' : 'C2'));
}

/** Whether a vertical rule runs between R1C1 and R1C2. */
function splitsFirstRow(items: ReadonlyArray<PageItem>): boolean {
  const y = baseline(items, 'R1C1');
  const second = split(items);
  return rules(items).some(
    (b) =>
      (b.side === 'left' || b.side === 'right') &&
      Math.abs((b.side === 'left' ? b.x : b.x + b.width) - second) < 1 &&
      b.y <= y &&
      b.y + b.height >= y,
  );
}

describe('an edge one cell takes away (§17.4.66)', () => {
  it('keeps the inside border of the plain cell across it', () => {
    // Word draws the edge under a plain cell whose neighbour below says nil
    // for its top, and over a plain cell whose neighbour above says nil for
    // its bottom.
    expect(
      between(
        layout(
          table([
            ['', nil('bottom')],
            [nil('top'), ''],
          ]),
        ),
      ).sort(),
    ).toEqual(['C1', 'C2']);
  });

  it('is left out only where both cells take it away', () => {
    // Word: a bottom and the top below it both saying nil leave no rule.
    expect(
      between(
        layout(
          table([
            ['', nil('bottom')],
            ['', nil('top')],
          ]),
        ),
      ),
    ).toEqual(['C1']);
  });

  it('keeps an inside column border beside a cell that takes its left away', () => {
    // Word draws a column edge beside a cell whose right says nil; a left
    // that says nil beside a plain cell keeps it the same way, and only both
    // saying nil take it away.
    expect(
      splitsFirstRow(
        layout(
          table([
            ['', nil('left')],
            ['', ''],
          ]),
        ),
      ),
    ).toBe(true);
    expect(
      splitsFirstRow(
        layout(
          table([
            [nil('right'), nil('left')],
            ['', ''],
          ]),
        ),
      ),
    ).toBe(false);
  });
});
