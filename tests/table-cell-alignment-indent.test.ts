import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import type { PageItem, TextLineItem } from '@/layout/page-doc';
import { flowRenderOptions } from '@/core/converter/project';
import { Ream } from '@/core/converter/ream';
import { FontRegistry } from '@/core/font';
import { layoutStyledDocument } from '@/layout/styled-layout';

// §17.3.1.13 — a right-aligned or centred line in a cell takes its slack from
// the room between its paragraph's indents, as in the body (Word for Mac, the
// fit probe fA: a cell paragraph indented 85 twips each side ends its
// right-aligned "31 192,22" at its right indent). Taken across the whole cell,
// a right-aligned line ran the sum of the indents past its right indent and a
// centred one half of it.

const FONTS = {
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
};

const SECT =
  '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>';
const p = (text: string, pPr = ''): string =>
  `<w:p><w:pPr><w:spacing w:before="0" w:after="0"/>${pPr}</w:pPr><w:r><w:t>${text}</w:t></w:r></w:p>`;
/** A one-cell table 144 pt wide with no cell margins and no rules. */
const cell = (paragraphs: string): string =>
  '<w:tbl><w:tblPr><w:tblW w:w="2880" w:type="dxa"/><w:tblInd w:w="0" w:type="dxa"/>' +
  '<w:tblCellMar><w:left w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar></w:tblPr>' +
  '<w:tblGrid><w:gridCol w:w="2880"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="2880" w:type="dxa"/></w:tcPr>' +
  paragraphs +
  '</w:tc></w:tr></w:tbl>' +
  p('');

function lay(body: string): ReadonlyArray<PageItem> {
  const flow = Ream.parse(buildDocxFromBody(body + SECT)).flow;
  return layoutStyledDocument(flow.body, {
    registry: FontRegistry.fromBytes(FONTS),
    ...flowRenderOptions(flow),
  }).pages[0]!.commands;
}

const line = (items: ReadonlyArray<PageItem>, word: string): TextLineItem =>
  items.find(
    (c): c is TextLineItem =>
      c.type === 'line' && c.line.tokens.some((t) => t.kind === 'text' && t.text === word),
  )!;
const start = (items: ReadonlyArray<PageItem>, word: string): number => line(items, word).originX;
const end = (items: ReadonlyArray<PageItem>, word: string): number =>
  line(items, word).originX + line(items, word).line.contentWidthPt;

describe('an aligned paragraph with indents in a table cell', () => {
  // Indented 36 pt on the left and 18 on the right: 90 pt of room.
  const IND = '<w:ind w:left="720" w:right="360"/>';
  const items = lay(
    cell(
      p('Edge') +
        p('Right', `<w:jc w:val="right"/>${IND}`) +
        p('Centre', `<w:jc w:val="center"/>${IND}`) +
        p('First', '<w:jc w:val="right"/><w:ind w:left="720" w:firstLine="360"/>'),
    ),
  );
  const cellX = start(items, 'Edge');

  it('ends a right-aligned line at its right indent', () => {
    expect(end(items, 'Right')).toBeCloseTo(cellX + 144 - 18, 6);
  });

  it('centres a line between its indents', () => {
    expect((start(items, 'Centre') + end(items, 'Centre')) / 2).toBeCloseTo(cellX + 36 + 45, 6);
  });

  it('ends a right-aligned first line at the cell edge where nothing indents it on the right', () => {
    expect(end(items, 'First')).toBeCloseTo(cellX + 144, 6);
  });
});
