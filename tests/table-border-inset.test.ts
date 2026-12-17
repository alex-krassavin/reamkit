import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { NORMAL_TABLE_STYLE, buildDocxFromBody } from './fixtures/build-docx';
import type { BorderItem, PageItem } from '@/layout/page-doc';
import { flowRenderOptions } from '@/core/converter/project';
import { Ream } from '@/core/converter/ream';
import { FontRegistry } from '@/core/font';
import { layoutStyledDocument } from '@/layout/styled-layout';

// [MS-DOCX] compatibilityMode 15 — a cell's borders and its text, as Word for
// Mac sets them (cell margin probes fn-cm cA–cK, written by writeDocx): the
// table stands half its first cell's left border right of its indent, so the
// border's outer edge is at the indent, and a cell's text stands its margin in
// from the middle of each edge's border, or half the border where that is
// more. Below mode 15 the border stands about the grid line, the text its
// margin or half the border in from it all the same, and a table that stands
// out stands out by that (border room probes fn-brm, mode 14 and none).

const FONTS = {
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
};

const SECT =
  '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr>';
const MODE15 =
  '<w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat>';
const NORMAL =
  '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>';
const p = (text: string, ppr = ''): string =>
  `<w:p>${ppr ? `<w:pPr>${ppr}</w:pPr>` : ''}<w:r><w:t>${text}</w:t></w:r></w:p>`;
const mar0 =
  '<w:tblCellMar><w:left w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar>';
/** Every edge of the table ruled `w:sz` eighths of a point. */
const ruled = (sz: number): string =>
  '<w:tblBorders>' +
  ['top', 'left', 'bottom', 'right', 'insideH', 'insideV']
    .map((s) => `<w:${s} w:val="single" w:sz="${String(sz)}" w:space="0" w:color="FF0000"/>`)
    .join('') +
  '</w:tblBorders>';
/** Two cells of 144pt: "left" and "right" (aligned right) in the first, "next" in the second. */
const table = (tblPr: string): string =>
  `<w:tbl><w:tblPr><w:tblW w:w="5760" w:type="dxa"/>${tblPr}<w:tblLayout w:type="fixed"/></w:tblPr>` +
  '<w:tblGrid><w:gridCol w:w="2880"/><w:gridCol w:w="2880"/></w:tblGrid><w:tr>' +
  `<w:tc><w:tcPr><w:tcW w:w="2880" w:type="dxa"/></w:tcPr>${p('left')}${p('right', '<w:jc w:val="right"/>')}</w:tc>` +
  `<w:tc><w:tcPr><w:tcW w:w="2880" w:type="dxa"/></w:tcPr>${p('next')}</w:tc></w:tr></w:tbl>`;

interface Laid {
  /** Where each word's line starts, by its word. */
  readonly starts: ReadonlyMap<string, number>;
  /** Where the right-aligned line ends. */
  readonly rightEnd: number;
  /** The table's left edge rule. */
  readonly leftRule: BorderItem;
}

function lay(tblPr: string, stylesXml = NORMAL, settingsXml = MODE15): Laid {
  const flow = Ream.parse(
    buildDocxFromBody(p('Above') + table(tblPr) + p('Below') + SECT, { stylesXml, settingsXml }),
  ).flow;
  const items: ReadonlyArray<PageItem> = layoutStyledDocument(flow.body, {
    registry: FontRegistry.fromBytes(FONTS),
    ...flowRenderOptions(flow),
  }).pages[0]!.commands;
  const starts = new Map<string, number>();
  let rightEnd = NaN;
  for (const c of items) {
    if (c.type !== 'line') continue;
    const line = c.line;
    const word = line.tokens.find((t) => t.kind === 'text')?.text ?? '';
    starts.set(word, c.originX);
    if (word === 'right') rightEnd = c.originX + line.contentWidthPt;
  }
  const rules = items.filter((c): c is BorderItem => c.type === 'border' && c.side === 'left');
  const leftRule = rules.reduce((a, b) => (b.x < a.x ? b : a));
  return { starts, rightEnd, leftRule };
}

describe('a ruled table in a document of Word 2013 and later', () => {
  it('sets its text half a 3pt border in from the edge, past a smaller margin (cJ, cK)', () => {
    for (const tblPr of [ruled(24), ruled(24) + mar0]) {
      const laid = lay(tblPr);
      expect(laid.starts.get('left')).toBeCloseTo(75, 2);
      expect(laid.starts.get('next')).toBeCloseTo(219, 2);
      expect(laid.rightEnd).toBeCloseTo(216, 2);
      // The border's outer edge at the page's 72pt margin: 72–75.
      expect(laid.leftRule.x - laid.leftRule.borderSizePt / 2).toBeCloseTo(72, 2);
      expect(laid.leftRule.borderSizePt).toBeCloseTo(3, 2);
    }
  });

  it('sets its text its margin in from the middle of a thinner border (cA, cB)', () => {
    const none = lay(ruled(4));
    expect(none.starts.get('left')).toBeCloseTo(72.75, 2);
    expect(none.rightEnd).toBeCloseTo(215.75, 2);
    const normal = lay(ruled(4), NORMAL + NORMAL_TABLE_STYLE);
    expect(normal.starts.get('left')).toBeCloseTo(77.65, 2);
    expect(normal.rightEnd).toBeCloseTo(210.85, 2);
  });

  it('sets its text half the border in where it has no margins (cG)', () => {
    const laid = lay(ruled(4) + mar0);
    expect(laid.starts.get('left')).toBeCloseTo(72.5, 2);
    expect(laid.rightEnd).toBeCloseTo(216, 2);
  });
});

const MODE14 = MODE15.replace('w:val="15"', 'w:val="14"');

describe('a ruled table in a document of Word 2010 and earlier', () => {
  it('sets its text half a 3pt border in from its middle where it has no margins (b14, bno)', () => {
    for (const settings of [MODE14, '']) {
      const laid = lay(ruled(24) + mar0, NORMAL, settings);
      // No default table style: the table stays, its rule about 72.
      expect(laid.leftRule.x).toBeCloseTo(72, 2);
      expect(laid.starts.get('left')).toBeCloseTo(73.5, 2);
      expect(laid.starts.get('next')).toBeCloseTo(217.5, 2);
      expect(laid.rightEnd).toBeCloseTo(214.5, 2);
    }
  });

  it('stands out by that inset under a default table style (b14-nt, bno-nt)', () => {
    for (const settings of [MODE14, '']) {
      const laid = lay(ruled(24) + mar0, NORMAL + NORMAL_TABLE_STYLE, settings);
      // The rule at 69–72, the text at the page's margin.
      expect(laid.leftRule.x).toBeCloseTo(70.5, 2);
      expect(laid.starts.get('left')).toBeCloseTo(72, 2);
      expect(laid.rightEnd).toBeCloseTo(213, 2);
    }
  });

  it('stands its border about the grid line and its text its margin in (cF)', () => {
    const laid = lay(ruled(4), NORMAL, '');
    expect(laid.leftRule.x).toBeCloseTo(72, 2);
    expect(laid.starts.get('left')).toBeCloseTo(72.5, 2);
    expect(laid.rightEnd).toBeCloseTo(215.5, 2);
  });
});
