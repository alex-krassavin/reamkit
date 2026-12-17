import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { NORMAL_TABLE_STYLE, buildDocxFromBody } from './fixtures/build-docx';
import type { TextLineItem } from '@/layout/page-doc';
import { flowRenderOptions } from '@/core/converter/project';
import { Ream } from '@/core/converter/ream';
import { FontRegistry } from '@/core/font';
import { layoutStyledDocument } from '@/layout/styled-layout';

// §17.7.4.17 — the margins of a table that names no style, as Word for Mac sets
// them (cell margin probes fn-cm cA–cX, written by writeDocx): those of the
// style marked w:default="1", whatever its name; with no default table style
// at all, 10 twips left and right. And in a document of Word 2010 and earlier
// such a table does not stand out past its indent by its first cell's margin.

const FONTS = {
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
};

const SECT =
  '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr>';
const MODE15 =
  '<w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat>';
const p = (text: string): string => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;
const mar = (twips: number): string =>
  `<w:tblCellMar><w:left w:w="${String(twips)}" w:type="dxa"/><w:right w:w="${String(twips)}" w:type="dxa"/></w:tblCellMar>`;
/** A default table style under another name than Word's own. */
const plainGrid = (inner = '', isDefault = true): string =>
  `<w:style w:type="table"${isDefault ? ' w:default="1"' : ''} w:styleId="Plain"><w:name w:val="Plain Grid"/><w:tblPr>${inner}</w:tblPr></w:style>`;
const NORMAL =
  '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>';
const table = (tblPr = ''): string =>
  `<w:tbl><w:tblPr><w:tblW w:w="5760" w:type="dxa"/><w:tblLayout w:type="fixed"/>${tblPr}</w:tblPr>` +
  '<w:tblGrid><w:gridCol w:w="2880"/><w:gridCol w:w="2880"/></w:tblGrid><w:tr>' +
  `<w:tc><w:tcPr><w:tcW w:w="2880" w:type="dxa"/></w:tcPr>${p('first')}</w:tc>` +
  `<w:tc><w:tcPr><w:tcW w:w="2880" w:type="dxa"/></w:tcPr>${p('second')}</w:tc></w:tr></w:tbl>`;

/** Where the first cell's text starts, the page's margin at 72pt. */
function firstCellX(tbl: string, stylesXml: string | undefined, settingsXml = MODE15): number {
  const flow = Ream.parse(
    buildDocxFromBody(p('Above') + tbl + p('Below') + SECT, {
      ...(stylesXml !== undefined ? { stylesXml } : {}),
      settingsXml,
    }),
  ).flow;
  const laid = layoutStyledDocument(flow.body, {
    registry: FontRegistry.fromBytes(FONTS),
    ...flowRenderOptions(flow),
  });
  const line = laid.pages[0]!.commands.find(
    (c): c is TextLineItem =>
      c.type === 'line' && c.line.tokens.some((t) => t.kind === 'text' && t.text === 'first'),
  );
  return line!.originX;
}

describe('the margins of a table that names no style', () => {
  it('are 10 twips where the package has no styles part (cR)', () => {
    expect(firstCellX(table(), undefined)).toBeCloseTo(72.5, 2);
  });

  it('are 10 twips where its Normal Table is not the default (cP)', () => {
    const notDefault = NORMAL_TABLE_STYLE.replace(' w:default="1"', '');
    expect(firstCellX(table(), NORMAL + notDefault)).toBeCloseTo(72.5, 2);
  });

  it('are the default style’s, whatever its name (cE, cO)', () => {
    expect(firstCellX(table(), NORMAL + plainGrid(mar(200)))).toBeCloseTo(82, 2);
    expect(firstCellX(table(), NORMAL + plainGrid())).toBeCloseTo(72, 2);
  });

  it('are Word’s own 108 twips under a default Normal Table stating none (cC)', () => {
    const bare = NORMAL_TABLE_STYLE.replace(/<w:tblCellMar>.*<\/w:tblCellMar>/u, '');
    expect(firstCellX(table(), NORMAL + bare)).toBeCloseTo(77.4, 2);
  });
});

describe('a table in a document of Word 2010 and earlier', () => {
  it('stays at its indent where the package has no default table style (cS, cM)', () => {
    expect(firstCellX(table(mar(108)), NORMAL, '')).toBeCloseTo(77.4, 2);
    expect(firstCellX(table(), NORMAL, '')).toBeCloseTo(72.5, 2);
  });

  it('stands out by its first cell’s margin under any default style (cX, cU)', () => {
    expect(firstCellX(table(mar(300)), NORMAL + plainGrid(), '')).toBeCloseTo(72, 2);
    expect(firstCellX(table(), NORMAL + plainGrid(mar(200)), '')).toBeCloseTo(72, 2);
  });
});
