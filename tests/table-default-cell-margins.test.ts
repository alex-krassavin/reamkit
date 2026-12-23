import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { NORMAL_TABLE_STYLE, buildDocxFromBody } from './fixtures/build-docx';
import type { BorderItem, TextLineItem } from '@/layout/page-doc';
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

describe('a table in a header', () => {
  /** Its first cell's text, from the page's left margin, and the rules it is drawn with. */
  const inHeader = (tblPr: string, stylesXml: string) => {
    const { flow } = Ream.parse(
      buildDocxFromBody(
        `${p('Body')}${SECT.replace('<w:pgSz', '<w:headerReference w:type="default" r:id="rId10"/><w:pgSz')}`,
        { headerXml: table(tblPr), stylesXml, settingsXml: MODE15 },
      ),
    );
    const { commands } = layoutStyledDocument(flow.body, {
      registry: FontRegistry.fromBytes(FONTS),
      ...flowRenderOptions(flow),
    }).pages[0]!;
    const first = commands.find(
      (c): c is TextLineItem =>
        c.type === 'line' && c.line.tokens.some((k) => k.kind === 'text' && k.text === 'first'),
    )!;
    return { x: first.originX - 72, rules: commands.filter((c) => c.type === 'border').length };
  };

  it('has the margins and the rules of its style, named or the default', () => {
    expect(inHeader('', NORMAL)).toEqual({ x: 0.5, rules: 0 });
    expect(inHeader('', NORMAL + plainGrid(mar(200))).x).toBeCloseTo(10, 5);
    const ruled = `${mar(300)}<w:tblBorders><w:top w:val="single" w:sz="4"/></w:tblBorders>`;
    const named = inHeader('<w:tblStyle w:val="Plain"/>', NORMAL + plainGrid(ruled, false));
    expect(named.x).toBeCloseTo(15, 5);
    expect(named.rules).toBeGreaterThan(0);
  });
});

describe('a table in a document of Word 2010 and earlier', () => {
  it('stays at its indent where the package has no default table style (cS, cM)', () => {
    expect(firstCellX(table(mar(108)), NORMAL, '')).toBeCloseTo(77.4, 2);
    expect(firstCellX(table(), NORMAL, '')).toBeCloseTo(72.5, 2);
  });

  const ZERO = '<w:tblInd w:w="0" w:type="dxa"/>';
  it('stands out by its first cell’s margin where its style states an indent (cX, cU, cL)', () => {
    expect(firstCellX(table(mar(300)), NORMAL + plainGrid(ZERO), '')).toBeCloseTo(72, 2);
    expect(firstCellX(table(), NORMAL + plainGrid(ZERO + mar(200)), '')).toBeCloseTo(72, 2);
    // Word's own Normal Table has one, whatever it states (tcm).
    const bare = NORMAL_TABLE_STYLE.replace(/<w:tblPr>.*<\/w:tblPr>/u, '');
    expect(firstCellX(table(), NORMAL + bare, '')).toBeCloseTo(72, 2);
  });

  it('stays in the column under a style that states none, the default one or not (tcn, tcl)', () => {
    expect(firstCellX(table(mar(108)), NORMAL + plainGrid(), '')).toBeCloseTo(77.4, 2);
    const own = (inner: string, on = ''): string =>
      NORMAL +
      NORMAL_TABLE_STYLE +
      `<w:style w:type="table" w:styleId="Own"><w:name w:val="Own"/>${on}<w:tblPr>${inner}</w:tblPr></w:style>`;
    const styled = (tblPr = ''): string =>
      table(tblPr).replace('<w:tblPr>', '<w:tblPr><w:tblStyle w:val="Own"/>');
    expect(firstCellX(styled(), own(mar(108)), '')).toBeCloseTo(77.4, 2); // tcl 3
    expect(firstCellX(styled(mar(108)), own(''), '')).toBeCloseTo(77.4, 2); // tcl 1
    expect(firstCellX(styled(), own(ZERO + mar(108)), '')).toBeCloseTo(72, 2); // tcl 4
    const based = '<w:basedOn w:val="TableNormal"/>';
    expect(firstCellX(styled(), own('', based), '')).toBeCloseTo(72, 2); // tcl 6
    expect(firstCellX(styled(ZERO), own(mar(108)), '')).toBeCloseTo(72, 2); // tcl 7
  });

  it('takes the default style where it names one the package has not (tci, tck)', () => {
    const lost = table().replace('<w:tblPr>', '<w:tblPr><w:tblStyle w:val="Lost"/>');
    expect(firstCellX(lost, NORMAL + NORMAL_TABLE_STYLE)).toBeCloseTo(77.4, 2);
    expect(firstCellX(lost, NORMAL + NORMAL_TABLE_STYLE, '')).toBeCloseTo(72, 2);
    expect(firstCellX(lost, NORMAL)).toBeCloseTo(72.5, 2);
    expect(firstCellX(lost, NORMAL, '')).toBeCloseTo(72.5, 2);
  });
});

describe('how far past the column a table of Word 2010 and earlier reaches (fn-reach)', () => {
  // Two cells under rules, margins 20pt at the left end and 40pt at the right,
  // on a 468pt column from 72pt; in a document of mode 14.
  const MODE14 = MODE15.replace('w:val="15"', 'w:val="14"');
  const words = (tag: string): string =>
    Array.from({ length: 30 }, (_, i) => `${tag}${String(i + 1)}`).join(' ');
  const rule = (side: string): string =>
    `<w:${side} w:val="single" w:sz="4" w:space="0" w:color="FF0000"/>`;
  const ruled = (width: string, texts: readonly [string, string]): string =>
    `<w:tbl><w:tblPr><w:tblW ${width}/><w:tblBorders>${['top', 'left', 'bottom', 'right', 'insideV'].map(rule).join('')}</w:tblBorders>` +
    '<w:tblCellMar><w:left w:w="400" w:type="dxa"/><w:right w:w="800" w:type="dxa"/></w:tblCellMar></w:tblPr>' +
    '<w:tblGrid><w:gridCol w:w="2880"/><w:gridCol w:w="2880"/></w:tblGrid><w:tr>' +
    texts
      .map((text) => `<w:tc><w:tcPr><w:tcW w:w="0" w:type="auto"/></w:tcPr>${p(text)}</w:tc>`)
      .join('') +
    '</w:tr></w:tbl>';
  /** The x of the table's leftmost and rightmost rule. */
  function edges(tbl: string, stylesXml: string): readonly [number, number] {
    const flow = Ream.parse(
      buildDocxFromBody(p('Above') + tbl + p('Below') + SECT, { stylesXml, settingsXml: MODE14 }),
    ).flow;
    const laid = layoutStyledDocument(flow.body, {
      registry: FontRegistry.fromBytes(FONTS),
      ...flowRenderOptions(flow),
    });
    const xs = laid.pages[0]!.commands.filter(
      (c): c is BorderItem => c.type === 'border' && (c.side === 'left' || c.side === 'right'),
    ).map((c) => (c.side === 'left' ? c.x : c.x + c.width));
    return [Math.min(...xs), Math.max(...xs)];
  }
  const AUTO = 'w:w="0" w:type="auto"';
  const LONG = [words('A'), words('B')] as const;

  it('stops an autofit table at the column plus its last margin, standing out or not (eD, eE)', () => {
    const [left, right] = edges(ruled(AUTO, LONG), NORMAL);
    expect(left).toBeCloseTo(72, 2);
    expect(right).toBeCloseTo(540 + 40, 2);
    const [outLeft, outRight] = edges(ruled(AUTO, LONG), NORMAL + NORMAL_TABLE_STYLE);
    expect(outLeft).toBeCloseTo(72 - 20, 2);
    expect(outRight).toBeCloseTo(540 + 40, 2);
  });

  it('still measures a percentage past both margins where it does not stand out (eB, eA)', () => {
    const PCT100 = 'w:w="5000" w:type="pct"';
    const [left, right] = edges(ruled(PCT100, ['Lx', 'Ly']), NORMAL);
    expect(right - left).toBeCloseTo(468 + 20 + 40, 2);
    expect(left).toBeCloseTo(72, 2);
    const [outLeft, outRight] = edges(ruled(PCT100, ['Lx', 'Ly']), NORMAL + NORMAL_TABLE_STYLE);
    expect(outRight - outLeft).toBeCloseTo(468 + 20 + 40, 2);
  });
});
