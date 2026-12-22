import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import type { BorderItem } from '@/layout/page-doc';
import { Ream } from '@/core/converter/ream';
import { flowRenderOptions } from '@/core/converter/project';
import { FontRegistry } from '@/core/font';
import { layoutStyledDocument } from '@/layout/styled-layout';
import { readDocx } from '@/word/docx-reader';

const FONTS = {
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
  bold: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Bold.ttf')),
};

// A 3×3 table referencing a style, with explicit tblLook flags.
const tbl = (look: string, extraRow1Cell = '') =>
  '<w:tbl><w:tblPr><w:tblStyle w:val="Fancy"/>' +
  look +
  '</w:tblPr>' +
  '<w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>' +
  ['r0', 'r1', 'r2']
    .map(
      (r, i) =>
        '<w:tr>' +
        ['c0', 'c1', 'c2']
          .map(
            (c, j) =>
              `<w:tc>${i === 0 && j === 0 ? extraRow1Cell : ''}<w:p><w:r><w:t>${r}${c}</w:t></w:r></w:p></w:tc>`,
          )
          .join('') +
        '</w:tr>',
    )
    .join('') +
  '</w:tbl>';

const FANCY_STYLE =
  '<w:style w:type="table" w:styleId="Fancy">' +
  '<w:tblPr><w:tblStyleRowBandSize w:val="1"/>' +
  '<w:tblBorders><w:top w:val="single" w:sz="8"/><w:insideH w:val="single" w:sz="4"/></w:tblBorders>' +
  '<w:tblCellMar><w:left w:w="120" w:type="dxa"/><w:right w:w="120" w:type="dxa"/></w:tblCellMar></w:tblPr>' +
  '<w:tblStylePr w:type="firstRow"><w:rPr><w:b/></w:rPr><w:tcPr><w:shd w:val="clear" w:fill="4472C4"/></w:tcPr></w:tblStylePr>' +
  '<w:tblStylePr w:type="band1Horz"><w:tcPr><w:shd w:val="clear" w:fill="D9E2F3"/></w:tcPr></w:tblStylePr>' +
  '</w:style>';

function firstTable(docx: Uint8Array) {
  const { doc } = readDocx(docx);
  for (const el of doc.body) {
    if (el.kind === 'table') return el.table;
  }
  throw new Error('no table');
}

describe('table styles (§17.7.6)', () => {
  it('applies the base layer to table properties and conditional layers per region', () => {
    const docx = buildDocxFromBody(tbl('<w:tblLook w:firstRow="1" w:noHBand="0" w:noVBand="1"/>'), {
      stylesXml: FANCY_STYLE,
    });
    const table = firstTable(docx);

    // Base layer → table chrome.
    expect(table.properties.borders?.top?.width).toBeCloseTo(1); // sz=8 eighths
    expect(table.properties.defaultCellMargins?.left).toBeCloseTo(6); // 120 twips
    // firstRow: shading + bold runs on row 0.
    const r0c0 = table.rows[0]!.cells[0]!;
    expect(r0c0.properties.shading?.colorHex).toBe('4472C4');
    const r0run = r0c0.content[0]!;
    expect(r0run.kind === 'paragraph' && r0run.paragraph.runs[0]!.properties.bold).toBe(true);
    // Banding starts after the first row: row 1 = band1 (shaded), row 2 = band2.
    expect(table.rows[1]!.cells[1]!.properties.shading?.colorHex).toBe('D9E2F3');
    expect(table.rows[2]!.cells[1]!.properties.shading).toBeUndefined();
  });

  it('bands only when the style states a band size (Word 16.114, probes scm14)', () => {
    const look = '<w:tblLook w:firstRow="1" w:noHBand="0" w:noVBand="1"/>';
    const banded = (styles: string): string | undefined =>
      firstTable(buildDocxFromBody(tbl(look), { stylesXml: styles })).rows[1]!.cells[1]!.properties
        .shading?.colorHex;
    // No size anywhere: Word shades no band at all (n01).
    const unsized = FANCY_STYLE.replace('<w:tblStyleRowBandSize w:val="1"/>', '');
    expect(banded(unsized)).toBeUndefined();
    // A size of 0 bands nothing either (n06).
    expect(banded(FANCY_STYLE.replace('w:val="1"/>', 'w:val="0"/>'))).toBeUndefined();
    // A size stated up the basedOn chain counts (n04).
    const parent =
      '<w:style w:type="table" w:styleId="Sized"><w:tblPr><w:tblStyleRowBandSize w:val="1"/></w:tblPr></w:style>';
    const child = unsized.replace(
      '<w:style w:type="table" w:styleId="Fancy">',
      '<w:style w:type="table" w:styleId="Fancy"><w:basedOn w:val="Sized"/>',
    );
    expect(banded(parent + child)).toBe('D9E2F3');
  });

  it('tblLook gates the conditional formats', () => {
    const docx = buildDocxFromBody(tbl('<w:tblLook w:firstRow="0" w:noHBand="1" w:noVBand="1"/>'), {
      stylesXml: FANCY_STYLE,
    });
    const table = firstTable(docx);
    expect(table.rows[0]!.cells[0]!.properties.shading).toBeUndefined(); // firstRow off
    expect(table.rows[1]!.cells[0]!.properties.shading).toBeUndefined(); // bands off
    // Banding off shifts nothing else; base borders still apply.
    expect(table.properties.borders?.insideH?.style).toBe('single');
  });

  it('parses the legacy hex bitmask form of tblLook', () => {
    // 0x0220 = firstRow (0020) + noHBand (0200).
    const docx = buildDocxFromBody(tbl('<w:tblLook w:val="0220"/>'), { stylesXml: FANCY_STYLE });
    const table = firstTable(docx);
    expect(table.properties.look?.firstRow).toBe(true);
    expect(table.properties.look?.noHBand).toBe(true);
    expect(table.rows[0]!.cells[0]!.properties.shading?.colorHex).toBe('4472C4');
    expect(table.rows[1]!.cells[0]!.properties.shading).toBeUndefined();
  });

  it('direct cell formatting wins over the style layer', () => {
    const docx = buildDocxFromBody(
      tbl(
        '<w:tblLook w:firstRow="1" w:noHBand="1" w:noVBand="1"/>',
        '<w:tcPr><w:shd w:val="clear" w:fill="FF0000"/></w:tcPr>',
      ),
      { stylesXml: FANCY_STYLE },
    );
    const table = firstTable(docx);
    expect(table.rows[0]!.cells[0]!.properties.shading?.colorHex).toBe('FF0000'); // direct
    expect(table.rows[0]!.cells[1]!.properties.shading?.colorHex).toBe('4472C4'); // style
  });

  it('folds the basedOn chain root-first', () => {
    const styles =
      '<w:style w:type="table" w:styleId="Base">' +
      '<w:tblStylePr w:type="firstRow"><w:tcPr><w:shd w:val="clear" w:fill="111111"/></w:tcPr></w:tblStylePr>' +
      '</w:style>' +
      '<w:style w:type="table" w:styleId="Fancy"><w:basedOn w:val="Base"/>' +
      '<w:tblStylePr w:type="firstRow"><w:rPr><w:b/></w:rPr></w:tblStylePr>' +
      '</w:style>';
    const docx = buildDocxFromBody(tbl('<w:tblLook w:firstRow="1" w:noHBand="1"/>'), {
      stylesXml: styles,
    });
    const table = firstTable(docx);
    const cell = table.rows[0]!.cells[0]!;
    expect(cell.properties.shading?.colorHex).toBe('111111'); // inherited from Base
    const p = cell.content[0]!;
    expect(p.kind === 'paragraph' && p.paragraph.runs[0]!.properties.bold).toBe(true); // own layer
  });

  it('renders through to HTML (smoke)', async () => {
    const docx = buildDocxFromBody(tbl('<w:tblLook w:firstRow="1" w:noHBand="0"/>'), {
      stylesXml: FANCY_STYLE,
    });
    const html = new TextDecoder().decode(await Ream.parse(docx).convert('html'));
    expect(html).toContain('background-color:#4472C4'); // header row from the style
    expect(html).toContain('background-color:#D9E2F3'); // band
    expect(html).toContain('font-weight:700');
  });

  it('tables without tblStyle are untouched', () => {
    const plain =
      '<w:tbl><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid>' +
      '<w:tr><w:tc><w:p><w:r><w:t>x</w:t></w:r></w:p></w:tc></w:tr></w:tbl>';
    const table = firstTable(buildDocxFromBody(plain, { stylesXml: FANCY_STYLE }));
    expect(table.properties.borders).toBeUndefined();
    expect(table.rows[0]!.cells[0]!.properties.shading).toBeUndefined();
  });
});

// §17.7.6 — a table style's WHOLE-TABLE borders are a table-level default, and
// the table's own `w:tblBorders` beat them. Pushed down onto every cell they
// beat the table's instead: all_gaps_word.docx spells its TableGrid away edge
// by edge and we boxed every one of its cells.
describe('a table style’s borders against the table’s own', () => {
  const STYLE =
    '<w:style w:type="table" w:styleId="Grid"><w:name w:val="Grid"/><w:tblPr><w:tblBorders>' +
    '<w:top w:val="single" w:sz="4"/><w:left w:val="single" w:sz="4"/>' +
    '<w:bottom w:val="single" w:sz="4"/><w:right w:val="single" w:sz="4"/>' +
    '<w:insideH w:val="single" w:sz="4"/><w:insideV w:val="single" w:sz="4"/>' +
    '</w:tblBorders></w:tblPr></w:style>';

  const tableOf = (tblPrInner: string) => {
    const body =
      `<w:tbl><w:tblPr><w:tblStyle w:val="Grid"/>${tblPrInner}</w:tblPr>` +
      '<w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>' +
      '<w:tr><w:tc><w:p><w:r><w:t>a</w:t></w:r></w:p></w:tc>' +
      '<w:tc><w:p><w:r><w:t>b</w:t></w:r></w:p></w:tc></w:tr></w:tbl>';
    const el = Ream.parse(buildDocxFromBody(body, { stylesXml: STYLE })).flow.body.find(
      (b) => b.kind === 'table',
    );
    if (el?.kind !== 'table') throw new Error('expected a table');
    return el.table;
  };

  it('leaves the style’s grid off the cells so the table can spell it away', () => {
    const t = tableOf(
      '<w:tblBorders><w:top w:val="double" w:sz="4"/><w:left w:val="none"/>' +
        '<w:right w:val="none"/><w:bottom w:val="none"/>' +
        '<w:insideH w:val="none"/><w:insideV w:val="none"/></w:tblBorders>',
    );
    expect(t.properties.borders?.top?.style).toBe('double');
    expect(t.properties.borders?.insideV?.style).toBe('none');
    // No cell carries the style's grid of its own.
    expect(t.rows[0]!.cells[0]!.properties.borders?.left).toBeUndefined();
  });

  it('still lends the grid to a table that declares none', () => {
    const t = tableOf('');
    expect(t.properties.borders?.insideV?.style).toBe('single');
  });

  it('lends a double as wide as a table’s own: three times its w:sz', () => {
    // Word for Mac draws a w:sz 4 double as two 0.5 pt lines 0.5 pt apart,
    // whoever states it.
    const style = STYLE.replace(
      '<w:top w:val="single" w:sz="4"/>',
      '<w:top w:val="double" w:sz="4"/>',
    );
    const body =
      '<w:tbl><w:tblPr><w:tblStyle w:val="Grid"/></w:tblPr>' +
      '<w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid>' +
      '<w:tr><w:tc><w:p><w:r><w:t>a</w:t></w:r></w:p></w:tc></w:tr></w:tbl>';
    const el = Ream.parse(buildDocxFromBody(body, { stylesXml: style })).flow.body.find(
      (b) => b.kind === 'table',
    );
    if (el?.kind !== 'table') throw new Error('expected a table');
    expect(el.table.properties.borders?.top).toEqual({ style: 'double', width: 1.5 });
  });

  // §17.4.39 / §17.4.23 — a side the table's own `w:tblBorders` leaves out
  // comes from the style, side by side (issue #135). Word, on a probe of nine
  // such tables over TableGrid: frame and verticals off with `insideH` left
  // out → the style's rules between the rows and nothing else; only `insideH`
  // off → the frame and the verticals; only a red top → the red top over the
  // rest of the grid; an empty `w:tblBorders` → the whole grid.
  it('takes each side the table leaves out from the style (issue #135)', () => {
    const none = (side: string) => `<w:${side} w:val="none" w:sz="0" w:space="0" w:color="auto"/>`;
    const t = tableOf(
      `<w:tblBorders>${['top', 'left', 'bottom', 'right', 'insideV'].map(none).join('')}</w:tblBorders>`,
    );
    expect(t.properties.borders?.insideH?.style).toBe('single');
    expect(t.properties.borders?.top?.style).toBe('none');
    expect(t.properties.borders?.insideV?.style).toBe('none');

    const red = tableOf(
      '<w:tblBorders><w:top w:val="single" w:sz="12" w:color="FF0000"/></w:tblBorders>',
    );
    expect(red.properties.borders?.top?.colorHex).toBe('FF0000');
    expect(red.properties.borders?.left?.style).toBe('single');
    expect(red.properties.borders?.insideH?.style).toBe('single');
    expect(red.properties.borders?.insideV?.style).toBe('single');

    const empty = tableOf('<w:tblBorders/>');
    expect(empty.properties.borders?.bottom?.style).toBe('single');
  });

  it('draws the style’s rules between the rows when the table turns the rest off', () => {
    const none = (side: string) => `<w:${side} w:val="none" w:sz="0" w:space="0" w:color="auto"/>`;
    const row = (r: number) =>
      '<w:tr>' +
      [0, 1]
        .map((c) => `<w:tc><w:p><w:r><w:t>r${String(r)}c${String(c)}</w:t></w:r></w:p></w:tc>`)
        .join('') +
      '</w:tr>';
    const body =
      '<w:tbl><w:tblPr><w:tblStyle w:val="Grid"/><w:tblBorders>' +
      ['top', 'left', 'bottom', 'right', 'insideV'].map(none).join('') +
      '</w:tblBorders></w:tblPr>' +
      '<w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>' +
      [0, 1, 2].map(row).join('') +
      '</w:tbl>' +
      '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/>' +
      '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr>';
    const flow = Ream.parse(buildDocxFromBody(body, { stylesXml: STYLE })).flow;
    const laid = layoutStyledDocument(flow.body, {
      registry: FontRegistry.fromBytes(FONTS),
      ...flowRenderOptions(flow),
    });
    const rules = laid.pages[0]!.commands.filter(
      (c): c is BorderItem => c.type === 'border' && c.borderStyle !== 'none',
    );
    // Two rules, one between each pair of rows, and no frame or verticals.
    expect(rules.every((b) => b.side === 'top' || b.side === 'bottom')).toBe(true);
    const ys = [
      ...new Set(rules.map((b) => Math.round((b.side === 'top' ? b.y : b.y + b.height) * 100))),
    ];
    expect(ys).toHaveLength(2);
  });
});

describe('a table indent from the style', () => {
  it('back-fills when the table declares none, and yields when it does', () => {
    const STYLE =
      '<w:style w:type="table" w:styleId="Indented"><w:name w:val="Indented"/>' +
      '<w:tblPr><w:tblInd w:w="360" w:type="dxa"/></w:tblPr></w:style>';
    const tableOf = (tblPrInner: string) => {
      const body =
        `<w:tbl><w:tblPr><w:tblStyle w:val="Indented"/>${tblPrInner}</w:tblPr>` +
        '<w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid>' +
        '<w:tr><w:tc><w:p><w:r><w:t>x</w:t></w:r></w:p></w:tc></w:tr></w:tbl>';
      const el = Ream.parse(buildDocxFromBody(body, { stylesXml: STYLE })).flow.body.find(
        (b) => b.kind === 'table',
      );
      if (el?.kind !== 'table') throw new Error('expected a table');
      return el.table;
    };
    expect(tableOf('').properties.indentPt).toBe(18);
    expect(tableOf('<w:tblInd w:w="1440" w:type="dxa"/>').properties.indentPt).toBe(72);
  });
});

describe('the default paragraph style (§17.7.4.17)', () => {
  it('dresses a paragraph that names no style, runs and all', () => {
    // defaultStyle.docx marks BOTH Normal and Title default and writes an
    // unstyled paragraph: every reader sets it in Title's 28pt bold — the last
    // default wins, and the runs inherit that style's rPr too.
    const stylesXml =
      '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/>' +
      '<w:rPr><w:sz w:val="24"/></w:rPr></w:style>' +
      '<w:style w:type="paragraph" w:default="1" w:styleId="Title"><w:name w:val="Title"/>' +
      '<w:rPr><w:b/><w:sz w:val="56"/></w:rPr></w:style>';
    const { doc } = readDocx(
      buildDocxFromBody('<w:p><w:r><w:t>plain</w:t></w:r></w:p>', { stylesXml }),
    );
    const p = doc.body[0];
    const run = p?.kind === 'paragraph' ? p.paragraph.runs[0] : undefined;
    expect(run?.properties.fontSizePt).toBe(28);
    expect(run?.properties.bold).toBe(true);
  });
});

describe('a conditional layer names one font slot (§17.3.2.26)', () => {
  // The slots of `w:rFonts` are inherited one by one in a table style as
  // anywhere: a first-row layer that names only the ASCII font keeps the
  // base layer's font for the rest.
  it('keeps the base layer’s other slots', () => {
    const stylesXml =
      '<w:style w:type="table" w:styleId="Fonts">' +
      '<w:rPr><w:rFonts w:ascii="Georgia" w:hAnsi="Georgia" w:cs="Georgia"/></w:rPr>' +
      '<w:tblStylePr w:type="firstRow"><w:rPr><w:rFonts w:ascii="Arial"/></w:rPr></w:tblStylePr>' +
      '</w:style>';
    const docx = buildDocxFromBody(
      '<w:tbl><w:tblPr><w:tblStyle w:val="Fonts"/><w:tblLook w:firstRow="1"/></w:tblPr>' +
        '<w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid>' +
        '<w:tr><w:tc><w:p><w:r><w:t>Шапка</w:t></w:r></w:p></w:tc></w:tr></w:tbl>',
      { stylesXml },
    );
    const p = firstTable(docx).rows[0]!.cells[0]!.content[0];
    expect(
      p?.kind === 'paragraph' ? p.paragraph.runs[0]!.properties.fontFamily : undefined,
    ).toEqual({ ascii: 'Arial', hAnsi: 'Georgia', cs: 'Georgia' });
  });
});

describe('a conditional layer reaches the paragraph mark too', () => {
  // conditionalstyles-tbllook.docx sets its first column in 36pt: the cells
  // with a letter in them are that tall in every reader, and so are the EMPTY
  // ones — an empty paragraph is as tall as its mark. Stamping the layer onto
  // runs alone collapsed those rows to a line of body text.
  const BIG_FIRST_COL =
    '<w:style w:type="table" w:styleId="Big">' +
    '<w:tblStylePr w:type="firstCol"><w:rPr><w:sz w:val="72"/></w:rPr></w:tblStylePr>' +
    '</w:style>';

  it('gives an empty cell the size the layer names', () => {
    const docx = buildDocxFromBody(
      '<w:tbl><w:tblPr><w:tblStyle w:val="Big"/><w:tblLook w:firstColumn="1"/></w:tblPr>' +
        '<w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid>' +
        '<w:tr><w:tc><w:p/></w:tc></w:tr></w:tbl>',
      { stylesXml: BIG_FIRST_COL },
    );
    const table = firstTable(docx);
    const p = table.rows[0]!.cells[0]!.content[0];
    // §17.7.2 — the layer reaches the mark through the cascade (it ranks under
    // the paragraph's own style), not by being written onto it.
    expect(
      p?.kind === 'paragraph' ? p.paragraph.properties.runProperties?.fontSizePt : undefined,
    ).toBe(36);
  });
});

describe('a row that claims a conditional format (§17.4.7 w:cnfStyle)', () => {
  // calendar2.docx marks its weekday row `w:firstRow="1"` so the style paints
  // it like the month heading above it; reading the row's INDEX alone drew it
  // in the body colour.
  const claimed = (cnf: string) =>
    '<w:tbl><w:tblPr><w:tblStyle w:val="Fancy"/><w:tblLook w:firstRow="1" w:noHBand="1" w:noVBand="1"/></w:tblPr>' +
    '<w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid>' +
    '<w:tr><w:tc><w:p><w:r><w:t>head</w:t></w:r></w:p></w:tc></w:tr>' +
    `<w:tr><w:trPr>${cnf}</w:trPr><w:tc><w:p><w:r><w:t>second</w:t></w:r></w:p></w:tc></w:tr>` +
    '</w:tbl>';
  const shadingOfRow1 = (cnf: string) =>
    firstTable(buildDocxFromBody(claimed(cnf), { stylesXml: FANCY_STYLE })).rows[1]!.cells[0]!
      .properties.shading?.colorHex;

  it('takes the first-row format from the attribute', () => {
    expect(shadingOfRow1('<w:cnfStyle w:firstRow="1"/>')).toBe('4472C4');
  });

  it('takes it from the bit string too (§17.18.8)', () => {
    expect(shadingOfRow1('<w:cnfStyle w:val="100000000000"/>')).toBe('4472C4');
  });

  it('leaves a row that claims nothing alone', () => {
    expect(shadingOfRow1('<w:cnfStyle w:val="000000000000"/>')).toBeUndefined();
    expect(shadingOfRow1('')).toBeUndefined();
  });
});

// [MS-DOCX] overrideTableStyleFontSizeAndJustification — which of the default
// paragraph style and the table's style says how a cell's text stands and how
// big it is. Every row is what Word for Mac prints (our probe tjs).
describe("a table style's alignment and size beside the default paragraph style's", () => {
  const JC = (jc: string) => (jc ? `<w:pPr><w:jc w:val="${jc}"/></w:pPr>` : '');
  const SZ = (halfPt: number) => (halfPt ? `<w:rPr><w:sz w:val="${String(halfPt)}"/></w:rPr>` : '');
  interface Asked {
    readonly mode?: number;
    readonly override?: 0 | 1;
    readonly normal: readonly [jc: string, halfPt: number];
    readonly style?: 'Based' | 'Stated';
    /** What the document defaults state, and what the table's style does. */
    readonly defaults?: readonly [jc: string, halfPt: number];
    readonly table?: string;
  }
  const RIGHT_8 = `${JC('right')}${SZ(16)}`;
  /** The alignment and size of a cell's text, in a table styled right, 8 pt. */
  const cellText = ({ mode = 14, override, normal, style, defaults, table }: Asked) => {
    const uri = 'w:uri="http://schemas.microsoft.com/office/word"';
    const docx = buildDocxFromBody(
      '<w:tbl><w:tblPr><w:tblStyle w:val="Right8"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid>' +
        `<w:tr><w:tc><w:p>${style ? `<w:pPr><w:pStyle w:val="${style}"/></w:pPr>` : ''}<w:r><w:t>x</w:t></w:r></w:p></w:tc></w:tr></w:tbl>`,
      {
        settingsXml:
          `<w:compat><w:compatSetting w:name="compatibilityMode" ${uri} w:val="${String(mode)}"/>` +
          (override === undefined
            ? ''
            : `<w:compatSetting w:name="overrideTableStyleFontSizeAndJustification" ${uri} w:val="${String(override)}"/>`) +
          '</w:compat>',
        stylesXml:
          `<w:docDefaults><w:rPrDefault>${SZ(defaults?.[1] ?? 0)}</w:rPrDefault><w:pPrDefault>${JC(defaults?.[0] ?? '')}</w:pPrDefault></w:docDefaults>` +
          `<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/>${JC(normal[0])}${SZ(normal[1])}</w:style>` +
          '<w:style w:type="paragraph" w:styleId="Based"><w:name w:val="Based"/><w:basedOn w:val="Normal"/></w:style>' +
          `<w:style w:type="paragraph" w:styleId="Stated"><w:name w:val="Stated"/><w:basedOn w:val="Normal"/>${JC('left')}${SZ(24)}</w:style>` +
          `<w:style w:type="table" w:styleId="Right8"><w:name w:val="Right8"/>${table ?? RIGHT_8}</w:style>`,
      },
    );
    const { paragraph } = firstTable(docx).rows[0]!.cells[0]!.content[0] as Extract<
      ReturnType<typeof firstTable>['rows'][number]['cells'][number]['content'][number],
      { kind: 'paragraph' }
    >;
    return [paragraph.properties.alignment, paragraph.runs[0]?.properties.fontSizePt];
  };

  it.each<[string, Asked, [string, number]]>([
    ['left and 12 pt give way', { normal: ['left', 24] }, ['right', 8]],
    ['…and where the setting is off', { normal: ['left', 24], override: 0 }, ['right', 8]],
    ['…in mode 15 too', { normal: ['left', 24], override: 0, mode: 15 }, ['right', 8]],
    ['…for a style based on it', { normal: ['left', 24], style: 'Based' }, ['right', 8]],
    ['a style of its own does not', { normal: ['', 0], style: 'Stated' }, ['left', 12]],
    ['nor does 11 pt', { normal: ['left', 22] }, ['right', 11]],
    ['nor justified, 10 pt', { normal: ['both', 20] }, ['both', 10]],
    ['nothing under the setting', { normal: ['left', 24], override: 1 }, ['left', 12]],
    ['nothing in mode 15', { normal: ['left', 24], mode: 15 }, ['left', 12]],
    ["the defaults' always do", { normal: ['', 0], override: 1, mode: 15 }, ['right', 8]],
  ])('%s', (_name, asked, expected) => {
    expect(cellText(asked)).toEqual(expected);
  });

  // …and what a table style that states neither leaves to the defaults.
  const under = (table: string) =>
    cellText({ normal: ['left', 24], defaults: ['center', 16], table });
  it.each([
    ['spacing', '<w:pPr><w:spacing w:after="0"/></w:pPr>'],
    ['italic', '<w:rPr><w:i/></w:rPr>'],
    ['a bold last column', '<w:tblStylePr w:type="lastCol"><w:rPr><w:b/></w:rPr></w:tblStylePr>'],
  ])("the defaults' go before them under a style of %s", (_name, table) => {
    expect(under(table)).toEqual(['center', 8]);
  });

  it.each([
    ['nothing', ''],
    ['borders', '<w:tblPr><w:tblBorders><w:top w:val="single" w:sz="4"/></w:tblBorders></w:tblPr>'],
    ['cell shading', '<w:tcPr><w:shd w:val="clear" w:color="auto" w:fill="DDDDDD"/></w:tcPr>'],
  ])('and not under one of %s', (_name, table) => {
    expect(under(table)).toEqual(['left', 12]);
  });

  it('keeps 12 pt where no layer below states a size', () => {
    expect(cellText({ normal: ['left', 24], table: JC('right') })).toEqual(['right', 12]);
  });
});
