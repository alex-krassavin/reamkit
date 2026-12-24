// E-SHEET W6 — in-cell rich text. A shared string built from multiple <r> runs,
// each with its own <rPr> (bold / italic / colour / size / vertAlign), projects
// to one document-model run per <r> so a single cell can mix formatting. The
// flattened text still drives value resolution and round-trip; the rich runs are
// render-only (the writer flattens them back to plain text).

import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildXlsx } from './fixtures/build-xlsx';
import type { XlsxSheetSpec } from './fixtures/build-xlsx';
import type { Run } from '@/core/document-model';
import { Ream } from '@/core/converter/ream';
import { convertXlsxToPdfSync } from '@/core/converter';

// One string cell at A1 (interns shared-string index 0), with the shared string
// overridden by a rich <si>: "Total: " (plain) + "42" (bold, red, 14pt).
const RICH_SI =
  '<si>' +
  '<r><t xml:space="preserve">Total: </t></r>' +
  '<r><rPr><b/><color rgb="FFFF0000"/><sz val="14"/></rPr><t>42</t></r>' +
  '</si>';

function cellRuns(xlsx: Uint8Array, row = 0, col = 0): ReadonlyArray<Run> {
  const flow = Ream.parse(xlsx).flow;
  const table = flow.body.find((el) => el.kind === 'table');
  if (table?.kind !== 'table') throw new Error('expected a grid table');
  const cell = table.table.rows[row]?.cells[col];
  const para = cell?.content[0];
  return para?.kind === 'paragraph' ? para.paragraph.runs : [];
}

describe('in-cell rich text (E-SHEET W6)', () => {
  it('splits a rich shared string into one run per <r>', () => {
    const runs = cellRuns(buildXlsx({ rows: [['x']], sharedStringsXml: RICH_SI }));
    expect(runs.map((r) => r.text)).toEqual(['Total: ', '42']);
  });

  it('carries the bold / colour / size run apart from the plain one (props resolved)', () => {
    const runs = cellRuns(buildXlsx({ rows: [['x']], sharedStringsXml: RICH_SI }));
    // "Total: " stays the cell default; "42" takes the <rPr> bold / red / 14pt.
    expect(runs[0]?.properties.bold).toBe(false);
    expect(runs[1]?.properties).toMatchObject({ bold: true, colorHex: 'FF0000' });
    expect(runs[1]?.properties.fontSizePt).toBeCloseTo(14, 5);
    expect(runs[0]?.properties.fontSizePt).not.toBeCloseTo(14, 5);
  });

  it('maps <vertAlign> to super/subscript and <i>/<u> to italic/underline', () => {
    const si =
      '<si>' +
      '<r><rPr><i/><u/></rPr><t>x</t></r>' +
      '<r><rPr><vertAlign val="superscript"/></rPr><t>2</t></r>' +
      '</si>';
    const runs = cellRuns(buildXlsx({ rows: [['p']], sharedStringsXml: si }));
    expect(runs[0]?.properties).toMatchObject({ italic: true, underline: 'single' });
    expect(runs[1]?.properties).toMatchObject({ verticalAlign: 'superscript' });
  });

  it('lifts a cell whose own font is raised, but no piece of it that states another font', () => {
    const si =
      '<si><r><t>raised</t></r><r><rPr><sz val="11"/></rPr><t> on the line</t></r></si>' +
      '<si><t>all of it</t></si>';
    const raised = buildXlsx({
      rows: [['x', 'y']],
      sharedStringsXml: si,
      stylesXml:
        '<fonts count="1"><font><vertAlign val="superscript"/><sz val="11"/></font></fonts>' +
        '<fills count="1"><fill/></fills><borders count="1"><border/></borders>' +
        '<cellXfs count="1"><xf fontId="0" fillId="0" borderId="0"/></cellXfs>',
    });
    expect(cellRuns(raised).map((r) => r.properties.verticalAlign)).toEqual([
      'superscript',
      'baseline',
    ]);
    expect(cellRuns(raised, 0, 1)[0]?.properties.verticalAlign).toBe('superscript');
  });

  it('strikes a run through where §18.8.37 says so', () => {
    // 58315.xlsx reads "320-338 350" with the middle run struck out — the whole
    // point of the cell, and the one boolean toggle this reader skipped.
    const si =
      '<si>' +
      '<r><t>320</t></r>' +
      '<r><rPr><strike/><color rgb="FF0070C0"/></rPr><t>-338</t></r>' +
      '<r><t xml:space="preserve"> 350</t></r>' +
      '</si>';
    const runs = cellRuns(buildXlsx({ rows: [['p']], sharedStringsXml: si }));
    expect(runs.map((r) => r.properties.strike)).toEqual([false, true, false]);
    expect(runs[1]?.properties.colorHex).toBe('0070C0');
  });

  it('lets a run turn bold OFF inside a bold cell', () => {
    // An <rPr> states the run's WHOLE font, so a run that omits <b> is not bold
    // even when the cell is. Read as "bold if set, inherit otherwise",
    // tdf171828.xlsx printed "ohne Sondertilgung" entirely bold where the file
    // bolds "ohne" alone.
    const si =
      '<si>' +
      '<r><rPr><b/></rPr><t xml:space="preserve">ohne</t></r>' +
      '<r><rPr><sz val="11"/></rPr><t xml:space="preserve"> Sondertilgung</t></r>' +
      '</si>';
    const stylesXml =
      `<fonts count="2"><font/><font><b/></font></fonts>` +
      `<fills count="1"><fill/></fills><borders count="1"><border/></borders>` +
      `<cellXfs count="2"><xf/><xf fontId="1" applyFont="1"/></cellXfs>`;
    const runs = cellRuns(
      buildXlsx({ rows: [[{ value: 'x', styleIndex: 1 }]], sharedStringsXml: si, stylesXml }),
    );
    expect(runs.map((r) => r.text)).toEqual(['ohne', ' Sondertilgung']);
    expect(runs[0]?.properties.bold).toBe(true);
    expect(runs[1]?.properties.bold).toBe(false);
  });

  describe('in a cell of 10 pt Arial, underlined', () => {
    // The first piece is in the cell's own font; the other states a whole font.
    const si =
      '<si><r><t>own</t></r>' +
      '<r><rPr><sz val="8"/><rFont val="Tahoma"/></rPr><t>stated</t></r></si>';
    const font = '<sz val="10"/><name val="Arial"/><family val="2"/>';
    const stylesXml =
      `<fonts count="2"><font>${font}</font><font><u/>${font}</font></fonts>` +
      `<fills count="1"><fill/></fills><borders count="1"><border/></borders>` +
      `<cellXfs count="3"><xf/><xf fontId="1" applyFont="1"/>` +
      `<xf fontId="1" applyFont="1" applyAlignment="1"><alignment shrinkToFit="1"/></xf></cellXfs>`;
    const pieces = (
      sheet: Omit<XlsxSheetSpec, 'name'>,
      sharedStringsXml = si,
    ): ReadonlyArray<Run> =>
      cellRuns(buildXlsx({ sheets: [{ name: 'S', ...sheet }], sharedStringsXml, stylesXml }));
    const cell = [[{ value: 'x', styleIndex: 1 }]];

    it('sets each in the face it names, and underlines the one that is', () => {
      const runs = pieces({ rows: cell });
      expect(runs.map((r) => r.properties.fontFamily?.ascii)).toEqual(['Arial', 'Tahoma']);
      expect(runs.map((r) => r.properties.underline)).toEqual(['single', 'none']);
    });

    it('draws each at the scale the sheet is printed at', () => {
      const runs = pieces({ rows: cell, pageSetup: { scale: 50 } });
      expect(runs.map((r) => r.properties.fontSizePt)).toEqual([5, 4]);
    });

    it('shrinks each by what the cell is shrunk by', () => {
      const long = si.replace(
        'own',
        'a piece in the font of its cell, which is far too narrow for it',
      );
      const [own, stated] = pieces({ rows: [[{ value: 'x', styleIndex: 2 }]] }, long);
      expect(own!.properties.fontSizePt).toBeLessThan(5);
      expect(stated!.properties.fontSizePt! / own!.properties.fontSizePt!).toBeCloseTo(0.8, 5);
    });
  });

  it('leaves a plain (single <t>) shared string as one run, unchanged', () => {
    const runs = cellRuns(buildXlsx({ rows: [['Plain text']] }));
    expect(runs.map((r) => r.text)).toEqual(['Plain text']);
  });

  it('resolves the flattened text for value lookups (round-trip safe)', () => {
    // The cell's value is the concatenation of the runs — drives overflow,
    // number-format, search, etc. exactly as a plain string would.
    const runs = cellRuns(buildXlsx({ rows: [['x']], sharedStringsXml: RICH_SI }));
    expect(runs.map((r) => r.text).join('')).toBe('Total: 42');
  });

  it('renders a rich-text sheet to a valid PDF', () => {
    const pdf = convertXlsxToPdfSync(buildXlsx({ rows: [['x']], sharedStringsXml: RICH_SI }), {
      fonts: {
        regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
        bold: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Bold.ttf')),
      },
    });
    expect(new TextDecoder().decode(pdf.subarray(0, 5))).toBe('%PDF-');
    expect(pdf.length).toBeGreaterThan(1000);
  });
});
