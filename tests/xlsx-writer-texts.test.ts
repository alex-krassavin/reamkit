// A workbook read and written again keeps the runs its texts are of, where its
// cells lead, and what they let in.

import { describe, expect, it } from 'vitest';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';

import { buildXls, hlinkRec, numberRec } from './fixtures/build-xls';
import { buildXlsx } from './fixtures/build-xlsx';
import type { Loss } from '@/core/ir';
import type { SheetDoc } from '@/core/ir/sheet';
import { projectSheetDoc } from '@/excel/sheet-to-flow';
import { readXlsToSheetDoc } from '@/excel/xls/biff-reader';
import { readXlsxToSheetDoc } from '@/excel/xlsx-reader';
import { writeXlsx } from '@/excel/xlsx-writer';

const MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const OFFICE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const SHEET = 'xl/worksheets/sheet1.xml';

/** A workbook of one cell, some of its parts put in the place of its own. */
function book(change: (parts: Record<string, string>) => Record<string, string>): Uint8Array {
  const files = unzipSync(buildXlsx({ rows: [['a']] }));
  const parts = Object.fromEntries(Object.entries(files).map(([k, v]) => [k, strFromU8(v)]));
  const changed = { ...parts, ...change(parts) };
  return zipSync(Object.fromEntries(Object.entries(changed).map(([k, v]) => [k, strToU8(v)])));
}

function again(first: SheetDoc): {
  second: SheetDoc;
  losses: ReadonlyArray<Loss>;
  part: (name: string) => string;
} {
  const { bytes, losses } = writeXlsx(first);
  const parts = unzipSync(bytes);
  return {
    second: readXlsxToSheetDoc(bytes),
    losses,
    part: (name) => strFromU8(parts[name] ?? new Uint8Array()),
  };
}

describe('the runs of a text (§18.4.4)', () => {
  const texts = (items: string): Uint8Array =>
    book((parts) => ({
      [SHEET]: parts[SHEET]!.replace(
        /<sheetData>[\s\S]*<\/sheetData>/,
        '<sheetData><row r="1"><c r="A1" t="s"><v>0</v></c></row></sheetData>',
      ),
      'xl/sharedStrings.xml': `<sst xmlns="${MAIN}">${items}</sst>`,
      'xl/_rels/workbook.xml.rels': parts['xl/_rels/workbook.xml.rels']!.includes('sharedStrings')
        ? parts['xl/_rels/workbook.xml.rels']!
        : parts['xl/_rels/workbook.xml.rels']!.replace(
            '</Relationships>',
            `<Relationship Id="rIdSst" Type="${OFFICE}/sharedStrings" Target="sharedStrings.xml"/></Relationships>`,
          ),
    }));
  const RUNS =
    '<si><r><t>plain </t></r><r><rPr><b/><i/><strike/><u/><vertAlign val="superscript"/><sz val="9"/>' +
    '<color theme="4" tint="-0.249977111117893"/><rFont val="Cambria"/><family val="1"/>' +
    '<charset val="204"/><scheme val="major"/></rPr><t xml:space="preserve"> all</t></r></si>';

  it('are written with their fonts whole', () => {
    const first = readXlsxToSheetDoc(texts(RUNS));
    const { second, part } = again(first);
    expect(first.sharedStringRuns?.[0]).toHaveLength(2);
    expect(second.sharedStringRuns).toEqual(first.sharedStringRuns);
    expect(second.sharedStrings).toEqual(['plain  all']);
    expect(part('xl/sharedStrings.xml')).toContain(
      '<r><t xml:space="preserve">plain </t></r><r><rPr><b/><i/><strike/><u/><vertAlign val="superscript"/>' +
        '<sz val="9"/><color theme="4" tint="-0.249977111117893"/><rFont val="Cambria"/><family val="1"/>' +
        '<charset val="204"/><scheme val="major"/></rPr>',
    );
  });

  it('have the colours of the theme and of the palette they name', () => {
    const [runs] = readXlsxToSheetDoc(
      texts(
        '<si><r><rPr><color theme="4"/></rPr><t>a</t></r><r><rPr><color indexed="10"/></rPr><t>b</t></r></si>',
      ),
    ).sharedStringRuns!;
    expect(runs!.map((r) => r.colorHex)).toEqual([
      expect.stringMatching(/^[0-9A-F]{6}$/),
      'FF0000',
    ]);
  });

  it('are not those of a text a caller put in its place', () => {
    const first = readXlsxToSheetDoc(texts(RUNS));
    const { part } = again({ ...first, sharedStrings: ['new'] });
    expect(part('xl/sharedStrings.xml')).toContain('<si><t xml:space="preserve">new</t></si>');
  });

  it('that say nothing of their font are not the cell’s', () => {
    const first = readXlsxToSheetDoc(
      texts('<si><r><rPr><b/></rPr><t>a</t></r><r><rPr><b val="0"/></rPr><t>b</t></r></si>'),
    );
    const { second } = again(first);
    expect(second.sharedStringRuns?.[0]?.map((r) => r.bold)).toEqual([true, false]);
  });
});

describe('a text that stands in its cell (§18.3.1.53)', () => {
  const inline = (is: string): SheetDoc =>
    readXlsxToSheetDoc(
      book((parts) => ({
        [SHEET]: parts[SHEET]!.replace(
          /<sheetData>[\s\S]*<\/sheetData>/,
          `<sheetData><row r="1"><c r="A1" t="inlineStr"><is>${is}</is></c></row></sheetData>`,
        ),
      })),
    );
  const RICH =
    '<r><t>Last </t></r><r><rPr><b/><sz val="7"/><color rgb="FFFF0000"/><rFont val="Arial"/></rPr><t>run</t></r>';
  const runsOnPage = (doc: SheetDoc): Array<unknown> => {
    const table = projectSheetDoc(doc).body.find((el) => el.kind === 'table');
    const [first] = table?.kind === 'table' ? table.table.rows[0]!.cells[0]!.content : [];
    if (first?.kind !== 'paragraph') throw new Error('expected words');
    return first.paragraph.runs.map(({ text, properties: { bold, colorHex, fontSizePt } }) => [
      text,
      bold ?? false,
      colorHex,
      fontSizePt,
    ]);
  };

  it('has the fonts of its pieces, on the page and in a written .xlsx', () => {
    const first = inline(RICH);
    const [cell] = first.sheets[0]!.grid.cells;
    expect(cell).toMatchObject({ type: 'inlineStr', inlineText: 'Last run' });
    expect(cell!.inlineRuns).toHaveLength(2);
    expect(runsOnPage(first)[1]).toEqual(['run', true, 'FF0000', 7]);
    const { second, part } = again(first);
    expect(second.sheets[0]!.grid.cells).toEqual(first.sheets[0]!.grid.cells);
    expect(part(SHEET)).toContain('<r><rPr><b/><sz val="7"/><color rgb="FFFF0000"/>');
  });

  it('has no pieces where none has a font of its own', () => {
    const doc = inline('<r><t>more </t></r><r><t>text</t></r>');
    expect(doc.sheets[0]!.grid.cells[0]).toMatchObject({ inlineText: 'more text' });
    expect(doc.sheets[0]!.grid.cells[0]!.inlineRuns).toBeUndefined();
  });

  it('is the one a caller put in its place, and not in the pieces of the old', () => {
    const first = inline(RICH);
    const [sheet] = first.sheets;
    const cells = sheet!.grid.cells.map((cell) => ({ ...cell, inlineText: 'new' }));
    const changed = { ...first, sheets: [{ ...sheet!, grid: { ...sheet!.grid, cells } }] };
    expect(runsOnPage(changed)).toEqual([['new', false, '000000', 11]]);
    const xml = again(changed).part(SHEET);
    expect(xml).toContain('<is><t xml:space="preserve">new</t></is>');
    expect(xml).not.toContain('Last');
  });
});

describe('the palette of a workbook (§18.8.27)', () => {
  it('is its own again, and a colour that goes by a number still does', () => {
    const own = Array.from({ length: 64 }, (_, i) => (i === 12 ? '123456' : '00FF00'));
    const first = readXlsxToSheetDoc(
      book((parts) => ({
        'xl/styles.xml':
          `<styleSheet xmlns="${MAIN}"><fonts count="1"><font><sz val="11"/><color indexed="12"/>` +
          '<name val="Arial"/><family val="2"/></font></fonts><fills count="1"><fill><patternFill/></fill></fills>' +
          '<borders count="1"><border/></borders><cellXfs count="1"><xf/></cellXfs><colors><indexedColors>' +
          `${own.map((hex) => `<rgbColor rgb="00${hex}"/>`).join('')}</indexedColors></colors></styleSheet>`,
        [SHEET]: parts[SHEET]!.replace(
          '<sheetData>',
          '<sheetPr><tabColor indexed="12"/></sheetPr><sheetData>',
        ),
      })),
    );
    expect(first.sheets[0]!.grid.tabColor).toBe('123456');
    const { second, part } = again(first);
    expect(first.styles.fonts[0]).toMatchObject({ colorHex: '123456', family: 2 });
    expect(second.styles.palette).toEqual(first.styles.palette);
    expect(second.styles.fonts).toEqual(first.styles.fonts);
    expect(part('xl/styles.xml')).toContain('<color indexed="12"/>');
  });
});

describe('where cells lead (§18.3.1.47)', () => {
  const linked = (): SheetDoc =>
    readXlsxToSheetDoc(
      book((parts) => ({
        [SHEET]: parts[SHEET]!.replace(
          '</worksheet>',
          '<hyperlinks><hyperlink ref="A1:B2" r:id="rIdWeb" location="part" tooltip="to &quot;it&quot;" display="web"/>' +
            '<hyperlink ref="C3" location="\'Other one\'!A1" display="here"/><hyperlink ref="D4" r:id="rIdNone"/></hyperlinks></worksheet>',
        ).replace('<worksheet ', `<worksheet xmlns:r="${OFFICE}" `),
        'xl/worksheets/_rels/sheet1.xml.rels':
          '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
          `<Relationship Id="rIdWeb" Type="${OFFICE}/hyperlink" Target="https://example.com/?a=1&amp;b=2" TargetMode="External"/></Relationships>`,
      })),
    );

  it('is written with what is said of it', () => {
    const first = linked();
    const { second, part } = again(first);
    expect(second.sheets[0]!.hyperlinks).toEqual(first.sheets[0]!.hyperlinks);
    expect(part(SHEET)).toContain(
      '<hyperlinks><hyperlink ref="A1:B2" r:id="rIdLink1" location="part" tooltip="to &quot;it&quot;" display="web"/>' +
        '<hyperlink ref="C3" location="\'Other one\'!A1" display="here"/></hyperlinks>',
    );
    expect(part('xl/worksheets/_rels/sheet1.xml.rels')).toContain(
      'Target="https://example.com/?a=1&amp;b=2" TargetMode="External"',
    );
  });

  it('is what the tree says now: a link taken out is gone, one put in is there', () => {
    const first = linked();
    const ref = { startRow: 5, startColumn: 0, endRow: 5, endColumn: 0 };
    const { part } = again({
      ...first,
      sheets: [{ ...first.sheets[0]!, hyperlinks: [{ ref, url: 'mailto:a@example.com' }] }],
    });
    expect(part(SHEET)).toContain(
      '<hyperlinks><hyperlink ref="C3" location="\'Other one\'!A1" display="here"/><hyperlink ref="A6" r:id="rIdLink1"/></hyperlinks>',
    );
  });

  it('is written from an .xls', () => {
    const { second } = again(
      readXlsToSheetDoc(
        buildXls({
          sheets: [
            {
              name: 'S',
              records: [
                numberRec(0, 0, 1),
                hlinkRec({
                  firstRow: 0,
                  lastRow: 0,
                  firstCol: 0,
                  lastCol: 0,
                  url: 'https://example.com/',
                }),
              ],
            },
          ],
        }),
      ),
    );
    expect(second.sheets[0]!.hyperlinks?.map((h) => h.url)).toEqual(['https://example.com/']);
  });

  const plain = (count: number, where: string) => ({
    severity: 'degraded',
    feature: 'hyperlinks',
    detail: `${count} link(s) whose target has a disallowed scheme are written as plain text`,
    where,
  });

  it('is nowhere that runs something: the words stay, and one loss tells of the sheet’s links', () => {
    const first = linked();
    const [sheet] = first.sheets;
    const at = (row: number) => ({ startRow: row, startColumn: 0, endRow: row, endColumn: 0 });
    const [web] = sheet!.hyperlinks!;
    const { losses, part } = again({
      ...first,
      sheets: [
        {
          ...sheet!,
          hyperlinks: [
            { ...web!, url: 'javascript://run()' },
            { ref: at(5), url: 'ms-msdt:/id' },
            { ref: at(6), url: 'other%20book.xlsx' },
            { ref: at(7), url: 'C:\\files\\a.xlsx' },
            { ref: at(8), url: 'file:///srv/a.xlsx' },
          ],
        },
      ],
    });
    expect(losses).toEqual([plain(2, `sheet "${sheet!.name}"`)]);
    expect(part(SHEET)).toContain(
      '<hyperlinks><hyperlink ref="C3" location="\'Other one\'!A1" display="here"/><hyperlink ref="A7" r:id="rIdLink1"/>' +
        '<hyperlink ref="A8" r:id="rIdLink2"/><hyperlink ref="A9" r:id="rIdLink3"/></hyperlinks>',
    );
    expect(part('xl/worksheets/_rels/sheet1.xml.rels')).not.toMatch(/javascript|msdt/);
  });

  it('is nowhere that runs something from an .xls either', () => {
    const cells = { firstRow: 0, lastRow: 0, firstCol: 0, lastCol: 0, url: 'javascript:run()' };
    const { second, losses, part } = again(
      readXlsToSheetDoc(
        buildXls({ sheets: [{ name: 'S', records: [numberRec(0, 0, 1), hlinkRec(cells)] }] }),
      ),
    );
    expect(second.sheets[0]!.hyperlinks ?? []).toEqual([]);
    expect(second.sheets[0]!.grid.cells[0]!.rawValue).toBe('1');
    expect(part(SHEET)).not.toContain('<hyperlinks');
    expect(losses).toEqual([plain(1, 'sheet "S"')]);
  });
});

describe('the validations of Office 2010 ([MS-XLSX] §2.6.9)', () => {
  it('are read, and written where they stood', () => {
    const first = readXlsxToSheetDoc(
      book((parts) => ({
        [SHEET]: parts[SHEET]!.replace(
          '</worksheet>',
          '<extLst><ext uri="{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main">' +
            '<x14:dataValidations count="1" xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main">' +
            '<x14:dataValidation type="list" allowBlank="1" showErrorMessage="1" error="no &lt;such&gt;"><x14:formula1><xm:f>Lists!$A$1:$A$9</xm:f></x14:formula1>' +
            '<xm:sqref>B2:B9 D2</xm:sqref></x14:dataValidation></x14:dataValidations></ext></extLst></worksheet>',
        ),
      })),
    );
    const { second, part } = again(first);
    expect(first.sheets[0]!.grid.dataValidations).toBeUndefined();
    expect(first.sheets[0]!.grid.extendedValidations).toEqual([
      expect.objectContaining({ type: 'list', formula1: 'Lists!$A$1:$A$9', error: 'no <such>' }),
    ]);
    expect(second.sheets[0]!.grid.extendedValidations).toEqual(
      first.sheets[0]!.grid.extendedValidations,
    );
    expect(part(SHEET)).toContain(
      '<x14:formula1><xm:f>Lists!$A$1:$A$9</xm:f></x14:formula1><xm:sqref>B2:B9 D2</xm:sqref>',
    );
  });
});
