// The rows of a worksheet in HTML are as high as the sheet says, or its drawings
// stand beside other rows than theirs. Measured in Chrome over the corpus; here the
// markup that does it.

import { describe, expect, it } from 'vitest';

import { buildXlsx } from './fixtures/build-xlsx';
import { buildDocxFromBody } from './fixtures/build-docx';
import type { XlsxBuilderOptions } from './fixtures/build-xlsx';
import { Ream } from '@/core/converter/ream';

const [PLAIN, WRAPS, BIG, RAISED] = [0, 1, 2, 3];
const STYLES =
  '<numFmts count="1"><numFmt numFmtId="164" formatCode="* 0"/></numFmts>' +
  '<fonts count="3"><font><sz val="8"/><name val="Arial"/></font>' +
  '<font><sz val="10"/><name val="Arial"/></font><font><sz val="36"/><name val="Arial"/></font></fonts>' +
  '<fills count="1"><fill/></fills><borders count="1"><border/></borders>' +
  '<cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="4"><xf/>' +
  '<xf fontId="1" applyFont="1" applyAlignment="1"><alignment wrapText="1"/></xf>' +
  '<xf fontId="2" applyFont="1"/><xf numFmtId="164" applyNumberFormat="1"/></cellXfs>';
const LONG = 'one two three four five six seven eight nine ten eleven twelve';

const htmlOf = async (bytes: Uint8Array): Promise<string> =>
  new TextDecoder().decode(await Ream.parse(bytes).convert('html'));
const sheetHtml = (sheet: XlsxBuilderOptions): Promise<string> =>
  htmlOf(buildXlsx({ stylesXml: STYLES, ...sheet }));
const held = (heightPt: number) => [{ row: 0, heightPt, customHeight: true }];
/** What the cell with a text is written as, from its box to its end. */
const cellOf = (html: string, text: string): string =>
  html.split('<td').find((cell) => cell.includes(text))!;

describe('the rows of a worksheet in HTML', () => {
  it('have no line higher than their smallest letters ask for', async () => {
    const html = await sheetHtml({
      rows: [
        [
          { value: 'small', styleIndex: PLAIN },
          { value: 'ten', styleIndex: WRAPS },
        ],
      ],
    });
    expect(html).toMatch(/<table style="[^"]*font-size:8pt">/u);
  });

  it('cut a text that wraps at whole lines where they are of a height of their own', async () => {
    // Of 36pt half a printed gridline's worth goes on either side.
    const html = await sheetHtml({
      rows: [[{ value: LONG, styleIndex: WRAPS }]],
      rowHeights: held(36),
    });
    expect(cellOf(html, LONG)).toContain('<div class="cut" style="max-height:30pt">');
    expect(html).toContain('.sheet .cut{overflow:hidden;overflow:visible clip}');
  });

  it('cut it at the height Excel lets a row grow to where they are not', async () => {
    const html = await sheetHtml({ rows: [[{ value: LONG.repeat(60), styleIndex: WRAPS }]] });
    expect(cellOf(html, LONG)).toContain('max-height:400pt');
  });

  it('do not grow for a text over merged cells', async () => {
    const html = await sheetHtml({
      rows: [[{ value: LONG, styleIndex: WRAPS }], ['']],
      mergeRefs: ['A1:A2'],
    });
    expect(cellOf(html, LONG)).toMatch(/rowspan="2".*max-height:20pt/su);
  });

  it('tell a line too tall for them how high it may be', async () => {
    const html = await sheetHtml({
      rows: [[{ value: 'BIG', styleIndex: BIG }]],
      rowHeights: held(20),
    });
    expect(cellOf(html, 'BIG')).toMatch(/<p style="line-height:19(\.\d+)?pt">/u);
    expect(cellOf(html, 'BIG')).not.toContain('class="cut"');
  });

  it('are not raised by what repeats to fill a cell, by a button or a raised letter', async () => {
    const html = await sheetHtml({
      rows: [[{ value: 5, styleIndex: RAISED }]],
      rowHeights: held(6),
      dataValidationsXml:
        '<dataValidations count="1"><dataValidation type="list" sqref="A1">' +
        '<formula1>"5,6"</formula1></dataValidation></dataValidations>',
    });
    expect(html).toMatch(/\.nf-fill\{[^}]*height:1\.2em;margin:-0\.1em 0/u);
    expect(html).toContain('<svg width="7" height="7" viewBox="0 0 13 13"');
    expect(html).toContain('.sheet sup,.sheet sub{line-height:0}');
  });

  it('have a word too long for its column broken, and its lines counted', async () => {
    const word = 'a'.repeat(30);
    const html = await sheetHtml({
      rows: [[{ value: `to ${word}`, styleIndex: WRAPS }, 'next']],
      columns: [{ min: 1, max: 1, widthChars: 8 }],
      rowHeights: held(45),
    });
    expect(html).toContain('.sheet table{overflow-wrap:break-word}');
    // At ten points a letter the 330 of them are eight columns' width: fifteen lines at most.
    expect(cellOf(html, word)).toContain('max-height:40pt');
  });

  it('leave the tables of a document as they were', async () => {
    const cell = (xml: string): string => `<w:tc><w:p>${xml}</w:p></w:tc>`;
    const html = await htmlOf(
      buildDocxFromBody(
        '<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="900"/><w:gridCol w:w="900"/></w:tblGrid><w:tr>' +
          `<w:trPr><w:trHeight w:val="200" w:hRule="exact"/></w:trPr>${cell('')}` +
          `${cell(`<w:r><w:t>${LONG}</w:t></w:r>`)}</w:tr></w:tbl>`,
      ),
    );
    expect(html).toContain('&nbsp;');
    expect(html).not.toMatch(/class="cut"|\.cut\{|<table[^>]*font-size/u);
  });
});
