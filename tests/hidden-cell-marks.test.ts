// §17.4.20 `w:hideMark` — a cell that hides its end-of-cell mark asks its row for no height
// when it is empty. Word counts one all the same: the mark of the document's very first cell
// (our probes trv15, trw15 and trx15, Word for Mac). An empty paragraph over the one with the
// mark counts like any other (trz15). LibreOffice hides the marks of a row of nothing else.

import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import type { TextLineItem } from '@/layout/page-doc';
import { flowRenderOptions } from '@/core/converter/project';
import { Ream } from '@/core/converter/ream';
import { FontRegistry } from '@/core/font';
import { layoutStyledDocument } from '@/layout/styled-layout';

const FONTS = {
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
};

/** A paragraph whose line is exactly so many points high. */
const said = (text: string, high = 12): string =>
  `<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="${high * 20}" w:lineRule="exact"/></w:pPr>` +
  `${text && `<w:r><w:rPr><w:sz w:val="16"/></w:rPr><w:t>${text}</w:t></w:r>`}</w:p>`;
const cell = (high: number, text = '', over = ''): string =>
  `<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/><w:hideMark/></w:tcPr>${over}${said(text, high)}</w:tc>`;
/** Rows of two cells whose marks stand on lines so high, no rules and no margins. */
const table = (...rows: ReadonlyArray<string>): string =>
  '<w:tbl><w:tblPr><w:tblW w:w="4000" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr>' +
  `<w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>` +
  `${rows.map((cells) => `<w:tr>${cells}</w:tr>`).join('')}</w:tbl>`;
const HIDDEN = cell(20) + cell(30);
/** A square of 5 points, in line. */
const DOT =
  '<w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="63500" cy="63500"/>' +
  '<wp:docPr id="1" name="Dot"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
  '<pic:pic><pic:nvPicPr><pic:cNvPr id="1" name="Dot"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rId1"/>' +
  '<a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="63500" cy="63500"/></a:xfrm>' +
  '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing>';
const PNG = Uint8Array.from(
  Buffer.from(
    'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==',
    'base64',
  ),
);

/** How far the words marked so stand under the first line of a page without a table. */
const down = (
  body: string,
  word: string,
  layoutProfile: 'word' | 'libreoffice' = 'word',
): number => {
  const lines = (xml: string): ReadonlyArray<TextLineItem> => {
    const { flow } = Ream.parse(
      buildDocxFromBody(xml, {
        images: { rId1: { contentType: 'image/png', bytes: PNG, extension: 'png' } },
      }),
    );
    const { pages } = layoutStyledDocument(flow.body, {
      registry: FontRegistry.fromBytes(FONTS),
      ...flowRenderOptions(flow),
      layoutProfile,
    });
    return pages[0]!.commands.filter((i): i is TextLineItem => i.type === 'line');
  };
  const at = (xml: string, of: string): number =>
    lines(xml).find((l) => l.line.tokens.some((t) => t.kind === 'text' && t.text === of))!
      .baselineY;
  return at(body, word) - at(said('zero'), 'zero');
};

describe('a table whose cells hide their marks', () => {
  it('has no height after a line of text', () => {
    expect(down(said('one') + table(HIDDEN, HIDDEN) + said('two'), 'two')).toBeCloseTo(12, 6);
  });

  it('gives the first row of a document the line of its first cell’s mark', () => {
    expect(down(table(HIDDEN, HIDDEN) + said('two'), 'two')).toBeCloseTo(20, 6);
    // The mark beside it counts for nothing, nor does one of a second table or under text.
    expect(down(table(cell(8) + cell(30)) + said('two'), 'two')).toBeCloseTo(8, 6);
    expect(down(table(cell(20, '', said('one')) + cell(30)) + said('two'), 'two')).toBeCloseTo(
      12,
      6,
    );
    expect(down(table(HIDDEN) + said('one') + table(HIDDEN) + said('two'), 'two')).toBeCloseTo(
      32,
      6,
    );
  });

  it('gives it none for LibreOffice', () => {
    expect(down(table(HIDDEN, HIDDEN) + said('two'), 'two', 'libreoffice')).toBeCloseTo(0, 6);
  });

  it('leaves out the mark alone, not the empty paragraphs over it', () => {
    const under = (cells: string, layoutProfile?: 'libreoffice'): number =>
      down(said('one') + table(cells) + said('two'), 'two', layoutProfile) - 12;
    const text = said('a');
    expect(under(cell(20, '', text) + cell(30))).toBeCloseTo(12, 6);
    expect(under(cell(20, '', said('', 16)) + cell(30))).toBeCloseTo(16, 6);
    expect(under(cell(12, 'b', said('', 16)) + cell(30))).toBeCloseTo(28, 6);
    // LibreOffice counts every mark of a row that holds more than marks.
    expect(under(cell(20, '', text) + cell(30), 'libreoffice')).toBeCloseTo(32, 6);
    expect(under(cell(12, 'b') + cell(30), 'libreoffice')).toBeCloseTo(30, 6);
    expect(under(HIDDEN, 'libreoffice')).toBeCloseTo(0, 6);
    // …and of one with a cell merged over rows.
    const [from, on] = ['restart', 'continue'].map((kind) =>
      HIDDEN.replace('<w:hideMark/>', `<w:vMerge w:val="${kind}"/><w:hideMark/>`),
    );
    const merged = (layoutProfile?: 'libreoffice'): number =>
      down(said('one') + table(from!, on!) + said('two'), 'two', layoutProfile) - 12;
    expect(merged('libreoffice')).toBeCloseTo(60, 6);
    expect(merged()).toBeCloseTo(0, 6);
  });

  it('counts a last paragraph that holds a tab or a picture', () => {
    const high = (run: string): number => {
      const last = said('').replace('</w:pPr>', `</w:pPr><w:r>${run}</w:r>`);
      return down(
        said('one') +
          table(cell(12, 'over').replace('</w:tc>', `${last}</w:tc>`) + cell(30)) +
          said('two'),
        'two',
      );
    };
    expect(high('')).toBeCloseTo(24, 6);
    expect(high('<w:tab/>')).toBeCloseTo(36, 6);
    expect(high(DOT)).toBeCloseTo(36, 6);
  });
});
