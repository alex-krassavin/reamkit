// Words of a workbook in a symbol font: a Wingdings `ü` is a tick, in a cell, a note and a
// text box, on a page and in words; a written .xlsx has the font's own codes again.

import { describe, expect, it } from 'vitest';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';

import {
  buildXls,
  fontRec,
  labelSstRec,
  msoDrawingShapesRec,
  txoRecs,
  xfRec,
} from './fixtures/build-xls';
import { ARIMO } from './fixtures/arimo';
import { buildXlsx } from './fixtures/build-xlsx';
import type { Run } from '@/core/document-model';
import type { SheetDoc } from '@/core/ir/sheet';
import { Ream } from '@/index';
import { projectSheetDoc } from '@/excel/sheet-to-flow';
import { readXlsToSheetDoc } from '@/excel/xls/biff-reader';
import { readXlsxToSheetDoc } from '@/excel/xlsx-reader';
import { writeXlsx } from '@/excel/xlsx-writer';

const FACES = ['Calibri', 'Wingdings', 'Symbol', 'Webdings', 'Wingdings 2', 'Wingdings 3'];
const stylesXml =
  `<fonts count="${FACES.length}">` +
  FACES.map((name) => `<font><sz val="11"/><name val="${name}"/></font>`).join('') +
  '</fonts><fills count="1"><fill/></fills><borders count="1"><border/></borders>' +
  `<cellXfs count="${FACES.length}">` +
  FACES.map((_, i) => `<xf fontId="${i}" fillId="0" borderId="0"/>`).join('') +
  '</cellXfs>';
const CODE = String.fromCharCode(0xf0fc); // Wingdings' tick by the code the font has it at

/** What each cell of the first row shows, by its runs. */
function shown(doc: SheetDoc): Array<Array<Run>> {
  const table = projectSheetDoc(doc).body.find((el) => el.kind === 'table');
  if (table?.kind !== 'table') throw new Error('expected a grid');
  return table.table.rows[0]!.cells.map(({ content: [first] }) =>
    first?.kind === 'paragraph' ? [...first.paragraph.runs] : [],
  );
}
const words = (doc: SheetDoc): Array<string> =>
  shown(doc).map((runs) => runs.map((run) => run.text).join(''));

describe('a cell in a symbol font', () => {
  const book = buildXlsx({
    stylesXml,
    rows: [
      [
        { value: `üû l${CODE}`, styleIndex: 1 },
        { value: 'ab', styleIndex: 2 },
        { value: 'a', styleIndex: 3 },
        { value: 'P', styleIndex: 4 },
        { value: 'pq', styleIndex: 5 },
        { value: 'ü', styleIndex: 0 },
        { value: 1, styleIndex: 1 },
      ],
    ],
  });

  it('shows what the font draws', () => {
    expect(words(readXlsxToSheetDoc(book))).toEqual(['✓🗶 ●✓', 'αβ', '✔', '🗸', '▲▼', 'ü', '🗁']);
  });

  it('has the letters and the digits of Times where the font is Symbol', () => {
    const doc = readXlsxToSheetDoc(
      buildXlsx({
        stylesXml,
        rows: [
          [
            { value: 'a', styleIndex: 2 },
            { value: 12, styleIndex: 2 },
            { value: 'ü', styleIndex: 1 },
          ],
        ],
        headerFooter: { oddHeader: '&C&"Symbol,Regular"a' },
      }),
    );
    const faces = shown(doc).map(([run]) => [run?.text, run?.properties.fontFamily?.ascii]);
    expect(faces).toEqual([
      ['α', 'Times New Roman'],
      ['12', 'Times New Roman'],
      ['✓', 'Wingdings'],
    ]);
    const [header] = [...(projectSheetDoc(doc).headersFooters?.values() ?? [])].flat();
    expect(header).toMatchObject({
      paragraph: {
        runs: [{ text: 'α', properties: { fontFamily: { ascii: 'Times New Roman' } } }],
      },
    });
  });

  it('says so in a PDF and in Markdown', async () => {
    const source = Ream.parse(book);
    const { losses } = await source.convertWithReport('pdf', { fonts: ARIMO });
    // Arimo has no ticks: it is asked for the characters, not for the font's own codes.
    expect(losses.map(({ detail }) => detail)).toEqual([
      expect.stringContaining('has a glyph for U+2713, U+1F5F6, U+2714, U+1F5F8, U+1F5C1;'),
    ]);
    const text = strFromU8(await source.convert('md'));
    expect(text).toContain('✓🗶 ●✓');
  });

  it('has the font’s own codes in a written .xlsx', () => {
    const doc = readXlsxToSheetDoc(book);
    expect(readXlsxToSheetDoc(writeXlsx(doc).bytes).sharedStrings).toEqual(doc.sharedStrings);
  });

  it('may have a piece of its text alone in it', () => {
    const doc = readXlsxToSheetDoc(
      buildXlsx({
        rows: [['x']],
        sharedStringsXml:
          '<si><r><t xml:space="preserve">Done </t></r><r><rPr><rFont val="Wingdings"/></rPr><t>ü</t></r>' +
          '<r><rPr><rFont val="Arial"/></rPr><t>ü</t></r></si>',
      }),
    );
    expect(shown(doc)[0]!.map((run) => [run.text, run.writtenAs])).toEqual([
      ['Done ', undefined],
      ['✓', 'ü'],
      ['ü', undefined],
    ]);
  });

  it('is read so in an .xls', () => {
    const doc = readXlsToSheetDoc(
      buildXls({
        sst: ['ü'],
        styleRecords: [fontRec({ name: 'Wingdings' }), xfRec({})],
        sheets: [{ name: 'S', records: [labelSstRec(0, 0, 0)] }],
      }),
    );
    expect(words(doc)).toEqual(['✓']);
  });
});

it('a note shows what a symbol font draws', () => {
  const parts = unzipSync(
    buildXlsx({
      rows: [['a']],
      pageSetup: { cellComments: 'asDisplayed' },
      comments: [{ ref: 'A1', author: 'A', text: 'x', shownAnchor: '1, 0, 1, 0, 4, 0, 6, 0' }],
    }),
  );
  const name = 'xl/comments1.xml';
  const rich = '<r><rPr><sz val="9"/><rFont val="Wingdings"/></rPr><t>ü</t></r>';
  const xml = strFromU8(parts[name]!).replace(/<text>.*<\/text>/s, `<text>${rich}</text>`);
  parts[name] = strToU8(xml);
  const { body } = projectSheetDoc(readXlsxToSheetDoc(zipSync(parts)));
  expect(JSON.stringify(body)).toContain('"text":"✓"');
});

describe('the words of a text box in a symbol font', () => {
  const run = (text: string, faces: string): string =>
    `<a:r><a:rPr lang="en-US">${faces}</a:rPr><a:t>${text}</a:t></a:r>`;
  const at = (tag: string, n: number): string =>
    `<xdr:${tag}><xdr:col>${n}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${n}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:${tag}>`;
  const box =
    `<xdr:twoCellAnchor>${at('from', 1)}${at('to', 6)}<xdr:sp macro=""><xdr:nvSpPr>` +
    '<xdr:cNvPr id="2" name="Box"/><xdr:cNvSpPr txBox="1"/></xdr:nvSpPr><xdr:spPr>' +
    '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr><xdr:txBody><a:bodyPr/><a:lstStyle/><a:p>' +
    run('Done ', '') +
    run('ü', '<a:latin typeface="Wingdings"/>') +
    run(CODE, '<a:latin typeface="Arial"/><a:sym typeface="Wingdings"/>') +
    '</a:p></xdr:txBody></xdr:sp><xdr:clientData/></xdr:twoCellAnchor>';
  const doc = readXlsxToSheetDoc(buildXlsx({ rows: [['a']], sheetShape: { rawAnchorXml: box } }));
  const drawingOf = (from: SheetDoc): string =>
    strFromU8(unzipSync(writeXlsx(from).bytes)['xl/drawings/drawing1.xml']!);

  it('are its codes again in a written .xlsx, in the font they were in', () => {
    expect(JSON.stringify(doc.sheets[0]!.shapes)).toContain('"text":"✓"');
    const drawing = drawingOf(doc);
    expect(drawing).toContain('<a:latin typeface="Wingdings"/></a:rPr><a:t>ü</a:t>');
    expect(drawing).toContain(
      `<a:latin typeface="Arial"/><a:sym typeface="Wingdings"/></a:rPr><a:t>${CODE}</a:t>`,
    );
  });

  it('are the words a caller put in their place', () => {
    const changed = JSON.parse(
      JSON.stringify(doc.sheets[0]!.shapes).replaceAll('"text":"✓"', '"text":"yes"'),
    ) as (typeof doc.sheets)[0]['shapes'];
    const drawing = drawingOf({ ...doc, sheets: [{ ...doc.sheets[0]!, shapes: changed! }] });
    expect(drawing.match(/<a:t>yes<\/a:t>/g)).toHaveLength(2);
    expect(drawing).not.toContain('ü');
  });

  it('are read so in an .xls', () => {
    const drawing = msoDrawingShapesRec([{ shapeType: 202, hasText: true }]);
    const read = readXlsToSheetDoc(
      buildXls({
        styleRecords: [fontRec({ name: 'Arial' }), fontRec({ name: 'Wingdings' }), xfRec({})],
        sheets: [
          {
            name: 'S',
            records: [
              drawing,
              ...txoRecs('ok l', {
                runs: [
                  [0, 0],
                  [3, 1],
                ],
              }),
            ],
          },
        ],
      }),
    );
    const said = JSON.stringify(read.sheets[0]!.shapes);
    expect(said).toContain('"text":"●"');
    expect(drawingOf(read)).toContain('<a:latin typeface="Wingdings"/></a:rPr><a:t>l</a:t>');
  });
});
