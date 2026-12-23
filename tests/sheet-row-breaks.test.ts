// A manual row break holds whatever lies above it: rows with nothing in them take
// their room, and a chart may stand over them. And cells that hold a format and
// nothing else do not make a sheet of drawings end on its first page.

import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildXlsx } from './fixtures/build-xlsx';
import type { XlsxCellSpec } from './fixtures/build-xlsx';
import type { PageItem } from '@/layout/page-doc';
import { flowRenderOptions } from '@/core/converter/project';
import { FontRegistry } from '@/core/font';
import { projectSheetDoc } from '@/excel/sheet-to-flow';
import { readXlsxToSheetDoc } from '@/excel/xlsx-reader';
import { layoutStyledDocument } from '@/layout/styled-layout';

const FONTS = {
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Arimo-Regular.ttf')),
};

const XF = { plain: 0, bold: 1, below: 2, filled: 3 };
const STYLES =
  '<fonts count="2"><font><sz val="11"/><name val="Arial"/></font>' +
  '<font><b/><sz val="11"/><name val="Arial"/></font></fonts>' +
  '<fills count="3"><fill/><fill/><fill><patternFill patternType="solid">' +
  '<fgColor rgb="FFFFFF00"/></patternFill></fill></fills>' +
  '<borders count="2"><border/><border><bottom style="thin"/></border></borders>' +
  '<cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="4"><xf/>' +
  '<xf fontId="1" applyFont="1"/><xf borderId="1" applyBorder="1"/>' +
  '<xf fillId="2" applyFill="1"/></cellXfs>';

/** A red box over B to C, twenty points tall, its top on row `row` (from 0). */
const boxOnRow = (row: number): string =>
  `<xdr:oneCellAnchor><xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${String(row)}</xdr:row>` +
  '<xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:ext cx="900000" cy="254000"/>' +
  `<xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="${String(row + 2)}" name="Box"/><xdr:cNvSpPr/></xdr:nvSpPr>` +
  '<xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="900000" cy="254000"/></a:xfrm>' +
  '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>' +
  '<a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></xdr:spPr></xdr:sp><xdr:clientData/></xdr:oneCellAnchor>';

interface Sheet {
  /** The cells of column A that are written, by row from 0. */
  readonly cells: Readonly<Record<number, XlsxCellSpec | string>>;
  readonly breaks?: ReadonlyArray<number>;
  readonly boxes?: ReadonlyArray<number>;
}

/** The pages of a sheet of `rows` rows of fifteen points. */
function pagesOf(rows: number, { cells, breaks = [], boxes = [] }: Sheet): Array<Array<PageItem>> {
  const flow = projectSheetDoc(
    readXlsxToSheetDoc(
      buildXlsx({
        sheets: [
          {
            name: 'S',
            rows: Array.from({ length: rows }, (_, r) => [cells[r] ?? null]),
            ...(breaks.length > 0 ? { rowBreaks: [...breaks] } : {}),
          },
        ],
        stylesXml: STYLES,
        ...(boxes.length > 0 ? { sheetShape: { rawAnchorXml: boxes.map(boxOnRow).join('') } } : {}),
      }),
    ),
    { textRooms: true },
  );
  const laid = layoutStyledDocument(flow.body, {
    ...flowRenderOptions(flow),
    registry: FontRegistry.fromBytes(FONTS),
  });
  return laid.pages.map(({ commands }) => [...commands]);
}

const wordsOn = (page: ReadonlyArray<PageItem>): string =>
  page
    .flatMap((c) => (c.type === 'line' ? c.line.tokens : []))
    .map((t) => (t.kind === 'text' ? t.text : ''))
    .join('');
/** How many of the red boxes a page shows. */
const boxesOn = (page: ReadonlyArray<PageItem>): number =>
  page.filter((c) => JSON.stringify(c).includes('FF0000')).length;

describe('a manual row break', () => {
  it('ends a page whose rows hold nothing', () => {
    const pages = pagesOf(40, { cells: { 0: 'first', 39: 'last' }, breaks: [12, 24] });
    expect(pages.map(wordsOn)).toEqual(['first', '', 'last']);
  });

  it('ends a page that shows drawings alone', () => {
    const pages = pagesOf(40, {
      cells: { 0: 'first' },
      breaks: [12, 24],
      boxes: [2, 14, 16, 30],
    });
    expect(pages.map(boxesOn)).toEqual([1, 2, 1]);
  });

  it('leaves the rule under the row above it on that row’s page', () => {
    const rule = (page: ReadonlyArray<PageItem>): number =>
      page.filter((c) => c.type === 'border').length;
    const pages = pagesOf(40, {
      cells: { 0: 'first', 23: { value: null, styleIndex: XF.below }, 39: 'last' },
      breaks: [12, 24],
    });
    expect(pages.slice(0, 2).map(rule)).toEqual([0, 1]);
  });
});

describe('a column break', () => {
  it('gives way on a sheet fitted to its pages, as a row break does', () => {
    const flow = projectSheetDoc(
      readXlsxToSheetDoc(
        buildXlsx({
          sheets: [
            {
              name: 'S',
              rows: [Array.from({ length: 12 }, (_, c) => `c${String(c)}`)],
              columns: [{ min: 1, max: 12, widthChars: 13 }],
              colBreaks: [8],
              fitToPage: true,
              pageSetup: { fitToWidth: 2, fitToHeight: 1 },
            },
          ],
        }),
      ),
      { textRooms: true },
    );
    const tables = flow.body.flatMap((el) => (el.kind === 'table' ? [el.table.grid.length] : []));
    expect(tables).toHaveLength(2);
  });
});

describe('a sheet of drawings whose cells hold nothing', () => {
  it('prints down to the last drawing where they hold a format', () => {
    const bold = { value: null, styleIndex: XF.bold };
    const pages = pagesOf(3, { cells: { 0: bold, 1: bold, 2: bold }, boxes: [2, 70] });
    expect(pages.map(boxesOn)).toEqual([1, 1]);
  });

  it('prints down to the last drawing where they are filled', () => {
    const filled = { value: null, styleIndex: XF.filled };
    const pages = pagesOf(3, { cells: { 0: filled, 1: filled, 2: filled }, boxes: [2, 70] });
    expect(pages.map(boxesOn)).toEqual([1, 1]);
  });
});
