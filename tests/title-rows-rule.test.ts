// A rule between two rows is the lower one's to draw, and the row under a sheet's
// title rows stands on the first page alone: where a later page repeats the titles
// the row that opens it has their rule to draw. tdf113271.xlsx and three more
// workbooks lost the line under their headings from the second page on.

import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildXlsx } from './fixtures/build-xlsx';
import type { XlsxCellSpec } from './fixtures/build-xlsx';
import type { BorderItem } from '@/layout/page-doc';
import { flowRenderOptions } from '@/core/converter/project';
import { FontRegistry } from '@/core/font';
import { projectSheetDoc } from '@/excel/sheet-to-flow';
import { readXlsxToSheetDoc } from '@/excel/xlsx-reader';
import { layoutStyledDocument } from '@/layout/styled-layout';

const FONTS = {
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Arimo-Regular.ttf')),
};

const XF = { plain: 0, thinBelow: 1, thickBelow: 2, thinOver: 3, thickOver: 4 };
const STYLES =
  '<fonts count="1"><font><sz val="11"/><name val="Arial"/></font></fonts>' +
  '<fills count="1"><fill/></fills><borders count="5"><border/>' +
  '<border><bottom style="thin"/></border><border><bottom style="thick"/></border>' +
  '<border><top style="thin"/></border><border><top style="thick"/></border></borders>' +
  '<cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="5"><xf/>' +
  [1, 2, 3, 4].map((id) => `<xf borderId="${String(id)}" applyBorder="1"/>`).join('') +
  '</cellXfs>';

type Row = ReadonlyArray<number>;

/** Six rows by three columns, two of them titles, cut after the fourth: the rules of each page. */
function rulesOf(
  styles: Record<number, Row>,
  merges: ReadonlyArray<string> = [],
): Array<Array<string>> {
  const rows = Array.from({ length: 6 }, (_, r) =>
    Array.from(
      { length: 3 },
      (_cell, c): XlsxCellSpec => ({
        value: `${String(r)}${String(c)}`,
        styleIndex: styles[r]?.[c] ?? 0,
      }),
    ),
  );
  const flow = projectSheetDoc(
    readXlsxToSheetDoc(
      buildXlsx({
        sheets: [{ name: 'S', rows, mergeRefs: [...merges], rowBreaks: [4] }],
        stylesXml: STYLES,
        definedNames: [{ name: '_xlnm.Print_Titles', localSheetId: 0, value: 'S!$1:$2' }],
      }),
    ),
    { textRooms: true },
  );
  const laid = layoutStyledDocument(flow.body, {
    ...flowRenderOptions(flow),
    registry: FontRegistry.fromBytes(FONTS),
  });
  return laid.pages.map(({ commands }) => {
    const rules = commands.filter((c): c is BorderItem => c.type === 'border');
    return rules.map(
      ({ x, width, borderSizePt }) =>
        `${x.toFixed(0)}-${(x + width).toFixed(0)} ${borderSizePt.toFixed(1)}`,
    );
  });
}

describe('the rule under title rows a page repeats', () => {
  it('stands on every page', () => {
    const [first, second] = rulesOf({ 1: [XF.thinBelow, XF.thinBelow, XF.plain] });
    expect(first).toHaveLength(2);
    expect(second).toEqual(first);
  });

  it('stands over a merged cell on the columns that have it', () => {
    const [first, second] = rulesOf({ 1: [XF.thinBelow, XF.plain, XF.thickBelow] }, [
      'A3:C3',
      'A5:C5',
    ]);
    expect(first).toHaveLength(2);
    expect(second).toEqual(first);
  });

  it('gives way to a heavier one of the row under it', () => {
    const titles = [XF.thinBelow, XF.thickBelow, XF.plain];
    const under = [XF.thickOver, XF.thinOver, XF.thinOver];
    const [first, second] = rulesOf({ 1: titles, 2: under, 4: under });
    expect(first).toHaveLength(3);
    expect(second).toEqual(first);
  });

  it('is not made up where a merge goes on under the titles', () => {
    const [first, second] = rulesOf(
      { 1: [XF.plain, XF.thinBelow, XF.plain], 2: [XF.thinBelow, XF.plain, XF.plain] },
      ['A2:A3'],
    );
    // The merge's own foot is a row further down, on the first page: its last cell's.
    expect(first).toHaveLength(2);
    expect(second).toEqual([first?.find((rule) => !rule.startsWith('50-'))]);
  });
});
