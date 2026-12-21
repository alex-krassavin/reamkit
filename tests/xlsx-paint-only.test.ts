// A sheet that holds no value, only cells with a fill or a rule, prints as
// Excel for Mac prints it: every painted cell, white as much as any colour,
// across and down as many pages as they take. Our probes x9a7 and x9a8 (B3:F80
// filled white, nothing else) print two pages, x9a10 and x9a11 (B3:Z20 filled
// white and yellow) three across, x9a12 (B3:CV10) twelve across and x9a13
// (B3:C700) fourteen down; we printed nothing of the white ones, and of the
// coloured only what one page's width and 512 rows held. Cells that hold a font and
// nothing that paints print nothing (x9a9). tdf130959.xlsx is such a sheet:
// B3:Q1003 filled white under one picture.

import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildXlsx } from './fixtures/build-xlsx';
import type { XlsxCellSpec, XlsxValue } from './fixtures/build-xlsx';
import { Ream } from '@/core/converter/ream';
import { flowRenderOptions } from '@/core/converter/project';
import { FontRegistry } from '@/core/font';
import { layoutStyledDocument } from '@/layout/styled-layout';

const FONTS = {
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
  bold: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Bold.ttf')),
};

// Styles: 1 a white solid fill, 2 a yellow one, 3 a bold font and no paint.
const STYLES = `
  <fonts count="2"><font><sz val="11"/><name val="Arial"/></font><font><b/><sz val="11"/><name val="Arial"/></font></fonts>
  <fills count="4">
    <fill><patternFill patternType="none"/></fill>
    <fill><patternFill patternType="gray125"/></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFFFFFFF"/><bgColor indexed="64"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFFFFF99"/><bgColor indexed="64"/></patternFill></fill>
  </fills>
  <borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>
  <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
  <cellXfs count="4">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
    <xf numFmtId="0" fontId="0" fillId="2" borderId="0" xfId="0" applyFill="1"/>
    <xf numFmtId="0" fontId="0" fillId="3" borderId="0" xfId="0" applyFill="1"/>
    <xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/>
  </cellXfs>`;

/**
 * Rows 1 to `lastRow` (1-based), blank cells of style `s` from column B to
 * column `lastCol` (0-based) on rows 3 and on.
 */
function painted(
  lastRow: number,
  lastCol: number,
  s: number,
): Array<Array<XlsxValue | XlsxCellSpec>> {
  return Array.from({ length: lastRow }, (_, r) =>
    r < 2
      ? []
      : Array.from({ length: lastCol + 1 }, (__, c) =>
          c === 0 ? null : { value: null, styleIndex: s },
        ),
  );
}

/** How many pages a workbook of these sheets lays out on. */
function pages(sheets: ReadonlyArray<Array<Array<XlsxValue | XlsxCellSpec>>>): number {
  const flow = Ream.parse(
    buildXlsx({
      sheets: sheets.map((rows, i) => ({ name: `S${String(i + 1)}`, rows })),
      stylesXml: STYLES,
    }),
  ).flow;
  return layoutStyledDocument(flow.body, {
    registry: FontRegistry.fromBytes(FONTS),
    ...flowRenderOptions(flow),
  }).pages.length;
}

describe('a sheet of painted cells and no value', () => {
  it('prints its white cells down as many pages as they take', () => {
    // B3:F80, 78 rows of 15 pt, two pages.
    expect(pages([painted(80, 5, 1)])).toBe(2);
  });

  it('prints them across as many pages as they take, white or coloured', () => {
    // B3:Z20: 25 columns, three pages wide.
    expect(pages([painted(20, 25, 1)])).toBe(3);
    expect(pages([painted(20, 25, 2)])).toBe(3);
  });

  it('prints them past the reach that bounds paint beyond a value', () => {
    // B3:CV10, 99 columns: x9a12 prints twelve pages across in Excel.
    expect(pages([painted(10, 99, 2)])).toBe(12);
    // B3:C700: x9a13 prints fourteen pages down, its rows at 14 pt where we
    // set them at the 15 the file asks, so fifteen here; capped at 512 rows
    // it was eleven.
    expect(pages([painted(700, 2, 1)])).toBe(15);
  });

  it('is a sheet that prints beside one that holds a value', () => {
    expect(pages([painted(20, 5, 1), [['a value']]])).toBe(2);
  });

  it('prints nothing for cells that only hold a font', () => {
    expect(pages([painted(80, 5, 3), [['a value']]])).toBe(1);
  });
});
