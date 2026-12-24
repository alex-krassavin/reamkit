// Which line a workbook's font draws under its letters: read from both kinds of file, drawn,
// and in an .xlsx written from either (§18.18.82 ST_UnderlineValues; [MS-XLS] §2.4.122).

import { describe, expect, it } from 'vitest';

import { buildXls, fontRec, labelSstRec, xfRec } from './fixtures/build-xls';
import { buildXlsx } from './fixtures/build-xlsx';
import type { BodyElement } from '@/core/document-model';
import type { Loss } from '@/core/ir/loss';
import type { SheetDoc } from '@/core/ir/sheet';

import { projectSheetDoc } from '@/excel/sheet-to-flow';
import { buildHeaderFooterContent } from '@/excel/header-footer';
import { readXlsToSheetDoc } from '@/excel/xls/biff-reader';
import { readXlsxToSheetDoc } from '@/excel/xlsx-reader';
import { writeXlsx } from '@/excel/xlsx-writer';

const KINDS = [
  { u: '<u/>', uls: 1, font: { underline: true }, drawn: 'single' },
  { u: '<u val="double"/>', uls: 2, font: { underlineStyle: 'double' }, drawn: 'double' },
  {
    u: '<u val="singleAccounting"/>',
    uls: 0x21,
    font: { underlineStyle: 'singleAccounting' },
    drawn: 'single',
  },
  {
    u: '<u val="doubleAccounting"/>',
    uls: 0x22,
    font: { underlineStyle: 'doubleAccounting' },
    drawn: 'double',
  },
  { u: '<u val="none"/>', uls: 0, font: {}, drawn: 'none' },
] as const;

const ofXlsx = (u: string): SheetDoc =>
  readXlsxToSheetDoc(
    buildXlsx({
      rows: [[{ value: 'x', styleIndex: 1 }]],
      stylesXml: `<fonts count="2"><font><sz val="11"/></font><font>${u}<sz val="11"/></font></fonts><fills count="1"><fill/></fills><borders count="1"><border/></borders><cellXfs count="2"><xf fontId="0"/><xf fontId="1" applyFont="1"/></cellXfs>`,
    }),
  );
const ofXls = (uls: number): SheetDoc => {
  const font = fontRec({ name: 'Arial' }).slice();
  font[4 + 10] = uls;
  return readXlsToSheetDoc(
    buildXls({
      sheets: [{ name: 'S', records: [labelSstRec(0, 0, 0, 1)] }],
      sst: ['x'],
      styleRecords: [fontRec({ name: 'Arial' }), font, xfRec({}), xfRec({ fontId: 1 })],
    }),
  );
};

/** The lines under the runs of the first table. */
const drawn = (doc: SheetDoc, losses: Array<Loss> = []): ReadonlyArray<string | undefined> => {
  const table = projectSheetDoc(doc, { losses }).body.find(({ kind }) => kind === 'table');
  const inCells = (blocks: ReadonlyArray<BodyElement>): ReadonlyArray<string | undefined> =>
    blocks.flatMap((b) =>
      b.kind === 'paragraph' ? b.paragraph.runs.map((r) => r.properties.underline) : [],
    );
  return table?.kind === 'table'
    ? table.table.rows.flatMap((r) => r.cells.flatMap((c) => inCells(c.content)))
    : [];
};
const fontOf = (doc: SheetDoc): object | undefined => {
  const [cell] = doc.sheets[0]!.grid.cells;
  return doc.styles.fonts[doc.styles.cellXfs[cell!.styleIndex ?? 0]!.fontId];
};

describe('the kinds of underline of a cell', () => {
  it.each(KINDS)('$u is read, drawn and written again', ({ u, uls, font, drawn: line }) => {
    for (const doc of [ofXlsx(u), ofXls(uls)]) {
      const { source: _, ...withoutSource } = doc;
      const again = readXlsxToSheetDoc(writeXlsx(withoutSource).bytes);
      for (const one of [doc, again]) {
        expect(drawn(one)).toEqual([line]);
        expect(fontOf(one)).toMatchObject(font);
      }
    }
  });

  it('those of accounts are told, once for a sheet', () => {
    const told = (u: string): ReadonlyArray<string> => {
      const losses: Array<Loss> = [];
      drawn(ofXlsx(u), losses);
      return losses.map(({ detail }) => detail);
    };
    expect(told('<u val="doubleAccounting"/>')).toEqual([
      'an underline of accounts is drawn as a plain one: close under the letters and no wider than they are',
    ]);
    expect(told('<u val="double"/>')).toEqual([]);
  });
});

describe('the letters of a header or footer', () => {
  const runs = (text: string): ReadonlyArray<unknown> =>
    buildHeaderFooterContent(text, 'S').flatMap((el) =>
      el.kind === 'paragraph'
        ? el.paragraph.runs.map((r) => [r.text, r.properties.underline, r.properties.verticalAlign])
        : [],
    );

  it('have two lines under them, one, or none', () => {
    expect(runs('&Ca&Eb&Uc&Ud')).toEqual([
      ['a', undefined, undefined],
      ['b', 'double', undefined],
      ['c', 'single', undefined],
      ['d', undefined, undefined],
    ]);
  });

  it('are raised and lowered, until the code comes again or the part ends', () => {
    expect(runs('&Cm&X2&X and H&Y2&RO')).toEqual([
      ['\t', undefined, undefined],
      ['m', undefined, undefined],
      ['2', undefined, 'superscript'],
      [' and H', undefined, undefined],
      ['2', undefined, 'subscript'],
      ['\t', undefined, undefined],
      ['O', undefined, undefined],
    ]);
  });
});
