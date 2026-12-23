// What lies over the cells of a sheet when it is written as .xlsx: notes, pictures,
// shapes and controls. What is not written is told of.

import { describe, expect, it } from 'vitest';

import { buildTinyPng } from './fixtures/build-png';
import { buildXlsx } from './fixtures/build-xlsx';
import type { XlsxBuilderOptions } from './fixtures/build-xlsx';
import type { Loss } from '@/core/ir';
import { ConversionLossError } from '@/core/ir';
import { createConverter } from '@/index';
import { readXlsxToSheetDoc } from '@/excel/xlsx-reader';
import { writeXlsx } from '@/excel/xlsx-writer';

const lossesOf = (options: XlsxBuilderOptions): ReadonlyArray<Loss> =>
  writeXlsx(readXlsxToSheetDoc(buildXlsx(options))).losses;

const NOTES = {
  comments: [
    { ref: 'A1', author: 'Ann', text: 'First' },
    { ref: 'B2', author: 'Ann', text: 'Second' },
  ],
  threadedComments: [
    { ref: 'A1', personId: '{1}', text: 'Asked' },
    { ref: 'A1', personId: '{1}', text: 'Answered' },
  ],
  persons: [{ id: '{1}', name: 'Ann' }],
};

describe('what a written sheet lacks', () => {
  it('tells of the notes of its cells, one to a cell', () => {
    expect(lossesOf({ rows: [['a']], ...NOTES })).toContainEqual({
      severity: 'dropped',
      feature: 'comments',
      detail: '2 note(s) of its cells are not written',
      where: 'sheet "Sheet1"',
    });
  });

  it('tells of its pictures', () => {
    expect(
      lossesOf({ rows: [['a']], sheetImage: { pngBytes: buildTinyPng(4, 3, [200, 30, 30, 255]) } }),
    ).toContainEqual({
      severity: 'dropped',
      feature: 'images',
      detail: '1 picture(s) are not written',
      where: 'sheet "Sheet1"',
    });
  });

  it('tells of its shapes and its controls', () => {
    expect(lossesOf({ rows: [['a']], sheetShape: { text: 'Box' } })).toContainEqual({
      severity: 'dropped',
      feature: 'shapes',
      detail: '1 shape(s) are not written',
      where: 'sheet "Sheet1"',
    });
    const formControls = [{ name: 'Check Box 1', objectType: 'CheckBox', checked: true }];
    expect(lossesOf({ rows: [['a']], formControls })).toContainEqual({
      severity: 'dropped',
      feature: 'shapes',
      detail: '1 control(s) are not written',
      where: 'sheet "Sheet1"',
    });
  });

  it('says nothing of a sheet that has only cells', () => {
    expect(lossesOf({ rows: [['a']] })).toEqual([]);
  });

  it('is refused by strict as .xlsx and not as PDF', async () => {
    const bytes = buildXlsx({ rows: [['a']], sheetShape: { text: 'Box' } });
    const refused = createConverter().convert(bytes, { to: 'xlsx', strict: true });
    await expect(refused).rejects.toBeInstanceOf(ConversionLossError);
    const page = await createConverter().convert(bytes, { to: 'pdf', strict: true });
    expect(page.losses).toEqual([]);
  });
});
