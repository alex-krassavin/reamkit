// The conditional formats of an .xls: what the reader makes of the records, and the
// loss it reports for a rule it cannot read.
//
// The older records (CondFmt, CF) were also read out of the .xls LibreOffice makes
// of the 62 corpus workbooks that have rules, beside the rules of the workbooks
// themselves; LibreOffice does not write the newer ones (CF12, CFEx).

import { describe, expect, it } from 'vitest';

import {
  boolRec,
  buildXls,
  cf12DataBarRec,
  cf12IconSetRec,
  cf12Rec,
  cfExRec,
  cfRec,
  condFmt12Rec,
  condFmtRec,
  dvRec,
  dxfn12Bytes,
  dxfnBytes,
  externSheetRec,
  nameRec,
  numberRec,
  selfSupBookRec,
} from './fixtures/build-xls';
import type { SheetDoc } from '@/core/ir/sheet';
import { projectSheetDoc } from '@/excel/sheet-to-flow';
import { readXlsToSheetDoc } from '@/excel/xls/biff-reader';
import { readXlsxToSheetDoc } from '@/excel/xlsx-reader';
import { writeXlsx } from '@/excel/xlsx-writer';

const A1_A3 = [{ r0: 0, r1: 2, c0: 0, c1: 0 }];
const B1 = Uint8Array.of(0x44, 0, 0, 1, 0); // $B$1
const HERE = Uint8Array.of(0x4c, 0, 0, 0, 0xc0); // the cell itself, a distance of nothing
const bytes = (...parts: ReadonlyArray<ReadonlyArray<number> | Uint8Array>): Uint8Array =>
  Uint8Array.from(parts.flatMap((p) => [...p]));
// The cell, beside $B$1, is the greater: HERE > $B$1.
const OVER_B1 = bytes(HERE, B1, [0x0d]);

const read = (
  records: ReadonlyArray<Uint8Array>,
  globalRecords: ReadonlyArray<Uint8Array> = [],
): { doc: SheetDoc; rules: ReadonlyArray<unknown>; losses: Array<string> } => {
  const losses: Array<string> = [];
  const doc = readXlsToSheetDoc(
    buildXls({ sheets: [{ name: 'S', records: [numberRec(0, 0, 1), ...records] }], globalRecords }),
    (loss) => losses.push(`${loss.severity} ${loss.feature} ${loss.where}: ${loss.detail}`),
  );
  const rules = (doc.sheets[0]!.grid.conditionalFormats ?? []).flatMap((cf) => cf.rules);
  return { doc, rules, losses };
};

/** The fill of each cell of column A, as the page has it. */
const fills = (doc: SheetDoc): Array<string | undefined> => {
  const table = projectSheetDoc(doc).body.find((el) => el.kind === 'table');
  if (table?.kind !== 'table') throw new Error('expected a grid');
  return table.table.rows.map((r) => r.cells[0]?.properties.shading?.colorHex);
};

describe('the rules of an .xls', () => {
  it('reads a formula, and paints the cells it holds for', () => {
    const { doc, rules, losses } = read([
      numberRec(0, 1, 5),
      numberRec(1, 0, 6),
      numberRec(2, 0, 7),
      condFmtRec({ ccf: 1, ranges: A1_A3 }),
      cfRec({ type: 2, rgce1: OVER_B1, fillIcv: 10 }),
    ]);
    expect(rules).toEqual([
      { type: 'expression', priority: 1, formula: 'A1>$B$1', dxfId: 0, stopIfTrue: true },
    ]);
    expect(losses).toEqual([]);
    expect(fills(doc)).toEqual([undefined, 'FF0000', 'FF0000']);
  });

  it('writes relative references for the topmost row and the leftmost column of all the cells', () => {
    const { rules } = read([
      condFmtRec({
        ccf: 1,
        ranges: [
          { r0: 9, r1: 9, c0: 1, c1: 1 },
          { r0: 4, r1: 4, c0: 3, c1: 3 },
        ],
      }),
      cfRec({ type: 2, rgce1: bytes([0x4c, 0, 0, 0xff, 0xc0], B1, [0x0b]), fillIcv: 10 }),
    ]);
    expect(rules).toMatchObject([{ formula: 'A5=$B$1' }]);
  });

  it('reads a comparison with a cell, and with a name', () => {
    const name = Uint8Array.of(0x43, 1, 0, 0, 0);
    const { rules, doc, losses } = read(
      [
        condFmtRec({ ccf: 2, ranges: A1_A3 }),
        cfRec({ operator: 5, rgce1: B1, fillIcv: 10 }),
        cfRec({ operator: 1, rgce1: name, rgce2: bytes(name, [0x1e, 2, 0], [0x05]), fillIcv: 11 }),
      ],
      [
        selfSupBookRec(1),
        externSheetRec([0]),
        nameRec({ name: 'Rate', rgce: Uint8Array.of(0x1e, 7, 0), areas: [] }),
      ],
    );
    expect(rules).toEqual([
      {
        type: 'cellIs',
        priority: 1,
        operator: 'greaterThan',
        formulas: ['$B$1'],
        dxfId: 0,
        stopIfTrue: true,
      },
      {
        type: 'cellIs',
        priority: 2,
        operator: 'between',
        formulas: ['Rate', 'Rate*2'],
        dxfId: 1,
        stopIfTrue: true,
      },
    ]);
    expect(doc.definedNames).toEqual([{ name: 'Rate', value: '7' }]);
    expect(losses).toEqual([]);
  });

  it('reads the font, the lines, the number format and the ground of a match', () => {
    const format = (dxfn: Uint8Array): unknown =>
      read([condFmtRec({ ccf: 1, ranges: A1_A3 }), cfRec({ operator: 5, intValue: 0, dxfn })]).doc
        .styles.dxfs?.[0];
    expect(format(dxfnBytes({ font: { bold: true, italic: true, icv: 10 } }))).toEqual({
      font: { bold: true, italic: true, colorHex: 'FF0000' },
    });
    expect(format(dxfnBytes({ font: { underline: true } }))).toEqual({ font: { underline: true } });
    // A colour alone says nothing of the weight or the slant.
    expect(format(dxfnBytes({ font: { icv: 12 } }))).toEqual({ font: { colorHex: '0000FF' } });
    expect(format(dxfnBytes({ border: { side: 'bottom', dg: 6, icv: 10 } }))).toEqual({
      border: { bottom: { style: 'double', colorHex: 'FF0000' } },
    });
    expect(format(dxfnBytes({ border: { side: 'right', dg: 1, icv: 0x40 } }))).toEqual({
      border: { right: { style: 'thin' } },
    });
    expect(format(dxfnBytes({ numFmt: 10 }))).toEqual({ numberFormat: '0.00%' });
    expect(format(dxfnBytes({ numFmt: '0.0"x"', fillIcv: 10 }))).toEqual({
      numberFormat: '0.0"x"',
      fill: { patternType: 'solid', bgColorHex: 'FF0000' },
    });
    // The ground of a solid pattern is its second colour, and the lines of any other its first.
    expect(format(dxfnBytes({ pattern: { fls: 1, fore: 11, back: 10 } }))).toEqual({
      fill: { patternType: 'solid', bgColorHex: 'FF0000' },
    });
    expect(format(dxfnBytes({ pattern: { fls: 9, fore: 11, back: 10 } }))).toEqual({
      fill: { patternType: 'darkGrid', fgColorHex: '00FF00', bgColorHex: 'FF0000' },
    });
    expect(format(dxfnBytes({ pattern: { fls: 1, fore: 11, back: 0x41 } }))).toBeUndefined();
  });

  it('reads the comparisons, formulas and top tens of the newer records', () => {
    const red = dxfn12Bytes(dxfnBytes({ fillIcv: 10 }));
    const { rules, doc, losses } = read([
      condFmt12Rec({ numcf: 3, ranges: A1_A3 }),
      cf12Rec({ ct: 1, operator: 6, rgce1: B1, dxfn12: red, priority: 3 }),
      cf12Rec({ ct: 2, rgce1: OVER_B1, dxfn12: red, priority: 2 }),
      cf12Rec({ ct: 5, dxfn12: red, priority: 1, filter: { top: false, percent: true, rank: 20 } }),
    ]);
    expect(rules).toEqual([
      { type: 'cellIs', priority: 3, operator: 'lessThan', formulas: ['$B$1'], dxfId: 0 },
      { type: 'expression', priority: 2, formula: 'A1>$B$1', dxfId: 1 },
      { type: 'top10', priority: 1, rank: 20, percent: true, bottom: true, dxfId: 2 },
    ]);
    expect(doc.styles.dxfs?.[2]).toEqual({ fill: { patternType: 'solid', bgColorHex: 'FF0000' } });
    expect(losses).toEqual([]);
  });

  it('takes from the CFEx a rule’s place, its kind and the colours of the theme', () => {
    const themed = dxfn12Bytes(dxfnBytes({ fillIcv: 10, font: { icv: 8 } }), [
      { type: 0x05, theme: 4, tint: 26214 }, // the ground: accent 1, four fifths lighter
      { type: 0x0d, theme: 0 }, // the text: the light ground's colour
    ]);
    const { rules, doc, losses } = read([
      condFmtRec({ ccf: 2, id: 7, ranges: A1_A3 }),
      cfRec({ operator: 5, intValue: 5, fillIcv: 10 }),
      cfRec({ type: 2, rgce1: OVER_B1, fillIcv: 11 }),
      cfExRec({ id: 7, icf: 0, priority: 4, dxfn12: themed }),
      cfExRec({ id: 7, icf: 1, priority: 3, template: 0x1a, param: 1 }),
      cfExRec({ id: 7 }),
      cf12DataBarRec({ priority: 2, rgb: [1, 2, 3], min: { type: 2 }, max: { type: 3 } }),
    ]);
    expect(rules).toMatchObject([
      { type: 'cellIs', priority: 4, dxfId: 0 },
      { type: 'aboveAverage', priority: 3, aboveAverage: false, equalAverage: false, stdDev: 1 },
      { type: 'dataBar', priority: 2 },
    ]);
    expect(doc.sheets[0]!.grid.conditionalFormats).toHaveLength(1);
    expect(doc.styles.dxfs).toEqual([
      { font: { colorHex: 'FFFFFF' }, fill: { patternType: 'solid', bgColorHex: 'DCE6F1' } },
      { fill: { patternType: 'solid', bgColorHex: '00FF00' } },
    ]);
    expect(losses).toEqual([]);
  });

  it('knows a rule about dates, averages or duplicates by what it was made as', () => {
    const kinds = [0x07, 0x1b, 0x1d, 0x0f, 0x18].map((template, i) =>
      cf12Rec({ ct: 2, rgce1: OVER_B1, priority: i + 1, template }),
    );
    const { rules } = read([condFmt12Rec({ numcf: 5, ranges: A1_A3 }), ...kinds]);
    expect(rules).toMatchObject([
      { type: 'uniqueValues' },
      { type: 'duplicateValues' },
      { type: 'aboveAverage', aboveAverage: true, equalAverage: true },
      { type: 'timePeriod', timePeriod: 'today', formula: 'A1>$B$1' },
      { type: 'timePeriod', timePeriod: 'thisMonth' },
    ]);
  });

  it('hides the number under a bar that is to stand alone', () => {
    const bar = { rgb: [1, 2, 3], min: { type: 2 }, max: { type: 3 } } as const;
    const { rules } = read([
      condFmt12Rec({ numcf: 2, ranges: A1_A3 }),
      cf12DataBarRec(bar),
      cf12DataBarRec({ ...bar, hideValue: true }),
    ]);
    expect(rules).toMatchObject([{ type: 'dataBar' }, { type: 'dataBar', showValue: false }]);
    expect(rules[0]).not.toHaveProperty('showValue');
  });

  it('has the first rule that holds stop the others, unless the CFEx or the CF12 says not', () => {
    // [MS-XLS] CFExNonCF12 and CF12, fStopIfTrue. A CF alone is of Excel 97 to
    // 2003, which applies the first rule of a cell that holds and no other.
    const over = (row: { fillIcv?: number }): Uint8Array =>
      cfRec({ operator: 5, intValue: 0, ...row });
    const bold = dxfnBytes({ font: { bold: true } });
    const stops = (rules: ReadonlyArray<unknown>): Array<unknown> =>
      rules.map((rule) => (rule as { stopIfTrue?: true }).stopIfTrue);
    const plain = read([
      condFmtRec({ ccf: 2, id: 3, ranges: A1_A3 }),
      over({ fillIcv: 10 }),
      cfRec({ operator: 5, intValue: 0, dxfn: bold }),
    ]);
    expect(stops(plain.rules)).toEqual([true, true]);
    const newer = read([
      condFmtRec({ ccf: 2, id: 3, ranges: A1_A3 }),
      over({ fillIcv: 10 }),
      over({ fillIcv: 11 }),
      cfExRec({ id: 3, icf: 0, priority: 1 }),
      cfExRec({ id: 3, icf: 1, priority: 2, stops: true }),
      condFmt12Rec({ numcf: 2, ranges: A1_A3 }),
      cf12Rec({ ct: 2, rgce1: OVER_B1, priority: 3 }),
      cf12Rec({ ct: 2, rgce1: OVER_B1, priority: 4, stops: true }),
    ]);
    expect(stops(newer.rules)).toEqual([undefined, true, undefined, true]);
    // The last two have no format, and none is named for them.
    expect(newer.rules[3]).toEqual({
      type: 'expression',
      priority: 4,
      formula: 'A1>$B$1',
      stopIfTrue: true,
    });
  });

  it('reads which thresholds of its icons a value equal to them does not pass', () => {
    const { rules } = read([
      condFmt12Rec({ numcf: 1, ranges: A1_A3 }),
      cf12IconSetRec({
        setId: 0,
        thresholds: [
          { type: 4, value: 0 },
          { type: 1, value: 3, excludesEqual: true },
          { type: 1, value: 5 },
        ],
      }),
    ]);
    expect(rules).toMatchObject([
      {
        type: 'iconSet',
        cfvos: [
          { type: 'percent', val: '0' },
          { type: 'num', val: '3', gte: false },
          { type: 'num', val: '5' },
        ],
      },
    ]);
  });

  it('reads a bar in a colour of the theme', () => {
    const bar = cf12DataBarRec({ rgb: [4, 0, 0], min: { type: 2 }, max: { type: 3 } });
    bar[4 + 48 + 6] = 3; // the colour's kind: one of the theme's, and its first byte which
    bar[4 + 48 + 6 + 7] = 0;
    const { rules, losses } = read([condFmt12Rec({ numcf: 1, ranges: A1_A3 }), bar]);
    expect(rules).toMatchObject([{ type: 'dataBar', colorHex: '4F81BD' }]);
    expect(losses).toEqual([]);
  });

  it('says what it does not read, and keeps the place of the rule after it', () => {
    const shared = Uint8Array.of(0x01, 0, 0, 0, 0);
    const { rules, losses } = read([
      condFmtRec({ ccf: 2, id: 1, ranges: A1_A3 }),
      cfRec({ type: 2, rgce1: shared, fillIcv: 10 }),
      cfRec({ operator: 5, intValue: 5, fillIcv: 11 }),
      condFmtRec({ ccf: 1, id: 2, ranges: A1_A3 }),
      cfRec({ operator: 5, intValue: 5, fillIcv: 11 }),
      cfExRec({ id: 2, icf: 0, priority: 3, active: false }),
    ]);
    expect(rules).toMatchObject([{ type: 'cellIs', priority: 2, dxfId: 0 }]);
    expect(losses).toEqual([
      'dropped cellFormatting sheet "S": 2 conditional format rule(s) are not read: ' +
        'a formula with parts this reader does not know; a rule that is switched off',
    ]);
  });

  it('writes to an .xlsx the rules it read', () => {
    const { doc } = read([
      boolRec(1, 0, true),
      condFmtRec({ ccf: 1, ranges: A1_A3 }),
      cfRec({ type: 2, rgce1: OVER_B1, fillIcv: 10 }),
    ]);
    const again = readXlsxToSheetDoc(writeXlsx(doc).bytes);
    expect(again.sheets[0]!.grid.conditionalFormats).toEqual(
      doc.sheets[0]!.grid.conditionalFormats,
    );
  });
});

describe('the other formulas an .xls holds', () => {
  it('reads what a cell may hold, both ends of it', () => {
    const { doc } = read([
      dvRec({
        valType: 1,
        operator: 0,
        rgce1: B1,
        rgce2: bytes([0x4c, 0, 0, 1, 0xc0], [0x1e, 9, 0], [0x03]),
        ranges: [{ r0: 1, r1: 3, c0: 1, c1: 1 }],
      }),
    ]);
    expect(doc.sheets[0]!.grid.dataValidations).toMatchObject([
      { type: 'whole', operator: 'between', formula1: '$B$1', formula2: 'C2+9' },
    ]);
  });

  it('reads a name that is no range, and leaves out the functions stored as names', () => {
    const { doc } = read(
      [],
      [
        selfSupBookRec(1),
        externSheetRec([0]),
        nameRec({ name: 'Rate', rgce: Uint8Array.of(0x1e, 7, 0), areas: [] }),
        nameRec({ name: '_xlfn.IFERROR', rgce: Uint8Array.of(0x1c, 0x1d), areas: [] }),
      ],
    );
    expect(doc.definedNames).toEqual([{ name: 'Rate', value: '7' }]);
  });
});
