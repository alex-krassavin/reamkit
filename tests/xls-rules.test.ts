// What the conditional formats of an .xls come to: the rules the reader reads, and
// the loss it reports for the ones it does not.

import { describe, expect, it } from 'vitest';

import {
  buildXls,
  cf12DataBarRec,
  cfRec,
  condFmt12Rec,
  condFmtRec,
  numberRec,
} from './fixtures/build-xls';
import { readXlsToSheetDoc } from '@/excel/xls/biff-reader';

const A1_A3 = [{ r0: 0, r1: 2, c0: 0, c1: 0 }];
// PtgRef $B$1 (§2.5.198.84): row 0, column 1, neither of them relative.
const B1 = new Uint8Array([0x44, 0, 0, 1, 0]);

const read = (
  records: ReadonlyArray<Uint8Array>,
): { formats: unknown; dxfs: number; losses: Array<string> } => {
  const losses: Array<string> = [];
  const doc = readXlsToSheetDoc(
    buildXls({ sheets: [{ name: 'S', records: [numberRec(0, 0, 1), ...records] }] }),
    (loss) => losses.push(`${loss.severity} ${loss.feature} ${loss.where}: ${loss.detail}`),
  );
  return {
    formats: doc.sheets[0]!.grid.conditionalFormats,
    dxfs: doc.styles.dxfs?.length ?? 0,
    losses,
  };
};

const unread = (n: number): RegExp =>
  new RegExp(`^dropped cellFormatting sheet "S": ${n} conditional format rule\\(s\\) are not read`);

describe('the rules of an .xls that are not read', () => {
  it('says so of a rule whose condition is a formula, and keeps none in its place', () => {
    const { formats, losses } = read([
      condFmtRec({ ccf: 1, ranges: A1_A3 }),
      cfRec({ type: 2, rgce1: B1, fillFgIcv: 10 }),
    ]);
    expect(formats).toBeUndefined();
    expect(losses).toHaveLength(1);
    expect(losses[0]).toMatch(unread(1));
  });

  it('says so of a comparison with a cell, and reads the rule after it', () => {
    const { formats, dxfs, losses } = read([
      condFmtRec({ ccf: 2, ranges: A1_A3 }),
      cfRec({ operator: 5, rgce1: B1, fillFgIcv: 10 }),
      cfRec({ operator: 5, intValue: 5, fillFgIcv: 11 }),
    ]);
    expect(formats).toMatchObject([
      { rules: [{ type: 'cellIs', priority: 2, formulas: ['5'], dxfId: 0 }] },
    ]);
    expect(dxfs).toBe(1);
    expect(losses).toHaveLength(1);
    expect(losses[0]).toMatch(unread(1));
  });

  it('says so of a bar in a colour of the theme', () => {
    const bar = cf12DataBarRec({ rgb: [1, 2, 3], min: { type: 2 }, max: { type: 3 } });
    bar[4 + 48 + 6] = 3; // the colour's kind: one of the theme's
    const { losses } = read([condFmt12Rec({ numcf: 1, ranges: A1_A3 }), bar]);
    expect(losses).toHaveLength(1);
    expect(losses[0]).toMatch(unread(1));
  });

  it('says nothing where every rule is read', () => {
    const { losses } = read([
      condFmtRec({ ccf: 1, ranges: A1_A3 }),
      cfRec({ operator: 5, intValue: 5, fillFgIcv: 10 }),
      condFmt12Rec({ numcf: 1, ranges: A1_A3 }),
      cf12DataBarRec({ rgb: [1, 2, 3], min: { type: 2 }, max: { type: 3 } }),
    ]);
    expect(losses).toEqual([]);
  });
});
