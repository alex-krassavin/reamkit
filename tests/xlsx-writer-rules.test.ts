// The data bars and icon sets of Office 2010 in a written workbook: a rule in the
// element of the standard, and what that has no room for in the worksheet's
// extension ([MS-XLSX] CT_CfRule, CT_DataBar, CT_IconSet, CT_Cfvo).

import { strFromU8, unzipSync } from 'fflate';
import { describe, expect, it } from 'vitest';

import { buildXlsx } from './fixtures/build-xlsx';
import type { SheetDoc } from '@/core/ir/sheet';
import type { CfRule, CfRuleDataBar } from '@/core/spreadsheet-model';

import { readXlsxToSheetDoc } from '@/excel/xlsx-reader';
import { writeXlsx } from '@/excel/xlsx-writer';

/** Write a workbook with the rules, and give its sheet and the rules read back. */
function written(...rules: Array<CfRule>): { xml: string; rules: ReadonlyArray<CfRule> } {
  const doc = readXlsxToSheetDoc(buildXlsx({ rows: [[1], [2], [3]] }));
  const [sheet] = doc.sheets;
  if (!sheet) throw new Error('expected a sheet');
  const ranges = [{ startColumn: 1, startRow: 1, endColumn: 1, endRow: 3 }];
  const changed: SheetDoc = {
    ...doc,
    sheets: [{ ...sheet, grid: { ...sheet.grid, conditionalFormats: [{ ranges, rules }] } }],
  };
  const { bytes, losses } = writeXlsx(changed);
  expect(losses).toEqual([]);
  const xml = strFromU8(unzipSync(bytes)['xl/worksheets/sheet1.xml']!);
  const formats = readXlsxToSheetDoc(bytes).sheets[0]?.grid.conditionalFormats ?? [];
  return { xml, rules: formats.flatMap((format) => format.rules) };
}

const BAR: CfRuleDataBar = {
  type: 'dataBar',
  priority: 1,
  cfvos: [{ type: 'autoMin' }, { type: 'autoMax' }],
  colorHex: '638EC6',
  minLength: 0,
  maxLength: 100,
};
const NEW_BAR: CfRuleDataBar = {
  ...BAR,
  axis: 'automatic',
  axisColorHex: '000000',
  negativeColorHex: 'FF0000',
};

const half = (xml: string): string => /<x14:cfRule.*<\/x14:cfRule>/.exec(xml)?.[0] ?? '';

describe('the rules a workbook is written with', () => {
  it('keeps a rule that stops those after it, and has no format', () => {
    const { xml, rules } = written({
      type: 'cellIs',
      priority: 1,
      operator: 'greaterThan',
      formulas: ['2'],
      stopIfTrue: true,
    });
    expect(rules).toEqual([
      { type: 'cellIs', priority: 1, operator: 'greaterThan', formulas: ['2'], stopIfTrue: true },
    ]);
    expect(xml).toContain('<cfRule type="cellIs" priority="1" stopIfTrue="1" operator=');
  });

  it('keeps both of a rule that stands in the extension', () => {
    const rule: CfRule = {
      type: 'expression',
      priority: 1,
      formula: 'Other!$A$1>0',
      stopIfTrue: true,
    };
    const { xml, rules } = written(rule);
    expect(rules).toEqual([rule]);
    expect(xml).toContain('<x14:cfRule type="expression" priority="1" stopIfTrue="1" id=');
    expect(xml).not.toContain('x14:dxf');
  });
});

describe('the data bars a workbook is written with', () => {
  it.each<[string, CfRuleDataBar]>([
    ['a new one of Excel 2010', NEW_BAR],
    [
      'one with its border and other colours below zero',
      {
        ...NEW_BAR,
        gradient: false,
        borderColorHex: '112233',
        negativeBorderColorHex: '445566',
        negativeColorHex: 'FFFF00',
      },
    ],
    ['one with the axis in the middle', { ...NEW_BAR, axis: 'middle', minLength: 5 }],
    ['one of a single colour and without an axis', { ...BAR, gradient: false }],
    ['one that begins at the right', { ...NEW_BAR, direction: 'rightToLeft', showValue: false }],
    [
      'one of Office 2007',
      {
        ...BAR,
        cfvos: [{ type: 'min' }, { type: 'percent', val: '90' }],
      },
    ],
    [
      'one whose stop is on another sheet',
      {
        ...NEW_BAR,
        cfvos: [
          { type: 'num', val: '0' },
          { type: 'num', val: 'Other!$A$1' },
        ],
      },
    ],
  ])('keeps %s', (_, rule) => {
    expect(written(rule).rules).toEqual([rule]);
  });

  it('gives the half of Office 2007 the lengths that stand for all of the cell', () => {
    // "minLength MUST be 10 and maxLength MUST be 90" beside a half of 0 and 100.
    expect(written(NEW_BAR).xml).toContain('<dataBar><cfvo type="min"/><cfvo type="max"/>');
    const other = written({ ...NEW_BAR, minLength: 5, maxLength: 80 }).xml;
    expect(other).toContain('<dataBar minLength="5" maxLength="80">');
    expect(other).toContain('<x14:dataBar minLength="5" maxLength="80">');
  });

  it('states a colour where what it colours is there, and nowhere else', () => {
    const plain = half(written({ ...BAR, gradient: false }).xml);
    expect(plain).toContain('negativeBarColorSameAsPositive="1" axisPosition="none"');
    expect(plain).not.toMatch(/Color rgb/);
    const full = half(written({ ...NEW_BAR, borderColorHex: '112233' }).xml);
    expect(full.match(/<x14:\w+Color /g)).toEqual([
      '<x14:borderColor ',
      '<x14:negativeFillColor ',
      '<x14:axisColor ',
    ]);
    // The bar's own colour stands in the 2007 half, and in this one only without it.
    expect(full).not.toContain('fillColor');
  });

  it('gives an end of the values no formula, which the format forbids', () => {
    const rule: CfRuleDataBar = {
      ...NEW_BAR,
      cfvos: [{ type: 'min', val: '0' }, { type: 'autoMax' }],
    };
    expect(half(written(rule).xml)).toContain('<x14:cfvo type="min"/><x14:cfvo type="autoMax"/>');
  });

  it('writes a scale that reads another sheet where Office 2010 looks for it', () => {
    const scale: CfRule = {
      type: 'colorScale',
      priority: 1,
      cfvos: [{ type: 'num', val: 'Other!$A$1' }, { type: 'max' }],
      colorsHex: ['FF0000', '00FF00'],
    };
    const { xml, rules } = written(scale);
    expect(rules).toEqual([scale]);
    expect(xml).not.toContain('<conditionalFormatting ');
  });
});

describe('the icon sets a workbook is written with', () => {
  const cfvos = [
    { type: 'percent', val: '0' },
    { type: 'num', val: '2', gte: false },
    { type: 'num', val: '3' },
  ] as const;

  it('keeps a threshold that a value equal to it does not reach', () => {
    const rule: CfRule = { type: 'iconSet', priority: 1, iconSet: '3Arrows', cfvos };
    const { xml, rules } = written(rule);
    expect(rules).toEqual([rule]);
    expect(xml).toContain('<cfvo type="num" val="2" gte="0"/><cfvo type="num" val="3"/>');
  });

  it('keeps the icons picked one by one', () => {
    const icons = [
      { iconSet: '3Flags', iconId: 0 },
      { iconSet: 'NoIcons', iconId: 0 },
      { iconSet: '3Stars', iconId: 2 },
    ];
    const rule: CfRule = { type: 'iconSet', priority: 1, iconSet: '3Arrows', cfvos, icons };
    const { xml, rules } = written(rule);
    expect(rules).toEqual([rule]);
    expect(xml).toContain('<x14:iconSet iconSet="3Arrows" custom="1">');
    expect(xml).toContain('<x14:cfvo type="num" gte="0"><xm:f>2</xm:f></x14:cfvo>');
  });
});
