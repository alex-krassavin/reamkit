// What a workbook's colour comes to when its element says it more than one way.

import { describe, expect, it } from 'vitest';

import { workbookColorHex } from '@/excel/styles-parser';

const THEME = new Map([
  ['lt1', 'FFFFFF'],
  ['dk1', '101010'],
]);
const colour = (attributes: Record<string, string>, theme = THEME): string | undefined =>
  workbookColorHex(
    Object.fromEntries(Object.entries(attributes).map(([name, value]) => [`@_${name}`, value])),
    { indexed: ['ABCDEF'], theme },
  );

describe("a workbook's colour stated more than once", () => {
  // tdf113271.xlsx: `<color theme="1" rgb="FFFFFF"/>` for black words, which
  // printed white on white paper.
  it('is the one of the theme', () => {
    expect(colour({ theme: '1', rgb: 'FFFFFF' })).toBe('101010');
    expect(colour({ rgb: 'FFFF0000', theme: '1', indexed: '0' })).toBe('101010');
  });

  it('is the other one where the theme has no such colour', () => {
    expect(colour({ theme: '99', rgb: 'FFFF0000' })).toBe('FF0000');
    expect(colour({ theme: '1', rgb: 'FFFF0000' }, new Map())).toBe('FF0000');
    expect(colour({ theme: '99', indexed: '0' })).toBe('ABCDEF');
  });

  it('is the rgb rather than one of the palette', () => {
    expect(colour({ indexed: '0', rgb: 'FFFF0000' })).toBe('FF0000');
  });
});
