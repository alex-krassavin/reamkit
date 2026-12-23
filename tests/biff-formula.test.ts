// The formulas of a BIFF8 workbook, tokens to text. The function table and its
// argument counts were checked once more widely: a workbook with one formula for
// each function, written to .xls by LibreOffice and read back, and the 12,060
// formulas of the corpus's twelve .xls beside LibreOffice's reading of them.

import { describe, expect, it } from 'vitest';

import { biffFormulaText, quotedSheet } from '@/excel/xls/biff-formula';

const book = {
  name: (i: number) => ['Rate', '_xlfn.IFERROR', '_xlfn.XLOOKUP'][i - 1],
  sheet: (i: number) => ['Data', 'My sheet'][i],
  external: (_: number, i: number) => ['EDATE'][i - 1],
};
const read = (bytes: ReadonlyArray<number>, cell = { row: 0, column: 0 }, inName = false) =>
  biffFormulaText(Uint8Array.from(bytes), book, cell, inName);

// A1, both of it relative; $B$2, neither.
const A1 = [0x44, 0, 0, 0, 0xc0];
const B2 = [0x44, 1, 0, 1, 0];
const int = (n: number): Array<number> => [0x1e, n, 0];
const str = (s: string): Array<number> => [0x17, s.length, 0, ...Buffer.from(s, 'latin1')];

describe('the formulas of an .xls', () => {
  it('puts the operators back between their operands, and keeps the brackets typed', () => {
    // (A1+$B$2)*2^3
    expect(read([...A1, ...B2, 0x03, 0x15, ...int(2), ...int(3), 0x07, 0x05])).toBe(
      '(A1+$B$2)*2^3',
    );
    expect(read([...A1, 0x13, 0x14])).toBe('-A1%');
    expect(read([...A1, ...str('a"b'), 0x08])).toBe('A1&"a""b"');
    expect(read([...A1, 0x1c, 0x2a, 0x0b])).toBe('A1=#N/A');
    expect(read([...A1, 0x1d, 1, 0x0e])).toBe('A1<>TRUE');
  });

  it('reads numbers and wide text', () => {
    const half = [...new Uint8Array(Float64Array.of(0.5).buffer)];
    expect(read([0x1f, ...half])).toBe('0.5');
    expect(read([0x17, 1, 1, 0x1b, 0x04])).toBe('"Л"');
  });

  it('names the functions, with as many arguments as each has', () => {
    // MOD takes two and its token does not say so; IF says it has three.
    expect(read([...A1, ...int(2), 0x41, 39, 0])).toBe('MOD(A1,2)');
    expect(read([0x41, 221, 0])).toBe('TODAY()');
    expect(read([...A1, 0x16, ...int(2), 0x42, 3, 1, 0])).toBe('IF(A1,,2)');
    expect(read([0x25, 0, 0, 2, 0, 0, 0, 0, 0, 0x19, 0x10, 0, 0])).toBe('SUM($A$1:$A$3)');
  });

  it('passes over the jumps and the spaces', () => {
    const choose = [...int(1), 0x19, 0x04, 2, 0, 9, 9, 9, 9, 9, 9];
    expect(
      read([...choose, ...A1, 0x19, 0x08, 9, 9, ...B2, 0x19, 0x08, 9, 9, 0x42, 3, 100, 0]),
    ).toBe('CHOOSE(1,A1,$B$2)');
    expect(read([0x19, 0x40, 0, 1, ...A1])).toBe('A1');
  });

  it('calls by name a function newer than the format, and an add-in’s', () => {
    expect(read([0x23, 2, 0, 0, 0, ...A1, ...int(0), 0x42, 3, 0xff, 0])).toBe('IFERROR(A1,0)');
    expect(read([0x23, 3, 0, 0, 0, ...A1, 0x42, 2, 0xff, 0])).toBe('_xlfn.XLOOKUP(A1)');
    expect(read([0x39, 0, 0, 1, 0, 0, 0, ...A1, ...int(3), 0x42, 3, 0xff, 0])).toBe('EDATE(A1,3)');
    expect(read([0x23, 1, 0, 0, 0, ...int(2), 0x05])).toBe('Rate*2');
  });

  it('writes a whole column and a whole row as an .xlsx does', () => {
    expect(read([0x25, 0, 0, 0xff, 0xff, 0, 0x40, 2, 0x40])).toBe('A:C');
    expect(read([0x25, 0, 0, 1, 0, 0, 0, 255, 0])).toBe('$1:$2');
  });

  it('writes a distance as the cell it is, round the edge of the larger grid', () => {
    // One to the left, and one up.
    const left = [0x4c, 0, 0, 0xff, 0xc0];
    const above = [0x4c, 0xff, 0xff, 0, 0xc0];
    expect(read(left, { row: 4, column: 3 })).toBe('C5');
    expect(read(left, { row: 4, column: 0 })).toBe('XFD5');
    expect(read(above, { row: 0, column: 1 })).toBe('B1048576');
    expect(read([0x4d, 0, 0, 2, 0, 0, 0x00, 1, 0xc0], { row: 1, column: 1 })).toBe('$A$1:C4');
  });

  it('names the sheet of a 3-D reference, and counts it from the cell only in a name', () => {
    expect(read([0x5a, 0, 0, 1, 0, 1, 0])).toBe('Data!$B$2');
    expect(read([0x5b, 1, 0, 0, 0, 4, 0, 0, 0, 1, 0])).toBe("'My sheet'!$A$1:$B$5");
    const relative = [0x5a, 0, 0, 1, 0, 1, 0xc0];
    expect(read(relative, { row: 5, column: 5 })).toBe('Data!B2');
    expect(read(relative, { row: 5, column: 5 }, true)).toBe('Data!G7');
    expect(read([0x5c, 0, 0, 0, 0, 0, 0])).toBe('Data!#REF!');
    // Two bands, as the rows and columns a sheet repeats are.
    const bands = [0x29, 23, 0, 0x3b, 0, 0, 0, 0, 0xff, 0xff, 0, 0, 0, 0];
    expect(read([...bands, 0x3b, 0, 0, 0, 0, 0, 0, 0, 0, 0xff, 0, 0x10])).toBe(
      'Data!$A:$A,Data!$1:$1',
    );
  });

  it('has no words for what it does not know, and makes none up', () => {
    expect(read([0x01, 0, 0, 0, 0])).toBeUndefined(); // a shared formula's place
    expect(read([0x5a, 7, 0, 0, 0, 0, 0])).toBeUndefined(); // a sheet of another workbook
    expect(read([0x23, 9, 0, 0, 0])).toBeUndefined(); // a name there is not
    expect(read([...A1, 0x41, 0x35, 0])).toBeUndefined(); // a macro sheet's GOTO
    expect(read([...A1, 0x41, 1, 0])).toBeUndefined(); // an IF that does not say how many
    expect(read([0x44, 0, 0])).toBeUndefined(); // cut short
    expect(read([...A1, ...A1])).toBeUndefined(); // two formulas and no operator
    expect(read([0x03])).toBeUndefined();
    expect(read([])).toBeUndefined();
  });

  it('quotes a sheet’s name where it could be anything else', () => {
    expect(
      ['Data', 'Лист1', 'My sheet', "It's", 'A1', 'R1C1', 'rc', '2024', 'TRUE'].map(quotedSheet),
    ).toEqual([
      'Data',
      'Лист1',
      "'My sheet'",
      "'It''s'",
      "'A1'",
      "'R1C1'",
      "'rc'",
      "'2024'",
      "'TRUE'",
    ]);
  });
});
