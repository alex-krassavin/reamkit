// What formulas come to in Excel. Where FormulaEvalTestData_Copy.xlsx of Apache POI
// has the case, the result is the one Excel 2013 stored there; the others are what
// Microsoft's description of the function says of it. A row is a formula and its
// result, an error written as its text.

import { describe, expect, it } from 'vitest';

import { expectLinear } from './fixtures/cost-growth';
import type { EvalContext, FErr, Scalar } from '@/excel/formula';
import {
  BLANK,
  NO_SHIFT,
  bool,
  compileFormula,
  deref,
  err,
  evaluate,
  num,
  str,
} from '@/excel/formula';

type Value = number | string | boolean | null;

const COLS = 16384;

function scalar(value: Value): Scalar {
  if (value === null) return BLANK;
  if (typeof value === 'number') return num(value);
  if (typeof value === 'boolean') return bool(value);
  return /^#[A-Z/0]+[!?A]$/.test(value) ? err(value as FErr) : str(value);
}

/** The cells of a sheet, given row by row from A1 on. */
function sheet(rows: ReadonlyArray<ReadonlyArray<Value>>, told: Array<string> = []): EvalContext {
  const cells = new Map<number, Scalar>();
  rows.forEach((row, r) => {
    row.forEach((value, c) => {
      if (value !== null) cells.set(r * COLS + c, scalar(value));
    });
  });
  const last = { row: rows.length - 1, col: Math.max(-1, ...rows.map((r) => r.length - 1)) };
  return {
    nowSerial: undefined,
    date1904: false,
    unread: (what) => told.push(what),
    lastCell: () => last,
    getCell: (row, col) => cells.get(row * COLS + col) ?? BLANK,
    eachCell: (rect, visit) => {
      for (const [key, value] of cells) {
        const row = Math.floor(key / COLS);
        const col = key % COLS;
        if (row >= rect.r0 && row <= rect.r1 && col >= rect.c0 && col <= rect.c1) {
          visit(row, col, value);
        }
      }
    },
  };
}

function result(formula: string, ctx: EvalContext = sheet([])): Value {
  const compiled = compileFormula(formula);
  if (!compiled) return 'no formula';
  const value = deref(evaluate(compiled.ast, ctx, NO_SHIFT), ctx);
  return value.t === 'blank' ? null : value.v;
}

/** Checks a table of formulas and their results; all that differ are shown at once. */
function check(rows: ReadonlyArray<readonly [string, Value]>, ctx?: EvalContext): void {
  const got = rows.map(([formula]) => [formula, rounded(result(formula, ctx))] as const);
  expect(got).toEqual(rows.map(([formula, value]) => [formula, rounded(value)]));
}

function rounded(value: Value): Value {
  return typeof value === 'number' ? Number(value.toPrecision(12)) : value;
}

describe('formula results: values given directly', () => {
  it('counts a text given directly as the number it spells, and one in a cell not at all', () => {
    const ctx = sheet([['7', 2, true, 'word']]);
    check(
      [
        ['SUM("1","1.1","2.99999")', 5.09999],
        ['SUM(A1:D1)', 2],
        ['SUM("word",1)', '#VALUE!'],
        ['LARGE("2.3",1)', 2.3],
        ['LARGE(TRUE,1)', 1],
        ['DEVSQ("1","2",2)', 2 / 3],
        ['MINA("-23",A1:C1)', -23],
        ['COUNT(2,"A","",#REF!,#DIV/0!)', 1],
        ['MODE("1",1,2,3)', '#VALUE!'],
        ['MODE(1,1,2,3)', 1],
      ],
      ctx,
    );
  });

  it('takes TRUE and FALSE in quotes for logicals, and no other text', () => {
    check([
      ['AND("1",1)', '#VALUE!'],
      ['AND("true",1)', true],
      ['OR("FALSE",0)', false],
    ]);
  });

  it('leaves what stands after a plus as it is', () => {
    check([
      ['+"text"', 'text'],
      ['+TRUE', true],
      ['-"3"', -3],
      ['-"text"', '#VALUE!'],
    ]);
  });

  it('reads a number the way it is typed into a cell', () => {
    check([
      ['VALUE("$1,000")', 1000],
      ['VALUE("0.33")', 0.33],
      ['VALUE(" 12% ")', 0.12],
      ['VALUE("(5)")', -5],
      ['VALUE("-$1,234.50")', -1234.5],
      ['VALUE("1,2")', '#VALUE!'],
      ['VALUE("2008-02-29")', 39507],
      ['VALUE("2009-02-29")', '#VALUE!'],
      ['VALUE("6:00")', 0.25],
      ['VALUE("")', '#VALUE!'],
    ]);
  });

  it('tells of a date whose order the file does not say', () => {
    const told: Array<string> = [];
    expect(result('VALUE("3/4/2026")', sheet([], told))).toBe('#VALUE!');
    expect(told).toEqual(['a date written as text']);
  });
});

describe('formula results: errors', () => {
  it('stay errors in a function of text', () => {
    const ctx = sheet([['#N/A', 'x']]);
    check(
      [
        ['A1&"x"', '#N/A'],
        ['LEN(A1)', '#N/A'],
        ['LOWER(A1)', '#N/A'],
        ['CONCATENATE(B1,A1)', '#N/A'],
        ['TEXTJOIN(",",TRUE,A1:B1)', '#N/A'],
        ['SUBSTITUTE(A1,"N","M")', '#N/A'],
      ],
      ctx,
    );
  });

  it('are the ones Excel gives', () => {
    check([
      ['ATAN2(0,0)', '#DIV/0!'],
      ['ATAN2(0,1)', Math.PI / 2],
      ['0^0', '#NUM!'],
      ['0^-1', '#DIV/0!'],
      ['POWER(0,0)', '#NUM!'],
      ['AVEDEV(A1:C3)', '#NUM!'],
      ['DEVSQ(A1:C3)', '#NUM!'],
      ['FLOOR(1,0)', '#DIV/0!'],
    ]);
  });
});

describe('formula results: rounding', () => {
  it('ROUND rounds the fifteen digits of a number, not the binary fraction', () => {
    check([
      ['ROUND(0.764275,5)', 0.76428],
      ['ROUND(0.049999999999999975,1)', 0.1],
      ['ROUND(1.005,2)', 1.01],
      ['ROUND(-2.5,0)', -3],
      ['ROUND(1234.5,-2)', 1200],
      ['ROUNDUP(0.28,2)', 0.28],
      ['ROUNDDOWN(8.2,1)', 8.2],
      ['ROUNDUP(3.0000001,0)', 4],
    ]);
  });

  it('CEILING goes up and FLOOR down, below 0 too', () => {
    check([
      ['FLOOR(-22.5,1)', -23],
      ['CEILING(-22.5,1)', -22],
      ['FLOOR(-22.5,-1)', -22],
      ['CEILING(-22.5,-1)', -23],
      ['CEILING(3,1.1)', 3.3],
      ['CEILING(5,0)', 0],
      ['FLOOR(5,-1)', '#NUM!'],
    ]);
  });

  it('compares fifteen digits', () => {
    check([
      ['0.1+0.2=0.3', true],
      ['1=1.0000001', false],
    ]);
  });
});

describe('formula results: the first days of 1900', () => {
  it('has a day 0 and a 29 February', () => {
    check([
      ['DATE(1900,1,1)', 1],
      ['DATE(1900,1,32)', 32],
      ['DATE(1900,2,29)', 60],
      ['DATE(1900,3,1)', 61],
      ['DATE(1900,222,1)', 6727],
      ['DATE(108,1,2)', 39449],
      ['DAY(0)', 0],
      ['MONTH(0)', 1],
      ['YEAR(0)', 1900],
      ['DAY(1)', 1],
      ['DAY(60)', 29],
      ['MONTH(60)', 2],
      ['DAY(61)', 1],
      ['EDATE(0,1)', 31],
      ['WEEKDAY(1)', 1],
      ['WEEKDAY(39448,11)', 2],
      ['WEEKDAY(39448,3)', 1],
    ]);
  });
});

describe('formula results: ranges and arrays', () => {
  const ctx = sheet([
    ['bar', 1, 10],
    ['baz', 2, 20],
    ['qux', 3, 30],
    ['bar', 4, '#N/A'],
  ]);

  it('SUMPRODUCT works conditions out cell by cell', () => {
    check(
      [
        ['SUMPRODUCT(B1:B3,C1:C3)', 140],
        ['SUMPRODUCT((A1:A3="bar")*B1:B3)', 1],
        ['SUMPRODUCT((A1:A3="bar")+(A1:A3="qux"),C1:C3)', 40],
        ['SUMPRODUCT(--(LEN(A1:A3)=3),B1:B3)', 6],
        ['SUMPRODUCT(3,B2,C1)', 60],
        ['SUMPRODUCT(B1:B3,C1:C2)', '#VALUE!'],
        ['SUMPRODUCT(A1:A3,B1:B3)', 0],
        ['SUMPRODUCT(B1:B4,C1:C4)', '#N/A'],
      ],
      ctx,
    );
  });

  it('a list of criteria gives a list of counts', () => {
    check(
      [
        ['SUM(COUNTIFS(A1:A4,{"bar","baz"}))', 3],
        ['SUM(COUNTIF(A1:A4,{"bar","qux"}))', 3],
        ['SUM(SUMIF(A1:A4,{"bar","baz"},B1:B4))', 7],
      ],
      ctx,
    );
  });

  it('INDEX and MATCH read an array', () => {
    check(
      [
        ['INDEX({1,2;3,4},2,1)', 3],
        ['MATCH("b",{"a","b","c"},0)', 2],
        ['MATCH(5,{1,4,6})', 2],
      ],
      ctx,
    );
  });
});

describe('formula results: criteria', () => {
  const ctx = sheet([
    [1, 10],
    ['1', 20],
    ['apple', 30],
    [null, 40],
    ['#N/A', 50],
    [true, 60],
    ['', 70],
    [3, 80],
  ]);

  it('meet a number written as text, an error, a logical and an empty cell', () => {
    check(
      [
        ['COUNTIF(A1:A8,1)', 2],
        ['COUNTIF(A1:A8,"1")', 2],
        ['COUNTIF(A1:A8,"#N/A")', 1],
        ['COUNTIF(A1:A8,TRUE)', 1],
        ['COUNTIF(A1:A8,">1")', 1],
        ['COUNTIF(A1:A8,"a*")', 1],
        ['COUNTIF(A1:A8,"")', 2],
        ['COUNTIF(A1:A8,"=")', 1],
        ['COUNTIF(A1:A8,"<>")', 7],
        ['COUNTIF(A1:A8,"<>apple")', 7],
        ['COUNTIF(A1:A20,"<>apple")', 19],
      ],
      ctx,
    );
  });

  it('SUMIF adds as many cells as it tests, from the first of the other range on', () => {
    check(
      [
        ['SUMIF(A1:A8,1,B1)', 30],
        ['SUMIF(A1:A8,"",B1:B8)', 110],
        ['AVERAGEIF(A1:A8,">0",B1:B8)', 45],
        ['SUMIFS(B1:B8,A1:A8,"<>apple",B1:B8,">40")', 260],
      ],
      ctx,
    );
  });

  it('costs in step with the cells, whatever is asked', () => {
    expectLinear((n) => {
      const cells = sheet(Array.from({ length: n }, (_, i) => [`text ${i}`, i]));
      return () => result('SUMIF(A:A,"<>text 5",B:B)', cells);
    }, 32_000);
  });
});

describe('formula results: lookups', () => {
  it('an empty value asks for 0', () => {
    const ctx = sheet([
      ['x', 1, null],
      ['y', 2, null],
    ]);
    check(
      [
        ['VLOOKUP(C1,A1:B2,2)', '#N/A'],
        ['VLOOKUP(C1,A1:B2,2,FALSE)', '#N/A'],
        ['IF(ISNA(VLOOKUP(C1,A1:B2,2)),0,1)', 0],
      ],
      ctx,
    );
  });

  it('look by halves, so that an unsorted list gives the cell Excel finds', () => {
    // The header row of the sheet: STRING lies after DOUBLE and BLANK.
    const header = ['INTEGRAL', 'DOUBLE', 'BLANK', 'STRING', 'REF', 'AREA (rows)', null];
    const ctx = sheet([header, [0, 0.5, null, 'found', 7, 1, 2], [1, 2, 2, 4, 5, 5, 9]]);
    check(
      [
        ['HLOOKUP("STRING",A1:G2,2)', 'found'],
        ['MATCH(5,A3:G3)', 6],
        ['MATCH(0,A3:G3)', '#N/A'],
        ['MATCH(10,A3:G3)', 7],
      ],
      ctx,
    );
  });
});

describe('formula results: text', () => {
  it('SEARCH takes wildcards and FIND does not', () => {
    check([
      ['SEARCH("n","printer")', 4],
      ['SEARCH("S","nospaces",4)', 8],
      ['SEARCH("p?i","a pri")', 3],
      ['SEARCH("p*e","a printer")', 3],
      ['SEARCH("~*","a*b")', 2],
      ['FIND("?","a?b")', 2],
      ['FIND("p?i","a pri")', '#VALUE!'],
      ['SEARCH("","abc",2)', 2],
    ]);
  });

  it('TRIM takes spaces only, CHAR and CODE the code page of Windows', () => {
    check([
      ['TRIM("  sp   ace s ")', 'sp ace s'],
      ['CODE(CHAR(128))', 128],
      ['CHAR(128)', '€'],
      ['PROPER("élan VITAL 2nd")', 'Élan Vital 2Nd'],
    ]);
  });

  it('trims a long run of spaces in step with its length', () => {
    expectLinear((n) => {
      const cells = sheet([[`a${' '.repeat(n)}b`, `-${' '.repeat(n)}x`]]);
      return () => [result('TRIM(A1)', cells), result('B1+1', cells)];
    }, 32_000);
  });
});

describe('formula results: another workbook', () => {
  it('is told of, not taken for an error of the formula', () => {
    for (const formula of [
      '[1]Sheet1!A1',
      "'[Book 2.xlsx]Sheet1'!A1",
      '[1]!Rate',
      'SUM([1]Sheet1!A1:B2)',
    ]) {
      const told: Array<string> = [];
      result(formula, { ...sheet([], told), sheetIndex: () => undefined });
      expect([formula, told[0]]).toEqual([formula, 'another workbook']);
    }
  });
});

describe('formula results: the functions of worksheets', () => {
  it('writes a number out as a cell of the format would', () => {
    check([
      ['TEXT(1234.567,"#,##0.00")', '1,234.57'],
      ['TEXT(0.285,"0.0%")', '28.5%'],
      ['TEXT(1234567898,"(###) ###-####")', '(123) 456-7898'],
      ['TEXT(1234,"0000000")', '0001234'],
      ['TEXT(12200000,"0.00E+00")', '1.22E+07'],
      ['TEXT(1.2345678912,"General")', '1.234567891'],
      ['TEXT(110000000000,"General")', '1.1E+11'],
      ['TEXT(DATE(2026,12,23),"dddd, d mmmm yyyy")', 'Wednesday, 23 December 2026'],
      ['TEXT("2008-02-29","yyyy")', '2008'],
      ['TEXT("abc","0.00")', 'abc'],
      ['TEXT("abc","0;0;0;-@-")', '-abc-'],
      ['TEXT(TRUE,";;;-@-")', '-TRUE-'],
      ['TEXT(#N/A,"0")', '#N/A'],
      ['TEXT(1,"")', ''],
      ['FIXED(1234.567,1)', '1,234.6'],
      ['FIXED(1234.567,-1)', '1,230'],
      ['FIXED(-1234.567,-1,TRUE)', '-1230'],
      ['FIXED(44.332)', '44.33'],
    ]);
  });

  it('tells of a format it would only guess at', () => {
    const told: Array<string> = [];
    const ctx = sheet([], told);
    result('TEXT(45000,"TT.MM.JJJJ")', ctx);
    result('TEXT(1234.5,"#.#|E+|#")', ctx);
    result('TEXT(-0.5,"h:mm")', ctx);
    result('TEXT(3.14,"s @ [h]")', ctx);
    expect(told).toEqual([
      'a number format in the letters of another language',
      'the number format #.#|E+|#',
      'a time before the first day, written out',
      'the number format s @ [h]',
    ]);
  });

  it('finds the last that is not greater with LOOKUP', () => {
    const ctx = sheet([
      [1, 'one', 5],
      [3, 'three', 6],
      [7, 'seven', 7],
    ]);
    check(
      [
        ['LOOKUP(5,A1:A3,B1:B3)', 'three'],
        ['LOOKUP(0,A1:A3,B1:B3)', '#N/A'],
        ['LOOKUP(9,A1:A3)', 7],
        ['LOOKUP(4,A1:C3)', 6],
        ['LOOKUP(6,{0,5,8},{"a","b","c"})', 'b'],
        ['LOOKUP("C",{"a","b","c","d";1,2,3,4})', 3],
      ],
      ctx,
    );
  });

  it('finds an equal, the next smaller or greater, or a pattern with XLOOKUP', () => {
    const ctx = sheet([
      [10, 'ten', 1],
      [20, 'twenty', 2],
      [10, 'again', 3],
      [40, 'forty', 4],
    ]);
    check(
      [
        ['XLOOKUP(10,A1:A4,B1:B4)', 'ten'],
        ['XLOOKUP(10,A1:A4,B1:B4,,0,-1)', 'again'],
        ['XLOOKUP(30,A1:A4,B1:B4)', '#N/A'],
        ['XLOOKUP(30,A1:A4,B1:B4,"none")', 'none'],
        ['XLOOKUP(30,A1:A4,B1:B4,,-1)', 'twenty'],
        ['XLOOKUP(30,A1:A4,B1:B4,,1)', 'forty'],
        ['XLOOKUP(5,A1:A4,B1:B4,,-1)', '#N/A'],
        ['XLOOKUP("t*y",B1:B4,A1:A4,,2)', 20],
        ['SUM(XLOOKUP("forty",B1:B4,A1:C4))', 44],
        ['XLOOKUP(40,A1:A4,B1:B4,,3)', '#VALUE!'],
      ],
      ctx,
    );
    const told: Array<string> = [];
    result('XLOOKUP(20,A1:A3,B1:B3,,0,2)', sheet([[30], [20], [40]], told));
    expect(told).toEqual(['a search by halves of a list that is not sorted']);
  });

  it('takes the least and the greatest of what fits', () => {
    const ctx = sheet([
      [89, 'a'],
      [93, 'b'],
      [96, 'b'],
      [85, 'a'],
    ]);
    check(
      [
        ['MINIFS(A1:A4,B1:B4,"b")', 93],
        ['MAXIFS(A1:A4,B1:B4,"a")', 89],
        ['MAXIFS(A1:A4,B1:B4,"c")', 0],
      ],
      ctx,
    );
  });

  it('makes references of numbers and texts', () => {
    const ctx = sheet([
      [1, 2, 'B1'],
      [3, 4, 'A1:B2'],
      [5, 6, 'no such'],
    ]);
    check(
      [
        ['OFFSET(A1,1,1)', 4],
        ['OFFSET(A1,"2.1","1.9")', 6],
        ['SUM(OFFSET(A1:B2,1,0))', 18],
        ['SUM(OFFSET(A1:B2,0,0,3,1))', 9],
        ['SUM(OFFSET(B3,0,0,-2,-2))', 18],
        ['OFFSET(A1,-1,0)', '#REF!'],
        ['INDIRECT(C1)', 2],
        ['SUM(INDIRECT(C2))', 10],
        ['INDIRECT(C3)', '#REF!'],
        ['SUM(A1:INDEX(B1:B3,2))', 10],
        ['SUM(A1:INDIRECT(ADDRESS(2,2)))', 10],
        ['ADDRESS(2,3)', '$C$2'],
        ['ADDRESS(2,3,2)', 'C$2'],
        ['ADDRESS(2,3,2,FALSE)', 'R2C[3]'],
        ['ADDRESS(2,3,3,TRUE,"[Book1]Sheet1")', '[Book1]Sheet1!$C2'],
        ['ADDRESS(2,3,1,FALSE,"EXCEL SHEET")', "'EXCEL SHEET'!R2C3"],
        ['ADDRESS(0,3)', '#VALUE!'],
        ['HYPERLINK("http://poi.apache.org")', 'http://poi.apache.org'],
        ['HYPERLINK("http://poi.apache.org","POI")', 'POI'],
      ],
      ctx,
    );
  });

  it('works a loan out', () => {
    check([
      ['PMT(0.01,10,1)', -0.10558207655117136],
      ['PMT("0.01","12","200","-300",TRUE)', 5.82661274042987],
      ['PMT(0,10,1000)', -100],
      ['FV(0.01,10,100)', -1046.2212541120473],
      ['PV(0.1,10,1)', -6.1445671057046853],
      ['NPER(0.01,1,10)', -9.5785940398131615],
      ['ROUND(NPER(0.12/12,-100,-1000,10000,1),7)', 59.6738657],
      ['ROUND(IPMT(0.1/12,1,36,8000),2)', -66.67],
      ['ROUND(IPMT(0.1,3,3,8000),2)', -292.45],
      ['ROUND(PPMT(0.1/12,1,24,2000),2)', -75.62],
      ['ROUND(PPMT(0.08,10,10,200000),2)', -27598.05],
      ['PPMT(0.08,11,10,200000)', '#NUM!'],
      ['ROUND(NPV(10%,-10000,3000,4200,6800),2)', 1188.44],
    ]);
  });

  it('counts working days and years of 360 days', () => {
    check([
      ['WORKDAY(DATE(2008,10,1),151)', 39933],
      ['WORKDAY(DATE(2008,10,1),151,{39778,39786,39834})', 39938],
      ['WORKDAY(DATE(2026,12,21),-1)', 46374],
      ['NETWORKDAYS(DATE(2012,10,1),DATE(2013,3,1))', 110],
      ['NETWORKDAYS(DATE(2012,10,1),DATE(2013,3,1),DATE(2012,11,22))', 109],
      ['NETWORKDAYS(DATE(2013,3,1),DATE(2012,10,1))', -110],
      ['DAYS360(DATE(1972,2,16),DATE(2012,2,16))', 14400],
      ['DAYS360(DATE(2011,1,30),DATE(2011,2,1))', 1],
      ['DAYS360(DATE(2011,1,1),DATE(2011,12,31))', 360],
      ['DAYS360(DATE(2011,1,31),DATE(2011,12,31),TRUE)', 330],
      ['TIMEVALUE("0:5")', 5 / 1440],
      ['DATEVALUE("2008-02-29")', 39507],
      ['DATEVALUE("39507")', '#VALUE!'],
    ]);
  });

  it('rounds towards and away from 0 as the mode says', () => {
    check([
      ['CEILING.MATH(24.3,5)', 25],
      ['CEILING.MATH(6.7)', 7],
      ['CEILING.MATH(-8.1,2)', -8],
      ['CEILING.MATH(-5.5,2,-1)', -6],
      ['FLOOR.MATH(24.3,5)', 20],
      ['FLOOR.MATH(-8.1,2)', -10],
      ['FLOOR.MATH(-5.5,2,-1)', -4],
      ['FLOOR.PRECISE(-3.2,-1)', -4],
      ['ISO.CEILING(-4.3,-2)', -4],
      ['CEILING.MATH(6.3,0.7)', 6.3],
    ]);
  });

  it('turns a table on its side', () => {
    const ctx = sheet([
      [1, 2, 3],
      [4, 5, 6],
    ]);
    check(
      [
        ['INDEX(TRANSPOSE(A1:C2),3,2)', 6],
        ['ROWS(TRANSPOSE(A1:C2))', 3],
        ['T(A1:C2)', ''],
      ],
      ctx,
    );
  });

  it('tells what it cannot work out', () => {
    const told: Array<string> = [];
    const ctx = sheet([[1]], told);
    result('SUBTOTAL(9,A1:A2)', ctx);
    result('SUM(First:Last!A1)', ctx);
    result('INDIRECT("R1C1",FALSE)', ctx);
    result('WORKDAY(1,1E+9)', ctx);
    expect(told).toEqual([
      'the function SUBTOTAL',
      'a reference across several sheets',
      'INDIRECT of a reference written R1C1',
      'a day too many working days away',
    ]);
  });
});
