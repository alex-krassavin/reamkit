// The formulas of a BIFF8 workbook (MS-XLS Rgce) as the text an .xlsx writes: a
// parsed expression is a run of tokens in reverse Polish order, and a stack of
// texts puts it back. The parentheses the author typed are tokens of their own
// (PtgParen), so nothing here weighs one operator against another.
//
// A token this has no words for ends it, and the formula is not read: a wrong
// formula would paint the wrong cells, and say so to no one.

/** Where a formula stands: what its relative references count from. */
export interface FormulaCell {
  readonly row: number;
  readonly column: number;
}

/** What of the workbook a formula's tokens point at. */
export interface FormulaBook {
  /** The name a PtgName means: `index` counts the workbook's Lbl records from 1. */
  readonly name: (index: number) => string | undefined;
  /** The sheet a 3-D reference's ixti names; undefined where it is another workbook's. */
  readonly sheet: (ixti: number) => string | undefined;
  /** What a PtgNameX means: an add-in's function, by its place among the link's names from 1. */
  readonly external: (ixti: number, index: number) => string | undefined;
}

/** The last row and column of a BIFF8 sheet, and of an .xlsx one. */
const BIFF_ROWS = 0x10000;
const BIFF_COLUMNS = 0x100;
const GRID_ROWS = 0x100000;
const GRID_COLUMNS = 0x4000;

/** The binary operators, 0x03–0x11, by token. */
const BINARY: ReadonlyArray<string> = [
  '+',
  '-',
  '*',
  '/',
  '^',
  '&',
  '<',
  '<=',
  '=',
  '>=',
  '>',
  '<>',
  ' ', // PtgIsect
  ',', // PtgUnion
  ':', // PtgRange
];

const ERRORS: ReadonlyMap<number, string> = new Map([
  [0x00, '#NULL!'],
  [0x07, '#DIV/0!'],
  [0x0f, '#VALUE!'],
  [0x17, '#REF!'],
  [0x1d, '#NAME?'],
  [0x24, '#NUM!'],
  [0x2a, '#N/A'],
]);

// PtgAttr: the kinds that carry a jump and mean nothing to the text, and the one
// that is a SUM of a single argument. PtgAttrChoose carries a table of jumps.
const ATTR_CHOOSE = 0x04;
const ATTR_SUM = 0x10;

/** Ftab's index of a call by name: a macro, an add-in's or a later Excel's function. */
const BY_NAME = 0x00ff;

// The functions a workbook newer than the format calls by name, `_xlfn.` before
// it, and an .xlsx writes plainly: those of Excel 2007.
const PLAIN_IN_XLSX = new Set([
  'IFERROR',
  'COUNTIFS',
  'SUMIFS',
  'AVERAGEIF',
  'AVERAGEIFS',
  'CUBEKPIMEMBER',
  'CUBEMEMBER',
  'CUBEMEMBERPROPERTY',
  'CUBERANKEDMEMBER',
  'CUBESET',
  'CUBESETCOUNT',
  'CUBEVALUE',
]);

// Ftab, sixteen to a line: the worksheet functions, and after a
// colon how many arguments one takes that a PtgFunc calls, whose token does not
// say. `-` is a macro sheet's, which no cell can call.
const FTAB = // 000
  (
    'COUNT IF ISNA:1 ISERROR:1 SUM AVERAGE MIN MAX ROW COLUMN NA:0 NPV STDEV DOLLAR FIXED SIN:1 ' +
    'COS:1 TAN:1 ATAN:1 PI:0 SQRT:1 EXP:1 LN:1 LOG10:1 ABS:1 INT:1 SIGN:1 ROUND:2 LOOKUP INDEX REPT:2 MID:3 ' +
    'LEN:1 VALUE:1 TRUE:0 FALSE:0 AND OR NOT:1 MOD:2 DCOUNT:3 DSUM:3 DAVERAGE:3 DMIN:3 DMAX:3 DSTDEV:3 VAR DVAR:3 ' +
    'TEXT:2 LINEST TREND LOGEST GROWTH - - - PV FV NPER PMT RATE MIRR:3 IRR RAND:0 ' +
    // 040
    'MATCH DATE:3 TIME:3 DAY:1 MONTH:1 YEAR:1 WEEKDAY HOUR:1 MINUTE:1 SECOND:1 NOW:0 AREAS:1 ROWS:1 COLUMNS:1 OFFSET - ' +
    '- - SEARCH TRANSPOSE:1 - - TYPE:1 - - - - - - - - - ' +
    '- ATAN2:2 ASIN:1 ACOS:1 CHOOSE HLOOKUP VLOOKUP - - ISREF:1 - - - LOG - CHAR:1 ' +
    'LOWER:1 UPPER:1 PROPER:1 LEFT RIGHT EXACT:2 TRIM:1 REPLACE:4 SUBSTITUTE CODE:1 - - FIND CELL ISERR:1 ISTEXT:1 ' +
    // 080
    'ISNUMBER:1 ISBLANK:1 T:1 N:1 - - - - - - - - DATEVALUE:1 TIMEVALUE:1 SLN:3 SYD:4 ' +
    'DDB - - - INDIRECT - CALL - - - - - - - - - ' +
    '- - CLEAN:1 MDETERM:1 MINVERSE:1 MMULT:2 - IPMT PPMT COUNTA - - - - - - ' +
    '- - - - - - - PRODUCT FACT:1 - - - - DPRODUCT:3 ISNONTEXT:1 - ' +
    // 0C0
    '- STDEVP VARP DSTDEVP:3 DVARP:3 TRUNC ISLOGICAL:1 DCOUNTA:3 - - - - USDOLLAR FINDB SEARCHB REPLACEB:4 ' +
    'LEFTB RIGHTB MIDB:3 LENB:1 ROUNDUP:2 ROUNDDOWN:2 ASC:1 DBCS:1 RANK - - ADDRESS DAYS360 TODAY:0 VDB - ' +
    '- - - MEDIAN SUMPRODUCT SINH:1 COSH:1 TANH:1 ASINH:1 ACOSH:1 ATANH:1 DGET:3 - - - - ' +
    '- - - - INFO:1 - - DB - - - - FREQUENCY:2 - - - ' +
    // 100
    '- - - - - ERROR.TYPE:1 - - - - - REGISTER.ID - AVEDEV BETADIST GAMMALN:1 ' +
    'BETAINV BINOMDIST:4 CHIDIST:2 CHIINV:2 COMBIN:2 CONFIDENCE:3 CRITBINOM:3 EVEN:1 EXPONDIST:3 FDIST:3 FINV:3 FISHER:1 FISHERINV:1 FLOOR:2 GAMMADIST:4 GAMMAINV:3 ' +
    'CEILING:2 HYPGEOMDIST:4 LOGNORMDIST:3 LOGINV:3 NEGBINOMDIST:3 NORMDIST:4 NORMSDIST:1 NORMINV:3 NORMSINV:1 STANDARDIZE:3 ODD:1 PERMUT:2 POISSON:3 TDIST:3 WEIBULL:4 SUMXMY2:2 ' +
    'SUMX2MY2:2 SUMX2PY2:2 CHITEST:2 CORREL:2 COVAR:2 FORECAST:3 FTEST:2 INTERCEPT:2 PEARSON:2 RSQ:2 STEYX:2 SLOPE:2 TTEST:4 PROB DEVSQ GEOMEAN ' +
    // 140
    'HARMEAN SUMSQ KURT SKEW ZTEST LARGE:2 SMALL:2 QUARTILE:2 PERCENTILE:2 PERCENTRANK MODE TRIMMEAN:2 TINV:2 - - - ' +
    'CONCATENATE POWER:2 - - - - RADIANS:1 DEGREES:1 SUBTOTAL SUMIF COUNTIF:2 COUNTBLANK:1 - - ISPMT:4 DATEDIF:3 ' +
    'DATESTRING:1 NUMBERSTRING:2 ROMAN - - - GETPIVOTDATA HYPERLINK PHONETIC:1 AVERAGEA MAXA MINA STDEVPA VARPA STDEVA VARA ' +
    'BAHTTEXT:1 THAIDAYOFWEEK:1 THAIDIGIT:1 THAIMONTHOFYEAR:1 THAINUMSOUND:1 THAINUMSTRING:1 THAISTRINGLENGTH:1 ISTHAIDIGIT:1 ROUNDBAHTDOWN:1 ROUNDBAHTUP:1 THAIYEAR:1 RTD'
  )
    .split(' ')
    .map((entry) => {
      const [name = '-', args] = entry.split(':');
      return name === '-' ? undefined : { name, ...(args ? { args: Number(args) } : {}) };
    });

/**
 * A parsed formula (Rgce) as text.
 *
 * @param rgce The tokens, without the count before them.
 * @param book What the workbook calls its names and sheets.
 * @param cell The cell the formula is written for: a relative reference is
 *   written as that cell would have it.
 * @param inName Whether it is a name's formula, whose 3-D references count from
 *   the cell that uses the name (RgceLocRel).
 * @returns The formula without its `=`, or undefined where some token has no words.
 */
export function biffFormulaText(
  rgce: Uint8Array,
  book: FormulaBook,
  cell: FormulaCell = { row: 0, column: 0 },
  inName = false,
): string | undefined {
  const view = new DataView(rgce.buffer, rgce.byteOffset, rgce.byteLength);
  const stack: Array<string> = [];
  let at = 0;

  const u8 = (): number => view.getUint8(at++);
  const u16 = (): number => {
    at += 2;
    return view.getUint16(at - 2, true);
  };
  const call = (name: string, args: number): boolean => {
    if (args > stack.length) return false;
    stack.push(`${name}(${stack.splice(stack.length - args, args).join(',')})`);
    return true;
  };

  // One corner of a reference: its row, and the word that holds its column and
  // which of the two are relative. `offsets` where a relative part is a distance.
  const corner = (row: number, word: number, offsets: boolean): readonly [string, string] => {
    const column = word & 0x3fff;
    const columnRelative = (word & 0x4000) !== 0;
    const rowRelative = (word & 0x8000) !== 0;
    const r = rowRelative && offsets ? moved(cell.row, row, BIFF_ROWS, GRID_ROWS) : row;
    const c =
      columnRelative && offsets
        ? moved(cell.column, column, BIFF_COLUMNS, GRID_COLUMNS)
        : column & 0xff;
    return [`${columnRelative ? '' : '$'}${columnLetters(c)}`, `${rowRelative ? '' : '$'}${r + 1}`];
  };
  const cellRef = (offsets: boolean): string => {
    const row = u16();
    const [c, r] = corner(row, u16(), offsets);
    return c + r;
  };
  const areaRef = (offsets: boolean): string => {
    const [r0, r1, c0, c1] = [u16(), u16(), u16(), u16()];
    // The whole of a column is A1:A65536 here and A1:A1048576 in an .xlsx.
    const whole = (first: number, last: number, end: number): boolean =>
      first === 0 && last === end - 1;
    const [left, top] = corner(r0, c0, offsets);
    const [right, bottom] = corner(r1, c1, offsets);
    if (whole(r0, r1, BIFF_ROWS)) return `${left}:${right}`;
    if (whole(c0 & 0x3fff, c1 & 0x3fff, BIFF_COLUMNS)) return `${top}:${bottom}`;
    return `${left}${top}:${right}${bottom}`;
  };

  try {
    while (at < rgce.length) {
      const ptg = u8();
      if (ptg >= 0x03 && ptg <= 0x11) {
        const right = stack.pop();
        const left = stack.pop();
        if (left === undefined || right === undefined) return undefined;
        stack.push(`${left}${BINARY[ptg - 0x03]!}${right}`);
        continue;
      }
      if (ptg >= 0x12 && ptg <= 0x15) {
        const x = stack.pop();
        if (x === undefined) return undefined;
        stack.push([`+${x}`, `-${x}`, `${x}%`, `(${x})`][ptg - 0x12]!);
        continue;
      }
      // An operand's token has its class in bits 5 and 6: reference, value, array.
      switch (ptg < 0x20 ? ptg : 0x20 | (ptg & 0x1f)) {
        case 0x16: // PtgMissArg
          stack.push('');
          break;
        case 0x17: {
          const count = u8();
          const wide = (u8() & 0x01) !== 0;
          let text = '';
          for (let i = 0; i < count; i++) text += String.fromCharCode(wide ? u16() : u8());
          stack.push(`"${text.replace(/"/g, '""')}"`);
          break;
        }
        case 0x19: {
          const kind = u8();
          const data = u16();
          if (kind === ATTR_CHOOSE) at += 2 * (data + 1);
          else if (kind === ATTR_SUM && !call('SUM', 1)) return undefined;
          break;
        }
        case 0x1c: {
          const error = ERRORS.get(u8());
          if (error === undefined) return undefined;
          stack.push(error);
          break;
        }
        case 0x1d:
          stack.push(u8() !== 0 ? 'TRUE' : 'FALSE');
          break;
        case 0x1e:
          stack.push(String(u16()));
          break;
        case 0x1f:
          at += 8;
          stack.push(String(view.getFloat64(at - 8, true)).toUpperCase());
          break;
        case 0x21: {
          const fn = FTAB[u16()];
          if (fn?.args === undefined || !call(fn.name, fn.args)) return undefined;
          break;
        }
        case 0x22: {
          const args = u8() & 0x7f;
          const index = u16() & 0x7fff;
          if (index === BY_NAME) {
            // The first argument is the function's name.
            const name = args > 0 ? stack.splice(stack.length - args, 1)[0] : undefined;
            if (name === undefined || !call(functionName(name), args - 1)) return undefined;
          } else {
            const fn = FTAB[index];
            if (fn === undefined || !call(fn.name, args)) return undefined;
          }
          break;
        }
        case 0x23: {
          const name = book.name(u16());
          at += 2;
          if (name === undefined) return undefined;
          stack.push(name);
          break;
        }
        case 0x39: {
          const ixti = u16();
          const name = book.external(ixti, u16());
          at += 2;
          if (name === undefined) return undefined;
          stack.push(name);
          break;
        }
        case 0x24:
          stack.push(cellRef(false));
          break;
        case 0x25:
          stack.push(areaRef(false));
          break;
        case 0x2c:
          stack.push(cellRef(true));
          break;
        case 0x2d:
          stack.push(areaRef(true));
          break;
        // What follows is the expression itself, and these only say how long it
        // is and what Excel last found it to be.
        case 0x26:
        case 0x27:
        case 0x28:
          at += 6;
          break;
        case 0x29:
          at += 2;
          break;
        case 0x2a:
          at += 4;
          stack.push('#REF!');
          break;
        case 0x2b:
          at += 8;
          stack.push('#REF!');
          break;
        case 0x3a:
        case 0x3b:
        case 0x3c:
        case 0x3d: {
          const sheet = book.sheet(u16());
          if (sheet === undefined) return undefined;
          const kind = ptg & 0x1f;
          if (kind >= 0x1c) at += kind === 0x1c ? 4 : 8;
          const ref = kind === 0x1a ? cellRef(inName) : kind === 0x1b ? areaRef(inName) : '#REF!';
          stack.push(`${quotedSheet(sheet)}!${ref}`);
          break;
        }
        default:
          return undefined; // a shared or an array formula, one in a table's own words
      }
    }
  } catch (error) {
    if (error instanceof RangeError) return undefined; // the tokens end inside one
    throw error;
  }
  return stack.length === 1 ? stack[0] : undefined;
}

// A relative reference's distance, which BIFF8 counts round its own smaller grid:
// one to the left of column A is IV there, and XFD on the grid the text is for.
function moved(from: number, distance: number, small: number, grid: number): number {
  const d = distance % small;
  const to = from + (d >= small / 2 ? d - small : d);
  return to < 0 ? to + grid : to % small;
}

function functionName(name: string): string {
  const plain = name.replace(/^_xlfn\./i, '');
  const known = PLAIN_IN_XLSX.has(plain.toUpperCase()) || FTAB.some((fn) => fn?.name === plain);
  return known ? plain : name;
}

/** A sheet's name as a formula writes it: in quotes where it could be read as anything else. */
export function quotedSheet(name: string): string {
  const plain =
    /^[\p{L}_][\p{L}\p{N}_.]*$/u.test(name) &&
    !/^[A-Z]{1,3}\d+$/i.test(name) &&
    !/^(?:r\d*c\d*|r\d*|c\d*|true|false)$/i.test(name);
  return plain ? name : `'${name.replace(/'/g, "''")}'`;
}

/** A column's letters: 0 is A. */
export function columnLetters(column: number): string {
  let n = column + 1;
  let letters = '';
  while (n > 0) {
    n--;
    letters = String.fromCharCode(65 + (n % 26)) + letters;
    n = Math.floor(n / 26);
  }
  return letters;
}
