// ECMA-376 Part 1 §18.5.1.3 — a written table's columns are named by its header cells.

import type { ExcelTable, WorksheetCell } from '@/core/spreadsheet-model';
import type { Loss } from '@/core/ir';
import type { SheetDoc } from '@/core/ir/sheet';

import { FEATURES } from '@/core/ir';
import { resolveCellText } from '@/excel/print-model';

/** The new names of a table's columns, by the old ones, lower-cased. */
type Renamed = ReadonlyMap<string, string>;

/**
 * Name the columns of every table as its header cells do, in the formulas too. Excel
 * takes a table whose header says otherwise for a broken one, and a header that was
 * changed is not to live on in the table's names. Where two header cells say the same,
 * or one holds no text, the table is written without a header: its first row is then
 * a row of plain cells over it.
 *
 * @param doc The workbook.
 * @returns The workbook, itself where every header names its columns; what a formula of
 *          the file becomes by the new names; and the losses.
 */
export function withHeaderNames(doc: SheetDoc): {
  readonly doc: SheetDoc;
  readonly named: (formula: string) => string;
  readonly losses: ReadonlyArray<Loss>;
} {
  const losses: Array<Loss> = [];
  const renamed = new Map<string, Renamed>();
  const textOf = (cell: WorksheetCell | undefined): string | undefined => {
    const text = cell ? resolveCellText(cell, doc.sharedStrings, doc.styles, doc.date1904) : '';
    return !cell || cell.type === 's' || cell.type === 'inlineStr' || cell.type === 'str' || !text
      ? text
      : undefined;
  };
  const sheets = doc.sheets.map((sheet) => {
    const { tables } = sheet.grid;
    if (!tables?.some((table) => table.headerRowCount > 0)) return sheet;
    const rows = new Set(tables.map((table) => table.ref.startRow));
    const headers = new Map(
      sheet.grid.cells
        .filter(({ row }) => rows.has(row))
        .map((cell) => [`${cell.row} ${cell.column}`, cell]),
    );
    const written = tables.flatMap((table): Array<ExcelTable> => {
      const { ref } = table;
      const width = ref.endColumn - ref.startColumn + 1;
      const was = Array.from({ length: width }, (_, c) => table.columns?.[c] ?? `Column${c + 1}`);
      if (table.headerRowCount === 0) return [table];
      const texts = was.map((_, c) =>
        textOf(headers.get(`${ref.startRow} ${ref.startColumn + c}`)),
      );
      const columns = namesOf(texts);
      const now = columns ?? was.map((_, c) => `Column${c + 1}`);
      if (now.every((name, c) => name === was[c]) && columns) return [table];
      if (table.name) {
        const names = was.map((name, c) => [name.toLowerCase(), now[c]!] as const);
        renamed.set(table.name.toLowerCase(), new Map(names));
      }
      if (columns) return [{ ...table, columns }];
      losses.push({
        severity: 'degraded',
        feature: FEATURES.tables,
        detail: `the header of table "${table.name ?? ''}" does not name each of its columns; the table is written without it`,
        where: `sheet "${sheet.name}"`,
      });
      const { autoFilter: _, columns: __, ...rest } = table;
      return ref.startRow === ref.endRow
        ? []
        : [
            {
              ...rest,
              ref: { ...ref, startRow: ref.startRow + 1 },
              headerRowCount: 0,
              autoFilter: false,
              columns: now,
            },
          ];
    });
    return written.length === tables.length && written.every((table, i) => table === tables[i])
      ? sheet
      : { ...sheet, grid: { ...sheet.grid, tables: written } };
  });
  const named = (formula: string): string => withNames(formula, renamed);
  if (sheets.every((sheet, i) => sheet === doc.sheets[i])) return { doc, named, losses };
  return {
    doc: {
      ...doc,
      sheets: sheets.map((sheet) => ({
        ...sheet,
        grid: { ...sheet.grid, cells: sheet.grid.cells.map((cell) => inCell(cell, renamed)) },
      })),
      definedNames: doc.definedNames.map((name) => ({
        ...name,
        value: withNames(name.value, renamed),
      })),
    },
    named,
    losses,
  };
}

/** The longest name a column can have. */
const LONGEST_NAME = 255;

/**
 * The columns' names by their header cells: what those say, blanks at their ends too,
 * and `Column1` where one is empty.
 */
function namesOf(texts: ReadonlyArray<string | undefined>): ReadonlyArray<string> | undefined {
  const names = texts.map((text, c) => (text === '' ? `Column${c + 1}` : text));
  const isWhole = (all: typeof names): all is Array<string> =>
    all.every((name) => name !== undefined && name.length <= LONGEST_NAME);
  if (!isWhole(names)) return undefined;
  return new Set(names.map((name) => name.toLowerCase())).size === names.length ? names : undefined;
}

/**
 * §22.9.2.19 — a column's name as an attribute has it: a line break in it is spelled.
 *
 * @param name The name.
 * @returns The attribute's value, its markup still to be escaped.
 */
export const spelledName = (name: string): string =>
  name
    .replace(/_(?=x[0-9A-Fa-f]{4}_)/g, '_x005f_')
    .replace(/[\t\n\r]/g, (c) => `_x${c.charCodeAt(0).toString(16).padStart(4, '0')}_`);

function inCell(cell: WorksheetCell, tables: ReadonlyMap<string, Renamed>): WorksheetCell {
  const { formula } = cell;
  if (!formula?.text?.includes('[')) return cell;
  const text = withNames(formula.text, tables);
  return text === formula.text ? cell : { ...cell, formula: { ...formula, text } };
}

// A text, a quoted sheet, or a word with a bracket after it.
const TABLE = /"[^"]*"|'[^']*'|(?<![\p{L}\p{N}_.\\])([\p{L}_\\][\p{L}\p{N}_.\\]*)\[/gu;

/** §18.17.6 — a formula whose structured references name the columns anew. */
function withNames(formula: string, tables: ReadonlyMap<string, Renamed>): string {
  if (tables.size === 0 || !formula.includes('[')) return formula;
  let out = '';
  let at = 0;
  TABLE.lastIndex = 0;
  for (let found = TABLE.exec(formula); found; found = TABLE.exec(formula)) {
    const names = found[1] && tables.get(found[1].toLowerCase());
    if (!names) continue;
    const start = found.index + found[0].length;
    const end = closing(formula, start);
    if (end === undefined) break;
    out += formula.slice(at, start) + inBrackets(formula.slice(start, end), names);
    at = end;
    TABLE.lastIndex = end;
  }
  return out + formula.slice(at);
}

/** Where the bracket closes that is open at `start`: an apostrophe spells the next character. */
function closing(formula: string, start: number): number | undefined {
  let depth = 1;
  for (let i = start; i < formula.length; i++) {
    if (formula[i] === "'") i++;
    else if (formula[i] === '[') depth++;
    else if (formula[i] === ']' && --depth === 0) return i;
  }
  return undefined;
}

const spell = (name: string): string => name.replace(/['#@[\]]/g, "'$&");

/**
 * §18.17 — what stands in a table's brackets for one whole column: its name alone, as in
 * 592 of 593 references of Excel's own; in brackets of its own where a blank is at an
 * end of it, as in the other, `[[Field 4 ]]` of table-sample.xlsx.
 *
 * @param name The column's name.
 * @returns The name as a formula has it.
 */
export const inTableBrackets = (name: string): string =>
  /^\s|\s$/.test(name) ? `[${spell(name)}]` : spell(name);

/** One column's name, in brackets of its own or in the table's: an apostrophe spells the next character. */
const ALONE = /^(?:\[((?:'.|[^'[\]])+)\]|((?:'.|[^'[\]])+))$/su;

/** What stands in a table's brackets: one column's name, or items in brackets of their own. */
function inBrackets(items: string, names: Renamed): string {
  const nameOf = (spelled: string): string | undefined => {
    // `#All` is a part of the table; a column of that name is spelled `'#All`.
    if (spelled.startsWith('#')) return undefined;
    const name = spelled.replace(/'(.)/gsu, '$1').toLowerCase();
    return names.get(name) ?? names.get(name.trim());
  };
  const alone = ALONE.exec(items);
  if (alone) {
    const name = nameOf(alone[1] ?? alone[2]!);
    return name === undefined ? items : inTableBrackets(name);
  }
  let out = '';
  for (let i = 0; i < items.length; i++) {
    if (items[i] === '[') {
      const end = closing(items, i + 1) ?? items.length;
      const name = nameOf(items.slice(i + 1, end));
      out += name === undefined ? items.slice(i, end + 1) : `[${spell(name)}]`;
      i = end;
    } else if (items[i] === "'") {
      out += items.slice(i, ++i + 1);
    } else {
      out += items[i]!;
    }
  }
  return out;
}
