// ECMA-376 Part 1 §18.5.1.3 — what a table says of its last row. It repeats the cells of
// that row, and Excel offers to repair a table that says otherwise: under each column
// stand a sum it names, a formula, a label or nothing.

import type { ExcelTable, WorksheetCell } from '@/core/spreadsheet-model';
import type { Loss } from '@/core/ir';
import type { SheetDoc } from '@/core/ir/sheet';

import { FEATURES } from '@/core/ir';
import { resolveCellText } from '@/excel/print-model';
import { isSpelled } from '@/excel/writer/formulas-xml';
import { inTableBrackets, spelledName } from '@/excel/writer/table-names';
import { escapeAttr, escapeText } from '@/excel/writer/xml';

/** §18.18.89 — what a last row can work out, by the number `SUBTOTAL` has for it. */
const SUBTOTALS: ReadonlyMap<number, string> = new Map([
  [101, 'average'],
  [102, 'countNums'],
  [103, 'count'],
  [104, 'max'],
  [105, 'min'],
  [107, 'stdDev'],
  [109, 'sum'],
  [110, 'var'],
]);

/** What a table's column says of the cell under it. */
export interface ColumnTotal {
  /** The attributes of the column; undefined for one it does not have. */
  readonly attributes: Readonly<Record<string, string | undefined>>;
  /** The formula of a cell that works out something else than these; '' for none. */
  readonly formula: string;
}

const NOTHING: ColumnTotal = {
  attributes: { totalsRowFunction: undefined, totalsRowLabel: undefined },
  formula: '',
};

/**
 * What a column says of its total.
 *
 * @param cell          The cell in the table's last row; undefined for none.
 * @param table         The table.
 * @param column        What the column is called.
 * @param sharedStrings The workbook's texts.
 * @returns Its attributes and its formula, by the cell alone.
 */
export function columnTotal(
  cell: WorksheetCell | undefined,
  table: ExcelTable,
  column: string,
  sharedStrings: ReadonlyArray<string>,
): ColumnTotal {
  if (cell?.formula) {
    const { text, range } = cell.formula;
    // One that shares the formula of another cell has it by its distance from there.
    if (text === undefined) return NOTHING;
    const what = /^SUBTOTAL\((\d{3}),/i.exec(text);
    const sum = what && SUBTOTALS.get(Number(what[1]));
    const own = `${table.name}[${inTableBrackets(column)}])`.toLowerCase();
    if (sum && text.slice(what[0].length).toLowerCase() === own) {
      return { ...NOTHING, attributes: { ...NOTHING.attributes, totalsRowFunction: sum } };
    }
    const array = range && cell.formula.shared === undefined ? ' array="1"' : '';
    return {
      attributes: { ...NOTHING.attributes, totalsRowFunction: 'custom' },
      formula: `<totalsRowFormula${array}>${escapeText(text)}</totalsRowFormula>`,
    };
  }
  const label = textOf(cell, sharedStrings);
  if (!label) return NOTHING;
  return {
    ...NOTHING,
    attributes: { ...NOTHING.attributes, totalsRowLabel: escapeAttr(spelledName(label)) },
  };
}

/**
 * Make a text of each value that stands alone in the last row of a table, as Excel does
 * (its own file, 2026-12-24: 19 typed over a sum is the label `19`). A column has no word
 * for a number, and Excel offers to repair a table with one there.
 *
 * @param doc The workbook.
 * @returns The workbook, itself where there is none, and the losses.
 */
export function withLabelledTotals(doc: SheetDoc): {
  readonly doc: SheetDoc;
  readonly losses: ReadonlyArray<Loss>;
} {
  const losses: Array<Loss> = [];
  const sheets = doc.sheets.map((sheet) => {
    const tables = (sheet.grid.tables ?? []).filter(({ totalsRowCount = 0 }) => totalsRowCount > 0);
    if (tables.length === 0) return sheet;
    const told = new Set<ExcelTable>();
    const cells = sheet.grid.cells.map((cell) => {
      const { formula, ...rest } = cell;
      const isText = cell.type === 's' || cell.type === 'inlineStr' || cell.type === 'str';
      if (isText || cell.rawValue === '' || (formula && isSpelled(formula))) return cell;
      const table = tables.find(
        ({ ref }) =>
          cell.row === ref.endRow && cell.column >= ref.startColumn && cell.column <= ref.endColumn,
      );
      if (!table) return cell;
      told.add(table);
      const text = resolveCellText(cell, doc.sharedStrings, doc.styles, doc.date1904);
      return { ...rest, type: 'inlineStr' as const, rawValue: text, inlineText: text };
    });
    for (const { name = '' } of told) {
      losses.push({
        severity: 'degraded',
        feature: FEATURES.tables,
        detail: `a number in the last row of table "${name}" is written as the text it shows: Excel has a formula or a text there`,
        where: `sheet "${sheet.name}"`,
      });
    }
    return told.size === 0 ? sheet : { ...sheet, grid: { ...sheet.grid, cells } };
  });
  return losses.length === 0 ? { doc, losses } : { doc: { ...doc, sheets }, losses };
}

/** The text a cell states; undefined for a number and for nothing. */
function textOf(
  cell: WorksheetCell | undefined,
  sharedStrings: ReadonlyArray<string>,
): string | undefined {
  if (cell?.type === 's') return sharedStrings[Number(cell.rawValue)];
  if (cell?.type === 'inlineStr') return cell.inlineText ?? '';
  return cell?.type === 'str' ? cell.rawValue : undefined;
}
