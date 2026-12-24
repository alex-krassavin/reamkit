// ECMA-376 Part 1 §18.5 — the tables of a written sheet. The tree has where a table is,
// what its columns are called and which style it wears; its style's colours are not
// written, the reader works them out again. The file has the rest: what its last row sums
// up, the formula a column is filled with, its filters, the formats of its parts.

import type { Sheet } from '@/core/ir/sheet';
import type { ExcelTable, MergedRange, WorksheetCell } from '@/core/spreadsheet-model';
import type { ElementText, StoredPart } from '@/core/opc';
import type { RangeState, Rewritten } from '@/excel/writer/filters-xml';
import type { ColumnTotal } from '@/excel/writer/table-totals';

import { openElement } from '@/core/opc';
import { sameTree } from '@/core/same-tree';
import { parseTablePart } from '@/excel/table-parser';
import { filtersXml, orderXml } from '@/excel/writer/filters-xml';
import {
  StoredElements,
  extensionsXml,
  knownElement,
  vocabulary,
  withAttributes,
} from '@/excel/writer/stored-elements';
import { spelledName } from '@/excel/writer/table-names';
import { columnTotal } from '@/excel/writer/table-totals';
import { MAIN_NS, XML_DECL, escapeAttr, escapeText, plainText, rangeRef } from '@/excel/writer/xml';

/**
 * §18.5.1 — what goes back of a table's own words. A table that shows the answer of a
 * query or data mapped to XML becomes a plain one: neither is written.
 */
const WORDS = vocabulary({
  table:
    'comment insertRow insertRowShift totalsRowShown published headerRowDxfId dataDxfId ' +
    'totalsRowDxfId headerRowBorderDxfId tableBorderDxfId totalsRowBorderDxfId ' +
    'headerRowCellStyle dataCellStyle totalsRowCellStyle',
  tableColumn:
    'id name totalsRowFunction totalsRowLabel headerRowDxfId dataDxfId totalsRowDxfId ' +
    'headerRowCellStyle dataCellStyle totalsRowCellStyle',
  tableStyleInfo: 'name showFirstColumn showLastColumn showRowStripes showColumnStripes',
});

/** The attributes that name a format or a style of the workbook. */
const FORMATS = [...'headerRow data totalsRow'.split(' ')].flatMap((part) => [
  `${part}DxfId`,
  `${part}CellStyle`,
  `${part}BorderDxfId`,
]);
const TABLE_FORMATS = [...FORMATS, 'tableBorderDxfId'];

/** The namespaces of a part, which {@link StoredElements.namespaces} has. */
const BINDINGS = /\s(?:xmlns(?::[\w.-]+)?|[\w.-]+:Ignorable)\s{0,9}=\s{0,9}(?:"[^"]*"|'[^']*')/g;

/** x14:table — the words that stand for a table where it cannot be seen. */
const EXTENSIONS = new Set(['{504A1905-F514-4f6f-8877-14C23A59335A}']);

/** A table of the file, and what is read of it. */
export interface OwnTable {
  readonly stored: StoredElements;
  readonly was: ExcelTable;
}

/**
 * Read the tables of a sheet again.
 *
 * @param parts Their parts.
 * @returns Those that say where they are.
 */
export const ownTables = (parts: ReadonlyArray<StoredPart>): ReadonlyArray<OwnTable> =>
  parts.flatMap(({ data }) => {
    const was = parseTablePart(data);
    return was ? [{ stored: new StoredElements(data), was }] : [];
  });

/**
 * Whether a formula of the file still finds the tables and columns it names.
 *
 * @param tables The tables of the tree.
 * @param own    Those of the file.
 * @returns Whether every one of these is there with its columns.
 */
export const keepsNames = (
  tables: ReadonlyArray<ExcelTable>,
  own: ReadonlyArray<OwnTable>,
): boolean =>
  own.every(({ was }) =>
    tables.some(({ name, columns }) => name === was.name && sameTree(columns, was.columns)),
  );

/** What a table's own words depend on. */
export interface TableState extends RangeState {
  /** What a formula of the file is by the names of today; undefined where it may not be written. */
  readonly formulaNow: (formula: string) => string | undefined;
  /** Whether a cell of a range has this formula, by the names of the file. */
  readonly isFormulaIn: (range: MergedRange, formula: string) => boolean;
  /** The cell of a place, as it is written; undefined for none. */
  readonly cellAt: (row: number, column: number) => WorksheetCell | undefined;
  /** The texts of the workbook. */
  readonly sharedStrings: ReadonlyArray<string>;
}

/**
 * Write a table's part.
 *
 * @param table The table.
 * @param id    Its number, which no other table of the workbook has.
 * @param own   What the file has of it; undefined for a table that is new.
 * @param state What has become of its cells since.
 * @returns The part's XML, and what of the file's stayed out.
 */
export function tableXml(
  table: ExcelTable,
  id: number,
  own: OwnTable | undefined,
  state: TableState,
): Rewritten {
  const { ref, name = `Table${id}`, headerRowCount, totalsRowCount } = table;
  const isInPlace =
    own !== undefined &&
    sameTree(
      [ref, headerRowCount, totalsRowCount],
      [own.was.ref, own.was.headerRowCount, own.was.totalsRowCount],
    );
  const stored = isInPlace ? own.stored : new StoredElements(undefined);
  const left: Array<string> = own && !isInPlace ? ['what a table says of its former range'] : [];
  const taken = (part: Rewritten): string => {
    left.push(...part.left);
    return part.xml;
  };

  const range = rangeRef(ref);
  const start = withAttributes(
    knownElement(isInPlace ? own.stored.start.replace(BINDINGS, '') : '<table>', WORDS) ??
      '<table>',
    {
      id,
      name: escapeAttr(name),
      displayName: escapeAttr(name),
      ref: range,
      headerRowCount: headerRowCount === 1 ? undefined : headerRowCount,
      totalsRowCount: totalsRowCount || undefined,
      ...(isInPlace ? {} : { totalsRowShown: totalsRowCount ? undefined : 0 }),
      // The row a table without any shows for its first is none once something is in it.
      ...(stored.start.includes(' insertRow') && state.changedIn(ref).length > 0
        ? { insertRow: undefined, insertRowShift: undefined }
        : {}),
      ...without(state.keepsStyles ? [] : TABLE_FORMATS),
    },
  );
  const filters = !table.autoFilter
    ? ''
    : taken(filtersXml(stored.element('autoFilter'), state)) ||
      `<autoFilter ref="${rangeRef({ ...ref, endRow: ref.endRow - (totalsRowCount ?? 0) })}"/>`;
  const order = taken(orderXml(stored.element('sortState'), state));

  const width = ref.endColumn - ref.startColumn + 1;
  const wasColumns = openElement(stored.element('tableColumns'))?.children ?? [];
  const columns = Array.from({ length: width }, (_, i) =>
    taken(
      columnXml(
        { table, place: i, id: i + 1 },
        wasColumns.length === width ? wasColumns[i]!.xml : '',
        state,
      ),
    ),
  );
  return {
    xml:
      XML_DECL +
      start.replace(/^<[^\s>]+/, () => `<table xmlns="${MAIN_NS}"${stored.namespaces}`) +
      filters +
      order +
      `<tableColumns count="${width}">${columns.join('')}</tableColumns>` +
      styleXml(table, stored.element('tableStyleInfo') !== '') +
      extensionsXml(stored.element('extLst'), EXTENSIONS) +
      '</table>',
    left,
  };
}

const without = (names: ReadonlyArray<string>): Readonly<Record<string, undefined>> =>
  Object.fromEntries(names.map((name) => [name, undefined]));

/** A column of a written table: which one, and the number it gets where it had none. */
interface ColumnPlace {
  readonly table: ExcelTable;
  readonly place: number;
  readonly id: number;
}

// §18.5.1.3 `<tableColumn>`. A structured reference finds it by its name and by nothing
// else. What it says of its total is what the cell under it holds; without a row of
// totals it is what stands there once there is one again. The formula it is filled with
// stays when some of its cells have none, as in Excel; it goes with the last cell it is in.
function columnXml(
  { table, place, id }: ColumnPlace,
  stored: string,
  { changedIn, isFormulaIn, keepsStyles, formulaNow, cellAt, sharedStrings }: TableState,
): Rewritten {
  const { ref, columns, headerRowCount, totalsRowCount = 0 } = table;
  const own = openElement(stored);
  const start = (own && knownElement(own.start, WORDS)) ?? '<tableColumn>';
  const name = columns?.[place] ?? `Column${place + 1}`;
  const column = ref.startColumn + place;
  const total =
    totalsRowCount > 0
      ? columnTotal(cellAt(ref.endRow, column), table, name, sharedStrings)
      : hiddenTotal(own?.children ?? [], start, formulaNow);
  const cells: MergedRange = {
    startRow: ref.startRow + headerRowCount,
    startColumn: column,
    endRow: ref.endRow - totalsRowCount,
    endColumn: column,
  };
  const left: Array<string> = [];
  const filled = (own?.children ?? []).flatMap(({ name: element, xml }) => {
    if (element !== 'calculatedColumnFormula') return [];
    const formula = formulaOf(xml);
    // A cell that has the formula itself needs no look at what they had in the file.
    const isStill =
      formula !== undefined &&
      (isFormulaIn(cells, formula) ||
        !changedIn(cells).some(({ wasFormula }) => wasFormula === '' || wasFormula === formula));
    const now = isStill ? withFormula(xml, formulaNow) : '';
    if (now === '') left.push('formulas of the columns of tables');
    return [now];
  });
  const said = withAttributes(start, {
    id: /\sid=["'](\d+)/.exec(start)?.[1] ?? id,
    name: escapeAttr(spelledName(name)),
    ...total.attributes,
    ...without(keepsStyles ? [] : FORMATS),
  });
  const inside = filled.join('') + total.formula;
  return {
    xml: inside ? `${said}${inside}${own?.end ?? '</tableColumn>'}` : said.replace(/>$/, '/>'),
    left,
  };
}

// The total of a table whose last row is hidden: no cell has it.
function hiddenTotal(
  children: ReadonlyArray<ElementText>,
  start: string,
  formulaNow: TableState['formulaNow'],
): ColumnTotal {
  const xml = children.find(({ name }) => name === 'totalsRowFormula')?.xml ?? '';
  const formula = withFormula(xml, formulaNow);
  const isCustom = /\stotalsRowFunction=["']custom["']/.test(start);
  return {
    attributes: isCustom && formula === '' ? { totalsRowFunction: undefined } : {},
    formula,
  };
}

// A formula's element with the formula as it is now; '' for one that cannot be written.
function withFormula(xml: string, formulaNow: TableState['formulaNow']): string {
  const was = formulaOf(xml);
  const now = was === undefined ? undefined : formulaNow(was);
  if (now === undefined) return '';
  return now === was ? xml : xml.replace(/>[^<]*</, () => `>${escapeText(now)}<`);
}

// The text of a formula's element, its entities as they are spelled.
function formulaOf(xml: string): string | undefined {
  const element = openElement(xml);
  if (!element || element.children.length > 0) return undefined;
  return plainText(xml.slice(xml.indexOf('>') + 1, xml.lastIndexOf('</')));
}

// §18.5.1.5 — a table without a style can still say which of its parts would show.
function styleXml(table: ExcelTable, isStated: boolean): string {
  if (!table.styleName && !isStated) return '';
  const flags = (
    ['showFirstColumn', 'showLastColumn', 'showRowStripes', 'showColumnStripes'] as const
  )
    .map((flag) => ` ${flag}="${table[flag] ? 1 : 0}"`)
    .join('');
  const name = table.styleName ? ` name="${escapeAttr(table.styleName)}"` : '';
  return `<tableStyleInfo${name}${flags}/>`;
}

/**
 * Whether a cell of a range has a formula.
 *
 * @param sheet   Its sheet.
 * @param range   The range.
 * @param formula The formula.
 * @returns Whether one of them has it.
 */
export const isFormulaIn = (
  { grid }: Sheet,
  { startRow, startColumn, endRow, endColumn }: MergedRange,
  formula: string,
): boolean =>
  grid.cells.some(
    ({ row, column, formula: own }) =>
      own?.text === formula &&
      row >= startRow &&
      row <= endRow &&
      column >= startColumn &&
      column <= endColumn,
  );
