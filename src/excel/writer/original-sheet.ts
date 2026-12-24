// What a sheet of the tree was in the file it was read from. A part that names cells
// goes back only where they are still in their places, and one that repeats what is in
// them only where they still say it.

import type { Sheet, SheetDoc } from '@/core/ir/sheet';
import type { CellFormula, MergedRange, ParsedWorksheet } from '@/core/spreadsheet-model';

import { sameTree } from '@/core/same-tree';

/** A cell that does not hold what it did. */
export interface ChangedCell {
  readonly row: number;
  readonly column: number;
  /** What it held; '' for nothing. */
  readonly was: string;
  /** Whether that was a text: a number is shown, and picked by a filter, in its format. */
  readonly wasText: boolean;
  /** Its formula, where it has another one now, or none; '' for the shared one of another cell. */
  readonly wasFormula: string | undefined;
}

/** How a sheet of the tree compares with the file's. */
export interface OriginalSheet {
  /** Whether it is as it was but for what stands in its cells. */
  readonly hasSameFrame: boolean;
  /**
   * @param range Some of its cells.
   * @returns Those of them that do not hold what they did.
   */
  readonly changedIn: (range: MergedRange) => ReadonlyArray<ChangedCell>;
  /**
   * @param range Some of its cells.
   * @returns The texts they hold now.
   */
  readonly textsIn: (range: MergedRange) => ReadonlyArray<string>;
}

/** What a sheet of cells is beside its frame. */
const OF_CELLS: ReadonlySet<keyof ParsedWorksheet> = new Set(['cells', 'maxRow', 'maxColumn']);

/**
 * Compare a sheet with what it was. The file is read when the first question is asked.
 *
 * @param doc   The workbook.
 * @param sheet One of its sheets.
 * @param file  Reads the workbook as it was in its file.
 * @param name  What the sheet was called there; undefined for one that was not there.
 * @returns What there is to ask.
 */
export function originalSheet(
  doc: SheetDoc,
  sheet: Sheet,
  file: () => SheetDoc,
  name: string | undefined,
): OriginalSheet {
  const was = (): Sheet | undefined => file().sheets.find((one) => one.name === name);
  return {
    get hasSameFrame() {
      const grid = was()?.grid;
      const fields = new Set([...Object.keys(grid ?? {}), ...Object.keys(sheet.grid)]);
      return (
        grid !== undefined &&
        ([...fields] as Array<keyof ParsedWorksheet>).every(
          (field) => OF_CELLS.has(field) || sameTree(grid[field], sheet.grid[field]),
        )
      );
    },
    textsIn: (range) =>
      [...saidIn(doc, sheet, range).values()].flatMap(({ text, isText }) => (isText ? [text] : [])),
    changedIn: (range) => {
      const before = saidIn(file(), was(), range);
      const now = saidIn(doc, sheet, range);
      return [...new Set([...before.keys(), ...now.keys()])].flatMap((place) => {
        const [one, other] = [before.get(place), now.get(place)];
        const hasFormula = sameTree(one?.formula, other?.formula);
        if (hasFormula && one?.text === other?.text) return [];
        const [row, column] = place.split(' ').map(Number) as [number, number];
        const { text: was = '', isText: wasText = false } = one ?? {};
        const wasFormula = hasFormula || !one?.formula ? undefined : (one.formula.text ?? '');
        return [{ row, column, was, wasText, wasFormula }];
      });
    },
  };
}

interface Said {
  readonly text: string;
  readonly isText: boolean;
  readonly formula: CellFormula | undefined;
}

/** The cells of a range that say anything, by their places. */
function saidIn(
  { sharedStrings }: SheetDoc,
  sheet: Sheet | undefined,
  { startRow, startColumn, endRow, endColumn }: MergedRange,
): ReadonlyMap<string, Said> {
  const said = new Map<string, Said>();
  for (const { row, column, type, rawValue, inlineText, formula } of sheet?.grid.cells ?? []) {
    if (row < startRow || row > endRow || column < startColumn || column > endColumn) continue;
    const text = type === 's' ? sharedStrings[Number(rawValue)] : (inlineText ?? rawValue);
    const isText = type === 's' || type === 'inlineStr' || type === 'str';
    if (text || formula) said.set(`${row} ${column}`, { text: text ?? '', isText, formula });
  }
  return said;
}
