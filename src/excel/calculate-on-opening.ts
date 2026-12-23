// Which formulas of a workbook are worked out as it is opened, and what is said of
// those that cannot be. A program that writes formulas without calculating them
// stores 0 or nothing for their results. §18.2.2 lets it say so (`fullCalcOnLoad`),
// and Excel names the version of its calculation (`calcId`) in what it saves
// itself; a workbook without one was not calculated by Excel.

import type { DefinedName, ParsedWorksheet, WorksheetCell } from '@/core/spreadsheet-model';
import type { Loss } from '@/core/ir';
import type { UnreadFormula } from '@/excel/recalculation';
import type { SheetCalculation } from '@/core/ir/sheet';

import { FEATURES } from '@/core/ir';
import { NO_DAY } from '@/excel/formula';
import { serialFromDate } from '@/excel/formula/dates';
import { recalculate } from '@/excel/recalculation';

/** A workbook as it is opened. */
export interface OpenedWorkbook {
  readonly grids: ReadonlyArray<{ readonly name: string; readonly grid: ParsedWorksheet }>;
  readonly sharedStrings: ReadonlyArray<string>;
  readonly definedNames: ReadonlyArray<DefinedName>;
  readonly date1904: boolean;
  readonly calculation: SheetCalculation | undefined;
  /** The day `TODAY()` is. */
  readonly now?: Date;
}

/** What opening a workbook makes of its formulas. */
export interface OpenedFormulas {
  /** The cells of the sheets that have new results, by the sheet's place. */
  readonly cells: ReadonlyMap<number, ReadonlyArray<WorksheetCell>>;
  readonly losses: ReadonlyArray<Loss>;
}

/**
 * Work out the formulas whose results the file does not have: all of them where
 * the workbook asks for that or no version of Excel calculated it, else those
 * that have none stored. LibreOffice writes no version either but stores what it
 * has worked out, and is taken at its word. A workbook that is calculated by hand
 * keeps what it stores, and nothing is worked out for a cell without a result.
 *
 * @param book The workbook's sheets and what it says of its calculation.
 * @returns The new cells, and a loss for the results that stay as they are stored.
 */
export function calculateOnOpening(book: OpenedWorkbook): OpenedFormulas {
  const { grids, date1904, now } = book;
  const { mode, onLoad = false, version, calculated = false } = book.calculation ?? {};
  if (mode === 'manual' && !onLoad) return leftByHand(grids);
  const every = onLoad || (version === undefined && !calculated);
  const wanted = (cell: WorksheetCell): boolean => every || cell.uncalculated === true;
  const isWanted = grids.some(({ grid }) =>
    grid.cells.some((c) => (c.formula !== undefined || c.uncalculated === true) && wanted(c)),
  );
  if (!isWanted) return { cells: new Map(), losses: [] };
  const { sheets, unread } = recalculate({
    sheets: grids.map(({ name, grid }) => ({
      name,
      cells: grid.cells,
      ...(grid.tables ? { tables: grid.tables } : {}),
      rowHeights: grid.rowHeights,
    })),
    sharedStrings: book.sharedStrings,
    definedNames: book.definedNames,
    date1904,
    ...(now ? { nowSerial: serialFromDate(now, date1904) } : {}),
    wanted,
  });
  return {
    cells: new Map([...sheets.entries()].filter(([i, cells]) => cells !== grids[i]!.grid.cells)),
    losses: grids.flatMap(({ name }, sheet) =>
      keptLoss(
        name,
        unread.filter((f) => f.sheet === sheet && (onLoad || isEmpty(f.cell))),
      ),
    ),
  };
}

/**
 * Whether a stored result is what a program writes that has none: nothing, or 0.
 * Any other was worked out by somebody.
 */
function isEmpty({ type, rawValue, uncalculated }: WorksheetCell): boolean {
  return uncalculated === true || (type === 'n' && Number(rawValue) === 0);
}

function leftByHand(grids: OpenedWorkbook['grids']): OpenedFormulas {
  const losses = grids.flatMap(({ name, grid }, sheet) =>
    keptLoss(
      name,
      grid.cells
        .filter((cell) => cell.uncalculated === true)
        .map((cell) => ({ sheet, cell, reason: 'the workbook is calculated by hand' })),
    ),
  );
  return { cells: new Map(), losses };
}

/** How many of the reasons a loss names. */
const NAMED = 3;

function keptLoss(sheet: string, unread: ReadonlyArray<UnreadFormula>): ReadonlyArray<Loss> {
  if (unread.length === 0) return [];
  const reasons = new Map<string, number>();
  for (const { reason } of unread) reasons.set(reason, (reasons.get(reason) ?? 0) + 1);
  // A day that is missing comes first: it is the one thing the caller can give.
  const sorted = [...reasons].sort(
    ([a, m], [b, n]) => Number(b.includes(NO_DAY)) - Number(a.includes(NO_DAY)) || n - m,
  );
  const named = sorted.slice(0, NAMED).map(([reason, n]) => `${reason} (${n})`);
  const more = sorted.length > NAMED ? `, and ${sorted.length - NAMED} more reason(s)` : '';
  return [
    {
      severity: 'degraded',
      feature: FEATURES.formulas,
      detail:
        `${unread.length} formula(s) without a calculated result are not worked out and show ` +
        `what the file stores: ${named.join(', ')}${more}`,
      where: `sheet "${sheet}"`,
    },
  ];
}

/**
 * Whether a loss is of a formula that asks for the day, where none was given: the
 * workbook is another one once there is one.
 */
export function isUndated(loss: Loss): boolean {
  return loss.feature === FEATURES.formulas && loss.detail.includes(NO_DAY);
}
