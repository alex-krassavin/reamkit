// ECMA-376 Part 1 §18.3.1 — what a sheet says of ranges of its cells and the tree has no
// place for: its filters, the order it was sorted in, its scenarios, the errors that are
// not to be marked. It goes back as the file had it while the sheet is laid out as it
// was, but for what repeats a cell that has changed.

import type { MergedRange } from '@/core/spreadsheet-model';
import type { OriginalSheet } from '@/excel/writer/original-sheet';
import type { OwnSheet } from '@/excel/writer/sheet-settings';

import { openElement } from '@/core/opc';
import { parseAreaRef } from '@/excel/defined-name-ref';
import { filtersXml, orderXml, rangeOf } from '@/excel/writer/filters-xml';
import { knownElement, vocabulary } from '@/excel/writer/stored-elements';
import { attributeOf } from '@/excel/writer/xml';

const WORDS = vocabulary({
  scenarios: 'current show sqref',
  scenario: 'name locked hidden count user comment',
  inputCells: 'r deleted undone val numFmtId',
  dataConsolidate: 'function leftLabels startLabels topLabels link',
  dataRefs: 'count',
  dataRef: 'ref name sheet',
  cellWatches: '',
  cellWatch: 'r',
  ignoredErrors: '',
  ignoredError:
    'sqref evalError twoDigitTextYear numberStoredAsText formula formulaRange unlockedFormula ' +
    'emptyCellReference listDataValidation calculatedColumn',
});

/** What is told of each that stays out. */
const NAMES: Readonly<Record<string, string>> = {
  autoFilter: 'filters',
  sortState: 'the order its cells were sorted in',
  scenarios: 'scenarios',
  dataConsolidate: 'the ranges its sheets are summed up from',
  cellWatches: 'cells that are watched',
  ignoredErrors: 'errors that are not to be marked',
};

const WHOLE_SHEET: MergedRange = {
  startRow: 0,
  startColumn: 0,
  endRow: Number.MAX_SAFE_INTEGER,
  endColumn: Number.MAX_SAFE_INTEGER,
};

/** The elements, for their places among the others of a sheet. */
export interface SheetRanges {
  /** What stands before the merged cells. */
  readonly beforeMerges: string;
  /** What stands after the breaks of its pages. */
  readonly afterBreaks: string;
  /** §18.3.1.82 `filterMode` — whether a filter that hides rows goes back. */
  readonly isFiltered: boolean;
  /** What stays out, in words. */
  readonly left: ReadonlyArray<string>;
}

/**
 * What a sheet says of its ranges.
 *
 * @param own         What its file had.
 * @param original    How the sheet compares with it.
 * @param sheetNames  What the sheets of the workbook are called.
 * @param keepsStyles Whether the formats of the workbook have the numbers they had.
 * @returns The elements that go back.
 */
export function sheetRanges(
  { stored }: OwnSheet,
  original: OriginalSheet,
  sheetNames: ReadonlyArray<string>,
  keepsStyles: boolean,
): SheetRanges {
  const isFilterMode = /\sfilterMode\s{0,9}=\s{0,9}["'](?:1|true)["']/.test(
    stored.element('sheetPr'),
  );
  const there = Object.keys(NAMES).filter((name) => stored.element(name) !== '');
  if (there.length === 0 && !isFilterMode) {
    return { beforeMerges: '', afterBreaks: '', isFiltered: false, left: [] };
  }
  if (!original.hasSameFrame) {
    const left = there.map((name) => NAMES[name]!);
    return { beforeMerges: '', afterBreaks: '', isFiltered: false, left };
  }
  const left: Array<string> = [];
  const known = (name: string, isKept: (xml: string) => boolean = () => true): string => {
    const xml = stored.element(name);
    const own = xml && knownElement(xml, WORDS);
    if (own && isKept(own)) return own;
    if (xml) left.push(NAMES[name]!);
    return '';
  };
  // Another header over a filter is another table under it.
  const arrows = stored.element('autoFilter');
  const range = rangeOf(arrows);
  const hasOtherHeader =
    range && original.changedIn({ ...range, endRow: range.startRow }).length > 0;
  const state = { changedIn: original.changedIn, textsIn: original.textsIn, keepsStyles };
  const filters = hasOtherHeader
    ? { xml: '', left: [NAMES['autoFilter']!], hidesRows: false }
    : filtersXml(arrows, state);
  const order = orderXml(stored.element('sortState'), state);
  left.push(...filters.left, ...order.left);
  return {
    beforeMerges:
      known('scenarios', (xml) => !setsWhatWas(xml, original)) +
      filters.xml +
      order.xml +
      known('dataConsolidate', (xml) => namesSheets(xml, sheetNames)),
    afterBreaks: known('cellWatches') + known('ignoredErrors'),
    isFiltered: isFilterMode && (arrows === '' || (filters.xml !== '' && filters.hidesRows)),
    left,
  };
}

// §18.3.1.50 — a scenario has the values its cells can take. One it can be that a cell was
// before it was changed is not to come back.
function setsWhatWas(scenarios: string, original: OriginalSheet): boolean {
  const changed = original.changedIn(WHOLE_SHEET);
  if (changed.length === 0) return false;
  const was = new Map(changed.map((cell) => [`${cell.row} ${cell.column}`, cell.was]));
  return [...scenarios.matchAll(/<(?:[\w.-]+:)?inputCells\s[^>]*>/g)].some(([input]) => {
    const place = parseAreaRef(attributeOf(input, 'r') ?? '');
    const value = attributeOf(input, 'val');
    if (!place || value === undefined) return true;
    const before = was.get(`${place.startRow} ${place.startColumn}`);
    if (!before) return false;
    return value === before || (value.trim() !== '' && Number(value) === Number(before));
  });
}

// §18.3.1.29 — ranges to sum up, each on a sheet of this workbook. One in another is
// named by a relationship.
const namesSheets = (xml: string, sheetNames: ReadonlyArray<string>): boolean =>
  (openElement(openElement(xml)?.children[0]?.xml ?? '')?.children ?? []).every(({ xml: ref }) => {
    const sheet = /\ssheet\s{0,9}=\s{0,9}"([^"]*)"/.exec(ref)?.[1];
    return !/\s[\w.-]+:id\s{0,9}=/.test(ref) && (sheet === undefined || sheetNames.includes(sheet));
  });
