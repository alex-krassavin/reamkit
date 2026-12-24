// ECMA-376 Part 1 §18.3.2 — the filters over a range of cells and the order it was
// sorted in, as the file had them. What a filter picks repeats what is in its column.

import type { MergedRange } from '@/core/spreadsheet-model';
import type { ChangedCell } from '@/excel/writer/original-sheet';

import { openElement } from '@/core/opc';
import { parseAreaRef } from '@/excel/defined-name-ref';
import { decodeXstring } from '@/excel/escaped-text';
import { knownElement, vocabulary } from '@/excel/writer/stored-elements';
import { attributeOf } from '@/excel/writer/xml';

const COLUMN = 'colId hiddenButton showButton';
const WORDS = vocabulary({
  autoFilter: 'ref',
  filterColumn: COLUMN,
  filters: 'blank calendarType',
  filter: 'val',
  dateGroupItem: 'year month day hour minute second dateTimeGrouping',
  top10: 'top percent val filterVal',
  customFilters: 'and',
  customFilter: 'operator val',
  dynamicFilter: 'type val valIso maxVal maxValIso',
  colorFilter: 'dxfId cellColor',
  iconFilter: 'iconSet iconId',
  sortState: 'columnSort caseSensitive sortMethod ref',
  sortCondition: 'descending sortBy ref customList dxfId iconSet iconId',
});

/** What the cells and the formats are now, for what names them. */
export interface RangeState {
  /** The cells of a range that do not hold what they did. */
  readonly changedIn: (range: MergedRange) => ReadonlyArray<ChangedCell>;
  /** The texts of its cells, as they are now. */
  readonly textsIn: (range: MergedRange) => ReadonlyArray<string>;
  /** Whether the formats of the workbook have the numbers they had. */
  readonly keepsStyles: boolean;
}

/** An element, and what of it stayed out, in words. */
export interface Rewritten {
  readonly xml: string;
  readonly left: ReadonlyArray<string>;
}

/** The filters over a range. */
export interface Filters extends Rewritten {
  /** Whether each column still picks its rows: no filter went whole. */
  readonly hidesRows: boolean;
}

const PICKED = 'what filters pick';
const ORDER = 'the order its cells were sorted in';

/**
 * §18.3.2.1 `<autoFilter>` — the arrows over a range and what each column is filtered by.
 *
 * @param stored The element as the file had it.
 * @param state  What has become of its cells.
 * @returns The element, its columns without what they pick where that may be what a
 *          changed cell held.
 */
export function filtersXml(stored: string, state: RangeState): Filters {
  const filters = openElement(stored);
  const start = filters && knownElement(filters.start, WORDS);
  const range = rangeOf(start ?? '');
  if (!filters || !start || !range) {
    return { xml: '', left: stored ? ['filters'] : [], hidesRows: false };
  }
  const left: Array<string> = [];
  let hidesRows = true;
  const changed = filters.children.length > 0 ? state.changedIn(range) : [];
  const children = filters.children.map(({ name, xml }) => {
    if (name === 'sortState') {
      const order = orderXml(xml, state);
      left.push(...order.left);
      return order.xml;
    }
    const column = Number(/\scolId\s{0,9}=\s{0,9}["'](\d+)/.exec(xml)?.[1]);
    const known = knownElement(xml, WORDS);
    const place = range.startColumn + column;
    if (known !== undefined && hasItsFormats(known, state)) {
      const others = changed.filter((cell) => cell.column === place);
      const words = { ...range, startColumn: place, endColumn: place };
      const picks = others.length === 0 ? known : withoutWords(known, others, state.textsIn(words));
      if (picks !== known) left.push(PICKED);
      if (picks !== undefined) return datesLast(picks);
    } else {
      left.push(PICKED);
    }
    hidesRows = false;
    const own = openElement(xml);
    const alone = own && name === 'filterColumn' && knownElement(own.start, WORDS);
    return alone && /Button=/.test(alone) ? alone + own.end : '';
  });
  return { xml: start + children.join('') + filters.end, left, hidesRows };
}

// §18.3.2.8 — a column filtered by a list of texts, without those that a changed cell held
// and no cell says any more; undefined where nothing is left of it, and where a number has
// changed: a filter names one as it was shown.
function withoutWords(
  column: string,
  changed: ReadonlyArray<ChangedCell>,
  texts: ReadonlyArray<string>,
): string | undefined {
  const list = openElement(column)?.children[0];
  const filters = list && openElement(list.xml);
  if (list?.name !== 'filters' || !filters) return undefined;
  if (changed.some(({ was, wasText }) => was !== '' && !wasText)) return undefined;
  const gone = goneWords(changed, texts);
  // A longer one may stand there cut short.
  if ([...gone].some((word) => word.length > LONGEST_WORD)) return undefined;
  const kept = filters.children.filter(
    ({ name, xml }) => name !== 'filter' || !gone.has(asFiltered(attributeOf(xml, 'val') ?? '')),
  );
  if (kept.length === filters.children.length) return column;
  if (kept.length === 0 && !/^(?:1|true)$/.test(attributeOf(filters.start, 'blank') ?? '')) {
    return undefined;
  }
  const items = kept.map(({ xml }) => xml).join('');
  return column.replace(list.xml, () => filters.start + items + filters.end);
}

const LONGEST_WORD = 255;

// Whether one of the lists of words a range was sorted by has one that is in no cell now.
function listsWhatWas(order: string, range: MergedRange, state: RangeState): boolean {
  const changed = state.changedIn(range);
  if (changed.length === 0) return false;
  const gone = [...goneWords(changed, state.textsIn(range))];
  const lists = (openElement(order)?.children ?? []).map(({ xml }) =>
    asFiltered(attributeOf(xml, 'customList') ?? ''),
  );
  // A word can have a comma in it, or be a part of another: either way it is there to read.
  return lists.some((list) => gone.some((word) => list.includes(word)));
}

/** What changed cells held and no cell says any more. */
function goneWords(
  changed: ReadonlyArray<ChangedCell>,
  texts: ReadonlyArray<string>,
): ReadonlySet<string> {
  const now = new Set(texts.map(asFiltered));
  return new Set(
    changed.map(({ was }) => asFiltered(was)).filter((word) => word !== '' && !now.has(word)),
  );
}

/** A text as a filter tells it from others: by neither its case nor the blanks around it. */
const asFiltered = (text: string): string =>
  decodeXstring(text).replace(/\s+/g, ' ').trim().toLowerCase();

/**
 * §18.3.1.92 `<sortState>` — the order a range was sorted in.
 *
 * @param stored The element as the file had it.
 * @param state  What has become of its cells.
 * @returns The element; nothing for an order by a list of words, one of which a changed cell
 *          held and no cell says any more.
 */
export function orderXml(stored: string, state: RangeState): Rewritten {
  if (stored === '') return { xml: '', left: [] };
  const known = knownElement(stored, WORDS);
  const range = rangeOf(known ?? '');
  const isKept =
    known !== undefined &&
    range !== undefined &&
    hasItsFormats(known, state) &&
    (!known.includes('customList') || !listsWhatWas(known, range, state));
  return isKept ? { xml: known, left: [] } : { xml: '', left: [ORDER] };
}

/**
 * The range an element is about.
 *
 * @param xml The element.
 * @returns The range of its own `ref`, or of the first in it; undefined for none.
 */
export const rangeOf = (xml: string): MergedRange | undefined =>
  parseAreaRef(/\sref\s{0,9}=\s{0,9}["']([^"']*)/.exec(xml)?.[1] ?? '');

// §18.3.2.8 — the texts a column is filtered by come before the dates; LibreOffice
// writes them the other way round.
function datesLast(column: string): string {
  const filters = openElement(column)?.children[0];
  const list = filters && openElement(filters.xml);
  if (!list?.children.some(({ name }) => name === 'dateGroupItem')) return column;
  const [dates, texts] = [true, false].map((isDate) =>
    list.children.filter(({ name }) => (name === 'dateGroupItem') === isDate),
  );
  const items = [...texts!, ...dates!].map(({ xml }) => xml).join('');
  return column.replace(filters!.xml, () => list.start + items + list.end);
}

const hasItsFormats = (xml: string, { keepsStyles }: RangeState): boolean =>
  keepsStyles || !xml.includes('dxfId');
