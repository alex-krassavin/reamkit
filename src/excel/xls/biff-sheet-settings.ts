// [MS-XLS] §2.4.346 Window2, §2.4.259 SheetExt, §2.4.351 WsBool — how an .xls has a sheet of it
// shown, the colour of its tab and the groups of its rows and columns, as the tree has them
// of an .xlsx, and what a workbook written from the tree lacks of them.

import type {
  ColumnOutline,
  ParsedWorksheet,
  RowOutline,
  SheetPane,
} from '@/core/spreadsheet-model';
import type { RuleBook } from '@/excel/xls/biff-rules';

import { cfColorHex } from '@/excel/xls/biff-rules';

const REC = {
  PANE: 0x0041,
  COLINFO: 0x007d,
  WSBOOL: 0x0081,
  SCL: 0x00a0,
  SCENMAN: 0x00ae,
  VIEW_BEGIN: 0x01aa,
  VIEW_END: 0x01ab,
  ROW: 0x0208,
  WINDOW2: 0x023e,
  SHEETEXT: 0x0862,
  PLV: 0x088b,
} as const;

interface BiffRecord {
  readonly type: number;
  readonly data: Uint8Array;
}

/** §2.4.346 — what the first word of a Window2 says, bit by bit. */
const WINDOW = {
  gridlines: 0x0002,
  frozen: 0x0008,
  zeros: 0x0010,
  rightToLeft: 0x0040,
  pageBreaks: 0x0800,
} as const;
/** …and where it has the zoom of the sheet as it usually is, for one shown otherwise. */
const USUAL_ZOOM = 12;
/** §2.4.200 — the word of a PLV whose lowest bit has the sheet shown page by page. */
const PAGE_LAYOUT = 14;

/** §2.4.259 SheetExt — its palette index, and the colour and index Excel 2007 adds to it. */
const TAB = { index: 16, laterIndex: 20, color: 24, end: 40 } as const;
const TAB_INDEX = 0x7f;

/** §2.4.351 — what sums a group up stands below it, and to its right. */
const SUMS = { below: 0x0040, right: 0x0080 } as const;

const u16 = (d: Uint8Array, at: number): number => (d[at] ?? 0) | ((d[at + 1] ?? 0) << 8);

/**
 * Takes the views saved by name out of a sheet's records (§2.4.334 UserSViewBegin to its
 * end): each repeats the page setup, the breaks, the header and the footer as they are in
 * that view, which are not those the sheet is printed with.
 *
 * @param records A sheet's records.
 * @returns The sheet's own, and whether there were such views.
 */
export function withoutSavedViews<TRecord extends BiffRecord>(
  records: ReadonlyArray<TRecord>,
): { readonly own: Array<TRecord>; readonly hasViews: boolean } {
  const own: Array<TRecord> = [];
  let inView = false;
  let hasViews = false;
  for (const record of records) {
    if (record.type === REC.VIEW_BEGIN) inView = hasViews = true;
    if (!inView) own.push(record);
    if (record.type === REC.VIEW_END) inView = false;
  }
  return { own, hasViews };
}

/**
 * How the first window on the workbook shows a sheet: its panes, its gridlines, its noughts,
 * the side it starts from and its zoom. A workbook shown in two windows has the records of
 * each, one after the other, and an .xlsx read has the first one's.
 *
 * @param records The sheet's records.
 * @returns What differs from how a sheet is usually shown.
 */
export function readSheetWindow(
  records: ReadonlyArray<BiffRecord>,
): Pick<ParsedWorksheet, 'pane' | 'showGridLines' | 'showZeros' | 'rightToLeft' | 'zoomPercent'> {
  const window = firstWindow(records);
  const view = window.find(({ type }) => type === REC.WINDOW2)?.data;
  if (!view || view.length < 2) return {};
  const flags = u16(view, 0);
  const pane = window.find(({ type }) => type === REC.PANE)?.data;
  const zoom = isShownAsPages(window) ? u16(view, USUAL_ZOOM) : zoomOf(window);
  return {
    ...((flags & WINDOW.frozen) !== 0 && pane ? frozenPane(pane) : {}),
    ...((flags & WINDOW.gridlines) !== 0 ? {} : { showGridLines: false }),
    ...((flags & WINDOW.zeros) !== 0 ? {} : { showZeros: false }),
    ...((flags & WINDOW.rightToLeft) !== 0 ? { rightToLeft: true } : {}),
    ...zoomed(zoom),
  };
}

/** §18.3.1.87 has 10 to 400, and a sheet at its own size says none. */
const zoomed = (percent: number): { zoomPercent?: number } =>
  percent >= 10 && percent <= 400 && percent !== 100 ? { zoomPercent: percent } : {};

function firstWindow(records: ReadonlyArray<BiffRecord>): ReadonlyArray<BiffRecord> {
  const start = records.findIndex(({ type }) => type === REC.WINDOW2);
  if (start === -1) return [];
  const next = records.findIndex(({ type }, i) => i > start && type === REC.WINDOW2);
  return records.slice(start, next === -1 ? undefined : next);
}

/** §2.4.189 Pane — columns to the left and rows above the split, where the panes are frozen. */
function frozenPane(d: Uint8Array): { pane?: SheetPane } {
  const [frozenCols, frozenRows] = [u16(d, 0), u16(d, 2)];
  return d.length >= 4 && (frozenRows > 0 || frozenCols > 0)
    ? { pane: { frozenRows, frozenCols } }
    : {};
}

/** §2.4.247 Scl — a fraction; a window without one shows the sheet at its own size. */
function zoomOf(window: ReadonlyArray<BiffRecord>): number {
  const scale = window.find(({ type }) => type === REC.SCL)?.data;
  return scale && u16(scale, 2) > 0 ? Math.round((u16(scale, 0) * 100) / u16(scale, 2)) : 0;
}

/** Whether a window shows a sheet with its page breaks, or page by page. */
const isShownAsPages = (window: ReadonlyArray<BiffRecord>): boolean =>
  window.some(
    ({ type, data }) =>
      (type === REC.WINDOW2 && (u16(data, 0) & WINDOW.pageBreaks) !== 0) ||
      (type === REC.PLV && (u16(data, PAGE_LAYOUT) & 1) !== 0),
  );

/**
 * What a sheet says of its tab and its groups.
 *
 * @param records The sheet's records.
 * @param book    The workbook's palette and theme.
 * @returns What the tree has of them.
 */
export function readSheetSettings(
  records: ReadonlyArray<BiffRecord>,
  book: Pick<RuleBook, 'color' | 'theme'>,
): Pick<
  ParsedWorksheet,
  'tabColor' | 'rowOutlines' | 'columnOutlines' | 'summaryAbove' | 'summaryLeft'
> {
  const rowOutlines: Array<RowOutline> = [];
  const columnOutlines: Array<ColumnOutline> = [];
  let tabColor: string | undefined;
  let sums: number = SUMS.below | SUMS.right;
  for (const { type, data } of records) {
    if (type === REC.ROW && data.length >= 14) {
      // §2.4.221 — iOutLevel, the three lowest bits, and fCollapsed.
      const outline = outlineOf(data[12]! & 7, (data[12]! & 0x10) !== 0);
      if (outline) rowOutlines.push({ row: u16(data, 0), ...outline });
    } else if (type === REC.COLINFO && data.length >= 10) {
      // §2.4.53 — the same, from the second byte on.
      const outline = outlineOf(data[9]! & 7, (data[9]! & 0x10) !== 0);
      if (outline) {
        columnOutlines.push({ min: u16(data, 0) + 1, max: u16(data, 2) + 1, ...outline });
      }
    } else if (type === REC.WSBOOL && data.length >= 2) sums = u16(data, 0);
    else if (type === REC.SHEETEXT) tabColor = tabColorOf(data, book);
  }
  return {
    ...(tabColor === undefined ? {} : { tabColor }),
    ...(rowOutlines.length > 0 ? { rowOutlines } : {}),
    ...(columnOutlines.length > 0 ? { columnOutlines } : {}),
    ...((sums & SUMS.below) !== 0 ? {} : { summaryAbove: true as const }),
    ...((sums & SUMS.right) !== 0 ? {} : { summaryLeft: true as const }),
  };
}

/**
 * What a sheet that is a chart says beside it: the colour of its tab and its zoom. What
 * else its window says is not for such a sheet (§2.4.346) and is left alone.
 *
 * @param records The sheet's records.
 * @param book    The workbook's palette and theme.
 * @returns What the tree has of them.
 */
export function readChartSheetSettings(
  records: ReadonlyArray<BiffRecord>,
  book: Pick<RuleBook, 'color' | 'theme'>,
): Pick<ParsedWorksheet, 'tabColor' | 'zoomPercent'> {
  const { tabColor } = readSheetSettings(records, book);
  return {
    ...(tabColor === undefined ? {} : { tabColor }),
    ...zoomed(zoomOf(firstWindow(records))),
  };
}

const outlineOf = (level: number, collapsed: boolean): Omit<RowOutline, 'row'> | undefined =>
  level > 0 || collapsed ? { level, ...(collapsed ? { collapsed } : {}) } : undefined;

// §2.5.238 — the colour itself is the tab's where no Excel before 2007 has given the tab
// another one since: then the two palette indices differ.
function tabColorOf(d: Uint8Array, book: Pick<RuleBook, 'color' | 'theme'>): string | undefined {
  if (d.length <= TAB.index) return undefined;
  const index = d[TAB.index]! & TAB_INDEX;
  if (index === TAB_INDEX) return undefined;
  const isLater = d.length >= TAB.end && (d[TAB.laterIndex]! & TAB_INDEX) === index;
  return (
    (isLater ? cfColorHex(d.subarray(TAB.color, TAB.end), book) : undefined) ?? book.color(index)
  );
}

/**
 * What of these a workbook written from the tree lacks, and no page would show.
 *
 * @param records  The sheet's records.
 * @param hasViews Whether views saved by name were taken out of them.
 * @returns It in words.
 */
export function unreadSettings(
  records: ReadonlyArray<BiffRecord>,
  hasViews: boolean,
): Array<string> {
  return [
    ...(hasViews ? ['views saved by name'] : []),
    ...(isShownAsPages(firstWindow(records)) ? ['sheets shown as their pages'] : []),
    // §2.4.246 — the count of the scenarios that follow.
    ...(records.some(({ type, data }) => type === REC.SCENMAN && u16(data, 0) > 0)
      ? ['scenarios']
      : []),
  ];
}
