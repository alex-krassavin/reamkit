// [MS-XLS] §2.4.207 Protect, §2.4.191 Password, §2.4.111 Feat — what an .xls and its sheets are
// protected against, as the tree has it of an .xlsx.

import type {
  ProtectedRange,
  SheetAction,
  SheetProtection,
  WorkbookProtection,
} from '@/core/spreadsheet-model';

import { SHEET_ACTIONS } from '@/excel/protection';
import { formatCellRef } from '@/excel/cell-reference';

const REC = {
  PROTECT: 0x0012,
  PASSWORD: 0x0013,
  WINPROTECT: 0x0019,
  OBJPROTECT: 0x0063,
  SCENPROTECT: 0x00dd,
  FEATHDR: 0x0867,
  FEAT: 0x0868,
  FILESHARING: 0x005b,
  WRITEPROTECT: 0x0086,
  PROT4REV: 0x01af,
} as const;

interface BiffRecord {
  readonly type: number;
  readonly data: Uint8Array;
}

/** §2.5.237 — a shared feature that is about protection. */
const ISF_PROTECTION = 2;
/** §2.4.112 FeatHdr — where its feature, the word on its data and the data stand. */
const HEADER = { feature: 12, data: 15, bits: 19 } as const;
/** …for a header that has data. */
const HAS_DATA = 0xffffffff;
/** §2.4.111 Feat — where its feature, the count of its ranges and the ranges stand. */
const FEATURE = { feature: 12, ranges: 19, first: 27 } as const;
/** The size of a range (Ref8U). */
const RANGE = 8;

/** EnhancedProtection — what each bit, from the lowest, allows when it is set. */
const ALLOWED: ReadonlyArray<SheetAction | undefined> = [
  // Embedded objects and scenarios, which records of their own lock.
  undefined,
  undefined,
  'formatCells',
  'formatColumns',
  'formatRows',
  'insertColumns',
  'insertRows',
  'insertHyperlinks',
  'deleteColumns',
  'deleteRows',
  'selectLockedCells',
  'sort',
  'autoFilter',
  'pivotTables',
  'selectUnlockedCells',
];

const u16 = (d: Uint8Array, at: number): number => (d[at] ?? 0) | ((d[at + 1] ?? 0) << 8);
const u32 = (d: Uint8Array, at: number): number => (u16(d, at) | (u16(d, at + 2) << 16)) >>> 0;

const wordOf = (records: ReadonlyArray<BiffRecord>, type: number): number =>
  u16(records.find((rec) => rec.type === type)?.data ?? new Uint8Array(), 0);

/** §2.2.9 — the sixteen bits a password is checked against; none for 0. */
const passwordOf = (verifier: number) =>
  verifier === 0
    ? {}
    : { password: { verifier: verifier.toString(16).toUpperCase().padStart(4, '0') } };

/** What a protected sheet allows; undefined where nothing says it, as in Excel 2000's files. */
function allowed(records: ReadonlyArray<BiffRecord>): ReadonlyArray<SheetAction> | undefined {
  const header = records.find(
    ({ type, data }) =>
      type === REC.FEATHDR &&
      data.length >= HEADER.bits + 4 &&
      u16(data, HEADER.feature) === ISF_PROTECTION &&
      u32(data, HEADER.data) === HAS_DATA,
  );
  if (!header) return undefined;
  const bits = u32(header.data, HEADER.bits);
  const can = new Set(ALLOWED.filter((_, bit) => ((bits >>> bit) & 1) === 1));
  return SHEET_ACTIONS.map(([name]) => name).filter((name) => can.has(name));
}

/** §2.4.111 — a range of a protected sheet that can be edited. */
function editable(data: Uint8Array): (ProtectedRange & { readonly named: boolean }) | undefined {
  if (u16(data, FEATURE.feature) !== ISF_PROTECTION) return undefined;
  const count = u16(data, FEATURE.ranges);
  const at = FEATURE.first + count * RANGE;
  if (count === 0 || at + 11 > data.length) return undefined;
  const places = Array.from({ length: count }, (_, i) => {
    const from = FEATURE.first + i * RANGE;
    const start = formatCellRef({ row: u16(data, from), column: u16(data, from + 4) });
    const end = formatCellRef({ row: u16(data, from + 2), column: u16(data, from + 6) });
    return start === end ? start : `${start}:${end}`;
  });
  // FeatProtection: whether it names users, its password, its name.
  const length = u16(data, at + 8);
  const wide = (data[at + 10] ?? 0) & 1;
  const name = Array.from({ length }, (_, i) =>
    wide ? u16(data, at + 11 + i * 2) : (data[at + 11 + i] ?? 0),
  );
  return {
    name: String.fromCharCode(...name.filter((code) => code !== 0)),
    places,
    ...passwordOf(u32(data, at + 4) & 0xffff),
    named: (u32(data, at) & 1) === 1,
  };
}

/**
 * Read what a sheet is protected against.
 *
 * @param records The sheet's own records.
 * @param globals The workbook's, which can say what a protected sheet allows as well.
 * @returns The fields of the grid that say it, and whether a range was left out that users
 *          of its list could edit: it stays locked, since without the list all of them could.
 */
export function readSheetProtection(
  records: ReadonlyArray<BiffRecord>,
  globals: ReadonlyArray<BiffRecord>,
): {
  readonly protection?: SheetProtection;
  readonly protectedRanges?: ReadonlyArray<ProtectedRange>;
  readonly usersLeftOut: boolean;
} {
  const on = wordOf(records, REC.PROTECT) === 1;
  const allows = allowed(records) ?? allowed(globals);
  const ranges = records.flatMap(({ type, data }) => {
    const range = type === REC.FEAT ? editable(data) : undefined;
    return range && range.name !== '' ? [range] : [];
  });
  const open = ranges.filter(({ named }) => !named).map(({ named: _, ...range }) => range);
  return {
    ...(on
      ? {
          protection: {
            on,
            objects: wordOf(records, REC.OBJPROTECT) === 1,
            scenarios: wordOf(records, REC.SCENPROTECT) === 1,
            allows: allows ?? SHEET_ACTIONS.filter(([, locked]) => !locked).map(([name]) => name),
            ...passwordOf(wordOf(records, REC.PASSWORD)),
          },
        }
      : {}),
    ...(open.length > 0 ? { protectedRanges: open } : {}),
    usersLeftOut: open.length < ranges.length,
  };
}

/**
 * Read what a workbook is protected against.
 *
 * @param globals The workbook's own records.
 * @returns What it is; undefined where it is not.
 */
export function readWorkbookProtection(
  globals: ReadonlyArray<BiffRecord>,
): WorkbookProtection | undefined {
  const structure = wordOf(globals, REC.PROTECT) === 1;
  const windows = wordOf(globals, REC.WINPROTECT) === 1;
  if (!structure && !windows) return undefined;
  return { structure, windows, ...passwordOf(wordOf(globals, REC.PASSWORD)) };
}

/**
 * What asks a reader not to change the file, which the tree has no place for.
 *
 * @param globals The workbook's own records.
 * @returns Its names, in words.
 */
export function writeProtections(globals: ReadonlyArray<BiffRecord>): ReadonlyArray<string> {
  const sharing = globals.find(({ type }) => type === REC.FILESHARING)?.data;
  return [
    // §2.4.118, §2.4.350
    ...(sharing && u16(sharing, 0) === 1 ? ['the advice to open it for reading only'] : []),
    ...((sharing && u16(sharing, 2) !== 0) || globals.some(({ type }) => type === REC.WRITEPROTECT)
      ? ['a password for changing it']
      : []),
    ...(wordOf(globals, REC.PROT4REV) === 1 ? ['a lock on the history of its changes'] : []),
  ];
}
