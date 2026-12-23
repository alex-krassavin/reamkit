// ECMA-376 Part 1 §18.2.29, §18.3.1.71, §18.3.1.85 — what a workbook and its sheets
// are protected against. No page shows it: it is read for a workbook that is written
// again. A password is in no file, only what it is checked against, and that is
// carried as it is.

import type {
  PasswordHash,
  ProtectedRange,
  SheetAction,
  SheetProtection,
  WorkbookProtection,
} from '@/core/spreadsheet-model';

/**
 * §18.3.1.85 — what a protected sheet can still allow, by the attribute that locks it,
 * and whether the attribute locks it where it is not stated.
 */
export const SHEET_ACTIONS: ReadonlyArray<readonly [action: SheetAction, locked: boolean]> = [
  ['selectLockedCells', false],
  ['selectUnlockedCells', false],
  ['formatCells', true],
  ['formatColumns', true],
  ['formatRows', true],
  ['insertColumns', true],
  ['insertRows', true],
  ['insertHyperlinks', true],
  ['deleteColumns', true],
  ['deleteRows', true],
  ['sort', true],
  ['autoFilter', true],
  ['pivotTables', true],
];

type Attributes = Readonly<Record<string, unknown>>;

const nodeOf = (value: unknown): Attributes | undefined =>
  value && typeof value === 'object' && !Array.isArray(value) ? (value as Attributes) : undefined;

const listOf = (value: unknown): ReadonlyArray<unknown> =>
  Array.isArray(value) ? value : value === undefined ? [] : [value];

function text(node: Attributes, name: string): string | undefined {
  const value = node[`@_${name}`];
  return typeof value === 'string' && value !== '' ? value : undefined;
}

function on(node: Attributes, name: string, otherwise = false): boolean {
  const value = text(node, name);
  return value === undefined ? otherwise : value === '1' || value === 'true' || value === 'on';
}

/** The attributes of a hash: `password`, or `workbookPassword` for a workbook's (§18.2.29). */
function hashOf(node: Attributes, of: '' | 'workbook' = ''): PasswordHash | undefined {
  const named = (name: string): string | undefined =>
    text(node, of ? `${of}${name[0]!.toUpperCase()}${name.slice(1)}` : name);
  const verifier = named('password');
  const characterSet = named('passwordCharacterSet');
  const algorithm = named('algorithmName');
  const hash = named('hashValue');
  const salt = named('saltValue');
  const spins = Number(named('spinCount') ?? NaN);
  const stated: PasswordHash = {
    ...(verifier !== undefined ? { verifier } : {}),
    ...(characterSet !== undefined ? { characterSet } : {}),
    ...(algorithm !== undefined ? { algorithm } : {}),
    ...(hash !== undefined ? { hash } : {}),
    ...(salt !== undefined ? { salt } : {}),
    ...(Number.isInteger(spins) && spins >= 0 ? { spinCount: spins } : {}),
  };
  return verifier !== undefined || hash !== undefined ? stated : undefined;
}

/**
 * Read §18.3.1.85 `<sheetProtection>`, a chart sheet's too, which has `content` for `sheet`.
 *
 * @param value The element, as the parser has it.
 * @returns What it says; undefined where there is none, or it says what none does.
 */
export function parseSheetProtection(value: unknown): SheetProtection | undefined {
  const node = nodeOf(value);
  if (!node) return undefined;
  const password = hashOf(node);
  const is = on(node, 'sheet') || on(node, 'content');
  const [objects, scenarios] = [on(node, 'objects'), on(node, 'scenarios')];
  const isUsual = SHEET_ACTIONS.every(([name, locked]) => on(node, name, locked) === locked);
  if (!is && !objects && !scenarios && !password && isUsual) return undefined;
  return {
    on: is,
    objects,
    scenarios,
    allows: SHEET_ACTIONS.filter(([name, locked]) => !on(node, name, locked)).map(([name]) => name),
    ...(password ? { password } : {}),
  };
}

/**
 * Read §18.3.1.71 `<protectedRanges>` — the ranges of a protected sheet that can be edited.
 *
 * @param value The element, as the parser has it.
 * @returns The ranges that have a name and a place.
 */
export function parseProtectedRanges(value: unknown): ReadonlyArray<ProtectedRange> {
  return listOf(nodeOf(value)?.['protectedRange']).flatMap((item): Array<ProtectedRange> => {
    const node = nodeOf(item);
    const name = node && text(node, 'name');
    const places = node && text(node, 'sqref');
    if (!node || name === undefined || places === undefined) return [];
    const password = hashOf(node);
    const users = [
      text(node, 'securityDescriptor'),
      ...listOf(node['securityDescriptor']).map((v) => (typeof v === 'string' ? v : undefined)),
    ].filter((v) => v !== undefined && v !== '');
    return [
      {
        name,
        places: places.trim().split(/\s+/),
        ...(password ? { password } : {}),
        ...(users.length > 0 ? { users: users as ReadonlyArray<string> } : {}),
      },
    ];
  });
}

/**
 * Read §18.2.29 `<workbookProtection>`.
 *
 * @param value The element, as the parser has it.
 * @returns What it locks; undefined where it locks nothing and has no password.
 */
export function parseWorkbookProtection(value: unknown): WorkbookProtection | undefined {
  const node = nodeOf(value);
  if (!node) return undefined;
  const password = hashOf(node, 'workbook');
  const structure = on(node, 'lockStructure');
  const windows = on(node, 'lockWindows');
  if (!structure && !windows && !password) return undefined;
  return { structure, windows, ...(password ? { password } : {}) };
}
