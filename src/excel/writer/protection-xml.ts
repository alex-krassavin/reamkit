// ECMA-376 Part 1 §18.2.29, §18.3.1.71, §18.3.1.85 — what a written workbook and its
// sheets are protected against, with the hashes of their passwords as they were.

import type { ParsedWorksheet, PasswordHash, WorkbookProtection } from '@/core/spreadsheet-model';

import { SHEET_ACTIONS } from '@/excel/protection';
import { escapeAttr, escapeText } from '@/excel/writer/xml';

const stated = (name: string, value: string | number | undefined): string =>
  value === undefined ? '' : ` ${name}="${escapeAttr(String(value))}"`;

const flag = (name: string, value: boolean, otherwise = false): string =>
  value === otherwise ? '' : ` ${name}="${value ? 1 : 0}"`;

function hashXml(password: PasswordHash | undefined, of: '' | 'workbook' = ''): string {
  if (!password) return '';
  const named = (name: string): string =>
    of ? `${of}${name[0]!.toUpperCase()}${name.slice(1)}` : name;
  return (
    stated(named('algorithmName'), password.algorithm) +
    stated(named('hashValue'), password.hash) +
    stated(named('saltValue'), password.salt) +
    stated(named('spinCount'), password.spinCount) +
    stated(named('password'), password.verifier) +
    (of ? stated(named('passwordCharacterSet'), password.characterSet) : '')
  );
}

/**
 * Write what a sheet is protected against, and the ranges it leaves open.
 *
 * @param grid      The sheet.
 * @param chartOnly Whether it is written as a chart sheet.
 * @returns `<sheetProtection>` and `<protectedRanges>`; a chart sheet has only the first,
 *          by the names of its own (§18.3.1.12). Empty where it says nothing of either.
 */
export function protectionXml(
  { protection, protectedRanges = [] }: ParsedWorksheet,
  chartOnly = false,
): string {
  const own = protection
    ? '<sheetProtection' +
      hashXml(protection.password) +
      flag(chartOnly ? 'content' : 'sheet', protection.on) +
      flag('objects', protection.objects) +
      (chartOnly
        ? ''
        : flag('scenarios', protection.scenarios) +
          SHEET_ACTIONS.map(([name, locked]) =>
            flag(name, !protection.allows.includes(name), locked),
          ).join('')) +
      '/>'
    : '';
  if (chartOnly || protectedRanges.length === 0) return own;
  const ranges = protectedRanges.map(({ name, places, password, users = [] }) => {
    const [only, ...more] = users;
    const listed = more.length > 0 ? users : [];
    const inside = listed.map((v) => `<securityDescriptor>${escapeText(v)}</securityDescriptor>`);
    return (
      `<protectedRange${hashXml(password)} sqref="${escapeAttr(places.join(' '))}"` +
      ` name="${escapeAttr(name)}"` +
      (more.length > 0
        ? `>${inside.join('')}</protectedRange>`
        : `${stated('securityDescriptor', only)}/>`)
    );
  });
  return `${own}<protectedRanges>${ranges.join('')}</protectedRanges>`;
}

/**
 * Write what a workbook is protected against.
 *
 * @param protection What it is.
 * @returns `<workbookProtection>`, or nothing.
 */
export function workbookProtectionXml(protection: WorkbookProtection | undefined): string {
  if (!protection) return '';
  return (
    '<workbookProtection' +
    hashXml(protection.password, 'workbook') +
    flag('lockStructure', protection.structure) +
    flag('lockWindows', protection.windows) +
    '/>'
  );
}
