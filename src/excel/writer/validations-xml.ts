// ECMA-376 Part 1 §18.3.1.32 `<dataValidations>` — what the cells of a written
// sheet let in — and [MS-XLSX] §2.6.9, where Office 2010 keeps those whose
// formulas read another sheet.

import type { DataValidation } from '@/core/spreadsheet-model';

import { X14_NS, XM_NS, escapeAttr, escapeText, rangeRef } from '@/excel/writer/xml';

/**
 * Write a sheet's own validations.
 *
 * @param validations The validations.
 * @returns The element, or nothing.
 */
export function validationsXml(validations: ReadonlyArray<DataValidation> | undefined): string {
  if (!validations || validations.length === 0) return '';
  const items = validations.map(
    (v) =>
      `<dataValidation${attributes(v)} sqref="${sqref(v)}">` +
      formulas(v, (tag, formula) => `<${tag}>${escapeText(formula)}</${tag}>`) +
      '</dataValidation>',
  );
  return `<dataValidations count="${items.length}">${items.join('')}</dataValidations>`;
}

/**
 * Write the validations of the worksheet's extension.
 *
 * @param validations The validations.
 * @returns The `<ext>` that has them, or nothing.
 */
export function extendedValidationsXml(
  validations: ReadonlyArray<DataValidation> | undefined,
): string {
  if (!validations || validations.length === 0) return '';
  const items = validations.map(
    (v) =>
      `<x14:dataValidation${attributes(v)}>` +
      formulas(
        v,
        (tag, formula) => `<x14:${tag}><xm:f>${escapeText(formula)}</xm:f></x14:${tag}>`,
      ) +
      `<xm:sqref>${sqref(v)}</xm:sqref></x14:dataValidation>`,
  );
  return (
    `<ext uri="{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}" xmlns:x14="${X14_NS}">` +
    `<x14:dataValidations count="${items.length}" xmlns:xm="${XM_NS}">${items.join('')}` +
    '</x14:dataValidations></ext>'
  );
}

const sqref = (v: DataValidation): string => v.ranges.map(rangeRef).join(' ');

const formulas = (
  { formula1, formula2 }: DataValidation,
  write: (tag: 'formula1' | 'formula2', formula: string) => string,
): string =>
  (formula1 !== undefined ? write('formula1', formula1) : '') +
  (formula2 !== undefined ? write('formula2', formula2) : '');

// `showDropDown` keeps the standard's inverted sense: it is "1" to HIDE the list.
function attributes(v: DataValidation): string {
  const said = (name: string, value: string | undefined): string =>
    value !== undefined ? ` ${name}="${escapeAttr(value)}"` : '';
  return (
    (v.type !== 'none' ? ` type="${v.type}"` : '') +
    said('operator', v.operator) +
    (v.allowBlank ? ' allowBlank="1"' : '') +
    (v.showDropDown ? ' showDropDown="1"' : '') +
    (v.showInputMessage ? ' showInputMessage="1"' : '') +
    (v.showErrorMessage ? ' showErrorMessage="1"' : '') +
    said('errorStyle', v.errorStyle) +
    said('promptTitle', v.promptTitle) +
    said('prompt', v.prompt) +
    said('errorTitle', v.errorTitle) +
    said('error', v.error)
  );
}
