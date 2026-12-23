// ECMA-376 Part 1 §18.3.1.40 `<f>`, §18.2.2 `<calcPr>` and §18.14, the other
// workbooks formulas read: how the cells of a written workbook are worked out.

import type { SheetCalculation, SheetExternalBook } from '@/core/ir/sheet';
import type { CellFormula } from '@/core/spreadsheet-model';

import {
  MAIN_NS,
  XML_DECL,
  escapeAttr,
  escapeCellText,
  rangeRef,
  transitional,
} from '@/excel/writer/xml';

/** Whether a formula can be written: one its file does not spell out cannot. */
export const isSpelled = (formula: CellFormula): boolean =>
  formula.text !== undefined || formula.shared !== undefined;

/**
 * Write a cell's formula.
 *
 * @param formula The formula.
 * @returns The element, or nothing for one that is not spelled out.
 */
export function formulaXml(formula: CellFormula | undefined): string {
  if (!formula || !isSpelled(formula)) return '';
  const { text, shared, range } = formula;
  const ref = range ? ` ref="${rangeRef(range)}"` : '';
  if (text === undefined) return `<f t="shared" si="${shared}"/>`;
  const kind =
    shared !== undefined ? ` t="shared"${ref} si="${shared}"` : ref && ` t="array"${ref}`;
  return `<f${kind}>${escapeCellText(text)}</f>`;
}

/**
 * Write how the workbook is worked out.
 *
 * @param calculation What its file says of it.
 * @returns The element, or nothing.
 */
export function calcPrXml(calculation: SheetCalculation | undefined): string {
  if (!calculation) return '';
  const { version, calculated, onLoad, mode, iterate, asShown, r1c1 } = calculation;
  // Every setting stated, by its default as well, and no version: that says that
  // the results are there, as it does in a file of LibreOffice.
  const all = calculated === true && version === undefined;
  const { count, delta } = { ...(all ? { count: 100, delta: 0.001 } : {}), ...iterate };
  const attributes =
    (version !== undefined ? ` calcId="${version}"` : '') +
    (mode ? ` calcMode="${mode}"` : '') +
    (onLoad ? ' fullCalcOnLoad="1"' : '') +
    (r1c1 ? ' refMode="R1C1"' : all ? ' refMode="A1"' : '') +
    (iterate ? ' iterate="1"' : all ? ' iterate="0"' : '') +
    (count !== undefined ? ` iterateCount="${count}"` : '') +
    (delta !== undefined ? ` iterateDelta="${delta}"` : '') +
    (asShown ? ' fullPrecision="0"' : '');
  return attributes ? `<calcPr${attributes}/>` : '';
}

/**
 * The part of another workbook. One that was missing from the file is written
 * without sheets: the formulas that name the books after it go by their places.
 *
 * @param book The other workbook.
 * @returns The part's bytes.
 */
export function externalBookPart(book: SheetExternalBook): Uint8Array {
  if (book.xml.length === 0) {
    return new TextEncoder().encode(`${XML_DECL}<externalLink xmlns="${MAIN_NS}"/>`);
  }
  const text = new TextDecoder().decode(book.xml);
  const named = transitional(text);
  return named === text ? book.xml : new TextEncoder().encode(named);
}

/**
 * [MS-XLSX] §2.3.8 — the part that says of the cells with `cm="1"` that their
 * array formula takes as many cells as it needs. Without it Excel shows such a
 * formula in braces, as one entered for the cells it has.
 */
export const SPILLS_XML =
  `${XML_DECL}<metadata xmlns="${MAIN_NS}"` +
  ' xmlns:xda="http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray">' +
  '<metadataTypes count="1"><metadataType name="XLDAPR" minSupportedVersion="120000" copy="1"' +
  ' pasteAll="1" pasteValues="1" merge="1" splitFirst="1" rowColShift="1" clearFormats="1"' +
  ' clearComments="1" assign="1" coerce="1" cellMeta="1"/></metadataTypes>' +
  '<futureMetadata name="XLDAPR" count="1"><bk><extLst>' +
  '<ext uri="{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}">' +
  '<xda:dynamicArrayProperties fDynamic="1" fCollapsed="0"/></ext></extLst></bk></futureMetadata>' +
  '<cellMetadata count="1"><bk><rc t="1" v="0"/></bk></cellMetadata></metadata>';

/** §18.2.8 — the number of another workbook, by its place. */
export const externalReferencesXml = (ids: ReadonlyArray<string>): string =>
  ids.length === 0
    ? ''
    : `<externalReferences>${ids
        .map((id) => `<externalReference r:id="${escapeAttr(id)}"/>`)
        .join('')}</externalReferences>`;
