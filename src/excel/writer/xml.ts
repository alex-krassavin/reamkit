// What the parts of a written workbook share: the namespaces, the references
// to cells and the escaping of texts.

import { escapeXmlText } from '@/core/opc/xml-entities';

/** §22.8 — the relationships a part names by their ids. */
export const R_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

/** §20.1 — DrawingML's own elements, a theme's among them. */
export const DRAWING_NS = 'http://schemas.openxmlformats.org/drawingml/2006/main';

/** The declaration every part opens with. */
export const XML_DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
/** SpreadsheetML's own namespace. */
export const MAIN_NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
/** Office 2010's additions to a worksheet, which stand in its `<extLst>`. */
export const X14_NS = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main';
/** …and the cells and formulas they name. */
export const XM_NS = 'http://schemas.microsoft.com/office/excel/2006/main';

/** 0-based (row, col) → an A1 reference (column letters + 1-based row). */
export function cellRef(row: number, col: number): string {
  let n = col + 1;
  let letters = '';
  while (n > 0) {
    const rem = (n - 1) % 26;
    letters = String.fromCharCode(65 + rem) + letters;
    n = Math.floor((n - 1) / 26);
  }
  return `${letters}${row + 1}`;
}

/** A range box → A1 reference (a single cell drops the redundant ":A1"). */
export function rangeRef(r: {
  readonly startRow: number;
  readonly startColumn: number;
  readonly endRow: number;
  readonly endColumn: number;
}): string {
  const a = cellRef(r.startRow, r.startColumn);
  if (r.startRow === r.endRow && r.startColumn === r.endColumn) return a;
  return `${a}:${cellRef(r.endRow, r.endColumn)}`;
}

// §22.9.2.19 ST_Xstring — a character XML cannot hold, as Excel spells it.
const spelled = (c: string): string =>
  `_x${c.charCodeAt(0).toString(16).toUpperCase().padStart(4, '0')}_`;

const markup = (s: string): string => escapeXmlText(s, spelled);

/** An element's text. */
export function escapeText(s: string): string {
  return markup(s).replaceAll('\r', '&#13;');
}

/** An attribute's value: a line break inside one is read as a space unless it is spelled. */
export function escapeAttr(s: string): string {
  return markup(s)
    .replaceAll('"', '&quot;')
    .replaceAll('\t', '&#9;')
    .replaceAll('\n', '&#10;')
    .replaceAll('\r', '&#13;');
}

/**
 * What a cell shows (§22.9.2.19 ST_Xstring): what XML cannot say, and the
 * carriage return any parser would take for a line feed, as `_xHHHH_` — and
 * the text that looks like such a spelling with its underscore spelled.
 */
export function escapeCellText(s: string): string {
  return markup(s.replace(/_(?=x[0-9A-Fa-f]{4}_)/g, '_x005F_').replaceAll('\r', '_x000D_'));
}

// ISO 29500 Strict calls the same elements by other namespaces.
const STRICT: ReadonlyArray<readonly [strict: string, transitional: string]> = [
  ['http://purl.oclc.org/ooxml/spreadsheetml/main', MAIN_NS],
  ['http://purl.oclc.org/ooxml/drawingml/main', DRAWING_NS],
  ['http://purl.oclc.org/ooxml/officeDocument/relationships', R_NS],
];

/**
 * A part, or a relationship's type, as a transitional workbook has it: a part of
 * the other kind inside one is a part Excel does not know.
 *
 * @param text What a strict or a transitional workbook says.
 * @returns The same in the transitional names.
 */
export function transitional(text: string): string {
  return STRICT.reduce((out, [strict, name]) => out.replaceAll(strict, name), text);
}
