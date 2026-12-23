// ECMA-376 Part 1 §18.2.20 — workbook.xml.
// We extract the ordered list of sheet references; the renderer currently
// processes only the first sheet.

import { XMLParser } from 'fast-xml-parser';

import type { DefinedName, WorkbookProtection } from '@/core/spreadsheet-model';
import type { SheetCalculation } from '@/core/ir/sheet';

import { parseWorkbookProtection } from '@/excel/protection';

const decoder = new TextDecoder('utf-8');

const parser = new XMLParser({
  // §4.1 of XML 1.0: a numeric character reference is not an entity — `&#10;`
  // IS a line feed and every parser must decode it. fast-xml-parser gates that
  // on `htmlEntities`, which defaults to false, so `&#10;` reached the page as
  // five literal characters (formats.xlsx writes "Hello,&#10;Calc!"). Named
  // HTML entities come along with the switch; in XML they are undefined anyway,
  // and reading `&nbsp;` as a space beats drawing it. Nested DOCTYPE entities
  // stay unexpanded either way — the parser never registers them (54764-2.xlsx).
  htmlEntities: true,
  ignoreAttributes: false,
  attributeNamePrefix: '@_',
  textNodeName: '#text',
  parseAttributeValue: false,
  parseTagValue: false,
  trimValues: false,
  // Some producers (e.g. Haansoft HCell) write SpreadsheetML with an explicit
  // `x:` namespace prefix (<x:workbook>, <x:sheets>, <x:sheet r:id=…>) instead
  // of the default namespace. Strip prefixes so the local-name lookups below
  // (and `r:id` → `id`) match regardless of prefix. ECMA-376 permits any prefix.
  removeNSPrefix: true,
});

/** §18.2.19 `<sheet name sheetId r:id>` — one worksheet reference in tab order. */
export interface SheetReference {
  /** The sheet (tab) display name. */
  readonly name: string;
  /** The workbook-internal sheet id (`@sheetId`); `''` when absent. */
  readonly sheetId: string;
  /** The relationship id (`r:id`) resolving to the sheet's worksheet part. */
  readonly relationshipId: string;
  /**
   * §18.2.19 `@state` — `hidden` or `veryHidden` when the tab is not shown.
   * Excel and LibreOffice print only visible sheets.
   */
  readonly hidden?: boolean;
  /** …`veryHidden`. */
  readonly veryHidden?: true;
}

// DefinedName (the workbook's named ranges — print areas/titles ride these)
// now lives in @/core/spreadsheet-model; imported above.

/** The parsed `workbook.xml`: the ordered sheet list, the date epoch and defined names. */
export interface ParsedWorkbook {
  /** The worksheet references in tab order. */
  readonly sheets: ReadonlyArray<SheetReference>;
  /**
   * ECMA-376 Part 1 §18.2.28 — `<workbookPr date1904="1"/>`. When true the
   * serial-to-date conversion uses 1904-01-01 as day 0 instead of the
   * standard 1899-12-30 epoch (legacy Mac Excel files).
   */
  readonly date1904: boolean;
  /** §18.2.5 workbook defined names (print areas/titles, named ranges). */
  readonly definedNames: ReadonlyArray<DefinedName>;
  /**
   * Whether Excel 2007 saved the workbook last (`fileVersion/@lastEdited` 4):
   * the automatic axes and gridlines of its charts are grey, a later one's black.
   */
  readonly office2007: boolean;
  /**
   * §18.2.28 `workbookPr/@defaultThemeVersion`, the version of the default
   * theme the workbook was made with: 124226 in Excel 2007's and 2010's.
   */
  readonly themeVersion?: number;
  /** §18.2.30 `workbookView/@activeTab` of its first window — the place of the sheet in front. */
  readonly activeTab: number;
  /** §18.2.2 `<calcPr>`; undefined where it says nothing. */
  readonly calculation?: SheetCalculation;
  /** §18.2.29 `<workbookProtection>`; undefined where it locks nothing. */
  readonly protection?: WorkbookProtection;
  /** §18.2.9 `<externalReferences>` — the other workbooks, by their relationships. */
  readonly externalBooks: ReadonlyArray<string>;
  /** It has names for macros (§18.2.5), which `definedNames` leaves out. */
  readonly macroNames: boolean;
}

/**
 * Parse `workbook.xml` into its ordered {@link SheetReference} list plus the date
 * epoch and {@link ParsedWorkbook.definedNames}. A sheet entry missing a name or
 * relationship id is skipped; a malformed root yields an empty workbook.
 */
export function parseWorkbook(data: Uint8Array): ParsedWorkbook {
  const xml = decoder.decode(data);
  const tree = parser.parse(xml) as Record<string, unknown>;
  const workbook = tree['workbook'];
  if (!workbook || typeof workbook !== 'object') {
    return {
      sheets: [],
      date1904: false,
      definedNames: [],
      office2007: false,
      activeTab: 0,
      externalBooks: [],
      macroNames: false,
    };
  }
  const wbObj = workbook as Record<string, unknown>;
  const date1904 = parseDate1904(wbObj);
  const { definedNames, macroNames } = parseDefinedNames(wbObj);
  const version = wbObj['fileVersion'];
  const office2007 =
    typeof version === 'object' &&
    version !== null &&
    strAttr(version as Record<string, unknown>, 'lastEdited') === '4';
  const properties = wbObj['workbookPr'];
  const stated =
    typeof properties === 'object' && properties !== null
      ? Number(strAttr(properties as Record<string, unknown>, 'defaultThemeVersion') ?? NaN)
      : NaN;
  const themeVersion = Number.isFinite(stated) ? { themeVersion: stated } : {};
  const calculation = parseCalculation(wbObj['calcPr']);
  const protection = parseWorkbookProtection(wbObj['workbookProtection']);
  const common = {
    date1904,
    definedNames,
    office2007,
    ...themeVersion,
    activeTab: parseActiveTab(wbObj['bookViews']),
    ...(calculation ? { calculation } : {}),
    ...(protection ? { protection } : {}),
    externalBooks: parseExternalBooks(wbObj),
    macroNames,
  };
  const sheets = wbObj['sheets'];
  if (!sheets || typeof sheets !== 'object') {
    return { sheets: [], ...common };
  }
  const sheetRaw = (sheets as Record<string, unknown>)['sheet'];
  const items = Array.isArray(sheetRaw) ? sheetRaw : sheetRaw !== undefined ? [sheetRaw] : [];
  const out: Array<SheetReference> = [];
  for (const item of items) {
    if (!item || typeof item !== 'object') continue;
    const obj = item as Record<string, unknown>;
    const name = strAttr(obj, 'name');
    const sheetId = strAttr(obj, 'sheetId');
    const rId = strAttr(obj, 'r:id') ?? strAttr(obj, 'id');
    if (!name || !rId) continue;
    const state = strAttr(obj, 'state');
    const hidden = state === 'hidden' || state === 'veryHidden';
    out.push({
      name,
      sheetId: sheetId ?? '',
      relationshipId: rId,
      ...(hidden ? { hidden } : {}),
      ...(state === 'veryHidden' ? { veryHidden: true as const } : {}),
    });
  }
  return { sheets: out, ...common };
}

function parseActiveTab(node: unknown): number {
  if (!node || typeof node !== 'object') return 0;
  const views = (node as Record<string, unknown>)['workbookView'];
  const first: unknown = Array.isArray(views) ? views[0] : views;
  if (!first || typeof first !== 'object') return 0;
  const tab = Number(strAttr(first as Record<string, unknown>, 'activeTab') ?? 0);
  return Number.isInteger(tab) && tab > 0 ? tab : 0;
}

// LibreOffice writes each of these, whatever program the document's properties
// still name, and no version.
const LIBREOFFICE_SETTINGS = ['iterateCount', 'refMode', 'iterate', 'iterateDelta'];

function parseCalculation(node: unknown): SheetCalculation | undefined {
  if (!node || typeof node !== 'object') return undefined;
  const obj = node as Record<string, unknown>;
  const on = (name: string): boolean => ['1', 'true'].includes(strAttr(obj, name) ?? '');
  const number = (name: string): number | undefined => {
    const value = Number(strAttr(obj, name) ?? NaN);
    return Number.isFinite(value) && value > 0 ? value : undefined;
  };
  const version = number('calcId');
  const count = number('iterateCount');
  const delta = number('iterateDelta');
  const mode = strAttr(obj, 'calcMode');
  const calculation: SheetCalculation = {
    ...(version !== undefined
      ? { version }
      : LIBREOFFICE_SETTINGS.every((name) => strAttr(obj, name) !== undefined)
        ? { calculated: true as const }
        : {}),
    ...(on('fullCalcOnLoad') ? { onLoad: true as const } : {}),
    ...(mode === 'manual' || mode === 'autoNoTable' ? { mode } : {}),
    ...(on('iterate')
      ? {
          iterate: {
            ...(count !== undefined ? { count } : {}),
            ...(delta !== undefined ? { delta } : {}),
          },
        }
      : {}),
    ...(['0', 'false'].includes(strAttr(obj, 'fullPrecision') ?? '')
      ? { asShown: true as const }
      : {}),
    ...(strAttr(obj, 'refMode') === 'R1C1' ? { r1c1: true as const } : {}),
  };
  return Object.keys(calculation).length > 0 ? calculation : undefined;
}

function parseExternalBooks(wbObj: Record<string, unknown>): Array<string> {
  const node = wbObj['externalReferences'];
  if (!node || typeof node !== 'object') return [];
  const raw = (node as Record<string, unknown>)['externalReference'];
  const items = Array.isArray(raw) ? raw : raw !== undefined ? [raw] : [];
  // One without its relationship still counts: the numbers go by their places.
  return items.map((item) =>
    item && typeof item === 'object'
      ? (strAttr(item as Record<string, unknown>, 'r:id') ??
        strAttr(item as Record<string, unknown>, 'id') ??
        '')
      : '',
  );
}

// §18.2.5 — what a name of a macro says it is: a command, a function, or one of
// Excel 4.0's.
const MACRO_NAME = ['function', 'vbProcedure', 'xlm'];

function parseDefinedNames(
  wbObj: Record<string, unknown>,
): Pick<ParsedWorkbook, 'definedNames' | 'macroNames'> {
  const node = wbObj['definedNames'];
  if (!node || typeof node !== 'object') return { definedNames: [], macroNames: false };
  let macroNames = false;
  const raw = (node as Record<string, unknown>)['definedName'];
  const items = Array.isArray(raw) ? raw : raw !== undefined ? [raw] : [];
  const out: Array<DefinedName> = [];
  for (const item of items) {
    if (!item || typeof item !== 'object') continue;
    const obj = item as Record<string, unknown>;
    const name = strAttr(obj, 'name');
    if (!name) continue;
    if (MACRO_NAME.some((kind) => ['1', 'true'].includes(strAttr(obj, kind) ?? ''))) {
      macroNames = true;
      continue;
    }
    const value = textOf(obj['#text']);
    const localRaw = strAttr(obj, 'localSheetId');
    const comment = strAttr(obj, 'comment');
    const localSheetId = localRaw !== undefined ? Number(localRaw) : undefined;
    out.push({
      name,
      value,
      ...(localSheetId !== undefined && Number.isInteger(localSheetId) ? { localSheetId } : {}),
      ...(['1', 'true'].includes(strAttr(obj, 'hidden') ?? '') ? { hidden: true as const } : {}),
      ...(comment ? { comment } : {}),
    });
  }
  return { definedNames: out, macroNames };
}

function textOf(node: unknown): string {
  if (typeof node === 'string') return node;
  if (typeof node === 'number') return String(node);
  return '';
}

function parseDate1904(wbObj: Record<string, unknown>): boolean {
  const pr = wbObj['workbookPr'];
  if (!pr || typeof pr !== 'object') return false;
  const raw = strAttr(pr as Record<string, unknown>, 'date1904');
  return raw === '1' || raw === 'true';
}

function strAttr(obj: Record<string, unknown>, key: string): string | undefined {
  const v = obj[`@_${key}`];
  return typeof v === 'string' ? v : undefined;
}
