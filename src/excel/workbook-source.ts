// What the parts of an .xlsx hold beside the tree, for a workbook that is written from
// the tree: taken from the package it was read from, when it is written.

import type { DocumentInfo } from '@/core/document-model';
import type { SheetDoc } from '@/core/ir/sheet';
import type { StoredRelationship } from '@/core/opc';
import type { XlsxStyles } from '@/core/spreadsheet-model';

import { OpcPackage, PartKeeper, isOoxmlRel, parseCoreProperties } from '@/core/opc';
import { parseXlsxStyles } from '@/excel/styles-parser';
import { parseWorkbook } from '@/excel/workbook-parser';
import { buildThemePalette, infoFromCore, readXlsxToSheetDoc } from '@/excel/xlsx-reader';
import { sameTree } from '@/core/same-tree';

const WORKBOOK_PART = 'xl/workbook.xml';

/** Data a workbook carries for others: a form's, a document library's… */
const DATA = /\/customXml$/;
/** …and what says which that is. */
const ABOUT_DATA = /\/customXmlProps$/;
/** What it says of itself beside `docProps/core.xml`: its company, its own properties, its label. */
const PROPERTIES =
  /\/(?:extended-properties|extendedProperties|custom-properties|customProperties|classificationlabels)$/;
const CARRIED = new RegExp(`${DATA.source}|${PROPERTIES.source}`);

/** Parts the tree has in its own way, and what a workbook written anew has none of: they repeat what is in others. */
const READ = new Set([
  ...['officeDocument', 'core-properties', 'coreProperties', 'thumbnail'],
  ...['worksheet', 'chartsheet', 'dialogsheet', 'styles', 'theme', 'sharedStrings', 'calcChain'],
  ...['externalLink', 'sheetMetadata', 'person', 'vbaProject', 'xlMacrosheet', 'xlIntlMacrosheet'],
]);

/** What an .xlsx holds of what is about the workbook, and what the tree had of it. */
export interface WorkbookSource {
  /** `xl/workbook.xml`. */
  readonly workbook: Uint8Array;
  /** §18.2.19 — its sheets by name and number (`sheetId`), in their order. */
  readonly sheets: ReadonlyArray<{ readonly name: string; readonly id: number }>;
  /** `xl/styles.xml`, and what is read of it. */
  readonly styles?: { readonly xml: Uint8Array; readonly read: XlsxStyles };
  /** `xl/theme/theme1.xml`, by which the colours of the styles go. */
  readonly theme?: Uint8Array;
  /** `docProps/core.xml`, and what is read of it. */
  readonly core?: { readonly xml: Uint8Array; readonly read: DocumentInfo | undefined };
  /** What else the workbook says of itself: its company, its own properties, its label. */
  readonly properties: ReadonlyArray<StoredRelationship>;
  /** The data it carries for others: a document library's columns, a form. */
  readonly data: ReadonlyArray<StoredRelationship>;
  /** What kinds of part it leads to that neither this nor the tree has (`connections`). */
  readonly others: ReadonlyArray<string>;
}

/**
 * Take from an .xlsx its workbook's own part, its styles, its properties and the data it carries.
 *
 * @param xlsx The package.
 * @returns What there is; undefined for a workbook whose part has a document type.
 */
export function workbookSource(xlsx: Uint8Array): WorkbookSource | undefined {
  const pkg = OpcPackage.open(xlsx);
  const keeper = new PartKeeper(pkg, ({ type, targetMode }) => {
    return targetMode !== 'External' && ABOUT_DATA.test(type);
  });
  const xmlOf = (part: string): Uint8Array | undefined => {
    const data = pkg.getPart(part);
    return data && keeper.keep(part, data)?.data;
  };
  const others: Array<string> = [];
  // What a part leads to and the tree has not is kept, or named among the others.
  const carried = (from: string, wanted: RegExp): Array<StoredRelationship> => {
    const kept = keeper
      .relationshipsOf(from, ({ type, targetMode }) => {
        return targetMode !== 'External' && wanted.test(type);
      })
      .filter(({ target }) => typeof target !== 'string' && /[+/]xml$/.test(target.contentType));
    for (const rel of pkg.getPartRelationships(from)) {
      const kind = rel.type.slice(rel.type.lastIndexOf('/') + 1);
      const isThere = rel.targetMode === 'External' || pkg.resolveRelatedPart(from, rel);
      if (isThere && !READ.has(kind) && !kept.some(({ id }) => id === rel.id)) others.push(kind);
    }
    return kept;
  };
  const workbook = xmlOf(WORKBOOK_PART);
  if (!workbook) return undefined;
  const rels = pkg.getPartRelationships(WORKBOOK_PART);
  const themeRel = rels.find(({ type }) => isOoxmlRel(type, 'theme'));
  const theme = themeRel && pkg.resolveRelatedPart(WORKBOOK_PART, themeRel)?.data;
  const styles = xmlOf('xl/styles.xml');
  const core = xmlOf('docProps/core.xml');
  const ofPackage = carried('', CARRIED);
  const ofWorkbook = carried(WORKBOOK_PART, DATA);
  return {
    workbook,
    sheets: parseWorkbook(workbook).sheets.map(({ name, sheetId }) => ({
      name,
      id: Number(sheetId),
    })),
    ...(styles
      ? { styles: { xml: styles, read: parseXlsxStyles(styles, buildThemePalette(pkg, rels)) } }
      : {}),
    ...(theme ? { theme } : {}),
    ...(core ? { core: { xml: core, read: infoFromCore(parseCoreProperties(core)) } } : {}),
    properties: ofPackage.filter(({ type }) => PROPERTIES.test(type)),
    data: [...ofPackage.filter(({ type }) => DATA.test(type)), ...ofWorkbook],
    others,
  };
}

/**
 * Whether the cells of a workbook hold what they did in its file. Data nobody here can
 * read may repeat them, and is not to bring back what has been taken out of them.
 *
 * @param doc  The workbook.
 * @param xlsx The file it was read from.
 * @returns Whether every sheet is there, by its name, with the same cells.
 */
export function hasSameCells(doc: SheetDoc, xlsx: Uint8Array): boolean {
  const said = ({ sheets, sharedStrings, sharedStringRuns }: SheetDoc): unknown => [
    sheets.map(({ name, grid }) => [name, grid.cells]),
    sharedStrings,
    sharedStringRuns,
  ];
  return sameTree(said(readXlsxToSheetDoc(xlsx)), said(doc));
}
