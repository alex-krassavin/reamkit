// What the parts of an .xlsx hold beside the tree, for a workbook that is written from
// the tree: taken from the package it was read from, when it is written.

import type { DocumentInfo } from '@/core/document-model';
import type { SheetDoc } from '@/core/ir/sheet';
import type { StoredPart, StoredRelationship } from '@/core/opc';
import type { XlsxStyles } from '@/core/spreadsheet-model';
import type { ThemePalette } from '@/excel/styles-parser';

import { OpcPackage, PartKeeper, isOoxmlRel, parseCoreProperties } from '@/core/opc';
import { parseXlsxStyles } from '@/excel/styles-parser';
import { parseWorkbook } from '@/excel/workbook-parser';
import { buildThemePalette, infoFromCore } from '@/excel/xlsx-reader';
import { isOfOffice2007 } from '@/core/drawingml/chart-parser';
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

/**
 * What a sheet leads to that is kept with it: how a printer is set up, in its driver's own
 * way (§18.3.1.63), the picture behind it (§18.3.1.67) and its tables (§18.5).
 */
const OF_A_SHEET: ReadonlyMap<string, RegExp> = new Map([
  ['printerSettings', /\.printerSettings$/],
  ['image', /^image\//],
  ['table', /\.table\+xml$/],
]);

/** What a sheet leads to that the tree has, or whose loss is told of where it stands. */
const READ_OF_A_SHEET = new Set([
  ...['drawing', 'vmlDrawing', 'comments', 'threadedComment', 'hyperlink'],
  ...['control', 'ctrlProp', 'activeXControl', 'oleObject', 'package'],
]);

const CT_CHART = 'application/vnd.openxmlformats-officedocument.drawingml.chart+xml';
/** The look Excel offers for a chart ([MS-ODRAWXML] §2.24.3), and the theme it was made in (§20.1.6.12). */
const OF_A_CHART = /\/(?:chartStyle|chartColorStyle|themeOverride)$/;

/** A sheet of the file a workbook was read from. */
export interface StoredSheet {
  readonly name: string;
  /** §18.2.19 `sheetId`. */
  readonly id: number;
  /** Its part; undefined for one that is not there or cannot be handed on unread. */
  readonly part?: Uint8Array;
  /** Its printer's settings, the picture behind it and its tables. */
  readonly leads: ReadonlyArray<StoredRelationship>;
}

/** What an .xlsx holds of what is about the workbook, and what the tree had of it. */
export interface WorkbookSource {
  /** `xl/workbook.xml`. */
  readonly workbook: Uint8Array;
  /** §18.2.19 — its sheets, in their order. */
  readonly sheets: ReadonlyArray<StoredSheet>;
  /** `xl/styles.xml`, and what is read of it. */
  readonly styles?: { readonly xml: Uint8Array; readonly read: XlsxStyles };
  /** `xl/theme/theme1.xml`, by which the colours of the styles go. */
  readonly theme?: Uint8Array;
  /** …and the colours read of it. */
  readonly palette: ThemePalette;
  /** `docProps/core.xml`, and what is read of it. */
  readonly core?: { readonly xml: Uint8Array; readonly read: DocumentInfo | undefined };
  /** What else the workbook says of itself: its company, its own properties, its label. */
  readonly properties: ReadonlyArray<StoredRelationship>;
  /** The data it carries for others: a document library's columns, a form. */
  readonly data: ReadonlyArray<StoredRelationship>;
  /** Whether Office 2007 wrote it, whose charts mean another thing by what they leave out. */
  readonly isOf2007: boolean;
  /** Its charts by their places, those that lead to nothing but their look and their theme. */
  readonly charts: ReadonlyMap<string, StoredPart>;
  /** What kinds of part it and its sheets lead to that neither this nor the tree has (`connections`). */
  readonly others: ReadonlyArray<string>;
}

const kindOf = (type: string): string => type.slice(type.lastIndexOf('/') + 1);

/**
 * Take from an .xlsx its workbook's own part, those of its sheets, its styles, its
 * properties and the data it carries.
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
      const kind = kindOf(rel.type);
      const isThere = rel.targetMode === 'External' || pkg.resolveRelatedPart(from, rel);
      if (isThere && !READ.has(kind) && !kept.some(({ id }) => id === rel.id)) others.push(kind);
    }
    return kept;
  };
  const ofSheet = (from: string): Array<StoredRelationship> => {
    const kept = keeper
      .relationshipsOf(from, ({ type, targetMode }) => {
        return targetMode !== 'External' && OF_A_SHEET.has(kindOf(type));
      })
      .filter(({ type, target }) => {
        return typeof target !== 'string' && OF_A_SHEET.get(kindOf(type))!.test(target.contentType);
      });
    for (const { type } of pkg.getPartRelationships(from)) {
      const kind = kindOf(type);
      if (!READ_OF_A_SHEET.has(kind) && !OF_A_SHEET.has(kind)) others.push(kind);
    }
    return kept;
  };
  const workbook = xmlOf(WORKBOOK_PART);
  if (!workbook) return undefined;
  const rels = pkg.getPartRelationships(WORKBOOK_PART);
  const themeRel = rels.find(({ type }) => isOoxmlRel(type, 'theme'));
  const theme = themeRel && pkg.resolveRelatedPart(WORKBOOK_PART, themeRel)?.data;
  const palette = buildThemePalette(pkg, rels);
  const styles = xmlOf('xl/styles.xml');
  const core = xmlOf('docProps/core.xml');
  const ofPackage = carried('', CARRIED);
  const ofWorkbook = carried(WORKBOOK_PART, DATA);
  const { sheets, office2007 } = parseWorkbook(workbook);
  return {
    workbook,
    sheets: sheets.map(({ name, sheetId, relationshipId }) => {
      const lead = rels.find(({ id }) => id === relationshipId);
      const path = lead && pkg.resolveRelatedPart(WORKBOOK_PART, lead)?.path;
      const part = path === undefined ? undefined : xmlOf(path);
      const leads = path === undefined ? [] : ofSheet(path);
      return { name, id: Number(sheetId), ...(part ? { part } : {}), leads };
    }),
    ...(styles ? { styles: { xml: styles, read: parseXlsxStyles(styles, palette) } } : {}),
    ...(theme ? { theme } : {}),
    palette,
    ...(core ? { core: { xml: core, read: infoFromCore(parseCoreProperties(core)) } } : {}),
    properties: ofPackage.filter(({ type }) => PROPERTIES.test(type)),
    data: [...ofPackage.filter(({ type }) => DATA.test(type)), ...ofWorkbook],
    isOf2007: office2007 || isOfOffice2007(pkg),
    charts: chartsOf(pkg),
    others,
  };
}

function chartsOf(pkg: OpcPackage): ReadonlyMap<string, StoredPart> {
  const keeper = new PartKeeper(pkg, ({ type, targetMode }) => {
    return targetMode !== 'External' && OF_A_CHART.test(type);
  });
  const isWhole = ({ path, relationships }: StoredPart): boolean =>
    relationships.length === pkg.getPartRelationships(path).length &&
    relationships.every(({ target }) => typeof target !== 'string' && isWhole(target));
  return new Map(
    pkg.listParts().flatMap((path): Array<[string, StoredPart]> => {
      if (pkg.contentTypeOf(path) !== CT_CHART) return [];
      const part = keeper.keep(path, pkg.requirePart(path));
      return part && isWhole(part) ? [[path, part]] : [];
    }),
  );
}

/**
 * Whether the cells of a workbook hold what they did in its file. Data nobody here can
 * read may repeat them, and is not to bring back what has been taken out of them.
 *
 * @param doc  The workbook.
 * @param file It as its file is read.
 * @returns Whether every sheet is there, by its name, with the same cells.
 */
export function hasSameCells(doc: SheetDoc, file: SheetDoc): boolean {
  const said = ({ sheets, sharedStrings, sharedStringRuns }: SheetDoc): unknown => [
    sheets.map(({ name, grid }) => [name, grid.cells]),
    sharedStrings,
    sharedStringRuns,
  ];
  return sameTree(said(file), said(doc));
}
