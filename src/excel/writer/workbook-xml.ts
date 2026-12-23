// ECMA-376 Part 1 §18.2 — `xl/workbook.xml` of a written workbook: its sheets, its
// names and how it opens. What the file it was read from says beside those goes back
// as it was, but for what tells of the file and not of the workbook (where it was
// saved, how its last save went) and what would start something as it opens.

import type { SheetDoc } from '@/core/ir/sheet';
import type { WorkbookSource } from '@/excel/workbook-source';

import { openElement } from '@/core/opc';
import { calcPrXml, externalReferencesXml } from '@/excel/writer/formulas-xml';
import {
  StoredElements,
  extensionOf,
  extensionsXml,
  knownElement,
  vocabulary,
  withAttributes,
} from '@/excel/writer/stored-elements';
import { hasUnkeptBase } from '@/excel/writer/properties';
import { workbookProtectionXml } from '@/excel/writer/protection-xml';
import { MAIN_NS, R_NS, XML_DECL, escapeAttr, escapeText } from '@/excel/writer/xml';

/** §18.2.19 — the highest number a sheet can have. */
const MAX_SHEET_ID = 65534;

/**
 * §18.2 — the elements that go back as they were, with their attributes. Left out are
 * those that fetch data (`refreshAllConnections`, `allowRefreshQuery`) and Strict's
 * `dateCompatibility`.
 */
const WORDS = vocabulary({
  // Which Excel saved it last says what colour a chart's automatic lines have.
  fileVersion: 'appName lastEdited lowestEdited rupBuild',
  fileSharing:
    'readOnlyRecommended userName reservationPassword algorithmName hashValue saltValue spinCount',
  workbookPr:
    'date1904 showObjects showBorderUnselectedTables filterPrivacy promptedSolutions ' +
    'showInkAnnotation backupFile saveExternalLinkValues updateLinks codeName hidePivotFieldList ' +
    'showPivotChartFilter publishItems checkCompatibility autoCompressPictures defaultThemeVersion',
  bookViews: '',
  workbookView:
    'visibility minimized showHorizontalScroll showVerticalScroll showSheetTabs xWindow yWindow ' +
    'windowWidth windowHeight tabRatio firstSheet activeTab autoFilterDateGrouping',
  oleSize: 'ref',
  webPublishing:
    'css thicket longFileNames vml allowPng targetScreenSize dpi codePage characterSet',
});

/** A workbook's relationships, by their ids. */
export interface WorkbookLinks {
  /** To its sheets, in their order. */
  readonly sheets: ReadonlyArray<string>;
  /** To the workbooks its formulas read. */
  readonly externalBooks: ReadonlyArray<string>;
}

/**
 * Write the workbook's part.
 *
 * @param doc          The workbook.
 * @param source       The one it was read from.
 * @param links        What it leads to.
 * @param themeVersion §18.2.28 — which of Office's themes its own began with, where it has one.
 * @returns The part's XML.
 */
export function workbookXml(
  doc: SheetDoc,
  source: WorkbookSource | undefined,
  links: WorkbookLinks,
  themeVersion: number | undefined,
): string {
  const stored = new StoredElements(source?.workbook);
  const kept = (name: string): string => knownElement(stored.element(name), WORDS) ?? '';
  return (
    XML_DECL +
    `<workbook xmlns="${MAIN_NS}" xmlns:r="${R_NS}"${stored.namespaces}>` +
    kept('fileVersion') +
    kept('fileSharing') +
    propertiesXml(kept('workbookPr'), doc.date1904, themeVersion) +
    workbookProtectionXml(doc.protection) +
    viewsXml(doc, source, kept('bookViews')) +
    `<sheets>${sheetsXml(doc, source, links.sheets)}</sheets>` +
    externalReferencesXml(links.externalBooks) +
    namesXml(doc) +
    calcPrXml(doc.calculation) +
    kept('oleSize') +
    kept('webPublishing') +
    extensionsXml(stored.element('extLst'), EXTENSIONS) +
    '</workbook>'
  );
}

// §18.2.28
function propertiesXml(
  stored: string,
  date1904: boolean,
  themeVersion: number | undefined,
): string {
  // What it links to is fetched when the reader of the workbook says so, not as it opens.
  const isUnasked = /\supdateLinks\s{0,9}=\s{0,9}["']always["']/.test(stored);
  const xml = withAttributes(stored || '<workbookPr/>', {
    date1904: date1904 ? 1 : undefined,
    defaultThemeVersion: themeVersion,
    ...(isUnasked ? { updateLinks: undefined } : {}),
  });
  return xml.includes('=') ? xml : '';
}

function sheetsXml(
  { sheets }: SheetDoc,
  source: WorkbookSource | undefined,
  ids: ReadonlyArray<string>,
): string {
  // A view of the workbook names its sheet by the number, which it keeps.
  const numbers = new Map(source?.sheets.map(({ name, id }) => [name, id]));
  const taken = new Set<number>();
  const free = (stated: number | undefined, place: number): number => {
    let id = stated ?? place;
    if (!Number.isInteger(id) || id < 1 || id > MAX_SHEET_ID || taken.has(id)) id = place;
    while (taken.has(id)) id++;
    taken.add(id);
    return id;
  };
  return sheets
    .map(({ name, hidden, veryHidden }, i) => {
      const state = veryHidden ? 'veryHidden' : hidden ? 'hidden' : undefined;
      return (
        `<sheet name="${escapeAttr(name)}" sheetId="${free(numbers.get(name), i + 1)}"` +
        `${state ? ` state="${state}"` : ''} r:id="${ids[i]}"/>`
      );
    })
    .join('');
}

/**
 * §18.2.30 `activeTab` — the sheet a workbook opens on: the one that was in front, or the
 * first that is shown where that one is not among them. Excel opens a workbook on
 * whatever sheet it is told, on a hidden one too.
 *
 * @param doc The workbook.
 * @returns Its place among the sheets.
 */
export function frontSheet({ sheets, activeSheet = 0 }: SheetDoc): number {
  const shown = (i: number): boolean => sheets[i] !== undefined && sheets[i].hidden !== true;
  if (shown(activeSheet)) return activeSheet;
  return Math.max(
    0,
    sheets.findIndex((_, i) => shown(i)),
  );
}

/**
 * How many windows a written workbook has.
 *
 * @param source The one it was read from.
 * @returns As many as that one had, or one.
 */
export function windowsOf(source: WorkbookSource | undefined): number {
  const views = openElement(new StoredElements(source?.workbook).element('bookViews'));
  return Math.max(1, views?.children.length ?? 0);
}

// §18.2.1 — the workbook's windows, on the sheet in front.
function viewsXml(doc: SheetDoc, source: WorkbookSource | undefined, stored: string): string {
  const { sheets } = doc;
  const same =
    source?.sheets.length === sheets.length &&
    source.sheets.every(({ name }, i) => name === sheets[i]!.name);
  const front = frontSheet(doc);
  const views = openElement(stored);
  if (!views) {
    return front > 0 ? `<bookViews><workbookView activeTab="${front}"/></bookViews>` : '';
  }
  const windows = views.children.map(({ name, xml }, i) =>
    name !== 'workbookView' || (same && i > 0)
      ? xml
      : withAttributes(xml, {
          activeTab: front > 0 ? front : undefined,
          ...(same ? {} : { firstSheet: undefined }),
        }),
  );
  return views.start + windows.join('') + views.end;
}

function namesXml({ definedNames }: SheetDoc): string {
  if (definedNames.length === 0) return '';
  const names = definedNames.map(
    ({ name, comment, localSheetId, hidden, value }) =>
      `<definedName name="${escapeAttr(name)}"` +
      (comment ? ` comment="${escapeAttr(comment)}"` : '') +
      (localSheetId !== undefined ? ` localSheetId="${localSheetId}"` : '') +
      `${hidden ? ' hidden="1"' : ''}>${escapeText(value)}</definedName>`,
  );
  return `<definedNames>${names.join('')}</definedNames>`;
}

/** The extensions that go back, all of them settings: none names another part. */
const EXTENSIONS = new Set([
  '{79F54976-1DA5-4618-B147-4CDE4B953A38}', // x14:workbookPr
  '{140A7094-0E35-4892-8432-C4D2E57EDEB5}', // x15:workbookPr — whether a chart's points follow their cells
  '{B58B0392-4F1F-4190-BB64-5DF3571DCE5F}', // xcalcf:calcFeatures — what the formulas use
  '{D14903EA-33C4-47F7-8F05-3474C54BE107}', // xlwcv:version — by which of Excel's rules they are worked out
  '{7626C862-2A13-11E5-B345-FEFF819CDC9F}', // loext:extCalcPr — how a text is read as a reference
]);

/** The other elements that are written, from the tree. */
const FROM_TREE = new Set([
  'workbookProtection',
  'sheets',
  'externalReferences',
  'definedNames',
  'calcPr',
  'extLst',
]);

/** What tells of the file and not of the workbook: where it was saved, when, by what. */
const OF_THE_FILE = new Set([
  'AlternateContent', // x15ac:absPath, the folder it was in
  'revisionPtr',
  'fileRecoveryPr',
  '{7523E5D3-25F3-A5E0-1632-64F254C22452}', // mx:ArchID — which Excel for Mac saved it
  'http://schemas.microsoft.com/office/mac/excel/2008/main',
]);

/** What the rest is, by its element, its extension or the kind of its part. */
const NAMES: Readonly<Record<string, string>> = {
  functionGroups: 'groups of functions',
  customWorkbookViews: 'views saved by name',
  namedSheetView: 'views saved by name',
  pivotCaches: 'pivot tables',
  pivotCacheDefinition: 'pivot tables',
  pivotTable: 'pivot tables',
  '{BBE1A952-AA13-448e-AADC-164F8A28A991}': 'slicers',
  '{46BE6895-7355-4a93-B00E-2C351335B9C9}': 'slicers',
  slicerCache: 'slicers',
  slicer: 'slicers',
  '{D0CA8CA8-9F24-4464-BF8E-62219DCF47F9}': 'timelines',
  timelineCache: 'timelines',
  timeline: 'timelines',
  smartTagPr: 'smart tags',
  smartTagTypes: 'smart tags',
  webPublishObjects: 'web pages it publishes',
  '{FCE2AD5D-F65C-4FA6-A056-5C36A1767C68}': 'a data model',
  powerPivotData: 'a data model',
  connections: 'connections to data',
  queryTable: 'connections to data',
  customXml: 'data of other programs',
  GoogleSheetsCustomDataVersion1: 'settings of Google Sheets',
  workbookmetadata: 'settings of Google Sheets',
  xmlMaps: 'maps to XML',
  tableSingleCells: 'maps to XML',
  customProperty: 'properties its sheets have for other programs',
  revisionHeaders: 'the history of its changes',
  usernames: 'the history of its changes',
  rdRichValue: 'linked data types',
  rdRichValueStructure: 'linked data types',
  rdRichValueTypes: 'linked data types',
};

/** §18.2.29 `lockRevision` — it holds for a history that is not written. */
const HISTORY_LOCK = 'a lock on the history of its changes';

/**
 * What a workbook had that is neither read nor written.
 *
 * @param source The workbook as it was in its file.
 * @returns Its names, in words where there are any, each once.
 */
export function leftOfWorkbook({
  workbook,
  properties,
  others,
}: WorkbookSource): ReadonlyArray<string> {
  const stored = new StoredElements(workbook);
  const extensions = openElement(stored.element('extLst'))?.children ?? [];
  const left = [
    ...stored.names.filter((name) => !WORDS.has(name) && !FROM_TREE.has(name)),
    // Excel leaves the element of an extension behind when what was in it is gone.
    ...extensions
      .filter(({ xml }) => openElement(xml)?.children.length)
      .map(({ xml }) => extensionOf(xml))
      .filter((uri) => !EXTENSIONS.has(uri)),
    ...others,
    ...(/\slockRevision\s{0,9}=\s{0,9}["'](?:1|true|on)["']/.test(
      stored.element('workbookProtection'),
    )
      ? [HISTORY_LOCK]
      : []),
    ...(properties.some(hasUnkeptBase) ? ['a base its links count from'] : []),
  ];
  return [...new Set(left.filter((name) => !OF_THE_FILE.has(name)).map((n) => NAMES[n] ?? n))];
}
