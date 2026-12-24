// ECMA-376 Part 1 §18.3.1 — what a written sheet says beside its cells: how a window
// shows it, its tab, its groups, its columns and the page it prints on. The tree has
// what a page needs of these. The rest goes back as the file had it, piece by piece:
// where the tree still says what the file did the element does, and where it does not
// the tree's own words stand in it.

import type { SheetDoc } from '@/core/ir/sheet';
import type { StoredPart } from '@/core/opc';
import type {
  ColumnOutline,
  HeaderFooter,
  ParsedWorksheet,
  RowOutline,
  XlsxPageMargins,
  XlsxPrintOptions,
} from '@/core/spreadsheet-model';
import type { WorkbookSource } from '@/excel/workbook-source';
import type { Vocabulary } from '@/excel/writer/stored-elements';
import type { OwnTable } from '@/excel/writer/tables-xml';

import { openElement } from '@/core/opc';
import { sameTree } from '@/core/same-tree';
import { parsePrinterSettings } from '@/excel/printer-settings';
import { workbookColorsOf } from '@/excel/styles-parser';
import { parseWorksheet } from '@/excel/worksheet-parser';
import {
  StoredElements,
  extensionOf,
  knownElement,
  vocabulary,
  withAttributes,
} from '@/excel/writer/stored-elements';
import { ownTables } from '@/excel/writer/tables-xml';
import { cellRef, escapeText } from '@/excel/writer/xml';

/** §18.3.1.99 — the elements of a sheet of cells that go back, with their attributes. */
const WORDS = vocabulary({
  sheetPr:
    'syncHorizontal syncVertical syncRef transitionEvaluation transitionEntry published codeName ' +
    'filterMode enableFormatConditionsCalculation',
  tabColor: 'auto indexed rgb theme tint',
  outlinePr: 'applyStyles summaryBelow summaryRight showOutlineSymbols',
  pageSetUpPr: 'autoPageBreaks fitToPage',
  sheetView:
    'windowProtection showFormulas showGridLines showRowColHeaders showZeros rightToLeft ' +
    'tabSelected showRuler showOutlineSymbols defaultGridColor showWhiteSpace view topLeftCell ' +
    'colorId zoomScale zoomScaleNormal zoomScaleSheetLayoutView zoomScalePageLayoutView ' +
    'workbookViewId',
  pane: 'xSplit ySplit topLeftCell activePane state',
  selection: 'pane activeCell activeCellId sqref',
  sheetFormatPr:
    'baseColWidth defaultColWidth defaultRowHeight customHeight zeroHeight thickTop thickBottom ' +
    'outlineLevelRow outlineLevelCol',
  cols: '',
  col: 'min max width style hidden bestFit customWidth phonetic outlineLevel collapsed',
  sheetCalcPr: 'fullCalcOnLoad',
  phoneticPr: 'fontId type alignment',
  printOptions: 'horizontalCentered verticalCentered headings gridLines gridLinesSet',
  pageSetup:
    'paperSize paperHeight paperWidth scale firstPageNumber fitToWidth fitToHeight pageOrder ' +
    'orientation usePrinterDefaults blackAndWhite draft cellComments useFirstPageNumber errors ' +
    'horizontalDpi verticalDpi copies',
  headerFooter: 'differentOddEven differentFirst scaleWithDoc alignWithMargins',
  rowBreaks: 'count manualBreakCount',
  colBreaks: 'count manualBreakCount',
  brk: 'id min max man pt',
});

/** §18.3.1.12 — those of a sheet that is a chart, which says less of most. */
const CHART_WORDS = vocabulary({
  sheetPr: 'published codeName',
  tabColor: 'auto indexed rgb theme tint',
  sheetView: 'tabSelected zoomScale workbookViewId zoomToFit',
  pageSetup:
    'paperSize paperHeight paperWidth firstPageNumber orientation usePrinterDefaults ' +
    'blackAndWhite draft useFirstPageNumber horizontalDpi verticalDpi copies',
  headerFooter: 'differentOddEven differentFirst scaleWithDoc alignWithMargins',
});

/** The extensions that go back: how Excel for the Mac shows the sheet (`mx:PLV`). */
const EXTENSIONS = new Set([
  '{64002731-A6B0-56B0-2670-7721B7C09600}',
  'http://schemas.microsoft.com/office/mac/excel/2008/main',
]);

/** The elements that are written elsewhere, and those whose loss is told where it stands. */
const FROM_TREE = new Set([
  ...['dimension', 'sheetViews', 'sheetData', 'sheetProtection', 'protectedRanges', 'mergeCells'],
  ...['conditionalFormatting', 'dataValidations', 'hyperlinks', 'pageMargins', 'picture'],
  ...['drawing', 'legacyDrawing', 'tableParts', 'extLst'],
  ...['scenarios', 'autoFilter', 'sortState', 'dataConsolidate', 'cellWatches', 'ignoredErrors'],
  ...['oleObjects', 'controls', 'AlternateContent'],
]);

/** The extensions that are written from the tree. */
const EXTENSIONS_FROM_TREE = new Set([
  '{78C0D931-6437-407d-A8EE-F0AAD7539E65}', // x14:conditionalFormattings
  '{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}', // x14:dataValidations
  '{05C60535-1F16-4fd2-B633-F4F36F0B64E0}', // x14:sparklineGroups
]);

const ODD_PAGES = new Set(['oddHeader', 'oddFooter']);
const OTHER_PAGES = new Set(['evenHeader', 'evenFooter', 'firstHeader', 'firstFooter']);

/** A sheet as its file had it: nothing at all for one that comes from no `.xlsx`. */
export interface OwnSheet {
  /** What it was called there; undefined where there was none. */
  readonly name?: string;
  /** What of it can go back into the sheet that is written. */
  readonly words: Vocabulary;
  readonly stored: StoredElements;
  /** What is read of it but for its rows; undefined where there is nothing to read. */
  readonly read?: ParsedWorksheet;
  /** Its printer's settings. */
  readonly printer?: StoredPart;
  /** §18.3.1.67 — the picture behind it. */
  readonly background?: StoredPart;
  readonly tables: ReadonlyArray<OwnTable>;
  /** What it had and cannot be found or read, in words. */
  readonly left?: string;
}

/**
 * Find the sheet of the file a sheet of the tree was: the one of its name, or the one in
 * its place where neither has a namesake and there are as many as there were.
 *
 * @param source The workbook as it was in its file.
 * @param sheets The sheets of the tree.
 * @param place  Which of them.
 * @param isChart Whether it is written as a chart sheet.
 * @returns What there is of it.
 */
export function ownSheet(
  source: WorkbookSource | undefined,
  sheets: SheetDoc['sheets'],
  place: number,
  isChart: boolean,
): OwnSheet {
  const { name } = sheets[place]!;
  const was = source?.sheets ?? [];
  const there = was[place];
  const isRenamed =
    was.length === sheets.length && !sheets.some((sheet) => sheet.name === there?.name);
  const found = was.find((sheet) => sheet.name === name) ?? (isRenamed ? there : undefined);
  const stored = new StoredElements(found?.part);
  const xml = stored.without(new Set(['sheetData']));
  const isLost = found
    ? xml === undefined
    : was.some((one) => !sheets.some((sheet) => sheet.name === one.name));
  const led = (kind: string, id: string | undefined): StoredPart | undefined => {
    const lead = found?.leads.find((rel) => rel.id === id && rel.type.endsWith(`/${kind}`));
    return typeof lead?.target === 'string' ? undefined : lead?.target;
  };
  const printer = led('printerSettings', relIdOf(stored.element('pageSetup')));
  const background = led('image', relIdOf(stored.element('picture')));
  return {
    words: isChart ? CHART_WORDS : WORDS,
    ...(found ? { name: found.name } : {}),
    stored,
    tables: ownTables(
      (found?.leads ?? []).flatMap(({ type, target }) =>
        type.endsWith('/table') && typeof target !== 'string' ? [target] : [],
      ),
    ),
    ...(xml === undefined
      ? {}
      : {
          read: parseWorksheet(
            new TextEncoder().encode(xml),
            workbookColorsOf(source!.palette, source!.styles?.read),
          ),
        }),
    ...(printer ? { printer } : {}),
    ...(background ? { background } : {}),
    ...(isLost
      ? { left: `settings of a sheet that ${found ? 'cannot be read again' : 'had another name'}` }
      : {}),
  };
}

const relIdOf = (xml: string): string | undefined =>
  /\s[\w.-]+:id\s{0,9}=\s{0,9}["']([^"']*)/.exec(xml)?.[1];

const kept = ({ stored, words }: OwnSheet, name: string): string =>
  knownElement(stored.element(name), words) ?? '';

/** Whether the tree has these of a sheet as its file does. */
const isSame = (
  { read }: OwnSheet,
  grid: ParsedWorksheet,
  ...fields: ReadonlyArray<keyof ParsedWorksheet>
): boolean => read !== undefined && fields.every((field) => sameTree(read[field], grid[field]));

const flag = (value: boolean | undefined, usual = false): number | undefined =>
  (value ?? usual) === usual ? undefined : value ? 1 : 0;

/**
 * §18.3.1.82 `<sheetPr>` — the sheet's tab, its groups and whether its page is fitted.
 *
 * @param grid       The sheet.
 * @param own        What its file had.
 * @param isFiltered Whether a filter over it hides some of its rows.
 * @returns The element; nothing where it would say nothing.
 */
export function propertiesXml(grid: ParsedWorksheet, own: OwnSheet, isFiltered = false): string {
  const stored = openElement(kept(own, 'sheetPr'));
  const childOf = (name: string): string =>
    stored?.children.find((child) => child.name === name)?.xml ?? '';
  const stating = (xml: string): string => (xml.includes('=') ? xml : '');
  const tab =
    (isSame(own, grid, 'tabColor') ? childOf('tabColor') : '') ||
    (grid.tabColor ? `<tabColor rgb="FF${grid.tabColor}"/>` : '');
  const children =
    tab +
    stating(
      withAttributes(childOf('outlinePr') || '<outlinePr/>', {
        summaryBelow: grid.summaryAbove ? 0 : undefined,
        summaryRight: grid.summaryLeft ? 0 : undefined,
      }),
    ) +
    stating(
      withAttributes(childOf('pageSetUpPr') || '<pageSetUpPr/>', {
        fitToPage: grid.fitToPage ? 1 : undefined,
      }),
    );
  const start = withAttributes(stored?.start ?? '<sheetPr>', {
    filterMode: isFiltered ? 1 : undefined,
  });
  return children || start.includes('=') ? start + children + (stored?.end ?? '</sheetPr>') : '';
}

/**
 * §18.3.1.88 `<sheetViews>` — how the windows of the workbook show the sheet. One sheet
 * is in front: a file that has several selected would write what is typed into all.
 *
 * @param grid    The sheet.
 * @param own     What its file had.
 * @param isFront Whether it is the one in front.
 * @param windows How many windows the workbook has.
 * @returns The element; nothing for a sheet that is shown as any is.
 */
export function viewsXml(
  grid: ParsedWorksheet,
  own: OwnSheet,
  isFront: boolean,
  windows: number,
): string {
  const stored = openElement(own.stored.element('sheetViews'))?.children ?? [];
  const isFrozenAsWas = isSame(own, grid, 'pane');
  const views = stored.flatMap(({ xml }, i) => {
    const view = openElement(xml);
    const start = view && knownElement(view.start, own.words);
    if (start === undefined) return [];
    if (Number(/\sworkbookViewId=["'](\d+)/.exec(start)?.[1] ?? 0) >= windows) return [];
    const panes =
      i === 0 && !isFrozenAsWas
        ? paneXml(grid)
        : view!.children
            .filter(({ name }) => name === 'pane' || name === 'selection')
            .map((child) => knownElement(child.xml, own.words) ?? '')
            .join('');
    return [
      withAttributes(start, {
        tabSelected: isFront ? 1 : undefined,
        ...(i === 0 ? shown(grid, own) : {}),
        ...(start.includes('workbookViewId') ? {} : { workbookViewId: 0 }),
      }) +
        panes +
        view!.end,
    ];
  });
  if (views.length > 0) return `<sheetViews>${views.join('')}</sheetViews>`;
  const view = withAttributes('<sheetView>', shown(grid, own));
  const pane = paneXml(grid);
  return view.includes('=') || pane
    ? `<sheetViews>${withAttributes(view, { workbookViewId: 0 })}${pane}</sheetView></sheetViews>`
    : '';
}

// What the tree says of the sheet's first window.
function shown(grid: ParsedWorksheet, own: OwnSheet): Readonly<Record<string, number | undefined>> {
  return {
    showGridLines: flag(grid.showGridLines, true),
    showZeros: flag(grid.showZeros, true),
    rightToLeft: flag(grid.rightToLeft),
    ...(isSame(own, grid, 'zoomPercent') ? {} : { zoomScale: grid.zoomPercent }),
  };
}

// §18.3.1.66 — a frozen pane. Where it is scrolled to and which part the cursor is in
// are not in the tree; Excel needs both.
function paneXml({ pane }: ParsedWorksheet): string {
  const { frozenRows = 0, frozenCols = 0 } = pane ?? {};
  if (frozenRows <= 0 && frozenCols <= 0) return '';
  const activePane =
    frozenRows > 0 && frozenCols > 0 ? 'bottomRight' : frozenRows > 0 ? 'bottomLeft' : 'topRight';
  return (
    '<pane' +
    (frozenCols > 0 ? ` xSplit="${frozenCols}"` : '') +
    (frozenRows > 0 ? ` ySplit="${frozenRows}"` : '') +
    ` topLeftCell="${cellRef(frozenRows, frozenCols)}" activePane="${activePane}" state="frozen"/>`
  );
}

const deepest = (outlines: ReadonlyArray<RowOutline | ColumnOutline> = []): number | undefined =>
  outlines.reduce((most, { level }) => Math.max(most, level), 0) || undefined;

/**
 * §18.3.1.81 `<sheetFormatPr>` — the width and height of every column and row that
 * states none, which are the cells the drawings over them are held by. The element has
 * to say a height: Excel's 15pt for Calibri 11, where none was read and no file left it out.
 *
 * @param grid The sheet.
 * @param own  What its file had.
 * @returns The element; nothing where it would say nothing.
 */
export function formatXml(grid: ParsedWorksheet, own: OwnSheet): string {
  const { baseColWidthChars, defaultColWidthChars, defaultRowHeightPt } = grid;
  const stored = kept(own, 'sheetFormatPr');
  const isSaid = [baseColWidthChars, defaultColWidthChars, defaultRowHeightPt].some(
    (size) => size !== undefined,
  );
  if (!stored && !isSaid) return '';
  return withAttributes(stored || '<sheetFormatPr/>', {
    baseColWidth: baseColWidthChars,
    defaultColWidth: defaultColWidthChars,
    ...(stored && defaultRowHeightPt === undefined
      ? {}
      : { defaultRowHeight: defaultRowHeightPt ?? 15 }),
    customHeight: flag(grid.defaultRowHeightCustom),
    outlineLevelRow: deepest(grid.rowOutlines),
    outlineLevelCol: deepest(grid.columnOutlines),
  });
}

/**
 * §18.3.1.13 `<col>` — the widths of the columns, the formats they hand to the cells the
 * sheet does not write, and the groups they are in. The model keeps the three apart,
 * each with spans of its own, and one element states all: it is cut wherever one ends.
 * What says no width has the sheet's usual one stated with it, since Excel prints a
 * `<col>` that says none as no column at all (our probe run1w).
 *
 * @param grid The sheet.
 * @param own  What its file had.
 * @returns The element; nothing for a sheet whose columns are as usual.
 */
export function columnsXml(grid: ParsedWorksheet, own: OwnSheet): string {
  if (isSame(own, grid, 'columns', 'columnStyles', 'columnOutlines')) {
    const stored = kept(own, 'cols');
    if (stored) return stored;
  }
  const styles = grid.columnStyles ?? [];
  const outlines = grid.columnOutlines ?? [];
  const spans = [...grid.columns, ...styles, ...outlines];
  if (spans.length === 0) return '';
  const usual = grid.defaultColWidthChars ?? (grid.baseColWidthChars ?? 8) + 1.140625;
  const starts = [...new Set(spans.flatMap((s) => [s.min, s.max + 1]))].sort((a, b) => a - b);
  const cols = starts.slice(0, -1).map((min, i) => {
    const max = starts[i + 1]! - 1;
    const over = <TSpan extends { readonly min: number; readonly max: number }>(
      list: ReadonlyArray<TSpan>,
    ): TSpan | undefined => list.find((s) => s.min <= min && max <= s.max);
    const width = over(grid.columns);
    const style = over(styles);
    const outline = over(outlines);
    if (!width && !style && !outline) return '';
    return (
      `<col min="${min}" max="${max}" width="${width?.widthChars ?? usual}"` +
      (width ? ' customWidth="1"' : '') +
      (style ? ` style="${style.styleIndex}"` : '') +
      (width?.hidden ? ' hidden="1"' : '') +
      outlineAttributes(outline) +
      '/>'
    );
  });
  return `<cols>${cols.join('')}</cols>`;
}

/**
 * §18.3.1.73, §18.3.1.13 — the groups a row or a column is in.
 *
 * @param outline What the tree says of it; may be missing.
 * @returns The attributes.
 */
export const outlineAttributes = (outline: Omit<RowOutline, 'row'> | undefined): string =>
  (outline?.level ? ` outlineLevel="${outline.level}"` : '') +
  (outline?.collapsed ? ' collapsed="1"' : '');

/**
 * §18.3.1.93 `<sheetCalcPr>` — whether the sheet is worked out anew as it opens.
 *
 * @param own What the sheet's file had.
 * @returns The element; nothing where there was none.
 */
export const calculationXml = (own: OwnSheet): string => kept(own, 'sheetCalcPr');

/**
 * §18.4.3 `<phoneticPr>` — how the readings of Japanese words are shown. It names a font
 * by its number.
 *
 * @param own        What the sheet's file had.
 * @param keepsFonts Whether the fonts of the workbook have the numbers they had.
 * @returns The element; nothing where there was none.
 */
export const phoneticXml = (own: OwnSheet, keepsFonts: boolean): string =>
  keepsFonts ? kept(own, 'phoneticPr') : '';

/**
 * The page the sheet prints on: §18.3.1.70 `<printOptions>`, its margins, its paper and
 * the bands above and below it.
 *
 * @param grid         The sheet.
 * @param own          What its file had.
 * @param printerRelId How the sheet leads to its printer's settings; undefined where they
 *                     do not go back.
 * @returns The elements in their order.
 */
export function pageXml(
  grid: ParsedWorksheet,
  own: OwnSheet,
  printerRelId: string | undefined,
): string {
  const isOfCells = own.words.has('printOptions');
  const options = isSame(own, grid, 'printOptions') ? kept(own, 'printOptions') : '';
  return (
    (isOfCells ? options || printOptionsXml(grid.printOptions) : '') +
    pageMarginsXml(grid.pageMargins) +
    pageSetupXml(grid, own, printerRelId) +
    headerFooterXml(grid, own) +
    (isOfCells ? breaksXml(grid, own, 'rowBreaks') + breaksXml(grid, own, 'colBreaks') : '')
  );
}

function printOptionsXml(options: XlsxPrintOptions | undefined): string {
  const xml = withAttributes('<printOptions/>', {
    headings: stated(options?.headings),
    gridLines: stated(options?.gridLines),
    horizontalCentered: stated(options?.horizontalCentered),
    verticalCentered: stated(options?.verticalCentered),
  });
  return xml.includes('=') ? xml : '';
}

const stated = (value: boolean | undefined): number | undefined =>
  value === undefined ? undefined : value ? 1 : 0;

function pageMarginsXml(m: XlsxPageMargins | undefined): string {
  if (!m) return '';
  return (
    `<pageMargins left="${m.leftInches}" right="${m.rightInches}"` +
    ` top="${m.topInches}" bottom="${m.bottomInches}"` +
    (m.headerInches !== undefined ? ` header="${m.headerInches}"` : '') +
    (m.footerInches !== undefined ? ` footer="${m.footerInches}"` : '') +
    '/>'
  );
}

// §18.3.1.63 — the tree's words, with the file's for what the tree has none for: how
// many copies, in black and white, the number of the first page.
function pageSetupXml(
  { pageSetup }: ParsedWorksheet,
  own: OwnSheet,
  printerRelId: string | undefined,
): string {
  const { paperSize, orientation, scale, fitToWidth, fitToHeight, cellComments } = pageSetup ?? {};
  const isOtherPaper = own.read?.pageSetup?.paperSize !== paperSize;
  const said = withAttributes(kept(own, 'pageSetup') || '<pageSetup/>', {
    paperSize,
    // A size of its own stands before the number of one.
    ...(isOtherPaper ? { paperHeight: undefined, paperWidth: undefined } : {}),
    orientation,
    scale,
    fitToWidth,
    fitToHeight,
    cellComments,
  });
  const setup = (knownElement(said, own.words) ?? '').replace(
    /\s[\w.-]+:id\s{0,9}=\s{0,9}(?:"[^"]*"|'[^']*')/,
    '',
  );
  const xml = printerRelId ? withAttributes(setup, { 'r:id': printerRelId }) : setup;
  return xml.includes('=') ? xml : '';
}

/**
 * Whether a sheet's paper is still the one its printer is set up for.
 *
 * @param grid The sheet.
 * @param own  What its file had.
 * @returns Whether the settings of the printer go back.
 */
export function keepsPrinter({ pageSetup }: ParsedWorksheet, own: OwnSheet): boolean {
  if (!own.printer) return false;
  const printer = parsePrinterSettings(own.printer.data);
  const was = own.read?.pageSetup;
  return (
    pageSetup?.paperSize === (was?.paperSize ?? printer.paperSize) &&
    pageSetup?.orientation === (was?.orientation ?? printer.orientation)
  );
}

// §18.3.1.46 — the bands above and below every page, in Excel's own codes. The tree has
// those of odd pages, which are all pages unless the element says otherwise.
function headerFooterXml(grid: ParsedWorksheet, own: OwnSheet): string {
  const stored = openElement(own.stored.element('headerFooter'));
  const start = stored && knownElement(stored.start, own.words);
  if (start !== undefined && isSame(own, grid, 'headerFooter')) {
    const bands = stored!.children.filter(
      ({ name, xml }) =>
        (ODD_PAGES.has(name) || OTHER_PAGES.has(name)) && openElement(xml)?.children.length === 0,
    );
    return start + bands.map(({ xml }) => xml).join('') + stored!.end;
  }
  return oddBandsXml(grid.headerFooter);
}

function oddBandsXml(bands: HeaderFooter | undefined): string {
  if (!bands) return '';
  const band = (tag: string, text: string | undefined): string =>
    text ? `<${tag}>${escapeText(text)}</${tag}>` : '';
  return `<headerFooter>${band('oddHeader', bands.oddHeader)}${band('oddFooter', bands.oddFooter)}</headerFooter>`;
}

function breaksXml(grid: ParsedWorksheet, own: OwnSheet, name: 'rowBreaks' | 'colBreaks'): string {
  const stored = isSame(own, grid, name) ? kept(own, name) : '';
  const breaks = grid[name] ?? [];
  if (stored || breaks.length === 0) return stored;
  const brks = breaks.map((id) => `<brk id="${id}" man="1"/>`).join('');
  return `<${name} count="${breaks.length}" manualBreakCount="${breaks.length}">${brks}</${name}>`;
}

/**
 * §18.2.10 — the extensions of a sheet that go back.
 *
 * @param own What the sheet's file had.
 * @returns Their elements.
 */
export const sheetExtensionsXml = (own: OwnSheet): string =>
  extensionsOf(own)
    .filter((xml) => EXTENSIONS.has(extensionOf(xml)))
    .join('');

const extensionsOf = ({ stored }: OwnSheet): ReadonlyArray<string> =>
  openElement(stored.element('extLst'))?.children.map(({ xml }) => xml) ?? [];

/** What the rest is, by its element or its extension. */
const NAMES: Readonly<Record<string, string>> = {
  customSheetViews: 'views saved by name',
  customProperties: 'properties its sheets have for other programs',
  smartTags: 'smart tags',
  webPublishItems: 'web pages it publishes',
  legacyDrawingHF: 'pictures in headers and footers',
  drawingHF: 'pictures in headers and footers',
  '{A8765BA9-456A-4dab-B4F3-ACF838C121DE}': 'slicers',
  '{3A4CF648-6AED-40f4-86FF-DC5316D8AED3}': 'slicers',
  '{7E03D99C-DC04-49d9-9315-930204A7B6E9}': 'timelines',
  '{FC87AEE6-9EDD-4A0A-B7FB-166176984837}': 'errors that are not to be marked',
  '{F7C9EE02-42E1-4005-9D12-6889AFFD525C}': 'add-ins from the web',
};

/**
 * What a sheet had in its file that is neither read nor written.
 *
 * @param grid The sheet.
 * @param own  What its file had.
 * @returns Its names, in words where there are any.
 */
export function leftOfOwnSheet(grid: ParsedWorksheet, own: OwnSheet): ReadonlyArray<string> {
  const bands = openElement(own.stored.element('headerFooter'))?.children ?? [];
  const hasOtherBands = bands.some(
    ({ name, xml }) => OTHER_PAGES.has(name) && xml.replace(/<[^>]*>/g, '') !== '',
  );
  return [
    ...(own.left ? [own.left] : []),
    ...own.stored.names.filter((name) => !own.words.has(name) && !FROM_TREE.has(name)),
    ...extensionsOf(own)
      .filter((xml) => openElement(xml)?.children.length)
      .map(extensionOf)
      .filter((uri) => !EXTENSIONS.has(uri) && !EXTENSIONS_FROM_TREE.has(uri)),
    ...(hasOtherBands && !isSame(own, grid, 'headerFooter')
      ? ['headers and footers of first and even pages']
      : []),
  ].map((name) => NAMES[name] ?? name);
}
