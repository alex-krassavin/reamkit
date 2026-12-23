// What a written sheet says beside its cells: how a window shows it, its tab, its
// groups, its columns and its page. What the tree does not hold goes back as the file
// had it; what a caller has changed is as the tree says.

import { describe, expect, it } from 'vitest';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';

import { buildXlsx } from './fixtures/build-xlsx';
import type { Loss } from '@/core/ir';
import type { Sheet, SheetDoc } from '@/core/ir/sheet';
import type { ParsedWorksheet } from '@/core/spreadsheet-model';
import { readXlsxToSheetDoc } from '@/excel/xlsx-reader';
import { writeXlsx } from '@/excel/xlsx-writer';

const MAIN = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"';
const OFFICE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PRINTER = 'application/vnd.openxmlformats-officedocument.spreadsheetml.printerSettings';
const SHEET = 'xl/worksheets/sheet1.xml';
const PNG = Uint8Array.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, 1, 2, 3]);

interface Given {
  /** What stands before `<sheetData>`, and after it. */
  readonly before?: string;
  readonly after?: string;
  readonly rows?: string;
  readonly root?: string;
  readonly sheets?: ReadonlyArray<string>;
  /** What the first sheet leads to: a kind, and a part of that name. */
  readonly leads?: Readonly<Record<string, string>>;
}

/** A workbook whose first sheet says these. */
function book({ before = '', after = '', rows, root = '', sheets, leads = {} }: Given): Uint8Array {
  const names = sheets ?? ['One'];
  const parts = unzipSync(buildXlsx({ sheets: names.map((name) => ({ name, rows: [[name]] })) }));
  const cells = rows ?? '<row r="1"><c r="A1"><v>1</v></c></row>';
  parts[SHEET] = strToU8(
    `<worksheet ${MAIN} xmlns:r="${OFFICE}"${root}>${before}<sheetData>${cells}</sheetData>${after}</worksheet>`,
  );
  const ids = Object.entries(leads).map(([kind, target]) => {
    parts[`xl/${target}`] = PNG;
    return `<Relationship Id="${kind}" Type="${OFFICE}/${kind}" Target="../${target}"/>`;
  });
  if (ids.length > 0) {
    parts['xl/worksheets/_rels/sheet1.xml.rels'] = strToU8(
      `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${ids.join('')}</Relationships>`,
    );
    const types = strFromU8(parts['[Content_Types].xml']!);
    parts['[Content_Types].xml'] = strToU8(
      types.replace(
        '</Types>',
        `<Default Extension="bin" ContentType="${PRINTER}"/><Default Extension="png" ContentType="image/png"/></Types>`,
      ),
    );
  }
  return zipSync(parts);
}

interface Written {
  readonly second: SheetDoc;
  readonly losses: ReadonlyArray<Loss>;
  readonly parts: Readonly<Record<string, string>>;
  readonly sheet: string;
}

function written(doc: SheetDoc): Written {
  const { bytes, losses } = writeXlsx(doc);
  const parts = Object.fromEntries(
    Object.entries(unzipSync(bytes)).map(([name, data]) => [name, strFromU8(data)]),
  );
  return { second: readXlsxToSheetDoc(bytes), losses, parts, sheet: parts[SHEET] ?? '' };
}

const again = (given: Given): Written => written(readXlsxToSheetDoc(book(given)));

/** The workbook written after a change of its first sheet's grid. */
function changed(
  given: Given,
  change: Partial<ParsedWorksheet>,
  more: Partial<Sheet> = {},
): Written {
  const doc = readXlsxToSheetDoc(book(given));
  const [first, ...others] = doc.sheets;
  const sheet = { ...first!, ...more, grid: { ...first!.grid, ...change } };
  return written({ ...doc, sheets: [sheet, ...others] });
}

const lost = ({ losses }: Written): string => losses.map(({ detail }) => detail).join('\n');

const element = (xml: string, name: string): string =>
  new RegExp(`<${name}\\b[^>]*?(?:/>|>.*?</${name}>)`, 's').exec(xml)?.[0] ?? '';

const TAB = '<tabColor theme="4" tint="0.5"/>';
const PANE = '<pane xSplit="1200" ySplit="900" topLeftCell="C9" activePane="bottomRight"/>';
const CURSOR = '<selection pane="bottomRight" activeCell="D12" sqref="D12:E14"/>';

describe('a written sheet, as its file had it', () => {
  it('has its tab, its groups and whether its rules are worked out', () => {
    const given = `<sheetPr codeName="Plan" enableFormatConditionsCalculation="0">${TAB}<outlinePr summaryBelow="0"/><pageSetUpPr autoPageBreaks="0" fitToPage="1"/></sheetPr>`;
    const { sheet, second, losses } = again({ before: given });
    const said = element(sheet, 'sheetPr');
    expect(said).toContain('codeName="Plan"');
    expect(said).toContain('enableFormatConditionsCalculation="0"');
    expect(said).toContain(TAB);
    expect(said).toContain('<outlinePr summaryBelow="0"/>');
    expect(said).toMatch(/<pageSetUpPr (?=.*autoPageBreaks="0")(?=.*fitToPage="1")/);
    expect(second.sheets[0]!.grid).toMatchObject({ summaryAbove: true, fitToPage: true });
    expect(losses).toEqual([]);
  });

  it('is shown at its size, scrolled to its place, with its cursor and what splits it', () => {
    const view = `<sheetView showZeros="0" tabSelected="1" view="pageBreakPreview" topLeftCell="B5" zoomScale="80" zoomScaleNormal="100" workbookViewId="0">${PANE}${CURSOR}</sheetView>`;
    const { sheet, second } = again({ before: `<sheetViews>${view}</sheetViews>` });
    for (const said of [
      'showZeros="0"',
      'view="pageBreakPreview"',
      'topLeftCell="B5"',
      'zoomScale="80"',
      'tabSelected="1"',
      PANE,
      CURSOR,
    ]) {
      expect(element(sheet, 'sheetViews')).toContain(said);
    }
    expect(second.sheets[0]!.grid.zoomPercent).toBe(80);
  });

  it('has its columns and its rows, with the groups they are in', () => {
    const cols =
      '<cols><col min="1" max="1" width="12.5" bestFit="1" customWidth="1"/><col min="2" max="3" width="9" customWidth="1" hidden="1" outlineLevel="1"/><col min="4" max="4" width="9" collapsed="1"/></cols>';
    const rows =
      '<row r="1" outlineLevel="2" hidden="1"/><row r="2" outlineLevel="1"/><row r="3" collapsed="1"><c r="A3"><v>1</v></c></row>';
    const { sheet, second } = again({
      before: `<sheetFormatPr defaultRowHeight="15" zeroHeight="1" outlineLevelRow="2" outlineLevelCol="1"/>${cols}`,
      rows,
    });
    expect(sheet).toContain(cols);
    expect(sheet).toContain('<row r="1" hidden="1" outlineLevel="2">');
    expect(sheet).toContain('<row r="2" outlineLevel="1">');
    expect(sheet).toContain('<row r="3" collapsed="1">');
    expect(element(sheet, 'sheetFormatPr')).toMatch(
      /(?=.*zeroHeight="1")(?=.*outlineLevelRow="2")(?=.*outlineLevelCol="1")/,
    );
    expect(second.sheets[0]!.grid.rowOutlines).toEqual([
      { row: 0, level: 2 },
      { row: 1, level: 1 },
      { row: 2, level: 0, collapsed: true },
    ]);
    expect(second.sheets[0]!.grid.columnOutlines).toEqual([
      { min: 2, max: 3, level: 1 },
      { min: 4, max: 4, level: 0, collapsed: true },
    ]);
  });

  it('has the words of its page: copies, the first number, other headers, automatic breaks', () => {
    const setup =
      '<pageSetup paperSize="9" firstPageNumber="5" useFirstPageNumber="1" blackAndWhite="1" copies="3"/>';
    const bands =
      '<headerFooter differentFirst="1" alignWithMargins="0"><oddHeader>&amp;C All</oddHeader><firstHeader>&amp;C First</firstHeader></headerFooter>';
    const breaks =
      '<rowBreaks count="2" manualBreakCount="1"><brk id="4" max="16383"/><brk id="9" max="16383" man="1"/></rowBreaks>';
    const { sheet, losses } = again({ after: `${setup}${bands}${breaks}` });
    expect(element(sheet, 'pageSetup')).toMatch(
      /(?=.*paperSize="9")(?=.*firstPageNumber="5")(?=.*useFirstPageNumber="1")(?=.*blackAndWhite="1")(?=.*copies="3")/,
    );
    expect(sheet).toContain(bands);
    expect(sheet).toContain(breaks);
    expect(losses).toEqual([]);
  });

  it('is worked out as it opens, and has the picture behind it and its printer', () => {
    const { sheet, parts, losses } = again({
      after:
        '<sheetCalcPr fullCalcOnLoad="1"/><pageSetup paperSize="9" r:id="printerSettings"/><picture r:id="image"/>',
      leads: { printerSettings: 'printerSettings/printerSettings1.bin', image: 'media/back.png' },
    });
    expect(sheet).toContain('<sheetCalcPr fullCalcOnLoad="1"/>');
    expect(element(sheet, 'pageSetup')).toContain('r:id="rIdPrinter"');
    expect(sheet).toContain('<picture r:id="rIdBack"/>');
    const rels = parts['xl/worksheets/_rels/sheet1.xml.rels']!;
    expect(rels).toMatch(/Id="rIdPrinter"[^>]*printerSettings1\.bin/);
    expect(rels).toMatch(/Id="rIdBack"[^>]*back\.png/);
    expect(parts['xl/printerSettings/printerSettings1.bin']).toBe(strFromU8(PNG));
    expect(parts['[Content_Types].xml']).toContain(PRINTER);
    expect(losses).toEqual([]);
  });

  it('is found by its place when it alone has another name', () => {
    const given = { before: `<sheetPr>${TAB}</sheetPr>`, sheets: ['One', 'Two'] };
    const renamed = changed(given, {}, { name: 'Renamed' });
    expect(renamed.sheet).toContain(TAB);
    expect(renamed.losses).toEqual([]);
    const doc = readXlsxToSheetDoc(book(given));
    const alone = written({ ...doc, sheets: [{ ...doc.sheets[0]!, name: 'Renamed' }] });
    expect(alone.sheet).not.toContain(TAB);
    expect(lost(alone)).toContain('settings of a sheet that had another name');
  });
});

describe('a written sheet, as a caller has changed it', () => {
  it('has the colour of the tab, the size and the pane the tree says', () => {
    const given = {
      before: `<sheetPr>${TAB}</sheetPr><sheetViews><sheetView zoomScale="80" zoomScaleNormal="80" workbookViewId="0">${PANE}${CURSOR}</sheetView></sheetViews>`,
    };
    const { sheet } = changed(given, {
      tabColor: 'FF0000',
      zoomPercent: 150,
      pane: { frozenRows: 1, frozenCols: 0 },
      showGridLines: false,
    });
    expect(sheet).toContain('<tabColor rgb="FFFF0000"/>');
    expect(sheet).not.toContain('theme="4"');
    const view = element(sheet, 'sheetView');
    expect(view).toContain('zoomScale="150"');
    expect(view).toContain('showGridLines="0"');
    expect(view).toContain('ySplit="1"');
    expect(view).not.toContain('C9');
    expect(view).not.toContain('D12');
  });

  it('has the widths and the groups the tree says', () => {
    const given = {
      before:
        '<cols><col min="1" max="4" width="12.5" bestFit="1" customWidth="1" outlineLevel="1"/></cols>',
    };
    const { sheet } = changed(given, { columns: [{ min: 1, max: 2, widthChars: 30 }] });
    expect(element(sheet, 'cols')).toBe(
      '<cols><col min="1" max="2" width="30" customWidth="1" outlineLevel="1"/>' +
        '<col min="3" max="4" width="9.140625" outlineLevel="1"/></cols>',
    );
  });

  it('has the paper the tree says, and no printer that is set up for another', () => {
    const given = {
      after:
        '<printOptions gridLines="1"/><pageSetup paperSize="9" copies="3" r:id="printerSettings"/>',
      leads: { printerSettings: 'printerSettings/printerSettings1.bin' },
    };
    const { sheet, parts } = changed(given, {
      pageSetup: { paperSize: 8, orientation: 'landscape' },
      printOptions: { headings: true },
    });
    const setup = element(sheet, 'pageSetup');
    expect(setup).toMatch(/(?=.*paperSize="8")(?=.*orientation="landscape")(?=.*copies="3")/);
    expect(setup).not.toContain('r:id');
    expect(sheet).toContain('<printOptions headings="1"/>');
    expect(Object.keys(parts).join()).not.toContain('printerSettings');
  });

  it('hands on no old header of a first or an even page, and says so', () => {
    const given = {
      after:
        '<headerFooter differentFirst="1"><oddHeader>Secret</oddHeader><firstHeader>Secret too</firstHeader></headerFooter><rowBreaks count="1" manualBreakCount="1"><brk id="4" max="7" man="1"/></rowBreaks>',
    };
    const result = changed(given, { headerFooter: { oddHeader: 'Open' }, rowBreaks: [6] });
    expect(result.sheet).toContain('<headerFooter><oddHeader>Open</oddHeader></headerFooter>');
    expect(result.sheet).toContain('<brk id="6" man="1"/>');
    expect(Object.values(result.parts).join('')).not.toContain('Secret');
    expect(lost(result)).toContain('headers and footers of first and even pages');
  });
});

describe('what a written sheet does not take over', () => {
  it('has one sheet in front, whichever the file had selected', () => {
    const view = '<sheetViews><sheetView tabSelected="1" workbookViewId="0"/></sheetViews>';
    const doc = readXlsxToSheetDoc(book({ before: view, sheets: ['One', 'Two'] }));
    expect(written({ ...doc, activeSheet: 0 }).sheet).toContain('tabSelected="1"');
    expect(written({ ...doc, activeSheet: 1 }).sheet).not.toContain('tabSelected');
  });

  it('has no view of a window the workbook has not', () => {
    const views =
      '<sheetViews><sheetView zoomScale="80" workbookViewId="0"/><sheetView zoomScale="70" workbookViewId="1"/></sheetViews>';
    const { sheet } = again({ before: views });
    expect(sheet).toContain('zoomScale="80"');
    expect(sheet).not.toContain('zoomScale="70"');
  });

  it('names what it leaves out, and what nobody has heard of', () => {
    const result = again({
      after:
        '<customSheetViews><customSheetView guid="{0}"/></customSheetViews><cellWatches><cellWatch r="A1"/></cellWatches>' +
        '<brandNew/><extLst><ext uri="{A8765BA9-456A-4dab-B4F3-ACF838C121DE}"><list/></ext><ext uri="{NEW}"><x/></ext><ext uri="{EMPTY}"/></extLst>',
    });
    expect(lost(result)).toContain(
      'views saved by name, cells that are watched, brandNew, slicers, {NEW}',
    );
    expect(lost(result)).not.toContain('{EMPTY}');
    expect(result.sheet).not.toContain('brandNew');
  });
});
