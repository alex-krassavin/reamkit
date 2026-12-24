// What a workbook keeps when it is read and written again (`convert('xlsx')`):
// the parts and elements the writer passed over without a word.

import { describe, expect, it } from 'vitest';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';

import { buildXlsx } from './fixtures/build-xlsx';
import type { XlsxBuilderOptions } from './fixtures/build-xlsx';
import type { SheetDoc } from '@/core/ir/sheet';
import type { Dxf, XlsxFont } from '@/core/spreadsheet-model';
import { readXlsxToSheetDoc } from '@/excel/xlsx-reader';
import { writeXlsx } from '@/excel/xlsx-writer';

const BAR_CHART =
  '<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"' +
  ' xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><c:chart><c:plotArea>' +
  '<c:barChart><c:barDir val="col"/><c:ser><c:idx val="0"/><c:order val="0"/><c:val><c:numLit>' +
  '<c:ptCount val="1"/><c:pt idx="0"><c:v>5</c:v></c:pt></c:numLit></c:val></c:ser>' +
  '</c:barChart></c:plotArea></c:chart></c:chartSpace>';

type Parts = Record<string, Uint8Array>;

/** The workbook with some of its parts written by hand. */
function withParts(options: XlsxBuilderOptions, edit: (parts: Parts) => void): Uint8Array {
  const parts = unzipSync(buildXlsx(options));
  edit(parts);
  return zipSync(parts);
}

const replaceIn = (parts: Parts, name: string, from: string | RegExp, to: string): void => {
  const before = strFromU8(parts[name]!);
  const after = before.replace(from, to);
  expect(after, `${name} has nothing to replace`).not.toBe(before);
  parts[name] = strToU8(after);
};

const relate = (parts: Parts, name: string, type: string, target: string): void =>
  replaceIn(
    parts,
    name,
    '</Relationships>',
    `<Relationship Id="rIdNew" Type="${type}" Target="${target}"/></Relationships>`,
  );

/** The workbook read, written and read again, with the parts it was written in. */
function again(bytes: Uint8Array): {
  readonly first: SheetDoc;
  readonly second: SheetDoc;
  readonly part: (name: string) => string;
  readonly names: ReadonlyArray<string>;
} {
  const first = readXlsxToSheetDoc(bytes);
  const { bytes: out } = writeXlsx(first);
  const parts = unzipSync(out);
  return {
    first,
    second: readXlsxToSheetDoc(out),
    part: (name) => strFromU8(parts[name] ?? new Uint8Array()),
    names: Object.keys(parts),
  };
}

const XF = '<cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellXfs>';
const FILLS =
  '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>';
const BORDERS = '<borders count="1"><border/></borders>';
const FONT = '<font><sz val="11"/><name val="Calibri"/></font>';
const FONTS = `<fonts count="1">${FONT}</fonts>`;

const THEME =
  '<?xml version="1.0"?><a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"' +
  ' xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" name="Own">' +
  '<a:themeElements><a:clrScheme name="Own"><a:dk1><a:srgbClr val="101010"/></a:dk1>' +
  '<a:lt1><a:srgbClr val="FEFEFE"/></a:lt1><a:dk2><a:srgbClr val="202020"/></a:dk2>' +
  '<a:lt2><a:srgbClr val="EEEEEE"/></a:lt2>' +
  [1, 2, 3, 4, 5, 6]
    .map((n) => `<a:accent${n}><a:srgbClr val="${n}0A${n}0B"/></a:accent${n}>`)
    .join('') +
  '<a:hlink><a:srgbClr val="0000FF"/></a:hlink><a:folHlink><a:srgbClr val="800080"/></a:folHlink>' +
  '</a:clrScheme><a:fontScheme name="Own"><a:majorFont><a:latin typeface="Georgia"/></a:majorFont>' +
  '<a:minorFont><a:latin typeface="Verdana"/></a:minorFont></a:fontScheme>' +
  '<a:fmtScheme name="Own"><a:bgFillStyleLst><a:blipFill><a:blip r:embed="rId1"/></a:blipFill>' +
  '</a:bgFillStyleLst></a:fmtScheme></a:themeElements></a:theme>';

describe('what a workbook says of itself', () => {
  it('writes its title, author, subject, words and dates', () => {
    const { first, second, part } = again(
      withParts({ rows: [['a']] }, (parts) => {
        parts['docProps/core.xml'] = strToU8(
          '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties"' +
            ' xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/"' +
            ' xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><dc:title>Costs &amp; income</dc:title>' +
            '<dc:subject>Year</dc:subject><dc:creator>Ann</dc:creator><cp:keywords>one, two</cp:keywords>' +
            '<dcterms:created xsi:type="dcterms:W3CDTF">2020-01-02T03:04:05Z</dcterms:created>' +
            '<dcterms:modified xsi:type="dcterms:W3CDTF">2021-01-02T03:04:05Z</dcterms:modified></cp:coreProperties>',
        );
        relate(
          parts,
          '_rels/.rels',
          'http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties',
          'docProps/core.xml',
        );
      }),
    );
    expect(first.info?.title).toBe('Costs & income');
    expect(second.info).toEqual(first.info);
    expect(part('[Content_Types].xml')).toContain('package.core-properties+xml');
  });

  it('writes no such part for a workbook that says nothing', () => {
    expect(again(buildXlsx({ rows: [['a']] })).names).not.toContain('docProps/core.xml');
  });
});

describe('the theme of a workbook (§20.1.6.9)', () => {
  const book = (): Uint8Array =>
    withParts(
      {
        rows: [['a']],
        themeXml: THEME,
        stylesXml: `<fonts count="2">${FONT}<font><sz val="11"/><color theme="4" tint="0.4"/><name val="Verdana"/><scheme val="minor"/></font></fonts>${FILLS}${BORDERS}${XF}`,
      },
      (parts) => {
        parts['xl/media/back.png'] = Uint8Array.of(0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a);
        parts['xl/theme/_rels/theme1.xml.rels'] = strToU8(
          '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1"' +
            ' Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/back.png"/></Relationships>',
        );
      },
    );

  it('is written as it was stored, with the pictures it names', () => {
    const { part, names, second } = again(book());
    expect(part('xl/theme/theme1.xml')).toBe(THEME);
    expect(part('xl/theme/_rels/theme1.xml.rels')).toContain(
      'Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image1.png"',
    );
    expect(names).toContain('xl/media/image1.png');
    expect(second.themePalette?.get('accent1')).toBe('10A10B');
  });

  it('is put in the names of a transitional workbook where it was a strict one’s', () => {
    const strict = THEME.replace(
      'http://schemas.openxmlformats.org/drawingml/2006/main',
      'http://purl.oclc.org/ooxml/drawingml/main',
    );
    const { part } = again(buildXlsx({ rows: [['a']], themeXml: strict }));
    expect(part('xl/theme/theme1.xml')).toBe(THEME);
  });

  it('is what a colour named by its slot is still named by', () => {
    const { first, second, part } = again(book());
    expect(part('xl/styles.xml')).toContain('<color theme="4" tint="0.4"/>');
    expect(part('xl/styles.xml')).toContain('<scheme val="minor"/>');
    expect(second.styles.fonts[1]).toEqual(first.styles.fonts[1]);
  });

  it('leaves the colour itself where the slot would come to another one', () => {
    const first = readXlsxToSheetDoc(book());
    const changed: XlsxFont = { ...first.styles.fonts[1]!, colorHex: '123456' };
    const { bytes } = writeXlsx({
      ...first,
      styles: { ...first.styles, fonts: [first.styles.fonts[0]!, changed] },
    });
    expect(readXlsxToSheetDoc(bytes).styles.fonts[1]?.colorHex).toBe('123456');
  });
});

describe('fonts and formats', () => {
  it('keeps a line through the text, the script and the scheme of a font', () => {
    const { first, second } = again(
      buildXlsx({
        rows: [['a']],
        stylesXml: `<fonts count="2">${FONT}<font><strike/><vertAlign val="subscript"/><sz val="9"/><color indexed="10"/><name val="Arial"/><charset val="204"/><scheme val="major"/></font></fonts>${FILLS}${BORDERS}${XF}`,
      }),
    );
    expect(first.styles.fonts[1]).toMatchObject({
      strike: true,
      vertAlign: 'subscript',
      charset: 204,
    });
    expect(second.styles.fonts).toEqual(first.styles.fonts);
  });

  it('writes a colour stated without its alpha as the schema has it (§18.18.86)', () => {
    const { part } = again(
      buildXlsx({
        rows: [['a']],
        stylesXml: `<fonts count="1"><font><sz val="9"/><color rgb="123456"/></font></fonts>${FILLS}${BORDERS}${XF}`,
      }),
    );
    expect(part('xl/styles.xml')).toContain('<color rgb="FF123456"/>');
  });

  it('writes a format for the cells of a workbook that has none (§18.8.10)', () => {
    const { part } = again(buildXlsx({ rows: [['a']], stylesXml: `${FONTS}${FILLS}${BORDERS}` }));
    expect(part('xl/styles.xml')).toMatch(/<cellXfs count="1"><xf [^>]*><\/xf><\/cellXfs>/);
  });

  it('keeps all of a format a rule names: its number, its rules, what it turns off', () => {
    const { first, second } = again(
      buildXlsx({
        rows: [[1]],
        stylesXml:
          `${FONTS}${FILLS}${BORDERS}${XF}<dxfs count="1"><dxf><font><b val="0"/><i/><strike/><color rgb="FF00AA00"/></font>` +
          '<numFmt numFmtId="170" formatCode="&quot;n &quot;0.0"/><fill><patternFill><bgColor rgb="FFFFEE00"/></patternFill></fill>' +
          '<border><left style="thin"><color rgb="FF112233"/></left><bottom style="double"/></border></dxf></dxfs>',
        conditionalFormattingXml:
          '<conditionalFormatting sqref="A1"><cfRule type="cellIs" dxfId="0" priority="1" operator="equal"><formula>1</formula></cfRule></conditionalFormatting>',
      }),
    );
    const format = first.styles.dxfs?.[0] as Dxf;
    expect(format.numberFormat).toBe('"n "0.0');
    expect(format.border?.left?.style).toBe('thin');
    expect(second.styles.dxfs).toEqual(first.styles.dxfs);
  });

  it('keeps the table styles of the workbook’s own (§18.8.40)', () => {
    const { first, second } = again(
      buildXlsx({
        rows: [['a']],
        stylesXml:
          `${FONTS}${FILLS}${BORDERS}${XF}<dxfs count="1"><dxf><font><b/></font></dxf></dxfs>` +
          '<tableStyles count="1" defaultTableStyle="Mine"><tableStyle name="Mine" pivot="0" count="2">' +
          '<tableStyleElement type="headerRow" dxfId="0"/><tableStyleElement type="firstRowStripe" size="2" dxfId="0"/></tableStyle></tableStyles>',
      }),
    );
    expect(first.styles.tableStyles?.size).toBe(1);
    expect(second.styles.tableStyles).toEqual(first.styles.tableStyles);
  });
});

describe('the page of a sheet', () => {
  it('keeps the words above and below its pages (§18.3.1.46)', () => {
    const headerFooter = { oddHeader: '&L&"Arial,Bold"A & B&R&P', oddFooter: '&C&D <&F>' };
    const { first, second } = again(buildXlsx({ rows: [['a']], headerFooter }));
    expect(first.sheets[0]?.grid.headerFooter).toEqual(headerFooter);
    expect(second.sheets[0]?.grid.headerFooter).toEqual(headerFooter);
  });

  it('keeps whether it prints its headings and its notes', () => {
    const { second } = again(
      buildXlsx({
        rows: [['a']],
        printOptions: { headings: true },
        pageSetup: { cellComments: 'atEnd' },
      }),
    );
    expect(second.sheets[0]?.grid.printOptions?.headings).toBe(true);
    expect(second.sheets[0]?.grid.pageSetup?.cellComments).toBe('atEnd');
  });

  it('writes a sheet that is a chart as one (§18.3.1.12)', () => {
    const { first, second, names, part } = again(
      withParts({ rows: [], sheetChart: { chartXml: BAR_CHART } }, (parts) => {
        const name = 'xl/worksheets/sheet1.xml';
        replaceIn(parts, name, /<sheetData[\s\S]*?(<\/sheetData>|\/>)/, '');
        replaceIn(parts, name, '<worksheet', '<chartsheet');
        replaceIn(parts, name, '</worksheet>', '</chartsheet>');
        replaceIn(
          parts,
          name,
          /(<chartsheet[^>]*>)/,
          '$1<sheetPr codeName="C"><tabColor rgb="FF00FF00"/></sheetPr>' +
            '<sheetViews><sheetView zoomScale="70" workbookViewId="0" zoomToFit="1"/></sheetViews>',
        );
      }),
    );
    expect(first.sheets[0]?.grid.chartSheet).toBe(true);
    expect(names).toContain('xl/chartsheets/sheet1.xml');
    expect(part('[Content_Types].xml')).toContain('spreadsheetml.chartsheet+xml');
    expect(part('xl/_rels/workbook.xml.rels')).toContain('relationships/chartsheet"');
    const chart = part('xl/chartsheets/sheet1.xml');
    expect(chart).toContain('<sheetPr codeName="C"><tabColor rgb="FF00FF00"/></sheetPr>');
    expect(chart).toMatch(/<sheetView (?=.*zoomScale="70")(?=.*zoomToFit="1")/);
    expect(second.sheets[0]?.grid.chartSheet).toBe(true);
    expect(second.sheets[0]?.charts).toHaveLength(1);
  });
});

describe('cells and columns', () => {
  it('writes a cell the file states twice once, as its last words have it', () => {
    const { part } = again(
      withParts({ rows: [[1]] }, (parts) =>
        replaceIn(
          parts,
          'xl/worksheets/sheet1.xml',
          /(<c [\s\S]*?<\/c>)/,
          '$1<c r="A1"><v>2</v></c>',
        ),
      ),
    );
    expect(part('xl/worksheets/sheet1.xml').match(/<c r="A1"[\s\S]*?<\/c>/g)).toEqual([
      '<c r="A1"><v>2</v></c>',
    ]);
  });

  it('keeps the format of the columns of a sheet without a cell', () => {
    const { second } = again(
      buildXlsx({ rows: [], columns: [{ min: 1, max: 3, widthChars: 9, styleIndex: 1 }] }),
    );
    expect(second.sheets[0]?.grid.columnStyles).toEqual([{ min: 1, max: 3, styleIndex: 1 }]);
  });
});

describe('names and texts', () => {
  it('keeps a name the workbook hides hidden (§18.2.5)', () => {
    const { first, second } = again(
      withParts(
        {
          rows: [['a']],
          definedNames: [{ name: '_xlnm._FilterDatabase', localSheetId: 0, value: 'Sheet1!$A$1' }],
        },
        (parts) => replaceIn(parts, 'xl/workbook.xml', '<definedName ', '<definedName hidden="1" '),
      ),
    );
    expect(first.definedNames[0]?.hidden).toBe(true);
    expect(second.definedNames).toEqual(first.definedNames);
  });

  it.each([
    ['a control character', 'a\u0001b', 'a_x0001_b'],
    ['a carriage return', 'a\rb', 'a_x000D_b'],
    ['words that look like one spelled', 'a_x0041_b', 'a_x005F_x0041_b'],
    ['half a pair', 'a\uD83Db', 'a_xD83D_b'],
    ['a whole pair', 'a\u{1F600}b', 'a\u{1F600}b'],
  ])('writes a cell with %s so that Excel reads it (§22.9.2.19)', (_, text, stored) => {
    const first = readXlsxToSheetDoc(buildXlsx({ rows: [['x']] }));
    const { bytes } = writeXlsx({ ...first, sharedStrings: [text] });
    expect(strFromU8(unzipSync(bytes)['xl/sharedStrings.xml']!)).toContain(`>${stored}</t>`);
  });

  it('writes nothing XML cannot hold into a name or a heading', () => {
    const first = readXlsxToSheetDoc(buildXlsx({ rows: [['x']] }));
    const { bytes } = writeXlsx({
      ...first,
      info: { title: 'a\u0002b' },
      sheets: [
        {
          ...first.sheets[0]!,
          grid: { ...first.sheets[0]!.grid, headerFooter: { oddHeader: 'c\u0003d' } },
        },
      ],
    });
    for (const [name, data] of Object.entries(unzipSync(bytes))) {
      // eslint-disable-next-line no-control-regex
      expect(strFromU8(data), name).not.toMatch(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/);
    }
    expect(readXlsxToSheetDoc(bytes).info?.title).toBe('ab');
  });
});

describe('rules of conditional formats', () => {
  const rule = (xml: string): SheetDoc =>
    again(
      buildXlsx({
        rows: [[1], [2]],
        conditionalFormattingXml: `<conditionalFormatting sqref="A1:A2">${xml}</conditionalFormatting>`,
      }),
    ).second;

  it('writes a rule for words that are missing by its name (§18.18.15)', () => {
    const first = readXlsxToSheetDoc(
      buildXlsx({
        rows: [['a']],
        stylesXml: `${FONTS}${FILLS}${BORDERS}${XF}<dxfs count="1"><dxf><font><b/></font></dxf></dxfs>`,
        conditionalFormattingXml:
          '<conditionalFormatting sqref="A1"><cfRule type="notContainsText" dxfId="0" priority="1" operator="notContains" text="z"><formula>ISERROR(SEARCH("z",A1))</formula></cfRule></conditionalFormatting>',
      }),
    );
    const xml = strFromU8(unzipSync(writeXlsx(first).bytes)['xl/worksheets/sheet1.xml']!);
    expect(xml).toContain('operator="notContains"');
  });

  it('writes a scale and a bar with every stop', () => {
    const cfvo = '<cfvo type="min"/><cfvo type="percentile" val="50"/><cfvo type="max"/>';
    const colors = '<color rgb="FFFF0000"/><color rgb="FFFFFF00"/><color rgb="FF00FF00"/>';
    const second = rule(
      `<cfRule type="colorScale" priority="1"><colorScale>${cfvo}${colors}</colorScale></cfRule>` +
        '<cfRule type="dataBar" priority="2"><dataBar showValue="0"><cfvo type="num" val="0"/><cfvo type="max"/><color rgb="FF638EC6"/></dataBar></cfRule>',
    );
    const rules = second.sheets[0]?.grid.conditionalFormats?.flatMap((f) => f.rules) ?? [];
    expect(rules.map((r) => r.type)).toEqual(['colorScale', 'dataBar']);
    expect(rules[1]).toMatchObject({ type: 'dataBar', showValue: false });
  });
});
