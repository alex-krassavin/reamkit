// What a written workbook keeps of the parts no sheet shows: how it opens, its style
// table, what it says of itself, the data it carries. What it does not keep is told.

import { describe, expect, it } from 'vitest';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';

import { buildXls, rec } from './fixtures/build-xls';
import { buildXlsx } from './fixtures/build-xlsx';
import type { XlsxBuilderOptions } from './fixtures/build-xlsx';
import type { Loss } from '@/core/ir';
import type { SheetDoc } from '@/core/ir/sheet';
import { readXlsToSheetDoc } from '@/excel/xls/biff-reader';
import { readXlsxToSheetDoc } from '@/excel/xlsx-reader';
import { writeXlsx } from '@/excel/xlsx-writer';

const OFFICE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const RELATIONSHIPS = 'xmlns="http://schemas.openxmlformats.org/package/2006/relationships"';
const SHEET_CT = 'application/vnd.openxmlformats-officedocument.spreadsheetml';

/** Parts of the package by their names: a new one, or a change of one that is there. */
type Edits = Readonly<Record<string, string | ((xml: string) => string)>>;

function book(options: XlsxBuilderOptions, edits: Edits = {}): Uint8Array {
  const parts = unzipSync(buildXlsx(options));
  for (const [name, edit] of Object.entries(edits)) {
    const before = parts[name] ? strFromU8(parts[name]) : '';
    const after = typeof edit === 'string' ? edit : edit(before);
    expect(after, `nothing changes in ${name}`).not.toBe(before);
    parts[name] = strToU8(after);
  }
  return zipSync(parts);
}

const inserted =
  (before: string, xml: string) =>
  (part: string): string =>
    part.replace(before, `${xml}${before}`);

const relationship = (id: string, type: string, target: string) =>
  inserted('</Relationships>', `<Relationship Id="${id}" Type="${type}" Target="${target}"/>`);

const contentType = (name: string, type: string) =>
  inserted('</Types>', `<Override PartName="/${name}" ContentType="${type}"/>`);

interface Written {
  readonly first: SheetDoc;
  readonly second: SheetDoc;
  readonly losses: ReadonlyArray<Loss>;
  readonly part: (name: string) => string;
  readonly names: ReadonlyArray<string>;
}

function written(first: SheetDoc): Written {
  const { bytes, losses } = writeXlsx(first);
  const parts = unzipSync(bytes);
  return {
    first,
    second: readXlsxToSheetDoc(bytes),
    losses,
    part: (name) => strFromU8(parts[name] ?? new Uint8Array()),
    names: Object.keys(parts),
  };
}

const again = (bytes: Uint8Array): Written => written(readXlsxToSheetDoc(bytes));

const SHEETS = ['One', 'Two', 'Three'].map((name) => ({ name, rows: [[name]] }));
const VIEWS =
  '<bookViews><workbookView xWindow="10" yWindow="20" windowWidth="30000" windowHeight="15000" tabRatio="700" firstSheet="1" activeTab="2"/></bookViews>';

describe('how a workbook opens (§18.2.1)', () => {
  const views = (xml: string) => ({ 'xl/workbook.xml': inserted('<sheets>', xml) });

  it('has the sheet in front that was, and the window it had', () => {
    const { first, second, part, losses } = again(book({ sheets: SHEETS }, views(VIEWS)));
    expect(first.activeSheet).toBe(2);
    expect(second.activeSheet).toBe(2);
    expect(part('xl/workbook.xml')).toContain(
      'xWindow="10" yWindow="20" windowWidth="30000" windowHeight="15000" tabRatio="700" firstSheet="1"',
    );
    expect(losses).toEqual([]);
  });

  it('opens on a sheet that is shown where the one in front is hidden', () => {
    const { part } = again(
      book(
        { sheets: SHEETS },
        {
          'xl/workbook.xml': (xml) =>
            xml
              .replace('<sheets>', '<bookViews><workbookView activeTab="0"/></bookViews><sheets>')
              .replace('name="One"', 'name="One" state="hidden"'),
        },
      ),
    );
    expect(part('xl/workbook.xml')).toContain('activeTab="1"');
  });

  it('follows the sheets where some were taken out', () => {
    const first = readXlsxToSheetDoc(book({ sheets: SHEETS }, views(VIEWS)));
    const { part } = written({ ...first, sheets: first.sheets.slice(0, 2), activeSheet: 1 });
    expect(part('xl/workbook.xml')).toContain('activeTab="1"');
    expect(part('xl/workbook.xml')).not.toContain('firstSheet');
  });

  it('keeps a sheet out of the list of those that can be shown again', () => {
    const { first, second, part } = again(
      book(
        { sheets: SHEETS },
        {
          'xl/workbook.xml': (xml) =>
            xml
              .replace('name="Two"', 'name="Two" state="veryHidden"')
              .replace('name="Three"', 'name="Three" state="hidden"'),
        },
      ),
    );
    expect(first.sheets.map((s) => [s.hidden, s.veryHidden])).toEqual([
      [undefined, undefined],
      [true, true],
      [true, undefined],
    ]);
    expect(second.sheets.map((s) => s.veryHidden)).toEqual([undefined, true, undefined]);
    expect(part('xl/workbook.xml')).toMatch(/name="Three"[^>]* state="hidden"/);
  });

  it('is read from an .xls too ([MS-XLS] §2.4.345 itabCur, §2.4.28 hsState)', () => {
    const window1 = new Uint8Array(18);
    window1[10] = 1;
    const doc = readXlsToSheetDoc(
      buildXls({
        globalRecords: [rec(0x003d, window1)],
        sheets: [
          { name: 'One', records: [], hsState: 2 },
          { name: 'Two', records: [] },
          { name: 'Three', records: [], hsState: 1 },
        ],
      }),
    );
    expect(doc.activeSheet).toBe(1);
    const { second } = written(doc);
    expect(second.activeSheet).toBe(1);
    expect(second.sheets.map((s) => [s.hidden, s.veryHidden])).toEqual([
      [true, true],
      [undefined, undefined],
      [true, undefined],
    ]);
  });

  it('keeps the numbers of its sheets and what a name says of itself', () => {
    const { part } = again(
      book(
        { sheets: SHEETS },
        {
          'xl/workbook.xml': (xml) =>
            xml
              .replace(/sheetId="2"/, 'sheetId="17"')
              .replace(
                '</sheets>',
                '</sheets><definedNames><definedName name="Rate" comment="a &lt; b">One!$A$1</definedName></definedNames>',
              ),
        },
      ),
    );
    expect(part('xl/workbook.xml')).toContain('name="Two" sheetId="17"');
    expect(part('xl/workbook.xml')).toContain('comment="a &lt; b"');
  });
});

describe('the settings of a workbook (§18.2.28, §18.2.29)', () => {
  const setting = (before: string, xml: string): Written =>
    again(book({ sheets: SHEETS }, { 'xl/workbook.xml': inserted(before, xml) }));

  it('go back', () => {
    const { part } = setting(
      '<sheets>',
      '<fileVersion appName="xl" lastEdited="7" codeName="{X}"/><workbookPr codeName="ThisWorkbook" filterPrivacy="1"/>',
    );
    expect(part('xl/workbook.xml')).toContain(
      '<fileVersion appName="xl" lastEdited="7"/><workbookPr codeName="ThisWorkbook" filterPrivacy="1"/>',
    );
  });

  it('fetch nothing unasked as the workbook opens', () => {
    const { part } = setting(
      '<sheets>',
      '<workbookPr showObjects="all" updateLinks="always" refreshAllConnections="1" allowRefreshQuery="1"/>',
    );
    expect(part('xl/workbook.xml')).toContain('<workbookPr showObjects="all"/>');
  });

  it('have no attribute the standard does not know', () => {
    const { part } = setting('<sheets>', '<workbookPr saved-by="x" showObjects="all" />');
    expect(part('xl/workbook.xml')).toContain('<workbookPr showObjects="all"/>');
  });

  it('are kept in the extensions that hold settings and no other', () => {
    const { part, losses } = setting(
      '</workbook>',
      '<extLst><ext uri="{140A7094-0E35-4892-8432-C4D2E57EDEB5}" xmlns:x15="urn:x15"><x15:workbookPr chartTrackingRefBase="1"/></ext><ext uri="{FCE2AD5D-F65C-4FA6-A056-5C36A1767C68}"><m/></ext><ext uri="{NEW}"><n/></ext></extLst>',
    );
    expect(part('xl/workbook.xml')).toContain('chartTrackingRefBase="1"');
    expect(part('xl/workbook.xml')).not.toContain('FCE2AD5D');
    expect(part('xl/workbook.xml')).not.toContain('{NEW}');
    expect(losses).toEqual([
      expect.objectContaining({
        severity: 'dropped',
        detail: 'the workbook also has a data model, {NEW}; none of it is written',
      }),
    ]);
  });
});

describe('what a workbook has that is not written', () => {
  it('is told of by name, and only where it is there', () => {
    const type = `${SHEET_CT}.connections+xml`;
    const { losses, names } = again(
      book(
        { sheets: SHEETS },
        {
          'xl/connections.xml': '<connections/>',
          '[Content_Types].xml': contentType('xl/connections.xml', type),
          'xl/_rels/workbook.xml.rels': (xml) =>
            relationship(
              'rIdGone',
              `${OFFICE}/xmlMaps`,
              'xmlMaps.xml',
            )(relationship('rIdNew', `${OFFICE}/connections`, 'connections.xml')(xml)),
        },
      ),
    );
    expect(names).not.toContain('xl/connections.xml');
    expect(losses.map((l) => [l.feature, l.detail])).toEqual([
      ['unread', 'the workbook also has connections to data; none of it is written'],
    ]);
  });

  it('is nothing for what tells of the file: where it was saved, and by what', () => {
    const { part, losses } = again(
      book(
        { sheets: SHEETS },
        {
          'xl/workbook.xml': inserted(
            '<sheets>',
            '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="x15"><p url="C:\\Users\\Someone\\"/></mc:Choice></mc:AlternateContent>',
          ),
        },
      ),
    );
    expect(losses).toEqual([]);
    expect(part('xl/workbook.xml')).not.toContain('Someone');
  });
});

const NUMBERS =
  '<fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="9"/><name val="Arial"/></font></fonts>' +
  '<fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><gradientFill degree="90"><stop position="0"><color rgb="FF112233"/></stop><stop position="1"><color theme="4"/></stop></gradientFill></fill></fills>' +
  '<borders count="1"><border><start style="thin"/><end/></border></borders>' +
  '<cellStyleXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/><xf numFmtId="0" fontId="1" fillId="0" borderId="0"/></cellStyleXfs>';
const FORMATS =
  '<cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="1" applyProtection="1"><protection locked="0"/></xf></cellXfs>' +
  '<cellStyles count="2"><cellStyle name="Normal" xfId="0" builtinId="0"/><cellStyle name="Input of ours" xfId="1"/></cellStyles>';
const RULE_FORMAT =
  '<dxfs count="1"><dxf><fill><patternFill><bgColor rgb="FF00FF00"/></patternFill></fill></dxf></dxfs>';
const LEFT = 'fills of more than one colour';

describe('the style table of a written workbook (§18.8.39)', () => {
  const styled = (stylesXml: string, more: XlsxBuilderOptions = {}): SheetDoc =>
    readXlsxToSheetDoc(book({ rows: [['a', { value: 'b', styleIndex: 1 }]], stylesXml, ...more }));

  it('is the one the workbook had, by the names of a transitional file', () => {
    const { first, second, part, losses } = written(styled(NUMBERS + FORMATS + RULE_FORMAT));
    const styles = part('xl/styles.xml');
    expect(styles).toContain('<cellStyle name="Input of ours" xfId="1"/>');
    expect(styles).toContain('<protection locked="0"/>');
    expect(styles).toContain('<gradientFill degree="90">');
    expect(styles).toContain('<border><left style="thin"/><right/></border>');
    expect(second.styles).toEqual(first.styles);
    expect(losses).toEqual([]);
  });

  it('is written from the tree where that has other styles, and tells what goes with it', () => {
    const first = styled(NUMBERS + FORMATS);
    const cellXfs = [...first.styles.cellXfs, { ...first.styles.cellXfs[0]!, fontId: 1 }];
    const { second, part, losses } = written({ ...first, styles: { ...first.styles, cellXfs } });
    expect(second.styles.cellXfs).toHaveLength(3);
    expect(part('xl/styles.xml')).toContain(
      '<cellStyles count="2"><cellStyle name="Normal" xfId="0" builtinId="0"/>' +
        '<cellStyle name="Input of ours" xfId="1"/></cellStyles>',
    );
    expect(second.styles.cellXfs.map((xf) => xf.cellStyle)).toEqual([undefined, 1, undefined]);
    expect(losses.map((l) => l.detail)).toEqual([
      `the workbook also has ${LEFT}; none of it is written`,
    ]);
  });

  it('has a Normal of its own where the styles of the tree have none', () => {
    const first = styled(NUMBERS + FORMATS);
    const xf = { numFmtId: 0, fontId: 1, fillId: 0, borderId: 0 };
    const [plain] = first.styles.cellXfs;
    const cellStyles = ['Ours', 'Ours', 'A_x000D_"<'].map((name) => ({ name, xf }));
    const cellXfs = [{ ...plain!, cellStyle: 1 }, { ...plain!, cellStyle: 7 }, plain!];
    const { part, second } = written({
      ...first,
      styles: { ...first.styles, cellStyles, cellXfs },
    });
    expect(part('xl/styles.xml')).toContain(
      '<cellStyle name="Ours" xfId="1"/><cellStyle name="Ours" xfId="2"/>' +
        '<cellStyle name="A_x005f_x000D_&quot;&lt;" xfId="3"/>' +
        '<cellStyle name="Normal" xfId="0" builtinId="0"/>',
    );
    expect(second.styles.cellStyles?.[2]?.name).toBe('A_x000D_"<');
    expect(second.styles.cellXfs.map((one) => one.cellStyle)).toEqual([1, undefined, undefined]);
  });

  it('is the tree’s where that was changed in its place', () => {
    const first = styled(NUMBERS + FORMATS);
    Object.assign(first.styles.fonts[1]!, { name: 'Verdana' });
    const { second } = written(first);
    expect(second.styles.fonts[1]!.name).toBe('Verdana');
  });

  it('is the workbook’s where the tree is a copy that says the same', () => {
    const { source, resources, themePalette, ...first } = styled(NUMBERS + FORMATS);
    const kept = { ...(source ? { source } : {}), ...(themePalette ? { themePalette } : {}) };
    const { part } = written({ ...structuredClone(first), ...kept, resources });
    expect(part('xl/styles.xml')).toContain('name="Input of ours"');
  });

  it('is the one that was read, whatever has become of the bytes since', () => {
    const bytes = Buffer.from(book({ rows: [['a']], stylesXml: NUMBERS + FORMATS }));
    const first = readXlsxToSheetDoc(bytes);
    bytes.fill(0);
    expect(written(first).part('xl/styles.xml')).toContain('name="Input of ours"');
  });

  it('is not the one of another workbook whose sheets were put in', () => {
    const ours = styled(NUMBERS + FORMATS);
    const theirs = readXlsxToSheetDoc(
      book({
        rows: [['x', 'y', { value: 'z', styleIndex: 2 }]],
        stylesXml:
          '<fonts count="1"><font><sz val="20"/><name val="Verdana"/></font></fonts><fills count="1"><fill><patternFill patternType="none"/></fill></fills><borders count="1"><border/></borders>' +
          `<cellXfs count="3">${'<xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>'.repeat(3)}</cellXfs>`,
      }),
    );
    // Whoever puts two workbooks together numbers the styles and the texts anew.
    const fonts = ours.styles.fonts.length;
    const formats = ours.styles.cellXfs.length;
    const texts = ours.sharedStrings.length;
    const moved = theirs.sheets.map((s) => ({
      ...s,
      name: 'Theirs',
      grid: {
        ...s.grid,
        cells: s.grid.cells.map((c) => ({
          ...c,
          rawValue: String(Number(c.rawValue) + texts),
          styleIndex: (c.styleIndex ?? 0) + formats,
        })),
      },
    }));
    const { second } = written({
      ...ours,
      sheets: [...ours.sheets, ...moved],
      sharedStrings: [...ours.sharedStrings, ...theirs.sharedStrings],
      styles: {
        ...ours.styles,
        fonts: [...ours.styles.fonts, ...theirs.styles.fonts],
        cellXfs: [
          ...ours.styles.cellXfs,
          ...theirs.styles.cellXfs.map((xf) => ({ ...xf, fontId: xf.fontId + fonts })),
        ],
      },
    });
    const text = (sheet: number, cell: number) => {
      const { rawValue, styleIndex = 0 } = second.sheets[sheet]!.grid.cells[cell]!;
      const { fontId } = second.styles.cellXfs[styleIndex]!;
      return [second.sharedStrings[Number(rawValue)], second.styles.fonts[fontId]!.name];
    };
    expect(text(0, 1)).toEqual(['b', 'Arial']);
    expect(text(1, 2)).toEqual(['z', 'Verdana']);
  });

  it('gets the formats of the rules that have theirs in an extension', () => {
    const { second, part } = written(
      styled(NUMBERS + FORMATS + RULE_FORMAT, {
        extLstXml:
          '<extLst><ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:conditionalFormattings><x14:conditionalFormatting xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><x14:cfRule type="expression" priority="1" id="{0000}"><xm:f>A1=1</xm:f><x14:dxf><font><b/></font></x14:dxf></x14:cfRule><xm:sqref>A1</xm:sqref></x14:conditionalFormatting></x14:conditionalFormattings></ext></extLst>',
      }),
    );
    expect(part('xl/styles.xml')).toContain('<dxfs count="2"><dxf><fill>');
    expect(second.styles.dxfs).toHaveLength(2);
  });

  it('holds nothing the standard has no place for', () => {
    const own = FORMATS.replace('<cellXfs count="2">', '<cellXfs count="2" made-by="x">');
    expect(written(styled(NUMBERS + own)).part('xl/styles.xml')).toContain('<cellXfs count="2">');
    const strange = FORMATS.replace('<protection locked="0"/>', '<x:thing xmlns:x="urn:x"/>');
    const { part } = written(styled(NUMBERS + strange));
    expect(part('xl/styles.xml')).not.toContain('thing');
    expect(part('xl/styles.xml')).toContain('<name val="Arial"/>');
  });
});

describe('what a workbook says of itself and the data it carries', () => {
  const APP =
    '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Application>Microsoft Excel</Application><Company>Ours &amp; Sons</Company><Manager>M</Manager></Properties>';
  const CUSTOM =
    '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"><property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="2" name="Case"><vt:lpwstr>17</vt:lpwstr></property></Properties>';
  const PROPS = '<ds:datastoreItem xmlns:ds="urn:ds"/>';
  const carrying = (item: string): Uint8Array =>
    book(
      { rows: [['a']] },
      {
        'docProps/app.xml': APP,
        'docProps/custom.xml': CUSTOM,
        'customXml/item1.xml': item,
        'customXml/itemProps1.xml': PROPS,
        'customXml/_rels/item1.xml.rels': `<Relationships ${RELATIONSHIPS}><Relationship Id="rId1" Type="${OFFICE}/customXmlProps" Target="itemProps1.xml"/><Relationship Id="rId2" Type="${OFFICE}/image" Target="http://elsewhere.example/p.png" TargetMode="External"/></Relationships>`,
        '[Content_Types].xml': (xml) =>
          [
            [
              'docProps/app.xml',
              'application/vnd.openxmlformats-officedocument.extended-properties+xml',
            ],
            [
              'docProps/custom.xml',
              'application/vnd.openxmlformats-officedocument.custom-properties+xml',
            ],
            [
              'customXml/itemProps1.xml',
              'application/vnd.openxmlformats-officedocument.customXmlProperties+xml',
            ],
          ].reduce((all, [name, type]) => contentType(name!, type!)(all), xml),
        '_rels/.rels': (xml) =>
          relationship(
            'rIdA',
            `${OFFICE}/extended-properties`,
            'docProps/app.xml',
          )(relationship('rIdC', `${OFFICE}/custom-properties`, 'docProps/custom.xml')(xml)),
        'xl/_rels/workbook.xml.rels': relationship(
          'rIdD',
          `${OFFICE}/customXml`,
          '../customXml/item1.xml',
        ),
      },
    );

  it('goes back, but for the program that saved it last', () => {
    const { part, losses } = again(carrying('<form/>'));
    expect(part('docProps/app.xml')).toContain(
      '<Company>Ours &amp; Sons</Company><Manager>M</Manager>',
    );
    expect(part('docProps/app.xml')).not.toContain('Excel');
    expect(part('docProps/custom.xml')).toBe(CUSTOM);
    expect(part('customXml/item1.xml')).toBe('<form/>');
    expect(part('customXml/itemProps1.xml')).toBe(PROPS);
    expect(part('xl/_rels/workbook.xml.rels')).toContain('Target="../customXml/item1.xml"');
    expect(losses).toEqual([]);
  });

  const withBase = (base: string) => {
    const parts = unzipSync(carrying('<form/>'));
    parts['docProps/app.xml'] = strToU8(
      APP.replace('</Manager>', `</Manager><HyperlinkBase>${base}</HyperlinkBase>`),
    );
    const { part, losses } = again(zipSync(parts));
    return { app: part('docProps/app.xml'), losses: losses.map((l) => l.detail) };
  };

  it('keeps what its links count from', () => {
    const { app, losses } = withBase('http://ours.example/?a&amp;b');
    expect(app).toContain('<HyperlinkBase>http://ours.example/?a&amp;b</HyperlinkBase>');
    expect(losses).toEqual([]);
  });

  it.each(['javascript:run()//', 'java&#115;cript:run()//'])(
    'has no base that would run something, and tells: %s',
    (base) => {
      const { app, losses } = withBase(base);
      expect(app).not.toContain('HyperlinkBase');
      expect(losses).toEqual([
        'the workbook also has a base its links count from; none of it is written',
      ]);
    },
  );

  it('has no base where that is a blank, as in books of the corpus', () => {
    const { app, losses } = withBase(' ');
    expect(app).not.toContain('HyperlinkBase');
    expect(losses).toEqual([]);
  });

  it('leads nowhere outside the workbook', () => {
    expect(again(carrying('<form/>')).part('customXml/_rels/item1.xml.rels')).not.toContain(
      'elsewhere',
    );
  });

  it.each([
    ['a document type', '<!DOCTYPE form [<!ENTITY e SYSTEM "file:///etc/hosts">]><form>&e;</form>'],
    ['an encoding of its own', '<?xml version="1.0" encoding="UTF-7"?><form/>'],
  ])('is left out with %s, and told of', (_, item) => {
    const { names, losses } = again(carrying(item));
    expect(names.filter((name) => name.startsWith('customXml/'))).toEqual([]);
    expect(losses.map((l) => l.detail)).toEqual([
      'the workbook also has data of other programs; none of it is written',
    ]);
  });
});
