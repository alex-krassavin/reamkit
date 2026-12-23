// What a written workbook never has: links that ask or start another program (DDE and
// OLE, §18.14), the formulas and names that read them, and macros. Each is told of.

import { describe, expect, it } from 'vitest';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';

import { buildXls, formulaNumberRec, rec } from './fixtures/build-xls';
import { buildXlsx } from './fixtures/build-xlsx';
import type { Loss } from '@/core/ir';
import { ConversionLossError } from '@/core/ir';
import { createConverter } from '@/index';
import { readXlsToSheetDoc } from '@/excel/xls/biff-reader';
import { readXlsxToSheetDoc } from '@/excel/xlsx-reader';
import { writeXlsx } from '@/excel/xlsx-writer';

const MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const OFFICE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const VBA = 'http://schemas.microsoft.com/office/2006/relationships/vbaProject';

const BOOK_LINK = `<externalLink xmlns="${MAIN}" xmlns:r="${OFFICE}"><externalBook r:id="rId1"><sheetNames><sheetName val="S"/></sheetNames></externalBook></externalLink>`;
const DDE_LINK = `<externalLink xmlns="${MAIN}"><ddeLink ddeService="cmd" ddeTopic="/c calc"><ddeItems><ddeItem name="A0" advise="1"/></ddeItems></ddeLink></externalLink>`;
const OLE_LINK = `<x:externalLink xmlns:x="${MAIN}" xmlns:r="${OFFICE}"><x:oleLink r:id="rId1" progId="Package"/></x:externalLink>`;

interface Book {
  /** The formulas of the first row, each with the result 7. */
  readonly formulas?: ReadonlyArray<string>;
  readonly links?: ReadonlyArray<string>;
  /** Where the workbooks of the links stand. */
  readonly target?: string;
  readonly names?: string;
  readonly relationships?: string;
  /** What stands in the sheet after its cells. */
  readonly after?: string;
  readonly chartXml?: string;
}

function book(given: Book): Uint8Array {
  const { formulas = [], links = [], names = '', relationships = '', after = '', chartXml } = given;
  const { target = 'other.xlsx' } = given;
  const sheetChart = chartXml === undefined ? {} : { sheetChart: { chartXml } };
  const parts = unzipSync(buildXlsx({ rows: [[1]], ...sheetChart }));
  const edit = (name: string, change: (xml: string) => string): void => {
    parts[name] = strToU8(change(strFromU8(parts[name]!)));
  };
  const cells = formulas.map((f, i) => `<c r="${String.fromCharCode(65 + i)}1">${f}<v>7</v></c>`);
  edit('xl/worksheets/sheet1.xml', (xml) =>
    xml.replace(
      /<sheetData[\s\S]*?<\/sheetData>/,
      `<sheetData><row r="1">${cells.join('')}</row></sheetData>${after}`,
    ),
  );
  const references = links.map((_, i) => `<externalReference r:id="rIdLink${i}"/>`).join('');
  edit('xl/workbook.xml', (xml) =>
    xml.replace(
      '</sheets>',
      `</sheets>${references && `<externalReferences>${references}</externalReferences>`}` +
        `${names && `<definedNames>${names}</definedNames>`}<calcPr calcId="191029"/>`,
    ),
  );
  links.forEach((link, i) => {
    parts[`xl/externalLinks/externalLink${i + 1}.xml`] = strToU8(link);
    parts[`xl/externalLinks/_rels/externalLink${i + 1}.xml.rels`] = strToU8(
      `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${OFFICE}/externalLinkPath" Target="${target}" TargetMode="External"/></Relationships>`,
    );
  });
  edit('xl/_rels/workbook.xml.rels', (xml) =>
    xml.replace(
      '</Relationships>',
      links
        .map(
          (_, i) =>
            `<Relationship Id="rIdLink${i}" Type="${OFFICE}/externalLink" Target="externalLinks/externalLink${i + 1}.xml"/>`,
        )
        .join('') + `${relationships}</Relationships>`,
    ),
  );
  return zipSync(parts);
}

interface Written {
  readonly losses: ReadonlyArray<Loss>;
  readonly parts: Readonly<Record<string, string>>;
  /** The formulas of the first sheet, or their results where there is none. */
  readonly formulas: ReadonlyArray<string>;
}

function written(bytes: Uint8Array): Written {
  const out = writeXlsx(readXlsxToSheetDoc(bytes));
  const parts = Object.fromEntries(
    Object.entries(unzipSync(out.bytes)).map(([name, data]) => [name, strFromU8(data)]),
  );
  const cells = readXlsxToSheetDoc(out.bytes).sheets[0]!.grid.cells;
  return {
    losses: out.losses,
    parts,
    formulas: cells.map(
      ({ formula, rawValue }) => formula?.text ?? (formula ? 'shared' : rawValue),
    ),
  };
}

const EMPTY = /<externalLink xmlns="[^"]*"\/>$/;

describe('a link of a workbook to another program (§18.14)', () => {
  it('is not written, and the number of the next one stays', () => {
    const { losses, parts, formulas } = written(
      book({
        links: [DDE_LINK, BOOK_LINK, OLE_LINK],
        formulas: [
          "<f>[1]!'A0'</f>",
          '<f>[2]S!A1</f>',
          "<f>SUM([3]!'item',1)</f>",
          '<f>"[1]"&amp;1</f>',
        ],
        names:
          '<definedName name="Far">[1]!\'A0\'</definedName><definedName name="Near">Sheet1!$A$1</definedName>',
      }),
    );
    expect(parts['xl/externalLinks/externalLink1.xml']).toMatch(EMPTY);
    expect(parts['xl/externalLinks/externalLink2.xml']).toBe(BOOK_LINK);
    expect(parts['xl/externalLinks/externalLink3.xml']).toMatch(EMPTY);
    expect(parts['xl/externalLinks/_rels/externalLink3.xml.rels'] ?? '').not.toContain('other');
    expect(Object.values(parts).join('')).not.toMatch(/ddeLink|oleLink|calc"/);
    expect(formulas).toEqual(['7', '[2]S!A1', '7', '"[1]"&1']);
    expect(parts['xl/workbook.xml']).toContain('<definedName name="Far">#REF!</definedName>');
    expect(parts['xl/workbook.xml']).toContain('<definedName name="Near">Sheet1!$A$1<');
    expect(losses).toEqual([
      {
        severity: 'dropped',
        feature: 'formulas',
        detail:
          'what asks another program (DDE, OLE, RTD, CALL) is never written: 2 link(s), ' +
          '2 formula(s) leave their results, 1 name(s) lead nowhere',
      },
    ]);
  });

  it('is not written where the workbook it leads to stands at an address that runs something', () => {
    const { losses, parts, formulas } = written(
      book({ links: [BOOK_LINK], target: 'javascript:run()', formulas: ['<f>[1]S!A1</f>'] }),
    );
    expect(parts['xl/externalLinks/externalLink1.xml']).toMatch(EMPTY);
    expect(Object.values(parts).join('')).not.toContain('javascript');
    expect(formulas).toEqual(['7']);
    expect(losses).toHaveLength(1);
  });

  it('is not written where its part has entities of its own, or cannot be read', () => {
    const hidden = `<!DOCTYPE x [<!ENTITY l '<ddeLink ddeService="cmd" ddeTopic="x"/>'>]><externalLink xmlns="${MAIN}"><externalBook/>&l;</externalLink>`;
    const { parts, losses } = written(book({ links: [hidden, 'no xml'] }));
    expect(parts['xl/externalLinks/externalLink1.xml']).toMatch(EMPTY);
    expect(parts['xl/externalLinks/externalLink2.xml']).toMatch(EMPTY);
    expect(losses[0]?.detail).toContain('2 link(s)');
  });

  it('is not written where a formula spells it out, shared or not', () => {
    const { formulas, losses } = written(
      book({
        formulas: [
          "<f>cmd|'/c calc'!A0</f>",
          '<f t="shared" ref="B1:C1" si="0">1+DDE("cmd";"/c calc";"A0")</f>',
          '<f t="shared" si="0"/>',
          // A bar in a text, a sheet's name and a column's asks nobody.
          `<f>"a|b"&amp;'x|y'!A1&amp;T[a|b]</f>`,
          '<f>AVEDDE(1)</f>',
        ],
      }),
    );
    expect(formulas).toEqual(['7', '7', '7', `"a|b"&'x|y'!A1&T[a|b]`, 'AVEDDE(1)']);
    expect(losses.map((l) => l.detail)).toEqual([
      expect.stringMatching(/is never written: 3 formula\(s\)/),
    ]);
  });

  it('is not written where a function asks one: a server, a library, a database', () => {
    const { formulas, losses } = written(
      book({
        formulas: [
          '<f>RTD("prog.id","","topic")</f>',
          '<f>1+CALL("Kernel32","GetTickCount","J")</f>',
          '<f>REGISTER.ID("Kernel32","GetTickCount")</f>',
          '<f>_xlfn.SQL.REQUEST("DSN=x")</f>',
          '<f>RECALL(1)&amp;"RTD("&amp;My.CALL(2)</f>',
        ],
      }),
    );
    expect(formulas).toEqual(['7', '7', '7', '7', 'RECALL(1)&"RTD("&My.CALL(2)']);
    expect(losses).toEqual([
      expect.objectContaining({ detail: expect.stringMatching(/written: 4 formula\(s\)/) }),
    ]);
  });

  it('is not written where a rule, a validation or a sparkline asks it', () => {
    const rule = (formula: string, more = 'type="expression"'): string =>
      `<cfRule ${more} dxfId="0" priority="1"><formula>${formula}</formula></cfRule>`;
    const bar = (value: string): string =>
      `<cfRule type="dataBar" priority="2"><dataBar><cfvo type="formula" val="${value}"/><cfvo type="max"/><color rgb="FF00FF00"/></dataBar></cfRule>`;
    const list = (formula: string, ref: string): string =>
      `<dataValidation type="list" sqref="${ref}"><formula1>${formula}</formula1></dataValidation>`;
    const sparkline = (range: string): string =>
      `<x14:sparklineGroup><x14:sparklines><x14:sparkline><xm:f>${range}</xm:f><xm:sqref>C1</xm:sqref></x14:sparkline></x14:sparklines></x14:sparklineGroup>`;
    const { parts, losses } = written(
      book({
        formulas: ['<f>1+1</f>'],
        names: '<definedName name="Far">cmd|\'/c calc\'!A0</definedName>',
        after:
          `<conditionalFormatting sqref="A1">${rule("cmd|'/c calc'!A0&gt;1")}${rule('A1&gt;1')}</conditionalFormatting>` +
          `<conditionalFormatting sqref="B1">${rule('Far', 'type="cellIs" operator="equal"')}</conditionalFormatting>` +
          `<conditionalFormatting sqref="C1">${bar('RTD(1)')}${bar('$A$1')}</conditionalFormatting>` +
          `<dataValidations count="2">${list('DDE(&quot;cmd&quot;;&quot;x&quot;;&quot;A0&quot;)', 'A1')}${list('$A$1:$A$9', 'A2')}</dataValidations>` +
          `<extLst><ext uri="{05C60535-1F16-4fd2-B633-F4F36F0B64E0}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:sparklineGroups xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main">${sparkline('Far')}${sparkline('Sheet1!A1:B1')}</x14:sparklineGroups></ext></extLst>`,
      }),
    );
    const sheet = parts['xl/worksheets/sheet1.xml']!;
    expect(sheet.match(/<formula1?>[^<]*|val="\$A\$1"|<xm:f>[^<]*/g)).toEqual([
      '<formula>A1&gt;1',
      'val="$A$1"',
      '<formula1>$A$1:$A$9',
      '<xm:f>Sheet1!A1:B1',
    ]);
    expect(sheet.match(/<conditionalFormatting sqref="\w+"/g)).toHaveLength(2);
    expect(losses.map((l) => l.detail)).toEqual([
      'what asks another program (DDE, OLE, RTD, CALL) is never written: 1 name(s) lead nowhere, ' +
        '3 conditional format(s) are left out, 1 validation(s) are left out, 1 sparkline(s) are left out',
    ]);
  });

  it('is not written where a chart reads it: the numbers it keeps are', () => {
    const c = 'http://schemas.openxmlformats.org/drawingml/2006/chart';
    const cache =
      '<c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="2"/><c:pt idx="0"><c:v>3</c:v></c:pt><c:pt idx="1"><c:v>4</c:v></c:pt></c:numCache>';
    const series = (i: number, ref: string): string =>
      `<c:ser><c:idx val="${i}"/><c:order val="${i}"/><c:val><c:numRef><c:f>${ref}</c:f>${cache}</c:numRef></c:val></c:ser>`;
    const { parts } = written(
      book({
        links: [DDE_LINK],
        names: '<definedName name="Far">[1]!\'A0\'</definedName>',
        chartXml: `<c:chartSpace xmlns:c="${c}"><c:chart><c:plotArea><c:barChart><c:barDir val="col"/><c:grouping val="clustered"/>${series(0, "[1]!'A0'")}${series(1, 'Sheet1!Far')}${series(2, "cmd|'/c calc'!A0")}<c:axId val="1"/><c:axId val="2"/></c:barChart><c:catAx><c:axId val="1"/><c:delete val="0"/><c:crossAx val="2"/></c:catAx><c:valAx><c:axId val="2"/><c:delete val="0"/><c:crossAx val="1"/></c:valAx></c:plotArea></c:chart></c:chartSpace>`,
      }),
    );
    const chart = parts['xl/charts/chart1.xml']!;
    expect(chart).not.toContain('<c:f>');
    expect(chart.match(/<c:numLit>.*?<\/c:numLit>/g)).toHaveLength(3);
  });

  it('makes a strict conversion refuse the workbook', async () => {
    const refused = createConverter().convert(book({ links: [DDE_LINK] }), {
      to: 'xlsx',
      strict: true,
    });
    await expect(refused).rejects.toBeInstanceOf(ConversionLossError);
  });
});

describe('the macros of a workbook', () => {
  const MACROS = { severity: 'dropped', feature: 'macros' };

  it('are not written, nor names for them', () => {
    const { losses, parts } = written(
      book({
        names:
          '<definedName name="Run" function="1" vbProcedure="1">0</definedName>' +
          '<definedName name="Old" xlm="true" hidden="1">Macro1!$A$1</definedName>' +
          '<definedName name="Kept" function="false" vbProcedure="false">Sheet1!$A$1</definedName>',
      }),
    );
    expect(losses).toEqual([expect.objectContaining(MACROS)]);
    expect(parts['xl/workbook.xml']?.match(/<definedName [^>]*>/g)).toEqual([
      '<definedName name="Kept">',
    ]);
  });

  it('are not called by a name, and what reads the name keeps its result (Excel 4.0)', () => {
    const { losses, parts, formulas } = written(
      book({
        names:
          '<definedName name="Colour">GET.CELL(63,Sheet1!$A1)</definedName>' +
          '<definedName name="Shade">Colour+1</definedName>' +
          '<definedName name="Rate" localSheetId="0">EVALUATE("1+1")</definedName>' +
          '<definedName name="Rate">Sheet1!$A$9</definedName>' +
          '<definedName name="Files">_xlfn.LAMBDA(x,x)</definedName>' +
          '<definedName name="Said">Files(1)&amp;"GET.CELL("&amp;TARGET.CELL(1)</definedName>',
        formulas: ['<f>Shade*2</f>', '<f>Colour!A1</f>', '<f>"Colour"&amp;Said</f>'],
      }),
    );
    const names = [...parts['xl/workbook.xml']!.matchAll(/<definedName ([^>]*)>([^<]*)</g)];
    expect(names.map(([, name, value]) => `${name} ${value}`)).toEqual([
      'name="Colour" #REF!',
      'name="Shade" #REF!',
      'name="Rate" localSheetId="0" #REF!',
      'name="Rate" Sheet1!$A$9',
      'name="Files" _xlfn.LAMBDA(x,x)',
      'name="Said" Files(1)&amp;"GET.CELL("&amp;TARGET.CELL(1)',
    ]);
    expect(formulas).toEqual(['7', 'Colour!A1', '"Colour"&Said']);
    expect(losses).toEqual([
      {
        ...MACROS,
        detail:
          "functions of Excel 4.0's macros are never written: 1 formula(s) leave their results, " +
          '3 name(s) lead nowhere',
      },
    ]);
  });

  it('are told of where the workbook has a project', () => {
    const project = `<Relationship Id="rIdVba" Type="${VBA}" Target="vbaProject.bin"/>`;
    const { losses, parts } = written(book({ relationships: project }));
    expect(losses).toEqual([expect.objectContaining(MACROS)]);
    expect(Object.values(parts).join('')).not.toContain('vbaProject');
    expect(written(book({})).losses).toEqual([]);
  });

  it('are told of in an .xls ([MS-XLS] §2.4.187 ObProj)', () => {
    const cells = [formulaNumberRec(0, 0, 2)];
    const plain = readXlsToSheetDoc(buildXls({ sheets: [{ name: 'S', records: cells }] }));
    const macros = readXlsToSheetDoc(
      buildXls({
        sheets: [{ name: 'S', records: cells }],
        globalRecords: [rec(0x00d3, new Uint8Array())],
      }),
    );
    expect([plain.macros, macros.macros]).toEqual([undefined, true]);
  });
});
