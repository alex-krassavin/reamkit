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
  readonly names?: string;
  readonly relationships?: string;
}

function book({ formulas = [], links = [], names = '', relationships = '' }: Book): Uint8Array {
  const parts = unzipSync(buildXlsx({ rows: [[1]] }));
  const edit = (name: string, change: (xml: string) => string): void => {
    parts[name] = strToU8(change(strFromU8(parts[name]!)));
  };
  const cells = formulas.map((f, i) => `<c r="${String.fromCharCode(65 + i)}1">${f}<v>7</v></c>`);
  edit('xl/worksheets/sheet1.xml', (xml) =>
    xml.replace(
      /<sheetData[\s\S]*?<\/sheetData>/,
      `<sheetData><row r="1">${cells.join('')}</row></sheetData>`,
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
      `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${OFFICE}/externalLinkPath" Target="other.xlsx" TargetMode="External"/></Relationships>`,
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
          'links to other programs (DDE, OLE) are never written: 2 link(s), 2 formula(s) that ' +
          'ask for data leave their results, 1 name(s) for them lead nowhere',
      },
    ]);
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
      expect.stringContaining('0 link(s), 3 formula(s)'),
    ]);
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
