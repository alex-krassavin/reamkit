// What a written workbook is protected against, of an .xlsx and of an .xls: a copy
// that came out open would let anybody change what its author had locked, and would
// show the formulas they had hidden.

import { describe, expect, it } from 'vitest';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';

import { buildXls, numberRec, rec } from './fixtures/build-xls';
import { buildXlsx } from './fixtures/build-xlsx';
import type { Loss } from '@/core/ir';
import type { SheetDoc } from '@/core/ir/sheet';
import { parseWorksheet } from '@/excel/worksheet-parser';
import { protectionXml } from '@/excel/writer/protection-xml';
import { readXlsToSheetDoc } from '@/excel/xls/biff-reader';
import { readXlsxToSheetDoc } from '@/excel/xlsx-reader';
import { writeXlsx } from '@/excel/xlsx-writer';

const SHEET = 'xl/worksheets/sheet1.xml';
const WORKBOOK = 'xl/workbook.xml';

/** A workbook of one sheet with this in one of its parts before `at`. */
function book(part: string, at: string, xml: string, stylesXml?: string): SheetDoc {
  const parts = unzipSync(buildXlsx({ rows: [['a']], ...(stylesXml ? { stylesXml } : {}) }));
  const before = strFromU8(parts[part]!);
  expect(before).toContain(at);
  parts[part] = strToU8(before.replace(at, `${xml}${at}`));
  return readXlsxToSheetDoc(zipSync(parts));
}

interface Written {
  readonly second: SheetDoc;
  readonly losses: ReadonlyArray<Loss>;
  readonly part: (name: string) => string;
}

function written(first: SheetDoc): Written {
  const { bytes, losses } = writeXlsx(first);
  const parts = unzipSync(bytes);
  return {
    second: readXlsxToSheetDoc(bytes),
    losses,
    part: (name) => strFromU8(parts[name] ?? new Uint8Array()),
  };
}

const afterCells = (xml: string): SheetDoc => {
  const parts = unzipSync(buildXlsx({ rows: [['a']] }));
  parts[SHEET] = strToU8(strFromU8(parts[SHEET]!).replace('</sheetData>', `</sheetData>${xml}`));
  return readXlsxToSheetDoc(zipSync(parts));
};

const HASHED =
  'algorithmName="SHA-512" hashValue="aGFzaA==" saltValue="c2FsdA==" spinCount="100000"';

describe('a protected sheet of an .xlsx (§18.3.1.85)', () => {
  it('is protected in the copy, by the same password and with the same freedoms', () => {
    const { part, losses } = written(
      afterCells(
        `<sheetProtection ${HASHED} sheet="1" objects="1" scenarios="1" formatCells="0" selectLockedCells="1" sort="0"/>`,
      ),
    );
    expect(part(SHEET)).toContain(
      `</sheetData><sheetProtection ${HASHED} sheet="1" objects="1" scenarios="1" selectLockedCells="1" formatCells="0" sort="0"/>`,
    );
    expect(losses).toEqual([]);
  });

  it('keeps the sixteen bits of an old password', () => {
    const { part } = written(afterCells('<sheetProtection password="CC3D" sheet="true"/>'));
    expect(part(SHEET)).toContain('<sheetProtection password="CC3D" sheet="1"/>');
  });

  it('stays open where it only says what it would allow', () => {
    const first = afterCells('<sheetProtection autoFilter="0"/>');
    expect(first.sheets[0]!.grid.protection).toMatchObject({ on: false, objects: false });
    expect(written(first).part(SHEET)).toContain('<sheetProtection autoFilter="0"/>');
  });

  it('says nothing where it says what an unprotected sheet does', () => {
    const first = afterCells('<sheetProtection objects="0" scenarios="0"/>');
    expect(first.sheets[0]!.grid.protection).toBeUndefined();
  });

  it('stays protected when what is on it has changed', () => {
    const first = afterCells('<sheetProtection sheet="1"/>');
    const [sheet] = first.sheets;
    const { part } = written({ ...first, sheets: [{ ...sheet!, name: 'Other' }] });
    expect(part(SHEET)).toContain('<sheetProtection sheet="1"/>');
  });

  it('is open once the tree says so', () => {
    const first = afterCells('<sheetProtection sheet="1"/>');
    const { protection: _, ...grid } = first.sheets[0]!.grid;
    const { part } = written({ ...first, sheets: [{ ...first.sheets[0]!, grid }] });
    expect(part(SHEET)).not.toContain('sheetProtection');
  });

  it('keeps the ranges it leaves open (§18.3.1.71), and who may edit them', () => {
    const open =
      `<protectedRange ${HASHED} sqref="A1:B2 D4" name="A &amp; B"/>` +
      '<protectedRange sqref="C3" name="Ours" securityDescriptor="O:WDG:WDD:(A;;CC;;;WD)"/>' +
      '<protectedRange sqref="C4" name="Two"><securityDescriptor>D:(A;;CC;;;WD)</securityDescriptor><securityDescriptor>D:(A;;CC;;;BA)</securityDescriptor></protectedRange>';
    const { part, losses } = written(
      afterCells(`<sheetProtection sheet="1"/><protectedRanges>${open}</protectedRanges>`),
    );
    expect(part(SHEET)).toContain(
      `<sheetProtection sheet="1"/><protectedRanges>${open}</protectedRanges>`,
    );
    expect(losses).toEqual([]);
  });

  it('says it in the words of a chart sheet where it is one (§18.3.1.12)', () => {
    const grid = parseWorksheet(
      strToU8(
        '<chartsheet><sheetProtection password="CC3D" content="1" objects="1"/></chartsheet>',
      ),
    );
    expect(grid.protection).toMatchObject({ on: true, objects: true });
    expect(protectionXml(grid, true)).toBe(
      '<sheetProtection password="CC3D" content="1" objects="1"/>',
    );
  });
});

describe('what a protected sheet does with a cell (§18.8.33)', () => {
  const LOCKS =
    '<fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>' +
    '<fills count="1"><fill><patternFill patternType="none"/></fill></fills>' +
    '<borders count="1"><border/></borders>' +
    '<cellXfs count="3"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>' +
    '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" applyProtection="1"><protection locked="0"/></xf>' +
    '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" applyProtection="1"><protection hidden="1"/></xf>' +
    '</cellXfs>';

  it('is in the tree, and in a style table that is written from it', () => {
    const first = readXlsxToSheetDoc(buildXlsx({ rows: [['a']], stylesXml: LOCKS }));
    expect(first.styles.cellXfs.map((xf) => xf.protection)).toEqual([
      undefined,
      { locked: false },
      { hidden: true },
    ]);
    const { source: _, ...alone } = first;
    const { part, second } = written(alone);
    expect(part('xl/styles.xml')).toContain('applyProtection="1"><protection locked="0"/></xf>');
    expect(part('xl/styles.xml')).toContain('applyProtection="1"><protection hidden="1"/></xf>');
    expect(second.styles.cellXfs).toEqual(first.styles.cellXfs);
  });
});

describe('a protected workbook (§18.2.29)', () => {
  const locked = (xml: string): Written => written(book(WORKBOOK, '<sheets>', xml));

  it('is protected in the copy, by the same password', () => {
    const own =
      '<workbookProtection workbookAlgorithmName="SHA-512" workbookHashValue="aGFzaA==" ' +
      'workbookSaltValue="c2FsdA==" workbookSpinCount="100000" lockStructure="1" lockWindows="1"/>';
    const { part, losses } = locked(own);
    expect(part(WORKBOOK)).toContain(own);
    expect(losses).toEqual([]);
  });

  it('keeps an old password and the characters it was in', () => {
    const { part } = locked(
      '<workbookProtection workbookPassword="CC3D" workbookPasswordCharacterSet="1" lockStructure="1"/>',
    );
    expect(part(WORKBOOK)).toContain(
      '<workbookProtection workbookPassword="CC3D" workbookPasswordCharacterSet="1" lockStructure="1"/>',
    );
  });

  it('is open once the tree says so', () => {
    const { protection, ...open } = book(
      WORKBOOK,
      '<sheets>',
      '<workbookProtection lockStructure="1"/>',
    );
    expect(protection).toEqual({ structure: true, windows: false });
    expect(written(open).part(WORKBOOK)).not.toContain('workbookProtection');
  });

  it('tells of a lock on a history it does not write', () => {
    const { part, losses } = locked('<workbookProtection lockRevision="1"/>');
    expect(part(WORKBOOK)).not.toContain('workbookProtection');
    expect(losses.map((l) => l.detail)).toEqual([
      'the workbook also has a lock on the history of its changes; none of it is written',
    ]);
  });
});

/** Little-endian: a number is two bytes, a pair is its first in as many as its second says. */
const bytes = (...items: ReadonlyArray<number | readonly [number, number]>): Uint8Array =>
  Uint8Array.from(
    items.flatMap((item) => {
      const [value, size] = typeof item === 'number' ? [item, 2] : item;
      return Array.from({ length: size }, (_, i) => Math.floor(value / 256 ** i) % 256);
    }),
  );
const frt = (type: number): ReadonlyArray<number> => [type, 0, 0, 0, 0, 0];

describe('a protected sheet of an .xls', () => {
  const PROTECT = rec(0x0012, bytes(1));
  const PASSWORD = rec(0x0013, bytes(0xca7f));
  // §2.4.112 FeatHdr: what is allowed is a bit that is set, the reverse of an .xlsx.
  const allowing = (bits: number): Uint8Array =>
    rec(0x0867, bytes(...frt(0x0867), 2, [1, 1], [0xffffffff, 4], [bits, 4]));
  // §2.4.111 Feat with FeatProtection.
  const range = (name: string, users: number, verifier: number): Uint8Array =>
    rec(
      0x0868,
      bytes(
        ...([...frt(0x0868), 2, [0, 1], [0, 4], 2, [0, 4], 0] as ReadonlyArray<
          number | readonly [number, number]
        >),
        ...[0, 1, 0, 1, 3, 3, 3, 3],
        [users, 4],
        [verifier, 4],
        name.length,
        [0, 1],
        ...Array.from(name, (c): readonly [number, number] => [c.charCodeAt(0), 1]),
      ),
    );
  const sheetOf = (
    records: ReadonlyArray<Uint8Array>,
    globalRecords: ReadonlyArray<Uint8Array> = [],
  ): SheetDoc =>
    readXlsToSheetDoc(
      buildXls({
        sheets: [{ name: 'S', records: [...records, numberRec(0, 0, 1)] }],
        globalRecords,
      }),
    );

  it('is protected in the .xlsx, by the same password (§2.4.191)', () => {
    const { part, losses } = written(
      sheetOf([PROTECT, rec(0x00dd, bytes(1)), rec(0x0063, bytes(1)), PASSWORD]),
    );
    expect(part(SHEET)).toContain(
      '<sheetProtection password="CA7F" sheet="1" objects="1" scenarios="1"/>',
    );
    expect(losses).toEqual([]);
  });

  it('allows what its header says (§2.4.112), and no more', () => {
    // Formatting cells (4), sorting (0x800), choosing cells that are not locked (0x4000).
    const { part } = written(sheetOf([PROTECT, allowing(0x4804)]));
    expect(part(SHEET)).toContain(
      '<sheetProtection sheet="1" selectLockedCells="1" formatCells="0" sort="0"/>',
    );
    const { part: other } = written(sheetOf([PROTECT], [allowing(0x4404)]));
    expect(other(SHEET)).toContain('<sheetProtection sheet="1" formatCells="0"/>');
  });

  it('leaves open the ranges it does (§2.4.111)', () => {
    const doc = sheetOf([PROTECT, allowing(0x4400), range('Ours', 0, 0), range('Mine', 0, 0xabc)]);
    expect(doc.sheets[0]!.grid.protectedRanges).toEqual([
      { name: 'Ours', places: ['A1:B2', 'D4'] },
      { name: 'Mine', places: ['A1:B2', 'D4'], password: { verifier: '0ABC' } },
    ]);
  });

  it('keeps a range locked whose users it cannot name, and tells of it', () => {
    const doc = sheetOf([PROTECT, range('Theirs', 1, 0)]);
    expect(doc.sheets[0]!.grid.protectedRanges).toBeUndefined();
    expect(written(doc).losses.map((l) => l.detail)).toEqual([
      'the workbook also has ranges that some users can edit in a protected sheet; none of it is written',
    ]);
  });

  it('has cells of its own that are not locked, or hide their formulas (§2.4.353)', () => {
    const xf = (flags: number): Uint8Array =>
      rec(0x00e0, bytes(0, 0, flags, 0, 0, 0, [0, 4], [0, 4]));
    const doc = readXlsToSheetDoc(
      buildXls({
        sheets: [{ name: 'S', records: [numberRec(0, 0, 1)] }],
        styleRecords: [xf(1), xf(0), xf(3)],
      }),
    );
    expect(doc.styles.cellXfs.map(({ protection }) => protection)).toEqual([
      undefined,
      { locked: false },
      { hidden: true },
    ]);
  });

  it('is of a workbook whose structure can be protected too (§2.4.207, §2.4.347)', () => {
    const { part } = written(sheetOf([], [rec(0x0019, bytes(1)), PROTECT, PASSWORD]));
    expect(part(WORKBOOK)).toContain(
      '<workbookProtection workbookPassword="CA7F" lockStructure="1" lockWindows="1"/>',
    );
    const none = sheetOf([], [rec(0x0019, bytes(0)), rec(0x0012, bytes(0)), rec(0x0013, bytes(0))]);
    expect(none.protection).toBeUndefined();
  });

  it('tells what asks not to change the file (§2.4.118, §2.4.350)', () => {
    const details = (record: Uint8Array): ReadonlyArray<string | undefined> =>
      written(sheetOf([], [record])).losses.map((l) => l.detail);
    expect(details(rec(0x005b, bytes(1, 0, 0)))).toEqual([
      'the workbook also has the advice to open it for reading only; none of it is written',
    ]);
    expect(details(rec(0x0086, bytes()))).toEqual([
      'the workbook also has a password for changing it; none of it is written',
    ]);
  });
});
