// Which line a workbook's font draws under its letters: read from both kinds of file, drawn,
// and in an .xlsx written from either (§18.18.82 ST_UnderlineValues; [MS-XLS] §2.4.122).
// Where the lines of accounts stand is what Excel for Mac printed of our probe s15.

import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildXls, fontRec, labelSstRec, xfRec } from './fixtures/build-xls';
import { buildXlsx } from './fixtures/build-xlsx';
import type { XlsxBuilderOptions } from './fixtures/build-xlsx';
import type { BodyElement } from '@/core/document-model';
import type { Loss } from '@/core/ir/loss';
import type { SheetDoc } from '@/core/ir/sheet';
import type { ProjectSheetOptions } from '@/excel/sheet-to-flow';

import { FontRegistry } from '@/core/font';
import { flowRenderOptions } from '@/core/converter/project';
import { layoutStyledDocument } from '@/layout/styled-layout';
import { letterRules } from '@/layout/letter-rules';
import { projectSheetDoc } from '@/excel/sheet-to-flow';
import { buildHeaderFooterContent } from '@/excel/header-footer';
import { readXlsToSheetDoc } from '@/excel/xls/biff-reader';
import { readXlsxToSheetDoc } from '@/excel/xlsx-reader';
import { writeXlsx } from '@/excel/xlsx-writer';

const KINDS = [
  { u: '<u/>', uls: 1, font: { underline: true }, drawn: 'single' },
  { u: '<u val="double"/>', uls: 2, font: { underlineStyle: 'double' }, drawn: 'double' },
  {
    u: '<u val="singleAccounting"/>',
    uls: 0x21,
    font: { underlineStyle: 'singleAccounting' },
    drawn: 'single',
  },
  {
    u: '<u val="doubleAccounting"/>',
    uls: 0x22,
    font: { underlineStyle: 'doubleAccounting' },
    drawn: 'double',
  },
  { u: '<u val="none"/>', uls: 0, font: {}, drawn: 'none' },
] as const;

const ofXlsx = (u: string): SheetDoc =>
  readXlsxToSheetDoc(
    buildXlsx({
      rows: [[{ value: 'x', styleIndex: 1 }]],
      stylesXml: `<fonts count="2"><font><sz val="11"/></font><font>${u}<sz val="11"/></font></fonts><fills count="1"><fill/></fills><borders count="1"><border/></borders><cellXfs count="2"><xf fontId="0"/><xf fontId="1" applyFont="1"/></cellXfs>`,
    }),
  );
const ofXls = (uls: number): SheetDoc => {
  const font = fontRec({ name: 'Arial' }).slice();
  font[4 + 10] = uls;
  return readXlsToSheetDoc(
    buildXls({
      sheets: [{ name: 'S', records: [labelSstRec(0, 0, 0, 1)] }],
      sst: ['x'],
      styleRecords: [fontRec({ name: 'Arial' }), font, xfRec({}), xfRec({ fontId: 1 })],
    }),
  );
};

/** The lines under the runs of the first table. */
const drawn = (
  doc: SheetDoc,
  options: ProjectSheetOptions = {},
): ReadonlyArray<string | undefined> => {
  const table = projectSheetDoc(doc, options).body.find(({ kind }) => kind === 'table');
  const inCells = (blocks: ReadonlyArray<BodyElement>): ReadonlyArray<string | undefined> =>
    blocks.flatMap((b) =>
      b.kind === 'paragraph' ? b.paragraph.runs.map((r) => r.properties.underline) : [],
    );
  return table?.kind === 'table'
    ? table.table.rows.flatMap((r) => r.cells.flatMap((c) => inCells(c.content)))
    : [];
};
const fontOf = (doc: SheetDoc): object | undefined => {
  const [cell] = doc.sheets[0]!.grid.cells;
  return doc.styles.fonts[doc.styles.cellXfs[cell!.styleIndex ?? 0]!.fontId];
};

describe('the kinds of underline of a cell', () => {
  it.each(KINDS)('$u is read, drawn and written again', ({ u, uls, font, drawn: line }) => {
    for (const doc of [ofXlsx(u), ofXls(uls)]) {
      const { source: _, ...withoutSource } = doc;
      const again = readXlsxToSheetDoc(writeXlsx(withoutSource).bytes);
      for (const one of [doc, again]) {
        expect(drawn(one, { byLibreOffice: true })).toEqual([line]);
        expect(fontOf(one)).toMatchObject(font);
      }
    }
  });

  it('those of accounts are told where they are drawn as plain ones', () => {
    const told = (u: string, options: ProjectSheetOptions = {}): ReadonlyArray<string> => {
      const losses: Array<Loss> = [];
      drawn(ofXlsx(u), { ...options, losses });
      return losses.map(({ detail }) => detail);
    };
    const plain = [
      'an underline of accounts is drawn as a plain one: close under the letters and no wider than they are',
    ];
    expect(told('<u val="doubleAccounting"/>')).toEqual([]);
    expect(told('<u val="doubleAccounting"/>', { byLibreOffice: true })).toEqual(plain);
    expect(told('<u val="doubleAccounting"/>', { screen: true })).toEqual(plain);
    expect(told('<u val="double"/>', { screen: true })).toEqual([]);
  });
});

describe('the lines of accounts on a page', () => {
  const REGULAR = new Uint8Array(readFileSync('tests/fixtures/fonts/Arimo-Regular.ttf'));
  const ACCOUNTS = 41;
  const font = (u: string, size = 10): string =>
    `<font>${u}<sz val="${size}"/><name val="Arial"/></font>`;
  const xf = (fontId: number, more = ''): string =>
    `<xf fontId="${fontId}" applyFont="1" applyAlignment="1">${more}</xf>`;
  const single = '<u val="singleAccounting"/>';
  const [PLAIN, ONE, TWO, BIG, INDENTED, AMOUNT] = [0, 1, 2, 3, 4, 5];
  const stylesXml =
    `<numFmts count="1"><numFmt numFmtId="${ACCOUNTS + 200}" formatCode="_(* #,##0_)"/></numFmts>` +
    `<fonts count="4">${font('')}${font(single)}${font('<u val="doubleAccounting"/>')}${font(single, 20)}</fonts>` +
    '<fills count="1"><fill/></fills><borders count="1"><border/></borders>' +
    `<cellXfs count="6">${[0, 1, 2, 3].map((id) => xf(id)).join('')}` +
    `${xf(1, '<alignment horizontal="left" indent="2"/>')}` +
    `<xf numFmtId="${ACCOUNTS + 200}" fontId="1" applyNumberFormat="1" applyFont="1"/></cellXfs>`;

  /** The words of a page and the lines under them, from the top, in points. */
  const pageOf = (
    rows: NonNullable<XlsxBuilderOptions['rows']>,
  ): ReadonlyArray<ReadonlyArray<unknown>> => {
    const doc = readXlsxToSheetDoc(
      buildXlsx({ rows, columns: [{ min: 1, max: 4, widthChars: 13 }], stylesXml }),
    );
    const flow = projectSheetDoc(doc, { textRooms: true });
    const { pages } = layoutStyledDocument(flow.body, {
      ...flowRenderOptions(flow),
      registry: FontRegistry.fromBytes({ regular: REGULAR }),
    });
    const near = (n: number): number => Math.round(n);
    return pages[0]!.commands.flatMap((item): Array<ReadonlyArray<unknown>> => {
      if (item.type === 'border') {
        const top = item.y - item.borderSizePt / 2;
        return [['rule', near(item.x), near(item.width), near(top), item.borderSizePt]];
      }
      if (item.type !== 'line') return [];
      return item.line.tokens.flatMap((tok) => {
        if (tok.kind !== 'text') return [];
        const under = letterRules(item.line, tok).under.map((rule) => [
          near(item.baselineY + rule.topPt),
          rule.depthPt,
        ]);
        return [[tok.text, near(item.baselineY), ...under]];
      });
    });
  };
  /** How far under the words of a page its lines are, and how wide. */
  const rulesOf = (page: ReturnType<typeof pageOf>): ReadonlyArray<ReadonlyArray<unknown>> => {
    const base = page.find(([word]) => word !== 'rule')![1] as number;
    return page.flatMap(([word, x, width, top, depth]) =>
      word === 'rule' ? [[x, width, (top as number) - base, depth]] : [],
    );
  };

  it('go across the cell under a text, once, where its letters end', () => {
    const [LEFT, WIDTH] = [52, 65];
    expect(rulesOf(pageOf([[{ value: 'Qg', styleIndex: ONE }]]))).toEqual([[LEFT, WIDTH, 2, 1]]);
    expect(rulesOf(pageOf([[{ value: 'Qg', styleIndex: TWO }]]))).toEqual([
      [LEFT, WIDTH, 2, 1],
      [LEFT, WIDTH, 4, 1],
    ]);
    expect(rulesOf(pageOf([[{ value: 'Qg', styleIndex: BIG }]]))).toEqual([[LEFT, WIDTH, 4, 1]]);
    expect(rulesOf(pageOf([[{ value: 'Qg', styleIndex: INDENTED }]]))).toEqual([
      [LEFT, WIDTH, 2, 1],
    ]);
  });

  it('are no wider than a number, without the blanks of its format', () => {
    const page = pageOf([[{ value: 1234, styleIndex: AMOUNT }]]);
    const words = page.filter(([word]) => word !== 'rule');
    expect(rulesOf(page)).toEqual([]);
    expect(
      words.filter((word) => word.length > 2 && `${word[0]}`.trim() !== '').map(([word]) => word),
    ).toEqual(['1,234']);
    const [, base, rule] = words.find(([word]) => word === '1,234')!;
    expect(rule).toEqual([(base as number) + 2, 1]);
  });

  it('share the properties of their cells, and take none from the cells of other rows', () => {
    // The style cascade remembers by the object: a copy for each cell, equal or not, made
    // bug62181.xlsx with its 400,000 cells too large for 512 MB.
    const styled = (styleIndex: number): Array<{ value: string | number; styleIndex: number }> => [
      { value: 'x', styleIndex },
      { value: 7, styleIndex },
    ];
    const doc = readXlsxToSheetDoc(
      buildXlsx({
        rows: [styled(0), styled(0), styled(1), styled(1)],
        stylesXml:
          '<fonts count="2"><font><sz val="11"/></font><font><u val="singleAccounting"/><sz val="11"/></font></fonts><fills count="1"><fill/></fills><borders count="1"><border/></borders><cellXfs count="2"><xf fontId="0"/><xf fontId="1" applyFont="1"/></cellXfs>',
      }),
    );
    const rows = projectSheetDoc(doc).body.flatMap((block) =>
      block.kind === 'table' ? block.table.rows : [],
    );
    const looks = rows.map((row) =>
      row.cells.map(({ content: [block] }) => {
        const { properties, runs } = block?.kind === 'paragraph' ? block.paragraph : { runs: [] };
        return [properties, runs[0]?.properties];
      }),
    );
    for (const [one, other] of [
      [0, 1],
      [2, 3],
    ] as const) {
      for (const cell of [0, 1]) {
        expect(looks[one]![cell]![0]).toBeDefined();
        expect(looks[one]![cell]![0]).toBe(looks[other]![cell]![0]);
        expect(looks[one]![cell]![1]).toBe(looks[other]![cell]![1]);
      }
    }
    expect(looks[2]![0]![0]).toEqual({ ...looks[0]![0]![0], spacingAfter: 3 });
  });

  it('make their row three points taller, and its words stand on one baseline', () => {
    const rows = (style: number): NonNullable<XlsxBuilderOptions['rows']> => [
      [
        { value: 'a', styleIndex: style },
        { value: 'b', styleIndex: PLAIN },
      ],
      [{ value: 'c', styleIndex: PLAIN }],
    ];
    const bases = (style: number): Record<string, number> =>
      Object.fromEntries(pageOf(rows(style)).map(([word, base]) => [word, base as number]));
    const [plain, ruled] = [bases(PLAIN), bases(ONE)];
    expect(ruled['a']).toBe(ruled['b']);
    expect(ruled['a']).toBe(plain['a']);
    expect(ruled['c']! - plain['c']!).toBe(3);
  });
});

describe('the letters of a header or footer', () => {
  const runs = (text: string, byLibreOffice = false): ReadonlyArray<unknown> =>
    buildHeaderFooterContent(text, 'S', { byLibreOffice }).flatMap((el) =>
      el.kind === 'paragraph'
        ? el.paragraph.runs.map((r) => [r.text, r.properties.underline, r.properties.verticalAlign])
        : [],
    );

  it('have two lines under them, one, or none', () => {
    const abcd = (...lines: ReadonlyArray<string | undefined>): ReadonlyArray<unknown> =>
      lines.map((line, i) => ['abcd'[i], line, undefined]);
    expect(runs('&Ca&Ub&Ec&Ed')).toEqual(abcd(undefined, 'single', 'double', undefined));
    expect(runs('&Ca&Eb&Uc&Ud')).toEqual(abcd(undefined, 'double', undefined, 'single'));
    expect(runs('&Ca&Eb&Uc&Ud', true)).toEqual(abcd(undefined, 'double', 'single', undefined));
  });

  it('are raised and lowered, until the code comes again or the part ends', () => {
    expect(runs('&Cm&X2&X and H&Y2&RO')).toEqual([
      ['\t', undefined, undefined],
      ['m', undefined, undefined],
      ['2', undefined, 'superscript'],
      [' and H', undefined, undefined],
      ['2', undefined, 'subscript'],
      ['\t', undefined, undefined],
      ['O', undefined, undefined],
    ]);
  });
});
