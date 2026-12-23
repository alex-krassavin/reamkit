// A text wider than its cell runs on over the empty cells beside it, and an
// empty cell keeps its ground and its rules. What Excel does was printed from
// two workbooks of our own (Excel for Mac, 2026-12-23): it runs on over any cell
// that holds nothing, whatever that one is filled or ruled with, draws the fill
// under the words and leaves out every rule they cross, and it stops at the first
// cell that holds something, an empty text included.

import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import {
  blankRec,
  buildXls,
  colInfoRec,
  fontRec,
  labelSstRec,
  mulBlankRec,
  numberRec,
  rowRec,
  xfRec,
} from './fixtures/build-xls';
import { buildXlsx } from './fixtures/build-xlsx';
import type { XlsxCellSpec, XlsxSheetSpec, XlsxValue } from './fixtures/build-xlsx';
import type { Table, TableCell } from '@/core/document-model';
import type { SheetDoc } from '@/core/ir/sheet';
import { FontRegistry } from '@/core/font';
import { Ream } from '@/core/converter/ream';
import { flowRenderOptions } from '@/core/converter/project';
import { projectSheetDoc } from '@/excel/sheet-to-flow';
import { readXlsToSheetDoc } from '@/excel/xls/biff-reader';
import { readXlsxToSheetDoc } from '@/excel/xlsx-reader';
import { layoutStyledDocument } from '@/layout/styled-layout';

const FONTS = {
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Arimo-Regular.ttf')),
};

// cellXfs by name. The rules are red on the text's cell and green beside it.
const XF = {
  plain: 0,
  right: 1,
  centre: 2,
  yellow: 3,
  ruled: 4,
  ruledRight: 5,
  ruledCentre: 6,
  boxed: 7,
  across: 8,
  acrossBoxed: 9,
  acrossWrapped: 10,
  justify: 11,
  fill: 12,
  number: 13,
  distributed: 14,
};
const side = (name: string, rgb: string): string =>
  `<${name} style="thin"><color rgb="FF${rgb}"/></${name}>`;
const box = (rgb: string): string =>
  `<border>${['left', 'right', 'top', 'bottom'].map((s) => side(s, rgb)).join('')}</border>`;
const xf = (o: { fill?: number; border?: number; h?: string; wrap?: boolean; fmt?: number }) =>
  `<xf numFmtId="${o.fmt ?? 0}" fontId="0" fillId="${o.fill ?? 0}" borderId="${o.border ?? 0}" applyNumberFormat="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment${o.h ? ` horizontal="${o.h}"` : ''}${o.wrap ? ' wrapText="1"' : ''}/></xf>`;
const STYLES = `
  <fonts count="1"><font><sz val="11"/><name val="Arial"/></font></fonts>
  <fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FFFFFF00"/></patternFill></fill></fills>
  <borders count="3"><border/>${box('FF0000')}${box('00AA00')}</borders>
  <cellXfs count="15">${[
    xf({}),
    xf({ h: 'right' }),
    xf({ h: 'center' }),
    xf({ fill: 2 }),
    xf({ border: 1 }),
    xf({ border: 1, h: 'right' }),
    xf({ border: 1, h: 'center' }),
    xf({ fill: 2, border: 2 }),
    xf({ h: 'centerContinuous' }),
    xf({ border: 2, h: 'centerContinuous' }),
    xf({ h: 'centerContinuous', wrap: true }),
    xf({ h: 'justify' }),
    xf({ h: 'fill' }),
    xf({ fmt: 4 }),
    xf({ h: 'distributed' }),
  ].join('')}</cellXfs>`;

const LONG = 'Running over the cells';
type Cell = XlsxValue | XlsxCellSpec;
const empty = (styleIndex = 0): XlsxCellSpec => ({ value: null, styleIndex });
const says = (value: XlsxValue, styleIndex = 0): XlsxCellSpec => ({ value, styleIndex });

function book(row: ReadonlyArray<Cell>, more: Partial<XlsxSheetSpec> = {}): SheetDoc {
  // 8 characters a column: LONG takes about two and a half of them.
  const columns = [{ min: 1, max: 7, widthChars: 8 }];
  return readXlsxToSheetDoc(
    buildXlsx({ sheets: [{ name: 'S', rows: [row], columns, ...more }], stylesXml: STYLES }),
  );
}

const PAPER = { textRooms: true };
const cellsOf = (doc: SheetDoc, options: Parameters<typeof projectSheetDoc>[1] = PAPER) => {
  const table = projectSheetDoc(doc, options).body.find((el) => el.kind === 'table');
  return (table as { table: Table }).table.rows[0]!.cells;
};
const textOf = (cell: TableCell): string =>
  cell.content
    .flatMap((el) => (el.kind === 'paragraph' ? el.paragraph.runs : []))
    .map((run) => ('text' in run ? run.text : ''))
    .join('');

interface Drawn {
  readonly lines: ReadonlyArray<{
    text: string;
    from: number;
    to: number;
    clip?: [number, number];
  }>;
  readonly fills: ReadonlyArray<{ x: number; width: number }>;
  /** The upright rules: where each stands and its colour. */
  readonly rules: ReadonlyArray<{ x: number; color: string }>;
  /** The level rules: the columns they run over, and the row they are a side of. */
  readonly level: ReadonlyArray<{ side: string; x: number; width: number; row: number }>;
  readonly pages: number;
}

/** What the page shows, in columns: 0 is the left side of column A. */
function draw(doc: SheetDoc): Drawn {
  const flow = projectSheetDoc(doc, PAPER);
  const laid = layoutStyledDocument(flow.body, {
    registry: FontRegistry.fromBytes(FONTS),
    ...flowRenderOptions(flow),
  });
  const table = flow.body.find((el) => el.kind === 'table') as { table: Table };
  const column = table.table.grid[0]!;
  const left = (flow.sections[0]?.properties ?? flow.section!).margins!.left;
  const at = (x: number): number => (x - left) / column;
  const commands = laid.pages[0]!.commands;
  // The first rule on the page is the head of the first row.
  const head = Math.min(...commands.map((c) => (c.type === 'border' ? c.y : Infinity)));
  return {
    lines: commands.flatMap((c) => {
      if (c.type !== 'line') return [];
      const tokens = c.line.tokens.filter((t) => t.kind === 'text');
      const text = tokens.map((t) => t.text).join('');
      const width = tokens.reduce((sum, t) => sum + t.widthPt, 0);
      const clip = c.clip
        ? { clip: [at(c.clip.x), at(c.clip.x + c.clip.width)] as [number, number] }
        : {};
      return text ? [{ text, from: at(c.originX), to: at(c.originX + width), ...clip }] : [];
    }),
    fills: commands.flatMap((c) =>
      c.type === 'fill' ? [{ x: Math.round(at(c.x)), width: Math.round(c.width / column) }] : [],
    ),
    rules: commands.flatMap((c) =>
      c.type === 'border' && (c.side === 'left' || c.side === 'right')
        ? [{ x: Math.round(at(c.x + (c.side === 'right' ? c.width : 0))), color: c.borderColorHex }]
        : [],
    ),
    level: commands.flatMap((c) => {
      if (c.type !== 'border' || (c.side !== 'top' && c.side !== 'bottom')) return [];
      const row = Math.round((c.y - head) / c.height);
      return [{ side: c.side, x: Math.round(at(c.x)), width: Math.round(c.width / column), row }];
    }),
    pages: laid.pages.length,
  };
}

/** The upright rules as "place colour", in order and without repeats. */
const uprights = (drawn: Drawn): Array<string> => [
  ...new Set(
    [...drawn.rules]
      .sort((a, b) => a.x - b.x)
      .map((r) => `${r.x} ${r.color === 'FF0000' ? 'red' : 'green'}`),
  ),
];

describe('text wider than its cell', () => {
  it('runs on over filled and ruled neighbours, their fill under the words', () => {
    const drawn = draw(
      book([says(LONG, XF.ruled), empty(XF.boxed), empty(XF.boxed), empty(XF.boxed)]),
    );
    const line = drawn.lines[0]!;
    expect(line.text).toBe(LONG);
    expect(line.to).toBeGreaterThan(2);
    expect(line.to).toBeLessThan(3);
    // Nothing of it is cut…
    expect(line.clip![1]).toBeGreaterThanOrEqual(line.to);
    // …and the three neighbours keep their yellow, its own cell has none.
    expect(drawn.fills).toEqual([{ x: 1, width: 3 }]);
  });

  it('leaves out every rule the words cross, and no other', () => {
    const next = [empty(XF.boxed), empty(XF.boxed), empty(XF.boxed)];
    expect(uprights(draw(book([says(LONG, XF.ruled), ...next])))).toEqual([
      '0 red',
      '3 green',
      '4 green',
    ]);
    expect(uprights(draw(book([...next, says(LONG, XF.ruledRight)])))).toEqual([
      '0 green',
      '1 green',
      '4 red',
    ]);
    // Centred, it runs out as far on both sides, over the two edges next to it.
    const both = draw(
      book([empty(XF.boxed), empty(XF.boxed), says(LONG, XF.ruledCentre), ...next.slice(1)]),
    );
    expect(uprights(both)).toEqual(['0 green', '1 green', '4 green', '5 green']);
    expect(both.lines[0]!.from + both.lines[0]!.to).toBeCloseTo(5, 1);
  });

  it('keeps the rules where the words fit after all', () => {
    const drawn = draw(book([says('Running', XF.ruled), empty(XF.boxed)]));
    expect(uprights(drawn).map((r) => r.split(' ')[0])).toEqual(['0', '1', '2']);
  });

  it('stops at the first cell that holds something, an empty text too', () => {
    for (const stop of [says('stop'), says(' '), says('')]) {
      const drawn = draw(book([says(LONG, XF.ruled), empty(XF.boxed), stop, empty(XF.boxed)]));
      expect(drawn.lines[0]!.clip![1]).toBeCloseTo(2, 1);
      // The rule it is stopped at stays.
      expect(uprights(drawn)).toContain('2 green');
      expect(uprights(drawn).some((r) => r.startsWith('1 '))).toBe(false);
    }
  });

  it('stops at a merge, though it is empty', () => {
    const drawn = draw(book([says(LONG), null, null, null], { mergeRefs: ['B1:C1'] }));
    expect(drawn.lines[0]!.clip![1]).toBeCloseTo(1, 1);
  });

  it('does not run on where it wraps, repeats itself or is a number', () => {
    const lines = (style: number): number =>
      draw(book([says(LONG, style), null, null])).lines.length;
    // Justified and distributed text goes in lines, whatever wrapText says.
    expect(lines(XF.justify)).toBeGreaterThan(1);
    expect(lines(XF.distributed)).toBeGreaterThan(1);
    expect(
      cellsOf(book([says(LONG, XF.fill), null, null]))[0]!.properties.textRoom,
    ).toBeUndefined();
    const number = draw(book([null, says(1234567890123, XF.number), null]));
    expect(number.lines[0]!.text).toMatch(/^#+$/);
    expect(number.lines[0]!.from).toBeGreaterThanOrEqual(1);
  });

  it('keeps every sign of a number that is drawn a little wider than it is counted', () => {
    const [, cell] = cellsOf(book([null, says(-109.66797), null]));
    expect(cell!.properties.textRoom).toEqual({ before: 1, after: 0 });
    // …but no rule goes for it.
    const ruled = cellsOf(book([null, says(-109.66797, XF.ruled), null]));
    expect(ruled[1]!.properties.textRoom).toBeUndefined();
  });

  it('leaves the neighbours cells of their own, and the .docx its spans', () => {
    const doc = book([says(LONG), empty(XF.yellow), null, null]);
    const [cell, next] = cellsOf(doc);
    expect(cell!.properties.colSpan).toBeUndefined();
    expect(cell!.properties.textRoom?.before).toBe(0);
    expect(next!.properties.shading?.colorHex).toBe('FFFF00');
    const word = cellsOf(book([says(LONG), null, null, null]), {});
    expect(word[0]!.properties.colSpan).toBe(3);
    expect(word[0]!.properties.textRoom).toBeUndefined();
  });
});

describe('text centred across a selection (§18.18.40 centerContinuous)', () => {
  it('stands in the middle of the empty cells that say the same', () => {
    const drawn = draw(
      book([
        null,
        says('Word', XF.acrossBoxed),
        empty(XF.acrossBoxed),
        empty(XF.acrossBoxed),
        null,
      ]),
    );
    const [line] = drawn.lines;
    expect((line!.from + line!.to) / 2).toBeCloseTo(2.5, 1);
    // No rule stands inside it.
    expect(uprights(drawn)).toEqual(['1 green', '4 green']);
  });

  it('ends at a cell that says otherwise or holds something', () => {
    const middle = (...row: Array<Cell>): number => {
      const line = draw(book(row)).lines[0]!;
      return (line.from + line.to) / 2;
    };
    expect(middle(says('W', XF.across), empty(XF.across), null)).toBeCloseTo(1, 1);
    expect(middle(says('W', XF.across), says('W', XF.across))).toBeCloseTo(0.5, 1);
  });

  it('centres a number across it, and wraps a text in the whole of it', () => {
    const across = (style: number): Array<Cell> => [empty(style), empty(style), empty(style)];
    const number = draw(book([says(1234567890, XF.across), ...across(XF.across)]));
    expect(number.lines[0]!.text).toBe('1234567890');
    expect((number.lines[0]!.from + number.lines[0]!.to) / 2).toBeCloseTo(2, 1);
    const wrapped = draw(
      book([
        says(`${LONG}, on and on, and on again`, XF.acrossWrapped),
        ...across(XF.acrossWrapped),
      ]),
    );
    expect(wrapped.lines).toHaveLength(2);
  });

  it('runs out of it on both sides where it is wider still', () => {
    const drawn = draw(book([null, null, says(LONG, XF.across), empty(XF.across), null, null]));
    expect(drawn.lines[0]!.from).toBeLessThan(2);
    expect(drawn.lines[0]!.to).toBeGreaterThan(4);
    expect(drawn.lines[0]!.from + drawn.lines[0]!.to).toBeCloseTo(6, 1);
  });

  it('lies on the other side in a sheet that reads from the right', () => {
    const cells = cellsOf(
      book([says('Word', XF.across), empty(XF.acrossBoxed), empty(XF.across), says('d')], {
        rightToLeft: true,
      }),
    );
    // Column A is the last cell now; its text is handed to the first of the three.
    expect(cells.map(textOf).filter(Boolean)).toEqual(['d', 'Word']);
    const at = cells.findIndex((c) => textOf(c) === 'Word');
    expect(cells[at]!.properties.textAcross).toBe(2);
    expect(cells[at + 1]!.properties.borders?.top?.colorHex).toBe('00AA00');
    expect(cells[at]!.properties.borders?.top).toBeUndefined();
  });
});

describe('the rule over a merged cell', () => {
  // 45540_form_Header.xlsx: the line to write on under one label ran on under
  // the next, because a merged cell drew the rule above it across all its columns.
  it('stands under the cells that state it alone', () => {
    const drawn = draw(
      book([], {
        rows: [
          ['one', empty(XF.boxed), 'three', 'four'],
          ['under', null, null, null],
        ],
        mergeRefs: ['A2:C2'],
      }),
    );
    expect(drawn.level).toEqual([
      { side: 'top', x: 1, width: 1, row: 0 },
      { side: 'top', x: 1, width: 1, row: 1 },
    ]);
  });

  it('is its own over all its columns, where it states one', () => {
    const drawn = draw(
      book([], {
        rows: [
          ['one', empty(XF.boxed), 'three'],
          [says('under', XF.ruled), empty(XF.ruled), empty(XF.ruled)],
        ],
        mergeRefs: ['A2:C2'],
      }),
    );
    const tops = drawn.level.filter((r) => r.row === 1 && r.side === 'top');
    expect(tops.reduce((sum, r) => sum + r.width, 0)).toBe(3);
  });
});

describe('an HTML page of it', () => {
  const html = async (row: ReadonlyArray<Cell>): Promise<string> => {
    const xlsx = buildXlsx({
      sheets: [{ name: 'S', rows: [row], columns: [{ min: 1, max: 7, widthChars: 8 }] }],
      stylesXml: STYLES,
    });
    return new TextDecoder().decode(await Ream.parse(xlsx).convert('html'));
  };
  const cells = (page: string): Array<string> => page.match(/<td[^]*?<\/td>/g) ?? [];

  it('lets the words out of their cell, and leaves the neighbours theirs', async () => {
    const tds = cells(await html([says(LONG, XF.ruled), empty(XF.boxed), empty(XF.boxed)]));
    expect(tds).toHaveLength(3);
    expect(tds[0]).toContain(LONG);
    expect(tds[0]).toMatch(/^<td[^>]*border-left:/);
    expect(tds[0]).not.toMatch(/^<td[^>]*border-right:/);
    expect(tds[0]).not.toMatch(/^<td[^>]*overflow:hidden/);
    // As far as the empty cells go, and no further.
    expect(tds[0]).toMatch(/<div style="overflow:hidden;margin:0 -\d/);
    expect(tds[1]).toMatch(/^<td[^>]*background[^>]*FFFF00/i);
    expect(tds[1]).not.toMatch(/^<td[^>]*border-left:/);
  });

  it('cuts them at a cell that holds something', async () => {
    const tds = cells(await html([says(LONG, XF.plain), 'stop', null]));
    expect(tds[0]).toMatch(/^<td[^>]*overflow:hidden/);
  });
});

describe('the empty cells of an .xls', () => {
  const ruled = xfRec({
    fill: { pattern: 1, fg: 13 },
    left: { style: 1, colorIndex: 10 },
    bottom: { style: 1, colorIndex: 10 },
  });
  const styles = [
    fontRec({ name: 'Arial', sizePt: 10 }),
    ...Array.from({ length: 16 }, () => xfRec({})),
    ruled,
  ];
  const RULED = 16;
  const read = (records: ReadonlyArray<Uint8Array>): SheetDoc =>
    readXlsToSheetDoc(
      buildXls({ styleRecords: styles, sst: [LONG], sheets: [{ name: 'S', records }] }),
    );

  it('are read with their borders and their fill', () => {
    const doc = read([
      numberRec(0, 0, 1),
      blankRec(0, 1, RULED),
      mulBlankRec(1, 1, [RULED, 0, RULED]),
    ]);
    expect(
      doc.sheets[0]!.grid.cells.map((c) => [c.row, c.column, c.rawValue, c.styleIndex]),
    ).toEqual([
      [0, 0, '1', 0],
      [0, 1, '', RULED],
      [1, 1, '', RULED],
      [1, 2, '', 0],
      [1, 3, '', RULED],
    ]);
    const second = cellsOf(doc)[1]!.properties;
    expect(second.shading?.colorHex).toBe('FFFF00');
    expect(second.borders?.left?.colorHex).toBe('FF0000');
  });

  it('take the format of their row and of their column', () => {
    const doc = read([
      colInfoRec({ first: 1, last: 1, widthChars: 9, ixfe: RULED }),
      // What a column says when it says nothing.
      colInfoRec({ first: 2, last: 2, widthChars: 9, ixfe: 15 }),
      rowRec({ row: 1, heightPt: 15, ixfe: RULED }),
      numberRec(0, 0, 1),
      numberRec(2, 2, 1),
    ]);
    expect(doc.sheets[0]!.grid.columnStyles).toEqual([{ min: 2, max: 2, styleIndex: RULED }]);
    expect(doc.sheets[0]!.grid.rowStyles).toEqual([{ row: 1, styleIndex: RULED }]);
    const table = projectSheetDoc(doc, PAPER).body.find((el) => el.kind === 'table') as {
      table: Table;
    };
    const filled = table.table.rows.map((row) =>
      row.cells.map((c) => (c.properties.shading ? 'x' : '.')).join(''),
    );
    expect(filled).toEqual(['.x.', 'xxx', '.x.']);
  });

  it('do not cut the text beside them', () => {
    const drawn = draw(read([labelSstRec(0, 0, 0), mulBlankRec(0, 1, [RULED, RULED, RULED])]));
    expect(drawn.lines[0]!.text).toBe(LONG);
    expect(drawn.lines[0]!.clip![1]).toBeGreaterThanOrEqual(drawn.lines[0]!.to);
    expect(drawn.fills).toEqual([{ x: 1, width: 3 }]);
  });

  it('go into the .xlsx written from it, and add nothing to its Markdown', async () => {
    const bytes = (blanks: ReadonlyArray<Uint8Array>): Uint8Array =>
      buildXls({
        styleRecords: styles,
        sheets: [{ name: 'S', records: [numberRec(0, 0, 1), numberRec(1, 0, 2), ...blanks] }],
      });
    const blanks = [blankRec(0, 1, RULED), mulBlankRec(2, 0, [RULED, RULED])];
    const again = readXlsxToSheetDoc(await Ream.parse(bytes(blanks)).convert('xlsx'));
    expect(again.sheets[0]!.grid.cells.filter((c) => c.rawValue === '')).toHaveLength(3);
    const md = async (from: Uint8Array): Promise<string> =>
      new TextDecoder().decode(await Ream.parse(from).convert('md'));
    expect(await md(bytes(blanks))).toBe(await md(bytes([])));
  });
});
