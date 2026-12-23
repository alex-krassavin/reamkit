// How much of a number a cell shows goes by the digit of the cell's own font.
// What Excel does was printed from a workbook of our own (Excel for Mac,
// 2026-12-23): one number in fifteen fonts over thirteen widths of column.

import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildXlsx } from './fixtures/build-xlsx';
import type { Table, TableCell } from '@/core/document-model';
import type { FlowDoc } from '@/core/ir/flow';
import { FontRegistry } from '@/core/font';
import { flowRenderOptions } from '@/core/converter/project';
import { numberFormatCode } from '@/core/number-format';
import { projectSheetDoc } from '@/excel/sheet-to-flow';
import { readXlsxToSheetDoc } from '@/excel/xlsx-reader';
import { layoutStyledDocument } from '@/layout/styled-layout';

const FONTS = {
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Arimo-Regular.ttf')),
};

interface Face {
  readonly name: string;
  readonly size: number;
  readonly format?: string;
}

/** One row, a cell per face, each `value` in a column `widthChars` wide. */
function sheet(
  value: number,
  faces: ReadonlyArray<Face>,
  widthChars: number,
  normal = 'Calibri',
  mergeRefs: ReadonlyArray<string> = [],
): FlowDoc {
  const formats = faces.map((f, i) =>
    f.format ? `<numFmt numFmtId="${164 + i}" formatCode="${f.format}"/>` : '',
  );
  const font = (name: string, size: number): string =>
    `<font><sz val="${size}"/><name val="${name}"/></font>`;
  const stylesXml = `
    <numFmts count="${faces.length}">${formats.join('')}</numFmts>
    <fonts count="${faces.length + 1}">${font(normal, 11)}${faces.map((f) => font(f.name, f.size)).join('')}</fonts>
    <fills count="1"><fill><patternFill patternType="none"/></fill></fills>
    <borders count="1"><border/></borders>
    <cellXfs count="${faces.length + 1}"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>${faces
      .map(
        (f, i) =>
          `<xf numFmtId="${f.format ? 164 + i : 0}" fontId="${i + 1}" fillId="0" borderId="0" applyNumberFormat="1" applyFont="1"/>`,
      )
      .join('')}</cellXfs>`;
  const bytes = buildXlsx({
    sheets: [
      {
        name: 'S',
        rows: [faces.map((_, i) => ({ value, styleIndex: i + 1 }))],
        columns: [{ min: 1, max: faces.length, widthChars }],
        mergeRefs: [...mergeRefs],
      },
    ],
    stylesXml,
  });
  return projectSheetDoc(readXlsxToSheetDoc(bytes), { textRooms: true });
}

const cellsOf = (flow: FlowDoc): ReadonlyArray<TableCell> =>
  (flow.body.find((el) => el.kind === 'table') as { table: Table }).table.rows[0]!.cells;
/** What each cell shows: its text, or `#` where that has no room. */
const shows = (flow: FlowDoc): Array<string> =>
  cellsOf(flow).map((cell) =>
    cell.properties.hashOnOverflow
      ? '#'
      : cell.content
          .flatMap((el) => (el.kind === 'paragraph' ? el.paragraph.runs : []))
          .map((run) => ('text' in run ? run.text : ''))
          .join(''),
  );

/** The lines on the page, each with its two ends and those of its cell. */
function drawn(flow: FlowDoc): Array<{ text: string; from: number; to: number }> {
  const laid = layoutStyledDocument(flow.body, {
    registry: FontRegistry.fromBytes(FONTS),
    ...flowRenderOptions(flow),
  });
  const { left } = (flow.sections[0]?.properties ?? flow.section!).margins!;
  return laid.pages[0]!.commands.flatMap((c) => {
    if (c.type !== 'line') return [];
    const tokens = c.line.tokens.filter((t) => t.kind === 'text');
    const width = tokens.reduce((sum, t) => sum + t.widthPt, 0);
    const from = c.originX - left;
    return [{ text: tokens.map((t) => t.text).join(''), from, to: from + width }];
  });
}

describe('a General number', () => {
  it('is counted in the digit of the cell’s own font, in whole pixels', () => {
    // A column of ten digits of Calibri 11, seven pixels each.
    const faces = [
      { name: 'Calibri', size: 11 },
      { name: 'Arial', size: 10 },
      { name: 'Times New Roman', size: 10 },
      { name: 'Arial', size: 14 },
      { name: 'Calibri', size: 20 },
      { name: 'Arial', size: 8 },
    ];
    const [calibri, arial, times, large, larger, small] = shows(sheet(-109.66796875, faces, 10));
    expect(calibri).toBe('-109.66797');
    // Seven pixels too, and so are the digits of Times New Roman 10…
    expect(arial).toBe(calibri);
    expect(times).toBe(calibri);
    // …ten in Arial 14, fourteen in Calibri 20, six in Arial 8.
    expect(large).toBe('-109.67');
    expect(larger).toBe('-110');
    expect(small).toBe('-109.667969');
  });

  it('knows the digit of Courier New', () => {
    // Eight pixels at 10 points, where its size alone says six and a half: 58
    // of them hold six digits and a point.
    expect(shows(sheet(1234.5678901234, [{ name: 'Courier New', size: 10 }], 9))).toEqual([
      '1234.57',
    ]);
  });

  it('is narrowed under a number of its own as well, and with a language', () => {
    const faces = ['General', 'GENERAL', '[$-409]General'].map((format) => ({
      name: 'Calibri',
      size: 11,
      format,
    }));
    expect(shows(sheet(12.9836065573771, faces, 8))).toEqual(['12.9836', '12.9836', '12.9836']);
    expect(shows(sheet(1234567, faces, 2))).toEqual(['#', '#', '#']);
  });

  it('is what those codes stand for', () => {
    const codes = new Map([
      [164, 'General'],
      [165, '[$-409]General'],
      [166, 'General" m"'],
    ]);
    expect(numberFormatCode(164, codes)).toBeUndefined();
    expect(numberFormatCode(165, codes)).toBeUndefined();
    expect(numberFormatCode(166, codes)).toBe('General" m"');
  });
});

describe('a number under a format of its own', () => {
  it('shows as # by the digit of its own font', () => {
    const format = '0.00000';
    const faces = [
      { name: 'Calibri', size: 11, format },
      { name: 'Arial', size: 14, format },
    ];
    expect(shows(sheet(1.23456, faces, 8))).toEqual(['1.23456', '#']);
  });
});

describe('a number its column holds, in a face wider than its own', () => {
  // Nobody has this face: it is drawn in Arimo, whose digits are a sixth wider
  // than the seven pixels it is counted at.
  const face = { name: 'Nonesuch', size: 11 };

  it('is set narrower, and no digit of it is cut', () => {
    const flow = sheet(8.33333333333333, [face, face], 6.25, 'Nonesuch');
    const lines = drawn(flow);
    const column = (flow.body.find((el) => el.kind === 'table') as { table: Table }).table.grid[0]!;
    expect(lines.map((l) => l.text)).toEqual(['8.3333', '8.3333']);
    lines.forEach((line, i) => {
      expect(line.from).toBeGreaterThanOrEqual(i * column - 0.01);
      expect(line.to).toBeLessThanOrEqual((i + 1) * column + 0.01);
    });
  });

  it('is left as wide as it is where it fits', () => {
    const [line] = drawn(sheet(8.3, [face], 6, 'Nonesuch'));
    // Two digits and a point of Arimo at 11 points.
    expect(line!.to - line!.from).toBeCloseTo(11 * (0.556 * 2 + 0.278), 1);
  });

  it('shows as # where its column does not hold it', () => {
    const [line] = drawn(sheet(123456789012, [face], 2, 'Nonesuch'));
    expect(line!.text).toMatch(/^#+$/);
  });
});
