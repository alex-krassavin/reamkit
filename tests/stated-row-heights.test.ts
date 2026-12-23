// ECMA-376 Part 1 §17.4.81 — a row's stated height is without its cells' margins. Measured
// in Word for Mac (our probe trh15): under margins of 8 and 4 a row of at least 50pt stands
// 62pt, one of exactly 50pt 54pt. LibreOffice stands them the same (trm15).

import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import type { PageItem, TextLineItem } from '@/layout/page-doc';
import { Ream } from '@/core/converter/ream';
import { FontRegistry } from '@/core/font';
import { flowRenderOptions } from '@/core/converter/project';
import { writeHtml } from '@/html/html-writer';
import { layoutStyledDocument } from '@/layout/styled-layout';

const FONTS = {
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
  bold: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Bold.ttf')),
};

/** A line of exactly 12pt. */
const line = (text: string): string =>
  '<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="exact"/></w:pPr>' +
  `<w:r><w:rPr><w:sz w:val="20"/></w:rPr><w:t>${text}</w:t></w:r></w:p>`;
const margins = (tag: string, top: number, bottom: number): string =>
  `<w:${tag}><w:top w:w="${top * 20}" w:type="dxa"/><w:bottom w:w="${bottom * 20}" w:type="dxa"/></w:${tag}>`;
interface Cell {
  readonly pr?: string;
  readonly text?: string;
}
const row = (height: number, rule: string, cells: ReadonlyArray<Cell>): string =>
  `<w:tr><w:trPr><w:trHeight w:val="${height * 20}" w:hRule="${rule}"/></w:trPr>` +
  cells
    .map(
      ({ pr = '', text = line('in') }) =>
        `<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/>${pr}</w:tcPr>${text}</w:tc>`,
    )
    .join('') +
  '</w:tr>';
const table = (rows: string, tblPr = '', columns = 2): string =>
  `<w:tbl><w:tblPr><w:tblW w:w="${columns * 2000}" w:type="dxa"/>${tblPr}</w:tblPr><w:tblGrid>` +
  '<w:gridCol w:w="2000"/>'.repeat(columns) +
  `</w:tblGrid>${rows}</w:tbl>`;

const isLine = (item: PageItem): item is TextLineItem => item.type === 'line';
type Profile = 'word' | 'libreoffice';
/** What the first page of a document shows. */
const laid = (body: string, layoutProfile: Profile): ReadonlyArray<PageItem> => {
  const { flow } = Ream.parse(buildDocxFromBody(body));
  return layoutStyledDocument(flow.body, {
    registry: FontRegistry.fromBytes(FONTS),
    ...flowRenderOptions(flow),
    layoutProfile,
  }).pages[0]!.commands;
};
/** How high a table stands between two lines of 12pt. */
const high = (body: string, layoutProfile: Profile = 'word'): number => {
  const items = laid(line('above') + body + line('below'), layoutProfile);
  const at = (text: string): number =>
    items
      .filter(isLine)
      .find((l) => l.line.tokens.some((token) => token.kind === 'text' && token.text === text))!
      .baselineY;
  return Math.abs(at('above') - at('below')) - 12;
};
const M = margins('tcMar', 8, 4);
const lines = (count: number): string => line('in').repeat(count);

describe.each(['word', 'libreoffice'] as const)('a row of a stated height, for %s', (profile) => {
  it('has its cells’ margins on top of a least height', () => {
    const at = (cells: ReadonlyArray<Cell>, tblPr = ''): number =>
      high(table(row(50, 'atLeast', cells), tblPr), profile);
    expect(at([{}, {}])).toBeCloseTo(50, 6);
    expect(at([{ pr: M }, { pr: M }])).toBeCloseTo(62, 6);
    // Of one cell, of two cells one each, and of the table.
    expect(at([{}, { pr: M }])).toBeCloseTo(62, 6);
    expect(at([{ pr: margins('tcMar', 8, 0) }, { pr: margins('tcMar', 0, 4) }])).toBeCloseTo(62, 6);
    expect(at([{}, {}], margins('tblCellMar', 8, 4))).toBeCloseTo(62, 6);
    // The text has the height to itself: four lines leave it, five are 60.
    expect(at([{ pr: M, text: lines(4) }, {}])).toBeCloseTo(62, 6);
    expect(at([{ pr: M, text: lines(5) }, {}])).toBeCloseTo(72, 6);
  });

  it('has the margin under the text alone on top of an exact height', () => {
    const at = (cells: ReadonlyArray<Cell>): number =>
      high(table(row(50, 'exact', cells)), profile);
    expect(at([{}, {}])).toBeCloseTo(50, 6);
    expect(at([{ pr: M }, {}])).toBeCloseTo(54, 6);
    expect(at([{ pr: margins('tcMar', 8, 0) }, {}])).toBeCloseTo(50, 6);
    expect(at([{ pr: M, text: lines(9) }, {}])).toBeCloseTo(54, 6);
  });

  it('has its rules beside both', () => {
    const rule = 'w:val="single" w:sz="24" w:space="0" w:color="000000"';
    const ruled = `<w:tblBorders><w:top ${rule}/><w:bottom ${rule}/></w:tblBorders>`;
    const at = (kind: string, cell: Cell): number =>
      high(table(row(50, kind, [cell, {}]), ruled), profile);
    expect(at('atLeast', {})).toBeCloseTo(56, 6);
    expect(at('atLeast', { pr: M })).toBeCloseTo(68, 6);
    expect(at('exact', {})).toBeCloseTo(53, 6);
    expect(at('exact', { pr: M })).toBeCloseTo(57, 6);
  });

  it('stands a drawing at its cell’s foot by the stated height', () => {
    const emu = (points: number): number => points * 12700;
    const drawing =
      '<w:p><w:r><w:drawing><wp:anchor xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" behindDoc="0" layoutInCell="1">' +
      '<wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH>' +
      '<wp:positionV relativeFrom="margin"><wp:align>bottom</wp:align></wp:positionV>' +
      `<wp:extent cx="${emu(30)}" cy="${emu(20)}"/><wp:wrapSquare wrapText="bothSides"/><wp:docPr id="3" name="Box"/>` +
      '<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">' +
      '<wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:cNvSpPr/><wps:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>' +
      '<a:solidFill><a:srgbClr val="EEEEEE"/></a:solidFill></wps:spPr><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r></w:p>';
    const at = (height: number): number => {
      const items = laid(table(row(height, 'atLeast', [{ pr: M, text: drawing }, {}])), profile);
      return items.find((item) => item.type === 'shape')!.shape.transform[5];
    };
    expect(at(140) - at(100)).toBeCloseTo(40, 6);
  });

  it('goes by the cells that begin in it', () => {
    const wide = margins('tcMar', 20, 20);
    const rows =
      row(20, 'atLeast', [{ pr: `<w:vMerge w:val="restart"/>${M}` }, {}]) +
      row(20, 'atLeast', [{ pr: `<w:vMerge/>${wide}` }, {}]);
    expect(high(table(rows), profile)).toBeCloseTo(52, 6);
  });
});

describe('a row of a stated height in HTML', () => {
  const heightsOf = async (body: string): Promise<ReadonlyArray<string>> => {
    const html = new TextDecoder().decode(
      await Ream.parse(buildDocxFromBody(body)).convert('html'),
    );
    return [...html.matchAll(/<tr style="height:([\d.]+)pt">/gu)].map(([, h]) => h!);
  };

  it('counts the padding a browser counts in it', async () => {
    const around = margins('tblCellMar', 8, 4);
    expect(
      await heightsOf(
        table(row(50, 'atLeast', [{}, { pr: M }]) + row(50, 'exact', [{}, { pr: M }])) +
          line('between') +
          table(row(50, 'atLeast', [{}, {}]), around) +
          line('between') +
          table(row(50, 'atLeast', [{}, {}])),
      ),
    ).toEqual(['62', '54', '62', '50']);
  });

  it('leaves a slide’s row as it is stated, its margins in it', () => {
    const { flow } = Ream.parse(buildDocxFromBody(table(row(50, 'atLeast', [{ pr: M }, {}]))));
    const { bytes } = writeHtml({ ...flow, typesetBy: 'powerpoint' });
    expect(new TextDecoder().decode(bytes)).toContain('<tr style="height:50pt">');
  });

  it('leaves out a cell merged into the one above', async () => {
    const wide = margins('tcMar', 20, 20);
    const rows =
      row(20, 'atLeast', [{ pr: `<w:vMerge w:val="restart"/>${M}` }, {}]) +
      row(20, 'atLeast', [{ pr: `<w:vMerge/>${wide}` }, {}]);
    expect(await heightsOf(table(rows))).toEqual(['32', '20']);
  });
});
