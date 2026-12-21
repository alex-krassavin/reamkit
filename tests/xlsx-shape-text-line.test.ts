// The line a sheet's text box sets its paragraphs on, as Excel for Mac sets
// it: each face's own `hhea` line, its gap included, where Ream set every
// face 1.2 of its size apart. Measured on our probes x8o (eight faces at 11
// and 20 pt, six paragraphs a box) and x8p (30 paragraphs at 11 pt, to see
// past Excel's 0.96 pt rounding): Calibri 1.2226 of the size, Arial 1.1503,
// Times New Roman 1.1067 — the Times Excel ships states no line gap.

import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildXlsx } from './fixtures/build-xlsx';
import type { TextLineItem } from '@/layout/page-doc';
import { Ream } from '@/core/converter/ream';
import { flowRenderOptions } from '@/core/converter/project';
import { FontRegistry } from '@/core/font';
import { layoutStyledDocument } from '@/layout/styled-layout';

const FONTS = {
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
  bold: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Bold.ttf')),
};

/**
 * A text box absolutely anchored at (40, 40) pt, 200 pt wide and 300 tall,
 * holding three paragraphs "Line 1" … "Line 3" at 20 pt in one face.
 *
 * @param face The face its runs name.
 */
function textBox(face: string): string {
  const emu = (v: number): number => Math.round(v * 12700);
  const paras = [1, 2, 3]
    .map(
      (n) =>
        `<a:p><a:r><a:rPr lang="en-US" sz="2000"><a:latin typeface="${face}"/></a:rPr>` +
        `<a:t>Line ${String(n)}</a:t></a:r></a:p>`,
    )
    .join('');
  return (
    `<xdr:absoluteAnchor><xdr:pos x="${emu(40)}" y="${emu(40)}"/><xdr:ext cx="${emu(200)}" cy="${emu(300)}"/>` +
    '<xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="2" name="TextBox 1"/><xdr:cNvSpPr txBox="1"/></xdr:nvSpPr>' +
    `<xdr:spPr><a:xfrm><a:off x="${emu(40)}" y="${emu(40)}"/><a:ext cx="${emu(200)}" cy="${emu(300)}"/></a:xfrm>` +
    '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr>' +
    '<xdr:txBody><a:bodyPr vertOverflow="clip" wrap="square" rtlCol="0" anchor="t"/><a:lstStyle/>' +
    `${paras}</xdr:txBody></xdr:sp><xdr:clientData/></xdr:absoluteAnchor>`
  );
}

/** The baselines of the box's three lines, top down. */
function baselines(face: string): Array<number> {
  const flow = Ream.parse(
    buildXlsx({
      rows: Array.from({ length: 30 }, (_, i) => [`r${String(i + 1)}`]),
      sheetShape: { rawAnchorXml: textBox(face) },
    }),
  ).flow;
  const laid = layoutStyledDocument(flow.body, {
    registry: FontRegistry.fromBytes(FONTS),
    ...flowRenderOptions(flow),
  });
  return laid.pages
    .flatMap((p) => p.commands)
    .filter((c): c is TextLineItem => c.type === 'line')
    .filter((c) => c.line.tokens.some((t) => 'text' in t && t.text.startsWith('Line')))
    .map((c) => c.baselineY);
}

/** The distance between the box's lines, as a multiple of their size. */
function pitch(face: string): number {
  const ys = baselines(face);
  expect(ys).toHaveLength(3);
  return Math.abs(ys[2]! - ys[0]!) / 2 / 20;
}

describe("a sheet text box's lines", () => {
  it("stand on Calibri's hhea line, gap included", () => {
    // 1950 + 550 of 2048.
    expect(pitch('Calibri')).toBeCloseTo(2500 / 2048, 4);
  });

  it('stand on Arial’s hhea line, its gap of 67 included', () => {
    expect(pitch('Arial')).toBeCloseTo((1854 + 67 + 434) / 2048, 4);
  });

  it('stand on the line of the Times New Roman Excel ships, which has no gap', () => {
    expect(pitch('Times New Roman')).toBeCloseTo((1825 + 443) / 2048, 4);
  });

  it('stand on the drawing face’s own line where the family is not one Excel ships', () => {
    // Roboto, the only face here: hhea 2146 and 555 of 2048, no gap.
    expect(pitch('Nonesuch Sans')).toBeCloseTo((2146 + 555) / 2048, 4);
  });
});
