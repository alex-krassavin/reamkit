// How far down a sheet prints under a text box: Excel for Mac prints the rows
// down to the one that holds the box's lowest line, its glyphs' foot and half
// the line more, past the rows the box itself covers. Our probe x8l's box on
// the sheet's last rows runs its fourth line out below it, and Excel prints
// it, where we cut it at the foot of the box's last row (probes x8r, u1–u3,
// v1, v6, w1, pa, pb, f1 measure the reach).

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
 * A text box absolutely anchored at (40, `topPt`), 200 pt wide and 30 tall,
 * its three paragraphs "Line 1" … "Line 3" at 20 pt Calibri running out below
 * it.
 *
 * @param topPt Where its top stands on the sheet.
 */
function textBox(topPt: number): string {
  const emu = (v: number): number => Math.round(v * 12700);
  const paras = [1, 2, 3]
    .map(
      (n) =>
        '<a:p><a:r><a:rPr lang="en-US" sz="2000"><a:latin typeface="Calibri"/></a:rPr>' +
        `<a:t>Line ${String(n)}</a:t></a:r></a:p>`,
    )
    .join('');
  return (
    `<xdr:absoluteAnchor><xdr:pos x="${emu(40)}" y="${emu(topPt)}"/><xdr:ext cx="${emu(200)}" cy="${emu(30)}"/>` +
    '<xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="2" name="TextBox 1"/><xdr:cNvSpPr txBox="1"/></xdr:nvSpPr>' +
    `<xdr:spPr><a:xfrm><a:off x="${emu(40)}" y="${emu(topPt)}"/><a:ext cx="${emu(200)}" cy="${emu(30)}"/></a:xfrm>` +
    '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr>' +
    '<xdr:txBody><a:bodyPr vertOverflow="overflow" wrap="square" rtlCol="0" anchor="t"/><a:lstStyle/>' +
    `${paras}</xdr:txBody></xdr:sp><xdr:clientData/></xdr:absoluteAnchor>`
  );
}

/** The box's lines as laid out, with the window each is seen through. */
function boxLines(rows: number, topPt: number): Array<TextLineItem> {
  const flow = Ream.parse(
    buildXlsx({
      rows: Array.from({ length: rows }, (_, i) => [`r${String(i + 1)}`]),
      sheetShape: { rawAnchorXml: textBox(topPt) },
    }),
  ).flow;
  const laid = layoutStyledDocument(flow.body, {
    registry: FontRegistry.fromBytes(FONTS),
    ...flowRenderOptions(flow),
  });
  return laid.pages
    .flatMap((p) => p.commands)
    .filter((c): c is TextLineItem => c.type === 'line')
    .filter((c) => c.line.tokens.some((t) => 'text' in t && t.text.startsWith('Line')));
}

/** Where a line's glyphs end below the page's top. */
const footOf = (item: TextLineItem): number => item.baselineY + (item.line.metricDescentPt ?? 0);

/** Where the window a line is seen through ends below the page's top. */
const windowFoot = (item: TextLineItem): number =>
  item.window === undefined ? Number.POSITIVE_INFINITY : item.window.y + item.window.height;

describe("a sheet's last rows under a text box whose words run out of it", () => {
  it('print every line of the box, down to the row that holds the last', () => {
    // One cell, and the box over the rows below it: the sheet prints the rows
    // the box covers, and its second and third lines run out below them.
    const lines = boxLines(1, 40);
    expect(lines).toHaveLength(3);
    for (const line of lines) expect(windowFoot(line)).toBeGreaterThanOrEqual(footOf(line));
    // …and half the last line more, on a row's foot.
    const last = lines[2]!;
    const half = (last.line.metricHeightPt ?? 0) / 2;
    expect(windowFoot(last)).toBeGreaterThanOrEqual(footOf(last) + half - 1e-6);
  });

  it('stop at the foot of the page', () => {
    // Fifty rows fill the page, and the box over the last of them runs out
    // past its foot.
    const lines = boxLines(48, 48 * 15 - 40);
    const bottom = 842 - 0.75 * 72;
    for (const line of lines) expect(windowFoot(line)).toBeLessThanOrEqual(bottom + 1e-6);
  });
});
