// A DrawingML run's underline as Excel for Mac draws a text box's (our probe
// x8y): each §20.1.10.82 ST_TextUnderlineType kind its own rule — `dbl` two,
// `heavy` a heavier one, `dashLongHeavy` a heavy long dash seven weights on
// and four off, the dot-dash kinds three, two, one and two — in the colour of
// `a:uFill` (§21.1.2.3.12) where it has one, the text's under `a:uFillTx`.
// We drew every kind as one plain rule in the text's colour, so
// underlineColor.xlsx's red double rules under blue words were single blue
// ones and its heavy long dash a hairline.

import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildXlsx } from './fixtures/build-xlsx';
import type { TextToken } from '@/layout/page-doc';
import { Ream } from '@/core/converter/ream';
import { convertXlsxToPdfSync } from '@/core/converter';
import { flowRenderOptions } from '@/core/converter/project';
import { FontRegistry, parseTtf } from '@/core/font';
import { layoutStyledDocument } from '@/layout/styled-layout';

const FONTS = {
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
  bold: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Bold.ttf')),
};

const RED_FILL = '<a:uFill><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:uFill>';

/**
 * A sheet whose one text box holds a paragraph per run, each its word "Kind"
 * at 20 pt in 1F4E79, underlined as `u` says.
 *
 * @param runs Each run's `u` and what else its `a:rPr` holds.
 */
function sheet(runs: ReadonlyArray<{ u: string; extra?: string }>): Uint8Array {
  const emu = (v: number): number => Math.round(v * 12700);
  const paras = runs
    .map(
      ({ u, extra }) =>
        `<a:p><a:r><a:rPr lang="en-US" sz="2000" u="${u}"><a:solidFill><a:srgbClr val="1F4E79"/></a:solidFill>` +
        `${extra ?? ''}</a:rPr><a:t>Kind ${u}</a:t></a:r></a:p>`,
    )
    .join('');
  const anchor =
    `<xdr:absoluteAnchor><xdr:pos x="${emu(20)}" y="${emu(20)}"/><xdr:ext cx="${emu(300)}" cy="${emu(400)}"/>` +
    '<xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="2" name="TextBox 1"/><xdr:cNvSpPr txBox="1"/></xdr:nvSpPr>' +
    `<xdr:spPr><a:xfrm><a:off x="${emu(20)}" y="${emu(20)}"/><a:ext cx="${emu(300)}" cy="${emu(400)}"/></a:xfrm>` +
    '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr>' +
    '<xdr:txBody><a:bodyPr vertOverflow="overflow" wrap="square" rtlCol="0" anchor="t"/><a:lstStyle/>' +
    `${paras}</xdr:txBody></xdr:sp><xdr:clientData/></xdr:absoluteAnchor>`;
  return buildXlsx({ rows: [['x']], sheetShape: { rawAnchorXml: anchor } });
}

/** The run of each underlined word, by the kind its text names. */
function runsByKind(xlsx: Uint8Array): Map<string, TextToken['resolvedRun']> {
  const flow = Ream.parse(xlsx).flow;
  const laid = layoutStyledDocument(flow.body, {
    registry: FontRegistry.fromBytes(FONTS),
    ...flowRenderOptions(flow),
  });
  const out = new Map<string, TextToken['resolvedRun']>();
  for (const item of laid.pages.flatMap((p) => p.commands)) {
    if (item.type !== 'line') continue;
    const tokens = item.line.tokens.filter((t): t is TextToken => t.kind === 'text');
    const label = tokens.map((t) => t.text).join('');
    const m = /^Kind (\w+)$/u.exec(label);
    if (m) out.set(m[1]!, tokens[0]!.resolvedRun);
  }
  return out;
}

describe("a sheet's text box underlined in DrawingML", () => {
  it('draws each kind as its own rule', () => {
    const kinds = [
      'sng',
      'words',
      'dbl',
      'heavy',
      'dotted',
      'dashLong',
      'dashLongHeavy',
      'dotDash',
      'dotDashHeavy',
      'dotDotDash',
      'dotDotDashHeavy',
      'wavy',
      'wavyHeavy',
      'wavyDbl',
    ];
    const runs = runsByKind(sheet(kinds.map((u) => ({ u }))));
    expect(Object.fromEntries(kinds.map((u) => [u, runs.get(u)?.underline]))).toEqual({
      sng: 'single',
      words: 'single',
      dbl: 'double',
      heavy: 'thick',
      dotted: 'dotted',
      dashLong: 'dashLong',
      dashLongHeavy: 'dashLongHeavy',
      dotDash: 'dotDash',
      dotDashHeavy: 'dashDotHeavy',
      dotDotDash: 'dotDotDash',
      dotDotDashHeavy: 'dashDotDotHeavy',
      wavy: 'wave',
      wavyHeavy: 'wavyHeavy',
      wavyDbl: 'wavyDouble',
    });
  });

  it("rules in a:uFill's colour, and in the text's under a:uFillTx", () => {
    const runs = runsByKind(
      sheet([
        { u: 'dbl', extra: RED_FILL },
        { u: 'heavy', extra: '<a:uFillTx/>' },
      ]),
    );
    expect(runs.get('dbl')?.underlineColorHex).toBe('FF0000');
    expect(runs.get('heavy')?.underlineColorHex).toBeUndefined();
    expect(runs.get('heavy')?.colorHex).toBe('1F4E79');
  });

  it('draws a heavy long dash in pieces, seven plain depths long and four apart, in red', () => {
    const pdf = new TextDecoder('latin1').decode(
      convertXlsxToPdfSync(sheet([{ u: 'dashLongHeavy', extra: RED_FILL }]), { fonts: FONTS }),
    );
    const pieces = /1 0 0 rg\n((?:[\d. ]+ m [\d. l]+ h ?)+)f/u.exec(pdf);
    const [first, second] = pieces![1]!
      .split('h')
      .slice(0, 2)
      .map((piece) => piece.match(/[\d.]+/gu)!.map(Number));
    const { underline, unitsPerEm } = parseTtf(FONTS.regular);
    const plain = (20 * underline!.thickness) / unitsPerEm;
    const [left, top, right, , , bottom] = first!;
    expect(right! - left!).toBeCloseTo(7 * plain, 1);
    expect(second![0]! - right!).toBeCloseTo(4 * plain, 1);
    // As deep as one and a half plain ones.
    expect(top! - bottom!).toBeCloseTo(1.5 * plain, 1);
  });
});
