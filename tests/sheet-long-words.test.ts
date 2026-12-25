/**
 * A word wider than its line in a shape on a sheet: Excel cuts it after the last character
 * that fits, as PowerPoint does ("two" in the diamond of probe w14 stands as "tw" and "o").
 */
import { describe, expect, it } from 'vitest';

import { buildXlsx } from './fixtures/build-xlsx';
import { FontRegistry, buildTrueType } from '@/core/font';
import { Ream } from '@/core/converter/ream';
import { flowRenderOptions } from '@/core/converter/project';
import { layoutStyledDocument } from '@/layout/styled-layout';

/** Every letter 600 of 1000 wide: 6 pt at 10 pt. */
const REGISTRY = FontRegistry.fromBytes({
  regular: buildTrueType({
    family: 'Even',
    bold: false,
    italic: false,
    postScriptName: 'Even',
    glyphs: [
      { codePoints: [0x20], outline: [], advance: 600 },
      {
        codePoints: Array.from({ length: 26 }, (_, i) => 0x61 + i),
        outline: [
          { op: 'move', x: 0.1, y: 0 },
          { op: 'line', x: 0.5, y: 0 },
          { op: 'line', x: 0.5, y: 0.7 },
          { op: 'close' },
        ],
        advance: 600,
      },
    ],
    kerning: [],
    ascent: 800,
    descent: -200,
    fsType: 0,
  }),
});

const emu = (points: number): string => String(Math.round(points * 12_700));

/** The words of a 10 pt text in a shape of a sheet, so wide and 100 pt high, line by line. */
function linesOf(text: string, shape: string, widthPt: number, body = ''): ReadonlyArray<string> {
  const size = `<a:ext cx="${emu(widthPt)}" cy="${emu(100)}"/>`;
  const { flow } = Ream.parse(
    buildXlsx({
      sheets: [{ name: 'a', rows: [['x']] }],
      sheetShape: {
        rawAnchorXml:
          `<xdr:absoluteAnchor><xdr:pos x="0" y="${emu(40)}"/>${size.replaceAll('a:ext', 'xdr:ext')}` +
          '<xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="2" name="Box"/><xdr:cNvSpPr/></xdr:nvSpPr>' +
          `<xdr:spPr><a:xfrm><a:off x="0" y="${emu(40)}"/>${size}</a:xfrm>` +
          `<a:prstGeom prst="${shape}"><a:avLst/></a:prstGeom></xdr:spPr><xdr:txBody><a:bodyPr>${body}</a:bodyPr>` +
          `<a:lstStyle/><a:p><a:r><a:rPr lang="en-US" sz="1000"/><a:t>${text}</a:t></a:r></a:p></xdr:txBody>` +
          '</xdr:sp><xdr:clientData/></xdr:absoluteAnchor>',
      },
    }),
  );
  const { pages } = layoutStyledDocument(flow.body, {
    ...flowRenderOptions(flow),
    registry: REGISTRY,
  });
  return pages[0]!.commands
    .flatMap((c) => (c.type === 'line' ? [c.line.tokens] : []))
    .map((line) =>
      line
        .map((t) => (t.kind === 'text' ? t.text : ''))
        .join('')
        .trim(),
    )
    .filter((words) => words !== '' && words !== 'x');
}

describe('a word wider than its line in a shape on a sheet', () => {
  it('is cut after the last character that fits, however short it is', () => {
    // The text of a diamond has half its width, less 14.4 pt of insets: 15.6 of 60.
    expect(linesOf('two', 'diamond', 60)).toEqual(['tw', 'o']);
    expect(linesOf('abcdefg', 'rect', 14.4 + 41)).toEqual(['abcdef', 'g']);
  });

  it('stands whole where it fits, and after another on a line of its own', () => {
    expect(linesOf('two', 'diamond', 66)).toEqual(['two']);
    expect(linesOf('ab abcdefg', 'rect', 14.4 + 43)).toEqual(['ab', 'abcdefg']);
  });

  it('is kept whole in a cell that does not wrap', () => {
    const { flow } = Ream.parse(buildXlsx({ rows: [['abcdefghijklmnopqrstuvwxyz']] }));
    const { pages } = layoutStyledDocument(flow.body, {
      ...flowRenderOptions(flow),
      registry: REGISTRY,
    });
    const words = JSON.stringify(pages[0]!.commands);
    expect(words).toContain('abcdefghijklmnopqrstuvwxyz');
  });
});
