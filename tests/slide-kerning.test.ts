/**
 * §21.1.2.3.9 `kern` on a slide: a run is kerned from the size it, or a style
 * under it, names, and not at all where none is named. Every pair of the face
 * counts, wherever its GPOS keeps it, one with a blank included.
 */
import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import { buildPpt } from './fixtures/build-ppt';
import { buildPptx } from './fixtures/build-pptx';
import type { BuiltFace } from '@/core/font';
import type { LayoutProfile } from '@/layout/styled-layout';
import type { Line, TextLineItem } from '@/layout/page-doc';
import { FontRegistry, buildTrueType, createFontMeasure, parseTtf } from '@/core/font';
import { kerningScript, pairKerning } from '@/core/font/pair-kerning';
import { Ream } from '@/core/converter/ream';
import { flowRenderOptions } from '@/core/converter/project';
import { PdfFile } from '@/pdf-reader/document';
import { extractPageText } from '@/pdf-reader/text';
import { layoutStyledDocument } from '@/layout/styled-layout';

const BAR: BuiltFace['glyphs'][number]['outline'] = [
  { op: 'move', x: 0.1, y: 0 },
  { op: 'line', x: 0.5, y: 0 },
  { op: 'line', x: 0.5, y: 0.7 },
  { op: 'close' },
];

/** A and V 600 wide, 100 nearer each other side by side; a blank 40 nearer an A. */
const PLAIN = buildTrueType({
  family: 'Pairs',
  bold: false,
  italic: false,
  postScriptName: 'Pairs',
  glyphs: [
    { codePoints: [0x20], outline: [], advance: 250 },
    { codePoints: [0x41], outline: BAR, advance: 600 },
    { codePoints: [0x56], outline: BAR, advance: 600 },
  ],
  kerning: [
    { left: 0x41, right: 0x56, value: -100 },
    { left: 0x56, right: 0x41, value: -100 },
    { left: 0x56, right: 0x20, value: -30 },
    { left: 0x20, right: 0x41, value: -40 },
  ],
  ascent: 800,
  descent: -200,
  fsType: 0,
});

/** The same face, its pairs behind an Extension lookup (GPOS LookupType 9), as Carlito's are. */
function behindExtension(font: Uint8Array): Uint8Array {
  const info = parseTtf(font).tables.get('GPOS')!;
  const gpos = font.slice(info.offset, info.offset + info.length);
  // The builder's lookup stands at 54 and its pair subtable right behind it.
  const extended = new Uint8Array([
    ...gpos.slice(0, 54),
    ...[0, 9, 0, 0, 0, 1, 0, 8], // Lookup: type 9, no flag, one subtable, 8 on
    ...[0, 1, 0, 2, 0, 0, 0, 8], // Extension: format 1, of type 2, 8 on
    ...gpos.slice(62),
  ]);
  const at = (font.length + 3) & ~3;
  const out = new Uint8Array(at + extended.length);
  out.set(font);
  out.set(extended, at);
  const view = new DataView(out.buffer);
  for (let record = 12; ; record += 16) {
    if (String.fromCharCode(...out.slice(record, record + 4)) !== 'GPOS') continue;
    view.setUint32(record + 8, at);
    view.setUint32(record + 12, extended.length);
    return out;
  }
}
const EXTENDED = behindExtension(PLAIN);

const box = (rPr: string, words: string): string =>
  `<p:sp><p:nvSpPr><p:cNvPr id="2" name="Box"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>` +
  `<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="7315200" cy="914400"/></a:xfrm>` +
  `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>` +
  `<p:txBody><a:bodyPr/><a:p><a:r><a:rPr lang="en" ${rPr}/><a:t>${words}</a:t></a:r></a:p>` +
  `</p:txBody></p:sp>`;
const style = (attributes: string): string => `<a:lvl1pPr><a:defRPr ${attributes}/></a:lvl1pPr>`;

/** A document's first line of words. */
function lineOf(
  document: Uint8Array,
  face = PLAIN,
  profile: { readonly layoutProfile?: LayoutProfile } = {},
): Line {
  const { flow } = Ream.parse(document);
  const laid = layoutStyledDocument(flow.body, {
    registry: FontRegistry.fromBytes({ regular: face }),
    ...flowRenderOptions(flow),
    ...profile,
  });
  return laid.pages
    .flatMap((p) => p.commands)
    .find(
      (c): c is TextLineItem =>
        c.type === 'line' && c.line.tokens.some((t) => t.kind === 'text' && /[AV]/.test(t.text)),
    )!.line;
}

/** How wide it comes out, its blanks included. */
const lineWidth = (...document: Parameters<typeof lineOf>): number =>
  lineOf(...document).tokens.reduce((sum, t) => sum + t.widthPt, 0);
const deck = (rPr: string, words: string, defaultTextStyle = style('sz="2000"')): Uint8Array =>
  buildPptx([box(rPr, words)], { layoutMaster: {}, defaultTextStyle });

describe('kerning on a slide', () => {
  it('is what the run or a style under it asks for, and none where none does', () => {
    expect(lineWidth(deck('', 'AVA'))).toBeCloseTo(36, 6);
    expect(lineWidth(deck('kern="1200"', 'AVA'))).toBeCloseTo(32, 6);
    const kerned = style('sz="2000" kern="1200"');
    expect(lineWidth(deck('', 'AVA', kerned))).toBeCloseTo(32, 6);
    expect(lineWidth(deck('kern="0"', 'AVA', kerned))).toBeCloseTo(36, 6);
  });

  it('begins at the size named', () => {
    expect(lineWidth(deck('sz="1200" kern="1200"', 'AVA'))).toBeCloseTo(21.75 - 2.4, 6);
    expect(lineWidth(deck('sz="1100" kern="1200"', 'AVA'))).toBeCloseTo(19.875, 6);
  });

  it('is on by PowerPoint’s own styles, which a deck without any is written in', () => {
    const bare = buildPptx([box('sz="2000"', 'AVA')], { layoutMaster: {} });
    expect(lineWidth(bare)).toBeCloseTo(32, 6);
  });

  it('takes the pairs a face keeps behind an Extension lookup', () => {
    expect(parseTtf(EXTENDED).kerning.size).toBe(0);
    expect(lineWidth(deck('kern="1200"', 'AVA'), EXTENDED)).toBeCloseTo(32, 6);
    expect(lineWidth(deck('', 'AVA'), EXTENDED)).toBeCloseTo(36, 6);
  });

  it('takes the pairs a blank makes with the letters beside it', () => {
    // V, blank, A: 600 + 250 + 600 less 30 and 40.
    expect(lineWidth(deck('kern="1200"', 'V A'))).toBeCloseTo(27.6, 6);
    expect(lineWidth(deck('', 'V A'))).toBeCloseTo(29, 6);
  });

  it('leaves a blank without pairs as wide as it is, to the last bit', () => {
    const tokens = lineOf(deck('kern="1200" spc="-1"', 'A A A')).tokens;
    expect(tokens.map((t) => (t.kind === 'text' ? t.gapAfterPt : 0))).toEqual([
      undefined,
      expect.closeTo(-0.8, 6),
      undefined,
      expect.closeTo(-0.8, 6),
      undefined,
    ]);
    const plain = lineOf(deck('kern="1200" spc="-1"', 'V V V')).tokens;
    expect(plain.filter((t) => t.kind === 'text' && t.gapAfterPt !== undefined)).toHaveLength(2);
    const none = lineOf(deck('kern="1200" spc="-1"', 'A V A')).tokens;
    expect(none.filter((t) => t.kind === 'text' && t.gapAfterPt !== undefined)).toHaveLength(1);
  });

  it('is unknown to a .ppt', () => {
    const anchor = { x: 0, y: 0, w: 3000, h: 600 };
    const slide = buildPpt([
      { boxes: [{ anchor, text: 'AVA', charRuns: [{ length: 4, sizePt: 20 }] }] },
    ]);
    expect(lineWidth(slide)).toBeCloseTo(36, 6);
  });

  it('is on whatever the deck says where LibreOffice’s layout is asked for', () => {
    const libreoffice = { layoutProfile: 'libreoffice' } as const;
    expect(lineWidth(deck('', 'AVA'), EXTENDED, libreoffice)).toBeCloseTo(32, 6);
    expect(lineWidth(deck('kern="0"', 'V A'), PLAIN, libreoffice)).toBeCloseTo(27.6, 6);
  });

  it('stands in the SVG as it was measured', async () => {
    const svgOf = async (rPr: string): Promise<string> =>
      new TextDecoder().decode(
        await Ream.parse(deck(rPr, 'AVA')).convert('svg', { fonts: { regular: PLAIN } }),
      );
    const places = (svg: string): Array<string> =>
      [...svg.matchAll(/<use href="#[^"]+"(?: x="([\d.]+)")?/g)].map((m) => m[1] ?? '0');
    expect(places(await svgOf(''))).toEqual(['0', '0.6', '1.2']);
    expect(places(await svgOf('kern="1200"'))).toEqual(['0', '0.5', '1']);
  });

  it('is what the HTML asks the browser for', async () => {
    const htmlOf = async (document: Uint8Array): Promise<string> =>
      new TextDecoder().decode(await Ream.parse(document).convert('html'));
    const plain = await htmlOf(deck('sz="1100" kern="1200"', 'AVA'));
    expect(plain).toContain('article{font-kerning:none}');
    expect(plain).not.toContain('font-kerning:normal');
    expect(await htmlOf(deck('kern="1200"', 'AVA'))).toMatch(/;font-kerning:normal">AVA</);
    const letter = buildDocxFromBody('<w:p><w:r><w:t>AVA</w:t></w:r></w:p>');
    expect(await htmlOf(letter)).not.toContain('font-kerning');
  });

  it('has the letter after a blank stand in the PDF where it was measured', async () => {
    // In 20 pt: V is 12 wide and the blank 5, less 0.6 and 0.8 for its two pairs.
    const after = async (rPr: string): Promise<number> => {
      const file = PdfFile.parse(
        await Ream.parse(deck(rPr, 'V A')).convert('pdf', { fonts: { regular: PLAIN } }),
      );
      const runs = extractPageText(file, file.pages()[0]!);
      const at = (text: string): number => runs.find((r) => r.text.includes(text))!.x;
      return at('A') - at('V');
    };
    expect(await after('kern="1200"')).toBeCloseTo(15.6, 2);
  });

  it('draws both kinds of run from one face in the file', async () => {
    const pdf = await Ream.parse(
      buildPptx([box('sz="2000" kern="1200"', 'AVAV') + box('sz="2000"', 'VAVA')], {
        layoutMaster: {},
        defaultTextStyle: style('sz="2000"'),
      }),
    ).convert('pdf', { fonts: { regular: PLAIN } });
    const file = PdfFile.parse(pdf);
    const words = extractPageText(file, file.pages()[0]!)
      .map((r) => r.text)
      .join('')
      .replace(/\s/g, '');
    expect(words).toBe('AVAVVAVA');
    expect(
      Buffer.from(pdf)
        .toString('latin1')
        .match(/\/FontFile2/g),
    ).toHaveLength(1);
  });
});

describe('the width of a glyph on a slide', () => {
  // A and V are 600 of 1000 wide, a blank 250.
  it('is a whole number of eighths of a point, each glyph’s its own', () => {
    // 11 pt: 6.6 is 6.625, and a blank’s 2.75 is one already.
    expect(lineWidth(deck('sz="1100"', 'AVA'))).toBeCloseTo(3 * 6.625, 9);
    expect(lineWidth(deck('sz="1100"', 'V A'))).toBeCloseTo(2 * 6.625 + 2.75, 9);
    // 12 pt: 7.2 is 7.25, and the pair’s 1.2 comes off as it stands.
    expect(lineWidth(deck('sz="1200" kern="1200"', 'AV'))).toBeCloseTo(2 * 7.25 - 1.2, 9);
  });

  it('is the one it is drawn at, so that no word drifts from where it was laid out', async () => {
    const red = '<a:solidFill><a:srgbClr val="FF0000"/></a:solidFill>';
    const runs =
      `</a:t></a:r><a:r><a:rPr lang="en" sz="1100">${red}</a:rPr><a:t>V</a:t></a:r>` +
      `<a:r><a:rPr lang="en" sz="1100"/><a:t>`;
    const slide = deck('sz="1100"', `AAAA AAAA AAAA ${runs}A`);
    const file = PdfFile.parse(
      await Ream.parse(slide).convert('pdf', { fonts: { regular: PLAIN } }),
    );
    const shown = extractPageText(file, file.pages()[0]!);
    const at = (text: string): number => shown.find((r) => r.text.includes(text))!.x;
    // Twelve letters of 6.625 and three blanks of 2.75; by the face’s own widths it was 87.45.
    expect(at('V') - at('A')).toBeCloseTo(87.75, 2);

    const svg = new TextDecoder().decode(
      await Ream.parse(deck('sz="1100"', 'AAA')).convert('svg', { fonts: { regular: PLAIN } }),
    );
    const pens = [...svg.matchAll(/<use href="#g[^"]*"(?: x="([\d.]+)")?/g)].map(
      (m) => +(m[1] ?? 0),
    );
    expect(pens.map((x) => Math.round(x * 11 * 1000) / 1000)).toEqual([0, 6.625, 13.25]);
  });

  it('is the one spaced, raised and justified words are drawn at too', async () => {
    const red = '<a:solidFill><a:srgbClr val="FF0000"/></a:solidFill>';
    // Words of one kind, a red V as the last of the line, and what stands behind it.
    const runs = (rPr: string, words: string, behind = ''): string =>
      `${words} </a:t></a:r><a:r><a:rPr lang="en" sz="1100" ${rPr}>${red}</a:rPr><a:t>V</a:t></a:r>` +
      `<a:r><a:rPr lang="en" sz="1100" ${rPr}/><a:t>${behind}`;
    const places = async (slide: Uint8Array): Promise<Array<{ text: string; x: number }>> => {
      const pdf = await Ream.parse(slide).convert('pdf', { fonts: { regular: PLAIN } });
      const file = PdfFile.parse(pdf);
      return extractPageText(file, file.pages()[0]!);
    };
    const words = Array.from({ length: 12 }, () => 'AAA').join(' ');
    for (const rPr of ['spc="100"', 'spc="-37"', 'baseline="30000"', 'baseline="-25000"']) {
      const slide = deck(`sz="1100" ${rPr}`, runs(rPr, words, 'A'));
      const { tokens } = lineOf(slide);
      const last = tokens.findIndex((t) => t.kind === 'text' && t.text === 'V');
      const laid = tokens.slice(0, last).reduce((sum, t) => sum + t.widthPt, 0);
      const shown = await places(slide);
      const at = (text: string): number => shown.find((r) => r.text.includes(text))!.x;
      expect(at('V') - at('A'), rPr).toBeCloseTo(laid, 2);
    }
    // A justified line ends at the box's edge: 576 wide, 7.2 of it on each side.
    const line = Array.from({ length: 18 }, () => 'AAAA').join(' ');
    const slide = buildPptx(
      [
        box('sz="1100"', runs('', line, ` ${'A'.repeat(12)}`)).replace(
          '<a:p>',
          '<a:p><a:pPr algn="just"/>',
        ),
      ],
      { layoutMaster: {}, defaultTextStyle: style('sz="1100"') },
    );
    const last = (await places(slide)).find((r) => r.text.includes('V'))!;
    expect(last.x).toBeCloseTo(576 - 7.2 - 6.625, 2);
  });

  it('is drawn whole where the file states a rounded width for the letter', async () => {
    // Roboto’s O is 1408 of 2048 units wide, 687.5 thousandths, which a PDF states as 688.
    const regular = new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf'));
    const red = '<a:solidFill><a:srgbClr val="FF0000"/></a:solidFill>';
    const slide = deck(
      'sz="4400"',
      `OOOOOOOOOOOO</a:t></a:r><a:r><a:rPr lang="en" sz="4400">${red}</a:rPr><a:t>V`,
    );
    const file = PdfFile.parse(await Ream.parse(slide).convert('pdf', { fonts: { regular } }));
    const shown = extractPageText(file, file.pages()[0]!);
    const at = (text: string): number => shown.find((r) => r.text.includes(text))!.x;
    expect(at('V') - at('O')).toBeCloseTo(12 * 30.25, 2);
  });

  it('stays the face’s own where LibreOffice’s layout is asked for', () => {
    const libreoffice = { layoutProfile: 'libreoffice' } as const;
    expect(lineWidth(deck('sz="1100"', 'AAA'), PLAIN, libreoffice)).toBeCloseTo(3 * 6.6, 9);
  });

  it('stays the face’s own where no slide is set', () => {
    const measure = createFontMeasure(parseTtf(PLAIN), false);
    expect(measure.textWidthPt('AVA', 11)).toBeCloseTo(19.8, 9);
    expect(
      createFontMeasure(parseTtf(PLAIN), false, undefined, undefined, 1 / 8).textWidthPt('AVA', 11),
    ).toBeCloseTo(19.875, 9);
  });
});

describe('the pairs of a face', () => {
  it('are asked for by the script of the text', () => {
    expect(['Total', 'Тотал', 'Τοτάλ', '1984'].map(kerningScript)).toEqual([
      'latn',
      'cyrl',
      'grek',
      'latn',
    ]);
    const parsed = parseTtf(EXTENDED);
    const [a, v] = [0x41, 0x56].map((cp) => parsed.glyphForCodepoint(cp)) as [number, number];
    const pair = pairKerning(parsed, 'latn');
    expect([pair(a, v), pair(v, a), pair(a, a)]).toEqual([-100, -100, 0]);
    expect(pairKerning(parsed, 'latn')).toBe(pair);
  });
});
