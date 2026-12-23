// The symbol characters and the raised text of a slide and of a sheet's shape.
// A symbol font's characters are kept as its own codes, U+F020 to U+F0FF, and
// its font is named beside the run's others: `a:sym` in a .pptx, symbolFontRef
// in a .ppt. Raised text is `a:rPr@baseline` there and `position` here.

import { readFileSync } from 'node:fs';

import { unzipSync } from 'fflate';
import { describe, expect, it } from 'vitest';

import { buildPpt } from './fixtures/build-ppt';
import { buildPptx } from './fixtures/build-pptx';
import { buildXlsx } from './fixtures/build-xlsx';
import type { Run } from '@/core/document-model';
import type { PageItem } from '@/layout/page-doc';
import { forEachTextInFlow } from '@/core/fonts/scripts';
import { flowRenderOptions } from '@/core/converter/project';
import { Ream } from '@/core/converter/ream';
import { FontRegistry } from '@/core/font';
import { paintPlan } from '@/layout/page-doc';
import { layoutStyledDocument } from '@/layout/styled-layout';

const regular = new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf'));
const decoder = new TextDecoder();
/** A symbol font's own code for a byte, as Office stores it. */
const code = (byte: number): string => String.fromCharCode(0xf000 + byte);

const slideText = (paragraphs: string): string =>
  '<p:sp><p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="5486400" cy="1828800"/></a:xfrm>' +
  `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr/>${paragraphs}</p:txBody></p:sp>`;
const run = (text: string, rPr = '<a:rPr sz="2000"/>'): string =>
  `<a:r>${rPr}<a:t>${text}</a:t></a:r>`;

const ZERO_WIDTH_SPACE = String.fromCharCode(0x200b);

/** What Wingdings draws at E0: a wide-headed arrow to the right. */
const ARROW = String.fromCodePoint(0x1f86a);

/** Every run of a document's text, in order, but for the anchor of a slide's page. */
function runsOf(bytes: Uint8Array): Array<Run> {
  const out: Array<Run> = [];
  forEachTextInFlow(Ream.parse(bytes).flow, (text, r) => {
    if (text !== ZERO_WIDTH_SPACE) out.push(r);
  });
  return out;
}

/** The words of a document's first page: text, size, and how far each stands off its line. */
function drawn(bytes: Uint8Array): Array<{ text: string; size: number; rise: number }> {
  const { flow } = Ream.parse(bytes);
  const laid = layoutStyledDocument(flow.body, {
    ...flowRenderOptions(flow),
    registry: FontRegistry.fromBytes({ regular }),
  });
  const plan = paintPlan(laid.pages[0]!.commands);
  const items: Array<PageItem> = [...plan.ordered.flat(), ...plan.pictures.flat(), ...plan.lines];
  return items.flatMap((item) =>
    item.type === 'line'
      ? item.line.tokens.flatMap((token) =>
          token.kind === 'text' && /[^\s\u200b]/u.test(token.text)
            ? [{ text: token.text.trim(), size: token.fontSizePt, rise: token.risePt ?? 0 }]
            : [],
        )
      : [],
  );
}

describe('symbol characters of a slide', () => {
  const ppt = buildPpt(
    [
      {
        text: `x${code(0x65)}8 = 4\rab\r${code(0xe0)} on`,
        charRuns: [
          { length: 8, fontRef: 0, symbolFontRef: 1 },
          { length: 3, fontRef: 1 },
          { length: 4, fontRef: 0, symbolFontRef: 2 },
        ],
      },
    ],
    { fonts: ['Arial', 'Symbol', 'Wingdings'] },
  );

  it('are read in the font a .ppt run names for them', () => {
    const runs = runsOf(ppt);
    expect(runs.map((r) => r.text)).toEqual(['x', 'ε', '8 = 4', 'αβ', ARROW, ' on']);
    expect(runs[1]).toMatchObject({
      symbolsRead: true,
      symbolFont: 'Symbol',
      writtenAs: code(0x65),
      properties: { fontFamily: { ascii: 'Arial' } },
    });
    expect(runs[0]!.symbolsRead).toBeUndefined();
  });

  it('are read in the font a:sym names, or the run’s own where that is a symbol font', () => {
    const wingdings = '<a:rPr sz="2000"><a:sym typeface="Wingdings"/></a:rPr>';
    const own = '<a:rPr sz="2000"><a:latin typeface="Wingdings"/></a:rPr>';
    const bytes = buildPptx([
      slideText(`<a:p>${run(`see ${code(0xe0)} here`, wingdings)}${run('ü', own)}</a:p>`),
    ]);
    expect(runsOf(bytes).map((r) => r.text)).toEqual(['see ', ARROW, ' here', '✓']);
  });

  it('are read in a sheet’s shape too', () => {
    const cell = (col: number, row: number) =>
      `<xdr:col>${col}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${row}</xdr:row><xdr:rowOff>0</xdr:rowOff>`;
    const symbol = '<a:rPr sz="1000"><a:sym typeface="Symbol"/></a:rPr>';
    const raised = '<a:rPr sz="1000" baseline="30000"/>';
    const bytes = buildXlsx({
      rows: [['x']],
      sheetShape: {
        rawAnchorXml:
          `<xdr:twoCellAnchor><xdr:from>${cell(0, 0)}</xdr:from><xdr:to>${cell(3, 5)}</xdr:to>` +
          '<xdr:sp><xdr:nvSpPr><xdr:cNvPr id="2" name="Box"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr>' +
          '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr><xdr:txBody><a:bodyPr/>' +
          `<a:p>${run(code(0x72), symbol)}${run('2', raised)}</a:p>` +
          '</xdr:txBody></xdr:sp><xdr:clientData/></xdr:twoCellAnchor>',
      },
    });
    const words = drawn(bytes).filter((w) => w.text !== 'x');
    expect(words.map((w) => w.text)).toEqual(['ρ', '2']);
    expect(words.map((w) => w.rise)).toEqual([0, 3]);
  });

  it('stay as they are where nothing says which font draws them', () => {
    const bytes = buildPptx([slideText(`<a:p>${run(`a${code(0x65)}b`)}</a:p>`)]);
    expect(runsOf(bytes).map((r) => r.text)).toEqual([`a${code(0x65)}b`]);
  });

  it('reach HTML and Markdown as characters and a .docx as the font’s own codes', async () => {
    for (const target of ['html', 'md'] as const) {
      const text = decoder.decode(await Ream.parse(ppt).convert(target));
      expect(text).toContain('ε');
      expect(text).toContain(ARROW);
      expect(text).not.toMatch(/[\uf020-\uf0ff]/u);
    }
    const docx = unzipSync(await Ream.parse(ppt).convert('docx'));
    const body = decoder.decode(docx['word/document.xml']);
    expect(body).toContain('<w:sym w:font="Symbol" w:char="F065"/>');
    expect(body).toContain('<w:sym w:font="Wingdings" w:char="F0E0"/>');
  });
});

describe('raised and lowered text of a slide', () => {
  const water = {
    ppt: buildPpt(
      [
        {
          text: 'H2O m2',
          charRuns: [
            { length: 1, sizePt: 20 },
            { length: 1, sizePt: 20, position: -25 },
            { length: 3, sizePt: 20, position: 0 },
            { length: 1, sizePt: 20, position: 30 },
          ],
        },
      ],
      { fonts: ['Arial'] },
    ),
    pptx: buildPptx([
      slideText(
        `<a:p>${run('H')}${run('2', '<a:rPr sz="2000" baseline="-25000"/>')}` +
          `${run('O m')}${run('2', '<a:rPr sz="2000" baseline="30%"/>')}</a:p>`,
      ),
    ]),
  };

  for (const [format, bytes] of Object.entries(water)) {
    it(`stands off the line as a .${format} states it, smaller`, () => {
      const words = drawn(bytes);
      // 25 % of 20 pt below the line, 30 % above it.
      expect(words.map((w) => [w.text, w.rise])).toEqual([
        ['H', 0],
        ['2', -5],
        ['O', 0],
        ['m', 0],
        ['2', 6],
      ]);
      expect(words[0]!.size).toBe(20);
      expect(words[1]!.size).toBeLessThan(14);
      expect(words[4]!.size).toBe(words[1]!.size);
    });

    it(`of a .${format} says so in HTML, Markdown and .docx`, async () => {
      const html = decoder.decode(await Ream.parse(bytes).convert('html'));
      // As far off the line and as large as on the page.
      const small = 'font-size:13\\.2pt[^"]*">2</span>';
      expect(html).toMatch(new RegExp(`<sub [^>]*><span style="vertical-align:-5pt;[^"]*${small}`));
      expect(html).toMatch(new RegExp(`<sup [^>]*><span style="vertical-align:6pt;[^"]*${small}`));
      const md = decoder.decode(await Ream.parse(bytes).convert('md'));
      expect(md).toContain('H<sub>2</sub>O m<sup>2</sup>');
      const docx = unzipSync(await Ream.parse(bytes).convert('docx'));
      const body = decoder.decode(docx['word/document.xml']);
      expect(body).toContain('<w:vertAlign w:val="subscript"/>');
      expect(body).toContain('<w:vertAlign w:val="superscript"/>');
    });
  }

  it('raises neither its bullet nor a run that says it stands on the line', () => {
    const bytes = buildPptx([
      slideText(
        '<a:p><a:pPr marL="342900" indent="-342900"><a:buChar char="•"/></a:pPr>' +
          `${run('1', '<a:rPr sz="2000" baseline="30000"/>')}${run('st', '<a:rPr sz="2000" baseline="0"/>')}</a:p>`,
      ),
    ]);
    expect(drawn(bytes).map((w) => [w.text, w.size === 20, w.rise])).toEqual([
      ['•', true, 0],
      ['1', false, 6],
      ['st', true, 0],
    ]);
  });
});
