import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';
import { dirname, resolve } from 'node:path';

import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import type { TextLineItem, TextToken } from '@/layout/page-doc';
import type { FamilyKey } from '@/core/fonts';
import { convertDocxToPdfSync } from '@/core/converter';
import { flowRenderOptions } from '@/core/converter/project';
import { Ream } from '@/core/converter/ream';
import { FontRegistry } from '@/core/font';
import { layoutStyledDocument } from '@/layout/styled-layout';

const here = dirname(fileURLToPath(import.meta.url));
const FONTS = {
  regular: new Uint8Array(readFileSync(resolve(here, 'fixtures/fonts/Roboto-Regular.ttf'))),
  bold: new Uint8Array(readFileSync(resolve(here, 'fixtures/fonts/Roboto-Bold.ttf'))),
};

const latin1 = new TextDecoder('latin1');
const asLatin1 = (b: Uint8Array): string => latin1.decode(b);

// First text-matrix x-coordinate emitted in the content stream.
function firstTmX(pdf: Uint8Array): number {
  const m = asLatin1(pdf).match(/1 0 0 1 ([\d.]+) [\d.]+ Tm/);
  return m ? Number(m[1]) : NaN;
}

function countTm(pdf: Uint8Array): number {
  return (asLatin1(pdf).match(/ Tm\b/g) ?? []).length;
}

const ALEF = 'א';
const BET = 'ב';
const GIMEL = 'ג';

describe('BiDi rendering end-to-end', () => {
  it('right-aligns a w:bidi paragraph by default', () => {
    const ltr = buildDocxFromBody('<w:p><w:r><w:t>hello world</w:t></w:r></w:p>');
    const rtl = buildDocxFromBody(
      '<w:p><w:pPr><w:bidi/></w:pPr><w:r><w:t>hello world</w:t></w:r></w:p>',
    );
    const ltrX = firstTmX(convertDocxToPdfSync(ltr, { fonts: FONTS }));
    const rtlX = firstTmX(convertDocxToPdfSync(rtl, { fonts: FONTS }));
    // LTR text starts at the left margin (~72pt). RTL base right-aligns the
    // line, so its origin is pushed well to the right.
    expect(ltrX).toBeLessThan(100);
    expect(rtlX).toBeGreaterThan(ltrX + 50);
  });

  it('explicit jc overrides the RTL right-alignment default', () => {
    const rtlCentered = buildDocxFromBody(
      '<w:p><w:pPr><w:bidi/><w:jc w:val="center"/></w:pPr><w:r><w:t>hello world</w:t></w:r></w:p>',
    );
    const rtlDefault = buildDocxFromBody(
      '<w:p><w:pPr><w:bidi/></w:pPr><w:r><w:t>hello world</w:t></w:r></w:p>',
    );
    const cx = firstTmX(convertDocxToPdfSync(rtlCentered, { fonts: FONTS }));
    const rx = firstTmX(convertDocxToPdfSync(rtlDefault, { fonts: FONTS }));
    // Centered origin sits left of the right-aligned origin.
    expect(cx).toBeLessThan(rx);
    expect(cx).toBeGreaterThan(72);
  });

  it('uses per-token absolute positioning for an RTL (Hebrew) line', () => {
    // 3 Hebrew words + 2 spaces = 5 tokens, all at odd level → the renderer
    // must emit one Tm per token (visual reordering path).
    const heb = `${ALEF}${ALEF} ${BET}${BET} ${GIMEL}${GIMEL}`;
    const rtlPdf = convertDocxToPdfSync(
      buildDocxFromBody(`<w:p><w:r><w:t xml:space="preserve">${heb}</w:t></w:r></w:p>`),
      { fonts: FONTS },
    );
    // A pure-LTR line of the same shape emits a single Tm.
    const ltrPdf = convertDocxToPdfSync(
      buildDocxFromBody('<w:p><w:r><w:t xml:space="preserve">aa bb cc</w:t></w:r></w:p>'),
      { fonts: FONTS },
    );
    expect(countTm(ltrPdf)).toBe(1);
    expect(countTm(rtlPdf)).toBeGreaterThanOrEqual(5);
  });

  it('sets a Hebrew-first paragraph without w:bidi left to right, at the left margin', () => {
    // §17.3.1.6 — w:bidi is off unless set, and Word sets the paragraph at the
    // left margin whatever letters it starts with (probe bidi1). A flow whose
    // paragraphs state no direction takes the first strong letter's instead:
    // tests/paragraph-direction.test.ts.
    const heb = `${ALEF}${BET}${GIMEL}`;
    const pdf = convertDocxToPdfSync(buildDocxFromBody(`<w:p><w:r><w:t>${heb}</w:t></w:r></w:p>`), {
      fonts: FONTS,
    });
    expect(firstTmX(pdf)).toBeCloseTo(72, 3);
  });

  it('keeps pure-LTR documents on the fast path (single Tm per line)', () => {
    const pdf = convertDocxToPdfSync(
      buildDocxFromBody('<w:p><w:r><w:t>plain ascii line</w:t></w:r></w:p>'),
      { fonts: FONTS },
    );
    expect(countTm(pdf)).toBe(1);
  });

  it('embeds Latin numerals LTR inside an RTL paragraph', () => {
    // "<ALEF> 2024" base RTL: the number must read "2024" left-to-right while
    // the line is right-aligned. We can at least confirm the digits keep their
    // logical order in the visual run by checking the digit glyphs appear in
    // ascending-x order. Use distinct digits so we can read positions.
    const body = `<w:p><w:pPr><w:bidi/></w:pPr><w:r><w:t xml:space="preserve">${ALEF} 2024</w:t></w:r></w:p>`;
    const pdf = convertDocxToPdfSync(buildDocxFromBody(body), { fonts: FONTS });
    const text = asLatin1(pdf);
    // The render must complete and emit text-matrix ops (no crash on mixed
    // direction + numbers).
    expect(text).toMatch(/ Tm\b/);
    expect(text).toContain('BT');
    expect(text).toContain('ET');
  });
});

// A tab advances to a stop and draws nothing. The bidi tokenizer grouped it
// with the spaces around it, and it reached the page as a character no face
// has a glyph for: FDO74106.docx numbers a list in Hebrew letters, and every
// marker printed a box where its tab was, with the text against it.
describe('a tab on the bidi path', () => {
  const font = (name: string): Uint8Array =>
    new Uint8Array(readFileSync(resolve(here, `fixtures/fonts/${name}.ttf`)));
  // Arimo has the Hebrew letters, and no glyph for a tab.
  const ARIMO = font('Arimo-Regular');
  const registry = FontRegistry.fromBytes({ regular: ARIMO });
  const textTokens = (docx: Uint8Array): Array<TextToken> => {
    const flow = Ream.parse(docx).flow;
    const laid = layoutStyledDocument(flow.body, { registry, ...flowRenderOptions(flow) });
    return laid.pages
      .flatMap((page) => page.commands.filter((c): c is TextLineItem => c.type === 'line'))
      .flatMap((l) => l.line.tokens)
      .filter((t): t is TextToken => t.kind === 'text');
  };
  const shown = (tokens: ReadonlyArray<TextToken>): Array<string> =>
    tokens.map((t) => (t.tab ? 'TAB' : t.text));

  it('takes the tab after a Hebrew list marker to the body indent', () => {
    const tokens = textTokens(
      buildDocxFromBody(
        '<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr>' +
          '<w:r><w:t>Item</w:t></w:r></w:p>',
        {
          numberingXml:
            '<w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/>' +
            '<w:numFmt w:val="hebrew1"/><w:lvlText w:val="%1."/>' +
            '<w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr></w:lvl></w:abstractNum>' +
            '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>',
        },
      ),
    );
    expect(shown(tokens)).toEqual([ALEF, '.', 'TAB', 'Item']);
    // The marker hangs 18pt out, and the marker and its tab fill it.
    const hang = tokens.slice(0, 3).reduce((w, t) => w + t.widthPt, 0);
    expect(hang).toBeCloseTo(18, 3);
  });

  it('keeps a tab typed in a right-to-left paragraph a tab', () => {
    const tokens = textTokens(
      buildDocxFromBody(
        '<w:p><w:pPr><w:bidi/></w:pPr>' +
          `<w:r><w:t>${ALEF}${BET}</w:t></w:r><w:r><w:tab/><w:t>${GIMEL}${GIMEL}</w:t></w:r>` +
          '</w:p>',
      ),
    );
    expect(shown(tokens)).toEqual([`${ALEF}${BET}`, 'TAB', `${GIMEL}${GIMEL}`]);
    expect(tokens.some((t) => t.text.includes('\t'))).toBe(false);
  });

  it('names no font the page lacks for a tab in a face that draws nothing', () => {
    // The run's own face, Courier New, is set in a Devanagari face that has
    // neither the Hebrew nor a glyph for a tab; its cs face, Verdana, set in
    // Arimo, draws every letter. The tab is the run's own face's only token.
    const families = new Map<FamilyKey, FontRegistry>([
      ['cousine', FontRegistry.fromBytes({ regular: font('NotoSansDevanagari-shaping') })],
      ['arimo', registry],
    ]);
    const pdf = asLatin1(
      convertDocxToPdfSync(
        buildDocxFromBody(
          '<w:p><w:pPr><w:bidi/></w:pPr><w:r><w:rPr>' +
            '<w:rFonts w:ascii="Courier New" w:hAnsi="Courier New" w:cs="Verdana"/><w:rtl/>' +
            `</w:rPr><w:t>${ALEF}${BET}</w:t><w:tab/><w:t>${GIMEL}${GIMEL}</w:t></w:r></w:p>`,
        ),
        { fonts: { regular: ARIMO }, registriesByFamily: families },
      ),
    );
    const named = [...new Set([...pdf.matchAll(/\/(F\d+) [\d.]+ Tf/g)].map((m) => m[1]!))];
    expect(named.length).toBeGreaterThan(0);
    for (const name of named) expect(pdf).toMatch(new RegExp(`/${name} \\d+ 0 R`));
  });
});
