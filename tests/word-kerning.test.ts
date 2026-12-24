/**
 * §17.3.2.19 `w:kern` in a Word document: a run is kerned from the size it, or a style under
 * it, names, and not at all where none is named. A pair may stand across two runs.
 */
import { describe, expect, it } from 'vitest';

import { buildDoc } from './fixtures/build-doc';
import { buildDocxFromBody } from './fixtures/build-docx';
import { PAIRS_FACE } from './fixtures/pairs-face';
import type { BodyElement } from '@/core/document-model';
import type { LayoutProfile, StyledRenderOptions } from '@/layout/styled-layout';
import { FontRegistry } from '@/core/font';
import { EMPTY_STYLE_SHEET } from '@/core/style-cascade';
import { pt } from '@/core/ir';
import { Ream } from '@/core/converter/ream';
import { flowRenderOptions } from '@/core/converter/project';
import { PdfFile } from '@/pdf-reader/document';
import { extractPageText } from '@/pdf-reader/text';
import { layoutStyledDocument } from '@/layout/styled-layout';

const FONTS = { regular: PAIRS_FACE, bold: PAIRS_FACE };
const PROFILES = ['word', 'ream', 'libreoffice'] as const;

/** How wide the first line of words comes out, its blanks included. */
function widthOf(
  body: ReadonlyArray<BodyElement>,
  options: Omit<StyledRenderOptions, 'registry'>,
): number {
  const laid = layoutStyledDocument(body, { registry: FontRegistry.fromBytes(FONTS), ...options });
  const line = laid.pages.flatMap((p) => p.commands).find((c) => c.type === 'line')!;
  return line.line.tokens.reduce((sum, t) => sum + t.widthPt, 0);
}
function lineWidth(document: Uint8Array, layoutProfile: LayoutProfile = 'word'): number {
  const { flow } = Ream.parse(document);
  return widthOf(flow.body, { ...flowRenderOptions(flow), layoutProfile });
}

/** A run of 20 pt, kerned from this many half-points; what stands before and after that. */
const run = (text: string, kern?: number, more = '', size = 40, after = ''): string =>
  `<w:r><w:rPr>${more}${kern === undefined ? '' : `<w:kern w:val="${kern}"/>`}` +
  `<w:sz w:val="${size}"/>${after}</w:rPr><w:t xml:space="preserve">${text}</w:t></w:r>`;
/** A package that states run defaults, though none of them: with none Word takes its template's. */
const stylesXml = '<w:docDefaults><w:rPrDefault/></w:docDefaults>';
const letter = (...runs: ReadonlyArray<string>): Uint8Array =>
  buildDocxFromBody(`<w:p>${runs.join('')}</w:p>`, { stylesXml });

describe('kerning in a Word document', () => {
  it('begins at the size named, and is none where none is, in Word', () => {
    for (const profile of ['word', 'ream'] as const) {
      const widths = [undefined, 0, 1, 40, 41].map((k) =>
        lineWidth(letter(run('AVA', k)), profile),
      );
      expect(widths.map((w) => Math.round(w * 100) / 100)).toEqual([36, 36, 32, 32, 36]);
    }
  });

  it('is on under any size but none in LibreOffice', () => {
    const widths = [undefined, 0, 1, 41].map((k) =>
      lineWidth(letter(run('AVA', k)), 'libreoffice'),
    );
    expect(widths.map((w) => Math.round(w * 100) / 100)).toEqual([36, 36, 32, 32]);
  });

  it('comes from the styles as every property does', () => {
    const kerned =
      `<w:docDefaults><w:rPrDefault><w:rPr><w:kern w:val="2"/></w:rPr></w:rPrDefault>` +
      `</w:docDefaults>`;
    const document = buildDocxFromBody(`<w:p>${run('AVA')}</w:p>`, { stylesXml: kerned });
    for (const profile of PROFILES) expect(lineWidth(document, profile)).toBeCloseTo(32, 6);
  });

  it('is that of Word’s own template where a package states no run defaults, in Word', () => {
    const style = `<w:style w:type="paragraph" w:default="1" w:styleId="Normal"/>`;
    const none = (rPr = ''): Uint8Array =>
      buildDocxFromBody(`<w:p>${run('AVA', undefined, rPr)}</w:p>`, { stylesXml: style });
    expect(lineWidth(none())).toBeCloseTo(32, 6);
    expect(lineWidth(none('<w:kern w:val="0"/>'))).toBeCloseTo(36, 6);
    expect(lineWidth(none(), 'ream')).toBeCloseTo(36, 6);
    expect(lineWidth(none(), 'libreoffice')).toBeCloseTo(36, 6);
    expect(lineWidth(letter(run('AVA')))).toBeCloseTo(36, 6);
  });

  it('counts in the width of a column fitted to its words', () => {
    const cell = (kern?: number): string =>
      `<w:tc><w:tcPr><w:tcW w:w="0" w:type="auto"/></w:tcPr><w:p>${run('AV AV', kern)}</w:p></w:tc>`;
    const second = (kern?: number): number => {
      const table =
        `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid/>` +
        `<w:tr>${cell(kern)}${cell(kern)}</w:tr></w:tbl><w:p/>`;
      const { flow } = Ream.parse(buildDocxFromBody(table, { stylesXml }));
      const laid = layoutStyledDocument(flow.body, {
        registry: FontRegistry.fromBytes(FONTS),
        ...flowRenderOptions(flow),
        layoutProfile: 'word',
      });
      const xs = laid.pages
        .flatMap((p) => p.commands)
        .flatMap((c) => (c.type === 'line' && c.line.tokens.length > 0 ? [Number(c.originX)] : []));
      return xs[1]! - xs[0]!;
    };
    // Two pairs of 2 pt, and 0.6 and 0.8 for those of the blank.
    const across = lineWidth(letter(run('AV AV'))) - lineWidth(letter(run('AV AV', 1)));
    expect(across).toBeCloseTo(5.4, 6);
    expect(second() - second(1)).toBeCloseTo(across, 6);
  });

  it('takes the pairs a blank makes with the letters beside it, and none at the end of a line', () => {
    for (const profile of PROFILES) {
      expect(lineWidth(letter(run('V A', 2)), profile)).toBeCloseTo(29 - 0.6 - 0.8, 6);
      expect(lineWidth(letter(run('V A')), profile)).toBeCloseTo(29, 6);
      expect(lineWidth(letter(run('A V', 2)), profile)).toBeCloseTo(29, 6);
    }
  });

  it('goes on over the border of two runs that differ in colour or underline', () => {
    const red = '<w:color w:val="FF0000"/>';
    const lined = '<w:u w:val="single"/>';
    for (const profile of PROFILES) {
      for (const middle of [run('V', 2, red), run('V', 2, '', 40, lined), run('V', 2)]) {
        const widths = lineWidth(letter(run('A', 2), middle, run('A', 2)), profile);
        expect(widths).toBeCloseTo(32, 6);
      }
    }
  });

  it('ends in Word where weight, size or kerning do; LibreOffice asks the first letter alone', () => {
    const bold = letter(run('A', 2), run('V', 2, '<w:b/>'));
    const smaller = letter(run('A', 2), run('V', 2, '', 20));
    const unkerned = letter(run('A', 2), run('V'));
    const after = letter(run('A'), run('V', 2));
    for (const profile of ['word', 'ream'] as const) {
      expect(lineWidth(bold, profile)).toBeCloseTo(24, 6);
      expect(lineWidth(smaller, profile)).toBeCloseTo(18, 6);
      expect(lineWidth(unkerned, profile)).toBeCloseTo(24, 6);
      expect(lineWidth(after, profile)).toBeCloseTo(24, 6);
    }
    expect(lineWidth(bold, 'libreoffice')).toBeCloseTo(22, 6);
    expect(lineWidth(smaller, 'libreoffice')).toBeCloseTo(16, 6);
    expect(lineWidth(unkerned, 'libreoffice')).toBeCloseTo(22, 6);
    expect(lineWidth(after, 'libreoffice')).toBeCloseTo(24, 6);
  });

  it('is scaled with the letters, and stands beside the space set after each', () => {
    const scaled = run('A', 2, '<w:w w:val="150"/>') + run('V', 2, '<w:w w:val="150"/>');
    expect(lineWidth(letter(scaled))).toBeCloseTo(36 - 3, 6);
    const spaced = run('A', 2, '<w:spacing w:val="40"/>') + run('V', 2, '<w:spacing w:val="40"/>');
    expect(lineWidth(letter(spaced))).toBeCloseTo(24 + 4 - 2, 6);
  });

  it('asks small capitals and raised letters for the size their run states', () => {
    // A of 20 pt and VA of 16, 1.6 nearer each other.
    const small = (kern: number): Uint8Array => letter(run('Ava', kern, '<w:smallCaps/>'));
    const raised = (kern: number): Uint8Array =>
      letter(run('AVA', kern, '', 40, '<w:vertAlign w:val="superscript"/>'));
    for (const profile of ['word', 'ream'] as const) {
      expect(lineWidth(small(40), profile)).toBeCloseTo(12 + 19.2 - 1.6, 6);
      expect(lineWidth(small(41), profile)).toBeCloseTo(12 + 19.2, 6);
      expect(lineWidth(raised(40), profile) / lineWidth(raised(41), profile)).toBeCloseTo(
        32 / 36,
        6,
      );
    }
  });

  it('is asked for by a .doc too', () => {
    const doc = (kernHalfPts: number): Uint8Array =>
      buildDoc([{ text: 'AVA\r', compressed: false }], {
        formatRuns: [{ length: 4, sizeHalfPts: 40, kernHalfPts }],
      });
    expect(lineWidth(doc(40))).toBeCloseTo(32, 6);
    expect(lineWidth(doc(41))).toBeCloseTo(36, 6);
  });

  it('stays as it was in a document of the API, which says nothing of it', () => {
    const runs = [{ text: 'AVA', properties: { fontSizePt: pt(20) } }];
    const body: ReadonlyArray<BodyElement> = [
      { kind: 'paragraph', paragraph: { properties: {}, runs } },
    ];
    expect(widthOf(body, { styles: EMPTY_STYLE_SHEET })).toBeCloseTo(32, 6);
    expect(widthOf(body, { styles: EMPTY_STYLE_SHEET, layoutProfile: 'libreoffice' })).toBeCloseTo(
      32,
      6,
    );
    expect(widthOf(body, { styles: EMPTY_STYLE_SHEET, layoutProfile: 'word' })).toBeCloseTo(36, 6);
  });
});

describe('a kerned Word document as it is written', () => {
  const words = [run('AV', 2), run('A V A', 2, '<w:color w:val="FF0000"/>')];
  const fonts = { fonts: FONTS };

  it('has each letter in the PDF where it was measured', async () => {
    // V, blank, A, then a red V: 12 less 0.6, 5 less 0.8, 12 less 2.
    const file = PdfFile.parse(
      await Ream.parse(letter(run('V A', 2), run('V', 2, '<w:color w:val="FF0000"/>'))).convert(
        'pdf',
        fonts,
      ),
    );
    const runs = extractPageText(file, file.pages()[0]!);
    const [first, last] = [runs[0]!.x, runs.at(-1)!.x];
    expect(runs.map((r) => r.text).join('')).toBe('V AV');
    expect(last - first).toBeCloseTo(11.4 + 4.2 + 10, 2);
  });

  it('asks the browser for it run by run', async () => {
    const htmlOf = async (document: Uint8Array): Promise<string> =>
      new TextDecoder().decode(await Ream.parse(document).convert('html'));
    const plain = await htmlOf(letter(run('AVA', 41)));
    expect(plain).toContain('article{font-kerning:none}');
    expect(plain).not.toContain('font-kerning:normal');
    expect(await htmlOf(letter(run('AVA', 40)))).toMatch(/;font-kerning:normal">AVA</);
  });

  it('keeps the size it names in a .docx', async () => {
    const copy = await Ream.parse(letter(...words)).convert('docx');
    for (const profile of PROFILES) {
      expect(lineWidth(copy, profile)).toBeCloseTo(lineWidth(letter(...words), profile), 6);
    }
    expect(lineWidth(copy)).toBeLessThan(lineWidth(letter(run('AVA V A'))) - 5);
  });
});
