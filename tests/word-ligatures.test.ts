/**
 * [MS-DOCX] `w14:ligatures`: a run of a Word document has the ligatures of its face where it
 * asks for them, and none where it states none. LibreOffice draws them all the same.
 */
import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import { buildPptx } from './fixtures/build-pptx';
import type { BuiltFace } from '@/core/font';
import type { FlowDoc } from '@/core/ir/flow';
import type { LayoutProfile } from '@/layout/styled-layout';
import type { TextLineItem } from '@/layout/page-doc';
import { FontRegistry, buildTrueType, parseTtf } from '@/core/font';
import { EMPTY_STYLE_SHEET } from '@/core/style-cascade';
import { pt } from '@/core/ir';
import { Ream } from '@/core/converter/ream';
import { flowRenderOptions } from '@/core/converter/project';
import { PdfFile } from '@/pdf-reader/document';
import { extractPageText } from '@/pdf-reader/text';
import { layoutStyledDocument } from '@/layout/styled-layout';

const BAR: BuiltFace['glyphs'][number]['outline'] = [
  { op: 'move', x: 0.1, y: 0 },
  { op: 'line', x: 0.3, y: 0 },
  { op: 'line', x: 0.3, y: 0.7 },
  { op: 'close' },
];

/** f of 300 and i of 200, joined 450 wide; a lam and an alef, and two letters of Thai, of 400, joined 500 wide. */
const FACE = buildTrueType({
  family: 'Joined',
  bold: false,
  italic: false,
  postScriptName: 'Joined',
  glyphs: [
    { codePoints: [0x20], outline: [], advance: 250 },
    { codePoints: [0x66], outline: BAR, advance: 300 },
    { codePoints: [0x69], outline: BAR, advance: 200 },
    ...[0x0627, 0x0644, 0x0e01, 0x0e02].map((cp) => ({
      codePoints: [cp],
      outline: BAR,
      advance: 400,
    })),
  ],
  ligatures: [
    { codePoints: [0x66, 0x69], outline: BAR, advance: 450 },
    { codePoints: [0x0644, 0x0627], outline: BAR, advance: 500 },
    { codePoints: [0x0e01, 0x0e02], outline: BAR, advance: 500 },
  ],
  ascent: 800,
  descent: -200,
  fsType: 0,
});
const PROFILES = ['word', 'ream', 'libreoffice'] as const;

const layOut = (flow: FlowDoc, layoutProfile: LayoutProfile) =>
  layoutStyledDocument(flow.body, {
    registry: FontRegistry.fromBytes({ regular: FACE }),
    ...flowRenderOptions(flow),
    layoutProfile,
  });

/** The first line's width at 20 pt. */
function widthOf(flow: FlowDoc, layoutProfile: LayoutProfile): number {
  const laid = layOut(flow, layoutProfile);
  const line = laid.pages
    .flatMap((p) => p.commands)
    .find((c): c is TextLineItem => c.type === 'line' && c.line.tokens.some((t) => t.widthPt > 0))!;
  return line.line.tokens.reduce((sum, t) => sum + t.widthPt, 0);
}
const lineWidth = (document: Uint8Array, layoutProfile: LayoutProfile): number =>
  widthOf(Ream.parse(document).flow, layoutProfile);
const run = (ligatures?: string, text = 'fi'): string =>
  `<w:r><w:rPr><w:sz w:val="40"/>` +
  (ligatures === undefined
    ? ''
    : `<w14:ligatures xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" w14:val="${ligatures}"/>`) +
  `</w:rPr><w:t>${text}</w:t></w:r>`;
/** A package that states run defaults, though none of them: with none Word takes its template's. */
const stylesXml = '<w:docDefaults><w:rPrDefault/></w:docDefaults>';
const settingsOf = (mode: number | undefined): { readonly settingsXml?: string } =>
  mode === undefined
    ? {}
    : {
        settingsXml:
          '<w:compat><w:compatSetting w:name="compatibilityMode" ' +
          `w:uri="http://schemas.microsoft.com/office/word" w:val="${String(mode)}"/></w:compat>`,
      };
const letter = (ligatures?: string, text?: string, mode: number | null = 15): Uint8Array =>
  buildDocxFromBody(`<w:p>${run(ligatures, text)}</w:p>`, {
    stylesXml,
    ...settingsOf(mode ?? undefined),
  });

describe('the ligatures of a Word document', () => {
  it('are drawn where a run asks for its standard ones', () => {
    for (const profile of ['word', 'ream'] as const) {
      const widths = [undefined, 'none', 'contextual', 'standard', 'standardContextual', 'all'].map(
        (l) => Math.round(lineWidth(letter(l), profile) * 100) / 100,
      );
      expect(widths).toEqual([10, 10, 10, 9, 9, 9]);
    }
  });

  it('are not drawn in a document of Word 2010 or older, or of no stated version', () => {
    for (const mode of [14, 12, null])
      for (const ligatures of ['standard', 'standardContextual', 'all']) {
        const document = letter(ligatures, 'fi', mode);
        for (const profile of ['word', 'ream'] as const)
          expect(lineWidth(document, profile), `${mode} ${ligatures}`).toBeCloseTo(10, 6);
        expect(lineWidth(document, 'libreoffice')).toBeCloseTo(9, 6);
      }
  });

  it('are those of Word’s own template where a package states no run defaults, in Word', () => {
    const none = (l?: string, mode = 15): Uint8Array =>
      buildDocxFromBody(`<w:p>${run(l)}</w:p>`, {
        stylesXml: '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"/>',
        ...settingsOf(mode),
      });
    expect(lineWidth(none(undefined, 14), 'word')).toBeCloseTo(10, 6);
    expect(lineWidth(none(), 'word')).toBeCloseTo(9, 6);
    expect(lineWidth(none('none'), 'word')).toBeCloseTo(10, 6);
    expect(lineWidth(none(), 'ream')).toBeCloseTo(10, 6);
  });

  it('are drawn in any case where the script is written with them', () => {
    for (const text of ['\u0644\u0627', '\u0e01\u0e02']) {
      for (const profile of PROFILES) {
        for (const l of [undefined, 'none', 'standard']) {
          expect(lineWidth(letter(l, text), profile)).toBeCloseTo(10, 6);
        }
      }
    }
  });

  it('stay as they were in a document of the API, which says nothing of them', () => {
    const runs = [{ text: 'fi', properties: { fontSizePt: pt(20) } }];
    const { flow } = Ream.parse(letter());
    const { typesetBy: _word, ...api } = flow;
    const body: FlowDoc['body'] = [{ kind: 'paragraph', paragraph: { properties: {}, runs } }];
    for (const profile of PROFILES) {
      expect(widthOf({ ...api, body, styles: EMPTY_STYLE_SHEET }, profile)).toBeCloseTo(9, 6);
    }
  });

  it('are drawn whatever the run says in LibreOffice', () => {
    for (const l of [undefined, 'none', 'standard']) {
      expect(lineWidth(letter(l), 'libreoffice')).toBeCloseTo(9, 6);
    }
  });

  it('are as before on a slide', () => {
    const box =
      `<p:sp><p:nvSpPr><p:cNvPr id="2" name="Box"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>` +
      `<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="7315200" cy="914400"/></a:xfrm>` +
      `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr/>` +
      `<a:p><a:r><a:rPr lang="en" sz="2000"/><a:t>fi</a:t></a:r></a:p></p:txBody></p:sp>`;
    const deck = buildPptx([box], { layoutMaster: {} });
    for (const profile of PROFILES) expect(lineWidth(deck, profile)).toBeCloseTo(9, 6);
  });

  it('are embedded where they are drawn, and their letters where they are not', async () => {
    const parsed = parseTtf(FACE);
    const [f, i] = [0x66, 0x69].map((cp) => parsed.glyphForCodepoint(cp)) as [number, number];
    const joined = parsed.ligatures.get(`${f},${i}`)!;
    for (const [asked, glyphs] of [
      [undefined, [f, i]],
      ['standard', [joined]],
    ] as const) {
      const { flow } = Ream.parse(letter(asked));
      const fonts = [...layOut(flow, 'ream').fontResources.values()];
      expect(fonts.flatMap((font) => [...font.gids]).filter((g) => g !== 0)).toEqual(glyphs);
      const file = PdfFile.parse(
        await Ream.parse(letter(asked)).convert('pdf', { fonts: { regular: FACE } }),
      );
      const runs = extractPageText(file, file.pages()[0]!);
      expect(runs.map((r) => r.text).join('')).toBe('fi');
    }
  });

  it('are asked of the browser run by run', async () => {
    const htmlOf = async (document: Uint8Array): Promise<string> =>
      new TextDecoder().decode(await Ream.parse(document).convert('html'));
    const plain = await htmlOf(letter());
    expect(plain).toContain('article{font-variant-ligatures:no-common-ligatures}');
    expect(plain).not.toContain('font-variant-ligatures:normal');
    expect(await htmlOf(letter('standard'))).toMatch(/;font-variant-ligatures:normal">fi</);
    expect(await htmlOf(letter('standard', 'fi', 14))).not.toContain('ligatures:normal');
  });

  it('are kept as they are asked for in a .docx', async () => {
    const copy = await Ream.parse(letter('standardContextual')).convert('docx');
    expect(lineWidth(copy, 'word')).toBeCloseTo(9, 6);
    expect(lineWidth(await Ream.parse(letter()).convert('docx'), 'word')).toBeCloseTo(10, 6);
  });

  it('count in the width of a column fitted to its words', () => {
    const cell = (ligatures?: string): string =>
      `<w:tc><w:tcPr><w:tcW w:w="0" w:type="auto"/></w:tcPr><w:p>${run(ligatures, 'fifi')}</w:p></w:tc>`;
    const second = (ligatures?: string): number => {
      const table =
        `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid/>` +
        `<w:tr>${cell(ligatures)}${cell(ligatures)}</w:tr></w:tbl><w:p/>`;
      const { flow } = Ream.parse(buildDocxFromBody(table, { stylesXml, ...settingsOf(15) }));
      const xs = layOut(flow, 'word')
        .pages.flatMap((p) => p.commands)
        .flatMap((c) => (c.type === 'line' && c.line.tokens.length > 0 ? [Number(c.originX)] : []));
      return xs[1]! - xs[0]!;
    };
    // Two pairs, each 1 pt narrower joined.
    expect(second() - second('standard')).toBeCloseTo(2, 6);
  });
});
