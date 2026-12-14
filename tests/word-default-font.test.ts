// PT-1755 — §17.3.2.26: a slot no layer of the cascade names a font for is
// the application's to fill, and Word fills it with Times New Roman. Measured
// in Word for Mac 16 on probes whose styles part names no font: the words
// report Times New Roman and break where its widths put them, and a run that
// names only its ASCII font sets its Cyrillic in Times New Roman too. A contract
// generator's .docx states its size and language in w:docDefaults and no font,
// and under layoutProfile 'word' it was set in the sans default, a line longer
// per paragraph than Word sets it. The sans default stays the face for a
// character the run's own face lacks: ₸ is not in Tinos.

import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import type { BodyElement, Paragraph } from '@/core/document-model';
import type { FamilyKey } from '@/core/fonts';
import type { FlowDoc } from '@/core/ir/flow';
import type { TextLineItem, TextToken } from '@/layout/page-doc';
import type { LayoutProfile } from '@/layout/styled-layout';
import { Ream } from '@/core/converter/ream';
import { convertDocxToPdfSync } from '@/core/converter';
import { flowAsTypeset, flowRenderOptions } from '@/core/converter/project';
import { FontRegistry } from '@/core/font';
import { familiesInFlow } from '@/core/fonts/families';
import { WORD_DEFAULT_FONT, withWordDefaultFont } from '@/core/style-cascade';
import { layoutStyledDocument } from '@/layout/styled-layout';

const font = (name: string): Uint8Array =>
  new Uint8Array(readFileSync(`tests/fixtures/fonts/${name}.ttf`));
// A stand-in per substitute, each a face of its own, so the face a token is
// drawn in says which family drew it: the sans default in arimo's, Courier New
// in cousine's, Times New Roman in tinos's. Tinos's stand-in has no ₸, as
// Tinos has none, and no Cyrillic either; WITH_CYRILLIC gives it a face that
// has.
const STAND_INS = {
  arimo: font('Arimo-Regular'),
  cousine: font('Roboto-Bold'),
  tinos: font('Caladea-subset'),
} as const;
const registries = (bytesByKey: Record<FamilyKey & keyof typeof STAND_INS, Uint8Array>) =>
  new Map<FamilyKey, FontRegistry>(
    (Object.keys(bytesByKey) as Array<keyof typeof STAND_INS>).map((k) => [
      k,
      FontRegistry.fromBytes({ regular: bytesByKey[k] }),
    ]),
  );
const REGISTRIES = registries(STAND_INS);
const WITH_CYRILLIC = registries({ ...STAND_INS, tinos: font('Roboto-Italic') });

/** Each word-bearing token of the laid-out document, and the family drawing it. */
function faces(
  flow: FlowDoc,
  layoutProfile?: LayoutProfile,
  regs: ReadonlyMap<FamilyKey, FontRegistry> = REGISTRIES,
): Array<[string, string]> {
  const familyOf = (t: TextToken): string => {
    for (const [key, reg] of regs)
      if (reg.resolveByStyle(false, false).parsed === t.font.parsed) return key;
    return '?';
  };
  const laid = layoutStyledDocument(flow.body, {
    registry: regs.get('arimo')!,
    registriesByFamily: regs,
    ...flowRenderOptions(flow),
    ...(layoutProfile ? { layoutProfile } : {}),
  });
  return laid.pages
    .flatMap((page) => page.commands.filter((c): c is TextLineItem => c.type === 'line'))
    .flatMap((l) => l.line.tokens)
    .filter((t): t is TextToken => t.kind === 'text' && !t.isSpace && t.text.trim() !== '')
    .map((t) => [t.text, familyOf(t)]);
}

// The defaults of PT-1755's F18: a size and a language, no font.
const NO_FONT_STYLES =
  '<w:docDefaults><w:rPrDefault><w:rPr><w:sz w:val="24"/><w:lang w:val="ru-RU"/></w:rPr>' +
  '</w:rPrDefault><w:pPrDefault/></w:docDefaults>' +
  '<w:style w:type="paragraph" w:default="1" w:styleId="a"><w:name w:val="Normal"/></w:style>';

/** A .docx of one paragraph: `text` in a run of `rPr`, over `styles`. */
const docx = (text: string, rPr = '', styles = NO_FONT_STYLES, extra = {}): Uint8Array =>
  buildDocxFromBody(
    `<w:p><w:r><w:rPr>${rPr}</w:rPr><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`,
    { stylesXml: styles, ...extra },
  );

describe("under 'word', a Word document's text that names no font is Times New Roman", () => {
  it('sets it in Times New Roman, and in the sans default under any other profile', () => {
    const flow = Ream.parse(docx('Plain words')).flow;
    expect(faces(flow, 'word')).toEqual([
      ['Plain', 'tinos'],
      ['words', 'tinos'],
    ]);
    expect(faces(flow)).toEqual([
      ['Plain', 'arimo'],
      ['words', 'arimo'],
    ]);
    expect(faces(flow, 'libreoffice')).toEqual([
      ['Plain', 'arimo'],
      ['words', 'arimo'],
    ]);
  });

  it('keeps a font the document names', () => {
    const styles = NO_FONT_STYLES.replace(
      '<w:sz w:val="24"/>',
      '<w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="24"/>',
    );
    expect(faces(Ream.parse(docx('Plain words', '', styles)).flow, 'word')).toEqual([
      ['Plain', 'arimo'],
      ['words', 'arimo'],
    ]);
  });

  it('fills each slot on its own: the letters above ASCII of a run naming only its ASCII font', () => {
    const flow = Ream.parse(docx('split Кириллица', '<w:rFonts w:ascii="Courier New"/>')).flow;
    expect(faces(flow, 'word', WITH_CYRILLIC)).toEqual([
      ['split', 'cousine'],
      ['Кириллица', 'tinos'],
    ]);
    expect(faces(flow, undefined, WITH_CYRILLIC)).toEqual([
      ['split', 'cousine'],
      ['Кириллица', 'cousine'],
    ]);
  });

  it('sets an unnamed complex-script slot in the run’s ASCII face', () => {
    // Every Office theme leaves its complex-script font empty and names one
    // per script, which the reader takes for no font: naming the slot here
    // would put Times New Roman where Word draws Arial.
    const named = Ream.parse(
      docx('right to left', '<w:rFonts w:ascii="Courier New" w:hAnsi="Courier New"/><w:rtl/>'),
    ).flow;
    expect(new Set(faces(named, 'word').map(([, family]) => family))).toEqual(new Set(['cousine']));
    const unnamed = Ream.parse(docx('right to left', '<w:rtl/>')).flow;
    expect(new Set(faces(unnamed, 'word').map(([, family]) => family))).toEqual(new Set(['tinos']));
  });

  it('still draws a character Times New Roman lacks in the sans default', () => {
    expect(faces(Ream.parse(docx('Sum ₸')).flow, 'word')).toEqual([
      ['Sum', 'tinos'],
      ['₸', 'arimo'],
    ]);
  });

  it('sets the header and footer bands the same way', () => {
    const flow = Ream.parse(
      buildDocxFromBody(
        '<w:p><w:r><w:t>Body</w:t></w:r></w:p>' +
          '<w:sectPr><w:headerReference w:type="default" r:id="rId10"/>' +
          '<w:footerReference w:type="default" r:id="rId11"/>' +
          '<w:pgSz w:w="11906" w:h="16838"/></w:sectPr>',
        {
          stylesXml: NO_FONT_STYLES,
          headerXml: '<w:p><w:r><w:t>Head</w:t></w:r></w:p>',
          footerXml: '<w:p><w:r><w:t>Foot</w:t></w:r></w:p>',
        },
      ),
    ).flow;
    expect(faces(flow, 'word').sort()).toEqual([
      ['Body', 'tinos'],
      ['Foot', 'tinos'],
      ['Head', 'tinos'],
    ]);
  });

  it('fetches Times New Roman’s substitute for that text, and only under ‘word’', () => {
    const flow = Ream.parse(docx('Plain words')).flow;
    expect([...familiesInFlow(flowAsTypeset(flow, 'word'))].sort()).toEqual(['arimo', 'tinos']);
    expect([...familiesInFlow(flowAsTypeset(flow, undefined))]).toEqual(['arimo']);
    expect(flowAsTypeset(flow, undefined)).toBe(flow);
  });

  it('draws it in that face in the PDF', () => {
    const baseFonts = (bytes: Uint8Array): Set<string> =>
      new Set(
        [
          ...new TextDecoder('latin1')
            .decode(bytes)
            .matchAll(/\/BaseFont \/[A-Z]{6}\+([A-Za-z-]+)/g),
        ].map((m) => m[1]!),
      );
    const options = { fonts: { regular: STAND_INS.arimo }, registriesByFamily: REGISTRIES };
    const word = convertDocxToPdfSync(docx('Plain words'), { ...options, layoutProfile: 'word' });
    expect([...baseFonts(word)]).toEqual(['Caladea-Regular']);
    expect([...baseFonts(convertDocxToPdfSync(docx('Plain words'), options))]).toEqual([
      'Arimo-Regular',
    ]);
  });

  it('leaves a document other than Word’s as it is', () => {
    const { typesetBy: _word, ...flow } = Ream.parse(docx('Plain words')).flow;
    expect(flowAsTypeset(flow, 'word')).toBe(flow);
    expect(faces(flow, 'word')).toEqual([
      ['Plain', 'arimo'],
      ['words', 'arimo'],
    ]);
  });
});

describe('withWordDefaultFont', () => {
  const paragraphs = (body: ReadonlyArray<BodyElement>): Array<Paragraph> =>
    body.flatMap((el) => (el.kind === 'paragraph' ? [el.paragraph] : []));

  it('names the ASCII and high-ANSI slots of the runs and the mark, and no other', () => {
    const { body } = Ream.parse(docx('x', '<w:rFonts w:eastAsia="SimSun"/>')).flow;
    const [p] = paragraphs(withWordDefaultFont(body));
    expect(p!.runs[0]!.properties.fontFamily).toEqual({
      ascii: WORD_DEFAULT_FONT,
      hAnsi: WORD_DEFAULT_FONT,
      eastAsia: 'SimSun',
    });
    expect(p!.properties.runProperties?.fontFamily).toEqual({
      ascii: WORD_DEFAULT_FONT,
      hAnsi: WORD_DEFAULT_FONT,
    });
  });

  it('works on a copy, and gives back the very tree where every slot is named', () => {
    const { body } = Ream.parse(docx('x')).flow;
    const before = JSON.stringify(body);
    const filled = withWordDefaultFont(body);
    expect(filled).not.toBe(body);
    expect(JSON.stringify(body)).toBe(before);
    expect(withWordDefaultFont(filled)).toBe(filled);
  });
});
