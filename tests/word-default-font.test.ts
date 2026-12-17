// PT-1755 — §17.3.2.26: a slot no layer of the cascade names a font for is
// the application's to fill, and Word fills it with Times New Roman. Measured
// in Word for Mac 16 on probes whose styles part names no font: the words
// report Times New Roman and break where its widths put them, and a run that
// names only its ASCII font sets its Cyrillic in Times New Roman too. A contract
// generator's .docx states its size and language in w:docDefaults and no font,
// and under layoutProfile 'word' it was set in the sans default, a line longer
// per paragraph than Word sets it. The sans default stays the face for a
// character the run's own face lacks: ₸ is not in Tinos.
//
// §17.3.2.38 — a size no layer states is the application's as well, and
// Word's is 10 pt: the same probes' words report 10 pt, and "Mother’s:" fits on
// one line of a 1080-twip fixed cell. Ream's cascade roots at 11 pt, and under
// 'word' form_footnotes.docx, which has no styles part at all, broke
// "Mother’s / :" in that cell.

import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildDoc } from './fixtures/build-doc';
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
import {
  EMPTY_STYLE_SHEET,
  WORD_DEFAULT_FONT,
  WORD_DEFAULT_FONT_SIZE_PT,
  resolveRunProperties,
  withWordDefaultFont,
} from '@/core/style-cascade';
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

/** Each word-bearing token of the laid-out document. */
function drawn(
  flow: FlowDoc,
  layoutProfile?: LayoutProfile,
  regs: ReadonlyMap<FamilyKey, FontRegistry> = REGISTRIES,
): Array<TextToken> {
  const laid = layoutStyledDocument(flow.body, {
    registry: regs.get('arimo')!,
    registriesByFamily: regs,
    ...flowRenderOptions(flow),
    ...(layoutProfile ? { layoutProfile } : {}),
  });
  return laid.pages
    .flatMap((page) => page.commands.filter((c): c is TextLineItem => c.type === 'line'))
    .flatMap((l) => l.line.tokens)
    .filter((t): t is TextToken => t.kind === 'text' && !t.isSpace && t.text.trim() !== '');
}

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
  return drawn(flow, layoutProfile, regs).map((t) => [t.text, familyOf(t)]);
}

/** Each word-bearing token of the laid-out document, and the size it is set in. */
const sizes = (flow: FlowDoc, layoutProfile?: LayoutProfile): Array<[string, number]> =>
  drawn(flow, layoutProfile).map((t) => [t.text, t.fontSizePt]);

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

  it('sets an unnamed complex-script slot in Times New Roman, whatever the ASCII face', () => {
    // Word, on the probe: an rtl run naming only w:ascii and w:hAnsi Courier
    // New set its ten letters where Times New Roman's widths put the next word
    // (168.55 pt), not Courier New's (204.15). A w:rtl run is complex script
    // whole, its Latin letters too.
    const named = Ream.parse(
      docx('right to left', '<w:rFonts w:ascii="Courier New" w:hAnsi="Courier New"/><w:rtl/>'),
    ).flow;
    expect(new Set(faces(named, 'word').map(([, family]) => family))).toEqual(new Set(['tinos']));
    expect(new Set(faces(named).map(([, family]) => family))).toEqual(new Set(['cousine']));
    const unnamed = Ream.parse(docx('right to left', '<w:rtl/>')).flow;
    expect(new Set(faces(unnamed, 'word').map(([, family]) => family))).toEqual(new Set(['tinos']));
  });

  it('keeps a complex-script face the document names, by theme or outright', () => {
    const rtl = '<w:rFonts w:ascii="Courier New" w:hAnsi="Courier New" w:cs="Arial"/><w:rtl/>';
    const flow = Ream.parse(docx('right to left', rtl)).flow;
    expect(new Set(faces(flow, 'word').map(([, family]) => family))).toEqual(new Set(['arimo']));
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

// Word's probe: a language in the defaults, and no size and no font anywhere.
const NO_SIZE_STYLES = NO_FONT_STYLES.replace('<w:sz w:val="24"/>', '');

describe("under 'word', a Word document's text that states no size is 10 pt", () => {
  it('sets it in 10 pt, and in 11 pt under any other profile', () => {
    const flow = Ream.parse(docx('Plain words', '', NO_SIZE_STYLES)).flow;
    expect(sizes(flow, 'word')).toEqual([
      ['Plain', 10],
      ['words', 10],
    ]);
    expect(sizes(flow)).toEqual([
      ['Plain', 11],
      ['words', 11],
    ]);
    expect(sizes(flow, 'libreoffice')).toEqual([
      ['Plain', 11],
      ['words', 11],
    ]);
  });

  // …where the package writes its run defaults: a package with no styles part
  // at all is set in Word's own template's 12 pt (our probe dnA, 16.12; see
  // tests/word-template-defaults.test.ts).
  it('sets a package that has no styles part at all in its template’s 12 pt instead', () => {
    const flow = Ream.parse(
      buildDocxFromBody('<w:p><w:r><w:t xml:space="preserve">No styles</w:t></w:r></w:p>'),
    ).flow;
    expect(sizes(flow, 'word')).toEqual([
      ['No', 12],
      ['styles', 12],
    ]);
  });

  // Each layer of §17.7.2 that can state a size, stating Ream's own 11 pt:
  // a stated 11 pt is not the default, however alike the two read.
  const sz22 = '<w:sz w:val="22"/>';
  const layers: Array<[string, Uint8Array]> = [
    ['w:docDefaults', docx('Plain words', '', NO_FONT_STYLES.replace('w:val="24"', 'w:val="22"'))],
    [
      'the paragraph style',
      docx(
        'Plain words',
        '',
        NO_SIZE_STYLES.replace(
          '<w:name w:val="Normal"/>',
          `<w:name w:val="Normal"/><w:rPr>${sz22}</w:rPr>`,
        ),
      ),
    ],
    [
      'a character style',
      docx(
        'Plain words',
        '<w:rStyle w:val="c"/>',
        NO_SIZE_STYLES +
          `<w:style w:type="character" w:styleId="c"><w:name w:val="Eleven"/><w:rPr>${sz22}</w:rPr></w:style>`,
      ),
    ],
    ['the run', docx('Plain words', sz22, NO_SIZE_STYLES)],
    [
      'the table style',
      buildDocxFromBody(
        '<w:tbl><w:tblPr><w:tblStyle w:val="t"/><w:tblW w:w="0" w:type="auto"/></w:tblPr>' +
          '<w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>' +
          '<w:p><w:r><w:t xml:space="preserve">Plain words</w:t></w:r></w:p></w:tc></w:tr></w:tbl>',
        {
          stylesXml:
            NO_SIZE_STYLES +
            `<w:style w:type="table" w:styleId="t"><w:name w:val="Grid"/><w:rPr>${sz22}</w:rPr></w:style>`,
        },
      ),
    ],
  ];
  it.each(layers)('keeps 11 pt that %s states', (_layer, bytes) => {
    expect(sizes(Ream.parse(bytes).flow, 'word')).toEqual([
      ['Plain', 11],
      ['words', 11],
    ]);
  });

  it('sets a list marker so, unless its level states a size', () => {
    const numbering = (lvlRPr: string): string =>
      '<w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/>' +
      `<w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/>${lvlRPr}</w:lvl></w:abstractNum>` +
      '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>';
    const item = (numberingXml: string): FlowDoc =>
      Ream.parse(
        buildDocxFromBody(
          '<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr>' +
            '<w:r><w:t>item</w:t></w:r></w:p>',
          { stylesXml: NO_SIZE_STYLES, numberingXml },
        ),
      ).flow;
    expect(sizes(item(numbering('')), 'word')).toEqual([
      ['1.', 10],
      ['item', 10],
    ]);
    expect(sizes(item(numbering('<w:rPr><w:sz w:val="28"/></w:rPr>')), 'word')).toEqual([
      ['1.', 14],
      ['item', 10],
    ]);
  });

  // A .doc's reader states the 10 pt itself ([MS-DOC] gives sprmCHps a
  // default of 20 half-points), so the other profiles set it so as well.
  it('sets a .doc that states no size the same way, and keeps one that does', () => {
    const plain = Ream.parse(buildDoc([{ text: 'Plain words\r', compressed: false }])).flow;
    expect(sizes(plain, 'word')).toEqual([
      ['Plain', 10],
      ['words', 10],
    ]);
    expect(sizes(plain)).toEqual([
      ['Plain', 10],
      ['words', 10],
    ]);
    const stated = Ream.parse(
      buildDoc([{ text: 'Plain words\r', compressed: false }], {
        formatRuns: [{ length: 12, sizeHalfPts: 22 }],
      }),
    ).flow;
    expect(sizes(stated, 'word')).toEqual([
      ['Plain', 11],
      ['words', 11],
    ]);
  });
});

describe('withWordDefaultFont', () => {
  const paragraphs = (body: ReadonlyArray<BodyElement>): Array<Paragraph> =>
    body.flatMap((el) => (el.kind === 'paragraph' ? [el.paragraph] : []));

  it('names the ASCII, high-ANSI and complex-script slots of the runs and the mark, and no other', () => {
    const { body } = Ream.parse(docx('x', '<w:rFonts w:eastAsia="SimSun"/>')).flow;
    const [p] = paragraphs(withWordDefaultFont(body));
    expect(p!.runs[0]!.properties.fontFamily).toEqual({
      ascii: WORD_DEFAULT_FONT,
      hAnsi: WORD_DEFAULT_FONT,
      cs: WORD_DEFAULT_FONT,
      eastAsia: 'SimSun',
    });
    expect(p!.properties.runProperties?.fontFamily).toEqual({
      ascii: WORD_DEFAULT_FONT,
      hAnsi: WORD_DEFAULT_FONT,
      cs: WORD_DEFAULT_FONT,
    });
  });

  it('states 10 pt in the runs and the mark the cascade gave its root size, and no other', () => {
    const { body } = Ream.parse(docx('x', '', NO_SIZE_STYLES)).flow;
    const [raw] = paragraphs(body);
    expect(raw!.runs[0]!.properties).toMatchObject({ fontSizePt: 11, fontSizeDefault: true });
    const [p] = paragraphs(withWordDefaultFont(body));
    for (const props of [p!.runs[0]!.properties, p!.properties.runProperties!]) {
      expect(props.fontSizePt).toBe(WORD_DEFAULT_FONT_SIZE_PT);
      expect(props.fontSizeDefault).toBeUndefined();
    }
    const [eleven] = paragraphs(
      withWordDefaultFont(Ream.parse(docx('x', '<w:sz w:val="22"/>', NO_SIZE_STYLES)).flow.body),
    );
    expect(eleven!.runs[0]!.properties.fontSizePt).toBe(11);
    expect(eleven!.properties.runProperties?.fontSizePt).toBe(WORD_DEFAULT_FONT_SIZE_PT);
  });

  it('is told the root size by the cascade, which keeps it through a second resolve', () => {
    const root = resolveRunProperties({}, {}, EMPTY_STYLE_SHEET);
    expect(root).toMatchObject({ fontSizePt: 11, fontSizeDefault: true });
    expect(resolveRunProperties(root, {}, EMPTY_STYLE_SHEET)).toEqual(root);
    expect(
      resolveRunProperties({ fontSizePt: root.fontSizePt }, {}, EMPTY_STYLE_SHEET).fontSizeDefault,
    ).toBeUndefined();
  });

  it('works on a copy, and gives back the very tree where every slot is named', () => {
    const { body } = Ream.parse(docx('x', '', NO_SIZE_STYLES)).flow;
    const before = JSON.stringify(body);
    const filled = withWordDefaultFont(body);
    expect(filled).not.toBe(body);
    expect(JSON.stringify(body)).toBe(before);
    expect(withWordDefaultFont(filled)).toBe(filled);
  });
});
