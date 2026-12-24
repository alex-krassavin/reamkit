// §17.3.2.26 — a run names a face for each kind of character: `w:ascii` for
// ASCII, `w:hAnsi` for the rest above it, `w:eastAsia` and `w:cs` for East
// Asian and complex-script text. Measured in Word for Mac, on a .doc and on a
// .docx whose run has Verdana for ASCII and Courier New for the other
// characters: "split" reports Verdana, "Кириллица" Courier New. The layout drew
// a run in its ascii face alone and asked w:hAnsi for nothing but the line.

import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildDoc } from './fixtures/build-doc';
import { buildDocxFromBody } from './fixtures/build-docx';
import type { FamilyKey } from '@/core/fonts';
import type { RunProperties } from '@/core/document-model';
import type { FlowDoc } from '@/core/ir/flow';
import type { TextLineItem, TextToken } from '@/layout/page-doc';
import { Ream } from '@/core/converter/ream';
import { convertDocxToPdfSync } from '@/core/converter';
import { flowRenderOptions } from '@/core/converter/project';
import { FontRegistry, buildTrueType, createFontMeasure } from '@/core/font';
import { familiesInFlow } from '@/core/fonts/families';
import { fontSlotOf } from '@/core/fonts/scripts';
import { layoutStyledDocument } from '@/layout/styled-layout';
import { readDoc } from '@/word/doc/doc-reader';
import { detectDocxFamilyKeys } from '@/word/docx-to-pdf';

const font = (name: string): Uint8Array =>
  new Uint8Array(readFileSync(`tests/fixtures/fonts/${name}.ttf`));
// A stand-in per substitute, each a face of its own, so the face a token is
// drawn in says which family drew it: Verdana is set in arimo's, Courier New in
// cousine's, Times New Roman in tinos's.
const STAND_INS = {
  arimo: font('Roboto-Regular'),
  cousine: font('Roboto-Bold'),
  tinos: font('Roboto-Italic'),
} as const;
const registries = (keys: ReadonlyArray<keyof typeof STAND_INS>): Map<FamilyKey, FontRegistry> =>
  new Map(keys.map((k) => [k, FontRegistry.fromBytes({ regular: STAND_INS[k] })]));
const ALL = registries(['arimo', 'cousine', 'tinos']);

/** The family whose stand-in a token is drawn in. */
function familyOf(t: TextToken, regs: ReadonlyMap<FamilyKey, FontRegistry>): string {
  for (const [key, reg] of regs)
    if (reg.resolveByStyle(false, false).parsed === t.font.parsed) return key;
  return '?';
}

/** Every word-bearing text token of the laid-out document. */
function textTokens(flow: FlowDoc, regs: ReadonlyMap<FamilyKey, FontRegistry>): Array<TextToken> {
  const laid = layoutStyledDocument(flow.body, {
    registry: regs.get('arimo')!,
    registriesByFamily: regs,
    ...flowRenderOptions(flow),
  });
  return laid.pages
    .flatMap((page) => page.commands.filter((c): c is TextLineItem => c.type === 'line'))
    .flatMap((l) => l.line.tokens)
    .filter((t): t is TextToken => t.kind === 'text' && !t.isSpace && t.text !== '');
}

/** Each token's text and the family drawing it. */
const faces = (flow: FlowDoc, regs = ALL): Array<[string, string]> =>
  textTokens(flow, regs).map((t) => [t.text, familyOf(t, regs)]);

/** A one-paragraph .docx: `text` in a run of `rFonts` (and `extra` run properties). */
const docx = (rFonts: string, text: string, extra = ''): Uint8Array =>
  buildDocxFromBody(
    `<w:p><w:r><w:rPr><w:rFonts ${rFonts}/>${extra}</w:rPr>` +
      `<w:t xml:space="preserve">${text}</w:t></w:r></w:p>`,
  );

const VERDANA_COURIER = 'w:ascii="Verdana" w:hAnsi="Courier New"';

describe('a run’s characters are set in the face their slot of w:rFonts names', () => {
  it('sets the letters above ASCII in the hAnsi face, the ASCII ones in the ascii face', () => {
    const flow = Ream.parse(docx(VERDANA_COURIER, 'split Кириллица.')).flow;
    expect(faces(flow)).toEqual([
      ['split', 'arimo'],
      ['Кириллица', 'cousine'],
      ['.', 'arimo'],
    ]);
  });

  it('measures them in it', () => {
    const flow = Ream.parse(docx(VERDANA_COURIER, 'Кириллица')).flow;
    const [word] = textTokens(flow, ALL);
    const sizePt = word!.fontSizePt;
    const inCourier = createFontMeasure(
      ALL.get('cousine')!.resolveByStyle(false, false).parsed,
    ).textWidthPt('Кириллица', sizePt);
    const inVerdana = createFontMeasure(
      ALL.get('arimo')!.resolveByStyle(false, false).parsed,
    ).textWidthPt('Кириллица', sizePt);
    expect(inCourier).not.toBeCloseTo(inVerdana, 1);
    expect(word!.widthPt).toBeCloseTo(inCourier, 6);
  });

  it('draws them in it, and only where the run names a face of its own for them', () => {
    const baseFonts = (bytes: Uint8Array): Set<string> =>
      new Set(
        [
          ...new TextDecoder('latin1')
            .decode(bytes)
            .matchAll(/\/BaseFont \/[A-Z]{6}\+([A-Za-z-]+)/g),
        ].map((m) => m[1]!),
      );
    const options = { fonts: { regular: STAND_INS.arimo }, registriesByFamily: ALL };
    const split = convertDocxToPdfSync(docx(VERDANA_COURIER, 'split Кириллица'), options);
    expect([...baseFonts(split)].sort()).toEqual(['Roboto-Bold', 'Roboto-Regular']);
    const whole = convertDocxToPdfSync(docx('w:ascii="Verdana"', 'split Кириллица'), options);
    expect([...baseFonts(whole)]).toEqual(['Roboto-Regular']);
  });

  it('reads a .doc’s other font the same way', () => {
    // [MS-DOC] sprmCRgFtc0 names the ASCII font and sprmCRgFtc2 the other one.
    const flow = readDoc(
      buildDoc([{ text: 'split Кириллица\r', compressed: false }], {
        fonts: ['Verdana', 'Courier New'],
        formatRuns: [{ length: 16, fontAscii: 0, fontOther: 1 }],
      }),
    ).doc;
    expect(faces(flow)).toEqual([
      ['split', 'arimo'],
      ['Кириллица', 'cousine'],
    ]);
  });

  it('sets a right-to-left run in its complex-script face whole', () => {
    // §17.3.2.30 — a w:rtl run is complex script whatever its characters are.
    // Word: ten i's in a w:rtl run whose cs font is Courier New put the word
    // after them where ten Courier New letters do, 147.95 pt; without w:rtl,
    // where ten Verdana ones do, 109.2 pt.
    const flow = Ream.parse(
      docx('w:ascii="Verdana" w:hAnsi="Verdana" w:cs="Times New Roman"', 'abc', '<w:rtl/>'),
    ).flow;
    expect(faces(flow)).toEqual([['abc', 'tinos']]);
  });

  it('takes a slot the run does not name from the styles under it', () => {
    // Word for Mac sets the Cyrillic of a run that names only `w:ascii` in the
    // hAnsi font of the defaults (the theme's body font there), not in Verdana.
    const flow = Ream.parse(
      buildDocxFromBody(
        '<w:p><w:r><w:rPr><w:rFonts w:ascii="Verdana"/></w:rPr><w:t>split Кириллица</w:t></w:r></w:p>',
        {
          stylesXml:
            '<w:docDefaults><w:rPrDefault><w:rPr>' +
            '<w:rFonts w:ascii="Times New Roman" w:hAnsi="Courier New"/>' +
            '</w:rPr></w:rPrDefault></w:docDefaults>',
        },
      ),
    ).flow;
    expect(faces(flow)).toEqual([
      ['split', 'arimo'],
      ['Кириллица', 'cousine'],
    ]);
  });

  it('reads a DrawingML a:latin as the font of every slot it covers', () => {
    // §21.1.2.3.7 — `a:latin` sets everything neither East Asian nor complex
    // script, so the Cyrillic of a .docx's own shape is not left to the
    // document's hAnsi: tdf143476_lockedCanvas_position.docx's WordArt.
    // A member of a group states its words in an `a:txBody`, as the canvas's do.
    const shape =
      '<w:p><w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing">' +
      '<wp:extent cx="1828800" cy="914400"/><wp:docPr id="1" name="Group 1"/>' +
      '<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">' +
      '<a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup">' +
      '<wpg:wgp xmlns:wpg="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup">' +
      '<wpg:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1828800" cy="914400"/>' +
      '<a:chOff x="0" y="0"/><a:chExt cx="1828800" cy="914400"/></a:xfrm></wpg:grpSpPr>' +
      '<wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">' +
      '<wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1828800" cy="914400"/></a:xfrm>' +
      '<a:prstGeom prst="rect"/></wps:spPr>' +
      '<a:txBody><a:bodyPr/><a:p><a:r><a:rPr><a:latin typeface="Courier New"/></a:rPr>' +
      '<a:t>split Кириллица</a:t></a:r></a:p></a:txBody>' +
      '<wps:bodyPr/></wps:wsp></wpg:wgp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>';
    const flow = Ream.parse(
      buildDocxFromBody(shape, {
        stylesXml:
          '<w:docDefaults><w:rPrDefault><w:rPr>' +
          '<w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/>' +
          '</w:rPr></w:rPrDefault></w:docDefaults>',
      }),
    ).flow;
    // The shape's own text, wherever the reader keeps it.
    const runs: Array<{ text: string; properties: RunProperties }> = [];
    const seen = new Set<object>();
    const find = (node: unknown): void => {
      if (typeof node !== 'object' || node === null || seen.has(node)) return;
      seen.add(node);
      const run = node as { text?: unknown; properties?: RunProperties };
      if (run.text === 'split Кириллица' && run.properties) {
        runs.push({ text: run.text, properties: run.properties });
      }
      for (const value of Object.values(node)) find(value);
    };
    find(flow.body);
    expect(runs.map((r) => r.properties.fontFamily)).toEqual([
      { ascii: 'Courier New', hAnsi: 'Courier New' },
    ]);
  });

  it('keeps a tab in a run set in two faces', () => {
    const flow = Ream.parse(docx(VERDANA_COURIER, 'Ж1.\tX')).flow;
    const laid = layoutStyledDocument(flow.body, {
      registry: ALL.get('arimo')!,
      registriesByFamily: ALL,
      ...flowRenderOptions(flow),
    });
    const tokens = laid.pages
      .flatMap((page) => page.commands.filter((c): c is TextLineItem => c.type === 'line'))
      .flatMap((l) => l.line.tokens)
      .filter((t): t is TextToken => t.kind === 'text');
    expect(tokens.map((t) => (t.tab ? 'TAB' : t.text))).toEqual(['Ж', '1.', 'TAB', 'X']);
  });

  it('leaves a slot to the ascii face where nothing was fetched for its family', () => {
    const regs = registries(['arimo', 'tinos']);
    const flow = Ream.parse(docx(VERDANA_COURIER, 'split Кириллица')).flow;
    expect(faces(flow, regs)).toEqual([
      ['split', 'arimo'],
      ['Кириллица', 'arimo'],
    ]);
  });
});

describe('Hebrew, Arabic, Thai and the scripts of India in a run that is not complex script', () => {
  // Measured in Word for Mac: ten letters in a run naming a face of its own
  // width in each slot, read by where the word after them stood and by where
  // its line broke. Without w:rtl or w:cs, ten Arabic or Hebrew letters take
  // the ascii face — Courier New's 120pt at 20pt beside w:hAnsi="Tahoma" and
  // w:cs="Arial" — and Thai and Devanagari ones the hAnsi face; under either,
  // all four take the cs face. w:hint="cs", a w:lang w:bidi and a right-to-left
  // paragraph change none of it. Ream set them all in the cs face.
  //
  // Each slot below is a face of its own that draws the letters: Courier New's
  // the ascii one, Calibri's the hAnsi one, Times New Roman's the cs one.
  const apart = (bytes: Uint8Array): Map<FamilyKey, FontRegistry> =>
    new Map<FamilyKey, FontRegistry>([
      ['arimo', FontRegistry.fromBytes({ regular: STAND_INS.arimo })],
      ['cousine', FontRegistry.fromBytes({ regular: bytes })],
      ['carlito', FontRegistry.fromBytes({ regular: bytes })],
      ['tinos', FontRegistry.fromBytes({ regular: bytes })],
    ]);
  const HEBREW = apart(font('Arimo-Regular'));
  const DEVANAGARI = apart(font('NotoSansDevanagari-subset'));
  const SLOTS = 'w:ascii="Courier New" w:hAnsi="Calibri" w:cs="Times New Roman"';
  const set = (
    regs: Map<FamilyKey, FontRegistry>,
    text: string,
    extra = '',
    hint = '',
  ): Array<[string, string]> => faces(Ream.parse(docx(`${hint}${SLOTS}`, text, extra)).flow, regs);

  it('names the slot of each block', () => {
    // Hebrew, Arabic, Syriac, Arabic Supplement, Thaana and the presentation
    // forms of Hebrew and Arabic in ascii; NKo, Samaritan, Mandaic, Arabic
    // Extended-A, the Latin ligatures, Thai, Lao, Tibetan, Myanmar, Ethiopic,
    // Khmer, Sinhala and the scripts of India in hAnsi; a complex-script run's
    // every character in cs.
    for (const cp of [0x05e9, 0x0628, 0x0710, 0x0750, 0x0780, 0x07b1, 0xfb2a, 0xfb8e, 0xfe91]) {
      expect(fontSlotOf(cp)).toBe('ascii');
    }
    const high = [
      [0x07ca, 0x0800, 0x0840, 0x08a0, 0xfb01, 0x0e01, 0x0e81, 0x0f40, 0x1000, 0x1200, 0x1780],
      [0x0915, 0x0995, 0x0a15, 0x0a95, 0x0b15, 0x0b95, 0x0c15, 0x0c95, 0x0d15, 0x0d9a],
    ].flat();
    for (const cp of high) expect(fontSlotOf(cp)).toBe('hAnsi');
    for (const cp of [0x0041, 0x0628, 0x0780, 0x0e01, 0x0915])
      expect(fontSlotOf(cp, true)).toBe('cs');
  });

  it('sets the lesser East Asian blocks in the eastAsia face', () => {
    // Measured in Word for Mac (our probe slot1): the radicals, Bopomofo, kanbun, ㇰ, ㈱, ㌀ and
    // the forms of vertical punctuation; the signs of the Book of Changes stay in hAnsi.
    const east = [0x2e80, 0x2f00, 0x2ff0, 0x3105, 0x3190, 0x31a0, 0x31c0, 0x31f0, 0x3231, 0x3300];
    for (const cp of [...east, 0x33a1, 0xa960, 0xfe10, 0xfe31, 0xfe45, 0xfe5a]) {
      expect(fontSlotOf(cp)).toBe('eastAsia');
    }
    expect(fontSlotOf(0x4dc0)).toBe('hAnsi');
    const squares = buildTrueType({
      family: 'Squares',
      bold: false,
      italic: false,
      postScriptName: 'Squares',
      glyphs: [{ codePoints: [0x3231], outline: [], advance: 1000 }],
      ascent: 800,
      descent: -200,
      fsType: 0,
    });
    const slots = 'w:ascii="Calibri" w:hAnsi="Calibri" w:eastAsia="Courier New"';
    expect(faces(Ream.parse(docx(slots, '㈱')).flow, apart(squares))).toEqual([['㈱', 'cousine']]);
  });

  it('sets Hebrew in the ascii face, and in the cs face only in a w:rtl or w:cs run', () => {
    expect(set(HEBREW, 'שלום')).toEqual([['שלום', 'cousine']]);
    expect(set(HEBREW, 'שלום', '<w:rtl/>')).toEqual([['שלום', 'tinos']]);
    expect(set(HEBREW, 'שלום', '<w:cs/>')).toEqual([['שלום', 'tinos']]);
    expect(set(HEBREW, 'שלום', '', 'w:hint="cs" ')).toEqual([['שלום', 'cousine']]);
    expect(set(HEBREW, 'שלום', '<w:lang w:val="en-US" w:bidi="he-IL"/>')).toEqual([
      ['שלום', 'cousine'],
    ]);
  });

  it('sets Devanagari in the hAnsi face, and in the cs face only in a w:rtl or w:cs run', () => {
    expect(set(DEVANAGARI, 'हिन्दी')).toEqual([['हिन्दी', 'carlito']]);
    expect(set(DEVANAGARI, 'हिन्दी', '<w:cs/>')).toEqual([['हिन्दी', 'tinos']]);
    expect(set(DEVANAGARI, 'हिन्दी', '<w:rtl/>')).toEqual([['हिन्दी', 'tinos']]);
  });

  it('sets a list marker’s Hebrew, Arabic, Indic and Thai letters in cs, whatever its run says', () => {
    // Measured in Word for Mac: four letters of each in a level's w:lvlText,
    // its fonts naming one face in ascii and hAnsi and another in cs, take the
    // cs face's width and swap with it, under decimal, bullet or their own
    // format, with no w:rtl in the mark or the level; the letters hebrew1,
    // arabicAlpha, thaiLetters and hindiConsonants count in do the same. The
    // marker's digits and Latin stay in ascii, its Cyrillic and Greek in hAnsi.
    for (const cp of [
      0x05e9, 0x0628, 0x08a0, 0x0915, 0x0b95, 0x0d9a, 0x0e01, 0x0e81, 0x0f40, 0x1780,
    ]) {
      expect(fontSlotOf(cp, false, true)).toBe('cs');
      expect(fontSlotOf(cp)).not.toBe('cs');
    }
    expect(fontSlotOf(0x31, false, true)).toBe('ascii');
    expect(fontSlotOf(0x0416, false, true)).toBe('hAnsi');
    expect(fontSlotOf(0x03a9, false, true)).toBe('hAnsi');
  });

  const listed = (format: string, lvlText: string, text: string): Uint8Array =>
    buildDocxFromBody(
      '<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr>' +
        `<w:r><w:rPr><w:rFonts ${SLOTS}/></w:rPr><w:t>${text}</w:t></w:r></w:p>`,
      {
        numberingXml:
          '<w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/>' +
          `<w:numFmt w:val="${format}"/><w:lvlText w:val="${lvlText}"/>` +
          `<w:rPr><w:rFonts ${SLOTS}/></w:rPr></w:lvl></w:abstractNum>` +
          '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>',
      },
    );
  const marked = (
    regs: Map<FamilyKey, FontRegistry>,
    bytes: Uint8Array,
  ): Array<[string, string, boolean]> =>
    textTokens(Ream.parse(bytes).flow, regs)
      .filter((t) => t.text.trim() !== '')
      .map((t) => [t.text, familyOf(t, regs), t.listMarker === true]);

  it('draws a hebrew1 marker’s letter in the cs face and its stop in the ascii one', () => {
    expect(marked(HEBREW, listed('hebrew1', '%1.', 'שלום'))).toEqual([
      ['א', 'tinos', true],
      ['.', 'cousine', true],
      ['שלום', 'cousine', false],
    ]);
    expect(marked(HEBREW, listed('decimal', 'שש%1', 'שלום'))).toEqual([
      ['שש', 'tinos', true],
      ['1', 'cousine', true],
      ['שלום', 'cousine', false],
    ]);
  });

  it('draws a marker’s Devanagari in the cs face, the text’s in the hAnsi one', () => {
    expect(marked(DEVANAGARI, listed('bullet', 'हिन्दी', 'हिन्दी'))).toEqual([
      ['हिन्दी', 'tinos', true],
      ['हिन्दी', 'carlito', false],
    ]);
  });

  it('takes w:cs from the run’s style, and lets the run turn it off', () => {
    const styled = (extra: string): Uint8Array =>
      buildDocxFromBody(
        `<w:p><w:r><w:rPr><w:rStyle w:val="Cs"/><w:rFonts ${SLOTS}/>${extra}</w:rPr>` +
          '<w:t>שלום</w:t></w:r></w:p>',
        {
          stylesXml:
            '<w:style w:type="character" w:styleId="Cs"><w:name w:val="Cs"/>' +
            '<w:rPr><w:cs/></w:rPr></w:style>',
        },
      );
    expect(faces(Ream.parse(styled('')).flow, HEBREW)).toEqual([['שלום', 'tinos']]);
    expect(faces(Ream.parse(styled('<w:cs w:val="0"/>')).flow, HEBREW)).toEqual([
      ['שלום', 'cousine'],
    ]);
  });

  it('reads a .doc’s sprmCFBiDi and sprmCFComplexScripts as w:rtl and w:cs', () => {
    const fonts = { fontAscii: 0, fontOther: 1, fontBi: 2 };
    const flow = readDoc(
      buildDoc([{ text: 'שלום\rשלום\rשלום\r', compressed: false }], {
        fonts: ['Courier New', 'Calibri', 'Times New Roman'],
        formatRuns: [
          { length: 5, ...fonts },
          { length: 5, ...fonts, rtl: true },
          { length: 5, ...fonts, complexScript: true },
        ],
      }),
    ).doc;
    expect(faces(flow, HEBREW)).toEqual([
      ['שלום', 'cousine'],
      ['שלום', 'tinos'],
      ['שלום', 'tinos'],
    ]);
  });
});

describe('a list marker set in two faces', () => {
  // The marker's level names Verdana for ASCII, set here in Arimo, and Courier
  // New for the rest, set in Roboto: Roboto has the Roman numeral Ⅳ and Arimo
  // has not. chtoutline.docx's "第 1 章" is the same marker with the Han in a
  // face of their own — asked of the ASCII face, they were swapped for dots.
  const MIXED = new Map<FamilyKey, FontRegistry>([
    ['arimo', FontRegistry.fromBytes({ regular: font('Arimo-Regular') })],
    ['cousine', FontRegistry.fromBytes({ regular: STAND_INS.arimo })],
  ]);
  const numbered = (lvlText: string): Uint8Array =>
    buildDocxFromBody(
      '<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr>' +
        '<w:r><w:t>Item</w:t></w:r></w:p>',
      {
        numberingXml:
          '<w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/>' +
          `<w:numFmt w:val="decimal"/><w:lvlText w:val="${lvlText}"/>` +
          `<w:rPr><w:rFonts ${VERDANA_COURIER}/></w:rPr></w:lvl></w:abstractNum>` +
          '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>',
      },
    );
  const markerFaces = (lvlText: string): Array<[string, string]> =>
    textTokens(Ream.parse(numbered(lvlText)).flow, MIXED)
      .filter((t) => t.listMarker === true)
      .map((t) => [t.text, familyOf(t, MIXED)]);

  it('keeps a character the face drawing it has, though the run’s own face lacks it', () => {
    expect(markerFaces('Ⅳ.%1')).toEqual([
      ['Ⅳ', 'cousine'],
      ['.1', 'arimo'],
    ]);
  });

  it('puts it on the page and in the text layer', async () => {
    const pdf = convertDocxToPdfSync(numbered('Ⅳ.%1'), {
      fonts: { regular: font('Arimo-Regular') },
      registriesByFamily: MIXED,
    });
    const md = new TextDecoder().decode(await Ream.parse(pdf).convert('md'));
    expect(md).toContain('Ⅳ.1');
  });

  it('still swaps a bullet no face on hand draws for a dot', () => {
    expect(markerFaces('❖')).toEqual([['•', 'cousine']]);
  });
});

describe('the families fetched for a run’s slots', () => {
  const families = (bytes: Uint8Array): Array<string> =>
    [...familiesInFlow(Ream.parse(bytes).flow)].sort();

  it('fetches the hAnsi family where the text has characters it draws', () => {
    expect(families(docx(VERDANA_COURIER, 'Кириллица'))).toEqual(['arimo', 'cousine']);
    expect(families(docx(VERDANA_COURIER, 'split'))).toEqual(['arimo']);
  });

  it('fetches the complex-script family for a right-to-left run', () => {
    const rtl = 'w:ascii="Verdana" w:cs="Times New Roman"';
    expect(families(docx(rtl, 'abc', '<w:rtl/>'))).toEqual(['arimo', 'tinos']);
    expect(families(docx(rtl, 'abc'))).toEqual(['arimo']);
  });

  it('fetches it for a w:cs run, and not for Arabic in a run that is neither', () => {
    const arabic = 'w:ascii="Verdana" w:cs="Times New Roman"';
    expect(families(docx(arabic, 'بسم'))).toEqual(['arimo']);
    expect(families(docx(arabic, 'بسم', '<w:cs/>'))).toEqual(['arimo', 'tinos']);
    expect(families(docx(arabic, 'بسم', '<w:rtl/>'))).toEqual(['arimo', 'tinos']);
  });

  it('fetches it for a list whose markers count in Hebrew, though its text is Latin', () => {
    const level = (format: string): Uint8Array =>
      buildDocxFromBody(
        '<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr>' +
          '<w:r><w:t>abc</w:t></w:r></w:p>',
        {
          numberingXml:
            '<w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/>' +
            `<w:numFmt w:val="${format}"/><w:lvlText w:val="%1."/>` +
            '<w:rPr><w:rFonts w:ascii="Verdana" w:cs="Times New Roman"/></w:rPr></w:lvl></w:abstractNum>' +
            '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>',
        },
      );
    expect(families(level('hebrew1'))).toEqual(['arimo', 'tinos']);
    expect(families(level('decimal'))).toEqual(['arimo']);
  });

  it('reads the hAnsi family off a .docx’s XML too', () => {
    expect([...detectDocxFamilyKeys(docx(VERDANA_COURIER, 'Кириллица'))].sort()).toEqual([
      'arimo',
      'cousine',
    ]);
  });
});
