// The line Word for Mac sets its faces at, measured in its PDFs of our probes
// lines1 to lines4 (16.12): a 72 pt x in each face between two 72 pt Arial
// lines. Word sets each face at its own line, its hhea line or Word's East
// Asian rule, whatever face Ream draws it with (here Arimo, whose line is
// Arial's), and each cut at its own face's line.

import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import type { SubstituteKey } from '@/core/fonts';
import type { TextLineItem } from '@/layout/page-doc';
import { Ream } from '@/core/converter/ream';
import { flowRenderOptions } from '@/core/converter/project';
import { FontRegistry } from '@/core/font';
import { buildTrueType } from '@/core/font/ttf-build';
import { layoutStyledDocument } from '@/layout/styled-layout';

const ARIMO = FontRegistry.fromBytes({
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Arimo-Regular.ttf')),
});

/** A symbol face as far as these tests need it: ①, ❘ and 🞙, two em above and 0.7 below. */
const SYMBOLS = FontRegistry.fromBytes({
  regular: buildTrueType({
    family: 'Test Symbols',
    bold: false,
    italic: false,
    postScriptName: 'TestSymbols',
    glyphs: [
      { codePoints: [0x20], outline: [], advance: 260 },
      {
        codePoints: [0x2460, 0x2758, 0x1f799],
        outline: [
          { op: 'move', x: 50, y: 0 },
          { op: 'line', x: 650, y: 0 },
          { op: 'line', x: 650, y: 600 },
          { op: 'close' },
        ],
        advance: 700,
      },
    ],
    ascent: 2000,
    descent: -700,
    fsType: 0,
  }),
});

/** A Korean face as far as these tests need it: 한, 1.5 em above and 0.5 below. */
const KOREAN = FontRegistry.fromBytes({
  regular: buildTrueType({
    family: 'Test Korean',
    bold: false,
    italic: false,
    postScriptName: 'TestKorean',
    glyphs: [
      { codePoints: [0x20], outline: [], advance: 260 },
      {
        codePoints: [0xd55c],
        outline: [
          { op: 'move', x: 50, y: 0 },
          { op: 'line', x: 950, y: 0 },
          { op: 'line', x: 950, y: 800 },
          { op: 'close' },
        ],
        advance: 1000,
      },
    ],
    ascent: 1500,
    descent: -500,
    fsType: 0,
  }),
});

/** Arimo for every family here, the symbol and Korean faces for what it lacks. */
const REGISTRIES = new Map<SubstituteKey, FontRegistry>([
  ['arimo', ARIMO],
  ['tinos', ARIMO],
  ['symbols1', SYMBOLS],
  ['symbols2', SYMBOLS],
  ['kr', KOREAN],
]);

const STYLES =
  '<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/>' +
  '<w:sz w:val="24"/><w:szCs w:val="24"/><w:lang w:val="en-US"/></w:rPr></w:rPrDefault>' +
  '<w:pPrDefault><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr></w:pPrDefault>' +
  '</w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>';

const run = (face: string, cut = '', text = 'x'): string =>
  `<w:r><w:rPr><w:rFonts w:ascii="${face}" w:hAnsi="${face}" w:eastAsia="${face}"/>` +
  (cut.includes('b') ? '<w:b/>' : '') +
  (cut.includes('i') ? '<w:i/>' : '') +
  `<w:sz w:val="144"/></w:rPr><w:t>${text}</w:t></w:r>`;

/**
 * The part above and the part below the baseline of a line of one 72 pt `x`
 * in `face`, in 2048ths of its size, between two lines of 72 pt Arial (whose
 * below and above parts are 434 and 1921 of 2048).
 */
const line = (
  face: string,
  cut = '',
  text = 'x',
  content?: string,
): { above: number; below: number } => {
  const arial = `<w:p>${run('Arial')}</w:p>`;
  const body = arial + `<w:p>${content ?? run(face, cut, text)}</w:p>` + arial;
  const flow = Ream.parse(buildDocxFromBody(body, { stylesXml: STYLES })).flow;
  const ys = layoutStyledDocument(flow.body, {
    registry: ARIMO,
    registriesByFamily: REGISTRIES,
    ...flowRenderOptions(flow),
    layoutProfile: 'word',
  })
    .pages[0]!.commands.filter((c): c is TextLineItem => c.type === 'line')
    .map((l) => l.baselineY);
  const units = (pt: number): number => (pt * 2048) / 72;
  return { above: units(ys[1]! - ys[0]!) - 434, below: units(ys[2]! - ys[1]!) - 1921 };
};

describe('the line Word sets its faces at', () => {
  it("is a face's own, whatever face draws it", () => {
    // Word: Gabriola 2836 above and 646 below (its hhea line 1400, gap 1434 and
    // 648); Zapfino 3839 and 3076 (3840, 3077); Geneva 2222 and 509.
    expect(line('Gabriola')).toEqual({
      above: expect.closeTo(2834, 0),
      below: expect.closeTo(648, 0),
    });
    expect(line('Zapfino')).toEqual({
      above: expect.closeTo(3840, 0),
      below: expect.closeTo(3077, 0),
    });
    expect(line('Geneva').above).toBeCloseTo(2219, 0);
  });

  it("is each cut's own face's", () => {
    // Word: bold Helvetica Neue 2058 and 441 (its bold face 2056 and 444, the
    // regular 2007 and 436); bold Calisto MT 1771 above (its bold face's 1766,
    // the regular's 1894); a bold italic Didot, which has no such face, 2044
    // and 598, Didot Bold's 2038 and 602.
    expect(line('Helvetica Neue')).toEqual({
      above: expect.closeTo(2007, 0),
      below: expect.closeTo(436, 0),
    });
    expect(line('Helvetica Neue', 'b')).toEqual({
      above: expect.closeTo(2056, 0),
      below: expect.closeTo(444, 0),
    });
    expect(line('Calisto MT').above).toBeCloseTo(1894, 0);
    expect(line('Calisto MT', 'b')).toEqual({
      above: expect.closeTo(1766, 0),
      below: expect.closeTo(653, 0),
    });
    expect(line('Didot', 'bi')).toEqual({
      above: expect.closeTo(2038, 0),
      below: expect.closeTo(602, 0),
    });
  });

  it("is Word's East Asian rule for an East Asian face, with or without code pages", () => {
    // Word: Brush Script MT, whose code pages name Chinese and Japanese, 2201
    // above and 1062 below (1820 and 692, 1.3 times: 2197 and 1069);
    // AppleMyungjo, which has no OS/2 table, 2146 and 1014 (1780 and 651:
    // 2146 and 1017); Apple SD Gothic Neo 2215 and 980 (2212 and 983).
    expect(line('Brush Script MT')).toEqual({
      above: expect.closeTo(2197, 0),
      below: expect.closeTo(1069, 0),
    });
    expect(line('AppleMyungjo')).toEqual({
      above: expect.closeTo(2146, 0),
      below: expect.closeTo(1017, 0),
    });
    expect(line('Apple SD Gothic Neo').above).toBeCloseTo(2212, 0);
  });

  it('is not the line of a character the face is drawn without', () => {
    // A character Palatino's stand-in lacks is drawn in the symbol face Ream
    // falls back to, and stands on that face's line (4096 and 1434), not on
    // Palatino's (1685 and 568), which its x stands on.
    expect(line('Palatino')).toEqual({
      above: expect.closeTo(1685, 0),
      below: expect.closeTo(568, 0),
    });
    expect(line('Palatino', '', `x${String.fromCodePoint(0x1f799)}`)).toEqual({
      above: expect.closeTo(4096, 0),
      below: expect.closeTo(1434, 0),
    });
  });

  it('is, for a symbol the face lacks, the line of the face Word draws it in', () => {
    // Word draws a ① the face lacks in Cambria Math, a ☒ in Segoe UI Symbol,
    // whatever the face (our probe symfall1), on their lines: 1946 over 455
    // and 2210 over 514, whatever face Ream draws them in.
    expect(line('Palatino', '', `x${String.fromCodePoint(0x2460)}`)).toEqual({
      above: expect.closeTo(1946, 0),
      below: expect.closeTo(568, 0),
    });
    expect(line('Palatino', '', `x${String.fromCodePoint(0x2758)}`)).toEqual({
      above: expect.closeTo(2210, 0),
      below: expect.closeTo(568, 0),
    });
    // Word's Arial lacks the heavy box-drawing line Arimo has: Word draws it
    // in MS Gothic, on MS Gothic's line, 15.60 pt at 12 pt, a third of an em
    // more than Arial's 13.80; its thin one is Arial's own.
    expect(line('Arial', '', String.fromCodePoint(0x2501))).toEqual({
      above: expect.closeTo(2064, 0),
      below: expect.closeTo(592, 0),
    });
    expect(line('Arial', '', String.fromCodePoint(0x2500))).toEqual({
      above: expect.closeTo(1921, 0),
      below: expect.closeTo(434, 0),
    });
    // What Word's own face holds it draws itself, on its own line, whatever
    // Ream's stand-in holds: Arial its ♥ (arrowctx1), MS Gothic its ☒, on MS
    // Gothic's line, 15.60 pt at 12 pt (hintline1), where Ream's stand-in for
    // it has no ☒.
    expect(line('Arial', '', String.fromCodePoint(0x2665))).toEqual({
      above: expect.closeTo(1921, 0),
      below: expect.closeTo(434, 0),
    });
    expect(line('MS Gothic', '', String.fromCodePoint(0x2612))).toEqual(line('MS Gothic'));
  });

  it('is, for punctuation, a letterlike symbol or a number form the face lacks, the line of the face Word draws it in', () => {
    // Word's Arial lacks the ⁱ and ※ Arimo has: Word draws ⁱ in Cambria
    // Math, 1946 over 455, and ※ in MS Gothic, 2064 over 592; Times New Roman
    // holds ※ and stands on its own line (our probe symfall2, 17.12).
    expect(line('Arial', '', String.fromCodePoint(0x2071))).toEqual({
      above: expect.closeTo(1946, 0),
      below: expect.closeTo(455, 0),
    });
    expect(line('Arial', '', String.fromCodePoint(0x203b))).toEqual({
      above: expect.closeTo(2064, 0),
      below: expect.closeTo(592, 0),
    });
    expect(line('Times New Roman', '', String.fromCodePoint(0x203b))).toEqual(
      line('Times New Roman'),
    );
    // A ⃀ none of the three holds Word draws in Segoe UI, and Segoe UI itself
    // stands at 2210 over 514, as Segoe UI Symbol does (fallline1, 17.12).
    const segoe = { above: expect.closeTo(2210, 0), below: expect.closeTo(514, 0) };
    expect(line('Times New Roman', '', String.fromCodePoint(0x20c0))).toEqual(segoe);
    expect(line('Segoe UI')).toEqual(segoe);
  });

  it('is, for a Zapf Dingbats picture, the line of the face Word draws it in', () => {
    // Word has no face of Zapf Dingbats and sets its pictures as Cambria's
    // text, each on the line of the face it draws it in (our probe zapf2):
    // `x`, ❘, which Cambria lacks, in Segoe UI Symbol; `l`, ●, in Times New
    // Roman; byte AB, ♠, in Cambria, whichever face Ream draws them in.
    expect(line('Zapf Dingbats', '', 'x')).toEqual({
      above: expect.closeTo(2210, 0),
      below: expect.closeTo(514, 0),
    });
    expect(line('Zapf Dingbats', '', 'l')).toEqual(line('Times New Roman'));
    expect(line('Zapf Dingbats', '', String.fromCodePoint(0xab))).toEqual({
      above: expect.closeTo(1946, 0),
      below: expect.closeTo(455, 0),
    });
  });

  it("is, for a form checkbox, the run's face's, as Word draws the box itself", () => {
    // Word draws a FORMCHECKBOX, not a face, on the line of the run's face:
    // a box in Times New Roman as far apart as its x (our probe formbox1),
    // where a typed ☐ stands on Segoe UI Symbol's.
    const rPr =
      '<w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/><w:sz w:val="144"/></w:rPr>';
    const field =
      `<w:r>${rPr}<w:fldChar w:fldCharType="begin"><w:ffData><w:name w:val="Check1"/><w:enabled/>` +
      '<w:calcOnExit w:val="0"/><w:checkBox><w:sizeAuto/><w:default w:val="0"/></w:checkBox>' +
      `</w:ffData></w:fldChar></w:r><w:r>${rPr}<w:instrText xml:space="preserve"> FORMCHECKBOX </w:instrText></w:r>` +
      `<w:r>${rPr}<w:fldChar w:fldCharType="end"/></w:r>`;
    expect(line('Times New Roman', '', 'x', field)).toEqual(line('Times New Roman'));
    expect(line('Times New Roman', '', String.fromCodePoint(0x2610))).toEqual({
      above: expect.closeTo(2210, 0),
      below: expect.closeTo(514, 0),
    });
  });

  it('is, for East Asian text, the line of the face Word draws it in, whatever face Ream draws it in', () => {
    // Word: Apple SD Gothic Neo's Hangul 2215 above and 980 below, the line
    // of the face it draws it in (lines5), where Ream draws it in a Korean face
    // it falls back to, not on Malgun Gothic's 2638 and 904.
    expect(line('Apple SD Gothic Neo', '', String.fromCodePoint(0xd55c))).toEqual({
      above: expect.closeTo(2212, 0),
      below: expect.closeTo(983, 0),
    });
  });

  it("is, for a bold Microsoft YaHei, its Light face's", () => {
    // Word: 2618 to 2624 above and 919 below on five rows (lines5, lines6),
    // the line of Microsoft YaHei Light (2619 and 923), though it draws them
    // in Microsoft YaHei Bold, whose line is the regular's 2572 and 941.
    expect(line('Microsoft YaHei')).toEqual({
      above: expect.closeTo(2572, 0),
      below: expect.closeTo(941, 0),
    });
    expect(line('Microsoft YaHei', 'b')).toEqual({
      above: expect.closeTo(2619, 0),
      below: expect.closeTo(923, 0),
    });
    expect(line('Microsoft YaHei', 'bi')).toEqual({
      above: expect.closeTo(2619, 0),
      below: expect.closeTo(923, 0),
    });
  });

  it("is, for a picture face Word reads by byte, the face's own", () => {
    // Word: Monotype Sorts' ❘, its x, 1648 above and 407 below (lines3), its
    // line, where Ream draws ❘ in a symbol face it falls back to.
    expect(line('Monotype Sorts')).toEqual({
      above: expect.closeTo(1641, 0),
      below: expect.closeTo(411, 0),
    });
  });
});
