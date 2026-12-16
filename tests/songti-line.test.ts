// Songti SC and Songti TC, the system's, are East Asian faces Word for Mac
// sets on its rule for one (see `eastAsianLine`): 1.3 times their hhea line,
// 1060 + 340 of 1000, the gap left out, 21.84 pt at 12 pt. Ream had no line
// for them and set their Han on Batang's, 15.61 pt. Word's PDF of our probe
// named1 (16.12): a row of Songti SC after a row of Malgun Gothic steps 20.64
// (5.30 + 15.24), Songti TC after it 21.84 (6.60 + 15.24), and the Malgun
// row after that 22.08 (6.60 + 15.46). By their Chinese names they are not
// Songti to Word (named1, namedline1): it reads 宋体-简 and 宋体-繁 as SimSun's
// 宋体, on its line, 15.6 pt, and lacks 宋體-簡 and 宋體-繁, whose Han it sets in
// Yu Gothic, 17.04 to 17.28. Ream stood all four on Songti's line.

import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import type { SubstituteKey } from '@/core/fonts';
import type { TextLineItem } from '@/layout/page-doc';
import type { LayoutProfile } from '@/layout/styled-layout';
import { Ream } from '@/core/converter/ream';
import { flowRenderOptions } from '@/core/converter/project';
import { FontRegistry } from '@/core/font';
import { buildTrueType } from '@/core/font/ttf-build';
import { layoutStyledDocument } from '@/layout/styled-layout';

const HAN = 0x6f22;

/** Noto Sans SC as far as these tests need it: one ideograph, an em of 1000. */
const SC = buildTrueType({
  family: 'Test SC',
  bold: false,
  italic: false,
  postScriptName: 'TestSC',
  glyphs: [
    { codePoints: [0x20], outline: [], advance: 224 },
    {
      codePoints: [HAN],
      outline: [
        { op: 'move' as const, x: 50, y: -50 },
        { op: 'line' as const, x: 950, y: -50 },
        { op: 'line' as const, x: 950, y: 850 },
        { op: 'close' as const },
      ],
      advance: 1000,
    },
  ],
  ascent: 1160,
  descent: -288,
  fsType: 0,
});

const registries = new Map<SubstituteKey, FontRegistry>([
  [
    'arimo',
    FontRegistry.fromBytes({
      regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Arimo-Regular.ttf')),
    }),
  ],
  ['sc', FontRegistry.fromBytes({ regular: SC })],
]);

const STYLES =
  '<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/>' +
  '<w:sz w:val="24"/><w:szCs w:val="24"/><w:lang w:val="en-US"/></w:rPr></w:rPrDefault>' +
  '<w:pPrDefault><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr></w:pPrDefault>' +
  '</w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>';

/** Three 12 pt paragraphs of Han in `family`: the step between their baselines. */
const step = (family: string, layoutProfile: LayoutProfile = 'word'): number => {
  const p =
    `<w:p><w:r><w:rPr><w:rFonts w:ascii="${family}" w:hAnsi="${family}" w:eastAsia="${family}"/>` +
    `</w:rPr><w:t>${String.fromCodePoint(HAN).repeat(4)}</w:t></w:r></w:p>`;
  const flow = Ream.parse(buildDocxFromBody(p + p + p, { stylesXml: STYLES })).flow;
  const lines = layoutStyledDocument(flow.body, {
    registry: registries.get('arimo')!,
    registriesByFamily: registries,
    ...flowRenderOptions(flow),
    layoutProfile,
  }).pages[0]!.commands.filter((c): c is TextLineItem => c.type === 'line');
  return lines[1]!.baselineY - lines[0]!.baselineY;
};

describe("Songti's Han", () => {
  it("stands on Songti's line, by its English names", () => {
    const line = (12 * (1060 + 210 + 340 + 210)) / 1000;
    expect(line).toBeCloseTo(21.84, 6);
    for (const family of ['Songti SC', 'Songti TC']) expect(step(family)).toBeCloseTo(line, 6);
  });

  it("stands on SimSun's line by 宋体-简, and on Yu Gothic's by 宋體-簡, a name Word lacks", () => {
    const simsun = (12 * (258 + 74)) / 256;
    const yu = (12 * (1802 + 339 + 455 + 339)) / 2048;
    for (const family of ['宋体-简', '宋体-繁']) {
      expect(step(family), family).toBeCloseTo(simsun, 6);
      expect(step(family, 'ream'), family).toBeCloseTo(simsun, 6);
    }
    for (const family of ['宋體-簡', '宋體-繁']) expect(step(family), family).toBeCloseTo(yu, 6);
  });

  it("and under 'ream', whose lines of a Word document are Word's", () => {
    expect(step('Songti SC', 'ream')).toBeCloseTo((12 * 1820) / 1000, 6);
  });
});
