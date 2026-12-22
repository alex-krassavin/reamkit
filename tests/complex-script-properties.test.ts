// §17.3.2.2 w:bCs, §17.3.2.17 w:iCs, §17.3.2.39 w:szCs — Word sets a run
// marked right to left or complex script (w:rtl, w:cs) bold, italic and at the
// size these give, every character of it, and its w:b, w:i and w:sz play no
// part; a run marked neither is set by w:b, w:i and w:sz, its Arabic too (our
// probe cs1, Word for Mac, 20.12). An unstated w:bCs or w:iCs is off and an
// unstated w:szCs is 10 pt, whatever w:b, w:i and w:sz say, at any layer;
// 12 pt in a package with no w:rPrDefault (cs2a, cs2b, cs2c).
import { readFileSync } from 'node:fs';
import { dirname, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

import { describe, expect, it } from 'vitest';

import { buildDoc } from './fixtures/build-doc';
import { buildDocxFromBody } from './fixtures/build-docx';
import type { DocFormatRun } from './fixtures/build-doc';
import type { FlowDoc } from '@/core/ir/flow';
import { Ream } from '@/core/converter/ream';
import { flowAsTypeset } from '@/core/converter/project';
import { EMPTY_STYLE_SHEET, resolveRunProperties } from '@/core/style-cascade';
import { PdfFile } from '@/pdf-reader/document';
import { readDoc } from '@/word/doc/doc-reader';
import { writeDocx } from '@/word/docx-writer';

const AR = 'عربي';

/** Each run of the body's paragraphs, resolved: bold, italic and size. */
const runs = (flow: FlowDoc): Array<[boolean, boolean, number]> =>
  flow.body.flatMap((el) =>
    el.kind === 'paragraph'
      ? el.paragraph.runs.flatMap((r) => {
          const p = r.properties;
          return 'text' in r ? [[p.bold === true, p.italic === true, p.fontSizePt ?? 0]] : [];
        })
      : [],
  ) as Array<[boolean, boolean, number]>;

const STYLES =
  '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>' +
  '<w:style w:type="paragraph" w:styleId="PB"><w:name w:val="PB"/><w:basedOn w:val="Normal"/>' +
  '<w:rPr><w:b/></w:rPr></w:style>' +
  '<w:style w:type="paragraph" w:styleId="PBCs"><w:name w:val="PBCs"/><w:basedOn w:val="Normal"/>' +
  '<w:rPr><w:bCs/></w:rPr></w:style>' +
  '<w:style w:type="character" w:styleId="SzOnly"><w:name w:val="SzOnly"/><w:rPr><w:sz w:val="36"/></w:rPr></w:style>' +
  '<w:style w:type="character" w:styleId="SzCsOnly"><w:name w:val="SzCsOnly"/><w:rPr><w:szCs w:val="36"/></w:rPr></w:style>' +
  '<w:style w:type="character" w:styleId="CsBold"><w:name w:val="CsBold"/><w:rPr><w:bCs/><w:iCs/></w:rPr></w:style>';

const DEFAULTS_SZ24 =
  '<w:docDefaults><w:rPrDefault><w:rPr><w:sz w:val="24"/></w:rPr></w:rPrDefault></w:docDefaults>';

/** One paragraph of style `pStyle` holding one run of `text` with `rPr`. */
const para = (rPr: string, text = AR, pStyle?: string): string =>
  `<w:p><w:pPr>${pStyle ? `<w:pStyle w:val="${pStyle}"/>` : ''}<w:bidi/></w:pPr>` +
  `<w:r><w:rPr>${rPr}</w:rPr><w:t>${text}</w:t></w:r></w:p>`;

const docx = (paras: ReadonlyArray<string>, defaults = DEFAULTS_SZ24): FlowDoc =>
  Ream.parse(buildDocxFromBody(paras.join(''), { stylesXml: defaults + STYLES })).flow;

describe('a .docx run marked w:rtl or w:cs is set by its complex-script properties', () => {
  it('takes w:bCs, w:iCs and w:szCs, at every layer, and none of w:b, w:i and w:sz', () => {
    const flow = docx([
      para('<w:rtl/>'),
      para('<w:b/><w:i/><w:sz w:val="28"/><w:rtl/>'),
      para('<w:bCs/><w:iCs/><w:szCs w:val="28"/><w:rtl/>'),
      para('<w:rStyle w:val="SzOnly"/><w:rtl/>'),
      para('<w:rStyle w:val="SzCsOnly"/><w:rtl/>'),
      para('<w:rStyle w:val="CsBold"/><w:rtl/>'),
      para('<w:rtl/>', AR, 'PB'),
      para('<w:rtl/>', AR, 'PBCs'),
      para('<w:b/><w:bCs w:val="0"/><w:rtl/>'),
      para('<w:b/><w:sz w:val="28"/><w:rtl/>', 'abc'),
      para('<w:bCs/><w:szCs w:val="28"/><w:cs/>', 'abc'),
    ]);
    expect(runs(flow)).toEqual([
      [false, false, 10],
      [false, false, 10],
      [true, true, 14],
      [false, false, 10],
      [false, false, 18],
      [true, true, 10],
      [false, false, 10],
      [true, false, 10],
      [false, false, 10],
      [false, false, 10],
      [true, false, 14],
    ]);
  });

  it('leaves a run marked neither to w:b, w:i and w:sz, its Arabic too', () => {
    const flow = docx([
      para(''),
      para('<w:b/><w:i/><w:sz w:val="28"/>'),
      para('<w:bCs/><w:iCs/><w:szCs w:val="28"/>'),
      para('<w:rStyle w:val="SzCsOnly"/>', 'abc'),
      para('<w:rtl w:val="0"/><w:bCs/><w:szCs w:val="28"/>'),
    ]);
    expect(runs(flow)).toEqual([
      [false, false, 12],
      [true, true, 14],
      [false, false, 12],
      [false, false, 12],
      [false, false, 12],
    ]);
  });

  it('sets an unstated w:szCs at 10 pt under any w:rPrDefault, 12 pt with none', () => {
    const rtl = [para('<w:rtl/>'), para('<w:sz w:val="28"/><w:rtl/>')];
    const stated =
      '<w:docDefaults><w:rPrDefault><w:rPr><w:szCs w:val="32"/></w:rPr></w:rPrDefault></w:docDefaults>';
    expect(runs(docx(rtl, '<w:docDefaults><w:rPrDefault/></w:docDefaults>'))).toEqual([
      [false, false, 10],
      [false, false, 10],
    ]);
    expect(runs(docx(rtl, stated))).toEqual([
      [false, false, 16],
      [false, false, 16],
    ]);
    expect(runs(docx(rtl, ''))).toEqual([
      [false, false, 12],
      [false, false, 12],
    ]);
    expect(runs(Ream.parse(buildDocxFromBody(rtl.join(''))).flow)).toEqual([
      [false, false, 12],
      [false, false, 12],
    ]);
  });

  it('keeps that size under the word profile, which fills only an unstated w:sz', () => {
    const flow = docx(
      [para('<w:rtl/>'), para('<w:szCs w:val="28"/><w:rtl/>'), para('', 'abc')],
      '<w:docDefaults><w:rPrDefault/></w:docDefaults>',
    );
    expect(runs(flowAsTypeset(flow, 'word'))).toEqual([
      [false, false, 10],
      [false, false, 14],
      [false, false, 10],
    ]);
  });

  it('resolves a resolved run to itself, and writes it back as it is set', () => {
    const flow = docx([
      para('<w:b/><w:sz w:val="28"/><w:rtl/>'),
      para('<w:bCs/><w:iCs/><w:szCs w:val="28"/><w:rtl/>'),
    ]);
    const [first] = flow.body.flatMap((el) => (el.kind === 'paragraph' ? [el.paragraph] : []));
    const run = first!.runs[0]!.properties;
    const again = resolveRunProperties({ ...run }, first!.properties, flow.styles);
    expect([again.bold, again.italic, again.fontSizePt]).toEqual([false, false, 10]);
    const back = Ream.parse(writeDocx(flow).bytes).flow;
    expect(runs(back)).toEqual([
      [false, false, 10],
      [true, true, 14],
    ]);
  });

  it('leaves a right-to-left run of any other source to its own bold and size', () => {
    const r = resolveRunProperties(
      { rtl: true, bold: true, fontSizePt: 14 as never },
      {},
      EMPTY_STYLE_SHEET,
    );
    expect([r.bold, r.fontSizePt]).toEqual([true, 14]);
  });
});

describe('a .doc run marked sprmCFBiDi or sprmCFComplexScripts', () => {
  const doc = (formatRuns: ReadonlyArray<Omit<DocFormatRun, 'length'>>): FlowDoc =>
    readDoc(
      buildDoc([{ text: formatRuns.map(() => `${AR}\r`).join(''), compressed: false }], {
        formatRuns: formatRuns.map((f) => ({ length: AR.length + 1, ...f })),
      }),
    ).doc;

  it('takes sprmCFBoldBi, sprmCFItalicBi and sprmCHpsBi, 20 half-points unstated', () => {
    expect(
      runs(
        doc([
          { rtl: true, bold: true, italic: true, sizeHalfPts: 28 },
          { rtl: true, boldBi: true, italicBi: true, sizeBiHalfPts: 28 },
          { complexScript: true, sizeHalfPts: 32, sizeBiHalfPts: 24 },
          { bold: true, sizeHalfPts: 28, boldBi: false, sizeBiHalfPts: 36 },
        ]),
      ),
    ).toEqual([
      [false, false, 10],
      [true, true, 14],
      [false, false, 12],
      [true, false, 14],
    ]);
  });
});

// Word draws the italic of a run marked w:rtl in the run's upright faces,
// leaning by 0.34 (0.3398 in every slanted span of cs1), the Latin and the
// digits too; a run marked w:cs alone is set in its italic faces.
describe('an italic run marked w:rtl, under the word profile', () => {
  const here = dirname(fileURLToPath(import.meta.url));
  const FONTS = {
    regular: new Uint8Array(readFileSync(resolve(here, 'fixtures/fonts/Arimo-Regular.ttf'))),
  };
  const leans = (flow: FlowDoc): Array<[boolean, number | undefined]> =>
    flow.body.flatMap((el) =>
      el.kind === 'paragraph'
        ? el.paragraph.runs.map((r): [boolean, number | undefined] => {
            const p = r.properties;
            return [p.italic === true, p.italicShear];
          })
        : [],
    );

  it('is set upright, leaning, where a w:cs run and an unmarked one keep their italic', () => {
    const flow = docx([
      para('<w:iCs/><w:rtl/>'),
      para('<w:i/><w:iCs/><w:rtl/>', 'abc 12'),
      para('<w:iCs/><w:cs/>'),
      para('<w:i/>', 'abc'),
      para('<w:i/><w:rtl/>'),
    ]);
    expect(leans(flowAsTypeset(flow, 'word'))).toEqual([
      [false, 0.34],
      [false, 0.34],
      [true, undefined],
      [true, undefined],
      [false, undefined],
    ]);
    expect(leans(flowAsTypeset(flow, 'ream'))).toEqual([
      [true, undefined],
      [true, undefined],
      [true, undefined],
      [true, undefined],
      [false, undefined],
    ]);
  });

  it('keeps its italic under Hebrew, Yiddish, Syriac and Divehi, as Word does', () => {
    // lang1 and lang3 (22.12): Arial Italic and Times New Roman Italic under
    // these, a list's number too, the upright faces leaning under any other.
    const italic = (lang: string): readonly [boolean, number | undefined] => {
      const rPr = `<w:iCs/><w:rtl/><w:lang w:bidi="${lang}"/>`;
      return leans(flowAsTypeset(docx([para(rPr, 'abc')]), 'word'))[0]!;
    };
    for (const lang of ['he-IL', 'he', 'yi', 'yi-Hebr', 'syr-SY', 'dv-MV']) {
      expect(italic(lang), lang).toEqual([true, undefined]);
    }
    for (const lang of ['ar-SA', 'fa-IR', 'ur-PK', 'ug-CN', 'lad-IL', 'en-US', 'ja-JP']) {
      expect(italic(lang), lang).toEqual([false, 0.34]);
    }
  });

  it('leans so in the PDF and the SVG, and as a faked italic leans under ream', async () => {
    const source = buildDocxFromBody(para('<w:iCs/><w:rtl/>', 'abc'));
    const content = async (layoutProfile: 'word' | 'ream'): Promise<string> => {
      const file = PdfFile.parse(
        await Ream.parse(source).convert('pdf', { fonts: FONTS, layoutProfile }),
      );
      return new TextDecoder('latin1').decode(file.pageContent(file.pages()[0]!));
    };
    expect(await content('word')).toMatch(/1 0 0\.34 1 [\d.]+ [\d.]+ Tm/);
    expect(await content('ream')).toMatch(/1 0 0\.213 1 [\d.]+ [\d.]+ Tm/);
    const svg = new TextDecoder().decode(
      await Ream.parse(source).convert('svg', { fonts: FONTS, layoutProfile: 'word' }),
    );
    expect(svg).toMatch(/matrix\([\d.]+ 0 4\.08 -12 /);
  });
});
