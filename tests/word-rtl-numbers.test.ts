// A right-to-left run's European numbers, as Word for Mac sets them (our probes
// cd1 to cd4, 20.12). The run's complex-script language, w:lang w:bidi
// (§17.3.2.20), decides two things. Its digits are drawn in the run's ascii
// face, not its cs one, unless that language is Hebrew or Yiddish. Where it is
// Arabic, or unstated, the run reads as if an Arabic letter came first (rule
// W2 of UAX #9): "4-5" is drawn "5-4" and "50%" "%50". The signs a European
// number keeps whole are drawn in its face with it, all but a hyphen-minus.
// After a Latin letter in its run, a number is the letter's and stays in the cs
// face. In any right-to-left run a no-break space splits a number, as "/" does.

import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildDoc } from './fixtures/build-doc';
import { buildDocxFromBody } from './fixtures/build-docx';
import type { FamilyKey } from '@/core/fonts';
import type { FlowDoc } from '@/core/ir/flow';
import type { TextLineItem, TextToken } from '@/layout/page-doc';
import { reorderVisual, segmentLevels } from '@/core/bidi';
import { Ream } from '@/core/converter/ream';
import { flowAsTypeset, flowRenderOptions } from '@/core/converter/project';
import { FontRegistry } from '@/core/font';
import { lineVisualOrder } from '@/layout/line-paint';
import { layoutStyledDocument } from '@/layout/styled-layout';
import { readDoc } from '@/word/doc/doc-reader';

const font = (name: string): Uint8Array =>
  new Uint8Array(readFileSync(`tests/fixtures/fonts/${name}.ttf`));
// A stand-in per family, each a face of its own: Courier New is drawn in
// cousine's, Verdana in arimo's, Times New Roman in tinos's.
const STAND_INS = {
  arimo: font('Roboto-Regular'),
  cousine: font('Roboto-Bold'),
  tinos: font('Roboto-Italic'),
} as const;
const REGS = new Map<FamilyKey, FontRegistry>(
  (Object.keys(STAND_INS) as Array<keyof typeof STAND_INS>).map((k) => [
    k,
    FontRegistry.fromBytes({ regular: STAND_INS[k] }),
  ]),
);

/** The family whose stand-in a token is drawn in. */
function familyOf(t: TextToken): string {
  for (const [key, reg] of REGS)
    if (reg.resolveByStyle(false, false).parsed === t.font.parsed) return key;
  return '?';
}

/** Every visible text token of the laid-out document, in logical order. */
function tokens(flow: FlowDoc, profile: 'word' | 'ream'): Array<TextToken> {
  const laid = layoutStyledDocument(flow.body, {
    registry: REGS.get('arimo')!,
    registriesByFamily: REGS,
    ...flowRenderOptions(flow),
    layoutProfile: profile,
  });
  return laid.pages
    .flatMap((page) => page.commands.filter((c): c is TextLineItem => c.type === 'line'))
    .flatMap((l) => l.line.tokens)
    .filter((t): t is TextToken => t.kind === 'text' && !t.isSpace && t.text !== '');
}

const FONTS = '<w:rFonts w:ascii="Courier New" w:hAnsi="Verdana" w:cs="Times New Roman"/>';

/** A one-paragraph .docx: `text` in a w:rtl run, in `lang` (`w:lang w:bidi`) where given. */
const docx = (text: string, lang?: string): FlowDoc =>
  Ream.parse(
    buildDocxFromBody(
      `<w:p><w:r><w:rPr>${FONTS}<w:rtl/>` +
        (lang === undefined ? '' : `<w:lang w:val="en-US" w:bidi="${lang}"/>`) +
        `</w:rPr><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`,
    ),
  ).flow;

/** Each token's text and the family drawing it. */
const faces = (flow: FlowDoc, profile: 'word' | 'ream' = 'word'): Array<[string, string]> =>
  tokens(flow, profile).map((t) => [t.text, familyOf(t)]);

/** `text` in one w:rtl run, as the bidi algorithm sets it, left to right. */
const drawn = (text: string, lang?: string, model: 'word' | 'embedding' = 'word'): string => {
  const chars = [...text];
  const levels = segmentLevels(
    [{ text, rtl: true, ...(lang !== undefined ? { lang } : {}) }],
    'ltr',
    model,
  );
  return reorderVisual(levels)
    .map((i) => chars[i])
    .join('');
};

describe('a right-to-left run’s European numbers, as Word sets them', () => {
  it('reads the run’s complex-script language', () => {
    const run = (flow: FlowDoc) => {
      const el = flow.body[0];
      return el?.kind === 'paragraph' ? el.paragraph.runs[0]!.properties : undefined;
    };
    expect(run(docx('123', 'he-IL'))?.bidiLang).toBe('he-IL');
    // [MS-DOC] sprmCLidBi, a LCID: 0x040D is Hebrew.
    const doc = readDoc(
      buildDoc([{ text: '123\r', compressed: false }], {
        formatRuns: [{ length: 4, rtl: true, lidBi: 0x040d }],
      }),
    ).doc;
    expect(run(doc)?.bidiLang).toBe('he-IL');
  });

  it('reads one after no letter as Arabic, where the run’s language is Arabic or unstated', () => {
    // cd3, cd4: Word draws "4-5" in a w:rtl run "5-4" under ar-SA, ar-EG and no
    // language, "4-5" under he-IL, yi, fa-IR, en-US and the rest; "50%" "%50"
    // and "50%"; "$50" "50$" and "$50".
    expect(drawn('4-5')).toBe('5-4');
    expect(drawn('4-5', 'ar-SA')).toBe('5-4');
    expect(drawn('50%', 'ar-EG')).toBe('%50');
    expect(drawn('$50', 'ar-SA')).toBe('50$');
    expect(drawn('4-5', 'he-IL')).toBe('4-5');
    expect(drawn('4-5', 'fa-IR')).toBe('4-5');
    expect(drawn('50%', 'he-IL')).toBe('50%');
    // After a Hebrew letter it is European under any language: "ש 4-5" whole.
    expect(drawn('ש 4-5', 'ar-SA')).toBe('4-5 ש');
    // …and a colon, a full stop and a comma keep it whole all the same.
    expect(drawn('1,234.56', 'ar-SA')).toBe('1,234.56');
    // A run of no stated direction, and the 'embedding' model, are UAX #9's.
    expect(drawn('4-5', 'ar-SA', 'embedding')).toBe('4-5');
  });

  it('splits a number at a no-break space in a right-to-left run', () => {
    // cd2, cd3: "1 2" with a no-break space is drawn "2 1" under ar-SA and he-IL.
    expect(drawn('1 2', 'he-IL')).toBe('2 1');
    expect(drawn('1 2', 'ar-SA')).toBe('2 1');
  });

  it('sets the layout’s levels by the run’s language', () => {
    const levels = (flow: FlowDoc) => tokens(flow, 'word').map((t) => [t.text, t.bidiLevel]);
    expect(levels(docx('4-5'))).toEqual([
      ['4', 2],
      ['-', 1],
      ['5', 2],
    ]);
    expect(levels(docx('4-5', 'he-IL'))).toEqual([['4-5', 2]]);
  });

  it('draws them in the run’s ascii face', () => {
    // cd1, cd2: "0123456789" in a w:rtl run whose ascii font is Courier New
    // and whose cs one is Arial is drawn in Courier New, under every bidi
    // language but Hebrew and Yiddish; "1,234.56" whole.
    expect(faces(docx('123 456'))).toEqual([
      ['123', 'cousine'],
      ['456', 'cousine'],
    ]);
    expect(faces(docx('1,234.56', 'fa-IR'))).toEqual([['1,234.56', 'cousine']]);
    // The signs it keeps whole with it, but for a hyphen-minus (cd4): "ש 1+2",
    // "ש 5%" and "ש $5" in Courier New, the "-" of "ש 1-2" in Arial.
    const signs = faces(docx('ש 1+2 5% $5 1-2'));
    expect(signs).toContainEqual(['1+2', 'cousine']);
    expect(signs).toContainEqual(['5%', 'cousine']);
    expect(signs).toContainEqual(['$5', 'cousine']);
    expect(signs).toContainEqual(['-', 'tinos']);
  });

  it('keeps them in the cs face under Hebrew, after a Latin letter, and under ream', () => {
    expect(faces(docx('123 456', 'he-IL'))).toEqual([
      ['123', 'tinos'],
      ['456', 'tinos'],
    ]);
    expect(faces(docx('yi 123', 'yi'))).toEqual([
      ['yi', 'tinos'],
      ['123', 'tinos'],
    ]);
    // cd2: "a 123" all in Arial; "a1b2c3" too.
    expect(faces(docx('a 123'))).toEqual([
      ['a', 'tinos'],
      ['123', 'tinos'],
    ]);
    expect(faces(docx('123 456'), 'ream')).toEqual([
      ['123', 'tinos'],
      ['456', 'tinos'],
    ]);
  });

  it('sets a .doc’s the same', () => {
    const doc = (lidBi?: number): FlowDoc =>
      readDoc(
        buildDoc([{ text: '123\r', compressed: false }], {
          fonts: ['Courier New', 'Verdana', 'Times New Roman'],
          formatRuns: [
            {
              length: 4,
              fontAscii: 0,
              fontOther: 1,
              fontBi: 2,
              rtl: true,
              ...(lidBi !== undefined ? { lidBi } : {}),
            },
          ],
        }),
      ).doc;
    expect(faces(doc())).toEqual([['123', 'cousine']]);
    expect(faces(doc(0x0401))).toEqual([['123', 'cousine']]);
    expect(faces(doc(0x040d))).toEqual([['123', 'tinos']]);
  });

  it('splits the run where a number stands, under word alone', () => {
    const flow = docx('abc ש 1,234.56 x 1-2 5%');
    const pieces = (f: FlowDoc) => {
      const el = f.body[0];
      return el?.kind === 'paragraph'
        ? el.paragraph.runs.map((r) => [r.text, r.properties.europeanNumber === true])
        : [];
    };
    expect(pieces(flow)).toEqual([['abc ש 1,234.56 x 1-2 5%', false]]);
    // "abc" is Latin, and the number after it is the Latin letter's; "ש"
    // gives the next one back to Word's rule, and the one after "x" is the
    // letter's again.
    expect(pieces(flowAsTypeset(flow, 'word'))).toEqual([
      ['abc ש ', false],
      ['1,234.56', true],
      [' x 1-2 5%', false],
    ]);
    const typeset = flowAsTypeset(flow, 'word');
    expect(flowAsTypeset(typeset, 'word').body).toBe(typeset.body);
  });

  it('reads a stretch anew where its runs’ language changes', () => {
    // ml1, ml2: "12-34" under ar-SA is drawn "34-12" after a run "ש " under
    // he-IL or ar-EG, "12-34" after one under ar-SA or none; under he-IL
    // "12-34" after a run "ع " under yi, "34-12" after one under he-IL.
    const visual = (runs: Array<[string, string | undefined]>, model: 'word' | 'embedding') => {
      const chars = [...runs.map(([text]) => text).join('')];
      const segments = runs.map(([text, lang]) => ({
        text,
        rtl: true,
        ...(lang !== undefined ? { lang } : {}),
      }));
      return reorderVisual(segmentLevels(segments, 'ltr', model))
        .map((i) => chars[i])
        .join('');
    };
    expect(
      visual(
        [
          ['ש ', 'he-IL'],
          ['12-34', 'ar-SA'],
        ],
        'word',
      ),
    ).toBe('34-12 ש');
    expect(
      visual(
        [
          ['ש ', 'ar-EG'],
          ['12-34', 'ar-SA'],
        ],
        'word',
      ),
    ).toBe('34-12 ש');
    expect(
      visual(
        [
          ['ש ', 'ar-SA'],
          ['12-34', 'ar-SA'],
        ],
        'word',
      ),
    ).toBe('12-34 ש');
    expect(
      visual(
        [
          ['ש ', undefined],
          ['12-34', 'ar-SA'],
        ],
        'word',
      ),
    ).toBe('12-34 ש');
    expect(
      visual(
        [
          ['ع ', 'yi'],
          ['12-34', 'he-IL'],
        ],
        'word',
      ),
    ).toBe('12-34 ع');
    expect(
      visual(
        [
          ['ع ', 'he-IL'],
          ['12-34', 'he-IL'],
        ],
        'word',
      ),
    ).toBe('34-12 ع');
    // The run before reads on into the next under 'embedding'.
    expect(
      visual(
        [
          ['ש ', 'he-IL'],
          ['12-34', 'ar-SA'],
        ],
        'embedding',
      ),
    ).toBe('12-34 ש');
    // A number after a Latin letter of a run in another language is no longer
    // the letter's (rule W7): ar-SA's "a", ar-EG's "12" in Courier New.
    const flow = Ream.parse(
      buildDocxFromBody(
        `<w:p><w:r><w:rPr>${FONTS}<w:rtl/><w:lang w:val="en-US" w:bidi="ar-SA"/></w:rPr>` +
          '<w:t>a</w:t></w:r>' +
          `<w:r><w:rPr>${FONTS}<w:rtl/><w:lang w:val="en-US" w:bidi="ar-EG"/></w:rPr>` +
          '<w:t>12</w:t></w:r></w:p>',
      ),
    ).flow;
    expect(faces(flow)).toEqual([
      ['a', 'tinos'],
      ['12', 'cousine'],
    ]);
  });

  it('draws a note’s mark and a page number in the ascii face', () => {
    // nf1, nf2: a footnote's "12" in Courier New under ar-SA and he-IL alike,
    // in the text and in the note; a page's "56" in Courier New under ar-SA,
    // in Arial (here the cs face, Times New Roman) under he-IL. The fields
    // store 7 and stand on page 1.
    const rpr = (lang: string, extra = '') =>
      `<w:rPr>${FONTS}${extra}<w:rtl/><w:lang w:val="en-US" w:bidi="${lang}"/></w:rPr>`;
    const t = (text: string, lang: string) =>
      `<w:r>${rpr(lang)}<w:t xml:space="preserve">${text}</w:t></w:r>`;
    const page = (lang: string) =>
      `<w:r>${rpr(lang)}<w:fldChar w:fldCharType="begin"/></w:r>` +
      `<w:r>${rpr(lang)}<w:instrText xml:space="preserve"> PAGE </w:instrText></w:r>` +
      `<w:r>${rpr(lang)}<w:fldChar w:fldCharType="separate"/></w:r>` +
      `<w:r>${rpr(lang)}<w:t>7</w:t></w:r>` +
      `<w:r>${rpr(lang)}<w:fldChar w:fldCharType="end"/></w:r>`;
    const sup = '<w:vertAlign w:val="superscript"/>';
    const flow = Ream.parse(
      buildDocxFromBody(
        `<w:p>${t('טקסט ', 'he-IL')}<w:r>${rpr('he-IL', sup)}<w:footnoteReference w:id="1"/></w:r>` +
          `${t(' טקסט', 'he-IL')}</w:p>` +
          `<w:p>${t('نص ', 'ar-SA')}${page('ar-SA')}${t(' نص', 'ar-SA')}</w:p>` +
          `<w:p>${t('טקסט ', 'he-IL')}${page('he-IL')}${t(' טקסט', 'he-IL')}</w:p>`,
        {
          footnotesXml:
            `<w:footnote w:id="1"><w:p><w:r>${rpr('he-IL', sup)}<w:footnoteRef/></w:r>` +
            `${t(' הערה', 'he-IL')}</w:p></w:footnote>`,
        },
      ),
    ).flow;
    const digits = (profile: 'word' | 'ream') =>
      faces(flow, profile).filter(([text]) => /^[0-9]+$/u.test(text));
    expect(digits('word')).toEqual([
      ['1', 'cousine'],
      ['1', 'cousine'],
      ['1', 'tinos'],
      ['1', 'cousine'],
    ]);
    expect(digits('ream').map(([, face]) => face)).toEqual(['tinos', 'tinos', 'tinos', 'tinos']);
  });

  it('sets a note’s mark in the direction of what stands before it', () => {
    // nf2-nf4: at the start of a left-to-right paragraph a mark marked w:rtl
    // stands to the left of the right-to-left text after it; between two
    // right-to-left runs one not marked so stands inside them; in a
    // right-to-left paragraph one not marked joins "ab " and " cd".
    const visual = (
      segments: Array<{ text: string; rtl?: boolean; lang?: string; noteMark?: boolean }>,
      base: 'ltr' | 'rtl',
      model: 'word' | 'embedding' = 'word',
    ) => {
      const chars = [...segments.map(({ text }) => text).join('')];
      return reorderVisual(segmentLevels(segments, base, model))
        .map((i) => chars[i])
        .join('');
    };
    const first = [
      { text: '12', rtl: true, lang: 'ar-SA', noteMark: true },
      { text: ' نص', rtl: true, lang: 'ar-SA' },
    ];
    expect(visual(first, 'ltr')).toBe('12صن ');
    expect(visual(first, 'ltr', 'embedding')).toBe('صن 12');
    const between = [
      { text: 'نص ', rtl: true, lang: 'ar-SA' },
      { text: '15', noteMark: true },
      { text: ' نص', rtl: true, lang: 'ar-SA' },
    ];
    expect(visual(between, 'ltr')).toBe('صن 15 صن');
    // Plain digits there keep a stretch of their own (bidi1, nf3).
    expect(
      visual(
        between.map(({ noteMark: _mark, ...plain }) => plain),
        'ltr',
      ),
    ).toBe(' صن15صن ');
    expect(visual([{ text: 'ab ' }, { text: '18', noteMark: true }, { text: ' cd' }], 'rtl')).toBe(
      'ab 18 cd',
    );
  });

  it('sets the runs after a mark that ends a right-to-left stretch inside it, apart from the mark', () => {
    // nf4, Word's own lines left to right: " ab" after "نص " and a
    // footnote's mark stands to the mark's left, whether or not its run is
    // marked w:rtl; "ab" straight after it too, apart from it; where a run
    // marked w:rtl follows later, or digits stand where the mark does, the
    // Latin stays outside, to the right.
    const rpr = (rtl: boolean, sup = false) =>
      `<w:rPr>${FONTS}${sup ? '<w:vertAlign w:val="superscript"/>' : ''}` +
      (rtl ? '<w:rtl/><w:lang w:val="en-US" w:bidi="ar-SA"/>' : '') +
      '</w:rPr>';
    const t = (text: string, rtl = true) =>
      `<w:r>${rpr(rtl)}<w:t xml:space="preserve">${text}</w:t></w:r>`;
    const mark = (id: number, rtl = true) =>
      `<w:r>${rpr(rtl, true)}<w:footnoteReference w:id="${String(id)}"/></w:r>`;
    const note = (id: number) =>
      `<w:footnote w:id="${String(id)}"><w:p><w:r>${rpr(false, true)}<w:footnoteRef/></w:r>` +
      `${t(' n', false)}</w:p></w:footnote>`;
    const flow = Ream.parse(
      buildDocxFromBody(
        [
          t('نص ') + mark(1) + t(' ab', false),
          t('نص ') + mark(2) + t('ab', false),
          t('نص ') + mark(3, false) + t(' ab', false),
          t('نص ') + mark(4) + t(' ab ', false) + t('نص'),
          t('نص ') + t('56') + t(' ab', false),
        ]
          .map((p) => `<w:p>${p}</w:p>`)
          .join(''),
        { footnotesXml: [1, 2, 3, 4].map(note).join('') },
      ),
    ).flow;
    const laid = layoutStyledDocument(flow.body, {
      registry: REGS.get('arimo')!,
      registriesByFamily: REGS,
      ...flowRenderOptions(flow),
      layoutProfile: 'word',
    });
    const lines = laid.pages
      .flatMap((page) => page.commands.filter((c): c is TextLineItem => c.type === 'line'))
      .map(({ line }) =>
        lineVisualOrder(line)
          .map((i) => line.tokens[i]!)
          .flatMap((tok) => (tok.kind === 'text' && tok.text !== '' ? [tok.text] : []))
          .join(''),
      )
      .filter((line) => line.includes('ab'));
    expect(lines).toEqual(['ab 1 نص', 'ab2 نص', 'ab 3 نص', '4 نص ab نص', '56 نص ab']);
  });

  it('sets fullwidth digits apart for the run’s East Asian face', () => {
    // cd2: "１２３" in a w:rtl run in Arabic, its cs face Arial, is drawn in
    // MS Gothic, the face of the run's eastAsia slot.
    const flow = docx('ب １２３ 45', 'ar-SA');
    const pieces = (f: FlowDoc) => {
      const el = f.body[0];
      return el?.kind === 'paragraph'
        ? el.paragraph.runs.map((r) => [
            r.text,
            r.properties.europeanNumber === true
              ? 'ascii'
              : r.properties.eastAsianNumber === true
                ? 'eastAsia'
                : '',
          ])
        : [];
    };
    expect(pieces(flowAsTypeset(flow, 'word'))).toEqual([
      ['ب ', ''],
      ['１２３', 'eastAsia'],
      [' ', ''],
      ['45', 'ascii'],
    ]);
    expect(pieces(flowAsTypeset(flow, 'ream'))).toEqual([['ب １２３ 45', '']]);
    const typeset = flowAsTypeset(flow, 'word');
    expect(flowAsTypeset(typeset, 'word').body).toBe(typeset.body);
  });
});
