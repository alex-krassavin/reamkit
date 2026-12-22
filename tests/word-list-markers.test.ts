// A list's number and bullet, and a right-to-left paragraph's mark, as Word
// for Mac sets them (our probes csm1 and lnb1 to lnb3, 20.12). The mark is
// bold and italic, 7 pt with a w:szCs of 20, its faces ascii Courier New,
// hAnsi Verdana and cs Times New Roman, so what a number is set in names the
// properties and the slot Word took. In a right-to-left paragraph the number
// is a run marked right to left of its own, "1." drawn ".1" at the line's
// start: regular at 20 pt, its digit in Courier New and its full stop in the
// cs face; a Latin letter of it keeps the Latin side, bold italic at 7 pt. A
// bullet is bold and italic as its level says, never as the mark. An empty
// right-to-left paragraph stands at its mark's w:szCs.

import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { buildDocxFromBody } from './fixtures/build-docx';
import type { FamilyKey } from '@/core/fonts';
import type { NumberingFormat } from '@/core/document-model';
import type { FlowDoc } from '@/core/ir/flow';
import type { TextLineItem, TextToken } from '@/layout/page-doc';
import { reorderVisual } from '@/core/bidi';
import { Ream } from '@/core/converter/ream';
import { flowAsTypeset, flowRenderOptions } from '@/core/converter/project';
import { FontRegistry } from '@/core/font';
import { resolveMarkProperties } from '@/core/style-cascade';
import { layoutStyledDocument } from '@/layout/styled-layout';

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

/** The laid-out document's lines. */
function lines(flow: FlowDoc, profile: 'word' | 'ream'): Array<TextLineItem> {
  const laid = layoutStyledDocument(flow.body, {
    registry: REGS.get('arimo')!,
    registriesByFamily: REGS,
    ...flowRenderOptions(flow),
    layoutProfile: profile,
  });
  return laid.pages.flatMap((page) =>
    page.commands.filter((c): c is TextLineItem => c.type === 'line'),
  );
}

/** Every visible text token of the laid-out document, in logical order. */
const tokens = (flow: FlowDoc, profile: 'word' | 'ream'): Array<TextToken> =>
  lines(flow, profile)
    .flatMap((l) => l.line.tokens)
    .filter((t): t is TextToken => t.kind === 'text' && !t.isSpace && t.text.trim() !== '');

const MARK =
  '<w:rFonts w:ascii="Courier New" w:hAnsi="Verdana" w:cs="Times New Roman"/>' +
  '<w:b/><w:i/><w:sz w:val="14"/><w:szCs w:val="40"/>';

interface Item {
  /** Whether the paragraph is right to left. */
  readonly bidi?: boolean;
  /** The level's `w:numFmt`. */
  readonly format?: string;
  /** The level's `w:lvlText`. */
  readonly text?: string;
  /** The level's own `w:rPr`. */
  readonly level?: string;
  /** More on the paragraph mark. */
  readonly mark?: string;
}

/** A one-item list: its number, then "R|" in Verdana 8 pt. */
const item = ({ bidi = false, format = 'decimal', text = '%1.', level = '', mark = '' }: Item) =>
  Ream.parse(
    buildDocxFromBody(
      '<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>' +
        (bidi ? '<w:bidi/>' : '') +
        `<w:rPr>${MARK}${mark}</w:rPr></w:pPr>` +
        '<w:r><w:rPr><w:rFonts w:ascii="Verdana" w:hAnsi="Verdana" w:cs="Verdana"/>' +
        '<w:sz w:val="16"/><w:szCs w:val="16"/></w:rPr><w:t>R|</w:t></w:r></w:p>',
      {
        numberingXml:
          '<w:abstractNum w:abstractNumId="1"><w:lvl w:ilvl="0"><w:start w:val="1"/>' +
          `<w:numFmt w:val="${format}"/><w:suff w:val="nothing"/><w:lvlText w:val="${text}"/>` +
          `<w:lvlJc w:val="left"/>${level === '' ? '' : `<w:rPr>${level}</w:rPr>`}</w:lvl>` +
          '</w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="1"/></w:num>',
      },
    ),
  ).flow;

/** The marker's pieces as typeset: text, right to left, bold, italic, size. */
const marker = (flow: FlowDoc, profile: 'word' | 'ream' = 'word') => {
  const el = flowAsTypeset(flow, profile).body[0];
  if (el?.kind !== 'paragraph') return [];
  return el.paragraph.runs
    .filter((r) => r.listMarker === true)
    .map((r) => [
      r.text,
      r.properties.rtl === true,
      r.properties.bold === true,
      r.properties.italic === true,
      r.properties.fontSizePt,
    ]);
};

describe('a list’s number and bullet, as Word sets them', () => {
  it('sets a right-to-left paragraph’s number as a run marked right to left', () => {
    expect(marker(item({ bidi: true }))).toEqual([
      ['1', true, false, false, 20],
      ['.', true, false, false, 20],
    ]);
    // Bold and leaning as the level's w:bCs and w:iCs say.
    expect(marker(item({ bidi: true, level: '<w:bCs/><w:iCs/>' }))).toEqual([
      ['1', true, true, false, 20],
      ['.', true, true, false, 20],
    ]);
    // A left-to-right paragraph's is the mark's, Latin.
    expect(marker(item({}))).toEqual([['1.', false, true, true, 7]]);
    // And under 'ream' as before.
    expect(marker(item({ bidi: true }), 'ream')).toEqual([['1.', false, true, true, 7]]);
  });

  it('draws it at the line’s start, its digit in the ascii face', () => {
    const flow = flowAsTypeset(item({ bidi: true }), 'word');
    const drawn = tokens(flow, 'word');
    expect(drawn.map((t) => [t.text, familyOf(t), t.fontSizePt])).toEqual([
      ['1', 'cousine', 20],
      ['.', 'tinos', 20],
      ['R|', 'arimo', 8],
    ]);
    const visual = reorderVisual(drawn.map((t) => t.bidiLevel)).map((i) => drawn[i]!.text);
    expect(visual.join('')).toBe('R|.1');
    // Under a mark whose complex-script language is Hebrew, in the cs face.
    const he = flowAsTypeset(item({ bidi: true, mark: '<w:lang w:bidi="he-IL"/>' }), 'word');
    expect(tokens(he, 'word').map((t) => [t.text, familyOf(t)])).toEqual([
      ['1', 'tinos'],
      ['.', 'tinos'],
      ['R|', 'arimo'],
    ]);
  });

  it('keeps a Latin letter of it on the Latin side', () => {
    expect(marker(item({ bidi: true, format: 'upperLetter' }))).toEqual([
      ['A', false, true, true, 7],
      ['.', true, false, false, 20],
    ]);
    expect(marker(item({ bidi: true, format: 'lowerRoman', mark: '<w:cs/>' }))).toEqual([
      ['i', false, true, true, 20],
      ['.', true, false, false, 20],
    ]);
    // Under a mark marked w:rtl, bold and italic by the Latin properties at
    // the complex-script size.
    expect(marker(item({ bidi: true, format: 'upperLetter', mark: '<w:rtl/>' }))).toEqual([
      ['A', false, true, true, 20],
      ['.', true, false, false, 20],
    ]);
    const flow = flowAsTypeset(item({ bidi: true, format: 'lowerRoman', mark: '<w:cs/>' }), 'word');
    expect(tokens(flow, 'word').map((t) => [t.text, familyOf(t)])[0]).toEqual(['i', 'cousine']);
  });

  it('sets a bullet bold and italic as its level says, never as the mark', () => {
    expect(marker(item({ format: 'bullet', text: '•' }))).toEqual([['•', false, false, false, 7]]);
    expect(marker(item({ format: 'bullet', text: '•', level: '<w:b/><w:i/>' }))).toEqual([
      ['•', false, true, true, 7],
    ]);
    // LibreOffice sets it in the mark's.
    expect(marker(item({ format: 'bullet', text: '•' }), 'ream')).toEqual([
      ['•', false, true, true, 7],
    ]);
  });

  it('sets a right-to-left paragraph’s bullet by its code', () => {
    // Symbol's and a Latin letter's on the Latin side, at the Latin size.
    const symbol = '<w:rFonts w:ascii="Symbol" w:hAnsi="Symbol" w:hint="default"/>';
    const sym = marker(item({ bidi: true, format: 'bullet', text: '\uf0b7', level: symbol }));
    expect(sym.map(([, ...rest]) => rest)).toEqual([[false, false, false, 7]]);
    expect(marker(item({ bidi: true, format: 'bullet', text: 'o' }))).toEqual([
      ['o', false, false, false, 7],
    ]);
    // At the Latin size under a mark marked w:rtl too.
    expect(marker(item({ bidi: true, format: 'bullet', text: 'o', mark: '<w:rtl/>' }))).toEqual([
      ['o', false, false, false, 7],
    ]);
    // Another's on the right-to-left one, at the complex-script size.
    expect(marker(item({ bidi: true, format: 'bullet', text: '•' }))).toEqual([
      ['•', true, false, false, 20],
    ]);
  });

  it('keeps a right-to-left paragraph’s number whole at a solidus', () => {
    // lv1: "%1/%2/%3" drawn "3/12/45", its "/" in Courier New with the digits.
    const flow = flowAsTypeset(
      Ream.parse(
        buildDocxFromBody(
          '<w:p><w:pPr><w:numPr><w:ilvl w:val="2"/><w:numId w:val="1"/></w:numPr><w:bidi/>' +
            `<w:rPr>${MARK}</w:rPr></w:pPr></w:p>`,
          {
            numberingXml:
              '<w:abstractNum w:abstractNumId="1">' +
              [3, 12, 45]
                .map(
                  (start, k) =>
                    `<w:lvl w:ilvl="${k}"><w:start w:val="${start}"/><w:numFmt w:val="decimal"/>` +
                    `<w:suff w:val="nothing"/><w:lvlText w:val="${['%1/', '%1/%2', '%1/%2/%3'][k]}"/>` +
                    '<w:lvlJc w:val="left"/></w:lvl>',
                )
                .join('') +
              '</w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="1"/></w:num>',
          },
        ),
      ).flow,
      'word',
    );
    const drawn = tokens(flow, 'word');
    expect(drawn.map((t) => [t.text, familyOf(t)])).toEqual([['3/12/45', 'cousine']]);
    const visual = reorderVisual(drawn.map((t) => t.bidiLevel)).map((i) => drawn[i]!.text);
    expect(visual.join('')).toBe('3/12/45');
  });

  it('sets a right-to-left paragraph’s “•” bold as the mark’s complex-script properties say', () => {
    // lv1, lv2: in Arial Bold, leaning, under a style or a mark stating w:bCs
    // and w:iCs; upright and regular where the level turns them off.
    const cs = '<w:bCs/><w:iCs/>';
    expect(marker(item({ bidi: true, format: 'bullet', text: '•', mark: cs }))).toEqual([
      ['•', true, true, false, 20],
    ]);
    const off = '<w:bCs w:val="0"/><w:iCs w:val="0"/>';
    expect(marker(item({ bidi: true, format: 'bullet', text: '•', mark: cs, level: off }))).toEqual(
      [['•', true, false, false, 20]],
    );
    // Courier New's "o" keeps the Latin side, regular; so does a left-to-right
    // paragraph's "•" under a mark marked w:rtl.
    expect(marker(item({ bidi: true, format: 'bullet', text: 'o', mark: cs }))).toEqual([
      ['o', false, false, false, 7],
    ]);
    expect(marker(item({ format: 'bullet', text: '•', mark: `<w:rtl/>${cs}` }))).toEqual([
      ['•', false, false, false, 20],
    ]);
  });

  it('sets a left-to-right paragraph’s number by the Latin cut, the mark’s size', () => {
    // Under a mark marked w:rtl or w:cs: left to right, bold and italic by
    // w:b and w:i, at the w:szCs size, in the ascii face.
    expect(marker(item({ mark: '<w:rtl/>' }))).toEqual([['1.', false, true, true, 20]]);
    expect(marker(item({ format: 'upperLetter', mark: '<w:cs/>' }))).toEqual([
      ['A.', false, true, true, 20],
    ]);
    const flow = flowAsTypeset(item({ mark: '<w:rtl/>' }), 'word');
    expect(tokens(flow, 'word').map((t) => [t.text, familyOf(t)])[0]).toEqual(['1.', 'cousine']);
    // Under a level marked w:rtl: regular, by w:bCs and w:iCs, at w:sz.
    expect(marker(item({ level: '<w:rtl/>' }))).toEqual([['1.', false, false, false, 7]]);
    // An Arabic or Hebrew letter of it by the complex-script properties, with
    // the non-joiner after it, the signs after it regular at w:sz, under any
    // mark.
    for (const mark of ['', '<w:rtl/>']) {
      expect(marker(item({ format: 'arabicAlpha', mark }))).toEqual([
        ['أ\u200c', true, false, false, 20],
        ['.', false, false, false, 7],
      ]);
    }
    expect(marker(item({ format: 'hebrew1', text: '(%1)' }))).toEqual([
      ['(', false, false, false, 7],
      ['א', true, false, false, 20],
      [')', false, false, false, 7],
    ]);
    // A bullet in a symbol face or of a Latin letter at w:sz under a mark
    // marked w:rtl, another at w:szCs.
    const symbol = '<w:rFonts w:ascii="Symbol" w:hAnsi="Symbol" w:hint="default"/>';
    const sym = marker(item({ format: 'bullet', text: '\uf0b7', level: symbol, mark: '<w:rtl/>' }));
    expect(sym.map(([, ...rest]) => rest)).toEqual([[false, false, false, 7]]);
    expect(marker(item({ format: 'bullet', text: 'o', mark: '<w:rtl/>' }))).toEqual([
      ['o', false, false, false, 7],
    ]);
    expect(marker(item({ format: 'bullet', text: '•', mark: '<w:rtl/>' }))).toEqual([
      ['•', false, false, false, 20],
    ]);
  });

  it('typesets a marker once', () => {
    for (const flow of [
      item({ bidi: true, level: '<w:bCs/><w:iCs/>' }),
      item({ bidi: true, format: 'upperLetter' }),
      item({ bidi: true, format: 'bullet', text: '•', level: '<w:iCs/>' }),
      item({ format: 'bullet', text: '•' }),
      item({ bidi: true, format: 'upperLetter', mark: '<w:rtl/>' }),
      item({ bidi: true, format: 'bullet', text: 'o', mark: '<w:rtl/>' }),
      item({ mark: '<w:rtl/>' }),
      item({ level: '<w:rtl/>' }),
      item({ format: 'arabicAlpha' }),
      item({ format: 'bullet', text: '•', mark: '<w:rtl/>' }),
    ]) {
      const once = flowAsTypeset(flow, 'word');
      expect(flowAsTypeset(once, 'word').body).toBe(once.body);
    }
  });
});

describe('a right-to-left paragraph’s mark, as Word sets it', () => {
  /** An empty paragraph of the mark, then "x". */
  const empty = (bidi: boolean) =>
    Ream.parse(
      buildDocxFromBody(
        `<w:p><w:pPr>${bidi ? '<w:bidi/>' : ''}<w:rPr>${MARK}</w:rPr></w:pPr></w:p>` +
          '<w:p><w:r><w:t>x</w:t></w:r></w:p>',
      ),
    ).flow;

  it('stands at the mark’s complex-script size', () => {
    const size = (flow: FlowDoc) => {
      const el = flow.body[0];
      if (el?.kind !== 'paragraph') return undefined;
      const { properties } = el.paragraph;
      return resolveMarkProperties(properties.runProperties ?? {}, properties, flow.styles)
        .fontSizePt;
    };
    expect(size(empty(true))).toBe(20);
    expect(size(empty(false))).toBe(7);
    // The "x" after it stands lower by the difference.
    const below = (flow: FlowDoc) =>
      lines(flowAsTypeset(flow, 'word'), 'word').find((l) =>
        l.line.tokens.some((t) => t.kind === 'text' && t.text === 'x'),
      )!.baselineY;
    expect(below(empty(true)) - below(empty(false))).toBeGreaterThan(10);
  });
});

describe('a number set by the script its level writes, as Word sets it', () => {
  /**
   * An item of a three-level list, decimal from 3, then `format` from 12 (3
   * for Hebrew and Thai letters), then decimal from 45, at `ilvl` with `text`.
   */
  const multi = (o: {
    format: string;
    ilvl: number;
    text: string;
    bidi?: boolean;
    mark?: string;
  }): FlowDoc => {
    const levels = [
      ['decimal', 3],
      [o.format, o.format === 'arabicAlpha' ? 12 : 3],
      ['decimal', 45],
    ] as const;
    return Ream.parse(
      buildDocxFromBody(
        `<w:p><w:pPr><w:numPr><w:ilvl w:val="${o.ilvl}"/><w:numId w:val="1"/></w:numPr>` +
          (o.bidi === true ? '<w:bidi/>' : '') +
          `<w:rPr>${MARK}${o.mark ?? ''}</w:rPr></w:pPr>` +
          '<w:r><w:rPr><w:rFonts w:ascii="Verdana" w:hAnsi="Verdana" w:cs="Verdana"/>' +
          '<w:sz w:val="16"/><w:szCs w:val="16"/></w:rPr><w:t>R|</w:t></w:r></w:p>',
        {
          numberingXml:
            '<w:abstractNum w:abstractNumId="1"><w:multiLevelType w:val="multilevel"/>' +
            levels
              .map(
                ([fmt, start], k) =>
                  `<w:lvl w:ilvl="${k}"><w:start w:val="${start}"/><w:numFmt w:val="${fmt}"/>` +
                  '<w:suff w:val="nothing"/>' +
                  `<w:lvlText w:val="${k === o.ilvl ? o.text : `%${k + 1}.`}"/>` +
                  '<w:lvlJc w:val="left"/></w:lvl>',
              )
              .join('') +
            '</w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="1"/></w:num>',
        },
      ),
    ).flow;
  };
  /** The family each digit of the number is drawn in. */
  const digitFaces = (flow: FlowDoc): Array<[string, string]> =>
    tokens(flowAsTypeset(flow, 'word'), 'word')
      .filter((t) => t.listMarker === true)
      .flatMap((t) =>
        [...t.text].filter((c) => /\d/u.test(c)).map((c): [string, string] => [c, familyOf(t)]),
      );
  const HE = '<w:lang w:bidi="he-IL"/>';

  it('draws the digits of an Arabic level’s number apart under he-IL, a decimal one’s not', () => {
    expect(
      digitFaces(multi({ format: 'arabicAlpha', ilvl: 1, text: '%1.%2.', bidi: true, mark: HE })),
    ).toEqual([['3', 'cousine']]);
    expect(
      digitFaces(multi({ format: 'arabicAlpha', ilvl: 2, text: '%1.%2.%3', bidi: true, mark: HE })),
    ).toEqual([
      ['3', 'tinos'],
      ['4', 'tinos'],
      ['5', 'tinos'],
    ]);
    // A Hebrew level's not under no language, where a decimal one's are.
    expect(digitFaces(multi({ format: 'hebrew1', ilvl: 1, text: '%1.', bidi: true }))).toEqual([
      ['3', 'tinos'],
    ]);
    expect(digitFaces(multi({ format: 'hebrew1', ilvl: 2, text: '%3.', bidi: true }))).toEqual([
      ['4', 'cousine'],
      ['5', 'cousine'],
    ]);
  });

  it('sets the digits and signs of an Arabic or Hebrew level’s number regular at the Latin size', () => {
    const RTL = '<w:rtl/>';
    expect(marker(multi({ format: 'arabicAlpha', ilvl: 1, text: '%1.%2.', mark: RTL }))).toEqual([
      ['3.', false, false, false, 7],
      ['س‌', true, false, false, 20],
      ['.', false, false, false, 7],
    ]);
    expect(marker(multi({ format: 'hebrew1', ilvl: 1, text: '%1.', mark: RTL }))).toEqual([
      ['3.', false, false, false, 7],
    ]);
    // A decimal level's, the letter of another level in it, bold italic at 20.
    expect(marker(multi({ format: 'arabicAlpha', ilvl: 2, text: '%1.%2.%3', mark: RTL }))).toEqual([
      ['3.', false, true, true, 20],
      ['س‌', true, false, false, 20],
      ['.45', false, true, true, 20],
    ]);
  });

  it('sets a Thai level’s number in a left-to-right paragraph as a run marked complex script', () => {
    const el = flowAsTypeset(multi({ format: 'thaiLetters', ilvl: 1, text: '%1.%2.' }), 'word')
      .body[0];
    const runs = el?.kind === 'paragraph' ? el.paragraph.runs.filter((r) => r.listMarker) : [];
    expect(
      runs.map((r) => [
        r.text,
        r.properties.complexScript,
        r.properties.bold,
        r.properties.fontSizePt,
      ]),
    ).toEqual([['3.ค.', true, false, 20]]);
  });

  it('sets a number of the other Thai formats and the Hindi ones as a thaiLetters level’s', () => {
    // opn (22.12), under a mark not marked: whole by the complex-script
    // properties in a left-to-right paragraph, and in a right-to-left one its
    // "3" in the ascii face under he-IL.
    const he = '<w:lang w:bidi="he-IL"/>';
    const formats: Array<[NumberingFormat, string]> = [
      ['thaiNumbers', '๓'],
      ['thaiCounting', 'สาม'],
      ['hindiVowels', 'ग'],
      ['hindiConsonants', 'इ'],
      ['hindiNumbers', '३'],
      ['hindiCounting', 'तीन'],
    ];
    for (const [format, letters] of formats) {
      const el = flowAsTypeset(multi({ format, ilvl: 1, text: '%1.%2.' }), 'word').body[0];
      const runs = el?.kind === 'paragraph' ? el.paragraph.runs.filter((r) => r.listMarker) : [];
      expect(
        runs.map((r) => [r.text, r.properties.complexScript, r.properties.fontSizePt]),
        format,
      ).toEqual([[`3.${letters}.`, true, 20]]);
      expect(
        digitFaces(multi({ format, ilvl: 1, text: '%1.%2.', bidi: true, mark: he }))[0],
        format,
      ).toEqual(['3', 'cousine']);
    }
  });

  it('is set so the same read again, and not under Ream’s profile', () => {
    const flow = multi({ format: 'arabicAlpha', ilvl: 1, text: '%1.%2.', mark: '<w:rtl/>' });
    const once = flowAsTypeset(flow, 'word');
    expect(flowAsTypeset(once, 'word').body).toBe(once.body);
    expect(marker(flow, 'ream').map(([text]) => text)).toEqual(['3.س‌.']);
  });
});
