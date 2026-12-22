// How a run's stated direction (w:rtl, §17.3.2.30) orders a line. Word for Mac
// resolves each stretch of runs that agree in w:rtl on its own, at the
// paragraph's level where it runs the paragraph's way and one level up where it
// runs against it; read from its PDF of our probe bidi1 (17.12), 32 one-line
// cases of Hebrew, Latin, digits and neutrals in runs with and without w:rtl,
// in paragraphs with and without w:bidi. Under 'ream' a run that states nothing
// is left to UAX #9, as LibreOffice leaves every run.
import { readFileSync } from 'node:fs';
import { dirname, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import type { LayoutProfile } from '@/layout/styled-layout';
import type { TextLineItem } from '@/layout/page-doc';
import { reverseByCodePoint, segmentLevels } from '@/core/bidi';
import { flowRenderOptions } from '@/core/converter/project';
import { Ream } from '@/core/converter/ream';
import { FontRegistry } from '@/core/font';
import { layoutStyledDocument } from '@/layout/styled-layout';
import { lineVisualOrder } from '@/layout/line-paint';

const here = dirname(fileURLToPath(import.meta.url));
const ARIMO = FontRegistry.fromBytes({
  regular: new Uint8Array(readFileSync(resolve(here, 'fixtures/fonts/Arimo-Regular.ttf'))),
});

describe('segmentLevels: a run that states the paragraph’s right-to-left direction', () => {
  it('stays at the paragraph’s level, under either model', () => {
    for (const model of ['embedding', 'word'] as const) {
      // Wrapped in RLE…PDF, the Hebrew stood at 3 and the Latin after it at 2.
      expect(segmentLevels([{ text: 'אב ', rtl: true }, { text: 'ab' }], 'rtl', model)).toEqual([
        1, 1, 1, 2, 2,
      ]);
    }
  });
});

describe("segmentLevels: Word's model", () => {
  it('sets a stretch without w:rtl in a right-to-left paragraph as a left-to-right embedding', () => {
    // bidi1 e: "ab cd " and "אב" without w:rtl — the Latin at 2, the space
    // after it too, the Hebrew at 3.
    expect(segmentLevels([{ text: 'ab cd ' }, { text: 'אב' }], 'rtl', 'word')).toEqual([
      2, 2, 2, 2, 2, 2, 3, 3,
    ]);
    // bidi1 K: "12 34" without w:rtl between Hebrew w:rtl runs reads left to right.
    expect(
      segmentLevels(
        [{ text: 'א ', rtl: true }, { text: '12 34' }, { text: ' ב', rtl: true }],
        'rtl',
        'word',
      ),
    ).toEqual([1, 1, 2, 2, 2, 2, 2, 1, 1]);
  });

  it('resolves the neutrals of a w:rtl stretch right to left between Latin', () => {
    // bidi1 O and P: " !? " in a w:rtl run between Latin runs.
    expect(
      segmentLevels([{ text: 'ab' }, { text: ' !? ', rtl: true }, { text: 'cd' }], 'rtl', 'word'),
    ).toEqual([2, 2, 1, 1, 1, 1, 2, 2]);
    expect(
      segmentLevels([{ text: 'ab' }, { text: ' !? ', rtl: true }, { text: 'cd' }], 'ltr', 'word'),
    ).toEqual([0, 0, 1, 1, 1, 1, 0, 0]);
  });

  it('splits a number at a solidus in a w:rtl stretch, as at a neutral', () => {
    // armix2 (17.12): in a w:rtl run Word draws "17/12/2026" as "2026/12/17",
    // after Hebrew or Arabic, in European or Arabic-Indic digits, with no
    // letters at all, in a paragraph either way. UAX #9 keeps it whole: a
    // solidus between two numbers is a common separator (W4).
    const numbers = (text: string, model: 'embedding' | 'word'): Array<number> =>
      segmentLevels([{ text, rtl: true }], 'rtl', model);
    expect(numbers('א 17/12/2026', 'word')).toEqual([1, 1, 2, 2, 1, 2, 2, 1, 2, 2, 2, 2]);
    expect(numbers('א 17/12/2026', 'embedding')).toEqual([1, 1, 2, 2, 2, 2, 2, 2, 2, 2, 2, 2]);
    expect(numbers('ب ١٧/١٢', 'word')).toEqual([1, 1, 2, 2, 1, 2, 2]);
    expect(numbers('ب ١٧/١٢', 'embedding')).toEqual([1, 1, 2, 2, 2, 2, 2]);
    expect(numbers('1/2', 'word')).toEqual([2, 1, 2]);
    expect(segmentLevels([{ text: '1/2', rtl: true }], 'ltr', 'word')).toEqual([2, 1, 2]);
    // The colon, the full stop and the comma keep a number whole, as in UAX #9.
    expect(numbers('א 10:30 1,2 3.4', 'word')).toEqual([
      1, 1, 2, 2, 2, 2, 2, 1, 2, 2, 2, 1, 2, 2, 2,
    ]);
    // A number in a run without w:rtl is whole: the solidus is a separator there.
    expect(
      segmentLevels([{ text: 'א ', rtl: true }, { text: '17/12/2026' }], 'rtl', 'word'),
    ).toEqual([1, 1, 2, 2, 2, 2, 2, 2, 2, 2, 2, 2]);
  });

  it('keeps a number whole at a solidus under the languages Word does', () => {
    // ops2 and ops3 (22.12): Word draws "17/12/2026" "2026/12/17" under the
    // languages written in Arabic, Syriac or Thaana letters it knows, and whole
    // under any other, after a Hebrew letter and an Arabic one alike.
    const split = (lang: string, text = '1/2'): boolean =>
      segmentLevels([{ text, rtl: true, lang }], 'rtl', 'word').at(-2) === 1;
    const splitting =
      'ar-SA ar-EG fa-IR ur-PK ps-AF sd-Arab-PK pa-Arab-PK ks-Arab ug-CN dv-MV syr-SY';
    const whole = 'he-IL yi en-US fr-FR de-DE ru-RU tr-TR kk-KZ th-TH hi-IN ja-JP ckb-IQ';
    expect(splitting.split(' ').filter((lang) => !split(lang))).toEqual([]);
    expect(whole.split(' ').filter((lang) => split(lang))).toEqual([]);
    expect(['א 1/2', 'ب 1/2'].map((text) => split('he-IL', text))).toEqual([false, false]);
    expect(['א 1/2', 'ب 1/2'].map((text) => split('fa-IR', text))).toEqual([true, true]);
    // A no-break space splits it under any; a fraction slash under none (ops).
    expect(['he-IL', 'fr-FR', 'ar-SA'].map((lang) => split(lang, '1\u{a0}2'))).toEqual([
      true,
      true,
      true,
    ]);
    expect(['he-IL', 'ar-SA'].map((lang) => split(lang, '1\u{2044}2'))).toEqual([false, false]);
  });

  it('keeps consecutive runs that agree in w:rtl one stretch, an empty run between them too', () => {
    // bidi1 b: "ab", " " and "cd", all w:rtl, read "ab cd".
    expect(
      segmentLevels(
        [
          { text: 'ab', rtl: true },
          { text: '' },
          { text: ' ', rtl: true },
          { text: 'cd', rtl: true },
        ],
        'rtl',
        'word',
      ),
    ).toEqual([2, 2, 2, 2, 2]);
  });

  it('sets a tab, and the blanks that end the paragraph, at the paragraph’s level (L1)', () => {
    expect(segmentLevels([{ text: 'ab\tcd ' }], 'rtl', 'word')).toEqual([2, 2, 1, 2, 2, 1]);
  });
});

/** Each line's glyphs left to right, as drawn, blanks dropped. */
const drawn = (body: string, profile?: LayoutProfile): Array<string> => {
  const flow = Ream.parse(buildDocxFromBody(body)).flow;
  return layoutStyledDocument(flow.body, {
    registry: ARIMO,
    ...flowRenderOptions(flow),
    ...(profile ? { layoutProfile: profile } : {}),
  })
    .pages.flatMap((page) => page.commands.filter((c): c is TextLineItem => c.type === 'line'))
    .map(({ line }) =>
      lineVisualOrder(line)
        .map((i) => line.tokens[i]!)
        .map((tok) =>
          tok.kind !== 'text'
            ? ''
            : tok.bidiLevel % 2 === 1
              ? reverseByCodePoint(tok.text)
              : tok.text,
        )
        .join('')
        .replace(/\s/g, ''),
    );
};

const RPR = '<w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:cs="Arial"/></w:rPr>';
const RTL = '<w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:cs="Arial"/><w:rtl/></w:rPr>';
/** A paragraph of runs, each `[text, w:rtl]`. */
const para = (bidi: boolean, ...runs: Array<[string, boolean]>): string =>
  `<w:p>${bidi ? '<w:pPr><w:bidi/></w:pPr>' : ''}` +
  runs
    .map(([x, rtl]) => `<w:r>${rtl ? RTL : RPR}<w:t xml:space="preserve">${x}</w:t></w:r>`)
    .join('') +
  '</w:p>';

describe('a line of runs with and without w:rtl', () => {
  for (const profile of ['word', undefined] as const) {
    it(`sets Latin after Hebrew w:rtl at a w:bidi line's end, under '${profile ?? 'ream'}'`, () => {
      // bidi1 A and E, as Word and LibreOffice set them.
      expect(
        drawn(para(true, ['אב גד ', true], ['ab cd', false], [' הו זח', true]), profile),
      ).toEqual(['חזוהabcdדגבא']);
      expect(drawn(para(true, ['אב ', true], ['ab cd', false]), profile)).toEqual(['abcdבא']);
    });
  }

  it("under 'word', sets runs without w:rtl in a w:bidi paragraph as Word does, and under 'ream' by UAX #9", () => {
    // [case, runs, Word's order, LibreOffice's]
    const cases: Array<[string, Array<[string, boolean]>, string, string]> = [
      ['D', [['ab cd$', false]], 'abcd$', '$abcd'],
      [
        'K',
        [
          ['אב ', true],
          ['12 34', false],
          [' גד', true],
        ],
        'דג1234בא',
        'דג3412בא',
      ],
      [
        'L',
        [
          ['אב', true],
          [' !? ', false],
          ['גד', true],
        ],
        'דג!?בא',
        'דג?!בא',
      ],
      [
        'Z',
        [
          ['אב גד', false],
          ['!?', false],
        ],
        'דגבא!?',
        '?!דגבא',
      ],
      [
        'e',
        [
          ['ab cd ', false],
          ['אב גד', false],
        ],
        'abcdדגבא',
        'דגבאabcd',
      ],
    ];
    for (const [, runs, word, lo] of cases) {
      expect(drawn(para(true, ...runs), 'word')).toEqual([word]);
      expect(drawn(para(true, ...runs))).toEqual([lo]);
    }
  });

  it("under 'word', splits a number at a solidus in a w:rtl run as Word does, and under 'ream' keeps it whole", () => {
    // armix2 g, k, l, i, f, b/d/n, in Hebrew. [w:bidi, runs, Word's order, UAX #9's]
    const cases: Array<[boolean, Array<[string, boolean]>, string, string]> = [
      [true, [['תאריך 17/12/2026', true]], '2026/12/17ךיראת', '17/12/2026ךיראת'],
      [true, [['17/12/2026', true]], '2026/12/17', '17/12/2026'],
      [true, [['תאריך 1/2/3/4', true]], '4/3/2/1ךיראת', '1/2/3/4ךיראת'],
      [false, [['תאריך 17/12/2026', true]], '2026/12/17ךיראת', '17/12/2026ךיראת'],
      [
        true,
        [
          ['תאריך ', true],
          ['17/12/2026', false],
          [' הנה', true],
        ],
        'הנה17/12/2026ךיראת',
        'הנה17/12/2026ךיראת',
      ],
      [true, [['תאריך 10:30 1,2 3.4', true]], '3.41,210:30ךיראת', '3.41,210:30ךיראת'],
    ];
    for (const [bidi, runs, word, lo] of cases) {
      expect(drawn(para(bidi, ...runs), 'word')).toEqual([word]);
      expect(drawn(para(bidi, ...runs))).toEqual([lo]);
    }
  });

  it("under 'word', sets the neutrals of a w:rtl run between Latin right to left", () => {
    // bidi1 O and P.
    expect(drawn(para(true, ['ab', false], [' !? ', true], ['cd', false]), 'word')).toEqual([
      'cd?!ab',
    ]);
    expect(drawn(para(false, ['ab', false], [' !? ', true], ['cd', false]), 'word')).toEqual([
      'ab?!cd',
    ]);
  });
});

describe("under 'libreoffice', the paragraph's direction alone", () => {
  // LibreOffice 26.8 reads no run's w:rtl for order: UAX #9 over the paragraph
  // from its own direction (our probe bidi1 as LibreOffice prints it, 21.12).
  it('resolves a paragraph by UAX #9, w:rtl read by nothing', () => {
    // bidi1 O: " !? " marked w:rtl between "ab" and "cd" in a w:bidi paragraph.
    expect(
      segmentLevels([{ text: 'ab' }, { text: ' !? ', rtl: true }, { text: 'cd' }], 'rtl', 'plain'),
    ).toEqual([2, 2, 2, 2, 2, 2, 2, 2]);
    // bidi1 X: Hebrew and "!?" marked w:rtl in a left-to-right paragraph.
    expect(
      segmentLevels(
        [
          { text: 'אב', rtl: true },
          { text: '!?', rtl: true },
        ],
        'ltr',
        'plain',
      ),
    ).toEqual([1, 1, 0, 0]);
  });

  it('sets bidi1 O, P, X and Y as LibreOffice does, where Ream set them by the runs', () => {
    // [w:bidi, runs, LibreOffice's order]
    const cases: Array<[boolean, Array<[string, boolean]>, string]> = [
      [
        true,
        [
          ['ab', false],
          [' !? ', true],
          ['cd', false],
        ],
        'ab!?cd',
      ],
      [
        false,
        [
          ['ab', false],
          [' !? ', true],
          ['cd', false],
        ],
        'ab!?cd',
      ],
      [
        false,
        [
          ['אב גד', true],
          ['!?', true],
        ],
        'דגבא!?',
      ],
      [false, [['אב גד!?', true]], 'דגבא!?'],
    ];
    for (const [bidi, runs, lo] of cases) {
      expect(drawn(para(bidi, ...runs), 'libreoffice')).toEqual([lo]);
    }
  });

  it('keeps a w:bidi line of Hebrew with Latin after it as before', () => {
    // bidi1 A, as Word and LibreOffice set it.
    expect(
      drawn(para(true, ['אב גד ', true], ['ab cd', false], [' הו זח', true]), 'libreoffice'),
    ).toEqual(['חזוהabcdדגבא']);
  });
});
