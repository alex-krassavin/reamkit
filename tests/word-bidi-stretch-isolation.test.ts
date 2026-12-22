// Where two stretches of a paragraph meet that differ in w:rtl, or where a
// list's marker meets its text, Word for Mac keeps them apart: each stretch is
// laid out on its own and the stretches are set in the paragraph's order, as if
// the paragraph's own level stood between them. UAX #9 joins whatever stands at
// one level across the boundary: "אב 12" (w:rtl) and "ab" in a w:bidi paragraph
// are "ab 12 בא" in Word, "12ab בא" in LibreOffice. A change of the w:rtl
// runs' language alone keeps them together. Read from Word's PDFs of our
// probes iso1, iso2 and lv1 (20–21.12).
import { readFileSync } from 'node:fs';
import { dirname, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import type { LayoutProfile } from '@/layout/styled-layout';
import type { TextLineItem } from '@/layout/page-doc';
import { reverseByCodePoint } from '@/core/bidi';
import { flowRenderOptions } from '@/core/converter/project';
import { Ream } from '@/core/converter/ream';
import { FontRegistry } from '@/core/font';
import { layoutStyledDocument } from '@/layout/styled-layout';
import { lineVisualOrder } from '@/layout/line-paint';

const here = dirname(fileURLToPath(import.meta.url));
const ARIMO = FontRegistry.fromBytes({
  regular: new Uint8Array(readFileSync(resolve(here, 'fixtures/fonts/Arimo-Regular.ttf'))),
});

/** Each line's characters left to right, as drawn, blanks dropped. */
const drawn = (body: string, profile: LayoutProfile, numberingXml?: string): Array<string> => {
  const flow = Ream.parse(
    buildDocxFromBody(body, numberingXml === undefined ? {} : { numberingXml }),
  ).flow;
  return layoutStyledDocument(flow.body, {
    registry: ARIMO,
    ...flowRenderOptions(flow),
    layoutProfile: profile,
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
        .normalize('NFKC')
        .replace(/\s/g, ''),
    );
};

const FONTS = '<w:rFonts w:ascii="Courier New" w:hAnsi="Courier New" w:cs="Arial"/>';
/** A run: its text, and the language of its w:rtl, or none for a run without w:rtl. */
type Run = readonly [string, ('he-IL' | 'ar-SA')?];
/** A paragraph of runs. */
const para = (bidi: boolean, ...runs: ReadonlyArray<Run>): string =>
  `<w:p>${bidi ? '<w:pPr><w:bidi/></w:pPr>' : ''}` +
  runs
    .map(
      ([text, lang]) =>
        `<w:r><w:rPr>${FONTS}` +
        (lang === undefined ? '' : `<w:rtl/><w:lang w:val="en-US" w:bidi="${lang}"/>`) +
        `</w:rPr><w:t xml:space="preserve">${text}</w:t></w:r>`,
    )
    .join('') +
  '</w:p>';

const HE = 'he-IL';
const AR = 'ar-SA';

describe('stretches that differ in w:rtl, under Word’s model', () => {
  // [probe row, w:bidi, runs, Word's order, UAX #9's]
  const cases: Array<[string, boolean, ReadonlyArray<Run>, string, string]> = [
    ['iso1 1', true, [['אב 12', HE], ['ab']], 'ab12בא', '12abבא'],
    ['iso1 2', true, [['نص 12', AR], ['ab']], 'ab12صن', '12abصن'],
    ['iso1 3', true, [['12', HE], ['ab']], 'ab12', '12ab'],
    ['iso1 4', true, [['ab'], ['12 אב', HE]], 'בא12ab', 'באab12'],
    ['iso1 5', true, [['אב 12', HE], [' ab']], 'ab12בא', 'ab12בא'],
    ['iso1 8', true, [['ab'], ['אב 12', HE], ['cd']], 'cd12באab', '12cdבאab'],
    ['iso1 9', true, [['אב 12.', HE], ['ab']], 'ab.12בא', 'ab.12בא'],
    ['iso2 1', false, [['ab אב'], ['גד', HE]], 'abבאדג', 'abדגבא'],
    ['iso2 2', false, [['גד', HE], ['אב ab']], 'דגבאab', 'באדגab'],
    ['iso2 3', false, [['אב'], ['גד', HE]], 'באדג', 'דגבא'],
    ['iso2 4', false, [['גד', HE], ['אב']], 'דגבא', 'באדג'],
    ['iso2 5', false, [['גד 12', HE], ['34']], '12דג34', '1234דג'],
    ['iso2 6', false, [['אב 12'], ['34 גד', HE]], '12באדג34', 'דג1234בא'],
    ['iso2 7', true, [['ab 12'], ['34 גד', HE]], 'דג34ab12', 'דגab1234'],
    ['iso2 8', true, [['גד', HE], ['12'], ['34', HE]], '3412דג', '1234דג'],
    ['iso2 9', true, [['ab'], ['12', HE], ['cd']], 'cd12ab', 'ab12cd'],
    ['iso2 10', true, [['אב', HE], ['ab'], ['12', HE]], '12abבא', 'ab12בא'],
    ['iso2 11', true, [['גד', HE], ['אב ab']], 'באabדג', 'abבאדג'],
    ['iso2 12', false, [['גד 12', HE], ['ab']], '12דגab', '12דגab'],
  ];
  for (const [row, bidi, runs, word, uax] of cases) {
    it(`keeps them apart under 'word' and joins them by UAX #9 under 'ream': ${row}`, () => {
      expect(drawn(para(bidi, ...runs), 'word')).toEqual([word]);
      expect(drawn(para(bidi, ...runs), 'ream')).toEqual([uax]);
    });
  }

  it('keeps w:rtl stretches of two languages together', () => {
    // iso1 6 and 7: "12" and "34" read as one number, in either paragraph.
    for (const bidi of [true, false]) {
      const runs: ReadonlyArray<Run> = [
        ['אב 12', HE],
        ['34 نص', AR],
      ];
      expect(drawn(para(bidi, ...runs), 'word')).toEqual(['صن1234בא']);
      expect(drawn(para(bidi, ...runs), 'ream')).toEqual(['صن1234בא']);
    }
  });
});

describe('a list’s marker in a w:bidi paragraph, under Word’s model', () => {
  /** A list item at `ilvl`, its levels' texts `texts`, followed by "R|". */
  const item = (ilvl: number, format: string, texts: ReadonlyArray<string>): [string, string] => [
    `<w:p><w:pPr><w:numPr><w:ilvl w:val="${ilvl}"/><w:numId w:val="1"/></w:numPr><w:bidi/></w:pPr>` +
      `<w:r><w:rPr>${FONTS}</w:rPr><w:t>R|</w:t></w:r></w:p>`,
    '<w:abstractNum w:abstractNumId="1">' +
      texts
        .map(
          (text, k) =>
            `<w:lvl w:ilvl="${k}"><w:start w:val="${[3, 12, 45][k]}"/><w:numFmt w:val="${format}"/>` +
            `<w:suff w:val="nothing"/><w:lvlText w:val="${text}"/><w:lvlJc w:val="left"/>` +
            `<w:rPr>${FONTS}</w:rPr></w:lvl>`,
        )
        .join('') +
      '</w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="1"/></w:num>',
  ];

  it('sets it at the line’s start apart from a left-to-right label', () => {
    // lv1 2: "3.12.45" at the right, "R|" to its left; UAX #9 reads them as one.
    const number = item(2, 'decimal', ['%1.', '%1.%2.', '%1.%2.%3']);
    expect(drawn(number[0], 'word', number[1])).toEqual(['R|3.12.45']);
    expect(drawn(number[0], 'ream', number[1])).toEqual(['|3.12.45R']);
    // lv1 55: a bullet that is a Latin letter.
    const bullet = item(0, 'bullet', ['o']);
    expect(drawn(bullet[0], 'word', bullet[1])).toEqual(['R|o']);
    expect(drawn(bullet[0], 'ream', bullet[1])).toEqual(['|oR']);
  });
});
