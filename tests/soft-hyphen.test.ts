// §17.3.3.29 `w:softHyphen` — an optional hyphen: a place a word may break,
// drawn as a hyphen at the end of the line that breaks there and nowhere else.
// Measured in Word for Mac's PDFs of our probes shy1 to shy5 (17.12): Word
// breaks a word at the last of its soft hyphens that fits and draws `-` there,
// whether the soft hyphen is inside a run, at its end or a run of its own; set
// in capitals among letters the capitals change, it draws every one of them.
// A U+00AD typed in `w:t` it draws wherever it stands, the hyphen of a Latin
// face and an East Asian face's own, and never breaks at.

import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import type { SubstituteKey } from '@/core/fonts';
import type { LayoutProfile } from '@/layout/styled-layout';
import type { TextLineItem, TextToken } from '@/layout/page-doc';
import { Ream } from '@/core/converter/ream';
import { flowRenderOptions } from '@/core/converter/project';
import { FontRegistry } from '@/core/font';
import { layoutStyledDocument } from '@/layout/styled-layout';
import { PdfFile } from '@/pdf-reader/document';
import { extractPageText } from '@/pdf-reader/text';
import { readDocx } from '@/word/docx-reader';
import { writeDocx } from '@/word/docx-writer';

const ARIMO_BYTES = new Uint8Array(readFileSync('tests/fixtures/fonts/Arimo-Regular.ttf'));
const ARIMO = FontRegistry.fromBytes({ regular: ARIMO_BYTES });
// Arimo stands in for MS Gothic too, under Cousine's key, set in its cells.
const registriesByFamily = new Map<SubstituteKey, FontRegistry>([
  ['arimo', ARIMO],
  ['cousine', ARIMO],
]);

const SH = '<w:softHyphen/>';
const RPR = '<w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="24"/></w:rPr>';
const CAPS =
  '<w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:caps/><w:sz w:val="24"/></w:rPr>';
const t = (text: string): string => `<w:t xml:space="preserve">${text}</w:t>`;

/** Twenty `part`s joined by soft hyphens in one run: a word wider than the line. */
const longWord = (part = 'abcdefgh', rPr = RPR): string =>
  `<w:p><w:r>${rPr}${Array.from({ length: 20 }, () => t(part)).join(SH)}</w:r></w:p>`;

/** Twenty `abcdefgh` joined by U+00AD typed in the text, in one `w:t`. */
const typedWord = (rPr = RPR): string =>
  `<w:p><w:r>${rPr}${t(Array.from({ length: 20 }, () => 'abcdefgh').join('\u00AD'))}</w:r></w:p>`;

/** The text tokens of a body, under 'word'. */
const tokensOf = (body: string): Array<TextToken> => {
  const flow = Ream.parse(buildDocxFromBody(body)).flow;
  return layoutStyledDocument(flow.body, {
    registry: ARIMO,
    registriesByFamily,
    ...flowRenderOptions(flow),
    layoutProfile: 'word',
  })
    .pages.flatMap((page) => page.commands.filter((c): c is TextLineItem => c.type === 'line'))
    .flatMap((l) => l.line.tokens.filter((tok): tok is TextToken => tok.kind === 'text'));
};

/** The text of each line of a body, under `profile`. */
const lines = (body: string, profile?: LayoutProfile): Array<string> => {
  const flow = Ream.parse(buildDocxFromBody(body)).flow;
  return layoutStyledDocument(flow.body, {
    registry: ARIMO,
    registriesByFamily,
    ...flowRenderOptions(flow),
    ...(profile ? { layoutProfile: profile } : {}),
  })
    .pages.flatMap((page) => page.commands.filter((c): c is TextLineItem => c.type === 'line'))
    .map((l) =>
      l.line.tokens
        .filter((tok): tok is TextToken => tok.kind === 'text')
        .map((tok) => tok.text)
        .join(''),
    );
};

describe('a line breaks at a soft hyphen (§17.3.3.29)', () => {
  for (const profile of ['word', undefined] as const) {
    it(`breaks a word at its soft hyphens and draws a hyphen there, under '${profile ?? 'ream'}'`, () => {
      const laid = lines(longWord(), profile);
      expect(laid.length).toBeGreaterThan(1);
      // Each line but the last ends at a soft hyphen, with one; no other is drawn.
      for (const line of laid.slice(0, -1)) expect(line).toMatch(/^(abcdefgh)+-$/);
      expect(laid[laid.length - 1]).toMatch(/^(abcdefgh)+$/);
      expect(laid.join('').replaceAll('-', '')).toBe('abcdefgh'.repeat(20));
    });
  }

  it('breaks at a soft hyphen that is a run of its own, or ends one', () => {
    const own = Array.from({ length: 20 }, () => `<w:r>${RPR}${t('abcdefgh')}</w:r>`).join(
      `<w:r>${RPR}${SH}</w:r>`,
    );
    const ends = Array.from(
      { length: 20 },
      (_, i) => `<w:r>${RPR}${t('abcdefgh')}${i < 19 ? SH : ''}</w:r>`,
    ).join('');
    for (const body of [own, ends]) {
      const laid = lines(`<w:p>${body}</w:p>`, 'word');
      expect(laid).toEqual(lines(longWord(), 'word'));
    }
  });

  it('draws nothing for a soft hyphen the line does not break at', () => {
    expect(
      lines(`<w:p><w:r>${RPR}${t('Donau')}${SH}${t('dampf')}${SH}</w:r></w:p>`, 'word'),
    ).toEqual(['Donaudampf']);
  });

  it("draws the soft hyphens of capitals that change letters, under 'word' only", () => {
    const word = lines(longWord('abcdefgh', CAPS), 'word');
    // Every one drawn, and the line broken after one as after a typed hyphen.
    for (const line of word.slice(0, -1)) expect(line).toMatch(/^(ABCDEFGH-)+$/);
    expect(word.join('')).toBe(Array.from({ length: 20 }, () => 'ABCDEFGH').join('-'));
    // Capitals that change nothing keep them optional.
    for (const line of lines(longWord('ABCDEFGH', CAPS), 'word').slice(0, -1)) {
      expect(line).toMatch(/^(ABCDEFGH)+-$/);
    }
    for (const line of lines(longWord('abcdefgh', CAPS)).slice(0, -1)) {
      expect(line).toMatch(/^(ABCDEFGH)+-$/);
    }
  });

  it('puts the drawn hyphen in the text of the page, and no other', async () => {
    const pdf = await Ream.parse(buildDocxFromBody(longWord())).convert('pdf', {
      fonts: { regular: ARIMO_BYTES },
      layoutProfile: 'word',
    });
    const file = PdfFile.parse(pdf);
    const text = extractPageText(file, file.pages()[0]!)
      .map((r) => r.text)
      .join('');
    expect(text).not.toContain('\u00AD');
    expect(text).not.toContain('�');
    const hyphens = [...text].filter((c) => c === '-').length;
    expect(hyphens).toBe(lines(longWord(), 'word').length - 1);
    expect(text.replace(/[-\s]/g, '')).toBe('abcdefgh'.repeat(20));
  });
});

describe('a U+00AD typed in the text (§17.3.3.29)', () => {
  it('is read as a run of its own, marked, and a w:softHyphen is not', () => {
    const runs = (body: string): Array<[string, boolean]> => {
      const para = Ream.parse(buildDocxFromBody(body)).flow.body[0];
      return para?.kind === 'paragraph'
        ? para.paragraph.runs.map((r) => [r.text, r.literalSoftHyphen === true])
        : [];
    };
    expect(runs(`<w:p><w:r>${RPR}${t('ab\u00ADcd')}</w:r></w:p>`)).toEqual([
      ['ab', false],
      ['\u00AD', true],
      ['cd', false],
    ]);
    expect(runs(`<w:p><w:r>${RPR}${t('ab')}${SH}${t('cd')}</w:r></w:p>`)).toEqual([
      ['ab\u00ADcd', false],
    ]);
  });

  it("draws Word's hyphen and never breaks at it, under 'word'", () => {
    const laid = lines(typedWord(), 'word');
    expect(laid.length).toBeGreaterThan(1);
    // Cut between letters, as one word is, every hyphen drawn where it stands.
    for (const line of laid) expect(line.endsWith('-')).toBe(false);
    expect(laid.join('')).toBe(Array.from({ length: 20 }, () => 'abcdefgh').join('-'));
  });

  it('never breaks at it in a right-to-left paragraph either', () => {
    const word = Array.from(
      { length: 20 },
      () => '\u05D0\u05D1\u05D2\u05D3\u05D4\u05D5\u05D6\u05D7',
    ).join('\u00AD');
    const rtl =
      '<w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:cs="Arial"/><w:rtl/><w:sz w:val="24"/><w:szCs w:val="24"/></w:rPr>';
    const laid = lines(`<w:p><w:pPr><w:bidi/></w:pPr><w:r>${rtl}${t(word)}</w:r></w:p>`, 'word');
    expect(laid.length).toBeGreaterThan(1);
    for (const line of laid) expect([line[0], line[line.length - 1]]).not.toContain('-');
    expect([...laid.join('')].filter((c) => c === '-')).toHaveLength(19);
  });

  it("is a soft hyphen under 'ream'", () => {
    expect(lines(typedWord())).toEqual(lines(longWord()));
  });

  it('draws an East Asian face its own U+00AD, the hint moving it there', () => {
    const fonts = 'w:ascii="Arial" w:hAnsi="Arial" w:eastAsia="MS Gothic"';
    const body = (hint: string): string =>
      `<w:p><w:r><w:rPr><w:rFonts ${fonts}${hint}/><w:sz w:val="24"/></w:rPr>${t('x\u00ADx')}</w:r></w:p>`;
    const drawn = (hint: string): string =>
      tokensOf(body(hint))
        .map((tok) => tok.text)
        .join('');
    expect(drawn('')).toBe('x-x');
    expect(drawn(' w:hint="eastAsia"')).toBe('x\u00ADx');
    const gothic = `<w:rFonts w:ascii="MS Gothic" w:hAnsi="MS Gothic" w:eastAsia="MS Gothic"/>`;
    expect(
      tokensOf(`<w:p><w:r><w:rPr>${gothic}<w:sz w:val="24"/></w:rPr>${t('x\u00ADx')}</w:r></w:p>`)
        .map((tok) => tok.text)
        .join(''),
    ).toBe('x\u00ADx');
  });

  it('is written back typed, and a w:softHyphen as one', () => {
    const body = `<w:p><w:r>${RPR}${t('ty\u00ADped')}</w:r><w:r>${RPR}${t('so')}${SH}${t('ft')}</w:r></w:p>`;
    const bytes = writeDocx(Ream.parse(buildDocxFromBody(body)).flow).bytes;
    const again = readDocx(bytes).doc.body[0];
    const runs = again?.kind === 'paragraph' ? again.paragraph.runs : [];
    expect(runs.map((r) => [r.text, r.literalSoftHyphen === true])).toEqual([
      ['ty', false],
      ['\u00AD', true],
      ['ped', false],
      ['so\u00ADft', false],
    ]);
  });
});

describe('a word cut between its letters', () => {
  it('is cut at the widths its face is drawn at', () => {
    // MS Gothic's stand-in is set narrower than it is, to MS Gothic's cells:
    // the pieces a word too wide for the line is cut into are as wide as the
    // same letters in a word that is not cut.
    const word = (n: number): string =>
      `<w:p><w:r><w:rPr><w:rFonts w:ascii="MS Gothic" w:hAnsi="MS Gothic" w:eastAsia="MS Gothic"/>` +
      `<w:sz w:val="24"/></w:rPr>${t('x'.repeat(n))}</w:r></w:p>`;
    const whole = tokensOf(word(10));
    expect(whole).toHaveLength(1);
    const perX = whole[0]!.widthPt / 10;
    const cut = tokensOf(word(200));
    expect(cut.length).toBeGreaterThan(1);
    for (const piece of cut) expect(piece.widthPt).toBeCloseTo(piece.text.length * perX, 6);
  });
});
