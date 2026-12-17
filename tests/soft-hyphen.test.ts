// §17.3.3.29 `w:softHyphen` — an optional hyphen: a place a word may break,
// drawn as a hyphen at the end of the line that breaks there and nowhere else.
// Measured in Word for Mac's PDFs of our probes shy1 to shy5 (17.12): Word
// breaks a word at the last of its soft hyphens that fits and draws `-` there,
// whether the soft hyphen is inside a run, at its end or a run of its own; set
// in capitals among letters the capitals change, it draws every one of them.

import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import type { LayoutProfile } from '@/layout/styled-layout';
import type { TextLineItem, TextToken } from '@/layout/page-doc';
import { Ream } from '@/core/converter/ream';
import { flowRenderOptions } from '@/core/converter/project';
import { FontRegistry } from '@/core/font';
import { layoutStyledDocument } from '@/layout/styled-layout';
import { PdfFile } from '@/pdf-reader/document';
import { extractPageText } from '@/pdf-reader/text';

const ARIMO_BYTES = new Uint8Array(readFileSync('tests/fixtures/fonts/Arimo-Regular.ttf'));
const ARIMO = FontRegistry.fromBytes({ regular: ARIMO_BYTES });

const SH = '<w:softHyphen/>';
const RPR = '<w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="24"/></w:rPr>';
const CAPS =
  '<w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:caps/><w:sz w:val="24"/></w:rPr>';
const t = (text: string): string => `<w:t xml:space="preserve">${text}</w:t>`;

/** Twenty `part`s joined by soft hyphens in one run: a word wider than the line. */
const longWord = (part = 'abcdefgh', rPr = RPR): string =>
  `<w:p><w:r>${rPr}${Array.from({ length: 20 }, () => t(part)).join(SH)}</w:r></w:p>`;

/** The text of each line of a body, under `profile`. */
const lines = (body: string, profile?: LayoutProfile): Array<string> => {
  const flow = Ream.parse(buildDocxFromBody(body)).flow;
  return layoutStyledDocument(flow.body, {
    registry: ARIMO,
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
    expect(text).not.toContain('­');
    expect(text).not.toContain('�');
    const hyphens = [...text].filter((c) => c === '-').length;
    expect(hyphens).toBe(lines(longWord(), 'word').length - 1);
    expect(text.replace(/[-\s]/g, '')).toBe('abcdefgh'.repeat(20));
  });
});
