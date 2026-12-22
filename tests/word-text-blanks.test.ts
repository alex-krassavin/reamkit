import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import type { BodyElement } from '@/core/document-model';
import {
  parseComments,
  parseDocument,
  parseHeaderFooter,
  parseNotes,
} from '@/word/document-parser';
import { readDocx } from '@/word/docx-reader';

// §17.3.3.31 `w:t` and `xml:space` — which blanks of a text Word keeps. Each
// expectation is what Word for Mac prints for the case (our probe wst15).

const textOf = (body: ReadonlyArray<BodyElement>): string =>
  body.flatMap((b) => (b.kind === 'paragraph' ? b.paragraph.runs.map((r) => r.text) : [])).join('');
const run = (text: string, space?: string): string =>
  `<w:r><w:t${space === undefined ? '' : ` xml:space="${space}"`}>${text}</w:t></w:r>`;
const read = (inner: string): string =>
  textOf(readDocx(buildDocxFromBody(`<w:p>${inner}</w:p>`)).doc.body);
const between = (text: string, space?: string): string =>
  read(run('[') + run(text, space) + run(']'));

describe('the blanks of a text in a run', () => {
  it('are dropped at its ends where nothing says to keep them', () => {
    for (const text of [
      ' A',
      'A ',
      '   A   ',
      '\tA',
      'A\t',
      '\nA',
      'A\n',
      ' \t\n A',
      '&#9;A',
      '&#32;A',
    ]) {
      expect(between(text), JSON.stringify(text)).toBe('[A]');
      expect(between(text, 'default'), JSON.stringify(text)).toBe('[A]');
    }
    for (const text of [' ', '\t', '\n', ' \n ']) expect(between(text)).toBe('[]');
    expect(read(run('A ') + run(' ') + run(' B'))).toBe('AB');
  });

  it('are each a blank inside it', () => {
    expect(between('A   B')).toBe('[A   B]');
    expect(between('A\tB')).toBe('[A B]');
    expect(between('A\nB')).toBe('[A B]');
    expect(between('A \n B')).toBe('[A   B]');
    expect(between('A \t B')).toBe('[A   B]');
  });

  it('are kept with `preserve`, a tab as a tab and a line end as a blank', () => {
    expect(between(' A ', 'preserve')).toBe('[ A ]');
    expect(between('\tA\tB\t', 'preserve')).toBe('[\tA\tB\t]');
    expect(between('\nA\nB\n', 'preserve')).toBe('[ A B ]');
    expect(between('A\r\nB', 'preserve')).toBe('[A B]');
    // A carriage return is no other (our probe wcr15), alone or before a line feed.
    expect(between('A&#13;B', 'preserve')).toBe('[A B]');
    expect(between('A&#13;&#10;B', 'preserve')).toBe('[A B]');
    expect(between('&#13;A&#13;')).toBe('[A]');
    expect(between(' ', 'preserve')).toBe('[ ]');
  });

  it('stay where they are no white space of XML’s', () => {
    expect(between('\u00a0A\u2003')).toBe('[\u00a0A\u2003]');
  });

  it('leave a break and a tab of their own alone', () => {
    expect(read('<w:r><w:t>A </w:t><w:tab/><w:t> B</w:t><w:br/><w:t>C</w:t></w:r>')).toBe(
      'A\tB\nC',
    );
  });
});

describe('`xml:space` around a text', () => {
  const NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
  const bytes = (xml: string): Uint8Array => new TextEncoder().encode(xml);
  const doc = (attr: string, inner: string): string =>
    textOf(
      parseDocument(
        bytes(`<w:document ${NS} ${attr}><w:body><w:p>${inner}</w:p></w:body></w:document>`),
      ),
    );

  it('counts for every text in it that says nothing of its own', () => {
    const texts = run('A') + run(' ') + run('B ', 'default');
    expect(doc('xml:space="preserve"', texts)).toBe('A B');
    expect(doc('', texts)).toBe('AB');
  });

  it('is asked in headers, notes and comments as well', () => {
    const p = `<w:p>${run(' A ')}${run(' B ', 'preserve')}</w:p>`;
    expect(textOf(parseHeaderFooter(bytes(`<w:hdr ${NS}>${p}</w:hdr>`)))).toBe('A B ');
    const notes = parseNotes(
      bytes(`<w:footnotes ${NS}><w:footnote w:id="2">${p}</w:footnote></w:footnotes>`),
      'w:footnotes',
      'w:footnote',
    );
    expect(textOf(notes.get('2')!)).toBe('A B ');
    const comments = parseComments(
      bytes(`<w:comments ${NS}><w:comment w:id="3" w:author="a">${p}</w:comment></w:comments>`),
    );
    expect(textOf(comments.get('3')!.content)).toBe('A B ');
  });
});
