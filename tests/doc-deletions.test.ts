// Text a tracked change deleted, in a .doc: `sprmCFRMarkDel`, [MS-DOC] §2.6.1.
// It is left out, as a .docx's `w:del` is; what a change inserted is plain text.

import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildDoc, buildPicf } from './fixtures/build-doc';
import { buildDoc6 } from './fixtures/build-doc6';
import { buildDocxFromBody } from './fixtures/build-docx';
import { buildTinyPng } from './fixtures/build-png';
import type { DocFormatRun } from './fixtures/build-doc';
import type { BodyElement } from '@/core/document-model';
import type { FlowDoc } from '@/core/ir/flow';
import { Ream } from '@/core/converter/ream';
import { readDoc } from '@/word/doc/doc-reader';
import { readDocx } from '@/word/docx-reader';

type BuildOptions = NonNullable<Parameters<typeof buildDoc>[1]>;

const CELL = '\x07';
const DRAWN = '\x08';

// "a[-b-]c{+d+}": b deleted, d inserted, as a text and its runs.
function marked(source: string): { text: string; formatRuns: Array<DocFormatRun> } {
  const formatRuns: Array<DocFormatRun> = [];
  let text = '';
  for (const part of source.split(/(\[-[^]*?-\]|\{\+[^]*?\+\})/u)) {
    const deleted = part.startsWith('[-');
    const inserted = part.startsWith('{+');
    const plain = deleted || inserted ? part.slice(2, -2) : part;
    if (plain.length === 0) continue;
    text += plain;
    formatRuns.push({
      length: plain.length,
      ...(deleted ? { deleted } : {}),
      ...(inserted ? { inserted } : {}),
    });
  }
  return { text, formatRuns };
}

function build(source: string, options: BuildOptions = {}): Uint8Array {
  const { text, formatRuns } = marked(source);
  return buildDoc([{ text, compressed: false }], { formatRuns, ...options });
}

function textOf(content: ReadonlyArray<BodyElement>): Array<string> {
  return content.flatMap((el) =>
    el.kind === 'paragraph'
      ? [el.paragraph.runs.map((r) => r.text).join('')]
      : el.kind === 'table'
        ? el.table.rows.map((row) => row.cells.map((c) => textOf(c.content).join('/')).join(' | '))
        : [`<${el.kind}>`],
  );
}

const read = (source: string, options?: BuildOptions): FlowDoc =>
  readDoc(build(source, options)).doc;

// Three rows of two cells, the paragraph that ends each row on its own.
const ROW = (a: string, b: string, end = CELL): string => `${a}${CELL}${b}${CELL}${end}`;
function tableOf(rows: ReadonlyArray<string>): BuildOptions {
  return {
    paraRuns: rows.flatMap((row) => {
      const { text } = marked(row);
      const cells = text.split(CELL).slice(0, 2);
      return [
        ...cells.map((c) => ({ length: c.length + 1, inTable: true })),
        { length: 1, inTable: true, rowEnd: true, cellEdgesTwips: [0, 2000, 4000] },
      ];
    }),
  };
}

describe('the text a tracked change deleted in a .doc', () => {
  it('is left out, and what replaced it stays', () => {
    // 53446.doc, a contract's table: read as live it said "13,44430,000".
    expect(textOf(read('Firm [-13,444-]{+30,000+} MMBtu/d\r').body)).toEqual([
      'Firm 30,000 MMBtu/d',
    ]);
  });

  it.each(['md', 'html', 'docx'] as const)('is in no output: %s', async (to) => {
    const bytes = await Ream.parse(build('Firm [-13,444-]{+30,000+} MMBtu/d\r')).convert(to);
    const text =
      to === 'docx'
        ? textOf(readDocx(bytes).doc.body).join('\n')
        : new TextDecoder().decode(bytes).replace(/<[^>]*>/gu, '');
    expect(text).toContain('Firm 30,000 MMBtu/d');
    expect(text).not.toContain('13,444');
  });

  it('keeps its paragraph where the mark is deleted, as the .docx reader does', () => {
    const change = 'w:id="1" w:author="a" w:date="2026-01-01T00:00:00Z"';
    const mark = `<w:pPr><w:rPr><w:del ${change}/></w:rPr></w:pPr>`;
    const live = (t: string): string => `<w:r><w:t>${t}</w:t></w:r>`;
    const gone = (t: string): string =>
      `<w:del ${change}><w:r><w:delText>${t}</w:delText></w:r></w:del>`;
    const docx = buildDocxFromBody(
      `<w:p>${mark}${live('one')}${gone(' X')}</w:p><w:p>${live('two')}</w:p>` +
        `<w:p>${mark}${gone('gone')}</w:p><w:p>${live('three')}</w:p>`,
    );
    const doc = read('one[- X\r-]two\r[-gone\r-]three\r');
    expect(textOf(doc.body)).toEqual(['one', 'two', '', 'three']);
    expect(textOf(doc.body)).toEqual(textOf(readDocx(docx).doc.body));
  });

  it('takes a table row with its own mark, or with every mark in it', () => {
    const rows = [
      ROW('a', 'b'),
      ROW('c', 'd', `[-${CELL}-]`),
      `[-e${CELL}f${CELL}-]${CELL}`,
      ROW('[-g-]', 'h'),
    ];
    expect(textOf(read(rows.join(''), tableOf(rows)).body)).toEqual(['a | b', ' | h']);
  });

  it('takes a table whose every row is deleted', () => {
    const rows = [`[-${ROW('a', 'b')}-]`, `[-${ROW('c', 'd')}-]`];
    const options = tableOf(rows);
    const doc = read(`before\r${rows.join('')}after\r`, {
      paraRuns: [{ length: 7 }, ...options.paraRuns!, { length: 6 }],
    });
    expect(textOf(doc.body)).toEqual(['before', 'after']);
  });

  it('may be a field whole, or the result an update replaced', () => {
    expect(textOf(read('a[-\x13 REF x \x14old\x15-]b\r').body)).toEqual(['ab']);
    expect(textOf(read('a\x13 REF x \x14[-old-]{+new+}\x15b\r').body)).toEqual(['anewb']);
    expect(textOf(read('a\x13[- REF x-]{+ REF y+} \x14new\x15b\r').body)).toEqual(['anewb']);
  });

  it('hides nothing after a field whose marks are deleted in part', () => {
    expect(textOf(read('a\x13 REF x [-\x14old\x15-]b\rnext\r').body)).toEqual(['ab', 'next']);
    expect(textOf(read('a[-\x13 REF x -]\x14new\x15b\rnext\r').body)).toEqual(['anewb', 'next']);
  });

  it('may be a picture', () => {
    const png = buildTinyPng(2, 2, [255, 0, 0, 255]);
    const pictures = (deleted: boolean): number =>
      readDoc(
        buildDoc([{ text: 'aa\x01\r', compressed: false }], {
          formatRuns: [{ length: 2 }, { length: 1, picOffset: 0, deleted }, { length: 1 }],
          data: buildPicf(png, 1440, 720),
        }),
      ).doc.resources.size;
    expect([pictures(false), pictures(true)]).toEqual([1, 0]);
  });

  it('is left out of a header, a footer and a text box too', () => {
    // Their stories follow the main text, whose runs the test's go on from.
    const doc = readDoc(
      buildDoc([{ text: `Body${DRAWN}\r`, compressed: false }], {
        headerFooter: { defaultHeader: 'Rev 23 of 26', defaultFooter: '09/1728/99' },
        shapes: [{ cp: 4, rectTwips: [0, 0, 5760, 1440], type: 202, text: 'In oldthe box\r' }],
        formatRuns: [
          { length: 6 + 4 },
          { length: 6, deleted: true }, // "23 of "
          { length: 2 + 1 + 3 },
          { length: 2, deleted: true }, // "17"
          { length: 5 + 1 + 3 },
          { length: 3, deleted: true }, // "old"
          { length: 9 },
        ],
      }),
    ).doc;
    const stories = [...doc.headersFooters!.values()].map((c) => textOf(c).join('/'));
    expect(stories).toEqual(['Rev 26', '09/28/99']);
    const box = doc.body.flatMap((el) => (el.kind === 'shape' ? [el.shape] : []))[0];
    expect(textOf(box?.text?.content ?? [])).toEqual(['In the box']);
  });

  describe('in the notes of a file Word wrote', () => {
    // F19's grpprls, one sprm put for another of its length: `sprmCFBold` of
    // the note's bold word, `sprmCFSpec` of the references Word numbers.
    const F19 = new Uint8Array(
      readFileSync(new URL('./fixtures/doc/F19-word-notes.doc', import.meta.url)),
    );
    const deletedFor = (sprm: ReadonlyArray<number>): FlowDoc => {
      const bytes = F19.slice();
      let put = 0;
      for (let i = 0; i + sprm.length <= bytes.length; i++) {
        if (!sprm.every((b, k) => bytes[i + k] === b)) continue;
        bytes.set([0x00, 0x08, 0x01], i);
        put++;
      }
      expect(put).toBeGreaterThan(0);
      return readDoc(bytes).doc;
    };

    it("is left out of a note's text", () => {
      const doc = deletedFor([0x35, 0x08, 0x81]);
      expect(textOf(doc.footnotes!.get('1')!)[1]).toBe('Its second paragraph, with  in it.');
    });

    it('takes a note with its reference', () => {
      const refs = (doc: FlowDoc): Array<string> =>
        doc.body.flatMap((el) =>
          el.kind === 'paragraph'
            ? el.paragraph.runs.flatMap((r) => (r.footnoteRef ? [r.footnoteRef] : []))
            : [],
        );
      expect(refs(readDoc(F19).doc)).toEqual(['1', '2', '4']);
      expect(refs(deletedFor([0x55, 0x08, 0x01]))).toEqual(['2']);
    });
  });

  it('is marked by sprm 65 in a Word 6.0 file', () => {
    const doc = readDoc(
      buildDoc6({
        text: 'Firm 13,44430,000\r',
        runs: [{ length: 5 }, { length: 6, grpprl: [65, 1] }, { length: 7, grpprl: [66, 1] }],
      }),
    ).doc;
    expect(textOf(doc.body)).toEqual(['Firm 30,000']);
  });
});
