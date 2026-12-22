// A paragraph's mark that a tracked change deleted: §17.13.5.15 `w:del` and
// §17.13.5.21 `w:moveFrom` in `w:pPr/w:rPr`, and `sprmCFRMarkDel` on a .doc's
// paragraph mark ([MS-DOC] §2.6.1). The paragraph runs on into the next one,
// whose properties are the joined one's, as Word prints it (probes delm14, delm15,
// delq15 and dels15). Each case is built twice, for both readers to give the same.

import { describe, expect, it } from 'vitest';

import { buildDoc } from './fixtures/build-doc';
import { buildDocxFromBody } from './fixtures/build-docx';
import type { DocFormatRun } from './fixtures/build-doc';
import type { BodyElement } from '@/core/document-model';
import type { FlowDoc } from '@/core/ir/flow';
import { Ream } from '@/core/converter/ream';
import { readDoc } from '@/word/doc/doc-reader';
import { readDocx } from '@/word/docx-reader';

type Side = 'center' | 'right';
/** A paragraph: `one`, `[gone]`, `one[gone]two`; a `-` at its end deletes its mark. */
interface Para {
  readonly text: string;
  readonly side?: Side;
}
/** A table of one row, each cell its paragraphs; `gone` once a change deleted it. */
interface OneRow {
  readonly cells: ReadonlyArray<ReadonlyArray<Para>>;
  readonly gone?: boolean;
}
type Block = Para | OneRow;

const p = (text: string, side?: Side): Para => ({ text, ...(side ? { side } : {}) });
const row = (...cells: ReadonlyArray<ReadonlyArray<Para>>): OneRow => ({ cells });
const isTable = (block: Block): block is OneRow => 'cells' in block;

const partsOf = (para: Para): { parts: Array<{ s: string; gone: boolean }>; mark: boolean } => {
  const mark = para.text.endsWith('-');
  const parts = (mark ? para.text.slice(0, -1) : para.text)
    .split(/(\[[^\]]*\])/u)
    .filter((s) => s !== '')
    .map((s) => ({ s: s.replace(/[[\]]/gu, ''), gone: s.startsWith('[') }));
  return { parts, mark };
};

const CHANGE = 'w:id="1" w:author="a" w:date="2026-01-01T00:00:00Z"';

function docxOf(blocks: ReadonlyArray<Block>, how = 'del'): FlowDoc {
  const para = (item: Para): string => {
    const { parts, mark } = partsOf(item);
    const jc = item.side ? `<w:jc w:val="${item.side}"/>` : '';
    const rPr = mark ? `<w:rPr><w:${how} ${CHANGE}/></w:rPr>` : '';
    const runs = parts.map(({ s, gone }) =>
      gone
        ? `<w:del ${CHANGE}><w:r><w:delText>${s}</w:delText></w:r></w:del>`
        : `<w:r><w:t xml:space="preserve">${s}</w:t></w:r>`,
    );
    return `<w:p><w:pPr>${jc}${rPr}</w:pPr>${runs.join('')}</w:p>`;
  };
  const xml = blocks.map((block) =>
    isTable(block)
      ? `<w:tbl><w:tblPr/><w:tblGrid/><w:tr>${block.gone ? `<w:trPr><w:del ${CHANGE}/></w:trPr>` : ''}${block.cells
          .map((cell) => `<w:tc><w:tcPr/>${cell.map(para).join('')}</w:tc>`)
          .join('')}</w:tr></w:tbl>`
      : para(block),
  );
  return readDocx(buildDocxFromBody(xml.join(''))).doc;
}

function docOf(blocks: ReadonlyArray<Block>): FlowDoc {
  let text = '';
  const formatRuns: Array<DocFormatRun> = [];
  const paraRuns: Array<
    NonNullable<NonNullable<Parameters<typeof buildDoc>[1]>['paraRuns']>[number]
  > = [];
  const put = (s: string, deleted: boolean): void => {
    text += s;
    formatRuns.push({ length: s.length, ...(deleted ? { deleted } : {}) });
  };
  const para = (item: Para, end: string, inTable: boolean): void => {
    const { parts, mark } = partsOf(item);
    const from = text.length;
    for (const { s, gone } of parts) put(s, gone);
    put(end, mark);
    paraRuns.push({
      length: text.length - from,
      ...(item.side ? { jc: item.side === 'center' ? 1 : 2 } : {}),
      ...(inTable ? { inTable } : {}),
    });
  };
  for (const block of blocks) {
    if (!isTable(block)) para(block, '\r', false);
    else {
      for (const cell of block.cells) {
        cell.forEach((item, i) => {
          para(item, i === cell.length - 1 ? '\x07' : '\r', true);
        });
      }
      put('\x07', block.gone === true);
      const cellEdgesTwips = [0, ...block.cells.map((_, i) => (i + 1) * 2000)];
      paraRuns.push({ length: 1, inTable: true, rowEnd: true, cellEdgesTwips });
    }
  }
  return readDoc(buildDoc([{ text, compressed: false }], { formatRuns, paraRuns })).doc;
}

// Each paragraph as `text` or `text>side`, a table as its cells.
function shown(content: ReadonlyArray<BodyElement>): Array<string> {
  return content.flatMap((el) => {
    if (el.kind === 'table') {
      return el.table.rows.map(
        (r) => `(${r.cells.map((c) => shown(c.content).join('/')).join(' | ')})`,
      );
    }
    if (el.kind !== 'paragraph') return [`<${el.kind}>`];
    const { alignment } = el.paragraph.properties;
    const side = alignment === undefined || alignment === 'left' ? '' : `>${alignment}`;
    return [el.paragraph.runs.map((r) => r.text).join('') + side];
  });
}

const T = row([p('a')], [p('b')]);
const GONE: OneRow = { cells: [[p('[a]-')], [p('[b]-')]], gone: true };

describe('a paragraph mark a tracked change deleted', () => {
  const DEL = `<w:rPr><w:del ${CHANGE}/></w:rPr>`;
  const live = (s: string): string => `<w:r><w:t xml:space="preserve">${s}</w:t></w:r>`;

  it.each<[string, ReadonlyArray<Block>, ReadonlyArray<string>]>([
    [
      'runs into the next, whose properties hold',
      [p('one-', 'center'), p('two', 'right'), p('three')],
      ['onetwo>right', 'three'],
    ],
    [
      'takes the next one its text, though that one is empty',
      [p('one-', 'center'), p('', 'right'), p('three')],
      ['one>right', 'three'],
    ],
    [
      'takes a paragraph deleted whole with it',
      [p('one'), p('[gone]-', 'center'), p('two')],
      ['one', 'two'],
    ],
    [
      'joins as many as follow one another',
      [p('one-'), p('[gone]-', 'center'), p('three', 'right'), p('four')],
      ['onethree>right', 'four'],
    ],
    [
      'leaves a paragraph whose text alone is deleted',
      [p('one'), p('[gone]', 'center'), p('two')],
      ['one', '>center', 'two'],
    ],
    [
      'before a table: a paragraph deleted whole is gone',
      [p('one'), p('[gone]-'), p('[gone]-'), T, p('[gone]-'), p('two')],
      ['one', '(a | b)', 'two'],
    ],
    [
      'before a table: text that is left stays a paragraph',
      [p('one-', 'right'), T, p('two')],
      ['one>right', '(a | b)', 'two'],
    ],
    [
      'runs on past a table that is deleted whole',
      [p('one-', 'center'), GONE, p('[gone]-'), GONE, p('two', 'right'), p('three')],
      ['onetwo>right', 'three'],
    ],
    [
      'runs no further than the first row that is left',
      [p('one-', 'right'), GONE, T, p('two')],
      ['one>right', '(a | b)', 'two'],
    ],
    [
      'in a cell',
      [row([p('a-', 'center'), p('b', 'right')], [p('c'), p('[gone]-'), p('d')]), p('two')],
      ['(ab>right | c/d)', 'two'],
    ],
    [
      'at the end of a cell',
      [row([p('a', 'right'), p('[gone]-', 'center')], [p('b')]), p('two')],
      ['(a>right | b)', 'two'],
    ],
    [
      'leaves a cell the one paragraph it has',
      [row([p('[gone]-')], [p('b')]), p('two')],
      ['( | b)', 'two'],
    ],
    ['at the end of the text', [p('one', 'right'), p('[gone]-')], ['one>right']],
    ['at the end of the text, with text left', [p('one-', 'right')], ['one>right']],
    ['leaves the one paragraph there is', [p('[gone]-', 'right')], ['>right']],
  ])('%s', (_, blocks, expected) => {
    expect(shown(docxOf(blocks).body)).toEqual(expected);
    expect(shown(docOf(blocks).body)).toEqual(expected);
  });

  it('leaves a .docx the paragraph after its last table', () => {
    // A .doc's reader gives none there, deleted or not.
    expect(shown(docxOf([T, p('[gone]-')]).body)).toEqual(['(a | b)', '']);
  });

  it('is deleted where it was moved away, too', () => {
    const moved = docxOf([p('one'), p('[gone]-'), p('two')], 'moveFrom');
    expect(shown(moved.body)).toEqual(['one', 'two']);
  });

  it('runs into a content control, and out of one', () => {
    const control = (inner: string): string =>
      `<w:sdt><w:sdtPr/><w:sdtContent>${inner}</w:sdtContent></w:sdt>`;
    const para = (text: string, pPr = ''): string =>
      `<w:p><w:pPr>${pPr}</w:pPr>${text === '' ? '' : live(text)}</w:p>`;
    const texts = (body: string): Array<string> =>
      shown(readDocx(buildDocxFromBody(body)).doc.body);
    expect(texts(para('one', DEL) + control(para('two')) + para('three'))).toEqual([
      'onetwo',
      'three',
    ]);
    expect(texts(control(para('zero') + para('one', DEL)) + para('two'))).toEqual([
      'zero',
      'onetwo',
    ]);
    expect(texts(para('one') + control(para('', DEL)) + para('two'))).toEqual(['one', 'two']);
  });

  it('leaves a document its last paragraph', () => {
    const body = `<w:p>${live('one')}</w:p><w:p><w:pPr>${DEL}</w:pPr></w:p><w:sectPr/>`;
    expect(shown(readDocx(buildDocxFromBody(body)).doc.body)).toEqual(['one', '']);
  });

  const list = (numbered: string, plain: string): string =>
    `<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>${plain}</w:pPr>${numbered}</w:p>`;
  const numberingXml =
    '<w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>';

  it('counts no list item that is gone', async () => {
    const docx = buildDocxFromBody(
      list(live('one'), '') +
        list(`<w:del ${CHANGE}><w:r><w:delText>gone</w:delText></w:r></w:del>`, DEL) +
        list(live('two'), DEL) +
        list(live('three'), ''),
      { numberingXml },
    );
    const text = new TextDecoder().decode(await Ream.parse(docx).convert('md'));
    expect(text.trim().split(/\n+/u)).toEqual(['1. one', '2. twothree']);
  });

  const section = (left: number): string =>
    `<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:left="${String(left)}" w:right="1440" w:top="1440" w:bottom="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>`;

  it('breaks no section, and one it joins to keeps its own', () => {
    const lefts = (body: string): Array<[number, number | undefined]> =>
      readDocx(buildDocxFromBody(body)).doc.sections.map((s) => [
        s.endIndex,
        s.properties.margins?.left,
      ]);
    const two = `<w:p>${live('two')}</w:p>`;
    expect(
      lefts(`<w:p><w:pPr>${DEL}${section(3600)}</w:pPr>${live('one')}</w:p>${two}${section(1440)}`),
    ).toEqual([[1, 72]]);
    expect(
      lefts(
        `<w:p><w:pPr>${DEL}</w:pPr>${live('one')}</w:p><w:p><w:pPr>${section(3600)}</w:pPr></w:p>${two}${section(1440)}`,
      ),
    ).toEqual([
      [1, 180],
      [2, 72],
    ]);
  });

  // A section's headers and footers by their letter and number: `h1 f1`.
  const parts = (names: string): string =>
    [...names.matchAll(/([hf])(\d)/gu)]
      .map(([id, kind]) => {
        const tag = kind === 'h' ? 'header' : 'footer';
        return `<w:${tag}Reference w:type="default" r:id="${id}"/>`;
      })
      .join('');

  it.each([
    ['h2', 'h2 f0'], // the footer is the section's before, not the one's that is gone
    ['', 'h1 f1'],
    ['h2 f2', 'h2 f2'],
  ])('gives the next section, with "%s" of its own, "%s"', (own, expected) => {
    const sect = (names: string, mark = ''): string =>
      `<w:p><w:pPr>${mark}<w:sectPr>${parts(names)}</w:sectPr></w:pPr>${live('x')}</w:p>`;
    const { sections } = readDocx(
      buildDocxFromBody(sect('h0 f0') + sect('h1 f1', DEL) + sect(own) + sect('h3 f3')),
    ).doc;
    const names = sections.map(({ properties: { headers, footers } }) =>
      [...headers, ...footers].map((r) => r.relationshipId).join(' '),
    );
    expect(names).toEqual(['h0 f0', expected, 'h3 f3']);
  });

  it('keeps a bookmark, a note and a field that runs over it', () => {
    const run = (inner: string): string => `<w:r>${inner}</w:r>`;
    const body =
      `<w:p><w:pPr>${DEL}</w:pPr><w:bookmarkStart w:id="1" w:name="here"/><w:bookmarkEnd w:id="1"/></w:p>` +
      '<w:commentRangeEnd w:id="4"/>' +
      `<w:p><w:pPr>${DEL}</w:pPr>${run('<w:fldChar w:fldCharType="begin"/>')}${run('<w:instrText> REF here </w:instrText>')}</w:p>` +
      `<w:p>${run('<w:fldChar w:fldCharType="separate"/>')}${live('result')}${run('<w:fldChar w:fldCharType="end"/>')}${live(' after')}</w:p>`;
    const el = readDocx(buildDocxFromBody(body)).doc.body[0];
    expect(el?.kind === 'paragraph' ? el.paragraph.bookmarks : undefined).toEqual(['here']);
    expect(shown(readDocx(buildDocxFromBody(body)).doc.body)).toEqual(['result after']);
  });
});

describe("a .doc's section whose break a tracked change deleted", () => {
  it('is one with the next, on its page', () => {
    const doc = (deleted: boolean): FlowDoc =>
      readDoc(
        buildDoc([{ text: 'one\x0ctwo\r', compressed: false }], {
          formatRuns: [{ length: 3 }, { length: 1, deleted }, { length: 4 }],
          sections: [
            { length: 4, pageSizeTwips: { width: 15840, height: 12240 } },
            { length: 4, pageSizeTwips: { width: 12240, height: 15840 } },
          ],
        }),
      ).doc;
    expect(shown(doc(false).body)).toEqual(['one', 'two']);
    expect(doc(false).sections).toHaveLength(2);
    expect(shown(doc(true).body)).toEqual(['onetwo']);
    expect(doc(true).sections).toHaveLength(0);
    expect(doc(true).section?.pageSize?.width).toBe(612);
  });

  it.each([
    [{ defaultHeader: 'h2' }, 'h2 f0'],
    [{}, 'h1 f1'],
    [{ defaultHeader: 'h2', defaultFooter: 'f2' }, 'h2 f2'],
  ])('leaves its headers and footers to one with none: %o has %s', (own, expected) => {
    const doc = readDoc(
      buildDoc([{ text: 'zero\x0cone\x0ctwo\r', compressed: false }], {
        formatRuns: [{ length: 8 }, { length: 1, deleted: true }, { length: 40 }],
        sections: [{ length: 5 }, { length: 4 }, { length: 4 }],
        headerFooter: [
          { defaultHeader: 'h0', defaultFooter: 'f0' },
          { defaultHeader: 'h1', defaultFooter: 'f1' },
          own,
        ],
      }),
    ).doc;
    const { headers, footers } = doc.sections[1]!.properties;
    const words = [...headers, ...footers].map((r) =>
      shown(doc.headersFooters!.get(r.relationshipId)!).join('/'),
    );
    expect(shown(doc.body)).toEqual(['zero', 'onetwo']);
    expect(words.join(' ')).toBe(expected);
  });
});
