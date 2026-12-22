// §17.16.5 PAGE, NUMPAGES, SECTIONPAGES and SECTION outside headers and
// footers. Word works them out wherever they stand and never prints the stored
// result; each rule here is one of our probes pg1 to pg4 (Word for Mac, 22.12),
// whose fields all store "77". Read as stored, a cover's "Page 1 of 1" said so
// in a document of any length.
import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import type { BuildDocxOptions } from './fixtures/build-docx';
import type { LayoutProfile } from '@/layout/styled-layout';
import { pageFieldCode, pageFieldText } from '@/core/numbering/page-fields';
import { flowRenderOptions } from '@/core/converter/project';
import { Ream } from '@/core/converter/ream';
import { FontRegistry } from '@/core/font';
import { layoutStyledDocument } from '@/layout/styled-layout';
import { readDocx } from '@/word/docx-reader';

const FONTS = {
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
};

const run = (text: string, rPr = ''): string =>
  `<w:r><w:rPr>${rPr}</w:rPr><w:t xml:space="preserve">${text}</w:t></w:r>`;
/** A complex field storing `stored`, its code in `rPr` and its result in `result` (or `rPr`). */
const field = (
  code: string,
  options: { stored?: string; rPr?: string; result?: string; attrs?: string } = {},
): string => {
  const { stored = '77', rPr = '', attrs = '' } = options;
  const result =
    stored === ''
      ? ''
      : `<w:r><w:fldChar w:fldCharType="separate"/></w:r>${run(stored, options.result ?? rPr)}`;
  return (
    `<w:r><w:rPr>${rPr}</w:rPr><w:fldChar w:fldCharType="begin"${attrs}/></w:r>` +
    `<w:r><w:rPr>${rPr}</w:rPr><w:instrText xml:space="preserve"> ${code} </w:instrText></w:r>` +
    `${result}<w:r><w:fldChar w:fldCharType="end"/></w:r>`
  );
};
const simple = (code: string, rPr = '', attrs = ''): string =>
  `<w:fldSimple w:instr=" ${code} "${attrs}>${run('77', rPr)}</w:fldSimple>`;
const p = (inner: string, pPr = ''): string => `<w:p><w:pPr>${pPr}</w:pPr>${inner}</w:p>`;
const newPage = p('<w:r><w:br w:type="page"/></w:r>');
const section = (type: string, numbers = ''): string =>
  p(`<w:r><w:t>.</w:t></w:r>`, `<w:sectPr><w:type w:val="${type}"/>${numbers}</w:sectPr>`);
const all = (label: string): string =>
  p(
    run(`${label} `) +
      ['PAGE', 'NUMPAGES', 'SECTIONPAGES', 'SECTION'].map((f) => field(f)).join(run('/')),
  );
const note = (kind: 'foot' | 'end', content: string): string =>
  `<w:${kind}note w:id="1">${content}</w:${kind}note>`;

/** Each page's lines, laid out. */
const pagesOf = (
  body: string,
  options: BuildDocxOptions = {},
  layoutProfile: LayoutProfile = 'word',
): Array<Array<string>> => {
  const flow = Ream.parse(buildDocxFromBody(body, options)).flow;
  const laid = layoutStyledDocument(flow.body, {
    registry: FontRegistry.fromBytes(FONTS),
    ...flowRenderOptions(flow),
    layoutProfile,
  });
  return laid.pages.map((page) =>
    page.commands.flatMap((c) =>
      c.type === 'line'
        ? [c.line.tokens.map((t) => (t.kind === 'text' ? t.text : '')).join('')]
        : [],
    ),
  );
};
/** What follows `label` on the one line that holds it (a note's opens with its number). */
const after = (pages: ReadonlyArray<ReadonlyArray<string>>, label: string): string | undefined =>
  pages
    .flat()
    .map((line) => new RegExp(`(?:^|[^a-z])${label} (.*)$`, 'u').exec(line)?.[1])
    .find((rest) => rest !== undefined);

describe('a page field in the text', () => {
  const cell = (content: string): string =>
    '<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="6000"/>' +
    `</w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="6000" w:type="dxa"/></w:tcPr>${content}</w:tc></w:tr></w:tbl>`;
  const box = (content: string): string =>
    p(
      '<w:r><w:pict xmlns:v="urn:schemas-microsoft-com:vml"><v:shape type="#_x0000_t202" ' +
        'style="position:absolute;margin-left:200pt;margin-top:0;width:200pt;height:60pt">' +
        `<v:textbox><w:txbxContent>${content}</w:txbxContent></v:textbox></v:shape></w:pict></w:r>`,
    );

  it('prints its page and the counts in the body, a table, a text box and a note', () => {
    const pages = pagesOf(
      p(run('one')) +
        newPage +
        all('body') +
        cell(all('cell')) +
        box(all('box')) +
        p(run('note') + '<w:r><w:footnoteReference w:id="1"/></w:r>') +
        newPage +
        p(run('three')),
      { footnotesXml: note('foot', all('foot')) },
    );
    expect(pages).toHaveLength(3);
    for (const place of ['body', 'cell', 'box', 'foot']) {
      expect(after(pages, place), place).toBe('2/3/3/1');
    }
  });

  it('prints, in an endnote, the page and the section of its reference', () => {
    const pages = pagesOf(
      p(run('one')) +
        newPage +
        p(run('note') + '<w:r><w:endnoteReference w:id="1"/></w:r>') +
        section('nextPage') +
        p(run('three')),
      { endnotesXml: note('end', all('end')) },
    );
    expect(after([pages[2]!], 'end')).toBeDefined();
    expect(after(pages, 'end')).toBe('2/3/2/1');
  });

  it('has a place where it stores no result, and prints it once found', () => {
    const pages = pagesOf(newPage + p(run('at ') + field('PAGE', { stored: '' })));
    expect(after(pages, 'at')).toBe('2');
  });

  it('prints the first page of a heading row on every repeat of it', () => {
    const row = (content: string, header = ''): string =>
      `<w:tr>${header}<w:tc><w:tcPr><w:tcW w:w="6000" w:type="dxa"/></w:tcPr>${content}</w:tc></w:tr>`;
    const pages = pagesOf(
      '<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="6000"/></w:tblGrid>' +
        row(p(run('head ') + field('PAGE')), '<w:trPr><w:tblHeader/></w:trPr>') +
        Array.from({ length: 80 }, () => row(p(run('row ') + field('PAGE')))).join('') +
        '</w:tbl>',
    );
    expect(pages.length).toBeGreaterThan(1);
    pages.forEach((lines, i) => {
      expect(lines.filter((line) => line.startsWith('head '))).toEqual(['head 1']);
      expect(new Set(lines.filter((line) => line.startsWith('row ')))).toEqual(
        new Set([`row ${String(i + 1)}`]),
      );
    });
  });

  it('is set at the width of the number it prints', () => {
    // Twelve pages: "of 12" stands where the text "of 12" does, not "of 7".
    const doc = (count: string): string =>
      p(run('of ') + count + run(' pages')) + newPage.repeat(11) + p(run('end'));
    const place = (count: string): ReadonlyArray<number> => {
      const flow = Ream.parse(buildDocxFromBody(doc(count))).flow;
      const laid = layoutStyledDocument(flow.body, {
        registry: FontRegistry.fromBytes(FONTS),
        ...flowRenderOptions(flow),
      });
      const line = laid.pages[0]!.commands.find((c) => c.type === 'line');
      if (line?.type !== 'line') throw new Error('expected a line');
      return line.line.tokens.map((t) => t.widthPt);
    };
    expect(place(field('NUMPAGES', { stored: '7' }))).toEqual(place(run('12')));
  });
});

describe('the number a page field prints', () => {
  it('is in the numerals of its own section, and counts from the page’s own start', () => {
    // pg4: a continuous section that starts at 20 leaves the page it begins on
    // its number, and the next is 21; the header is in the first section's.
    const pages = pagesOf(
      all('a') +
        section('nextPage') +
        all('b') +
        section('continuous', '<w:pgNumType w:fmt="lowerRoman"/>') +
        all('c') +
        newPage +
        all('d') +
        section('continuous', '<w:pgNumType w:fmt="lowerLetter" w:start="20"/>') +
        all('e') +
        '<w:sectPr><w:type w:val="continuous"/></w:sectPr>',
      { headerXml: all('top') },
    );
    expect(pages).toHaveLength(2);
    expect(after(pages, 'a')).toBe('1/2/1/1');
    expect(after(pages, 'b')).toBe('i/2/1/2');
    expect(after(pages, 'c')).toBe('a/2/2/3');
    expect(after(pages, 'd')).toBe('u/2/2/3');
    expect(after(pages, 'e')).toBe('21/2/1/4');
  });

  it('takes the numerals its switches name', () => {
    const at = { pageNumber: 12, totalPages: 5, section: 1, sectionPages: 1 };
    const cases: Array<[string, string]> = [
      ['PAGE', 'L'],
      ['page', 'L'],
      ['PAGE \\* Arabic', '12'],
      ['PAGE \\* roman', 'xii'],
      ['PAGE \\*roman', 'xii'],
      ['PAGE \\* "roman"', 'xii'],
      ['PAGE \\* ROMAN', 'XII'],
      ['PAGE \\* Roman', 'XII'],
      ['PAGE \\* alphabetic', 'l'],
      ['PAGE \\* ALPHABETIC', 'L'],
      ['PAGE \\* Ordinal', '12th'],
      ['PAGE \\* CardText', 'twelve'],
      ['PAGE \\* OrdText', 'twelfth'],
      ['PAGE \\* CardText \\* Upper', 'TWELVE'],
      ['PAGE \\* CardText \\* FirstCap', 'Twelve'],
      ['PAGE \\* ArabicDash', '- 12 -'],
      ['PAGE \\# 000', '012'],
      ['PAGE \\* roman \\* MERGEFORMAT', 'xii'],
      ['NUMPAGES', '5'],
      ['NUMPAGES \\* roman', 'v'],
      ['NUMPAGES \\# 000', '005'],
    ];
    for (const [code, printed] of cases) {
      const read = pageFieldCode(` ${code} `)!;
      const { field: name, switches } = read;
      const asked = { field: name, ...(switches !== undefined ? { fieldSwitches: switches } : {}) };
      expect(pageFieldText(asked, { ...at, pageNumberFormat: 'upperLetter' }, 'en-US'), code).toBe(
        printed,
      );
    }
    expect(pageFieldCode(' PAGEREF _Toc1 \\h ')).toBeUndefined();
  });

  it('is its stored result where the field is locked, but not in a header', () => {
    const locked =
      p(run('complex ') + field('PAGE', { attrs: ' w:fldLock="1"' })) +
      p(run('simple ') + simple('PAGE', '', ' w:fldLock="true"'));
    const pages = pagesOf(locked, {
      headerXml: p(run('top ') + field('PAGE', { attrs: ' w:fldLock="1"' })),
    });
    expect(after(pages, 'complex')).toBe('77');
    expect(after(pages, 'simple')).toBe('77');
    const banded = pagesOf(
      locked + '<w:sectPr><w:headerReference w:type="default" r:id="rId10"/></w:sectPr>',
      { headerXml: p(run('top ') + field('PAGE', { attrs: ' w:fldLock="1"' })) },
    );
    expect(after(banded, 'top')).toBe('1');
  });

  it('leaves SECTION and SECTIONPAGES stored under libreoffice, as LibreOffice does', () => {
    expect(after(pagesOf(all('body'), {}, 'libreoffice'), 'body')).toBe('1/1/77/77');
    expect(after(pagesOf(all('body'), {}, 'ream'), 'body')).toBe('1/1/1/1');
  });

  it('is printed in a header’s table and text box too', () => {
    const pages = pagesOf(
      p(run('one')) +
        newPage +
        p(run('two')) +
        '<w:sectPr><w:headerReference w:type="default" r:id="rId10"/></w:sectPr>',
      { headerXml: cellOf(all('cell')) + p('') },
    );
    expect(pages.map((lines) => lines.find((line) => line.startsWith('cell ')))).toEqual([
      'cell 1/2/2/1',
      'cell 2/2/2/1',
    ]);
  });
});

function cellOf(content: string): string {
  return (
    '<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="6000"/>' +
    `</w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="6000" w:type="dxa"/></w:tcPr>${content}</w:tc></w:tr></w:tbl>`
  );
}

describe('the formatting a page field prints in', () => {
  const CODE = '<w:sz w:val="28"/>';
  const RESULT = '<w:b/><w:sz w:val="40"/>';
  const setIn = (content: string): readonly [boolean, number | undefined] => {
    const el = readDocx(buildDocxFromBody(p(content))).doc.body[0]!;
    if (el.kind !== 'paragraph') throw new Error('expected paragraph');
    const { bold, fontSizePt } = el.paragraph.runs.find((r) => r.field !== undefined)!.properties;
    return [bold === true, fontSizePt];
  };

  it('is that of its name in the code, or the result’s under MERGEFORMAT', () => {
    expect(setIn(field('PAGE', { rPr: CODE, result: RESULT }))).toEqual([false, 14]);
    expect(setIn(field('PAGE \\* MERGEFORMAT', { rPr: CODE, result: RESULT }))).toEqual([true, 20]);
    expect(setIn(field('PAGE \\* MERGEFORMAT', { rPr: CODE, stored: '' }))).toEqual([false, 14]);
    // pg3: the code in two runs, the field's name in the second.
    const split = field('PAGE', { result: RESULT }).replace(
      '<w:r><w:rPr></w:rPr><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r>',
      `<w:r><w:rPr>${RESULT}</w:rPr><w:instrText xml:space="preserve"> </w:instrText></w:r>` +
        `<w:r><w:rPr>${CODE}</w:rPr><w:instrText>PAGE </w:instrText></w:r>`,
    );
    expect(setIn(split)).toEqual([false, 14]);
  });

  it('is the paragraph’s for a w:fldSimple, or the result’s under MERGEFORMAT', () => {
    // 11 pt is the fixture's default size.
    expect(setIn(simple('PAGE', RESULT))).toEqual([false, 11]);
    expect(setIn(simple('PAGE \\* MERGEFORMAT', RESULT))).toEqual([true, 20]);
  });

  it('is written back with its switches and its lock', async () => {
    const source = buildDocxFromBody(
      p(field('PAGE \\* roman', { attrs: ' w:fldLock="1"' }) + field('SECTIONPAGES')),
    );
    const again = readDocx(await Ream.parse(source).convert('docx')).doc.body[0]!;
    if (again.kind !== 'paragraph') throw new Error('expected paragraph');
    const read = again.paragraph.runs.filter((r) => r.field !== undefined);
    expect(read.map((r) => [r.field, r.fieldSwitches, r.fieldLocked, r.text])).toEqual([
      ['PAGE', '\\* roman', true, '77'],
      ['SECTIONPAGES', undefined, undefined, '77'],
    ]);
  });
});
