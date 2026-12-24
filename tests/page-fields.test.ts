import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import { expectLinear } from './fixtures/cost-growth';
import type { BodyElement } from '@/core/document-model';
import { flowRenderOptions } from '@/core/converter/project';
import { Ream } from '@/core/converter/ream';
import { FontRegistry } from '@/core/font';
import { buildHeaderFooterContent } from '@/excel/header-footer';
import { layoutStyledDocument } from '@/layout/styled-layout';
import { readDocx } from '@/word/docx-reader';

const FONTS = {
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
  bold: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Bold.ttf')),
};

// Body that paginates to three pages via forced page breaks.
const THREE_PAGES =
  '<w:p><w:r><w:t>one</w:t></w:r></w:p>' +
  '<w:p><w:pPr><w:pageBreakBefore/></w:pPr><w:r><w:t>two</w:t></w:r></w:p>' +
  '<w:p><w:pPr><w:pageBreakBefore/></w:pPr><w:r><w:t>three</w:t></w:r></w:p>' +
  '<w:sectPr><w:footerReference w:type="default" r:id="rId11"/></w:sectPr>';

// "Page <PAGE> of <NUMPAGES>" — PAGE as a complex field (fldChar/instrText),
// NUMPAGES as a simple field, both with a stale cached result of "1".
const FOOTER =
  '<w:p><w:r><w:t xml:space="preserve">Page </w:t></w:r>' +
  '<w:r><w:fldChar w:fldCharType="begin"/></w:r>' +
  '<w:r><w:instrText> PAGE \\* MERGEFORMAT </w:instrText></w:r>' +
  '<w:r><w:fldChar w:fldCharType="separate"/></w:r>' +
  '<w:r><w:t>1</w:t></w:r>' +
  '<w:r><w:fldChar w:fldCharType="end"/></w:r>' +
  '<w:r><w:t xml:space="preserve"> of </w:t></w:r>' +
  '<w:fldSimple w:instr=" NUMPAGES "><w:r><w:t>1</w:t></w:r></w:fldSimple></w:p>';

function pageText(commands: ReadonlyArray<{ type: string }>): string {
  let out = '';
  for (const c of commands) {
    if (c.type !== 'line') continue;
    const line = (
      c as unknown as { line: { tokens: ReadonlyArray<{ kind: string; text?: string }> } }
    ).line;
    for (const t of line.tokens) if (t.kind === 'text') out += t.text ?? '';
    out += '\n';
  }
  return out;
}

describe('PAGE / NUMPAGES fields (§17.16.5.33/.35)', () => {
  it('parses both field syntaxes into field runs', () => {
    const { doc } = readDocx(buildDocxFromBody(FOOTER));
    const para = doc.body[0]!;
    if (para.kind !== 'paragraph') throw new Error('expected paragraph');
    const fields = para.paragraph.runs.filter((r) => r.field !== undefined);
    expect(fields.map((r) => r.field)).toEqual(['PAGE', 'NUMPAGES']);
    expect(fields[0]!.text).toBe('1'); // cached result preserved
  });

  it('substitutes real numbers per page in the footer band', () => {
    const docx = buildDocxFromBody(THREE_PAGES, { footerXml: FOOTER });
    const flow = Ream.parse(docx).flow;
    const laid = layoutStyledDocument(flow.body, {
      registry: FontRegistry.fromBytes(FONTS),
      ...flowRenderOptions(flow),
    });
    expect(laid.pages.length).toBe(3);
    expect(pageText(laid.pages[0]!.commands)).toContain('Page 1 of 3');
    expect(pageText(laid.pages[1]!.commands)).toContain('Page 2 of 3');
    expect(pageText(laid.pages[2]!.commands)).toContain('Page 3 of 3');
    // The stale cache must not leak through anywhere.
    expect(pageText(laid.pages[1]!.commands)).not.toContain('Page 1 of 1');
  });

  it('renders the substituted numbers in the PDF (smoke)', async () => {
    const docx = buildDocxFromBody(THREE_PAGES, { footerXml: FOOTER });
    const pdf = await Ream.parse(docx).convert('pdf', { fonts: FONTS });
    expect(pdf.length).toBeGreaterThan(1000); // converts; glyph identity is covered above
  });

  it('reads a body field with its stored text, for a writer without pages', () => {
    const body = '<w:p><w:fldSimple w:instr=" PAGE "><w:r><w:t>7</w:t></w:r></w:fldSimple></w:p>';
    const { doc } = readDocx(buildDocxFromBody(body));
    const para = doc.body[0]!;
    if (para.kind !== 'paragraph') throw new Error('expected paragraph');
    expect(para.paragraph.runs[0]!.field).toBe('PAGE');
    expect(para.paragraph.runs[0]!.text).toBe('7');
  });

  it('unrecognized instructions keep their cached result runs', () => {
    const body =
      '<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r>' +
      '<w:r><w:instrText> REF _Toc123 </w:instrText></w:r>' +
      '<w:r><w:fldChar w:fldCharType="separate"/></w:r>' +
      '<w:r><w:t>Chapter 3</w:t></w:r>' +
      '<w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>';
    const { doc } = readDocx(buildDocxFromBody(body));
    const para = doc.body[0]!;
    if (para.kind !== 'paragraph') throw new Error('expected paragraph');
    expect(para.paragraph.runs.map((r) => r.text).join('')).toBe('Chapter 3');
    expect(para.paragraph.runs.every((r) => r.field === undefined)).toBe(true);
  });
});
describe('a section that numbers its pages in numerals of its own (§17.6.12)', () => {
  // Front matter numbered i, ii, then a body that starts again at 1 — how a
  // thesis or a book is paginated, and bug793632.pdf's four pages.
  const FRONT_AND_BODY =
    '<w:p><w:r><w:t>Front one</w:t></w:r></w:p>' +
    '<w:p><w:pPr><w:pageBreakBefore/></w:pPr><w:r><w:t>Front two</w:t></w:r></w:p>' +
    '<w:p><w:pPr><w:sectPr><w:footerReference w:type="default" r:id="rId11"/>' +
    '<w:pgNumType w:fmt="lowerRoman"/></w:sectPr></w:pPr></w:p>' +
    '<w:p><w:r><w:t>Body one</w:t></w:r></w:p>' +
    '<w:sectPr><w:footerReference w:type="default" r:id="rId11"/>' +
    '<w:pgNumType w:start="1"/></w:sectPr>';

  it('prints each page’s number in its section’s numerals, and restarts where told', () => {
    const docx = buildDocxFromBody(FRONT_AND_BODY, { footerXml: FOOTER });
    const flow = Ream.parse(docx).flow;
    expect(flow.sections[0]?.properties.pageNumberFormat).toBe('lowerRoman');
    const laid = layoutStyledDocument(flow.body, {
      registry: FontRegistry.fromBytes(FONTS),
      ...flowRenderOptions(flow),
    });
    const feet = laid.pages.map((page) => /Page (\S+) of/u.exec(pageText(page.commands))?.[1]);
    expect(feet).toEqual(['i', 'ii', '1']);
  });

  it('writes the numbering back out, so a round trip keeps it', async () => {
    const docx = buildDocxFromBody(FRONT_AND_BODY, { footerXml: FOOTER });
    const again = readDocx(await Ream.parse(docx).convert('docx')).doc;
    expect(again.sections[0]?.properties.pageNumberFormat).toBe('lowerRoman');
    expect(again.sections[1]?.properties.pageNumberStart).toBe(1);
  });
});

describe('&F — the workbook file name (§18.3.1.34)', () => {
  it('prints it when the caller supplies one, and drops it otherwise', () => {
    // A byte-oriented reader cannot know the name, so it is an explicit input
    // like `now`. Five of the first forty POI workbooks head every page with it,
    // and dropped it silently.
    const named = buildHeaderFooterContent('&L&F', 'Sheet1', { fileName: 'report.xlsx' });
    const text = (body: ReadonlyArray<BodyElement>): string =>
      body
        .flatMap((el) => (el.kind === 'paragraph' ? el.paragraph.runs.map((r) => r.text) : []))
        .join('');
    expect(text(named)).toBe('report.xlsx');
    // Without a name the code drops and the region is empty — as before.
    expect(buildHeaderFooterContent('&L&F', 'Sheet1')).toEqual([]);
    // …and it composes with the other codes.
    expect(text(buildHeaderFooterContent('&Cx&F', 'Sheet1', { fileName: 'a.xlsx' }))).toBe(
      'xa.xlsx',
    );
  });
});

// §17.16.5.44 MACROBUTTON — the words a reader SEES are in the instruction,
// after the macro's name, and the field caches no result of its own.
// Unsupportedtextfields.docx asks for "contacts  ssss" and we printed a blank
// line where LibreOffice prints them.
describe('MACROBUTTON (§17.16.5.44)', () => {
  const runsOf = (instr: string): string => {
    const body =
      '<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r>' +
      `<w:r><w:instrText xml:space="preserve">${instr}</w:instrText></w:r>` +
      '<w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>';
    const el = Ream.parse(buildDocxFromBody(body)).flow.body[0] as BodyElement;
    if (el.kind !== 'paragraph') throw new Error('expected a paragraph');
    return el.paragraph.runs.map((r) => r.text).join('');
  };

  it('shows the display text past the macro name', () => {
    expect(runsOf(' MACROBUTTON  AddToContacts contacts  ssss ')).toBe('contacts  ssss');
  });

  it('shows nothing when the field names only a macro', () => {
    expect(runsOf(' MACROBUTTON AddToContacts ')).toBe('');
  });

  it('trims a display text with a long run of blanks inside in time linear in it', () => {
    // `\s+$` tried every blank of the run before giving up at the word after it.
    expectLinear((n) => {
      const shown = `x${' '.repeat(n)}y`;
      const docx = buildDocxFromBody(
        '<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r>' +
          `<w:r><w:instrText xml:space="preserve"> MACROBUTTON Go ${shown} </w:instrText></w:r>` +
          '<w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>',
      );
      return () => {
        const el = Ream.parse(docx).flow.body[0] as BodyElement;
        if (el.kind !== 'paragraph') throw new Error('expected a paragraph');
        expect(el.paragraph.runs.map((r) => r.text).join('')).toBe(shown);
      };
    }, 100_000);
  }, 60_000);

  it('leaves a field that caches its own result alone', () => {
    const body =
      '<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r>' +
      '<w:r><w:instrText xml:space="preserve"> MACROBUTTON M shown </w:instrText></w:r>' +
      '<w:r><w:fldChar w:fldCharType="separate"/></w:r>' +
      '<w:r><w:t>cached</w:t></w:r>' +
      '<w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>';
    const el = Ream.parse(buildDocxFromBody(body)).flow.body[0] as BodyElement;
    if (el.kind !== 'paragraph') throw new Error('expected a paragraph');
    expect(el.paragraph.runs.map((r) => r.text).join('')).toBe('cached');
  });
});
