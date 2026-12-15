import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import type { BodyElement } from '@/core/document-model';
import { flowRenderOptions } from '@/core/converter/project';
import { Ream } from '@/core/converter/ream';
import { FontRegistry } from '@/core/font';
import { layoutStyledDocument } from '@/layout/styled-layout';
import { readDocx } from '@/word/docx-reader';
import { writeDocx } from '@/word/docx-writer';

const FONTS = {
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
  bold: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Bold.ttf')),
};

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

function layoutOf(docx: Uint8Array, extra: Record<string, unknown> = {}) {
  const flow = Ream.parse(docx).flow;
  return layoutStyledDocument(flow.body, {
    registry: FontRegistry.fromBytes(FONTS),
    ...flowRenderOptions(flow),
    ...extra,
  });
}

const decode = (b: Uint8Array) => new TextDecoder().decode(b);

const FOOTNOTES =
  '<w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>' +
  '<w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>' +
  '<w:footnote w:id="2"><w:p><w:r><w:footnoteRef/></w:r><w:r><w:t> second note</w:t></w:r></w:p></w:footnote>' +
  '<w:footnote w:id="1"><w:p><w:r><w:footnoteRef/></w:r><w:r><w:t> first note</w:t></w:r></w:p></w:footnote>';

const BODY =
  '<w:p><w:r><w:t>alpha</w:t></w:r>' +
  '<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteReference w:id="1"/></w:r>' +
  '<w:r><w:t> beta</w:t></w:r>' +
  '<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteReference w:id="2"/></w:r>' +
  '</w:p>';

describe('footnotes / endnotes (§17.11)', () => {
  it('parses references and the notes part (separators skipped)', () => {
    const { doc } = readDocx(buildDocxFromBody(BODY, { footnotesXml: FOOTNOTES }));
    const para = doc.body[0]!;
    if (para.kind !== 'paragraph') throw new Error('expected paragraph');
    const refs = para.paragraph.runs.filter((r) => r.footnoteRef !== undefined);
    expect(refs.map((r) => r.footnoteRef)).toEqual(['1', '2']);
    expect(doc.footnotes?.size).toBe(2); // separator stubs excluded
    const note1 = doc.footnotes?.get('1')?.[0];
    expect(note1?.kind === 'paragraph' && note1.paragraph.runs.some((r) => r.noteNumber)).toBe(
      true,
    );
  });

  it('HTML: superscript anchors, ordered notes section, backlinks', async () => {
    const html = decode(
      await Ream.parse(buildDocxFromBody(BODY, { footnotesXml: FOOTNOTES })).convert('html'),
    );
    expect(html).toContain('<sup><a href="#fn-1" id="fnref-1">1</a></sup>');
    expect(html).toContain('<sup><a href="#fn-2" id="fnref-2">2</a></sup>');
    // Numbering follows reference order, not part order: id=1 → note 1.
    const fn1 = html.indexOf('<li id="fn-1">');
    const fn2 = html.indexOf('<li id="fn-2">');
    expect(fn1).toBeGreaterThan(-1);
    expect(fn2).toBeGreaterThan(fn1);
    expect(html.slice(fn1, fn2)).toContain('first note');
    expect(html).toContain('href="#fnref-1"'); // backlink
  });

  it('HTML: endnotes render in their own section', async () => {
    const endnotes =
      '<w:endnote w:id="5"><w:p><w:r><w:endnoteRef/></w:r><w:r><w:t> the endnote</w:t></w:r></w:p></w:endnote>';
    const body = '<w:p><w:r><w:t>text</w:t></w:r><w:r><w:endnoteReference w:id="5"/></w:r></w:p>';
    const html = decode(
      await Ream.parse(buildDocxFromBody(body, { endnotesXml: endnotes })).convert('html'),
    );
    expect(html).toContain('<sup><a href="#en-1" id="enref-1">1</a></sup>');
    expect(html).toContain('<li id="en-1">');
    expect(html).toContain('the endnote');
  });

  it('layout: notes land at the bottom of the referencing page with a separator', () => {
    const body =
      BODY + '<w:p><w:pPr><w:pageBreakBefore/></w:pPr><w:r><w:t>page two</w:t></w:r></w:p>';
    const laid = layoutOf(buildDocxFromBody(body, { footnotesXml: FOOTNOTES }));
    expect(laid.pages.length).toBe(2);
    const p1 = pageText(laid.pages[0]!.commands);
    expect(p1).toContain('first note');
    expect(p1).toContain('second note');
    // Reference numbers render in the body text (1 then 2, reading order).
    expect(p1).toContain('alpha1');
    expect(p1).toContain('beta2');
    // The separator rule: a short 0.75pt fill.
    const sep = laid.pages[0]!.commands.find(
      (c) => c.type === 'fill' && Math.abs((c as { width: number }).width - 144) < 0.01,
    );
    expect(sep).toBeDefined();
    // Page 2 carries neither the notes nor the separator.
    expect(pageText(laid.pages[1]!.commands)).not.toContain('first note');
  });

  it('layout: the notes after the body are led by the same rule', () => {
    // §17.11.6 — endnotes.docx ends with one in both references, and we ran
    // the note straight on from the last paragraph.
    const endnotes =
      '<w:endnote w:id="5"><w:p><w:r><w:endnoteRef/></w:r><w:r><w:t> the endnote</w:t></w:r></w:p></w:endnote>';
    const body = '<w:p><w:r><w:t>text</w:t></w:r><w:r><w:endnoteReference w:id="5"/></w:r></w:p>';
    const laid = layoutOf(buildDocxFromBody(body, { endnotesXml: endnotes }));
    const page = laid.pages[0]!;
    expect(pageText(page.commands)).toContain('the endnote');
    // A short rule, drawn ABOVE the note it leads.
    const rule = page.commands.find(
      (c) =>
        c.type === 'shape' ||
        (c.type === 'fill' && Math.abs((c as { width: number }).width - 144) < 0.01),
    );
    expect(rule).toBeDefined();
  });

  it('layout: a reference near the page bottom moves to the next page WITH its note', () => {
    const filler = Array.from(
      { length: 12 },
      (_, i) => `<w:p><w:r><w:t>filler line ${i}</w:t></w:r></w:p>`,
    ).join('');
    const refPara =
      '<w:p><w:r><w:t>ref here</w:t></w:r><w:r><w:footnoteReference w:id="1"/></w:r></w:p>';
    const notes =
      '<w:footnote w:id="1"><w:p><w:r><w:footnoteRef/></w:r><w:r><w:t> tall note line one</w:t></w:r></w:p>' +
      '<w:p><w:r><w:t>tall note line two</w:t></w:r></w:p></w:footnote>';
    const laid = layoutOf(buildDocxFromBody(filler + refPara, { footnotesXml: notes }), {
      pageHeight: 260,
      marginTop: 36,
      marginBottom: 36,
    });
    expect(laid.pages.length).toBeGreaterThan(1);
    // The page holding the reference also holds the note text.
    const refPage = laid.pages.findIndex((p) => pageText(p.commands).includes('ref here'));
    expect(refPage).toBeGreaterThanOrEqual(0);
    const text = pageText(laid.pages[refPage]!.commands);
    expect(text).toContain('tall note line one');
    expect(text).toContain('tall note line two');
  });

  it('layout: endnotes flow after the body', () => {
    const endnotes =
      '<w:endnote w:id="3"><w:p><w:r><w:endnoteRef/></w:r><w:r><w:t> closing remark</w:t></w:r></w:p></w:endnote>';
    const body =
      '<w:p><w:r><w:t>main text</w:t></w:r><w:r><w:endnoteReference w:id="3"/></w:r></w:p>';
    const laid = layoutOf(buildDocxFromBody(body, { endnotesXml: endnotes }));
    const text = pageText(laid.pages[laid.pages.length - 1]!.commands);
    expect(text).toContain('main text');
    expect(text).toContain('closing remark');
    expect(text.indexOf('closing remark')).toBeGreaterThan(text.indexOf('main text'));
  });

  it("counts the footnotes' lists as one, in the order the body refers to them, the endnotes' apart", () => {
    // Word for Mac's list strings for this document: the body 1, 2, A, 3; the
    // footnotes, which the body refers to as 1, 3 and 2, 1 2 | 3 | A 4; the
    // endnotes 1 | 2 3.
    const numPr = (num: number): string =>
      `<w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="${num}"/></w:numPr></w:pPr>`;
    const item = (num: number, text: string, after = ''): string =>
      `<w:p>${numPr(num)}<w:r><w:t>${text}</w:t></w:r>${after}</w:p>`;
    const ref = (kind: 'footnote' | 'endnote', id: number): string =>
      `<w:r><w:${kind}Reference w:id="${id}"/></w:r>`;
    const note = (kind: 'footnote' | 'endnote', id: number, items: string): string =>
      `<w:${kind} w:id="${id}">${items}</w:${kind}>`;
    const level = (id: number, format: string): string =>
      `<w:abstractNum w:abstractNumId="${id}"><w:lvl w:ilvl="0"><w:start w:val="1"/>` +
      `<w:numFmt w:val="${format}"/><w:lvlText w:val="%1."/></w:lvl></w:abstractNum>`;
    const docx = buildDocxFromBody(
      item(1, 'body-a', ref('footnote', 1)) +
        item(1, 'body-b', ref('footnote', 3)) +
        item(2, 'body-c', ref('endnote', 1)) +
        item(1, 'body-d', ref('endnote', 2) + ref('footnote', 2)),
      {
        numberingXml:
          level(0, 'decimal') +
          level(1, 'upperLetter') +
          '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>' +
          '<w:num w:numId="2"><w:abstractNumId w:val="1"/></w:num>',
        footnotesXml:
          note('footnote', 1, item(1, 'fn1-a') + item(1, 'fn1-b')) +
          note('footnote', 2, item(2, 'fn2-a') + item(1, 'fn2-b')) +
          note('footnote', 3, item(1, 'fn3-a')),
        endnotesXml:
          note('endnote', 1, item(1, 'en1-a')) +
          note('endnote', 2, item(1, 'en2-a') + item(1, 'en2-b')),
      },
    );
    const { doc } = readDocx(docx);
    const numbers = (els: ReadonlyArray<BodyElement> | undefined): Array<string> =>
      (els ?? []).flatMap((el) =>
        el.kind === 'paragraph'
          ? [
              el.paragraph.runs
                .filter((r) => r.listMarker)
                .map((r) => r.text.trim())
                .join(''),
            ]
          : [],
      );
    expect(numbers(doc.body)).toEqual(['1.', '2.', 'A.', '3.']);
    const notes = (map: ReadonlyMap<string, ReadonlyArray<BodyElement>> | undefined) =>
      Object.fromEntries([...(map ?? [])].map(([id, els]) => [id, numbers(els)]));
    expect(notes(doc.footnotes)).toEqual({ '1': ['1.', '2.'], '2': ['A.', '4.'], '3': ['3.'] });
    expect(notes(doc.endnotes)).toEqual({ '1': ['1.'], '2': ['2.', '3.'] });
  });

  // Word for Mac on fn2.docx (no footnotePr or endnotePr anywhere): footnotes
  // 1, 2 and endnotes i, ii; on fn3.docx, which asks for lowerLetter footnotes
  // and decimal endnotes in its settings and its section: a, b and 1, 2.
  const notesDocx = (settingsXml?: string, sectPr = ''): Uint8Array => {
    const note = (kind: 'footnote' | 'endnote', id: number, text: string): string =>
      `<w:${kind} w:id="${id}"><w:p><w:r><w:${kind}Ref/></w:r><w:r><w:t xml:space="preserve"> ${text}</w:t></w:r></w:p></w:${kind}>`;
    const ref = (kind: 'footnote' | 'endnote', id: number): string =>
      `<w:r><w:${kind}Reference w:id="${id}"/></w:r>`;
    return buildDocxFromBody(
      `<w:p><w:r><w:t>Alpha</w:t></w:r>${ref('footnote', 1)}<w:r><w:t>Beta</w:t></w:r>${ref('endnote', 1)}` +
        `<w:r><w:t>Gamma</w:t></w:r>${ref('footnote', 2)}<w:r><w:t>Delta</w:t></w:r>${ref('endnote', 2)}</w:p>` +
        sectPr,
      {
        footnotesXml: note('footnote', 1, 'foot one') + note('footnote', 2, 'foot two'),
        endnotesXml: note('endnote', 1, 'end one') + note('endnote', 2, 'end two'),
        ...(settingsXml !== undefined ? { settingsXml } : {}),
      },
    );
  };
  const allText = (laid: ReturnType<typeof layoutOf>): string =>
    laid.pages.map((p) => pageText(p.commands)).join('');

  it('layout: endnotes print in lower-case Roman numerals unless the document says otherwise, as Word prints them', () => {
    const text = allText(layoutOf(notesDocx()));
    expect(text).toContain('Alpha1Betai');
    expect(text).toContain('Gamma2Deltaii');
    expect(text).toContain('i end one');
    expect(text).toContain('ii end two');
    expect(text).toContain('1 foot one');
  });

  it("layout: the notes print in the numerals the settings and the section name, the section's first", () => {
    const formats =
      '<w:footnotePr><w:numFmt w:val="lowerLetter"/></w:footnotePr>' +
      '<w:endnotePr><w:numFmt w:val="decimal"/></w:endnotePr>';
    const bySettings = allText(layoutOf(notesDocx(formats)));
    expect(bySettings).toContain('AlphaaBeta1');
    expect(bySettings).toContain('GammabDelta2');
    const bySection = notesDocx(
      '<w:footnotePr><w:numFmt w:val="upperRoman"/></w:footnotePr>',
      `<w:sectPr>${formats}</w:sectPr>`,
    );
    expect(allText(layoutOf(bySection))).toContain('AlphaaBeta1');
    const { doc } = readDocx(bySection);
    expect([doc.footnoteFormat, doc.endnoteFormat]).toEqual(['lowerLetter', 'decimal']);
    // …and they go out again in the section and the settings.
    const again = readDocx(writeDocx(doc).bytes).doc;
    expect([again.footnoteFormat, again.endnoteFormat]).toEqual(['lowerLetter', 'decimal']);
    expect(again.sections[0]!.properties.footnoteFormat).toBe('lowerLetter');
  });

  it('layout: a note with a mark of its own prints the mark and takes no number, as Word numbers fn2.docx', () => {
    // Word for Mac: Alpha1 beta* gamma, Cell2, epsilon3; the notes 1, *, 2, 3.
    const sup = '<w:rPr><w:vertAlign w:val="superscript"/></w:rPr>';
    const t = (text: string): string => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
    const ref = (id: number): string => `<w:r>${sup}<w:footnoteReference w:id="${id}"/></w:r>`;
    const note = (id: number, first: string): string =>
      `<w:footnote w:id="${id}"><w:p>${first}</w:p></w:footnote>`;
    const mark = `<w:r>${sup}<w:footnoteRef/></w:r>`;
    const docx = buildDocxFromBody(
      `<w:p>${t('Alpha')}${ref(1)}${t(' beta')}<w:r>${sup}<w:footnoteReference w:customMarkFollows="1" w:id="2"/><w:t>*</w:t></w:r>${t(' gamma.')}</w:p>` +
        `<w:p>${t('Cell')}${ref(3)}${t(' and epsilon')}${ref(4)}</w:p>`,
      {
        footnotesXml:
          note(1, mark + t(' First note.')) +
          note(2, `<w:r>${sup}<w:t>*</w:t></w:r>${t(' Custom-marked note.')}`) +
          note(3, mark + t(' Third note.')) +
          note(4, mark + t(' Fourth note.')),
      },
    );
    const { doc } = readDocx(docx);
    const refRun = (doc.body[0] as Extract<BodyElement, { kind: 'paragraph' }>).paragraph.runs.find(
      (r) => r.footnoteRef === '2',
    );
    expect(refRun).toMatchObject({ text: '*', customMark: true });
    const text = allText(layoutOf(docx));
    expect(text).toContain('Alpha1 beta* gamma.');
    expect(text).toContain('Cell2 and epsilon3');
    expect(text).toContain('1 First note.');
    expect(text).toContain('* Custom-marked note.');
    expect(text).toContain('2 Third note.');
    expect(text).toContain('3 Fourth note.');
    // …and the mark goes out after its reference, in the same run.
    const again = readDocx(writeDocx(doc).bytes).doc;
    const back = (again.body[0] as Extract<BodyElement, { kind: 'paragraph' }>).paragraph.runs.find(
      (r) => r.footnoteRef === '2',
    );
    expect(back).toMatchObject({ text: '*', customMark: true });
  });

  it("layout: a .doc's notes print as Word prints Word's own .doc of fn2.docx", () => {
    // Word for Mac: Alpha1 beta* gamma, Cell2, Deltai epsilon3 zetaii; the
    // footnotes 1, *, 2, 3 and the endnotes i, ii.
    const doc = new Uint8Array(readFileSync('tests/fixtures/doc/F19-word-notes.doc'));
    const text = allText(layoutOf(doc));
    expect(text).toContain('Alpha1 beta* gamma.');
    expect(text).toContain('Cell2');
    expect(text).toContain('Deltai epsilon3 zetaii.');
    expect(text).toContain('i First endnote.');
    expect(text).toContain('ii Second endnote:');
    expect(text).toContain('1 First note.');
    expect(text).toContain('* Custom-marked note.');
    expect(text).toContain('2 Note from a cell.');
    expect(text).toContain('3 A note with a list:');
  });
});
