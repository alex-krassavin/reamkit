// E-DOCX WT2 — footnote/endnote write-back. A docx footnote survives the
// round-trip docx → FlowDoc → docx: the body keeps its w:footnoteReference and a
// re-emitted word/footnotes.xml carries the note content.

import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import type { BodyElement, NoteSeparatorKind, Paragraph } from '@/core/document-model';
import { Ream } from '@/core/converter/ream';
import { OpcPackage } from '@/core/opc';

const BODY =
  '<w:p><w:r><w:t>Body text</w:t></w:r>' +
  '<w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr><w:footnoteReference w:id="1"/></w:r>' +
  '<w:r><w:t xml:space="preserve"> continues.</w:t></w:r></w:p>';

const FOOTNOTES =
  '<w:footnote w:id="1"><w:p><w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr>' +
  '<w:footnoteRef/></w:r><w:r><w:t>The footnote body.</w:t></w:r></w:p></w:footnote>';

const noteText = (blocks: ReadonlyArray<BodyElement> | undefined): string =>
  (blocks ?? [])
    .flatMap((b) => (b.kind === 'paragraph' ? b.paragraph.runs.map((r) => r.text) : []))
    .join('')
    .replace(/\s+/g, ' ')
    .trim();

const hasFootnoteRef = (body: ReadonlyArray<BodyElement>, id: string): boolean =>
  body.some((el) => el.kind === 'paragraph' && el.paragraph.runs.some((r) => r.footnoteRef === id));

describe('docx footnote write-back (WT2)', () => {
  it('round-trips a footnote through docx → FlowDoc → docx', async () => {
    const docx = buildDocxFromBody(BODY, { footnotesXml: FOOTNOTES });
    // Sanity: the reader picked the footnote up.
    expect(Ream.parse(docx).flow.footnotes?.size).toBe(1);

    const written = await Ream.parse(docx).convert('docx');
    const flow = Ream.parse(written).flow;

    expect(flow.footnotes?.size).toBe(1);
    expect(noteText(flow.footnotes?.get('1'))).toContain('The footnote body.');
    expect(hasFootnoteRef(flow.body, '1')).toBe(true);
  });
});

// LibreOffice sets a note's number by the note's paragraph style and raises it
// by the character style of its mark, whatever the number's own run states.
describe('the styles of a written note', () => {
  const STYLES =
    '<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/></w:rPr></w:rPrDefault></w:docDefaults>' +
    '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:rPr><w:sz w:val="24"/></w:rPr></w:style>' +
    '<w:style w:type="paragraph" w:styleId="NoteBase"><w:name w:val="Note Base"/><w:basedOn w:val="Normal"/><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/></w:rPr></w:style>' +
    '<w:style w:type="paragraph" w:styleId="FootnoteText"><w:name w:val="footnote text"/><w:basedOn w:val="NoteBase"/><w:rPr><w:sz w:val="20"/></w:rPr></w:style>' +
    '<w:style w:type="character" w:styleId="FootnoteReference"><w:name w:val="footnote reference"/><w:rPr><w:vertAlign w:val="superscript"/></w:rPr></w:style>';
  const note = (mark: string): string =>
    '<w:footnote w:id="1"><w:p><w:pPr><w:pStyle w:val="FootnoteText"/></w:pPr>' +
    `<w:r>${mark}<w:footnoteRef/></w:r><w:r><w:t>The note.</w:t></w:r></w:p></w:footnote>`;
  const copyOf = async (mark: string): Promise<{ note: string; styles: string; runs: unknown }> => {
    const docx = buildDocxFromBody(BODY, { footnotesXml: note(mark), stylesXml: STYLES });
    const written = await Ream.parse(docx).convert('docx');
    const text = (name: string): string =>
      new TextDecoder().decode(OpcPackage.open(written).getPart(name));
    const runs = (bytes: Uint8Array): unknown =>
      Ream.parse(bytes)
        .flow.footnotes?.get('1')
        ?.flatMap((b) => (b.kind === 'paragraph' ? b.paragraph.runs : []))
        .map(({ properties: { fontFamily, fontSizePt, verticalAlign } }) => ({
          face: fontFamily?.ascii,
          fontSizePt,
          verticalAlign,
        }));
    expect(runs(written)).toEqual(runs(docx));
    const all = text('word/footnotes.xml');
    return {
      note: all.slice(all.indexOf('w:id="1"')),
      styles: text('word/styles.xml'),
      runs: runs(written),
    };
  };

  it('names the paragraph style, with its face and size, and the mark’s', async () => {
    const copy = await copyOf('<w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr>');
    expect(copy.note).toContain('<w:pStyle w:val="FootnoteText"/>');
    expect(copy.note).toMatch(/<w:r><w:rPr><w:rStyle w:val="FootnoteReference"\/>/);
    expect(copy.styles).toMatch(
      /w:styleId="FootnoteText"><w:name w:val="footnote text"\/><w:basedOn w:val="Normal"\/><w:rPr><w:rFonts [^>]*w:ascii="Arial"[^>]*\/><w:sz w:val="20"\/><\/w:rPr>/,
    );
    expect(copy.styles).toContain(
      'w:styleId="FootnoteReference"><w:name w:val="footnote reference"/><w:rPr><w:vertAlign w:val="superscript"/></w:rPr>',
    );
    expect(copy.runs).toEqual([
      { face: 'Arial', fontSizePt: 10, verticalAlign: 'superscript' },
      { face: 'Arial', fontSizePt: 10, verticalAlign: 'baseline' },
    ]);
  });

  it('names none for a mark that stands on the line', async () => {
    const copy = await copyOf('');
    expect(copy.note).not.toContain('w:rStyle');
    expect(copy.styles).not.toContain('FootnoteReference');
  });
});

// §17.11.11 — a note part opens with the separator and the continuation
// separator, which Word sets as paragraphs of their own when the settings name
// them. Written back as bare stubs and unnamed, a document's spaced, sized or
// worded separators came back as Word's single line (our probes in Word for
// Mac: the original and its round trip now draw the same page).
describe('docx note separators write-back (§17.11.11)', () => {
  const ENDNOTE_BODY =
    '<w:p><w:r><w:t>Body text</w:t></w:r><w:r><w:endnoteReference w:id="1"/></w:r></w:p>';
  const ENDNOTES =
    '<w:endnote w:id="1"><w:p><w:r><w:endnoteRef/></w:r><w:r><w:t>The endnote.</w:t></w:r></w:p></w:endnote>';
  const separators = (tag: 'footnote' | 'endnote'): string =>
    `<w:${tag} w:type="separator" w:id="-1"><w:p><w:pPr><w:spacing w:before="240" w:after="120"/></w:pPr>` +
    `<w:r><w:rPr><w:sz w:val="48"/></w:rPr><w:separator/></w:r></w:p></w:${tag}>` +
    `<w:${tag} w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p>` +
    `<w:p><w:r><w:t>Continued</w:t></w:r></w:p></w:${tag}>`;
  const named = (tag: 'footnote' | 'endnote'): string =>
    `<w:${tag}Pr><w:${tag} w:id="-1"/><w:${tag} w:id="0"/></w:${tag}Pr>`;

  const separatorOf = (
    seps: ReadonlyMap<NoteSeparatorKind, ReadonlyArray<BodyElement>> | undefined,
    kind: NoteSeparatorKind,
  ): ReadonlyArray<Paragraph> =>
    (seps?.get(kind) ?? []).flatMap((el) => (el.kind === 'paragraph' ? [el.paragraph] : []));

  const roundTrip = async (docx: Uint8Array): Promise<Uint8Array> =>
    Ream.parse(docx).convert('docx');

  it.each([
    ['footnote', BODY, { footnotesXml: separators('footnote') + FOOTNOTES }],
    ['endnote', ENDNOTE_BODY, { endnotesXml: separators('endnote') + ENDNOTES }],
  ] as const)(
    "keeps the %s separators' paragraphs and names them in the settings",
    async (tag, body, parts) => {
      const docx = buildDocxFromBody(body, { ...parts, settingsXml: named(tag) });
      const written = await roundTrip(docx);
      const flow = Ream.parse(written).flow;
      const seps = tag === 'footnote' ? flow.footnoteSeparators : flow.endnoteSeparators;

      const [separator] = separatorOf(seps, 'separator');
      expect(separator?.properties.spacingBefore).toBe(12);
      expect(separator?.properties.spacingAfter).toBe(6);
      const mark = separator?.runs.find((r) => r.noteSeparator === 'separator');
      expect(mark?.properties.fontSizePt).toBe(24);

      const continuation = separatorOf(seps, 'continuationSeparator');
      expect(continuation).toHaveLength(2);
      expect(continuation[0]?.runs.some((r) => r.noteSeparator === 'continuationSeparator')).toBe(
        true,
      );
      expect(continuation[1]?.runs.map((r) => r.text).join('')).toBe('Continued');

      const settings = new TextDecoder().decode(
        OpcPackage.open(written).getPart('word/settings.xml'),
      );
      expect(settings).toContain(named(tag));
      // …and the notes themselves are still the document's.
      const notes = tag === 'footnote' ? flow.footnotes : flow.endnotes;
      expect(notes?.size).toBe(1);
    },
  );

  it('keeps the columns a section sets its footnotes in ([MS-DOCX] w15:footnoteColumns)', async () => {
    const sectPr =
      '<w:sectPr><w:cols w:num="2" w:space="720"/><w15:footnoteColumns w:val="1"/></w:sectPr>';
    const docx = buildDocxFromBody(BODY + sectPr, { footnotesXml: FOOTNOTES });
    const written = await roundTrip(docx);
    const [section] = Ream.parse(written).flow.sections;
    expect(section?.properties.footnoteColumns).toBe(1);
    const document = new TextDecoder().decode(
      OpcPackage.open(written).getPart('word/document.xml'),
    );
    expect(document).toMatch(/<w:document [^>]*xmlns:w15="[^"]+"[^>]*mc:Ignorable="w15"/);
  });

  it("writes Word's own separator back where the document named none: its part's spacing is not used", async () => {
    const docx = buildDocxFromBody(BODY, { footnotesXml: separators('footnote') + FOOTNOTES });
    const flow = Ream.parse(await roundTrip(docx)).flow;
    const [separator] = separatorOf(flow.footnoteSeparators, 'separator');
    expect(separator?.properties.spacingBefore).toBe(0);
    expect(separator?.properties.spacingAfter).toBe(0);
    expect(separatorOf(flow.footnoteSeparators, 'continuationSeparator')).toHaveLength(1);
  });
});
