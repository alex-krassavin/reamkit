import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';
import { dirname, resolve } from 'node:path';

import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import { countShown, showPattern } from './fixtures/pdf-show';
import { readDocx } from '@/word/docx-reader';
import { writeDocx } from '@/word/docx-writer';
import { eighthPtToPt, emuToPt, halfPtToPt, twipsToPt } from '@/core/ir';

import { convertDocxToPdfSync } from '@/core/converter';
import { parseTtf } from '@/core/font';
import { OpcPackage } from '@/core/opc';
import { parseSection, parseSections } from '@/word';

const here = dirname(fileURLToPath(import.meta.url));
const FONTS = {
  regular: new Uint8Array(readFileSync(resolve(here, 'fixtures/fonts/Roboto-Regular.ttf'))),
  bold: new Uint8Array(readFileSync(resolve(here, 'fixtures/fonts/Roboto-Bold.ttf'))),
};

const latin1 = new TextDecoder('latin1');
const asLatin1 = (b: Uint8Array): string => latin1.decode(b);

function sectionOf(bodyInner: string) {
  const docx = buildDocxFromBody(bodyInner);
  const pkg = OpcPackage.open(docx);
  return parseSection(pkg.getMainDocument().data);
}

describe('parseSections (multi-section)', () => {
  it('returns one section spanning entire body when no sectPr', () => {
    const docx = buildDocxFromBody('<w:p><w:r><w:t>a</w:t></w:r></w:p>');
    const pkg = OpcPackage.open(docx);
    const sections = parseSections(pkg.getMainDocument().data);
    expect(sections).toHaveLength(1);
    expect(sections[0]!.endIndex).toBe(1);
  });

  it('collects mid-document sectPr inside pPr and final body-level sectPr', () => {
    const body = `
      <w:p><w:r><w:t>p1</w:t></w:r></w:p>
      <w:p>
        <w:pPr>
          <w:sectPr>
            <w:pgSz w:w="12240" w:h="15840" w:orient="portrait"/>
          </w:sectPr>
        </w:pPr>
        <w:r><w:t>p2 (ends section 1)</w:t></w:r>
      </w:p>
      <w:p><w:r><w:t>p3</w:t></w:r></w:p>
      <w:p><w:r><w:t>p4</w:t></w:r></w:p>
      <w:sectPr>
        <w:pgSz w:w="11906" w:h="16838" w:orient="landscape"/>
      </w:sectPr>`;
    const docx = buildDocxFromBody(body);
    const pkg = OpcPackage.open(docx);
    const sections = parseSections(pkg.getMainDocument().data);

    expect(sections).toHaveLength(2);
    // First section ends after paragraph 2 (1-indexed body[0..2)).
    expect(sections[0]!.endIndex).toBe(2);
    expect(sections[0]!.properties.pageSize?.width).toBe(twipsToPt(12240));
    // Second section covers remaining paragraphs.
    expect(sections[1]!.endIndex).toBe(4);
    expect(sections[1]!.properties.pageSize?.orientation).toBe('landscape');
  });
});

describe('parseSection', () => {
  it('returns empty section when no sectPr present', () => {
    const s = sectionOf('<w:p><w:r><w:t>Hi</w:t></w:r></w:p>');
    // §17.6.13 — no `w:sectPr` at all still means a page, and it is the one
    // Word makes a document on: US Letter, 12240×15840 twips.
    expect(s.pageSize).toEqual({ width: 612, height: 792 });
    expect(s.margins).toBeUndefined();
    expect(s.headers).toEqual([]);
    expect(s.footers).toEqual([]);
  });

  it('parses pgSz and pgMar', () => {
    const s = sectionOf(`
      <w:p><w:r><w:t>Hi</w:t></w:r></w:p>
      <w:sectPr>
        <w:pgSz w:w="11906" w:h="16838" w:orient="portrait"/>
        <w:pgMar w:top="1440" w:right="1800" w:bottom="1440" w:left="1800" w:header="720" w:footer="720"/>
      </w:sectPr>`);
    expect(s.pageSize).toEqual({
      width: twipsToPt(11906),
      height: twipsToPt(16838),
      orientation: 'portrait',
    });
    expect(s.margins).toEqual({
      top: twipsToPt(1440),
      right: twipsToPt(1800),
      bottom: twipsToPt(1440),
      left: twipsToPt(1800),
      header: twipsToPt(720),
      footer: twipsToPt(720),
    });
  });

  it('parses titlePg toggle from sectPr', () => {
    const noTitle = sectionOf(`
      <w:p><w:r><w:t>x</w:t></w:r></w:p>
      <w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr>`);
    expect(noTitle.titlePg).toBeUndefined();

    const withTitle = sectionOf(`
      <w:p><w:r><w:t>x</w:t></w:r></w:p>
      <w:sectPr>
        <w:pgSz w:w="11906" w:h="16838"/>
        <w:titlePg/>
      </w:sectPr>`);
    expect(withTitle.titlePg).toBe(true);
  });

  it('parses header and footer references with types', () => {
    const s = sectionOf(`
      <w:p><w:r><w:t>x</w:t></w:r></w:p>
      <w:sectPr>
        <w:headerReference r:id="rId10" w:type="default"/>
        <w:headerReference r:id="rId12" w:type="first"/>
        <w:footerReference r:id="rId11" w:type="default"/>
      </w:sectPr>`);
    expect(s.headers).toHaveLength(2);
    expect(s.headers[0]).toEqual({ type: 'default', relationshipId: 'rId10' });
    expect(s.headers[1]).toEqual({ type: 'first', relationshipId: 'rId12' });
    expect(s.footers).toEqual([{ type: 'default', relationshipId: 'rId11' }]);
  });
});

describe('a section that opens on an odd or even sheet (§17.6.22)', () => {
  const sect = (type: string): string =>
    `<w:sectPr><w:type w:val="${type}"/><w:pgSz w:w="11906" w:h="16838"/>` +
    '<w:pgMar w:top="720" w:right="720" w:bottom="720" w:left="720"/></w:sectPr>';

  /** Three sections, the middle one starting the way `type` says. */
  const threeSections = (type: string): Uint8Array =>
    buildDocxFromBody(
      `<w:p><w:pPr>${sect('nextPage')}</w:pPr><w:r><w:t>ONE</w:t></w:r></w:p>` +
        `<w:p><w:pPr>${sect(type)}</w:pPr><w:r><w:t>TWO</w:t></w:r></w:p>` +
        '<w:p><w:r><w:t>THREE</w:t></w:r></w:p>' +
        sect('nextPage'),
    );

  it('reads the type the section states, rather than flattening it', () => {
    const sections = parseSections(
      OpcPackage.open(threeSections('oddPage')).getMainDocument().data,
    );
    expect(sections.map((s) => s.properties.sectionStart)).toEqual([
      'nextPage',
      'oddPage',
      'nextPage',
    ]);
  });

  it('prints the blank sheet between where the count falls wrong', () => {
    // The first section ends on page 1, so a section that must open on an ODD
    // page opens on page 3 — page 2 is printed blank. Read as a plain
    // `nextPage`, the chapter opened on the left-hand sheet.
    const pdf = asLatin1(convertDocxToPdfSync(threeSections('oddPage'), { fonts: FONTS }));
    expect((pdf.match(/\/Type\s*\/Page[^s]/gu) ?? []).length).toBe(4);
    // …and an EVEN start needs none here, since page 2 already is one.
    const even = asLatin1(convertDocxToPdfSync(threeSections('evenPage'), { fonts: FONTS }));
    expect((even.match(/\/Type\s*\/Page[^s]/gu) ?? []).length).toBe(3);
  });

  it('writes the type back out, so a round trip keeps it', () => {
    for (const type of ['oddPage', 'nextColumn', 'continuous']) {
      const flow = readDocx(threeSections(type)).doc;
      expect(flow.sections[1]?.properties.sectionStart).toBe(type);
      const again = readDocx(writeDocx(flow).bytes).doc;
      expect(again.sections[1]?.properties.sectionStart).toBe(type);
    }
  });
});

describe('a section whose lines run down the sheet (§17.6.20)', () => {
  const turned = (direction: string): string =>
    '<w:p><w:r><w:t>DOWN</w:t></w:r></w:p>' +
    '<w:sectPr><w:pgSz w:w="15840" w:h="12240" w:orient="landscape"/>' +
    `<w:textDirection w:val="${direction}"/></w:sectPr>`;

  it('reads the direction the section states, and says nothing for the default', () => {
    expect(sectionOf(turned('tbRl')).textDirection).toBe('tbRl');
    expect(sectionOf(turned('btLr')).textDirection).toBe('btLr');
    expect(sectionOf(turned('lrTb')).textDirection).toBeUndefined();
  });

  it('writes the direction back out, so a round trip keeps it', () => {
    // Dropped on the way out, a page a viewer shows turned came back from
    // the .docx with its words flat across the sheet.
    const written = writeDocx(readDocx(buildDocxFromBody(turned('tbRl'))).doc).bytes;
    const xml = new TextDecoder().decode(OpcPackage.open(written).getMainDocument().data);
    expect(xml).toMatch(/<w:sectPr>.*<w:textDirection w:val="tbRl"\/>.*<\/w:sectPr>/su);
    expect(readDocx(written).doc.sections.at(-1)?.properties.textDirection).toBe('tbRl');
  });
});

describe('a section that names no band of its own (§17.10.1)', () => {
  it('takes the header, the footer and the titlePg of the one before it', () => {
    // endingSectionProps.docx puts its references on the FIRST section and
    // ends with a continuous one that states none: read alone, that section
    // left the page with no header and no footer at all.
    const body =
      '<w:p><w:pPr><w:sectPr>' +
      '<w:headerReference w:type="default" r:id="rId10"/>' +
      '<w:footerReference w:type="first" r:id="rId13"/>' +
      '<w:titlePg/></w:sectPr></w:pPr><w:r><w:t>one</w:t></w:r></w:p>' +
      '<w:p><w:r><w:t>two</w:t></w:r></w:p>' +
      '<w:sectPr><w:type w:val="continuous"/></w:sectPr>';
    const { doc } = readDocx(
      buildDocxFromBody(body, {
        headerXml: '<w:p><w:r><w:t>GENERAL HEADER</w:t></w:r></w:p>',
        firstFooterXml: '<w:p><w:r><w:t>FIRST FOOTER</w:t></w:r></w:p>',
      }),
    );
    const last = doc.sections[doc.sections.length - 1]!;
    expect(last.properties.headers.map((h) => h.relationshipId)).toEqual(['rId10']);
    expect(last.properties.footers.map((f) => f.relationshipId)).toEqual(['rId13']);
    expect(last.properties.titlePg).toBe(true);
  });

  // §17.10.5 — Word inherits each type of band on its own: a section that
  // names one band draws the previous section's bands of every other type
  // (Word for Mac draws the first section's first-page header and footer on
  // the first page of a section naming only its default header).
  it('takes each type of band it does not name, and is written naming only its own', () => {
    const body =
      '<w:p><w:pPr><w:sectPr>' +
      '<w:headerReference w:type="default" r:id="rId10"/>' +
      '<w:headerReference w:type="first" r:id="rId12"/>' +
      '<w:footerReference w:type="first" r:id="rId13"/>' +
      '<w:titlePg/></w:sectPr></w:pPr><w:r><w:t>one</w:t></w:r></w:p>' +
      '<w:p><w:r><w:t>two</w:t></w:r></w:p>' +
      '<w:sectPr><w:headerReference w:type="even" r:id="rId14"/><w:titlePg/></w:sectPr>';
    const { doc } = readDocx(
      buildDocxFromBody(body, {
        headerXml: '<w:p><w:r><w:t>HEADER</w:t></w:r></w:p>',
        firstHeaderXml: '<w:p><w:r><w:t>FIRST HEADER</w:t></w:r></w:p>',
        firstFooterXml: '<w:p><w:r><w:t>FIRST FOOTER</w:t></w:r></w:p>',
        evenHeaderXml: '<w:p><w:r><w:t>EVEN HEADER</w:t></w:r></w:p>',
      }),
    );
    const bands = (i: number): Array<string> => {
      const p = doc.sections[i]!.properties;
      return [
        ...p.headers.map((h) => `header ${h.type} ${h.relationshipId}`),
        ...p.footers.map((f) => `footer ${f.type} ${f.relationshipId}`),
      ].sort();
    };
    expect(bands(1)).toEqual([
      'footer first rId13',
      'header default rId10',
      'header even rId14',
      'header first rId12',
    ]);
    // Written, the second section names its own band only: named again, a band
    // the first section has is another band to Word, which counts its list
    // items on from the first's.
    const xml = new TextDecoder().decode(
      OpcPackage.open(writeDocx(doc).bytes).getPart('word/document.xml'),
    );
    const sectPrs = [...xml.matchAll(/<w:sectPr\b[\s\S]*?<\/w:sectPr>/g)].map((m) => m[0]);
    const refs = sectPrs.map((s) =>
      [...s.matchAll(/<w:(header|footer)Reference w:type="(\w+)"/g)].map((m) => `${m[1]} ${m[2]}`),
    );
    expect(refs).toEqual([['header default', 'header first', 'footer first'], ['header even']]);
    const again = readDocx(writeDocx(doc).bytes).doc;
    expect(again.sections[1]!.properties.headers).toHaveLength(3);
    expect(again.sections[1]!.properties.footers).toHaveLength(1);
  });
});

describe('Headers and footers in rendered PDF', () => {
  it('renders header text on the page when document references a header part', () => {
    const headerXml = '<w:p><w:r><w:t>HEADER-MARK</w:t></w:r></w:p>';
    const footerXml = '<w:p><w:r><w:t>FOOTER-MARK</w:t></w:r></w:p>';
    const body = `
      <w:p><w:r><w:t>Body paragraph</w:t></w:r></w:p>
      <w:sectPr>
        <w:headerReference r:id="rId10" w:type="default"/>
        <w:footerReference r:id="rId11" w:type="default"/>
        <w:pgSz w:w="11906" w:h="16838"/>
        <w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720"/>
      </w:sectPr>`;
    const docx = buildDocxFromBody(body, { headerXml, footerXml });
    const pdf = convertDocxToPdfSync(docx, { fonts: FONTS });
    const text = asLatin1(pdf);

    const parsed = parseTtf(FONTS.regular);

    expect(text).toMatch(showPattern(parsed, 'HEADER-MARK'));
    expect(text).toMatch(showPattern(parsed, 'FOOTER-MARK'));
    expect(text).toMatch(showPattern(parsed, 'Body'));
  });

  it('uses first-page header on page 1 when titlePg is set', () => {
    // Two long paragraphs → exactly 2 pages. FIRST-MARK must render once (on
    // page 1), DEFAULT-MARK must render once (on page 2).
    const longText = 'X '.repeat(2000);
    const body = `
      <w:p><w:r><w:t xml:space="preserve">${longText}</w:t></w:r></w:p>
      <w:p><w:r><w:t xml:space="preserve">${longText}</w:t></w:r></w:p>
      <w:sectPr>
        <w:headerReference r:id="rId10" w:type="default"/>
        <w:headerReference r:id="rId12" w:type="first"/>
        <w:titlePg/>
        <w:pgSz w:w="11906" w:h="16838"/>
        <w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720"/>
      </w:sectPr>`;
    const docx = buildDocxFromBody(body, {
      headerXml: '<w:p><w:r><w:t>DEFAULT-MARK</w:t></w:r></w:p>',
      firstHeaderXml: '<w:p><w:r><w:t>FIRST-MARK</w:t></w:r></w:p>',
    });
    const pdf = convertDocxToPdfSync(docx, { fonts: FONTS });
    const text = asLatin1(pdf);

    const parsed = parseTtf(FONTS.regular);
    const countOf = (s: string) => countShown(parsed, text, s);

    // FIRST-MARK exactly once (page 1), DEFAULT-MARK exactly once (page 2).
    expect(countOf('FIRST-MARK')).toBe(1);
    expect(countOf('DEFAULT-MARK')).toBe(1);
  });

  it('starts a new page on a forced page break (w:br w:type="page")', () => {
    // Short doc whose only reason to span 2 pages is the explicit page break
    // in its own paragraph (the POI header/footer-suite pattern).
    const body = `
      <w:p><w:r><w:t>FIRSTPAGE</w:t></w:r></w:p>
      <w:p><w:r><w:br w:type="page"/></w:r></w:p>
      <w:p><w:r><w:t>SECONDPAGE</w:t></w:r></w:p>
      <w:sectPr>
        <w:headerReference r:id="rId10" w:type="default"/>
        <w:pgSz w:w="11906" w:h="16838"/>
        <w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720"/>
      </w:sectPr>`;
    const docx = buildDocxFromBody(body, {
      headerXml: '<w:p><w:r><w:t>HMARK</w:t></w:r></w:p>',
    });
    const text = asLatin1(convertDocxToPdfSync(docx, { fonts: FONTS }));
    const parsed = parseTtf(FONTS.regular);
    const countOf = (s: string) => countShown(parsed, text, s);

    // Header renders once per page → exactly 2 pages means the break worked.
    expect(countOf('HMARK')).toBe(2);
    expect(countOf('FIRSTPAGE')).toBe(1); // before the break (page 1)
    expect(countOf('SECONDPAGE')).toBe(1); // after the break (page 2, not lost)
  });

  it('renders the header/footer band when the body is empty', () => {
    // A header/footer-only document (empty body) must still emit one page that
    // carries the bands — otherwise the only text in the file is lost (POI
    // headerFooter.docx pattern).
    const body = `
      <w:p></w:p>
      <w:sectPr>
        <w:headerReference r:id="rId10" w:type="default"/>
        <w:pgSz w:w="11906" w:h="16838"/>
        <w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720"/>
      </w:sectPr>`;
    const docx = buildDocxFromBody(body, {
      headerXml: '<w:p><w:r><w:t>ONLYHEADER</w:t></w:r></w:p>',
    });
    const text = asLatin1(convertDocxToPdfSync(docx, { fonts: FONTS }));
    const parsed = parseTtf(FONTS.regular);
    expect(text).toMatch(showPattern(parsed, 'ONLYHEADER'));
  });

  it('applies per-section orientation (portrait section 1, landscape section 2)', () => {
    // Section 1 (portrait) ends at the paragraph carrying its sectPr; section 2
    // (landscape via w:orient) is the body-level sectPr. Each page must get its
    // own section's MediaBox. (Reduction of bug65649's multi-section case.)
    const body =
      `<w:p><w:r><w:t>SEC1</w:t></w:r></w:p>` +
      `<w:p><w:pPr><w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr></w:pPr></w:p>` +
      `<w:p><w:r><w:t>SEC2</w:t></w:r></w:p>` +
      `<w:sectPr><w:pgSz w:w="16838" w:h="11906" w:orient="landscape"/></w:sectPr>`;
    const text = asLatin1(convertDocxToPdfSync(buildDocxFromBody(body), { fonts: FONTS }));
    const boxes = [...text.matchAll(/\/MediaBox \[0 0 ([\d.]+) ([\d.]+)\]/g)].map(
      (m) => [Math.round(Number(m[1])), Math.round(Number(m[2]))] as const,
    );
    expect(boxes).toHaveLength(2);
    expect(boxes[0]![0]).toBeLessThan(boxes[0]![1]); // page 1 portrait (w < h)
    expect(boxes[1]![0]).toBeGreaterThan(boxes[1]![1]); // page 2 landscape (w > h)
  });

  it('uses even-page header on page 2 when evenAndOddHeaders is set', () => {
    // Two long paragraphs → ~2 pages. EVEN-MARK on page 2, ODD-MARK on page 1.
    const longText = 'X '.repeat(2000);
    const body = `
      <w:p><w:r><w:t xml:space="preserve">${longText}</w:t></w:r></w:p>
      <w:p><w:r><w:t xml:space="preserve">${longText}</w:t></w:r></w:p>
      <w:sectPr>
        <w:headerReference r:id="rId10" w:type="default"/>
        <w:headerReference r:id="rId14" w:type="even"/>
        <w:pgSz w:w="11906" w:h="16838"/>
        <w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720"/>
      </w:sectPr>`;
    const docx = buildDocxFromBody(body, {
      headerXml: '<w:p><w:r><w:t>ODD-MARK</w:t></w:r></w:p>',
      evenHeaderXml: '<w:p><w:r><w:t>EVEN-MARK</w:t></w:r></w:p>',
      settingsXml: '<w:evenAndOddHeaders/>',
    });
    const pdf = convertDocxToPdfSync(docx, { fonts: FONTS });
    const text = asLatin1(pdf);

    const parsed = parseTtf(FONTS.regular);
    const countOf = (s: string) => countShown(parsed, text, s);

    expect(countOf('ODD-MARK')).toBe(1);
    expect(countOf('EVEN-MARK')).toBe(1);
  });

  it('leaves the title page bare when titlePg names no first header', () => {
    // §17.10.6 — titlePg says the first page's header is DIFFERENT, and a
    // section that declares no `first` part means different by being empty.
    // Read as a fallback to the default it put a header on the title page that
    // neither Word nor LibreOffice draws: ImageCrop.docx is one page long and
    // is that page.
    const long = 'X '.repeat(2000);
    const body = `
      <w:p><w:r><w:t xml:space="preserve">${long}</w:t></w:r></w:p>
      <w:p><w:r><w:t xml:space="preserve">${long}</w:t></w:r></w:p>
      <w:sectPr>
        <w:headerReference r:id="rId10" w:type="default"/>
        <w:titlePg/>
        <w:pgSz w:w="11906" w:h="16838"/>
        <w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720"/>
      </w:sectPr>`;
    const docx = buildDocxFromBody(body, {
      headerXml: '<w:p><w:r><w:t>ONLY-MARK</w:t></w:r></w:p>',
    });
    const text = asLatin1(convertDocxToPdfSync(docx, { fonts: FONTS }));
    const parsed = parseTtf(FONTS.regular);
    // Two pages; the header prints on the second one only.
    expect(countShown(parsed, text, 'ONLY-MARK')).toBe(1);
  });

  it('keeps a continuous section on the page it starts in (§17.6.22)', () => {
    // A `continuous` break starts the next section where the last one stopped.
    // Ending the page instead gave every section its own: IndexFieldFlagF.docx
    // writes its index as five continuous sections and printed five pages of a
    // line each, where LibreOffice fits the lot on one.
    const body = `
      <w:p><w:pPr><w:sectPr><w:type w:val="continuous"/>
        <w:pgSz w:w="11906" w:h="16838"/>
        <w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/>
      </w:sectPr></w:pPr><w:r><w:t>SECONE</w:t></w:r></w:p>
      <w:p><w:r><w:t>SECTWO</w:t></w:r></w:p>
      <w:sectPr><w:type w:val="continuous"/>
        <w:pgSz w:w="11906" w:h="16838"/>
        <w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/>
      </w:sectPr>`;
    const text = asLatin1(convertDocxToPdfSync(buildDocxFromBody(body), { fonts: FONTS }));
    expect((text.match(/\/Type \/Page[^s]/gu) ?? []).length).toBe(1);
  });

  it('starts a new page for a section break that is not continuous', () => {
    const body = `
      <w:p><w:pPr><w:sectPr>
        <w:pgSz w:w="11906" w:h="16838"/>
        <w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/>
      </w:sectPr></w:pPr><w:r><w:t>SECONE</w:t></w:r></w:p>
      <w:p><w:r><w:t>SECTWO</w:t></w:r></w:p>
      <w:sectPr>
        <w:pgSz w:w="11906" w:h="16838"/>
        <w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/>
      </w:sectPr>`;
    const text = asLatin1(convertDocxToPdfSync(buildDocxFromBody(body), { fonts: FONTS }));
    expect((text.match(/\/Type \/Page[^s]/gu) ?? []).length).toBe(2);
  });

  it('breaks the page anyway when a continuous section changes the paper', () => {
    // A page has one size, so Word turns the break into a page break.
    const body = `
      <w:p><w:pPr><w:sectPr><w:type w:val="continuous"/>
        <w:pgSz w:w="11906" w:h="16838"/>
        <w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/>
      </w:sectPr></w:pPr><w:r><w:t>SECONE</w:t></w:r></w:p>
      <w:p><w:r><w:t>SECTWO</w:t></w:r></w:p>
      <w:sectPr><w:type w:val="continuous"/>
        <w:pgSz w:w="15840" w:h="12240"/>
        <w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/>
      </w:sectPr>`;
    const text = asLatin1(convertDocxToPdfSync(buildDocxFromBody(body), { fonts: FONTS }));
    expect((text.match(/\/Type \/Page[^s]/gu) ?? []).length).toBe(2);
  });

  it('draws the page border a section declares (§17.6.10)', () => {
    // a4andborders.docx frames every page and we drew nothing at all.
    const body = `
      <w:p><w:r><w:t>x</w:t></w:r></w:p>
      <w:sectPr>
        <w:pgSz w:w="11906" w:h="16838"/>
        <w:pgMar w:top="1417" w:right="1417" w:bottom="1417" w:left="1417"/>
        <w:pgBorders w:offsetFrom="page">
          <w:top w:val="single" w:sz="8" w:space="24" w:color="auto"/>
          <w:left w:val="single" w:sz="8" w:space="24" w:color="auto"/>
          <w:bottom w:val="single" w:sz="8" w:space="24" w:color="auto"/>
          <w:right w:val="single" w:sz="8" w:space="24" w:color="auto"/>
        </w:pgBorders>
      </w:sectPr>`;
    const text = asLatin1(convertDocxToPdfSync(buildDocxFromBody(body), { fonts: FONTS }));
    // Four strokes, each 1pt (8 eighths) cut to Word's whole dots, 0.96, hung
    // in from 24pt off the paper's edge: the left one's middle at 24.48, the
    // top one from the paper's edge 24pt in (our probes pgb g4).
    expect((text.match(/\n0\.96 w\n/gu) ?? []).length).toBeGreaterThan(0);
    expect(text).toMatch(/\n24\.48 [\d.]+ m\n/u);
    expect(text).toMatch(/\n24 817\.42 m\n/u);
  });

  it('measures the border from the text margin when told to', () => {
    // §17.18.65 — `offsetFrom="text"` puts the rule OUTSIDE the margin, so a
    // 24pt space on a 1417-twip (70.85pt) margin puts its line on the dot
    // nearest 46.85pt, 46.80, and the rule out from it, 0.96 deep: its middle
    // at 46.32 (our probes pgb g4: 4pt off a 1-inch margin, 65.04 to 67.92).
    const body = `
      <w:p><w:r><w:t>x</w:t></w:r></w:p>
      <w:sectPr>
        <w:pgSz w:w="11906" w:h="16838"/>
        <w:pgMar w:top="1417" w:right="1417" w:bottom="1417" w:left="1417"/>
        <w:pgBorders w:offsetFrom="text">
          <w:left w:val="single" w:sz="8" w:space="24"/>
        </w:pgBorders>
      </w:sectPr>`;
    const text = asLatin1(convertDocxToPdfSync(buildDocxFromBody(body), { fonts: FONTS }));
    expect(text).toMatch(/\n46\.32 [\d.]+ m\n/u);
  });

  it('balances a continuous multi-column band (§17.6.4)', () => {
    // Word evens out the columns of a continuous section whose content fits the
    // page rather than filling the first to the bottom. IndexFieldFlagF.docx
    // sets its index that way and we filled column one and left the rest empty.
    const items = Array.from(
      { length: 6 },
      (_, i) => `<w:p><w:r><w:t>E${i}</w:t></w:r></w:p>`,
    ).join('');
    const body =
      '<w:p><w:pPr><w:sectPr><w:type w:val="continuous"/>' +
      '<w:pgSz w:w="11906" w:h="16838"/>' +
      '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/>' +
      '</w:sectPr></w:pPr><w:r><w:t>HEAD</w:t></w:r></w:p>' +
      items +
      '<w:p><w:pPr><w:sectPr><w:type w:val="continuous"/><w:pgSz w:w="11906" w:h="16838"/>' +
      '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/>' +
      '<w:cols w:num="3" w:space="720"/></w:sectPr></w:pPr></w:p>' +
      '<w:p><w:r><w:t>TAIL</w:t></w:r></w:p>' +
      '<w:sectPr><w:type w:val="continuous"/><w:pgSz w:w="11906" w:h="16838"/>' +
      '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr>';
    const text = asLatin1(convertDocxToPdfSync(buildDocxFromBody(body), { fonts: FONTS }));
    // One page, and the six entries stand in three columns of two rather than
    // six down the first: three distinct x origins for the body lines.
    expect((text.match(/\/Type \/Page[^s]/gu) ?? []).length).toBe(1);
    const xs = new Set([...text.matchAll(/1 0 0 1 ([\d.]+) [\d.]+ Tm/gu)].map((m) => m[1]));
    expect(xs.size).toBeGreaterThanOrEqual(3);
  });

  it('emits per-section MediaBox when sections have different page sizes', () => {
    // Section 1: A4 portrait (596×842). Section 2: Letter landscape (792×612).
    // Section break is on para 1 → page 1 is portrait, page 2 is landscape.
    const body = `
      <w:p>
        <w:pPr>
          <w:sectPr>
            <w:pgSz w:w="11906" w:h="16838" w:orient="portrait"/>
            <w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/>
          </w:sectPr>
        </w:pPr>
        <w:r><w:t>Page 1 portrait</w:t></w:r>
      </w:p>
      <w:p><w:r><w:t>Page 2 landscape</w:t></w:r></w:p>
      <w:sectPr>
        <w:pgSz w:w="15840" w:h="12240" w:orient="landscape"/>
        <w:pgMar w:top="720" w:right="720" w:bottom="720" w:left="720"/>
      </w:sectPr>`;
    const docx = buildDocxFromBody(body);
    const pdf = convertDocxToPdfSync(docx, { fonts: FONTS });
    const text = asLatin1(pdf);

    // Both MediaBoxes must be present in the output.
    // A4 portrait: 11906/20=595.3 × 16838/20=841.9.
    expect(text).toMatch(/\/MediaBox \[0 0 595\.3 841\.9\]/);
    // Letter landscape: 15840/20=792 × 12240/20=612.
    expect(text).toMatch(/\/MediaBox \[0 0 792 612\]/);
  });

  it('section break forces a page break between sections', () => {
    const body = `
      <w:p>
        <w:pPr>
          <w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr>
        </w:pPr>
        <w:r><w:t>SECTION-ONE</w:t></w:r>
      </w:p>
      <w:p><w:r><w:t>SECTION-TWO</w:t></w:r></w:p>
      <w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr>`;
    const docx = buildDocxFromBody(body);
    const pdf = convertDocxToPdfSync(docx, { fonts: FONTS });
    const text = asLatin1(pdf);

    const pageCount = (text.match(/\/Type \/Page\b/g) ?? []).filter(
      (m) => !m.includes('Pages'),
    ).length;
    expect(pageCount).toBe(2);
  });

  it('an empty paragraph that only carries the section break takes no room', () => {
    // §17.6.17 — the paragraph MARK is the break, so the paragraph prints
    // nothing: the two lines land where they would with the break absent.
    const withBreak = `
      <w:p><w:r><w:t>ONE</w:t></w:r></w:p>
      <w:p>
        <w:pPr><w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr></w:pPr>
      </w:p>
      <w:p><w:r><w:t>TWO</w:t></w:r></w:p>
      <w:sectPr><w:type w:val="continuous"/><w:pgSz w:w="11906" w:h="16838"/></w:sectPr>`;
    const without = `
      <w:p><w:r><w:t>ONE</w:t></w:r></w:p>
      <w:p><w:r><w:t>TWO</w:t></w:r></w:p>
      <w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr>`;
    const baselines = (body: string): Array<number> => {
      const text = asLatin1(convertDocxToPdfSync(buildDocxFromBody(body), { fonts: FONTS }));
      return [...text.matchAll(/1 0 0 1 [\d.]+ ([\d.]+) Tm/g)].map((m) => Number(m[1]));
    };
    expect(baselines(withBreak)).toEqual(baselines(without));
  });

  it('uses pgSz from sectPr to set MediaBox', () => {
    const body = `
      <w:p><w:r><w:t>x</w:t></w:r></w:p>
      <w:sectPr>
        <w:pgSz w:w="12240" w:h="15840"/>
        <w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/>
      </w:sectPr>`;
    const docx = buildDocxFromBody(body);
    const pdf = convertDocxToPdfSync(docx, { fonts: FONTS });
    const text = asLatin1(pdf);

    // 12240 twips = 612 pt (US Letter width); 15840 twips = 792 pt (US Letter height)
    expect(text).toMatch(/\/MediaBox \[0 0 612 792\]/);
  });
});
