// Formal PDF/A conformance via veraPDF (https://verapdf.org). This is an
// opt-in integration gate: it runs only when a veraPDF CLI is available (set the
// VERAPDF env var, or install to ~/verapdf/verapdf), and is skipped otherwise —
// veraPDF is an external Java tool not present in every environment (e.g. CI).
//
// It exercises the conformance-critical paths that structural tests can miss and
// that real validation has caught: subset /CIDSet (§6.3.5), ToUnicode coverage
// of ligature and list-marker-TAB glyphs (§6.3.8), tagged structure (Level A).

import { execFileSync } from 'node:child_process';
import { existsSync, mkdtempSync, readFileSync, writeFileSync } from 'node:fs';
import { homedir, tmpdir } from 'node:os';
import { dirname, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import { buildPptx } from './fixtures/build-pptx';
import { buildTinyPng } from './fixtures/build-png';
import { Ream } from '@/core/converter/ream';
import { convertDocxToPdfSync } from '@/core/converter';

const here = dirname(fileURLToPath(import.meta.url));
const FONTS = {
  regular: new Uint8Array(readFileSync(resolve(here, 'fixtures/fonts/Roboto-Regular.ttf'))),
  bold: new Uint8Array(readFileSync(resolve(here, 'fixtures/fonts/Roboto-Bold.ttf'))),
};

function findVeraPdf(): string | null {
  const candidates = [process.env.VERAPDF, resolve(homedir(), 'verapdf/verapdf')].filter(
    (c): c is string => Boolean(c),
  );
  return candidates.find((c) => existsSync(c)) ?? null;
}
const VP = findVeraPdf();

// Run veraPDF and return its one-line text verdict ("PASS <file> <flavour>" or
// "FAIL …"). veraPDF exits non-zero on a validation failure, so capture stdout.
type Flavour = '1a' | '1b' | '2a' | '2b' | '2u' | '3a' | '3b' | '3u' | 'ua1';
function validate(vp: string, pdf: Uint8Array, flavour: Flavour): string {
  const file = resolve(mkdtempSync(resolve(tmpdir(), 'vpdf-')), 'out.pdf');
  writeFileSync(file, pdf);
  try {
    return execFileSync(vp, ['--flavour', flavour, '--format', 'text', file], {
      encoding: 'utf8',
    }).trim();
  } catch (e) {
    const stdout = (e as { stdout?: Buffer | string }).stdout;
    return (stdout ? stdout.toString() : '').trim();
  }
}

// A document covering the conformance-critical paths: ligatures ("file"/"flow"),
// a numbered list (marker TAB glyph), a table, and a figure with alt text.
function richDocx(): Uint8Array {
  const numberingXml =
    '<w:abstractNum w:abstractNumId="0">' +
    '<w:lvl w:ilvl="0"><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl>' +
    '<w:lvl w:ilvl="1"><w:numFmt w:val="lowerLetter"/><w:lvlText w:val="%2."/></w:lvl>' +
    '</w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>';
  const li = (l: number, t: string) =>
    `<w:p><w:pPr><w:numPr><w:ilvl w:val="${l}"/><w:numId w:val="1"/></w:numPr></w:pPr><w:r><w:t xml:space="preserve">${t}</w:t></w:r></w:p>`;
  const pic =
    '<w:p><w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing">' +
    '<wp:extent cx="914400" cy="914400"/><wp:docPr id="1" name="Pic" descr="A red square"/>' +
    '<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
    '<pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:blipFill><a:blip r:embed="rId20"/></pic:blipFill>' +
    '<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="914400"/></a:xfrm></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>';
  const tbl =
    '<w:tbl><w:tblPr><w:tblBorders>' +
    '<w:top w:val="single" w:sz="6"/><w:bottom w:val="single" w:sz="6"/>' +
    '<w:left w:val="single" w:sz="6"/><w:right w:val="single" w:sz="6"/>' +
    '<w:insideH w:val="single" w:sz="6"/><w:insideV w:val="single" w:sz="6"/></w:tblBorders></w:tblPr>' +
    '<w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>' +
    '<w:tr><w:tc><w:tcPr><w:shd w:fill="D9E2F3"/></w:tcPr><w:p><w:r><w:rPr><w:b/></w:rPr><w:t>Feature</w:t></w:r></w:p></w:tc>' +
    '<w:tc><w:p><w:r><w:t>Done</w:t></w:r></w:p></w:tc></w:tr></w:tbl>';
  const body =
    '<w:p><w:pPr><w:outlineLvl w:val="0"/></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t>Heading</w:t></w:r></w:p>' +
    '<w:p><w:r><w:t>The file flows efficiently through the office.</w:t></w:r></w:p>' +
    '<w:p><w:r><w:t xml:space="preserve">See </w:t></w:r><w:hyperlink r:id="rId30"><w:r><w:t>the project site</w:t></w:r></w:hyperlink><w:r><w:t xml:space="preserve"> for details.</w:t></w:r>' +
    '<w:r><w:footnoteReference w:id="1"/></w:r>' +
    '<w:r><w:t xml:space="preserve"> Jump to </w:t></w:r>' +
    '<w:hyperlink w:anchor="summary"><w:r><w:t>the summary</w:t></w:r></w:hyperlink></w:p>' +
    '<w:p><w:bookmarkStart w:id="7" w:name="summary"/><w:r><w:t>Summary paragraph.</w:t></w:r><w:bookmarkEnd w:id="7"/></w:p>' +
    tbl +
    li(0, 'First item') +
    li(1, 'Nested item') +
    pic;
  return buildDocxFromBody(body, {
    numberingXml,
    hyperlinks: { rId30: 'https://reamkit.dev' },
    footnotesXml:
      '<w:footnote w:id="1"><w:p><w:r><w:footnoteRef/></w:r><w:r><w:t xml:space="preserve"> A footnote, flowing efficiently.</w:t></w:r></w:p></w:footnote>',
    images: {
      rId20: {
        contentType: 'image/png' as const,
        bytes: buildTinyPng(4, 4, [200, 50, 50, 255]),
        extension: 'png' as const,
      },
    },
  });
}

// A document with a semi-transparent PNG (soft mask) — PDF/A-2/3 keep the
// transparency, so the page carries a transparency group.
function translucentDocx(): Uint8Array {
  const drawing =
    '<w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing">' +
    '<wp:extent cx="457200" cy="457200"/><wp:docPr id="1" name="Pic" descr="A translucent red square"/>' +
    '<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
    '<pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:blipFill><a:blip r:embed="rId20"/></pic:blipFill>' +
    '<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="457200" cy="457200"/></a:xfrm></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>';
  return buildDocxFromBody(
    `<w:p><w:r><w:t>Translucent figure follows.</w:t></w:r></w:p><w:p>${drawing}</w:p>`,
    {
      images: {
        rId20: {
          contentType: 'image/png' as const,
          bytes: buildTinyPng(4, 4, [200, 50, 50, 128]),
          extension: 'png' as const,
        },
      },
    },
  );
}

// A slide with every kind of see-through thing over others: PDF/A-1 has none of
// it, and paints them in what they come to there, or as dots.
function translucentPptx(): Uint8Array {
  const hue = (hex: string, alpha: number): string =>
    `<a:srgbClr val="${hex}"><a:alpha val="${alpha * 1000}"/></a:srgbClr>`;
  const shape = (x: number, props: string): string =>
    '<p:sp><p:nvSpPr><p:cNvPr id="2" name="Shape" descr="A shape"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>' +
    `<p:spPr><a:xfrm><a:off x="${x}" y="${x}"/><a:ext cx="1270000" cy="1270000"/></a:xfrm>` +
    `<a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom>${props}</p:spPr>` +
    '<p:txBody><a:bodyPr/><a:p><a:r><a:t>Words</a:t></a:r></a:p></p:txBody></p:sp>';
  const picture =
    '<p:pic><p:nvPicPr><p:cNvPr id="3" name="Pic" descr="A square"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>' +
    '<p:blipFill><a:blip r:embed="rId9"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>' +
    '<p:spPr><a:xfrm><a:off x="900000" y="900000"/><a:ext cx="1270000" cy="1270000"/></a:xfrm>' +
    '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>';
  return buildPptx(
    [
      shape(0, `<a:solidFill>${hue('0000FF', 100)}</a:solidFill>`) +
        shape(
          300000,
          `<a:solidFill>${hue('FF0000', 40)}</a:solidFill>` +
            `<a:ln w="38100"><a:solidFill>${hue('00FF00', 60)}</a:solidFill></a:ln>` +
            `<a:effectLst><a:outerShdw blurRad="63500" dist="63500">${hue('000000', 40)}</a:outerShdw></a:effectLst>`,
        ) +
        shape(
          600000,
          `<a:gradFill><a:gsLst><a:gs pos="0">${hue('FF00FF', 100)}</a:gs>` +
            `<a:gs pos="100000">${hue('FF00FF', 0)}</a:gs></a:gsLst><a:lin ang="0"/></a:gradFill>`,
        ) +
        picture,
    ],
    {
      media: { 'ppt/media/a.png': buildTinyPng(4, 4, [200, 50, 50, 128]) },
      slideRels: [
        '<Relationship Id="rId9" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" ' +
          'Target="../media/a.png"/>',
      ],
    },
  );
}

// Each check starts a JVM — seconds apiece, more on a busy machine, and one test
// runs two — so the suite gets more than a test's default five seconds.
describe.skipIf(!VP)('veraPDF formal conformance', { timeout: 60_000 }, () => {
  it('validates a plain document (with ligatures) as PDF/A-1b', () => {
    const pdf = convertDocxToPdfSync(
      buildDocxFromBody(
        '<w:p><w:r><w:t>Plain body with file (fi) and flow (fl).</w:t></w:r></w:p>',
      ),
      { fonts: FONTS, pdfA: 'PDF/A-1b' },
    );
    expect(validate(VP!, pdf, '1b')).toMatch(/^PASS/);
  });

  it('validates a rich tagged document as PDF/A-1a (Level A)', () => {
    const pdf = convertDocxToPdfSync(richDocx(), { fonts: FONTS, pdfA: 'PDF/A-1a' });
    expect(validate(VP!, pdf, '1a')).toMatch(/^PASS/);
  });

  it('validates a rich tagged document as PDF/UA-1', () => {
    const pdf = convertDocxToPdfSync(richDocx(), {
      fonts: FONTS,
      pdfUA: true,
      info: { title: 'Rich fixture' },
    });
    expect(validate(VP!, pdf, 'ua1')).toMatch(/^PASS/);
  });

  it('validates PDF/A-2a + PDF/UA-1 simultaneously (one file, both standards)', () => {
    const pdf = convertDocxToPdfSync(richDocx(), {
      fonts: FONTS,
      pdfA: 'PDF/A-2a',
      pdfUA: true,
      info: { title: 'Rich fixture' },
    });
    expect(validate(VP!, pdf, '2a')).toMatch(/^PASS/);
    expect(validate(VP!, pdf, 'ua1')).toMatch(/^PASS/);
  });

  it('validates a translucent-image document as PDF/A-2b (transparency kept)', () => {
    const pdf = convertDocxToPdfSync(translucentDocx(), { fonts: FONTS, pdfA: 'PDF/A-2b' });
    expect(validate(VP!, pdf, '2b')).toMatch(/^PASS/);
  });

  it('validates a slide full of see-through things as PDF/A-1b and PDF/A-1a', async () => {
    for (const flavour of ['1b', '1a'] as const) {
      const pdf = await Ream.parse(translucentPptx()).convert('pdf', {
        fonts: FONTS,
        pdfA: `PDF/A-${flavour}`,
        language: 'en-US',
      });
      expect(validate(VP!, pdf, flavour)).toMatch(/^PASS/);
    }
  });

  it('validates a rich tagged document as PDF/A-2a', () => {
    const pdf = convertDocxToPdfSync(richDocx(), { fonts: FONTS, pdfA: 'PDF/A-2a' });
    expect(validate(VP!, pdf, '2a')).toMatch(/^PASS/);
  });

  it('validates a document with an embedded source as PDF/A-3b', () => {
    const docx = buildDocxFromBody(
      '<w:p><w:r><w:t>PDF/A-3b with an embedded source file.</w:t></w:r></w:p>',
    );
    const pdf = convertDocxToPdfSync(docx, { fonts: FONTS, pdfA: 'PDF/A-3b', embedSource: true });
    expect(validate(VP!, pdf, '3b')).toMatch(/^PASS/);
  });

  it('validates Hindi, reordered and bracketed with /ActualText, as PDF/A-1a, 2a, 2u and UA-1', () => {
    // The shaper draws the short i before its consonant and a conjunct as one
    // glyph no character maps to: /ToUnicode has to name that glyph, and the
    // /ActualText bracket sits inside the line's marked content.
    const hindi = buildDocxFromBody('<w:p><w:r><w:t>हिन्दी धर्म क्षमा श्री</w:t></w:r></w:p>');
    const regular = new Uint8Array(
      readFileSync(resolve(here, 'fixtures/fonts/NotoSansDevanagari-shaping.ttf')),
    );
    const a1 = convertDocxToPdfSync(hindi, { fonts: { regular }, pdfA: 'PDF/A-1a' });
    expect(validate(VP!, a1, '1a')).toMatch(/^PASS/);
    const a2 = convertDocxToPdfSync(hindi, {
      fonts: { regular },
      pdfA: 'PDF/A-2a',
      pdfUA: true,
      info: { title: 'Hindi' },
    });
    expect(validate(VP!, a2, '2a')).toMatch(/^PASS/);
    expect(validate(VP!, a2, '2u')).toMatch(/^PASS/);
    expect(validate(VP!, a2, 'ua1')).toMatch(/^PASS/);
  });

  it('validates a rich tagged document with an embedded source as PDF/A-3a', () => {
    const pdf = convertDocxToPdfSync(richDocx(), {
      fonts: FONTS,
      pdfA: 'PDF/A-3a',
      embedSource: true,
    });
    expect(validate(VP!, pdf, '3a')).toMatch(/^PASS/);
  });
});
