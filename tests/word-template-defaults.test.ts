// §17.7.5 — a Word package that leaves a half of `w:docDefaults` out is set in
// Word's own template's defaults for it, measured in Word for Mac's PDFs of our
// probe dn (16.12), Times New Roman 12 stated on every run:
// - no `w:rPrDefault` (no styles part, an empty `w:styles`, `<w:docDefaults/>`):
//   a paragraph mark naming no face or size is set in the theme's minor font,
//   Aptos where the package has no theme, at 12 pt (dnA, dnM: Georgia from its
//   theme); under a `w:rPrDefault`, even an empty one, in Times New Roman 10 pt;
// - no `w:pPrDefault`: 8 pt after each paragraph and lines of 278/240, the
//   paragraphs 24.00 pt apart (15.985 + 8); under one, even an empty one,
//   nothing after and single lines;
// - each half on its own (dnK, dnL), whatever the settings part says.
// The receipt our old converter wrote, with no styles part, ran to three pages
// in Word and two in Ream. The default profile keeps the specification's.

import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import type { BodyElement, ParagraphProperties, RunProperties } from '@/core/document-model';
import type { TextLineItem } from '@/layout/page-doc';
import { Ream } from '@/core/converter/ream';
import { flowAsTypeset, flowRenderOptions } from '@/core/converter/project';
import { FontRegistry } from '@/core/font';
import { layoutStyledDocument } from '@/layout/styled-layout';

const ARIMO = FontRegistry.fromBytes({
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Arimo-Regular.ttf')),
});

const run = (text: string): string =>
  '<w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="24"/></w:rPr>' +
  `<w:t xml:space="preserve">${text}</w:t></w:r>`;
const BODY = ['P1', 'P2', 'P3'].map((t) => `<w:p>${run(t)}</w:p>`).join('');

/** A minimal theme whose minor (body) font is `minor`. */
const theme = (minor: string): string =>
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
  '<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="T"><a:themeElements>' +
  '<a:clrScheme name="T"><a:dk1><a:srgbClr val="000000"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>' +
  '<a:dk2><a:srgbClr val="44546A"/></a:dk2><a:lt2><a:srgbClr val="E7E6E6"/></a:lt2>' +
  '<a:accent1><a:srgbClr val="4472C4"/></a:accent1><a:accent2><a:srgbClr val="ED7D31"/></a:accent2>' +
  '<a:accent3><a:srgbClr val="A5A5A5"/></a:accent3><a:accent4><a:srgbClr val="FFC000"/></a:accent4>' +
  '<a:accent5><a:srgbClr val="5B9BD5"/></a:accent5><a:accent6><a:srgbClr val="70AD47"/></a:accent6>' +
  '<a:hlink><a:srgbClr val="0563C1"/></a:hlink><a:folHlink><a:srgbClr val="954F72"/></a:folHlink></a:clrScheme>' +
  '<a:fontScheme name="T"><a:majorFont><a:latin typeface="Courier New"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont>' +
  `<a:minorFont><a:latin typeface="${minor}"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont></a:fontScheme>` +
  '<a:fmtScheme name="T"><a:fillStyleLst/><a:lnStyleLst/><a:effectStyleLst/><a:bgFillStyleLst/></a:fmtScheme>' +
  '</a:themeElements></a:theme>';

interface Package {
  readonly stylesXml?: string;
  readonly themeXml?: string;
}

/** The first paragraph's properties and its mark's, as `profile` sets them. */
function first(
  pkg: Package,
  profile?: 'word',
): { paragraph: ParagraphProperties; mark: RunProperties } {
  const flow = flowAsTypeset(Ream.parse(buildDocxFromBody(BODY, pkg)).flow, profile);
  const el = flow.body[0] as Extract<BodyElement, { kind: 'paragraph' }>;
  const paragraph = el.paragraph.properties;
  return { paragraph, mark: paragraph.runProperties ?? {} };
}

/** The baselines of the three paragraphs, laid out under `profile`. */
function baselines(pkg: Package, profile?: 'word'): Array<number> {
  const flow = Ream.parse(buildDocxFromBody(BODY, pkg)).flow;
  return layoutStyledDocument(flow.body, {
    registry: ARIMO,
    ...flowRenderOptions(flow),
    ...(profile ? { layoutProfile: profile } : {}),
  })
    .pages[0]!.commands.filter((c): c is TextLineItem => c.type === 'line')
    .map((l) => l.baselineY);
}

const BOTH = { stylesXml: '<w:docDefaults><w:rPrDefault/><w:pPrDefault/></w:docDefaults>' };
const RUN_ONLY = { stylesXml: '<w:docDefaults><w:rPrDefault/></w:docDefaults>' };
const PARAGRAPH_ONLY = { stylesXml: '<w:docDefaults><w:pPrDefault/></w:docDefaults>' };

describe("Word's template defaults for a package without w:docDefaults, under 'word'", () => {
  it('sets a mark naming no face or size in Aptos 12 where the package has no styles part', () => {
    const { mark } = first({}, 'word');
    expect(mark.fontSizePt).toBe(12);
    expect(mark.fontFamily?.ascii).toBe('Aptos');
    expect(mark.fontFamily?.hAnsi).toBe('Aptos');
  });

  it('sets it in the theme’s minor font where the package has a theme', () => {
    const { mark } = first({ themeXml: theme('Georgia') }, 'word');
    expect(mark.fontFamily?.ascii).toBe('Georgia');
    expect(mark.fontSizePt).toBe(12);
  });

  it('sets it in Times New Roman 10 pt under a w:rPrDefault, even an empty one', () => {
    for (const pkg of [BOTH, RUN_ONLY]) {
      const { mark } = first({ ...pkg, themeXml: theme('Georgia') }, 'word');
      expect(mark.fontSizePt).toBe(10);
      expect(mark.fontFamily?.ascii).toBe('Times New Roman');
    }
    expect(first(PARAGRAPH_ONLY, 'word').mark.fontSizePt).toBe(12);
  });

  it('puts 8 pt after a paragraph and lines of 278/240 where the package writes no w:pPrDefault', () => {
    for (const pkg of [{}, RUN_ONLY, { stylesXml: '<w:docDefaults/>' }]) {
      const { paragraph } = first(pkg, 'word');
      expect(paragraph.spacingAfter).toBe(8);
      expect(paragraph.spacingLine).toBeCloseTo(13.9, 9);
      expect(paragraph.spacingLineRule).toBe('auto');
    }
    for (const pkg of [BOTH, PARAGRAPH_ONLY]) {
      const { paragraph } = first(pkg, 'word');
      expect(paragraph.spacingAfter).toBe(0);
      expect(paragraph.spacingLine).toBe(12);
    }
  });

  it('keeps the spacing a style states', () => {
    const stylesXml =
      '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/>' +
      '<w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr></w:style>';
    const { paragraph } = first({ stylesXml }, 'word');
    expect(paragraph.spacingAfter).toBe(0);
    expect(paragraph.spacingLine).toBe(12);
  });

  it('steps its paragraphs a 278/240 line and 8 pt apart', () => {
    const [a, b, c] = baselines({}, 'word');
    const [sa, sb] = baselines(BOTH, 'word');
    const single = sb! - sa!;
    expect(b! - a!).toBeCloseTo((single * 278) / 240 + 8, 6);
    expect(c! - b!).toBeCloseTo((single * 278) / 240 + 8, 6);
  });

  it('leaves the default profile as it was', () => {
    const { paragraph, mark } = first({});
    expect(paragraph.spacingAfter).toBe(0);
    expect(mark.fontSizePt).toBe(11);
    const [a, b] = baselines({});
    const [sa, sb] = baselines(BOTH);
    expect(b! - a!).toBeCloseTo(sb! - sa!, 9);
  });
});
