// §17.3.2.43 `w:w` — a run set at a share of its face's width: laid out that
// narrow, drawn through the PDF's horizontal scaling (ISO 32000-1 §9.3.3), and
// written back as `w:w`, and read from a .docx. And §17.3.2.35 `w:spacing`,
// which the writer read and never wrote.

import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import type { BodyElement, RunProperties } from '@/core/document-model';
import type { TextLineItem, TextToken } from '@/layout/page-doc';
import { FontRegistry } from '@/core/font';
import { OpcPackage } from '@/core/opc';
import { EMPTY_STYLE_SHEET } from '@/core/style-cascade';
import { layoutStyledDocument } from '@/layout/styled-layout';
import { renderStyledPdf } from '@/pdf/styled-page-renderer';
import { readDocx } from '@/word/docx-reader';
import { writeDocx } from '@/word/docx-writer';

const FONTS = {
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
  bold: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Bold.ttf')),
};

/** "Hi Hi", its space set with `space`'s properties. */
const words = (space: RunProperties): ReadonlyArray<BodyElement> => [
  {
    kind: 'paragraph',
    paragraph: {
      properties: {},
      runs: [
        { text: 'Hi', properties: {} },
        { text: ' ', properties: space },
        { text: 'Hi', properties: {} },
      ],
    },
  },
];

const spaceWidth = (body: ReadonlyArray<BodyElement>): number => {
  const laid = layoutStyledDocument(body, {
    registry: FontRegistry.fromBytes(FONTS),
    styles: EMPTY_STYLE_SHEET,
  });
  const line = laid.pages[0]!.commands.find((c): c is TextLineItem => c.type === 'line')!;
  const space = line.line.tokens.find(
    (t): t is TextToken => t.kind === 'text' && t.isSpace && t.text === ' ',
  );
  return space!.widthPt;
};

describe('a run set at a share of its width (§17.3.2.43)', () => {
  it('is laid out that narrow', () => {
    expect(spaceWidth(words({ widthScale: 0.5 }))).toBeCloseTo(spaceWidth(words({})) / 2, 6);
  });

  it('is drawn as narrow as it was laid out, to the thousandth of a percent', () => {
    // Two shares over one another, `w:w` and a stand-in's (see `tokenStretch`), end in any fraction.
    const pdf = renderStyledPdf(words({ widthScale: 0.67 * 0.894 }), {
      registry: FontRegistry.fromBytes(FONTS),
      styles: EMPTY_STYLE_SHEET,
    });
    expect(new TextDecoder('latin1').decode(pdf)).toContain('59.898 Tz');
  });

  it('is drawn through the horizontal scaling, and the next run at its own width', () => {
    const pdf = renderStyledPdf(words({ widthScale: 0.5 }), {
      registry: FontRegistry.fromBytes(FONTS),
      styles: EMPTY_STYLE_SHEET,
    });
    const text = Buffer.from(pdf).toString('latin1');
    expect(text).toContain('50 Tz');
    expect(text).toContain('100 Tz');
  });

  it('is written as `w:w`, after the spacing and before the kerning', () => {
    // The spacing is read from a .docx; the share is the model's own.
    const { doc } = readDocx(
      buildDocxFromBody(
        '<w:p><w:r><w:rPr><w:spacing w:val="-20"/><w:kern w:val="2"/></w:rPr><w:t>Hi</w:t></w:r></w:p>',
      ),
    );
    const para = doc.body[0]!;
    if (para.kind !== 'paragraph') throw new Error('a paragraph');
    const run = para.paragraph.runs[0]!;
    const body: ReadonlyArray<BodyElement> = [
      {
        ...para,
        paragraph: {
          ...para.paragraph,
          runs: [{ ...run, properties: { ...run.properties, widthScale: 0.8 } }],
        },
      },
    ];
    const xml = new TextDecoder().decode(
      OpcPackage.open(writeDocx({ ...doc, body }).bytes).getMainDocument().data,
    );
    expect(xml).toContain('<w:spacing w:val="-20"/><w:w w:val="80"/><w:kern w:val="2"/>');
  });
});

/** The properties of each run of a .docx's first paragraph. */
const runsOf = (bodyXml: string, stylesXml?: string): ReadonlyArray<RunProperties> => {
  const { doc } = readDocx(buildDocxFromBody(bodyXml, stylesXml ? { stylesXml } : {}));
  const para = doc.body[0]!;
  if (para.kind !== 'paragraph') throw new Error('a paragraph');
  return para.paragraph.runs.map((r) => r.properties);
};

const run = (rPr: string, text = 'Hi'): string =>
  `<w:r><w:rPr>${rPr}</w:rPr><w:t xml:space="preserve">${text}</w:t></w:r>`;

describe('a .docx run set at a share of its width (§17.3.2.43)', () => {
  it('is read from `w:w`, in whole percent with or without the sign', () => {
    const [a, b, c] = runsOf(
      `<w:p>${run('<w:w w:val="80"/>')}${run('<w:w w:val="150%"/>')}${run('<w:w w:val="100"/>')}</w:p>`,
    );
    expect(a!.widthScale).toBe(0.8);
    expect(b!.widthScale).toBe(1.5);
    // 100 is stated, not absent: it takes back a style's share.
    expect(c!.widthScale).toBe(1);
  });

  it('keeps no share outside 1 to 600 or one that is not a number', () => {
    const runs = runsOf(
      `<w:p>${run('<w:w w:val="0"/>')}${run('<w:w w:val="601"/>')}${run('<w:w w:val="ab"/>')}${run('<w:w w:val="-50"/>')}</w:p>`,
    );
    expect(runs.map((r) => r.widthScale)).toEqual([undefined, undefined, undefined, undefined]);
  });

  it("takes a style's share, and a run's own 100 takes it back", () => {
    const styles =
      '<w:style w:type="character" w:styleId="Narrow"><w:name w:val="Narrow"/>' +
      '<w:rPr><w:w w:val="66"/></w:rPr></w:style>';
    const [styled, own] = runsOf(
      `<w:p>${run('<w:rStyle w:val="Narrow"/>')}${run('<w:rStyle w:val="Narrow"/><w:w w:val="100"/>')}</w:p>`,
      styles,
    );
    expect(styled!.widthScale).toBe(0.66);
    expect(own!.widthScale ?? 1).toBe(1);
  });

  it('comes back from the writer as it went', () => {
    const { doc } = readDocx(buildDocxFromBody(`<w:p>${run('<w:w w:val="75"/>')}</w:p>`));
    const back = readDocx(writeDocx(doc).bytes).doc.body[0]!;
    if (back.kind !== 'paragraph') throw new Error('a paragraph');
    expect(back.paragraph.runs[0]!.properties.widthScale).toBe(0.75);
  });

  it('is laid out that narrow', () => {
    const { doc } = readDocx(
      buildDocxFromBody(
        `<w:p>${run('', 'Hi')}${run('<w:w w:val="50"/>', ' ')}${run('', 'Hi')}</w:p>`,
      ),
    );
    expect(spaceWidth(doc.body)).toBeCloseTo(spaceWidth(words({})) / 2, 6);
  });
});
