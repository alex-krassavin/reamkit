import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import type {
  BodyElement,
  FloatAnchor,
  ParagraphProperties,
  ShapeBlock,
  ShapeTextBody,
} from '@/core/document-model';
import type { FlowDoc } from '@/core/ir/flow';
import type { ResolvedParagraphProperties } from '@/core/style-cascade';

import {
  EMPTY_STYLE_SHEET,
  resolveParagraphProperties,
  resolveRunProperties,
} from '@/core/style-cascade';
import { OpcPackage } from '@/core/opc';
import { pt } from '@/core/ir';
import { readDocx } from '@/word/docx-reader';
import { writeDocx } from '@/word/docx-writer';

// What places a drawing, its words and a paragraph in a written document, where
// the document read says it otherwise than the file has to.

const EMU = 12700;
const EMPTY = readDocx(buildDocxFromBody('<w:p/>')).doc;
const paragraph = (own: Partial<ResolvedParagraphProperties> = {}): BodyElement => ({
  kind: 'paragraph',
  paragraph: {
    properties: { ...resolveParagraphProperties({}, EMPTY_STYLE_SHEET), ...own },
    runs: [{ text: 'word', properties: resolveRunProperties({}, {}, EMPTY_STYLE_SHEET) }],
  },
});
const written = (body: ReadonlyArray<BodyElement>, flow: Partial<FlowDoc> = {}): string =>
  new TextDecoder().decode(
    OpcPackage.open(writeDocx({ ...EMPTY, ...flow, body }).bytes).getPart('word/document.xml'),
  );
const shape = (more: Partial<ShapeBlock>): BodyElement => ({
  kind: 'shape',
  shape: {
    width: pt(100),
    height: pt(40),
    geometry: { kind: 'preset', preset: 'rect' },
    fill: { kind: 'none' },
    paragraphProperties: {},
    ...more,
  },
});

describe('a paragraph’s spaces in a written document (§17.3.1.33)', () => {
  /** What is stated of the space on one side: its length in twips, and its other form. */
  const spacing = (side: 'before' | 'after', own: Partial<ResolvedParagraphProperties>): string => {
    const xml = /<w:spacing[^>]*>/u.exec(written([paragraph(own)]))![0];
    return [...xml.matchAll(/ w:(before|after)([A-Za-z]*)="(\d+)"/gu)]
      .filter(([, of]) => of === side)
      .map(([, , form, value]) => `${form!}${value!}`)
      .join(' ');
  };

  it('states a space in lines, and beside it the length LibreOffice reads', () => {
    const lines = { hundredths: 150, byLength: pt(9) };
    const stands = { spacingBefore: pt(18), spacingAfter: pt(18) };
    const above = { ...stands, spacingBeforeStated: pt(3), spacingBeforeLines: lines };
    expect(spacing('before', above)).toBe('180 Lines150');
    expect(spacing('after', above)).toBe('360');
    const below = { ...stands, spacingAfterStated: pt(3), spacingAfterLines: lines };
    expect(spacing('before', below)).toBe('360');
    expect(spacing('after', below)).toBe('180 Lines150');
  });

  it('states the length an automatic space stands over, not the space', () => {
    const above = { spacingBefore: pt(14), spacingBeforeStated: pt(3), spacingBeforeAuto: pt(14) };
    expect(spacing('before', above)).toBe('60 Autospacing1');
    const below = { spacingAfter: pt(14), spacingAfterStated: pt(3), spacingAfterAuto: pt(14) };
    expect(spacing('after', below)).toBe('60 Autospacing1');
  });
});

describe('a drawing in a written document', () => {
  const FLOAT: FloatAnchor = {
    posH: { relativeFrom: 'page', offsetPt: pt(10) },
    posV: { relativeFrom: 'page', offsetPt: pt(10) },
    wrap: 'tight',
  };

  it('closes the outline of its box, and states an outline in whole units', () => {
    const points = (float: Partial<FloatAnchor>): string =>
      [
        ...written([shape({ float: { ...FLOAT, ...float } })]).matchAll(
          /<wp:(start|lineTo) x="([^"]*)" y="([^"]*)"\/>/gu,
        ),
      ]
        .map(([, , x, y]) => `${x!} ${y!}`)
        .join(', ');
    expect(points({})).toBe('0 0, 0 21600, 21600 21600, 21600 0, 0 0');
    expect(
      points({
        wrapPolygon: [
          [0.4, 0],
          [10800.5, 7200.2],
          [0.4, 0],
        ],
      }),
    ).toBe('0 0, 10801 7200, 0 0');
  });

  it('is hidden where its run is, whatever else the run states', () => {
    const run = (more: Partial<ShapeBlock>): string =>
      /<w:r>(.*?)<w:drawing>/u.exec(written([shape(more)]))![1]!;
    expect(run({})).toBe('');
    expect(run({ hidden: true })).toBe('<w:rPr><w:vanish/></w:rPr>');
    const runProperties = resolveRunProperties({ bold: true }, {}, EMPTY_STYLE_SHEET);
    expect(run({ runProperties })).not.toContain('<w:vanish/>');
    expect(run({ runProperties, hidden: true })).toContain('<w:vanish/>');
    expect(run({ runProperties, hidden: true })).toContain('<w:b/>');
  });

  it('is on its side from 45 degrees to under 135, and reaches out from there', () => {
    // From mode 14 on a box on its side is placed by its height and width changed over.
    const extent = (degrees: number, compatibilityMode: number): ReadonlyArray<number> => {
      const xml = written([shape({ float: FLOAT, transform: { rotation60k: degrees * 60000 } })], {
        compatibilityMode,
      });
      const [, l, t] = /<wp:effectExtent l="(\d+)" t="(\d+)"/u.exec(xml)!;
      return [l, t].map((v) => Math.round(Number(v) / EMU));
    };
    // 100 × 40 turned by 45 degrees is 99 × 99.
    expect(extent(44, 15)).toEqual([0, 29]);
    expect(extent(45, 15)).toEqual([29, 0]);
    expect(extent(134, 15)).toEqual([29, 0]);
    expect(extent(135, 15)).toEqual([0, 29]);
    expect(extent(45, 12)).toEqual([0, 29]);
  });
});

describe('the words of a box in a written document', () => {
  const box = (text: Partial<ShapeTextBody>, more: Partial<ShapeBlock> = {}): string =>
    /<wps:bodyPr[^>]*?\/?>/u.exec(
      written([shape({ text: { content: [paragraph()], ...text }, ...more })]),
    )![0];

  it('lie level in a VML box turned the way they run', () => {
    const turned = (degrees: number) => ({ transform: { rotation60k: degrees * 60000 } });
    const vml = { vml: true } as const;
    expect(box({ vertical: 'vert' }, { ...vml, ...turned(90) })).not.toContain('vert=');
    expect(box({ vertical: 'vert270' }, { ...vml, ...turned(270) })).not.toContain('vert=');
    expect(box({ vertical: 'vert270' }, { ...vml, ...turned(-90) })).not.toContain('vert=');
    // Turned the other way, flipped upside down, or not VML's: they stay on their side.
    expect(box({ vertical: 'vert' }, { ...vml, ...turned(270) })).toContain('vert="vert"');
    expect(
      box({ vertical: 'vert' }, { ...vml, transform: { rotation60k: 5400000, flipV: true } }),
    ).toContain('vert="vert"');
    expect(box({ vertical: 'vert' }, turned(90))).toContain('vert="vert"');
  });

  it('keep of a diagram’s insets what gives them their place', () => {
    const insets = (text: Partial<ShapeTextBody>): string =>
      ['t', 'b']
        .map((side) => {
          const pr = box({ insetFromEdge: true, insetTop: pt(9), insetBottom: pt(4), ...text });
          return Number(new RegExp(` ${side}Ins="(\\d+)"`, 'u').exec(pr)![1]) / EMU;
        })
        .join(' ');
    expect(insets({})).toBe('9 0');
    expect(insets({ anchor: 'b' })).toBe('0 4');
    expect(insets({ anchor: 'ctr' })).toBe('5 0');
    // A box that grows to its text grows by all of them; a Word box has its own.
    expect(insets({ autoFit: true })).toBe('9 4');
    expect(insets({ insetFromEdge: false })).toBe('9 4');
  });

  it('do not make a diagram’s box as wide as their longest line', () => {
    expect(box({ noWrap: true })).toContain('wrap="none"');
    expect(box({ noWrap: true, insetFromEdge: true })).not.toContain('wrap="none"');
    // One among a text box's words goes into a canvas, which keeps its boxes' widths itself.
    const inner = shape({
      text: { content: [paragraph()], noWrap: true, insetFromEdge: true },
    });
    const within = written([shape({ text: { content: [inner] } })]);
    expect(/<a:bodyPr[^>]*>/u.exec(within)![0]).toContain('wrap="none"');
  });

  it('keep their outer spaces, but for a diagram’s', () => {
    const spaced = { spacingBefore: pt(9), spacingAfter: pt(6) };
    const spaces = (text: Partial<ShapeTextBody>): string => {
      const content = [paragraph(spaced), paragraph(spaced)];
      const xml = written([shape({ text: { content, ...text } })]);
      const inner = /<w:txbxContent>.*?<\/w:txbxContent>/u.exec(xml)![0];
      return [...inner.matchAll(/<w:spacing([^>]*)\/>/gu)]
        .map(([, sides]) =>
          ['before', 'after']
            .map((side) => new RegExp(` w:${side}="(\\d+)"`, 'u').exec(sides!)?.[1] ?? '0')
            .join('/'),
        )
        .join(' ');
    };
    expect(spaces({})).toBe('180/120 180/120');
    expect(spaces({ insetFromEdge: true })).toBe('0/300 0/0');
  });
});

describe('a floating table before a new page in a written document', () => {
  const table = (): BodyElement => ({
    kind: 'table',
    table: {
      properties: { float: { wrap: 'none', posH: { relativeFrom: 'page', offsetPt: pt(36) } } },
      grid: [pt(100)],
      rows: [{ properties: {}, cells: [{ properties: {}, content: [paragraph()] }] }],
    },
  });
  /** Whether a paragraph a point high keeps the table on its page. */
  const kept = (next: Partial<ResolvedParagraphProperties>, flow: Partial<FlowDoc>): boolean =>
    /<\/w:tbl><w:p><w:pPr><w:spacing [^>]*w:line="20" w:lineRule="exact"\/>/u.test(
      written([table(), paragraph(next)], flow),
    );

  it('stays on its own page where it stood there, and goes with the next as Word has it', () => {
    const newPage = { pageBreakBefore: true };
    expect(kept(newPage, { typesetBy: 'powerpoint' })).toBe(true);
    expect(kept(newPage, { typesetBy: 'word' })).toBe(false);
    expect(kept({}, { typesetBy: 'powerpoint' })).toBe(false);
  });
});
