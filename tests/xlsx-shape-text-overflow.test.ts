// A sheet's text box as Excel for Mac sets it: its runs that name no face in
// the theme's face (probes x8j, x8k), and with `a:bodyPr @vertOverflow="clip"`,
// which Excel writes on every text box it draws, only the lines that fit,
// cut at the box (probes x8j–x8l). underlineColor.xlsx set its 28 pt
// "Text Box" in the layout's Arial on two lines, the second below the box.
// Under `vertOverflow="ellipsis"` the last line kept ends in "…" (probe x8q).

import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildXlsx } from './fixtures/build-xlsx';
import { sheetDrawings } from './fixtures/sheet-drawings';
import type { ShapeBlock } from '@/core/document-model';
import type { TextLineItem, TextToken } from '@/layout/page-doc';
import { Ream } from '@/core/converter/ream';
import { flowRenderOptions } from '@/core/converter/project';
import { FontRegistry } from '@/core/font';
import { layoutStyledDocument } from '@/layout/styled-layout';

const FONTS = {
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
  bold: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Bold.ttf')),
};

const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const faces = (tag: string, face: string): string =>
  `<a:${tag}><a:latin typeface="${face}"/><a:ea typeface=""/><a:cs typeface=""/></a:${tag}>`;
const fill = '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>';
const THEME =
  `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><a:theme xmlns:a="${A}" name="T"><a:themeElements>` +
  '<a:clrScheme name="T"><a:dk1><a:srgbClr val="000000"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>' +
  '<a:dk2><a:srgbClr val="44546A"/></a:dk2><a:lt2><a:srgbClr val="E7E6E6"/></a:lt2>' +
  '<a:accent1><a:srgbClr val="4472C4"/></a:accent1><a:accent2><a:srgbClr val="ED7D31"/></a:accent2>' +
  '<a:accent3><a:srgbClr val="A5A5A5"/></a:accent3><a:accent4><a:srgbClr val="FFC000"/></a:accent4>' +
  '<a:accent5><a:srgbClr val="5B9BD5"/></a:accent5><a:accent6><a:srgbClr val="70AD47"/></a:accent6>' +
  '<a:hlink><a:srgbClr val="0563C1"/></a:hlink><a:folHlink><a:srgbClr val="954F72"/></a:folHlink></a:clrScheme>' +
  `<a:fontScheme name="T">${faces('majorFont', 'Cambria')}${faces('minorFont', 'Candara')}</a:fontScheme>` +
  `<a:fmtScheme name="T"><a:fillStyleLst>${fill.repeat(3)}</a:fillStyleLst>` +
  `<a:lnStyleLst>${'<a:ln w="9525">' + fill + '</a:ln>'.repeat(1)}${('<a:ln w="9525">' + fill + '</a:ln>').repeat(2)}</a:lnStyleLst>` +
  `<a:effectStyleLst>${'<a:effectStyle><a:effectLst/></a:effectStyle>'.repeat(3)}</a:effectStyleLst>` +
  `<a:bgFillStyleLst>${fill.repeat(3)}</a:bgFillStyleLst></a:fmtScheme></a:themeElements></a:theme>`;

/**
 * A text box absolutely anchored at (40, 40) pt, as Excel writes one.
 *
 * @param o.heightPt Its height.
 * @param o.widthPt  Its width, 116.25 pt if not given.
 * @param o.style    `<a:fontRef idx>`, or `null` for no `xdr:style` at all.
 * @param o.bodyPr   Its `a:bodyPr` attributes.
 * @param o.text     Its paragraphs' words, a run each, 20 pt, naming no face.
 */
function textBox(o: {
  heightPt: number;
  widthPt?: number;
  style: string | null;
  bodyPr: string;
  text: string | ReadonlyArray<string>;
}): string {
  const emu = (v: number): number => Math.round(v * 12700);
  const width = o.widthPt ?? 116.25;
  const paras = (typeof o.text === 'string' ? [o.text] : o.text)
    .map((t) => `<a:p><a:r><a:rPr lang="en-US" sz="2000"/><a:t>${t}</a:t></a:r></a:p>`)
    .join('');
  const style =
    o.style === null
      ? ''
      : '<xdr:style><a:lnRef idx="0"><a:srgbClr val="000000"/></a:lnRef><a:fillRef idx="0"><a:srgbClr val="000000"/></a:fillRef>' +
        `<a:effectRef idx="0"><a:srgbClr val="000000"/></a:effectRef><a:fontRef idx="${o.style}"><a:schemeClr val="dk1"/></a:fontRef></xdr:style>`;
  return (
    `<xdr:absoluteAnchor><xdr:pos x="${emu(40)}" y="${emu(40)}"/><xdr:ext cx="${emu(width)}" cy="${emu(o.heightPt)}"/>` +
    '<xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="2" name="TextBox 1"/><xdr:cNvSpPr txBox="1"/></xdr:nvSpPr>' +
    `<xdr:spPr><a:xfrm><a:off x="${emu(40)}" y="${emu(40)}"/><a:ext cx="${emu(width)}" cy="${emu(o.heightPt)}"/></a:xfrm>` +
    '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="FFFFCC"/></a:solidFill></xdr:spPr>' +
    `${style}<xdr:txBody><a:bodyPr ${o.bodyPr} rtlCol="0" anchor="t"/><a:lstStyle/>` +
    `${paras}</xdr:txBody></xdr:sp>` +
    '<xdr:clientData/></xdr:absoluteAnchor>'
  );
}

const LONG = 'One two three four five six seven eight';

function parse(anchor: string): ReturnType<typeof Ream.parse>['flow'] {
  return Ream.parse(
    // Twenty rows of cells, so that the page prints past where the words run out.
    buildXlsx({
      rows: Array.from({ length: 20 }, (_, i) => [`r${String(i + 1)}`]),
      themeXml: THEME,
      sheetShape: { rawAnchorXml: anchor },
    }),
  ).flow;
}

function shapeOf(anchor: string): ShapeBlock | undefined {
  const el = sheetDrawings(parse(anchor).body).find((b) => b.kind === 'shape');
  return el?.kind === 'shape' ? el.shape : undefined;
}

function faceOf(style: string | null): string | undefined {
  const body = shapeOf(textBox({ heightPt: 44, style, bodyPr: 'wrap="square"', text: 'Text Box' }))
    ?.text?.content[0];
  return body?.kind === 'paragraph'
    ? body.paragraph.runs[0]?.properties.fontFamily?.ascii
    : undefined;
}

const textOf = (item: TextLineItem): string =>
  item.line.tokens.map((t) => ('text' in t ? t.text : '')).join('');

/** The lines the box's words are set on, as laid out, or those it leaves out. */
function laidLines(anchor: string, unseen = false): Array<TextLineItem> {
  const flow = parse(anchor);
  const laid = layoutStyledDocument(flow.body, {
    registry: FontRegistry.fromBytes(FONTS),
    ...flowRenderOptions(flow),
  });
  return laid.pages
    .flatMap((p) => p.commands)
    .filter((c): c is TextLineItem => c.type === 'line')
    .filter((c) => (c.unseen === true) === unseen)
    .filter((c) =>
      /One|two|three|four|five|six|seven|eight|line|State|Enterprise|Super/u.test(textOf(c)),
    );
}

/** The lines the box's words are set on: their text and their cut. */
function boxLines(anchor: string): Array<{ text: string; clip?: TextLineItem['clip'] }> {
  return laidLines(anchor).map((c) => ({ text: textOf(c), ...(c.clip ? { clip: c.clip } : {}) }));
}

describe("a sheet text box's face", () => {
  it('is the theme minor where its style says so', () => {
    expect(faceOf('minor')).toBe('Candara');
  });

  it('is the theme minor where it has no style, not the Normal font', () => {
    expect(faceOf(null)).toBe('Candara');
  });

  it('is the theme major where its style says so', () => {
    expect(faceOf('major')).toBe('Cambria');
  });
});

describe('vertOverflow="clip" on a sheet text box', () => {
  it('keeps only the lines that fit, each cut at the box', () => {
    const lines = boxLines(
      textBox({
        heightPt: 44,
        style: 'minor',
        bodyPr: 'vertOverflow="clip" wrap="square"',
        text: LONG,
      }),
    );
    expect(lines).toHaveLength(1);
    expect(lines[0]!.text).toMatch(/^One/u);
    expect(lines[0]!.clip?.height).toBeCloseTo(44, 2);
  });

  it('keeps the first line even in a box too short for it', () => {
    const lines = boxLines(
      textBox({
        heightPt: 20,
        style: 'minor',
        bodyPr: 'vertOverflow="clip" wrap="square"',
        text: LONG,
      }),
    );
    expect(lines).toHaveLength(1);
    expect(lines[0]!.clip?.height).toBeCloseTo(20, 2);
  });

  it('keeps the words of the lines it leaves out in the text of the page', () => {
    const box = textBox({
      heightPt: 44,
      style: 'minor',
      bodyPr: 'vertOverflow="clip" wrap="square"',
      text: LONG,
    });
    const all = [...boxLines(box).map((l) => l.text), ...laidLines(box, true).map(textOf)];
    expect(all.join(' ').replace(/\s+/gu, ' ')).toBe(LONG);
  });

  it('keeps no line in a box with no height', () => {
    // As 45540_form_Footer.xlsx anchors its labels: from a row to the same row.
    const flat = (bodyPr: string): string =>
      textBox({ heightPt: 44, style: 'minor', bodyPr, text: 'State-Owned Enterprise' })
        .replace(
          /^<xdr:absoluteAnchor>.*?<xdr:ext [^>]*\/>/u,
          '<xdr:twoCellAnchor>' +
            '<xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>4</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>' +
            '<xdr:to><xdr:col>3</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>4</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>',
        )
        .replace('</xdr:absoluteAnchor>', '</xdr:twoCellAnchor>');
    expect(boxLines(flat('vertOverflow="overflow" wrap="square"'))).not.toHaveLength(0);
    const box = flat('vertOverflow="clip" wrap="square"');
    expect(shapeOf(box)?.height).toBe(0);
    expect(boxLines(box)).toHaveLength(0);
    // The words are in the page's text all the same.
    const words = laidLines(box, true).map(textOf).join('');
    expect(words.replace(/\s+/gu, ' ').trim()).toBe('State-Owned Enterprise');
  });

  it('lets the lines run out of a box that says overflow', () => {
    const lines = boxLines(
      textBox({
        heightPt: 44,
        style: 'minor',
        bodyPr: 'vertOverflow="overflow" wrap="square"',
        text: LONG,
      }),
    );
    expect(lines.length).toBeGreaterThan(2);
    expect(lines.every((l) => l.clip === undefined)).toBe(true);
  });

  it('cuts a line at the sides under horzOverflow="clip"', () => {
    const [line] = boxLines(
      textBox({
        heightPt: 44,
        style: 'minor',
        bodyPr: 'horzOverflow="clip" wrap="none"',
        text: 'One line far too long for its box',
      }),
    );
    expect(line?.clip?.width).toBeCloseTo(116.25, 2);
  });
});

describe('vertOverflow="ellipsis" on a sheet text box', () => {
  const ellipsis = 'vertOverflow="ellipsis" wrap="square"';
  /** The one line a box one line tall keeps of `text`, `inner` points wide inside. */
  const kept = (text: string | ReadonlyArray<string>, inner?: number): Array<TextLineItem> =>
    laidLines(
      textBox({
        heightPt: 44,
        ...(inner === undefined ? {} : { widthPt: inner + 14.4 }),
        style: 'minor',
        bodyPr: ellipsis,
        text,
      }),
    );
  // The face's widths at 20 pt: what the lines below are measured by.
  const [sample] = kept(LONG);
  const face = sample!.line.tokens.find((t): t is TextToken => t.kind === 'text')!;
  const w = (text: string): number => face.font.measure.textWidthPt(text, 20);
  const oneTwoThree = ['One', ' ', 'two', ' ', 'three'].reduce((a, t) => a + w(t), 0);
  const dots = w('\u2026');

  it('ends the last line it keeps in "…", inside the box, the "…" after its last word', () => {
    const lines = kept(LONG);
    expect(lines).toHaveLength(1);
    expect(textOf(lines[0]!)).toMatch(/^One\S*( \S+)*\u2026$/u);
    expect(lines[0]!.line.contentWidthPt).toBeLessThanOrEqual(lines[0]!.line.availableWidthPt);
  });

  it('leaves out a word that fits on the line but not with the "…"', () => {
    expect(textOf(kept(LONG, oneTwoThree + dots / 2)[0]!)).toBe('One two\u2026');
    expect(textOf(kept(LONG, oneTwoThree + dots + 0.5)[0]!)).toBe('One two three\u2026');
  });

  it('cuts one word too long for its line at the characters that fit with the "…"', () => {
    const [line] = kept('Supercalifragilistic');
    expect(textOf(line!)).toMatch(/^Super\S*\u2026$/u);
    expect(line!.line.contentWidthPt).toBeLessThanOrEqual(line!.line.availableWidthPt);
  });

  it('follows the end of a paragraph when the next is left out', () => {
    expect(kept(['One two', 'three four']).map(textOf)).toEqual(['One two\u2026']);
  });

  it('adds nothing where every line fits', () => {
    expect(kept('One two').map(textOf)).toEqual(['One two']);
  });

  it('reserves the "…" in the face that draws it', () => {
    const last = kept(LONG)[0]!.line.tokens.at(-1) as TextToken;
    expect(last.text).toBe('\u2026');
    expect(last.font.gids.has(last.font.parsed.glyphForCodepoint(0x2026))).toBe(true);
  });
});
