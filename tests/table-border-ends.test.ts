// ECMA-376 Part 1 §17.4.38 — where a Word table's rules end. Measured in Word
// for Mac on our own probe, two-column tables printed to PDF with each side of
// the table its own colour, whose fills give each rule's ends:
// - a 6 pt top or bottom over 0.5 pt sides runs from the outer edge of the
//   left rule to the outer edge of the right one (71.76…360.24 for a grid of
//   72…360), square: no overhang of half its own width past them;
// - with no side rules it stops at the table's edge (72…360);
// - a 0.5 pt top over 6 pt sides reaches their outer edges too;
// - a vertical runs from the foot of the rule above it to the head of the rule
//   below, and inside the table, where it is the heavier of the two, through
//   the rule it crosses: 6 pt sides through a 0.5 pt insideH, 1.5 pt sides
//   through a 0.5 pt one, and 0.5 pt sides not through a 0.5 pt one.

import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import type { BorderItem } from '@/layout/page-doc';
import { Ream } from '@/core/converter/ream';
import { FontRegistry } from '@/core/font';
import { flowRenderOptions } from '@/core/converter/project';
import { layoutStyledDocument } from '@/layout/styled-layout';
import { PdfFile } from '@/pdf-reader/document';

const FONTS = {
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
  bold: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Bold.ttf')),
};

const TOP = 'FF0000';
const LEFT = '00A000';
const BOTTOM = '0000FF';
const RIGHT = 'FF00FF';
const INSIDE = '000000';

/** A rule of `eighths` of a point in `color`, or none. */
const rule = (side: string, eighths: number, color: string): string =>
  eighths > 0
    ? `<w:${side} w:val="single" w:sz="${String(eighths)}" w:space="0" w:color="${color}"/>`
    : `<w:${side} w:val="nil"/>`;

/** A 2×2 table, the outer rules as given and the inside ones 0.5 pt. */
function docx(top: number, sides: number, bottom: number): Uint8Array {
  const borders =
    rule('top', top, TOP) +
    rule('left', sides, LEFT) +
    rule('bottom', bottom, BOTTOM) +
    rule('right', sides, RIGHT) +
    rule('insideH', 4, INSIDE) +
    rule('insideV', 4, INSIDE);
  const cell = (t: string): string =>
    `<w:tc><w:tcPr><w:tcW w:w="2880" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>${t}</w:t></w:r></w:p></w:tc>`;
  return buildDocxFromBody(
    `<w:tbl><w:tblPr><w:tblW w:w="5760" w:type="dxa"/><w:tblBorders>${borders}</w:tblBorders>` +
      '<w:tblLayout w:type="fixed"/></w:tblPr>' +
      '<w:tblGrid><w:gridCol w:w="2880"/><w:gridCol w:w="2880"/></w:tblGrid>' +
      `<w:tr>${cell('a')}${cell('b')}</w:tr><w:tr>${cell('c')}${cell('d')}</w:tr></w:tbl>` +
      '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/>' +
      '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr>',
  );
}

/** The page's rules, in paint order. */
function rules(bytes: Uint8Array): ReadonlyArray<BorderItem> {
  const flow = Ream.parse(bytes).flow;
  const laid = layoutStyledDocument(flow.body, {
    registry: FontRegistry.fromBytes(FONTS),
    ...flowRenderOptions(flow),
  });
  return laid.pages[0]!.commands.filter((c): c is BorderItem => c.type === 'border');
}

/** Where a rule's ink lies, from its box and width (a vertical's x, a horizontal's y). */
function ink(b: BorderItem): { x0: number; x1: number; y0: number; y1: number } {
  const half = b.borderSizePt / 2;
  if (b.side === 'left' || b.side === 'right') {
    const x = b.side === 'left' ? b.x : b.x + b.width;
    return { x0: x - half, x1: x + half, y0: b.y, y1: b.y + b.height };
  }
  const y = b.side === 'top' ? b.y : b.y + b.height;
  return { x0: b.x, x1: b.x + b.width, y0: y - half, y1: y + half };
}

const ofColor = (all: ReadonlyArray<BorderItem>, color: string) =>
  all.filter((b) => b.borderColorHex === color);

describe('where a Word table’s rules end', () => {
  it('ends a thick top and bottom at the outer edges of the side rules', () => {
    const all = rules(docx(48, 4, 48));
    const left = ink(ofColor(all, LEFT)[0]!);
    const right = ink(ofColor(all, RIGHT)[0]!);
    for (const color of [TOP, BOTTOM]) {
      const parts = ofColor(all, color).map(ink);
      expect(Math.min(...parts.map((p) => p.x0))).toBeCloseTo(left.x0, 2);
      expect(Math.max(...parts.map((p) => p.x1))).toBeCloseTo(right.x1, 2);
    }
    // …square, stopping where its box does.
    expect(all.every((b) => b.exactEnds === true)).toBe(true);
  });

  it('ends them at the table’s edge where no side rule stands', () => {
    const all = rules(docx(48, 0, 48));
    const inside = ink(ofColor(all, INSIDE).find((b) => b.side === 'top')!);
    const top = ofColor(all, TOP).map(ink);
    expect(Math.min(...top.map((p) => p.x0))).toBeCloseTo(inside.x0, 2);
  });

  it('runs a vertical from the foot of the top to the head of the bottom', () => {
    const all = rules(docx(48, 4, 48));
    const top = ink(ofColor(all, TOP)[0]!);
    const bottom = ink(ofColor(all, BOTTOM)[0]!);
    const left = ofColor(all, LEFT).map(ink);
    expect(left[0]!.y0).toBeCloseTo(top.y1, 2);
    expect(left[left.length - 1]!.y1).toBeCloseTo(bottom.y0, 2);
    // …and stops at the foot of a rule inside the table as heavy as it is.
    const insideH = ink(ofColor(all, INSIDE).find((b) => b.side === 'top')!);
    expect(left[1]!.y0).toBeCloseTo(insideH.y1, 2);
  });

  it('runs a vertical heavier than the rule it crosses inside the table through it', () => {
    const all = rules(docx(4, 48, 4));
    const top = ink(ofColor(all, TOP)[0]!);
    const insideH = ink(ofColor(all, INSIDE).find((b) => b.side === 'top')!);
    const left = ofColor(all, LEFT).map(ink);
    // The table's top still owns the corner, over the 6 pt side…
    expect(left[0]!.y0).toBeCloseTo(top.y1, 2);
    expect(Math.min(...ofColor(all, TOP).map((b) => ink(b).x0))).toBeCloseTo(left[0]!.x0, 2);
    // …but the side runs through the 0.5 pt rule between the rows.
    expect(left[1]!.y0).toBeCloseTo(insideH.y0, 2);
  });

  it('closes the corners of a box around one cell inside the table', () => {
    // Only the second cell of the first row is boxed, in 3 pt rules: its top
    // reaches over the verticals at both its ends, which stop at its foot.
    const box = ['top', 'left', 'bottom', 'right'].map((s) => rule(s, 24, TOP)).join('');
    const cell = (t: string, own = ''): string =>
      `<w:tc><w:tcPr><w:tcW w:w="2880" w:type="dxa"/>${own}</w:tcPr><w:p><w:r><w:t>${t}</w:t></w:r></w:p></w:tc>`;
    const bytes = buildDocxFromBody(
      '<w:tbl><w:tblPr><w:tblW w:w="8640" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr>' +
        '<w:tblGrid><w:gridCol w:w="2880"/><w:gridCol w:w="2880"/><w:gridCol w:w="2880"/></w:tblGrid>' +
        `<w:tr>${cell('a')}${cell('b', `<w:tcBorders>${box}</w:tcBorders>`)}${cell('c')}</w:tr>` +
        `<w:tr>${cell('d')}${cell('e')}${cell('f')}</w:tr></w:tbl>` +
        '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/>' +
        '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr>',
    );
    const all = rules(bytes);
    // The box's top, and its bottom drawn as the top of the cell under it.
    const [top, under] = all.filter((b) => b.side === 'top').map(ink);
    const verticals = all.filter((b) => b.side === 'left' || b.side === 'right').map(ink);
    expect(verticals).toHaveLength(2);
    const x0 = Math.min(...verticals.map((v) => v.x0));
    const x1 = Math.max(...verticals.map((v) => v.x1));
    for (const h of [top!, under!]) {
      expect(h.x0).toBeCloseTo(x0, 2);
      expect(h.x1).toBeCloseTo(x1, 2);
    }
    for (const v of verticals) expect(v.y0).toBeCloseTo(top!.y1, 2);
  });

  it('strokes those rules with square ends that stop at the box', async () => {
    const pdf = await Ream.parse(docx(48, 4, 48)).convert('pdf', { fonts: FONTS });
    const file = PdfFile.parse(pdf);
    const content = new TextDecoder('latin1').decode(file.pageContent(file.pages()[0]!));
    expect(content).toContain('[] 0 d 0 J');
  });
});
