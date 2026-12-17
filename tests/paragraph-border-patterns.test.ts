import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import type { BorderItem, PageItem, TextLineItem } from '@/layout/page-doc';
import { flowRenderOptions } from '@/core/converter/project';
import { Ream } from '@/core/converter/ream';
import { FontRegistry } from '@/core/font';
import { layoutStyledDocument } from '@/layout/styled-layout';
import { stBorderPartColors, stBorderParts } from '@/word/st-border';

// §17.18.2 — a paragraph boxed in a compound pattern, as Word for Mac draws it
// (our probes of each pattern at w:sz 4, 12 and 24, space 4, every side of the
// box measured in its PDF): line by line, its w:sz line `w` paired with lines
// and gaps the pattern sets, the first of them over or left of the rest on
// every side, and the rings of lines meeting at the corners. The text keeps
// the whole depth of the pattern and its w:space off it.

const FONTS = {
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
};

const SECT =
  '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>';
const p = (text: string, pPr = ''): string =>
  `<w:p><w:pPr><w:spacing w:before="0" w:after="0"/>${pPr}</w:pPr><w:r><w:t>${text}</w:t></w:r></w:p>`;
const box = (val: string, sz: number): string =>
  '<w:pBdr>' +
  ['top', 'left', 'bottom', 'right']
    .map((s) => `<w:${s} w:val="${val}" w:sz="${String(sz)}" w:space="4" w:color="000000"/>`)
    .join('') +
  '</w:pBdr>';

function lay(val: string, sz: number): ReadonlyArray<PageItem> {
  const flow = Ream.parse(buildDocxFromBody(p('Above') + p('Boxed', box(val, sz)) + SECT)).flow;
  return layoutStyledDocument(flow.body, {
    registry: FontRegistry.fromBytes(FONTS),
    ...flowRenderOptions(flow),
  }).pages[0]!.commands;
}

const rules = (items: ReadonlyArray<PageItem>, side: BorderItem['side']): Array<BorderItem> =>
  items.filter((c): c is BorderItem => c.type === 'border' && c.side === side);

/** A side's lines across its depth: where each starts and how wide it is, from the top or left. */
function across(lines: ReadonlyArray<BorderItem>, vertical: boolean): Array<[number, number]> {
  const spans = lines
    .map((r) => {
      const mid = vertical ? r.x : r.y;
      return [mid - r.borderSizePt / 2, r.borderSizePt] as [number, number];
    })
    .sort((a, b) => a[0] - b[0]);
  const start = spans[0]![0];
  return spans.map(([at, w]) => [at - start, w]);
}

describe('stBorderParts', () => {
  it('gives each compound pattern its lines and gaps from the top or left', () => {
    expect(stBorderParts('thinThickSmallGap', 24)).toEqual([3, 0.75, 0.75]);
    expect(stBorderParts('thickThinSmallGap', 4)).toEqual([0.75, 0.75, 0.5]);
    expect(stBorderParts('thinThickMediumGap', 12)).toEqual([1.5, 0.75, 0.75]);
    expect(stBorderParts('thinThickLargeGap', 24)).toEqual([1.5, 3, 0.75]);
    expect(stBorderParts('thinThickThinLargeGap', 4)).toEqual([0.75, 0.5, 1.5, 0.5, 0.75]);
    expect(stBorderParts('triple', 4)).toEqual([0.5, 0.5, 0.5, 0.5, 0.5]);
    expect(stBorderParts('double', 4)).toBeUndefined();
    expect(stBorderParts('single', 4)).toBeUndefined();
  });
});

describe('a paragraph boxed in a compound pattern', () => {
  it('draws thinThickSmallGap as its w:sz line outside on the top and left, inside on the bottom and right', () => {
    const items = lay('thinThickSmallGap', 24);
    for (const side of ['top', 'bottom'] as const) {
      expect(across(rules(items, side), false)).toEqual([
        [0, 3],
        [3.75, 0.75],
      ]);
    }
    for (const side of ['left', 'right'] as const) {
      expect(across(rules(items, side), true)).toEqual([
        [0, 3],
        [3.75, 0.75],
      ]);
    }
    // The w:sz line is the outer one on the top, the inner one on the bottom.
    const top = rules(items, 'top').sort((a, b) => a.y - b.y);
    const bottom = rules(items, 'bottom').sort((a, b) => a.y - b.y);
    expect(top[0]!.borderSizePt).toBe(3);
    expect(bottom[0]!.borderSizePt).toBe(3);
  });

  it('draws a triple as three lines a line apart', () => {
    const items = lay('triple', 12);
    expect(across(rules(items, 'left'), true)).toEqual([
      [0, 1.5],
      [3, 1.5],
      [6, 1.5],
    ]);
  });

  it('meets the lines of the sides beside it at the corners', () => {
    const items = lay('thinThickThinLargeGap', 24);
    const top = rules(items, 'top').sort((a, b) => a.y - b.y);
    const left = rules(items, 'left').sort((a, b) => a.x - b.x);
    // Ring k: the top's k-th line from the outside runs from the left's k-th
    // line's outer edge, and the left's k-th from the top's.
    for (let k = 0; k < 3; k++) {
      expect(top[k]!.x).toBeCloseTo(left[k]!.x - left[k]!.borderSizePt / 2, 6);
      expect(left[k]!.y).toBeCloseTo(top[k]!.y - top[k]!.borderSizePt / 2, 6);
    }
  });

  it('draws a double in rings too, its inner lines meeting at the corners', () => {
    // A double of w:sz 6 is 2.25 pt deep: two 0.75 pt lines 0.75 pt apart.
    const items = lay('double', 6);
    const top = rules(items, 'top').sort((a, b) => a.y - b.y);
    const left = rules(items, 'left').sort((a, b) => a.x - b.x);
    expect(top.map((r) => r.borderSizePt)).toEqual([0.75, 0.75]);
    expect(across(left, true)).toEqual([
      [0, 0.75],
      [1.5, 0.75],
    ]);
    // The inner line runs between the side rules' inner lines, not across their gap.
    expect(top[1]!.x - top[0]!.x).toBeCloseTo(1.5, 6);
    expect(top[0]!.width - top[1]!.width).toBeCloseTo(3, 6);
    expect(top[1]!.x).toBeCloseTo(left[1]!.x - 0.375, 6);
  });

  it('keeps the text the whole depth of the pattern and its w:space under the top', () => {
    const baseline = (items: ReadonlyArray<PageItem>): number => {
      const line = items.find(
        (c): c is TextLineItem =>
          c.type === 'line' && c.line.tokens.some((t) => t.kind === 'text' && t.text === 'Boxed'),
      );
      return line!.baselineY;
    };
    const single = lay('single', 24);
    const compound = lay('thinThickSmallGap', 24);
    // 4.5 pt of pattern pushes the text 1.5 pt further down than a 3 pt single rule.
    expect(baseline(compound) - baseline(single)).toBeCloseTo(1.5, 6);
  });
});

// §17.18.2 threeDEmboss and threeDEngrave, as Word for Mac draws them (our
// probes sp d3/d4 at w:sz 2 to 48, e0–e3 in colour and auto): three lines and
// no gaps, 0.75 pt (1.5 pt from w:sz 24) about the w:sz line, light grey, mid
// grey and black from the top or left on the emboss, the reverse on the
// engrave; the top's and bottom's lines over the sides' at the corners.
describe('a paragraph boxed in a 3-D pattern', () => {
  it('gives it three lines with no gaps between them, 1.5 pt ones from w:sz 24', () => {
    expect(stBorderParts('threeDEmboss', 4)).toEqual([0.75, 0, 0.5, 0, 0.75]);
    expect(stBorderParts('threeDEngrave', 18)).toEqual([0.75, 0, 2.25, 0, 0.75]);
    expect(stBorderParts('threeDEmboss', 24)).toEqual([1.5, 0, 3, 0, 1.5]);
    expect(stBorderPartColors('threeDEmboss', undefined)).toEqual(['C0C0C0', '606060', '000000']);
    expect(stBorderPartColors('threeDEngrave', '000000')).toEqual(['000000', '606060', 'C0C0C0']);
    expect(stBorderPartColors('threeDEmboss', 'FF0000')).toBeUndefined();
  });

  it('draws the emboss light outside on the top and left, inside on the bottom and right', () => {
    const items = lay('threeDEmboss', 12);
    const colours = (side: BorderItem['side'], vertical: boolean): Array<string> =>
      rules(items, side)
        .sort((a, b) => (vertical ? a.x - b.x : a.y - b.y))
        .map((r) => r.borderColorHex);
    for (const [side, vertical] of [
      ['top', false],
      ['left', true],
      ['bottom', false],
      ['right', true],
    ] as const)
      expect(colours(side, vertical)).toEqual(['C0C0C0', '606060', '000000']);
    // 0.75 + 1.5 + 0.75, no gaps.
    expect(across(rules(items, 'top'), false)).toEqual([
      [0, 0.75],
      [0.75, 1.5],
      [2.25, 0.75],
    ]);
    // The top's and bottom's lines are painted after the sides', so over them at the corners.
    const order = items.filter((c): c is BorderItem => c.type === 'border').map((c) => c.side);
    expect(order.lastIndexOf('left')).toBeLessThan(order.indexOf('top'));
    expect(order.lastIndexOf('right')).toBeLessThan(order.indexOf('bottom'));
  });

  it('draws the engrave the other way round, and a coloured one in its colour', () => {
    const engrave = rules(lay('threeDEngrave', 4), 'top').sort((a, b) => a.y - b.y);
    expect(engrave.map((r) => r.borderColorHex)).toEqual(['000000', '606060', 'C0C0C0']);
    const flow = Ream.parse(
      buildDocxFromBody(p('Boxed', box('threeDEmboss', 4).replace(/000000/g, 'FF0000')) + SECT),
    ).flow;
    const red = layoutStyledDocument(flow.body, {
      registry: FontRegistry.fromBytes(FONTS),
      ...flowRenderOptions(flow),
    }).pages[0]!.commands;
    expect(rules(red, 'top').map((r) => r.borderColorHex)).toEqual(['FF0000', 'FF0000', 'FF0000']);
  });

  it('keeps the text the whole depth of the pattern under the top', () => {
    const baseline = (items: ReadonlyArray<PageItem>): number =>
      items.find(
        (c): c is TextLineItem =>
          c.type === 'line' && c.line.tokens.some((t) => t.kind === 'text' && t.text === 'Boxed'),
      )!.baselineY;
    // w:sz 4: 2 pt deep where a single rule of w:sz 4 is 0.5; w:sz 24: 6 pt where it is 3.
    expect(baseline(lay('threeDEmboss', 4)) - baseline(lay('single', 4))).toBeCloseTo(1.5, 6);
    expect(baseline(lay('threeDEngrave', 24)) - baseline(lay('single', 24))).toBeCloseTo(3, 6);
  });
});
