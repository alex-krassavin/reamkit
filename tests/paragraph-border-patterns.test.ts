import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import type { BorderItem, PageItem, ShapeItem, TextLineItem } from '@/layout/page-doc';
import { flowRenderOptions } from '@/core/converter/project';
import { Ream } from '@/core/converter/ream';
import { FontRegistry } from '@/core/font';
import { layoutStyledDocument } from '@/layout/styled-layout';
import { ruleDashPhase } from '@/layout/line-paint';
import { PdfFile } from '@/pdf-reader/document';
import {
  stBorderPartColors,
  stBorderParts,
  stBorderStrokes,
  stBorderStrokesDepth,
} from '@/word/st-border';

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

function lay(val: string, sz: number, pPr = ''): ReadonlyArray<PageItem> {
  const flow = Ream.parse(
    buildDocxFromBody(p('Above') + p('Boxed', box(val, sz) + pPr) + SECT),
  ).flow;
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
  });

  it('shades a colour as Word does, its light, middle and dark lines', () => {
    // Our probes sp e0–eC, each line of each colour read from Word's PDF:
    // within one step of 255, the middle line at times one under Word's.
    const WORD: ReadonlyArray<readonly [string, string, string, string]> = [
      ['FF0000', 'FF0000', '6B0000', '550000'],
      ['1F4E79', '317ABD', '122E47', '0E2336'],
      ['00B050', '06FF76', '007133', '005B29'],
      ['7030A0', '9B58CD', '4F226F', '431D5F'],
      ['FFFF99', 'FFFF99', 'E2E222', 'EEEE00'],
      ['FFCCCC', 'FFCCCC', 'FB3C3C', 'FF2222'],
      ['99CCFF', '99CCFF', '2282E2', '0077EE'],
      ['FF6666', 'FF6666', 'C80909', 'BB0000'],
      ['808080', '7F7F7F', '353535', '2A2A2A'],
      ['DDDDDD', 'DDDDDD', '929292', '888888'],
      ['333333', '888888', '3D3D3D', '333333'],
      ['404040', '6A6A6A', '202020', '151515'],
      ['0D0D0D', '616161', '1C1C1C', '0C0C0C'],
      ['330000', 'DD0000', '490000', '330000'],
      ['FFFFFF', 'FFFFFF', 'A0A0A0', '808080'],
    ];
    const channels = (hex: string): Array<number> =>
      [0, 2, 4].map((i) => parseInt(hex.slice(i, i + 2), 16));
    for (const [colour, ...word] of WORD) {
      const ours = stBorderPartColors('threeDEmboss', colour)!;
      ours.forEach((shade, k) => {
        const off = channels(shade).map((c, i) => Math.abs(c - channels(word[k]!)[i]!));
        expect(
          Math.max(...off),
          `${colour} line ${String(k)}: ${shade} for ${word[k]!}`,
        ).toBeLessThanOrEqual(1);
      });
    }
    // The engrave the other way round.
    expect(stBorderPartColors('threeDEngrave', 'FF0000')).toEqual(
      [...stBorderPartColors('threeDEmboss', 'FF0000')!].reverse(),
    );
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

  it('draws the engrave the other way round, and a coloured one in shades of its colour', () => {
    const engrave = rules(lay('threeDEngrave', 4), 'top').sort((a, b) => a.y - b.y);
    expect(engrave.map((r) => r.borderColorHex)).toEqual(['000000', '606060', 'C0C0C0']);
    const flow = Ream.parse(
      buildDocxFromBody(p('Boxed', box('threeDEmboss', 4).replace(/000000/g, 'FF0000')) + SECT),
    ).flow;
    const red = layoutStyledDocument(flow.body, {
      registry: FontRegistry.fromBytes(FONTS),
      ...flowRenderOptions(flow),
    }).pages[0]!.commands;
    // Word's FF0000, 6B0000 and 550000 (probe sp e0), each within a step.
    expect(rules(red, 'top').map((r) => r.borderColorHex)).toEqual(['FF0000', '6A0000', '550000']);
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

// §17.18.2 wave, doubleWave and dashDotStroked, as Word for Mac draws them
// (our probes sp d0–d2 at w:sz 2 to 48): in hairline strokes of 0.24 pt
// against the rule's inner edge, as deep as Word keeps them whatever their
// w:sz — 3, 5.25 and 3 pt, a wave of w:sz 12 3.75.
describe('a paragraph boxed in a pattern drawn in strokes', () => {
  const shapes = (items: ReadonlyArray<PageItem>): Array<ShapeItem> =>
    items.filter((c): c is ShapeItem => c.type === 'shape');
  /** Every point of a shape's path, y down. */
  const points = (sh: ShapeItem): Array<[number, number]> =>
    sh.shape.paths.flatMap((path) =>
      path.segments.flatMap((sg) =>
        sg.op === 'move' || sg.op === 'line' ? [[sg.x, sg.y] as [number, number]] : [],
      ),
    );
  const baseline = (items: ReadonlyArray<PageItem>): number =>
    items.find(
      (c): c is TextLineItem =>
        c.type === 'line' && c.line.tokens.some((t) => t.kind === 'text' && t.text === 'Boxed'),
    )!.baselineY;
  /** A shape's points' extent: left, right, top, foot. */
  const bounds = (sh: ShapeItem): [number, number, number, number] => {
    const q = points(sh);
    const xs = q.map((v) => v[0]);
    const ys = q.map((v) => v[1]);
    return [Math.min(...xs), Math.max(...xs), Math.min(...ys), Math.max(...ys)];
  };
  /** The box's top rule: its widest shape that stands highest. */
  const topOf = (items: ReadonlyArray<PageItem>): ShapeItem => {
    const all = shapes(items);
    const high = Math.min(...all.map((sh) => bounds(sh)[2]));
    return all
      .filter((sh) => bounds(sh)[2] - high < 1)
      .reduce((a, b) => (bounds(b)[1] - bounds(b)[0] > bounds(a)[1] - bounds(a)[0] ? b : a));
  };
  const mod = (v: number, n: number): number => ((v % n) + n) % n;
  const round2 = (v: number): number => Math.round(v * 100) / 100;

  it('knows the patterns and keeps their depth whatever their w:sz', () => {
    expect(stBorderStrokes('wave')).toBe('wave');
    expect(stBorderStrokes('dashDotStroked')).toBe('dashDotStroked');
    expect(stBorderStrokes('double')).toBeUndefined();
    expect([2, 4, 24, 48].map((sz) => stBorderStrokesDepth('wave', sz))).toEqual([3, 3, 3, 3]);
    expect(stBorderStrokesDepth('wave', 12)).toBe(3.75);
    expect(stBorderStrokesDepth('doubleWave', 4)).toBe(5.25);
    expect(stBorderStrokesDepth('dashDotStroked', 48)).toBe(3);
    // A wave of w:sz 4 keeps the text as far down as a 3 pt single rule, a
    // doubleWave 2.25 pt further.
    expect(baseline(lay('wave', 4)) - baseline(lay('single', 24))).toBeCloseTo(0, 6);
    expect(baseline(lay('doubleWave', 48)) - baseline(lay('single', 24))).toBeCloseTo(2.25, 6);
  });

  it('draws a wave as a zigzag 2.64 pt high against the inner edge, on every side', () => {
    const items = lay('wave', 4);
    expect(items.some((c) => c.type === 'border')).toBe(false);
    const drawn = shapes(items);
    // The four rules, and each corner once more.
    expect(drawn).toHaveLength(8);
    for (const sh of drawn)
      expect(sh.shape.stroke).toMatchObject({ widthPt: 0.24, colorHex: '000000' });
    // The top rule: its zigzag stands from 3 pt above the text's band's top
    // to it, less the sliver Word leaves outside.
    const top = topOf(items);
    const ys = points(top).map((q) => q[1]);
    expect(Math.max(...ys) - Math.min(...ys)).toBeCloseTo(2.64, 6);
    // Its flanks are 45°, its flats a dot: a crest every 5.76 pt.
    const crest = Math.min(...ys);
    const crests = points(top)
      .filter((q) => Math.abs(q[1] - crest) < 1e-9)
      .map((q) => q[0]);
    expect(crests[2]! - crests[0]!).toBeCloseTo(5.76, 6);
    expect(crests[1]! - crests[0]!).toBeCloseTo(0.24, 6);
  });

  it('draws a doubleWave as two zigzags 2.4 pt apart, and dashDotStroked as hatching rising to the right', () => {
    const wave = topOf(lay('doubleWave', 4));
    const ys = points(wave).map((q) => q[1]);
    expect(Math.max(...ys) - Math.min(...ys)).toBeCloseTo(2.16 + 2.4, 6);
    const hatched = shapes(lay('dashDotStroked', 4));
    expect(hatched).toHaveLength(8);
    for (const sh of hatched)
      for (const path of sh.shape.paths) {
        const seg = path.segments;
        for (let i = 0; i + 1 < seg.length; i += 2) {
          const a = seg[i]!;
          const b = seg[i + 1]!;
          if (a.op !== 'move' || b.op !== 'line') continue;
          // x + y the same at both ends: a 45° stroke rising to the right.
          expect(a.x + a.y).toBeCloseTo(b.x + b.y, 6);
          expect(b.x).toBeGreaterThan(a.x);
        }
      }
  });

  it('lays each pattern on one lattice for the page, wherever the box stands', () => {
    // Word starts a period 0.12 pt, half a dot, plus whole periods from the
    // page's left edge (tp t5–t7, sp d0–d2): a box 5 pt further right has
    // its zigzag's crests and its hatching where the other's are. We started
    // each rule's pattern at its own end.
    for (const pPr of ['', '<w:ind w:left="100"/>']) {
      const wave = topOf(lay('wave', 4, pPr));
      const crest = bounds(wave)[2];
      const crests = points(wave)
        .filter((q) => Math.abs(q[1] - crest) < 1e-9)
        .map((q) => q[0]);
      expect(crests.length).toBeGreaterThan(4);
      // A crest's flat runs from 0.12 + 2.64 to a dot on from a period's start.
      for (const x of crests) expect(mod(x - 0.12 - 2.64 + 1e-6, 5.76)).toBeLessThan(0.24 + 2e-6);
      const hatch = topOf(lay('dashDotStroked', 4, pPr));
      const edge = bounds(hatch)[2];
      // A stroke x + y = c every 5.76 pt from 0.72 pt before the corner of a
      // period nearest the page's top left: 0.72 pt apart five times, then
      // 1.44 pt on and 1.44 pt again.
      const at = new Set(
        points(hatch).map((q) => Math.round(mod(q[0] + q[1] - edge - 0.12, 5.76) * 100) / 100),
      );
      for (const c of at) expect([0, 0.72, 1.44, 2.16, 3.6, 5.04, 5.76]).toContain(c);
    }
  });

  it('draws a doubleWave a dot short of every period, a period every 5.04 pt', () => {
    // sp d1, tp t6: 4.8 pt of zigzag and a dot left blank. We repeated it
    // every 4.8 pt.
    const wave = topOf(lay('doubleWave', 4));
    const crest = bounds(wave)[2];
    const crests = points(wave)
      .filter((q) => Math.abs(q[1] - crest) < 1e-9)
      .map((q) => q[0]);
    expect(crests[3]! - crests[1]!).toBeCloseTo(5.04, 6);
    // Each period after the first starts anew, a dot on from where the last
    // one ended.
    const seg = wave.shape.paths[0]!.segments;
    const gaps = seg.flatMap((sg, i) =>
      i > 0 && sg.op === 'move' && seg[i - 1]!.op === 'line'
        ? [sg.x - (seg[i - 1] as { x: number }).x]
        : [],
    );
    expect(gaps.length).toBeGreaterThan(4);
    for (const g of gaps.slice(0, 4)) expect(g).toBeCloseTo(0.24, 6);
  });

  it('gives its top corners to the sides and its foot’s to the bottom, each painted twice', () => {
    // sp d2: each side runs up through the top's band and the top stops at
    // the sides' inner edges; the bottom runs the whole width; Word paints
    // every corner's square a second time. Our top ran over the sides.
    const items = lay('dashDotStroked', 4);
    const all = shapes(items).map(bounds);
    const left = Math.min(...all.map((b) => b[0]));
    const right = Math.max(...all.map((b) => b[1]));
    const top = Math.min(...all.map((b) => b[2]));
    const foot = Math.max(...all.map((b) => b[3]));
    // The hatching stands 0.12 pt in from its band's outer edge.
    const near = (a: number, b: number): boolean => Math.abs(a - b) < 0.2;
    const tall = all.filter((b) => b[3] - b[2] > 10);
    const wide = all.filter((b) => b[1] - b[0] > 10);
    const corners = all.filter((b) => b[1] - b[0] <= 3 && b[3] - b[2] <= 3);
    // Both sides reach the box's top.
    expect(tall).toHaveLength(2);
    for (const b of tall) expect(b[2]).toBeCloseTo(top, 6);
    // The top runs between the sides' inner edges, the bottom from side to
    // side. Down a side the hatching lies half a dot right of its band (sp
    // d2: Word's left side 63.96 to 66.84 in a band 63.84 to 66.72).
    const head = wide.find((b) => near(b[2], top))!;
    expect(head[0]).toBeCloseTo(Math.min(...tall.map((b) => b[1])) - 0.12, 6);
    expect(head[1]).toBeCloseTo(Math.max(...tall.map((b) => b[0])) - 0.12, 6);
    // The bottom runs from band edge to band edge: to the right side's outer
    // edge, half a dot short of its hatching.
    const base = wide.find((b) => near(b[3], foot))!;
    expect(base[0]).toBeCloseTo(left, 6);
    expect(base[1]).toBeCloseTo(right - 0.12, 6);
    // Four squares more, one at each corner.
    expect(corners).toHaveLength(4);
    expect(corners.filter((b) => near(b[2], top))).toHaveLength(2);
    expect(corners.filter((b) => near(b[3], foot))).toHaveLength(2);
  });

  it('stands its sides where Word does, on whole dots of its grid', () => {
    // sp d0–d2, text from 72 to 540, w:space 4: Word draws each side's inner
    // edge 1.44 pt and 3.84 out (1.5 and 4 cut to whole dots: wholeDots), its
    // band whole dots deep, and every pattern from the band's left edge, half
    // a dot in — a right side's double wave with no dot spare at its inner
    // edge, the hatching past its band's right edge by that half dot. Our
    // sides stood 1.5 and 4 pt out, 0.22 pt too far, and the right side's
    // double wave and hatching another 0.24 and 0.1 out.
    const sides = (val: string): Array<[number, number]> => {
      const tall = shapes(lay(val, 4))
        .map(bounds)
        .filter((b) => b[3] - b[2] > 10)
        .sort((a, b) => a[0] - b[0]);
      return [tall[0]!, tall.at(-1)!].map((b) => [round2(b[0]), round2(b[1])]);
    };
    expect(sides('wave')).toEqual([
      [63.96, 66.6],
      [545.4, 548.04],
    ]);
    expect(sides('doubleWave')).toEqual([
      [61.8, 66.36],
      [545.4, 549.96],
    ]);
    expect(sides('dashDotStroked')).toEqual([
      [63.96, 66.84],
      [545.4, 548.28],
    ]);
  });

  it('draws a rule between paragraphs in strokes too', () => {
    // Under a single top rule, which makes the two paragraphs a box.
    const between = (val: string): string =>
      '<w:pBdr><w:top w:val="single" w:sz="4" w:space="1" w:color="000000"/>' +
      `<w:between w:val="${val}" w:sz="4" w:space="1" w:color="000000"/></w:pBdr>`;
    const flow = Ream.parse(
      buildDocxFromBody(p('One', between('wave')) + p('Two', between('wave')) + SECT),
    ).flow;
    const items = layoutStyledDocument(flow.body, {
      registry: FontRegistry.fromBytes(FONTS),
      ...flowRenderOptions(flow),
    }).pages[0]!.commands;
    expect(shapes(items)).toHaveLength(1);
    expect(items.filter((c) => c.type === 'border')).toHaveLength(1);
  });
});

// §17.18.2 dashed, dotted, dashSmallGap, dotDash and dotDotDash, as Word for Mac
// draws them round a paragraph (our probe dash f0–f4, each at w:sz 2 to 48):
// dashes and gaps in widths of the rule, counted from the page's left edge
// across and its top down, the gaps painted white (g0, g1: white over a cell's
// yellow), and the top corners left to the side rules.
describe('a paragraph boxed in a dashed pattern', () => {
  const side = (items: ReadonlyArray<PageItem>, s: BorderItem['side']): BorderItem =>
    rules(items, s)[0]!;

  it('grows its dashes with the rule, on every side', () => {
    const cases: ReadonlyArray<[string, number, ReadonlyArray<number>]> = [
      ['dashed', 48, [24, 24]],
      ['dashed', 4, [2, 2]],
      ['dotted', 48, [6, 6]],
      ['dashSmallGap', 48, [24, 6]],
      ['dotDash', 16, [14, 6, 6, 6]],
      ['dotDotDash', 16, [12, 4, 4, 4, 4, 4]],
    ];
    for (const [val, sz, dash] of cases) {
      const items = lay(val, sz);
      for (const s of ['top', 'left', 'bottom', 'right'] as const) {
        const r = side(items, s);
        expect(r.dashPt, `${val} ${String(sz)} ${s}`).toEqual(dash);
        expect(r.gapColorHex).toBe('FFFFFF');
      }
    }
  });

  it('counts them from the edges of the page, and leaves the top corners to the sides', () => {
    const items = lay('dashed', 48);
    const [top, left, bottom, right] = (['top', 'left', 'bottom', 'right'] as const).map((s) =>
      side(items, s),
    );
    // Each rule is drawn along its middle: 3 pt in from its outer edge.
    expect(top!.x).toBeCloseTo(left!.x + 3, 6);
    expect(top!.x + top!.width).toBeCloseTo(right!.x - 3, 6);
    expect(left!.y).toBeCloseTo(top!.y - 3, 6);
    expect(right!.y).toBeCloseTo(top!.y - 3, 6);
    expect(left!.y + left!.height).toBeCloseTo(bottom!.y - 3, 6);
    expect(bottom!.x).toBeCloseTo(left!.x - 3, 6);
    expect(bottom!.x + bottom!.width).toBeCloseTo(right!.x + 3, 6);
    expect(ruleDashPhase(top!)).toBeCloseTo(top!.x % 48, 6);
    expect(ruleDashPhase(left!)).toBeCloseTo(left!.y % 48, 6);
  });

  it('strokes them so in the PDF and the SVG, over their gaps in white', async () => {
    const docx = buildDocxFromBody(p('Above') + p('Boxed', box('dashed', 48)) + SECT);
    const pdf = await Ream.parse(docx).convert('pdf', { fonts: FONTS });
    const file = PdfFile.parse(pdf);
    const content = new TextDecoder('latin1').decode(file.pageContent(file.pages()[0]!));
    expect(content).toMatch(/\[24 24\] [\d.]+ d 0 J/);
    expect(content).toContain('1 1 1 RG');
    const svg = new TextDecoder().decode(await Ream.parse(docx).convert('svg', { fonts: FONTS }));
    expect(svg).toContain('stroke="#FFFFFF"');
    expect(svg).toMatch(/stroke-dasharray="24 24" stroke-dashoffset="[\d.]+"/);
  });
});
