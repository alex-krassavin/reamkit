import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildDoc } from './fixtures/build-doc';
import { buildDocxFromBody } from './fixtures/build-docx';
import type { BodyElement } from '@/core/document-model';
import type { FlowDoc } from '@/core/ir/flow';
import type { ShapeItem } from '@/layout/page-doc';
import { flowRenderOptions } from '@/core/converter/project';
import { FontRegistry } from '@/core/font';
import { OpcPackage } from '@/core/opc/package';
import { writeHtml } from '@/html/html-writer';
import { layoutStyledDocument } from '@/layout/styled-layout';
import { readDoc } from '@/word/doc/doc-reader';
import { writeDocx } from '@/word/docx-writer';
import { readDocx } from '@/word/docx-reader';

// §17.18.2 — a table's, a cell's and a page's rule in one of the special
// patterns. Word for Mac draws them as it draws a paragraph's (our probes tp:
// 2x2 tables in each pattern at w:sz 4, 12 and 24, every piece of its PDF's
// fills measured): a compound or 3-D rule line by line, as deep as its lines
// and gaps, in boxes — the line nearest each cell boxes it, the outermost
// rings the table, a middle one is a grid through the rest — and a wave or a
// hatched rule in strokes. We read a table's compound rules as a double three
// times its w:sz deep, drew every line of one the length of its cell, crossing
// the others, a 3-D rule in its colour alone and a wave as a solid rule.

const FONTS = {
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
};
const SECT =
  '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>';
const CM = '\u0007';

const cell = (text: string): string =>
  `<w:tc><w:tcPr><w:tcW w:w="2880" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:tc>`;
const tableOf = (val: string, sz: number): Uint8Array => {
  const side = (s: string): string =>
    `<w:${s} w:val="${val}" w:sz="${String(sz)}" w:color="auto"/>`;
  return buildDocxFromBody(
    '<w:tbl><w:tblPr><w:tblW w:w="5760" w:type="dxa"/><w:tblLayout w:type="fixed"/>' +
      `<w:tblBorders>${['top', 'left', 'bottom', 'right', 'insideH', 'insideV'].map(side).join('')}</w:tblBorders>` +
      '</w:tblPr><w:tblGrid><w:gridCol w:w="2880"/><w:gridCol w:w="2880"/></w:tblGrid>' +
      `<w:tr>${cell('A1')}${cell('B1')}</w:tr><w:tr>${cell('A2')}${cell('B2')}</w:tr></w:tbl>` +
      '<w:p><w:r><w:t>After</w:t></w:r></w:p>' +
      SECT,
  );
};
const tableIn = (body: ReadonlyArray<BodyElement>) => body.find((el) => el.kind === 'table')?.table;

interface Rule {
  readonly across: boolean;
  readonly at: number;
  readonly from: number;
  readonly to: number;
  readonly width: number;
  readonly colorHex: string;
}

/** Every rule a page draws, as a line: across or down, where, from, to. */
function rulesOf(doc: FlowDoc): Array<Rule> {
  const commands = layoutStyledDocument(doc.body, {
    registry: FontRegistry.fromBytes(FONTS),
    ...flowRenderOptions(doc),
  }).pages[0]!.commands as unknown as ReadonlyArray<{
    type: string;
    side?: string;
    x: number;
    y: number;
    width: number;
    height: number;
    borderSizePt: number;
    borderColorHex: string;
  }>;
  return commands
    .filter((c) => c.type === 'border')
    .map((c) => {
      const across = c.side === 'top' || c.side === 'bottom';
      const at =
        c.side === 'top'
          ? c.y
          : c.side === 'bottom'
            ? c.y + c.height
            : c.side === 'left'
              ? c.x
              : c.x + c.width;
      return {
        across,
        at,
        from: across ? c.x : c.y,
        to: across ? c.x + c.width : c.y + c.height,
        width: c.borderSizePt,
        colorHex: c.borderColorHex,
      };
    });
}

/** The stretches a line's pieces cover, joined where they touch. */
function cover(rules: ReadonlyArray<Rule>): Array<readonly [number, number]> {
  const spans = rules.map((r) => [r.from, r.to] as const).sort((a, b) => a[0] - b[0]);
  const out: Array<[number, number]> = [];
  for (const [a, b] of spans) {
    const last = out[out.length - 1];
    if (last && a <= last[1] + 0.01) last[1] = Math.max(last[1], b);
    else out.push([a, b]);
  }
  return out;
}

const near = (a: number, b: number): boolean => Math.abs(a - b) < 0.02;
const lineAt = (rules: ReadonlyArray<Rule>, across: boolean, at: number) =>
  rules.filter((r) => r.across === across && near(r.at, at));

describe('a table’s rule in a special pattern', () => {
  it('reads a compound pattern line by line, as deep as its lines and gaps', () => {
    const top = tableIn(readDocx(tableOf('triple', 4)).doc.body)?.properties.borders?.top;
    expect(top).toEqual({
      style: 'double',
      width: 2.5,
      parts: [0.5, 0.5, 0.5, 0.5, 0.5],
      spelled: { val: 'triple', sz: 4 },
    });
  });

  it('reads a 3-D pattern in its greys and a wave in strokes', () => {
    const emboss = tableIn(readDocx(tableOf('threeDEmboss', 24)).doc.body)?.properties.borders;
    expect(emboss?.insideH?.parts).toEqual([1.5, 0, 3, 0, 1.5]);
    expect(emboss?.insideH?.partColorsHex).toEqual(['C0C0C0', '606060', '000000']);
    const wave = tableIn(readDocx(tableOf('wave', 12)).doc.body)?.properties.borders;
    expect(wave?.insideV).toMatchObject({ style: 'single', strokes: 'wave' });
  });

  it('writes the pattern back as it was read', () => {
    const { doc } = readDocx(tableOf('thinThickLargeGap', 12));
    const xml = new TextDecoder().decode(
      OpcPackage.open(writeDocx(doc).bytes).getPart('word/document.xml'),
    );
    const borders = /<w:tblBorders>.*?<\/w:tblBorders>/.exec(xml)?.[0] ?? '';
    expect(borders).toContain('<w:top w:val="thinThickLargeGap" w:sz="12"');
    expect(borders).toContain('<w:insideV w:val="thinThickLargeGap" w:sz="12"');
  });

  it('reads a .doc cell’s Brc80 in a special pattern as the .docx cell rule', () => {
    for (const [val, brcType, sz] of [
      ['triple', 10, 4],
      ['thickThinLargeGap', 18, 12],
      ['threeDEmboss', 24, 24],
      ['wave', 20, 12],
    ] as const) {
      const doc = readDoc(
        buildDoc([{ text: `A${CM}B${CM}`, compressed: false }], {
          paraRuns: [
            { length: 2, inTable: true },
            {
              length: 2,
              inTable: true,
              rowEnd: true,
              cellEdgesTwips: [0, 2880, 5760],
              cellTc: [{ borders: { top: { widthEighthPt: sz, brcType, ico: 1 } } }, {}],
            },
          ],
        }),
      ).doc;
      const docx = readDocx(
        buildDocxFromBody(
          `<w:tbl><w:tblGrid><w:gridCol w:w="2880"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcBorders><w:top w:val="${val}" w:sz="${String(sz)}" w:color="000000"/></w:tcBorders></w:tcPr><w:p/></w:tc></w:tr></w:tbl><w:p/>${SECT}`,
        ),
      ).doc;
      const top = tableIn(doc.body)?.rows[0]?.cells[0]?.properties.borders?.top;
      expect(top).toEqual(tableIn(docx.body)?.rows[0]?.cells[0]?.properties.borders?.top);
      expect(top?.spelled).toEqual({ val, sz });
    }
  });

  it('boxes each cell in a triple’s innermost line, rings the table in its outermost and runs its middle as a grid', () => {
    // At w:sz 24 a triple is three 3 pt lines 3 pt apart, a 15 pt band.
    const rules = rulesOf(readDocx(tableOf('triple', 24)).doc);
    const across = rules.filter((r) => r.across);
    const down = rules.filter((r) => !r.across);
    const left = Math.min(...across.map((r) => r.from));
    const right = Math.max(...across.map((r) => r.to));
    const top = Math.min(...across.map((r) => r.at)) - 1.5;
    const foot = Math.max(...across.map((r) => r.at)) + 1.5;
    expect(right - left).toBeGreaterThan(280);
    const ys = [top + 1.5, top + 7.5, top + 13.5];
    for (const y of ys) {
      expect(lineAt(rules, true, y).every((r) => r.width === 3)).toBe(true);
    }
    // The ring, from the outer edge of the left rule to that of the right one.
    expect(cover(lineAt(rules, true, ys[0]!))).toEqual([[left, right]]);
    // The grid, to the middle lines of the rules at the table's sides.
    const grid = cover(lineAt(rules, true, ys[1]!));
    expect(grid.length).toBe(1);
    expect(grid[0]![0]).toBeCloseTo(left + 6, 2);
    expect(grid[0]![1]).toBeCloseTo(right - 6, 2);
    // The cells' boxes, each closed over the line nearest it of the rule
    // between them.
    const inner = [...new Set(down.map((r) => r.at))]
      .filter((x) => x > left + 20 && x < right - 20)
      .sort((a, b) => a - b);
    expect(inner.length).toBe(3);
    const boxes = cover(lineAt(rules, true, ys[2]!));
    expect(boxes.length).toBe(2);
    expect(boxes[0]![0]).toBeCloseTo(left + 12, 2);
    expect(boxes[0]![1]).toBeCloseTo(inner[0]! + 1.5, 2);
    expect(boxes[1]![0]).toBeCloseTo(inner[2]! - 1.5, 2);
    expect(boxes[1]![1]).toBeCloseTo(right - 12, 2);
    // The ring down the table's left side, top to foot.
    expect(cover(lineAt(rules, false, left + 1.5))).toEqual([[top, foot]]);
  });

  it('draws a 3-D rule in its three greys, a wave in strokes', () => {
    const emboss = rulesOf(readDocx(tableOf('threeDEmboss', 24)).doc);
    const colours = new Set(emboss.map((r) => r.colorHex));
    for (const grey of ['C0C0C0', '606060', '000000']) expect(colours).toContain(grey);
    const wave = readDocx(tableOf('wave', 12)).doc;
    const commands = layoutStyledDocument(wave.body, {
      registry: FontRegistry.fromBytes(FONTS),
      ...flowRenderOptions(wave),
    }).pages[0]!.commands;
    expect(commands.filter((c) => c.type === 'shape').length).toBeGreaterThan(0);
    expect(commands.filter((c) => c.type === 'border').length).toBe(0);
  });
});

// §17.18.2 — where a table's rules drawn in strokes meet, as Word for Mac
// draws them (our probes tp t5–t7, every piece read in the order Word paints
// it): the square two bands share is one rule's, the side's at the table's
// top corners, the top's at its T's, the foot's along it, the vertical's
// everywhere else; the other stops at its band. Word paints the table's
// corners twice. We ran the top and the foot through every square and
// stopped the verticals at the bands.
describe('a table’s rules drawn in strokes, where they meet', () => {
  const shapesOf = (val: string): Array<[number, number, number, number]> => {
    const doc = readDocx(tableOf(val, 4)).doc;
    return layoutStyledDocument(doc.body, {
      registry: FontRegistry.fromBytes(FONTS),
      ...flowRenderOptions(doc),
    })
      .pages[0]!.commands.filter((c): c is ShapeItem => c.type === 'shape')
      .map((sh) => {
        const q = sh.shape.paths.flatMap((path) =>
          path.segments.flatMap((sg) =>
            sg.op === 'move' || sg.op === 'line' ? [[sg.x, sg.y]] : [],
          ),
        );
        const xs = q.map((v) => v[0]!);
        const ys = q.map((v) => v[1]!);
        return [Math.min(...xs), Math.max(...xs), Math.min(...ys), Math.max(...ys)];
      });
  };

  it('lays each side from its grid line, half a dot in, on a band of whole dots', () => {
    // tp t5–t7: down every side, the table's left, the one between the
    // columns and its right, Word lays the pattern half a dot right of the
    // grid line, in a band cut to whole dots (a wave's 3 pt 2.88, a double
    // wave's 5.25 pt 5.04): a wave from 72.12 to 74.76, a double wave from
    // 72.12 to 76.68, the hatching from 72.12 to 75.00, and so from 216 and
    // 360. We laid them against the bands' inner edges: a wave's left and
    // middle sides 0.24 pt off their grid lines and its right 0.12, a double
    // wave's 0.33 and 0.36, the hatching's right side on its grid line.
    for (const [val, wide] of [
      ['wave', 2.64],
      ['doubleWave', 4.56],
      ['dashDotStroked', 2.88],
    ] as const) {
      const all = shapesOf(val);
      const top = Math.min(...all.map((b) => b[2]));
      const first = all
        .filter((b) => b[3] - b[2] > 10 && b[2] < top + 10)
        .sort((a, b) => a[0] - b[0]);
      expect(first).toHaveLength(3);
      const [side, inside, far] = [first[0]!, first[1]!, first[2]!];
      expect(inside[0] - side[0]).toBeCloseTo(144, 6);
      expect(far[0] - side[0]).toBeCloseTo(288, 6);
      for (const b of first) expect(b[1] - b[0]).toBeCloseTo(wide, 6);
    }
  });

  it('gives each square to the rule Word gives it, and paints the table’s corners twice', () => {
    const all = shapesOf('dashDotStroked');
    const top = Math.min(...all.map((b) => b[2]));
    const foot = Math.max(...all.map((b) => b[3]));
    // The hatching stands 0.12 pt in from its band's outer edge.
    const at = (a: number, b: number): boolean => Math.abs(a - b) < 0.2;
    const wide = all.filter((b) => b[1] - b[0] > 10);
    const tall = all.filter((b) => b[3] - b[2] > 10);
    const corners = all.filter((b) => b[1] - b[0] <= 3 && b[3] - b[2] <= 3);
    // The three verticals of the first row: the sides run up through the
    // top's band, the one inside the table starts under it.
    const first = tall.filter((b) => b[2] < top + 10).sort((a, b) => a[0] - b[0]);
    expect(first).toHaveLength(3);
    expect(first[0]![2]).toBeCloseTo(top, 6);
    expect(first[2]![2]).toBeCloseTo(top, 6);
    expect(first[1]![2]).toBeGreaterThan(top + 2.8);
    const [side, inside, far] = [first[0]!, first[1]!, first[2]!];
    // The top: from the left side's inner edge through the T, and on from
    // its far edge to the right side's inner edge — where the right side's
    // band starts, its hatching half a dot in from it (tp t7: Word's at
    // 360.12 by a band from 360).
    const heads = wide.filter((b) => at(b[2], top)).sort((a, b) => a[0] - b[0]);
    expect(heads).toHaveLength(2);
    expect(heads[0]![0]).toBeCloseTo(side[1], 6);
    expect(heads[0]![1]).toBeCloseTo(heads[1]![0], 6);
    expect(heads[1]![0]).toBeGreaterThan(inside[1] - 0.01);
    expect(heads[1]![1]).toBeCloseTo(far[0] - 0.12, 6);
    // The rule between the rows stops at every vertical's band.
    const middle = wide
      .filter((b) => !at(b[2], top) && !at(b[3], foot))
      .sort((a, b) => a[0] - b[0]);
    expect(middle).toHaveLength(2);
    expect(middle[0]![0]).toBeCloseTo(side[1], 6);
    expect(middle[0]![1]).toBeLessThan(inside[0] + 0.01);
    expect(middle[1]![0]).toBeGreaterThan(inside[1] - 0.01);
    expect(middle[1]![1]).toBeCloseTo(far[0] - 0.12, 6);
    // The foot runs from side to side, through its T once.
    const feet = wide.filter((b) => at(b[3], foot)).sort((a, b) => a[0] - b[0]);
    expect(feet).toHaveLength(2);
    expect(feet[0]![0]).toBeLessThan(side[0] + 0.01);
    expect(feet[0]![1]).toBeCloseTo(feet[1]![0], 6);
    expect(feet[1]![1]).toBeGreaterThan(far[1] - 0.01);
    // A square more at each of the table's corners.
    expect(corners).toHaveLength(4);
    expect(corners.filter((b) => at(b[2], top))).toHaveLength(2);
    expect(corners.filter((b) => at(b[3], foot))).toHaveLength(2);
  });
});

// §17.18.2 — a table ruled in doubles, or in rules of more than one line of
// different kinds, as Word for Mac draws it (our probes td: 3x3 tables, every
// piece of the fills measured). Each cell is boxed in the line nearest it and
// the crossings stay open; where two rules differ one runs through the other
// and the other stops at its band. We drew a double as two lines the length
// of each cell, through every other rule.
type Spec = readonly [string, number, string?];
const mixedTable = (
  outH: Spec,
  outV: Spec,
  inH: Spec,
  inV: Spec,
  sides: Record<string, Spec> = {},
): Uint8Array => {
  const of: Record<string, Spec> = {
    top: outH,
    bottom: outH,
    left: outV,
    right: outV,
    insideH: inH,
    insideV: inV,
    ...sides,
  };
  const side = (s: string): string => {
    const [val, sz, color] = of[s]!;
    return `<w:${s} w:val="${val}" w:sz="${String(sz)}" w:space="0" w:color="${color ?? '000000'}"/>`;
  };
  const row = (r: number): string =>
    `<w:tr>${['A', 'B', 'C'].map((c) => cell(`${c}${String(r)}`)).join('')}</w:tr>`;
  return buildDocxFromBody(
    '<w:tbl><w:tblPr><w:tblW w:w="8640" w:type="dxa"/><w:tblLayout w:type="fixed"/>' +
      `<w:tblBorders>${['top', 'left', 'bottom', 'right', 'insideH', 'insideV'].map(side).join('')}</w:tblBorders>` +
      '</w:tblPr><w:tblGrid><w:gridCol w:w="2880"/><w:gridCol w:w="2880"/><w:gridCol w:w="2880"/></w:tblGrid>' +
      `${row(1)}${row(2)}${row(3)}</w:tbl>` +
      '<w:p><w:r><w:t>After</w:t></w:r></w:p>' +
      SECT,
  );
};
/** The positions of a table's lines across (or down), top or left first. */
const linesOf = (rules: ReadonlyArray<Rule>, across: boolean): Array<number> =>
  [
    ...new Set(rules.filter((r) => r.across === across).map((r) => Math.round(r.at * 100) / 100)),
  ].sort((a, b) => a - b);

describe('a table’s double rule', () => {
  it('boxes each cell in a double’s inner line and leaves the crossings open', () => {
    const rules = rulesOf(
      readDocx(mixedTable(['double', 6], ['double', 6], ['double', 6], ['double', 6])).doc,
    );
    // Each line its own rule, a third of the double's 2.25 pt.
    expect(rules.every((r) => r.width === 0.75)).toBe(true);
    const ys = linesOf(rules, true);
    const xs = linesOf(rules, false);
    expect(ys.length).toBe(8);
    expect(xs.length).toBe(8);
    // The outer lines ring the table, one stretch each.
    expect(cover(lineAt(rules, true, ys[0]!)).length).toBe(1);
    expect(cover(lineAt(rules, false, xs[0]!)).length).toBe(1);
    // A line of the double between the first two rows is the side of three
    // boxes, broken where the doubles between the columns cross it…
    expect(cover(lineAt(rules, true, ys[2]!)).length).toBe(3);
    expect(cover(lineAt(rules, true, ys[3]!)).length).toBe(3);
    // …and a line between the first two columns breaks where those between
    // the rows cross it.
    expect(cover(lineAt(rules, false, xs[2]!)).length).toBe(3);
  });

  it('runs the heavier double through a lighter one inside the table', () => {
    // A double insideH of w:sz 12 (4.5 pt) and a double insideV of 4 (1.5 pt).
    const rules = rulesOf(
      readDocx(mixedTable(['single', 4], ['single', 4], ['double', 12], ['double', 4])).doc,
    );
    const ys = linesOf(rules, true).filter((y) => lineAt(rules, true, y)[0]!.width === 1.5);
    const all = linesOf(rules, false);
    // The doubles between the columns, not the single sides.
    const xs = all.slice(1, -1);
    expect(ys.length).toBe(4);
    expect(xs.length).toBe(4);
    for (const y of ys) expect(cover(lineAt(rules, true, y)).length).toBe(1);
    // The lighter stops at the heavier's band, over and under it.
    const down = cover(lineAt(rules, false, xs[0]!));
    expect(down.length).toBe(3);
    expect(down[1]![0] - down[0]![1]).toBeCloseTo(4.5, 2);
  });

  it('runs the table’s edge through an inside double of another weight', () => {
    // A double side of w:sz 12, doubles of 4 inside.
    const rules = rulesOf(
      readDocx(mixedTable(['double', 12], ['double', 12], ['double', 4], ['double', 4])).doc,
    );
    const xs = linesOf(rules, false);
    // The side's inner line, 3 pt in, runs down the table unbroken.
    expect(lineAt(rules, false, xs[1]!)[0]!.width).toBe(1.5);
    expect(cover(lineAt(rules, false, xs[1]!)).length).toBe(1);
  });

  it('stops a single rule between rows at a double side’s inner line', () => {
    const rules = rulesOf(
      readDocx(mixedTable(['double', 6], ['double', 6], ['single', 4], ['single', 4])).doc,
    );
    const xs = linesOf(rules, false);
    const ys = linesOf(rules, true);
    // The single under the first row, between the doubles at the sides.
    const single = ys.find((y) => lineAt(rules, true, y)[0]!.width === 0.5)!;
    const [stretch] = cover(lineAt(rules, true, single));
    expect(stretch![0]).toBeCloseTo(xs[1]! - 0.375, 2);
    expect(stretch![1]).toBeCloseTo(xs[xs.length - 2]! + 0.375, 2);
  });

  it('rings a box thin-thick on its top and left and thick-thin on its foot and right at every corner', () => {
    // At w:sz 24 the two are one rule the other way round: a 1.5 pt line
    // outside, a 0.75 pt line 3 pt in, on every side.
    const rules = rulesOf(
      readDocx(
        mixedTable(
          ['thinThickLargeGap', 24],
          ['thinThickLargeGap', 24],
          ['single', 4],
          ['single', 4],
          {
            bottom: ['thickThinLargeGap', 24],
            right: ['thickThinLargeGap', 24],
          },
        ),
      ).doc,
    );
    const ys = linesOf(rules, true);
    const xs = linesOf(rules, false);
    const [top, right] = [ys[0]!, xs[xs.length - 1]!];
    expect(lineAt(rules, true, top)[0]!.width).toBe(1.5);
    expect(lineAt(rules, false, right)[0]!.width).toBe(1.5);
    // The outer lines meet at the corner's outer edges…
    const outerTop = cover(lineAt(rules, true, top));
    expect(outerTop.length).toBe(1);
    expect(outerTop[0]![1]).toBeCloseTo(right + 0.75, 2);
    const outerRight = cover(lineAt(rules, false, right));
    expect(outerRight.length).toBe(1);
    expect(outerRight[0]![0]).toBeCloseTo(top - 0.75, 2);
    // …and the inner ones at the inner line's, the top's closing the corner
    // and the side's from under it.
    const innerTop = cover(lineAt(rules, true, ys[1]!));
    expect(innerTop[innerTop.length - 1]![1]).toBeCloseTo(xs[xs.length - 2]! + 0.375, 2);
    const innerRight = cover(lineAt(rules, false, xs[xs.length - 2]!));
    expect(innerRight[0]![0]).toBeCloseTo(ys[1]! + 0.375, 2);
  });

  it('gives the corners of an open crossing to the rule across', () => {
    // A red double insideH over black doubles.
    const rules = rulesOf(
      readDocx(mixedTable(['double', 6], ['double', 6], ['double', 6, 'FF0000'], ['double', 6]))
        .doc,
    );
    const red = rules.filter((r) => r.colorHex === 'FF0000');
    // Line by line, each broken where the black doubles cross it.
    expect(red.length).toBeGreaterThan(0);
    expect(red.every((r) => r.width === 0.75)).toBe(true);
    for (const y of linesOf(red, true)) expect(cover(lineAt(red, true, y)).length).toBe(3);
    // No black vertical reaches into a red line's depth.
    for (const v of rules.filter((r) => !r.across)) {
      for (const h of red) {
        const into = v.from < h.at + 0.37 && v.to > h.at - 0.37 && v.at > h.from && v.at < h.to;
        expect(into).toBe(false);
      }
    }
  });
});

// §17.18.2 — a table ruled in a 3-D pattern, as Word for Mac draws it (our
// probes tp t8, t9 and u0: 2x2 tables in threeDEmboss and threeDEngrave, black
// and red, at w:sz 4, 12 and 24, each crossing square read from Word's PDF).
describe('a table’s 3-D rule', () => {
  it('closes the table’s corners in the top’s and foot’s lines, each over the side’s', () => {
    const rules = rulesOf(
      readDocx(
        mixedTable(
          ['threeDEmboss', 24],
          ['threeDEmboss', 24],
          ['threeDEmboss', 24],
          ['threeDEmboss', 24],
        ),
      ).doc,
    );
    const ys = linesOf(rules, true);
    const xs = linesOf(rules, false);
    // The top's light 1.5 pt line, its grey 3 pt one and its dark 1.5 pt one;
    // the right side's light, grey and dark from the left, the foot's and the
    // left side's likewise.
    const [light, dark] = [ys[0]!, ys[2]!];
    const [footLight, footDark] = [ys[ys.length - 3]!, ys[ys.length - 1]!];
    const [rightLight, rightDark] = [xs[xs.length - 3]!, xs[xs.length - 1]!];
    const [leftLight, leftDark] = [xs[0]!, xs[2]!];
    // The top right corner: the top's light line out to the corner's outer
    // edge and the side's dark one from under it; the top's dark line over the
    // side's light one, which starts under it.
    expect(cover(lineAt(rules, true, light)).at(-1)![1]).toBeCloseTo(rightDark + 0.75, 2);
    expect(cover(lineAt(rules, false, rightDark))[0]![0]).toBeCloseTo(light + 0.75, 2);
    expect(cover(lineAt(rules, true, dark)).at(-1)![1]).toBeCloseTo(rightLight + 0.75, 2);
    expect(cover(lineAt(rules, false, rightLight))[0]![0]).toBeCloseTo(dark + 0.75, 2);
    // The bottom left corner: the left side's light line down to the top of
    // the foot's dark one, its dark line to the top of the foot's light one.
    expect(cover(lineAt(rules, false, leftLight)).at(-1)![1]).toBeCloseTo(footDark - 0.75, 2);
    expect(cover(lineAt(rules, false, leftDark)).at(-1)![1]).toBeCloseTo(footLight - 0.75, 2);
    expect(cover(lineAt(rules, true, footDark))[0]![0]).toBeCloseTo(leftLight - 0.75, 2);
  });

  it('shades a coloured 3-D rule as Word does', () => {
    const rules = rulesOf(
      readDocx(
        mixedTable(
          ['threeDEmboss', 12, 'FF0000'],
          ['threeDEmboss', 12, 'FF0000'],
          ['threeDEmboss', 12, 'FF0000'],
          ['threeDEmboss', 12, 'FF0000'],
        ),
      ).doc,
    );
    // Word's FF0000, 6B0000 and 550000 (probe tp u0), each within a step.
    expect(new Set(rules.map((r) => r.colorHex))).toEqual(new Set(['FF0000', '6A0000', '550000']));
  });
});

describe('a page’s rule in a special pattern', () => {
  it('rings the page in a 3-D pattern’s lines, each in its grey', () => {
    const side = (s: string): string =>
      `<w:${s} w:val="threeDEmboss" w:sz="24" w:space="24" w:color="auto"/>`;
    const { doc } = readDocx(
      buildDocxFromBody(
        '<w:p><w:r><w:t>Ruled page</w:t></w:r></w:p>' +
          '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>' +
          `<w:pgBorders w:offsetFrom="page">${['top', 'left', 'bottom', 'right'].map(side).join('')}</w:pgBorders></w:sectPr>`,
      ),
    );
    // The top's lines, past the pieces of its corners.
    const tops = rulesOf(doc)
      .filter((r) => r.across && r.at < 100 && r.to - r.from > 100)
      .sort((a, b) => a.at - b.at);
    expect(tops.map((r) => r.colorHex)).toEqual(['C0C0C0', '606060', '000000']);
    // Each ring meets the same ring of the sides: the k-th line from the
    // outside of the top runs from the outer edge of the left's k-th line.
    const x0 = tops[0]!.from;
    expect(tops[1]!.from).toBeCloseTo(x0 + 1.44, 2);
    expect(tops[2]!.from).toBeCloseTo(x0 + 4.32, 2);
    // The band, 1.5 + 3 + 1.5 pt deep at w:sz 24, each line cut to whole dots
    // (1.44 + 2.88 + 1.44), hung in from its line 24 pt in (pgb3 h0).
    expect(x0).toBeCloseTo(24, 2);
    expect(tops[0]!.at).toBeCloseTo(24 + 0.72, 2);
    expect(tops[2]!.at).toBeCloseTo(24 + 4.32 + 0.72, 2);
  });
});

describe('a special pattern in HTML', () => {
  it('writes a double wave as a double border, a compound pattern as one', () => {
    // A double wave is drawn in strokes now, not as a double; a triple is
    // still a double, line by line.
    const wave = new TextDecoder().decode(writeHtml(readDocx(tableOf('doubleWave', 4)).doc).bytes);
    expect(wave).toContain('5.25pt double');
    const triple = new TextDecoder().decode(writeHtml(readDocx(tableOf('triple', 4)).doc).bytes);
    expect(triple).toContain('2.5pt double');
  });
});
