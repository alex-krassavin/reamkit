import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import type { BorderItem, PageItem, ShapeItem } from '@/layout/page-doc';
import { flowRenderOptions } from '@/core/converter/project';
import { Ream } from '@/core/converter/ream';
import { FontRegistry } from '@/core/font';
import { layoutStyledDocument } from '@/layout/styled-layout';

// §17.6.10 — a page's rules, as Word for Mac draws them (our probes pgb g0–g5,
// pgb3 h0–h2 and pgb4 h3–h5: each pattern round a Letter page with 1-inch
// margins, offset from the page at w:space 24 and from the text at 4, each
// side its own colour). Every rule hangs from the line its space puts it on,
// that line on the nearest dot of Word's 300 dpi grid: in from the paper's
// edge, out from the text's, its depth and its lines in whole dots. The top
// and the bottom take the corners. We hung every rule astride its line.

const FONTS = {
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
};

const COLORS: Record<string, string> = {
  top: 'FF0000',
  left: '00B050',
  bottom: '0070C0',
  right: '7030A0',
};

/**
 * A Letter page with 1-inch margins (or `right` twips on the right), ruled on
 * `sides`: each side's w:val, with "+s" where it casts a shadow.
 */
function lay(
  sides: Record<string, string>,
  sz: number,
  space: number,
  from: 'page' | 'text',
  options: { auto?: boolean; right?: number; profile?: 'libreoffice' } = {},
): ReadonlyArray<PageItem> {
  const rules = Object.entries(sides)
    .map(([side, spec]) => {
      const [val, shadow] = spec.split('+');
      return (
        `<w:${side} w:val="${val!}" w:sz="${String(sz)}" w:space="${String(space)}" ` +
        `w:color="${options.auto ? 'auto' : COLORS[side]!}"${shadow === 's' ? ' w:shadow="1"' : ''}/>`
      );
    })
    .join('');
  const flow = Ream.parse(
    buildDocxFromBody(
      '<w:p><w:r><w:t>Ruled page</w:t></w:r></w:p>' +
        '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/>' +
        `<w:pgMar w:top="1440" w:right="${String(options.right ?? 1440)}" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>` +
        `<w:pgBorders w:offsetFrom="${from}">${rules}</w:pgBorders></w:sectPr>`,
    ),
  ).flow;
  return layoutStyledDocument(flow.body, {
    registry: FontRegistry.fromBytes(FONTS),
    ...flowRenderOptions(flow),
    ...(options.profile ? { layoutProfile: options.profile } : {}),
  }).pages[0]!.commands;
}

const all = (val: string): Record<string, string> => ({
  top: val,
  left: val,
  bottom: val,
  right: val,
});

const borders = (items: ReadonlyArray<PageItem>): Array<BorderItem> =>
  items.filter((c): c is BorderItem => c.type === 'border');

/** A rule's band: left, right, top, foot, y down. */
const band = (b: BorderItem): [number, number, number, number] => {
  const across = b.side === 'top' || b.side === 'bottom';
  const half = b.borderSizePt / 2;
  return across
    ? [b.x, b.x + b.width, b.y - half, b.y + half]
    : [b.x - half, b.x + half, b.y, b.y + b.height];
};

const round2 = (v: number): number => Math.round(v * 100) / 100;
const bandOf = (b: BorderItem): Array<number> => band(b).map(round2);

/** A shape's points' extent: left, right, top, foot. */
const bounds = (sh: ShapeItem): Array<number> => {
  const q = sh.shape.paths.flatMap((path) =>
    path.segments.flatMap((sg) =>
      sg.op === 'move' || sg.op === 'line' ? [[sg.x, sg.y] as [number, number]] : [],
    ),
  );
  const xs = q.map((v) => v[0]);
  const ys = q.map((v) => v[1]);
  return [Math.min(...xs), Math.max(...xs), Math.min(...ys), Math.max(...ys)].map(round2);
};

describe('a page’s rules (§17.6.10)', () => {
  it('hang in from the paper’s edge, their depth in whole dots (pgb g4)', () => {
    // A 3 pt single 24 pt in: Word draws it 2.88 deep, from 24 to 26.88.
    const rules = borders(lay(all('single'), 24, 24, 'page'));
    const of = (side: string): Array<number> => bandOf(rules.find((r) => r.side === side)!);
    expect(of('left')).toEqual([24, 26.88, 24, 768]);
    expect(of('right')).toEqual([585.12, 588, 24, 768]);
    expect(of('top')).toEqual([24, 588, 24, 26.88]);
    expect(of('bottom')).toEqual([24, 588, 765.12, 768]);
  });

  it('hang out from the text, from the dot nearest their space (pgb g4)', () => {
    // 4 pt off a 1-inch margin is 68, whose nearest dot is 67.92.
    const rules = borders(lay(all('single'), 24, 4, 'text'));
    const of = (side: string): Array<number> => bandOf(rules.find((r) => r.side === side)!);
    expect(of('left')).toEqual([65.04, 67.92, 65.04, 726.96]);
    expect(of('right')).toEqual([544.08, 546.96, 65.04, 726.96]);
    expect(of('top')).toEqual([65.04, 546.96, 65.04, 67.92]);
    expect(of('bottom')).toEqual([65.04, 546.96, 724.08, 726.96]);
  });

  it('measure the right rule from the right margin', () => {
    // A 2-inch right margin: the text ends at 468, the rule 4 pt out of it.
    // We measured it from the left margin, at 544.
    const [right] = borders(lay({ right: 'single' }, 24, 4, 'text', { right: 2880 }));
    expect(bandOf(right!).slice(0, 2)).toEqual([472.08, 474.96]);
  });

  it('give the corners to the top and the bottom, painted after the sides (pgb g4)', () => {
    const rules = borders(lay(all('single'), 24, 24, 'page'));
    const at = (side: string): number => rules.findIndex((r) => r.side === side);
    for (const across of ['top', 'bottom']) {
      for (const down of ['left', 'right']) expect(at(across)).toBeGreaterThan(at(down));
    }
  });

  it('run to the paper’s edge where the side beside them is not ruled (pgb4 h3, h5, pgb5 h6)', () => {
    expect(bandOf(borders(lay({ top: 'single' }, 24, 24, 'page'))[0]!)).toEqual([
      0, 612, 24, 26.88,
    ]);
    expect(bandOf(borders(lay({ left: 'single' }, 24, 4, 'text'))[0]!)).toEqual([
      65.04, 67.92, 72, 720,
    ]);
    // A bottom alone runs the paper's width from it, the text's from the text
    // (h6), where LibreOffice runs it across the text from the page.
    expect(bandOf(borders(lay({ bottom: 'single' }, 24, 24, 'page'))[0]!)).toEqual([
      0, 612, 765.12, 768,
    ]);
    expect(bandOf(borders(lay({ bottom: 'single' }, 24, 4, 'text'))[0]!)).toEqual([
      72, 540, 724.08, 726.96,
    ]);
  });

  it('ring a double from its outer edge, its lines in whole dots (pgb g5)', () => {
    // 0.75 pt lines and gap, 0.72 each: the outer ring from 24, the inner from 25.44.
    const tops = borders(lay(all('double'), 6, 24, 'page'))
      .filter((r) => r.side === 'top')
      .map(bandOf);
    expect(tops).toEqual([
      [24, 588, 24, 24.72],
      [25.44, 586.56, 25.44, 26.16],
    ]);
  });

  it('square each corner a rule in strokes meets, in the side’s colour and then the top’s (pgb g0)', () => {
    const items = lay(all('wave'), 6, 24, 'page');
    // The squares at the top left: 2.88 pt, green and then red.
    const corner = borders(items).filter((r) => bandOf(r).join() === '24,26.88,24,26.88');
    expect(corner.map((r) => r.borderColorHex)).toEqual(['00B050', 'FF0000']);
    // The top's wave between the squares, half a dot in from its band's edges.
    const shapes = items.filter((c): c is ShapeItem => c.type === 'shape');
    const top = shapes.find((sh) => sh.shape.stroke?.colorHex === 'FF0000')!;
    // Each pattern runs into the square it starts from to the whole point a
    // point short of its edge, as Word clips it, the top's under its own
    // colour, and stops at the square Word paints over its other end.
    expect(bounds(top)).toEqual([26, 585.12, 24.12, 26.76]);
    const left = shapes.find((sh) => sh.shape.stroke?.colorHex === '00B050')!;
    expect(bounds(left).slice(2)).toEqual([26, 765.12]);
    const sides = lay(
      { top: 'single', left: 'wave', bottom: 'single', right: 'wave' },
      24,
      24,
      'page',
    ).filter((c): c is ShapeItem => c.type === 'shape');
    expect(sides.map((sh) => bounds(sh)[2])).toEqual([26, 26]);
  });

  it('dash a rule as long as it is deep, white between, from a point into the squares of its corners (pgb8 k0, k5)', () => {
    // Three points dashed 4 pt from the text: each corner a square, the
    // side's colour and then the top's, each rule 11.52 on and 11.52 off from
    // the paper's edge, from 67 where its square ends at 67.92.
    const items = borders(lay(all('dashed'), 24, 4, 'text'));
    const corner = items.filter((r) => bandOf(r).join() === '65.04,67.92,65.04,67.92');
    expect(corner.map((r) => r.borderColorHex)).toEqual(['00B050', 'FF0000']);
    const rule = (color: string): BorderItem =>
      items.find((r) => r.borderColorHex === color && r.dashPt)!;
    const top = rule('FF0000');
    expect(bandOf(top)).toEqual([67, 544.08, 65.04, 67.92]);
    expect([top.dashPt, top.gapColorHex]).toEqual([[11.52, 11.52], 'FFFFFF']);
    const left = rule('00B050');
    expect(bandOf(left)).toEqual([65.04, 67.92, 67, 724.08]);
    // Half a point from the paper's edge: 1.92 and 1.92, from the box's edge
    // where a point short of its square's (24.48) is outside it.
    const thin = borders(lay(all('dashed'), 4, 24, 'page')).find(
      (r) => r.borderColorHex === 'FF0000' && r.dashPt,
    )!;
    expect([thin.x, thin.dashPt]).toEqual([24, [1.92, 1.92]]);
  });

  it('start a dot-dash with the mark its corner square ends on (pgb8 k2–k9, pgb9 q0–q1)', () => {
    // Laid from the paper's edge, each period starts with the dash, or with
    // the mark the inner edge of the corner square falls on or past: 3 pt
    // from 19.92 to 22.80 ends 7.92 widths in, on the dash's gap; from 26.88
    // to 29.76 at 10.33, past the dot at 10. A dotDotDash's dots stand at 8
    // and 12 widths; a dashed rule never moves.
    const top = (val: string, sz: number, space: number): ReadonlyArray<number> =>
      borders(lay(all(val), sz, space, 'page')).find(
        (r) => r.borderColorHex === 'FF0000' && r.dashPt,
      )!.dashPt!;
    const w = (units: ReadonlyArray<number>, d: number): Array<number> => units.map((u) => u * d);
    expect(top('dotDash', 24, 20)).toEqual(w([7, 3, 3, 3], 2.88));
    expect(top('dotDash', 24, 27)).toEqual(w([3, 3, 7, 3], 2.88));
    // A width past a whole period of 16 to the dot exactly (k9: 24.96 at 0.96).
    expect(top('dotDash', 8, 24)).toEqual(w([3, 3, 7, 3], 0.96));
    expect(top('dotDotDash', 24, 20)).toEqual(w([6, 2, 2, 2, 2, 2], 2.88));
    expect(top('dotDotDash', 24, 21)).toEqual(w([2, 2, 2, 2, 6, 2], 2.88));
    expect(top('dotDotDash', 18, 26)).toEqual(w([2, 2, 6, 2, 2, 2], 2.16));
    expect(top('dashed', 24, 27)).toEqual(w([4, 4], 2.88));
  });

  it("keep LibreOffice's dashes under its profile: 8 on and 2.5 off at any width, across the corners", () => {
    const items = borders(lay(all('dashed'), 24, 4, 'text', { profile: 'libreoffice' }));
    expect(items.some((r) => r.dashPt !== undefined || r.gapColorHex !== undefined)).toBe(false);
    expect(items.filter((r) => bandOf(r).join() === '65.04,67.92,65.04,67.92')).toEqual([]);
    const top = items.find((r) => r.borderColorHex === 'FF0000')!;
    expect([top.borderStyle, ...bandOf(top)]).toEqual(['dashed', 65.04, 546.96, 65.04, 67.92]);
  });

  it('lay a pattern from its band’s top edge on every side (pgb g1, g2)', () => {
    // A double wave's 5.04 pt band at the foot, 762.96 to 768: Word's zigzags
    // from 763.08, half a dot below its top, where a box's lie a dot and a
    // half below it; the hatching from 765.24, where a box's lies on it.
    const foot = (val: string, sz: number): ShapeItem =>
      lay(all(val), sz, 24, 'page').find(
        (c): c is ShapeItem => c.type === 'shape' && c.shape.stroke?.colorHex === '0070C0',
      )!;
    expect(bounds(foot('doubleWave', 6)).slice(2)).toEqual([763.08, 767.64]);
    expect(bounds(foot('dashDotStroked', 6)).slice(2)).toEqual([765.24, 768.12]);
  });

  it('give a 3-D rule’s corners each side’s own colour, or its shades where it is auto (pgb g3, pgb3 h0)', () => {
    // The pieces in the top-left corner, in the order Word paints them: the
    // left's k-th line and then the top's, from the outside in.
    const corner = (auto: boolean): Array<string> =>
      borders(lay(all('threeDEmboss'), 6, 24, 'page', { auto }))
        .filter((r) => {
          const [x0, x1, y0, y1] = band(r);
          return x0 >= 23.99 && x1 <= 26.17 && y0 >= 23.99 && y1 <= 26.17;
        })
        .map((r) => r.borderColorHex);
    expect(corner(false)).toEqual(['00B050', 'FF0000', '00B050', 'FF0000', '00B050', 'FF0000']);
    expect(corner(true)).toEqual(['C0C0C0', 'C0C0C0', '606060', '606060', '000000', '000000']);
  });

  it('cast a shadow past the right and the bottom, their rules in from it (pgb5 h7)', () => {
    // A 3 pt single 24 pt in, 2.88 deep: each band twice as deep, its rule in
    // the inner half; black down the right from the top's band to the bottom's,
    // along the foot from the left's band to the right's. We drew no shadow.
    const rules = borders(lay(all('single+s'), 24, 24, 'page'));
    const of = (side: string): Array<number> => bandOf(rules.find((r) => r.side === side)!);
    expect(of('left')).toEqual([26.88, 29.76, 26.88, 765.12]);
    expect(of('top')).toEqual([26.88, 585.12, 26.88, 29.76]);
    const black = rules.filter((r) => r.borderColorHex === '000000').map(bandOf);
    expect(black).toEqual([
      [585.12, 588, 29.76, 762.24],
      [29.76, 582.24, 765.12, 768],
    ]);
    // The shadows' ends at the bottom right: the right rule's colour, then the bottom's.
    const corner = rules.filter((r) => band(r)[0] >= 582.23 && band(r)[2] >= 762.23);
    expect(corner.map((r) => [r.borderColorHex, ...bandOf(r)]).slice(-2)).toEqual([
      ['7030A0', 585.12, 588, 762.24, 768],
      ['0070C0', 582.24, 588, 765.12, 768],
    ]);
  });

  it('cast it out past the text where they are measured from it (pgb5 h7)', () => {
    // 4 pt off a 1-inch margin: the rules where a shadowless box has them, the
    // shadow outside them.
    const rules = borders(lay(all('single+s'), 24, 4, 'text'));
    expect(bandOf(rules.find((r) => r.side === 'top')!)).toEqual([65.04, 546.96, 65.04, 67.92]);
    expect(rules.filter((r) => r.borderColorHex === '000000').map(bandOf)).toEqual([
      [546.96, 549.84, 67.92, 724.08],
      [67.92, 544.08, 726.96, 729.84],
    ]);
  });

  it('give a corner where one rule casts a shadow and one does not to the top or the bottom (pgb5 h8, h9)', () => {
    // Shadows on the top and the left: the top's rule over the right's band,
    // black above it, and the bottom across the left's whole band.
    const h8 = borders(
      lay({ ...all('single'), top: 'single+s', left: 'single+s' }, 24, 24, 'page'),
    ).map((r) => [r.borderColorHex, ...bandOf(r)].join(' '));
    const red = h8.lastIndexOf('FF0000 585.12 588 26.88 29.76');
    expect(red).toBeGreaterThan(-1);
    expect(h8.lastIndexOf('000000 585.12 588 24 26.88')).toBeGreaterThan(red);
    expect(h8).toContain('0070C0 24 29.76 765.12 768');
    // Shadows on the bottom and the right: the top across the right's whole
    // band, the bottom's shadow from the paper's edge 24 pt in.
    const h9 = borders(
      lay({ ...all('single'), bottom: 'single+s', right: 'single+s' }, 24, 24, 'page'),
    );
    expect(h9.map((r) => [r.borderColorHex, ...bandOf(r)])).toContainEqual([
      'FF0000',
      582.24,
      588,
      24,
      26.88,
    ]);
    expect(h9.filter((r) => r.borderColorHex === '000000').map(bandOf)).toContainEqual([
      24, 582.24, 765.12, 768,
    ]);
  });

  it('cast a double’s shadow as deep as the double (pgb5 h13)', () => {
    // 0.72 pt lines and gap, 2.16 deep: the right band 583.68 to 588.
    const black = borders(lay(all('double+s'), 6, 24, 'page'))
      .filter((r) => r.borderColorHex === '000000')
      .map(bandOf);
    expect(black).toEqual([
      [585.84, 588, 28.32, 763.68],
      [28.32, 583.68, 765.84, 768],
    ]);
  });
});
