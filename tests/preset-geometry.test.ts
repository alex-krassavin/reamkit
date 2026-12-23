import { describe, expect, it } from 'vitest';

import type { CustomGeometry } from '@/core/document-model';
import type { PathSegment } from '@/pdf/vector-graphics';
import { customPaths } from '@/core/drawingml/custom-paths';
import { presetPaths, presetTextRect } from '@/core/drawingml/preset-geometry';

const W = 100;
const H = 60;

const KNOWN = [
  'rect',
  'roundRect',
  'ellipse',
  'triangle',
  'rtTriangle',
  'diamond',
  'parallelogram',
  'trapezoid',
  'pentagon',
  'hexagon',
  'line',
  'straightConnector1',
  'rightArrow',
  'leftArrow',
  'upArrow',
  'downArrow',
  'star4',
  'star5',
  'star6',
  'star7',
  'star8',
  'star10',
  'star12',
  'star16',
  'star24',
  'star32',
  'round1Rect',
  'round2SameRect',
  'round2DiagRect',
  'snip1Rect',
  'snip2SameRect',
  'snip2DiagRect',
  'snipRoundRect',
  // The batch the pptx corpus asked for, most-used first.
  'chevron',
  'homePlate',
  'pie',
  'blockArc',
  'corner',
  'leftRightArrow',
  'notchedRightArrow',
  'stripedRightArrow',
  'bentUpArrow',
  'gear6',
  'gear9',
  'actionButtonBlank',
  'flowChartMerge',
  'flowChartExtract',
  'flowChartDelay',
  'flowChartMagneticDisk',
  'flowChartMagneticTape',
  'flowChartPunchedTape',
  'circularArrow',
  'leftCircularArrow',
  'leftBracket',
  'rightBracket',
  'leftBrace',
  'rightBrace',
];

function coords(segs: ReadonlyArray<PathSegment>): Array<number> {
  const out: Array<number> = [];
  for (const s of segs) {
    if (s.op === 'move' || s.op === 'line') out.push(s.x, s.y);
    else if (s.op === 'cubic') out.push(s.x1, s.y1, s.x2, s.y2, s.x, s.y);
  }
  return out;
}

describe('presetPaths', () => {
  it('produces a finite, in-bounds path for every supported preset', () => {
    for (const name of KNOWN) {
      const paths = presetPaths(name, W, H, new Map());
      expect(paths, name).not.toBeNull();
      expect(paths!.length, name).toBeGreaterThan(0);
      const segs = paths!.flatMap((p) => p.segments);
      expect(segs.length, name).toBeGreaterThan(0);
      for (const v of coords(segs)) expect(Number.isFinite(v), name).toBe(true);
      // A curve's handles may stand outside the box; the outline's places do not.
      for (const s of segs) {
        if (s.op === 'close') continue;
        expect(s.x >= -0.001 && s.x <= W + 0.001, name).toBe(true);
        expect(s.y >= -0.001 && s.y <= H + 0.001, name).toBe(true);
      }
    }
  });

  it("runs a callout's tail OUTSIDE its box, which is what a callout is", () => {
    // The default tail points below the rectangle; only the body is in bounds.
    const paths = presetPaths('wedgeRoundRectCallout', W, H, new Map())!;
    // One outline, so that no line runs between the box and its tail.
    expect(paths).toHaveLength(1);
    expect(Math.min(...coords(paths[0]!.segments))).toBeCloseTo(-7.5, 6);
  });

  it('points a chevron and notches its back, where a home plate has none', () => {
    // Both are the same pentagon; the chevron carries one point more, the
    // notch that lets a row of them interlock.
    const chevron = presetPaths('chevron', W, H, new Map())![0]!.segments;
    const plate = presetPaths('homePlate', W, H, new Map())![0]!.segments;
    expect(chevron.length).toBe(plate.length + 1);
    // The tip of each sits mid-height at the right edge.
    expect(coords(plate)).toContain(W);
    expect(coords(chevron)).toContain(H / 2);
  });

  it('cuts a pie through its centre and a block arc through its inner edge', () => {
    const pie = presetPaths('pie', W, H, new Map())![0]!.segments;
    // …ending at the centre before it closes.
    const last = pie[pie.length - 2];
    expect(last?.op === 'line' ? [last.x, last.y] : []).toEqual([W / 2, H / 2]);
    // A block arc that states no angles is an arch: it stands on both its ends.
    const arc = presetPaths('blockArc', W, H, new Map())![0]!.segments;
    const heights = coords(arc).filter((_, i) => i % 2 === 1);
    expect(Math.min(...heights)).toBeCloseTo(H / 2, 6);
    expect(Math.max(...heights)).toBeCloseTo(H, 6);
  });

  it('gives a gear one tooth per name, four corners each', () => {
    for (const [preset, teeth] of [
      ['gear6', 6],
      ['gear9', 9],
    ] as const) {
      const segs = presetPaths(preset, W, H, new Map())![0]!.segments;
      // Three sides to a tooth, and the hub's own curve from each to the next.
      expect(segs.filter((s) => s.op === 'line').length, preset).toBe(teeth * 3);
      expect(segs.filter((s) => s.op === 'cubic').length, preset).toBe(teeth);
    }
  });

  it('leaves a brace and a bracket open, and fills what is before them', () => {
    for (const preset of ['leftBrace', 'rightBrace', 'leftBracket', 'rightBracket']) {
      const [face, line, ...more] = presetPaths(preset, W, H, new Map())!;
      expect(more, preset).toEqual([]);
      expect(face?.unstroked, preset).toBe(true);
      expect(line?.fillMode, preset).toBe('none');
      expect(
        line!.segments.some((s) => s.op === 'close'),
        preset,
      ).toBe(false);
    }
  });

  it('returns null for an unknown preset (caller falls back to rect)', () => {
    expect(presetPaths('aShapeOfTomorrow', W, H, new Map())).toBeNull();
  });

  it('a star alternates outer and inner vertices and spans the box', () => {
    const segs = presetPaths('star5', W, H, new Map())![0]!.segments;
    // 5 outer + 5 inner points, then close.
    expect(segs.map((s) => s.op)).toEqual(['move', ...Array<'line'>(9).fill('line'), 'close']);
    const xs = coords(segs).filter((_, i) => i % 2 === 0);
    const ys = coords(segs).filter((_, i) => i % 2 === 1);
    expect(Math.min(...xs)).toBeCloseTo(0, 2);
    expect(Math.max(...xs)).toBeCloseTo(W, 2);
    expect(Math.min(...ys)).toBeCloseTo(0, 2);
    expect(Math.max(...ys)).toBeCloseTo(H, 2);
    // The first vertex is the topmost point, dead centre.
    const first = segs[0]!;
    if (first.op !== 'move') throw new Error('unreachable');
    expect(first.x).toBeCloseTo(W / 2, 6);
    expect(first.y).toBeCloseTo(H, 6);
  });

  it('a snipped corner cuts the corner off and leaves the rest square', () => {
    // adj1 (default 16667) cuts the TOP pair; adj2 defaults to 0, so the bottom
    // corners stay square. The cut is that fraction of the SHORTER side (60).
    const segs = presetPaths('snip2SameRect', W, H, new Map())![0]!.segments;
    expect(segs.map((s) => s.op)).toEqual([
      'move',
      'line',
      'line',
      'line',
      'line',
      'line',
      'close',
    ]);
    const want = [0, 50, 10, 60, 90, 60, 100, 50, 100, 0, 0, 0];
    coords(segs).forEach((v, i) => expect(v).toBeCloseTo(want[i]!, 3));
  });

  it('a rounded corner arcs where a snipped one cuts', () => {
    const snip = presetPaths('snip1Rect', W, H, new Map())![0]!.segments;
    const round = presetPaths('round1Rect', W, H, new Map())![0]!.segments;
    expect(snip.map((s) => s.op)).toEqual(['move', 'line', 'line', 'line', 'line', 'close']);
    expect(round.map((s) => s.op)).toEqual(['move', 'line', 'cubic', 'line', 'line', 'close']);
  });

  it('triangle is three line segments closed', () => {
    const paths = presetPaths('triangle', W, H, new Map())!;
    expect(paths[0]!.segments.map((s) => s.op)).toEqual(['move', 'line', 'line', 'close']);
  });

  it('triangle apex honours the adj guide', () => {
    const segs = presetPaths('triangle', W, H, new Map([['adj', 75000]]))![0]!.segments;
    const apex = segs[2]!;
    if (apex.op !== 'line') throw new Error('unreachable');
    expect(apex.x).toBeCloseTo(75, 6); // 0.75 * 100
    expect(apex.y).toBeCloseTo(60, 6);
  });

  it('line/connector is an open two-point path (no close)', () => {
    const segs = presetPaths('line', W, H, new Map())![0]!.segments;
    expect(segs.map((s) => s.op)).toEqual(['move', 'line']);
  });

  it('block arrows are 7-point polygons', () => {
    for (const dir of ['rightArrow', 'leftArrow', 'upArrow', 'downArrow']) {
      const segs = presetPaths(dir, W, H, new Map())![0]!.segments;
      // 1 move + 6 line + close = 8
      expect(segs.length, dir).toBe(8);
      expect(segs[segs.length - 1]!.op, dir).toBe('close');
    }
  });
});

describe('customPaths (custGeom)', () => {
  it('scales path-space and flips to y-up', () => {
    // Triangle in a 100×100 path box → rendered into a 200×100 shape.
    const geom: CustomGeometry = {
      pathWidth: 100,
      pathHeight: 100,
      commands: [
        { cmd: 'move', x: 0, y: 0 },
        { cmd: 'line', x: 100, y: 0 },
        { cmd: 'line', x: 50, y: 100 },
        { cmd: 'close' },
      ],
    };
    const segs = customPaths(geom, 200, 100)[0]!.segments;
    expect(segs).toEqual([
      { op: 'move', x: 0, y: 100 }, // (0,0) top-left → y-up top-left
      { op: 'line', x: 200, y: 100 },
      { op: 'line', x: 100, y: 0 }, // (50,100) bottom-centre → y-up bottom
      { op: 'close' },
    ]);
  });

  it('elevates a quadratic to a single cubic', () => {
    const geom: CustomGeometry = {
      pathWidth: 100,
      pathHeight: 100,
      commands: [
        { cmd: 'move', x: 0, y: 0 },
        { cmd: 'quad', x1: 0, y1: 100, x: 100, y: 100 },
      ],
    };
    const segs = customPaths(geom, 100, 100)[0]!.segments;
    const cubic = segs.find((s) => s.op === 'cubic');
    expect(cubic).toBeDefined();
    if (cubic?.op !== 'cubic') throw new Error('unreachable');
    expect(cubic.x).toBeCloseTo(100, 6); // endpoint (100,100) → (100,0)
    expect(cubic.y).toBeCloseTo(0, 6);
    expect(segs.filter((s) => s.op === 'cubic')).toHaveLength(1);
  });

  it('decomposes an arcTo into cubics ending at the swept point', () => {
    // start (100,50); centre (50,50); 90° clockwise sweep → end (50,100).
    const geom: CustomGeometry = {
      pathWidth: 100,
      pathHeight: 100,
      commands: [
        { cmd: 'move', x: 100, y: 50 },
        { cmd: 'arc', wR: 50, hR: 50, stAng: 0, swAng: 5400000 },
      ],
    };
    const segs = customPaths(geom, 100, 100)[0]!.segments;
    const cubics = segs.filter((s) => s.op === 'cubic');
    expect(cubics.length).toBeGreaterThanOrEqual(1);
    const last = cubics[cubics.length - 1]!;
    expect(last.x).toBeCloseTo(50, 4); // (50,100) path-space → y-up (50,0)
    expect(last.y).toBeCloseTo(0, 4);
  });
});

// §20.1.10.55 — the gallery shapes a deck reaches for that used to degrade to
// the bounding rectangle. tdf114848.pptx draws one of each.
describe('the gallery presets that were rectangles', () => {
  const NEW = [
    'bevel',
    'halfFrame',
    'heptagon',
    'octagon',
    'decagon',
    'dodecagon',
    'donut',
    'frame',
    'diagStripe',
    'teardrop',
    'can',
    'plaque',
  ];

  it('knows every one of them', () => {
    for (const p of NEW) expect(presetPaths(p, W, H, new Map()), p).not.toBeNull();
  });

  it('gives a polygon its side count, and stands an even one on a flat edge', () => {
    const corners = (p: string): number =>
      presetPaths(p, W, H, new Map())![0]!.segments.filter((s) => s.op === 'line').length + 1;
    expect(corners('heptagon')).toBe(7);
    expect(corners('decagon')).toBe(10);
    expect(corners('dodecagon')).toBe(12);
    // An even polygon rests on an edge: two corners at the very top, where an
    // odd one has its apex alone.
    const atTop = (p: string): number =>
      presetPaths(p, W, H, new Map())![0]!.segments.filter(
        (s) => 'y' in s && Math.abs(s.y - H) < 1e-3,
      ).length;
    expect(atTop('heptagon')).toBe(1);
    expect(atTop('decagon')).toBe(2);
    expect(atTop('dodecagon')).toBe(2);
  });

  it('cuts a hole in the shapes that have one', () => {
    for (const p of ['donut', 'frame']) {
      const path = presetPaths(p, W, H, new Map())![0]!;
      // Two subpaths, and the inner one only counts as a hole under even-odd.
      expect(path.fillRule, p).toBe('evenodd');
      expect(path.segments.filter((s) => s.op === 'move').length, p).toBe(2);
    }
  });

  it("bites a plaque's corners inwards where a round rectangle cuts them off", () => {
    const at = (p: string): ReadonlyArray<{ x: number; y: number }> =>
      presetPaths(p, W, H, new Map())![0]!.segments.flatMap((s) =>
        'x' in s ? [{ x: s.x, y: s.y }] : [],
      );
    // Both leave the corner alone at the same distance; the plaque's curve then
    // runs INTO the shape, so its points stay nearer the middle than the round
    // rectangle's, which bulge back out to the edge.
    const near = (pts: ReadonlyArray<{ x: number; y: number }>): number =>
      Math.min(...pts.filter((q) => q.y < H / 2).map((q) => q.x + q.y));
    expect(near(at('plaque'))).toBeGreaterThan(near(at('roundRect')));
  });

  it('mitres a half frame where its two bars meet', () => {
    // Two bars — the top-left half of a frame — joined at the box's own
    // diagonal, so a wide box mitres at a shallower angle than a tall one.
    const pts = presetPaths('halfFrame', W, H, new Map())![0]!.segments.flatMap((s) =>
      'x' in s ? [{ x: s.x, y: s.y }] : [],
    );
    expect(pts).toHaveLength(6);
    // The outer corner is the box's own, and the inner one is set in by the
    // thickness of both bars.
    expect(pts.some((q) => q.x === 0 && q.y === 0)).toBe(true);
    expect(pts.some((q) => q.x === W && q.y === H)).toBe(true);
    const inner = Math.min(...pts.filter((q) => q.x > 0).map((q) => q.x));
    expect(inner).toBeCloseTo(Math.min(W, H) / 3, 3);
  });

  it("builds a bevel's four faces round its inner rectangle", () => {
    // Its front in the shape's own colour, then its sides, each in its shade.
    const paths = presetPaths('bevel', W, H, new Map())!;
    expect(paths[0]!.fillMode).toBeUndefined();
    const shades = paths.filter((p) => p.unstroked && p.fillMode).map((p) => p.fillMode);
    expect(shades.sort()).toEqual(['darken', 'darkenLess', 'lighten', 'lightenLess']);
    const t = 0.125 * Math.min(W, H);
    const last = paths[0]!.segments.flatMap((s) => ('x' in s ? [{ x: s.x, y: s.y }] : []));
    // The inner rectangle is inset by the chamfer on every side.
    expect(Math.min(...last.map((q) => q.x))).toBeCloseTo(t, 3);
    expect(Math.max(...last.map((q) => q.x))).toBeCloseTo(W - t, 3);
    expect(Math.max(...last.map((q) => q.y))).toBeCloseTo(H - t, 3);
  });

  it('fills the lid of a cylinder instead of punching it out', () => {
    // Both paths wind the same way round: wound the other way a nonzero fill
    // cancels the two and the top comes out hollow — which is how the
    // flowchart disk had been drawn all along.
    for (const preset of ['can', 'flowChartMagneticDisk']) {
      const [b1, l1] = presetPaths(preset, W, H, new Map())!;
      expect(b1, preset).toBeDefined();
      expect(l1, preset).toBeDefined();
    }
    const [body, lid] = presetPaths('can', W, H, new Map())!;
    const turn = (p: { segments: ReadonlyArray<PathSegment> }): number => {
      const pts = p.segments.flatMap((s) => ('x' in s ? [[s.x, s.y] as const] : []));
      let a = 0;
      for (let i = 0; i < pts.length; i++) {
        const [x1, y1] = pts[i]!;
        const [x2, y2] = pts[(i + 1) % pts.length]!;
        a += x1 * y2 - x2 * y1;
      }
      return Math.sign(a);
    };
    expect(turn(body!)).toBe(turn(lid!));
  });

  it("bulges a cylinder's base downwards, not up", () => {
    const [body] = presetPaths('flowChartMagneticDisk', W, H, new Map())!;
    const ys = body!.segments.flatMap((s) => ('y' in s ? [s.y] : []));
    // The base reaches the very bottom of the box; drawn the other way round it
    // arched up into the body instead.
    expect(Math.min(...ys)).toBeCloseTo(0, 3);
  });

  it('lays the magnetic drum on its side, capped at the right', () => {
    // The same cylinder turned ninety degrees: its cap is the RIGHT end, whose far
    // side is the body's own and whose near side is a line across it.
    const [body, cap] = presetPaths('flowChartMagneticDrum', W, H, new Map())!;
    const xs = (p: { segments: ReadonlyArray<PathSegment> }): Array<number> =>
      p.segments.flatMap((s) => ('x' in s ? [s.x] : []));
    expect(Math.max(...xs(body!))).toBeCloseTo(W, 3);
    expect(Math.min(...xs(body!))).toBeCloseTo(0, 3);
    // The cap is an ellipse a third of the box wide.
    expect(Math.min(...xs(cap!))).toBeCloseTo((W * 2) / 3, 3);
  });
});

// Word for Mac's outlines of a 288 × 216 pt box (probes fn-pt pD–pN, rB–rI and
// po oA–oG), y DOWN as Word's PDF has them. Presets it drew as the box (cube,
// flowChartDecision, flowChartTerminator, wedgeRectCallout) and ones whose
// slants, corners or shafts were measured against the wrong side.
describe('the preset outlines Word for Mac draws', () => {
  const BW = 288;
  const BH = 216;
  /** Every corner and curve end of a preset's paths, y down. */
  const corners = (
    preset: string,
    w = BW,
    h = BH,
    adjust: ReadonlyMap<string, number> = new Map(),
  ): Array<[number, number]> =>
    presetPaths(preset, w, h, adjust)!.flatMap((path) =>
      path.segments.flatMap(
        (s): Array<[number, number]> =>
          s.op === 'move' || s.op === 'line' || s.op === 'cubic' ? [[s.x, h - s.y]] : [],
      ),
    );
  /** Each of Word's corners is one of Ream's, and Ream has no other. */
  const expectCorners = (
    actual: ReadonlyArray<readonly [number, number]>,
    word: ReadonlyArray<readonly [number, number]>,
    tol = 0.02,
  ): void => {
    const near = (p: readonly [number, number], set: ReadonlyArray<readonly [number, number]>) =>
      set.some((q) => Math.abs(p[0] - q[0]) <= tol && Math.abs(p[1] - q[1]) <= tol);
    for (const p of word) expect(near(p, actual), `Word's ${p.join(',')}`).toBe(true);
    for (const p of actual) expect(near(p, word), `Ream's ${p.join(',')}`).toBe(true);
  };
  const gd = (...pairs: Array<[string, number]>): Map<string, number> => new Map(pairs);

  it('draws a cube as its front, its side and its top, the depth a quarter of the short side', () => {
    const faces = presetPaths('cube', BW, BH, new Map())!;
    expect(faces).toHaveLength(3);
    expectCorners(corners('cube'), [
      [0, 54],
      [54, 0],
      [288, 0],
      [288, 162],
      [234, 216],
      [0, 216],
      [234, 54],
    ]);
  });

  it('draws a decision as a diamond and a terminator with half-ellipse ends', () => {
    expectCorners(corners('flowChartDecision'), [
      [0, 108],
      [144, 0],
      [288, 108],
      [144, 216],
    ]);
    const t = corners('flowChartTerminator');
    const rx = (288 * 3475) / 21600;
    // The straight sides, and each end's half-ellipse reaching the box's side
    // at mid-height.
    for (const p of [
      [rx, 0],
      [288 - rx, 0],
      [288 - rx, 216],
      [rx, 216],
      [288, 108],
      [0, 108],
    ] as const)
      expect(
        t.some((q) => Math.abs(q[0] - p[0]) < 0.01 && Math.abs(q[1] - p[1]) < 0.01),
        p.join(','),
      ).toBe(true);
    expect(Math.min(...t.map((q) => q[0]))).toBeCloseTo(0, 6);
    expect(Math.max(...t.map((q) => q[0]))).toBeCloseTo(288, 6);
  });

  it("runs a rectangular callout's tail out of the side facing its point", () => {
    // The default point is left of centre and below: the tail leaves the
    // bottom between 2/12 and 5/12 of it.
    const path = presetPaths('wedgeRectCallout', BW, BH, new Map())!;
    expect(path).toHaveLength(1);
    expectCorners(corners('wedgeRectCallout'), [
      [0, 0],
      [288, 0],
      [288, 216],
      [120, 216],
      [84, 243],
      [48, 216],
      [0, 216],
    ]);
    // A point up and right, past the box's diagonal: the tail leaves the top.
    const up = corners('wedgeRectCallout', BW, BH, gd(['adj1', 30000], ['adj2', -90000]));
    expect(
      up.some(
        ([x, y]) =>
          Math.abs(x - (144 + 0.3 * 288)) < 1e-6 && Math.abs(y - (108 - 0.9 * 216)) < 1e-6,
      ),
    ).toBe(true);
    expect(up.filter(([, y]) => y < 0)).toHaveLength(1);
  });

  it('slants a parallelogram, a trapezoid and a hexagon by the short side', () => {
    expectCorners(corners('parallelogram'), [
      [0, 216],
      [54, 0],
      [288, 0],
      [234, 216],
    ]);
    expectCorners(corners('parallelogram', BW, BH, gd(['adj', 60000])), [
      [0, 216],
      [129.6, 0],
      [288, 0],
      [158.4, 216],
    ]);
    expectCorners(corners('trapezoid'), [
      [0, 216],
      [54, 0],
      [234, 0],
      [288, 216],
    ]);
    expectCorners(corners('hexagon', BW, BH, gd(['adj', 45000], ['vf', 115470])), [
      [0, 108],
      [97.2, 0],
      [190.8, 0],
      [288, 108],
      [190.8, 216],
      [97.2, 216],
    ]);
    expectCorners(corners('octagon'), [
      [0, 63.26],
      [63.26, 0],
      [224.74, 0],
      [288, 63.26],
      [288, 152.74],
      [224.74, 216],
      [63.26, 216],
      [0, 152.74],
    ]);
  });

  it('stretches the named polygons to fill their box', () => {
    expectCorners(
      corners('pentagon'),
      [
        [0, 82.5],
        [144, 0],
        [288, 82.5],
        [233, 216],
        [55, 216],
      ],
      0.01 + 0.005,
    );
    expectCorners(corners('heptagon'), [
      [0, 138.91],
      [28.52, 42.78],
      [144, 0],
      [259.48, 42.78],
      [288, 138.91],
      [208.09, 216],
      [79.91, 216],
    ]);
    expectCorners(corners('decagon'), [
      [0, 108],
      [27.5, 41.25],
      [99.5, 0],
      [188.5, 0],
      [260.5, 41.25],
      [288, 108],
      [260.5, 174.75],
      [188.5, 216],
      [99.5, 216],
      [27.5, 174.75],
    ]);
    expectCorners(corners('dodecagon'), [
      [0, 79.06],
      [38.59, 28.94],
      [105.41, 0],
      [182.59, 0],
      [249.41, 28.94],
      [288, 79.06],
      [288, 136.94],
      [249.41, 187.06],
      [182.59, 216],
      [105.41, 216],
      [38.59, 187.06],
      [0, 136.94],
    ]);
  });

  it("sets the named polygons' text between their corners", () => {
    const rect = (p: string): Array<number> => {
      const r = presetTextRect(p, BW, BH, new Map())!;
      return [r.left, r.top, r.right, r.bottom].map((v) => Math.round(v * 100) / 100);
    };
    expect(rect('heptagon')).toEqual([28.52, 42.78, 28.52, 42.78]);
    expect(rect('decagon')).toEqual([27.5, 41.25, 27.5, 41.25]);
    expect(rect('dodecagon')).toEqual([38.59, 28.94, 38.59, 28.94]);
  });

  it("makes an arrow's shaft its cross side times the guide, its head the short side's", () => {
    expectCorners(corners('upArrow'), [
      [0, 108],
      [144, 0],
      [288, 108],
      [216, 108],
      [216, 216],
      [72, 216],
      [72, 108],
    ]);
    expectCorners(corners('downArrow'), [
      [0, 108],
      [72, 108],
      [72, 0],
      [216, 0],
      [216, 108],
      [288, 108],
      [144, 216],
    ]);
    // Taller than wide: the shaft is half the height.
    expectCorners(corners('rightArrow', 144, 288), [
      [0, 72],
      [72, 72],
      [72, 0],
      [144, 144],
      [72, 288],
      [72, 216],
      [0, 216],
    ]);
    expectCorners(corners('leftRightArrow', 144, 288), [
      [0, 144],
      [72, 0],
      [72, 72],
      [144, 144],
      [72, 288],
      [72, 216],
    ]);
    // A head longer than the short side runs on along the arrow, to its length.
    expectCorners(corners('leftArrow', 288, 144, gd(['adj1', 50000], ['adj2', 150000])), [
      [0, 72],
      [216, 0],
      [216, 36],
      [288, 36],
      [288, 108],
      [216, 108],
      [216, 144],
    ]);
    expectCorners(corners('upArrow', 288, 144, gd(['adj1', 50000], ['adj2', 150000])), [
      [0, 144],
      [144, 0],
      [288, 144],
      [216, 144],
      [72, 144],
    ]);
  });
});

describe('elbow and curved connectors (§20.1.10.55)', () => {
  /** The path's points, counted down from the top as the standard counts them. */
  const points = (preset: string, adjust: Record<string, number> = {}) => {
    const [path, ...rest] = presetPaths(preset, W, H, new Map(Object.entries(adjust)))!;
    expect(rest).toEqual([]);
    return path!.segments.map((s: PathSegment) => {
      if (s.op === 'cubic') return ['C', s.x1, H - s.y1, s.x2, H - s.y2, s.x, H - s.y];
      return s.op === 'move' || s.op === 'line'
        ? [s.op === 'move' ? 'M' : 'L', s.x, H - s.y]
        : [s.op];
    });
  };

  it('turn at right angles, once to four times', () => {
    expect(points('bentConnector2')).toEqual([
      ['M', 0, 0],
      ['L', 100, 0],
      ['L', 100, 60],
    ]);
    expect(points('bentConnector3', { adj1: 25000 })).toEqual([
      ['M', 0, 0],
      ['L', 25, 0],
      ['L', 25, 60],
      ['L', 100, 60],
    ]);
    expect(points('bentConnector4', { adj2: 25000 })).toEqual([
      ['M', 0, 0],
      ['L', 50, 0],
      ['L', 50, 15],
      ['L', 100, 15],
      ['L', 100, 60],
    ]);
    expect(points('bentConnector5', { adj1: 20000, adj3: 80000 })).toEqual([
      ['M', 0, 0],
      ['L', 20, 0],
      ['L', 20, 30],
      ['L', 80, 30],
      ['L', 80, 60],
      ['L', 100, 60],
    ]);
  });

  it('go round a shape outside their box', () => {
    expect(points('bentConnector3', { adj1: -20000 })[1]).toEqual(['L', -20, 0]);
    expect(points('bentConnector3', { adj1: 130000 })[1]).toEqual(['L', 130, 0]);
  });

  it('are rounded through their corners', () => {
    expect(points('curvedConnector2')).toEqual([
      ['M', 0, 0],
      ['C', 50, 0, 100, 30, 100, 60],
    ]);
    expect(points('curvedConnector3')).toEqual([
      ['M', 0, 0],
      ['C', 25, 0, 50, 15, 50, 30],
      ['C', 50, 45, 75, 60, 100, 60],
    ]);
    expect(points('curvedConnector4', { adj1: 40000, adj2: 80000 })).toEqual([
      ['M', 0, 0],
      ['C', 20, 0, 40, 12, 40, 24],
      ['C', 40, 36, 55, 48, 70, 48],
      ['C', 85, 48, 100, 54, 100, 60],
    ]);
    expect(points('curvedConnector5', { adj1: 20000, adj3: 80000 })).toEqual([
      ['M', 0, 0],
      ['C', 10, 0, 20, 7.5, 20, 15],
      ['C', 20, 22.5, 35, 30, 50, 30],
      ['C', 65, 30, 80, 37.5, 80, 45],
      ['C', 80, 52.5, 90, 60, 100, 60],
    ]);
  });
});
