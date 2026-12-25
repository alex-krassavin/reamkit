import { strFromU8 } from 'fflate';
import { describe, expect, it } from 'vitest';

import { ARIMO } from './fixtures/arimo';
import { buildTinyPng } from './fixtures/build-png';
import { buildPptx } from './fixtures/build-pptx';
import type { PathSegment, VectorPath } from '@/core/vector';
import { Ream } from '@/core/converter/ream';
import { compoundLines, parallelTo } from '@/core/drawingml/compound-line';
import { buildShapePaths, paintedParts } from '@/core/drawingml/shape-render';

// §20.1.10.15 ST_CompoundLine. Excel's print of our probe dml1, page 2, has a box of 100 by
// 60 pt in a line of 12: each line in it is what lies between two parallels of the box.

const AT = [1, 0, 0, 1, 0, 0] as const;
const RED = { colorHex: 'FF0000', widthPt: 12 };
const box = (width: number, height: number, preset = 'rect'): ReadonlyArray<VectorPath> =>
  buildShapePaths({ kind: 'preset', preset, adjust: new Map() }, width, height);

/** The points a path goes through. */
const points = (segments: ReadonlyArray<PathSegment>): Array<[number, number]> =>
  segments.flatMap((s) => (s.op === 'close' ? [] : [[s.x, s.y] as [number, number]]));
/** How far out of a box of 100 by 60 a line's two edges are, the outer first. */
const edges = ({ paths, stroke }: ReturnType<typeof compoundLines>[number]): Array<number> => {
  const out = -Math.min(...points(paths[0]!.segments).map(([x]) => x));
  const half = stroke!.widthPt / 2;
  return [out + half, out - half].map((v) => Math.round(v * 100) / 100);
};

describe('a line of several', () => {
  it.each([
    ['dbl', [6, 2, -2, -6]],
    ['thickThin', [6, -1.2, -3.6, -6]],
    ['thinThick', [6, 3.6, 1.2, -6]],
    ['tri', [6, 4, 2, -2, -4, -6]],
  ] as const)('is the lines Excel prints, %s', (compound, printed) => {
    const lines = compoundLines(box(100, 60), RED, compound, AT);
    expect(lines.flatMap(edges)).toEqual(printed);
  });

  it('has its thick line outside whichever way the path runs, and over a line to the right', () => {
    const corners = [...points(box(100, 60)[0]!.segments)].reverse();
    const backwards = [
      ...corners.map(([x, y], i): PathSegment => ({ op: i === 0 ? 'move' : 'line', x, y })),
      { op: 'close' as const },
    ];
    for (const paths of [box(100, 60), [{ segments: backwards }]]) {
      const [thick] = compoundLines(paths, RED, 'thickThin', AT);
      expect(edges(thick!)[0]).toBe(6);
    }
    const across: ReadonlyArray<VectorPath> = [
      {
        segments: [
          { op: 'move', x: 0, y: 0 },
          { op: 'line', x: 50, y: 0 },
        ],
      },
    ];
    const [above] = compoundLines(across, RED, 'thickThin', AT);
    expect(points(above!.paths[0]!.segments)[0]![1]).toBeCloseTo(2.4, 6);
  });

  it('fills the shape once, its holes left open', () => {
    const paths = box(100, 100, 'donut');
    const parts = paintedParts({
      paths,
      transform: AT,
      fillColorHex: '00FF00',
      stroke: { ...RED, compound: 'dbl' },
    });
    expect(parts.map((part) => [part.fillColorHex, part.stroke?.widthPt])).toEqual([
      ['00FF00', undefined],
      [undefined, 4],
      [undefined, 4],
    ]);
    expect(parts[0]!.paths).toEqual(paths);
  });
});

describe('a parallel', () => {
  it('of a circle is a circle', () => {
    const [path] = box(100, 100, 'ellipse');
    for (const off of [10, -10, -40]) {
      const beside = parallelTo(path!.segments, off);
      expect(beside.at(-1)).toEqual({ op: 'close' });
      for (const [x, y] of points(beside)) {
        expect(Math.hypot(x - 50, y - 50)).toBeCloseTo(50 - off, 1);
      }
    }
  });

  it('has a sharp corner where a round one is narrower than it is far off', () => {
    const [path] = box(100, 60, 'roundRect');
    const inside = parallelTo(path!.segments, 20);
    const seen = new Set(
      points(inside).map(([x, y]) => `${String(Math.round(x))},${String(Math.round(y))}`),
    );
    expect([...seen].sort()).toEqual(['20,20', '20,40', '80,20', '80,40']);
  });

  it('cuts a curve back to where the next line begins', () => {
    // Half a circle and its chord: the corners inside lie on both.
    const [path] = box(100, 100, 'flowChartDelay');
    const inside = points(parallelTo(path!.segments, -10));
    expect(Math.min(...inside.map(([x]) => x))).toBeCloseTo(10, 6);
    expect(Math.min(...inside.map(([, y]) => y))).toBeCloseTo(10, 1);
  });
});

describe('a line of several in a deck', () => {
  const deck = buildPptx([
    '<p:sp><p:nvSpPr><p:cNvPr id="2" name="B"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>' +
      '<a:xfrm><a:off x="1270000" y="1270000"/><a:ext cx="1270000" cy="762000"/></a:xfrm>' +
      '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:ln w="152400" cmpd="tri"><a:solidFill>' +
      '<a:srgbClr val="FF0000"/></a:solidFill></a:ln></p:spPr></p:sp>',
  ]);

  it('is drawn in SVG and HTML, with no loss told', async () => {
    for (const format of ['svg', 'html'] as const) {
      const { bytes, losses } = await Ream.parse(deck).convertWithReport(format, { fonts: ARIMO });
      const widths = [...strFromU8(bytes).matchAll(/stroke-width="([\d.]+)"/gu)];
      expect(widths.map((m) => m[1])).toEqual(['2', '4', '2']);
      expect(losses).toEqual([]);
    }
  });

  it('is one line where LibreOffice’s look is asked for', async () => {
    const svg = strFromU8(
      await Ream.parse(deck).convert('svg', { layoutProfile: 'libreoffice', fonts: ARIMO }),
    );
    expect(svg.match(/stroke-width="[\d.]+"/gu)).toEqual(['stroke-width="12"']);
  });

  it.each([
    ['dbl', 'double', []],
    ['tri', 'solid', ['a line of several round a picture is drawn as one']],
  ])('frames a picture in HTML as far as a border can, %s', async (cmpd, style, told) => {
    const framed = buildPptx(
      [
        '<p:pic><p:nvPicPr><p:cNvPr id="3" name="P"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>' +
          '<p:blipFill><a:blip r:embed="rId9"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr>' +
          '<a:xfrm><a:off x="1270000" y="1270000"/><a:ext cx="1270000" cy="762000"/></a:xfrm>' +
          `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:ln w="76200" cmpd="${cmpd}"><a:solidFill>` +
          '<a:srgbClr val="FF0000"/></a:solidFill></a:ln></p:spPr></p:pic>',
      ],
      {
        media: { 'ppt/media/a.png': buildTinyPng(4, 4, [200, 60, 60, 255]) },
        slideRels: [
          '<Relationship Id="rId9" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/a.png"/>',
        ],
      },
    );
    const { bytes, losses } = await Ream.parse(framed).convertWithReport('html');
    expect(strFromU8(bytes)).toContain(`border:6pt ${style} #FF0000`);
    expect(losses.map((loss) => loss.detail)).toEqual(told);
  });
});
