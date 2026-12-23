// The outline of a freeform as the binary drawing ([MS-ODRAW] §2.3.6.8) and VML
// (§14.1.4) write it: the same pieces under other names, so each is held to the
// same places. Which way the arcs go, and what is left unfilled or without its
// line, is as Excel for Mac drew the .xls it had saved of our probe cg1.

import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import { buildXls, msoDrawingShapesRec, numberRec, pathProps } from './fixtures/build-xls';
import type { ShapeBlock } from '@/core/document-model';
import type { PathSegment } from '@/core/vector';
import { buildShapePaths } from '@/core/drawingml/shape-render';
import { readXlsToSheetDoc } from '@/excel/xls/biff-reader';
import { readDocx } from '@/word/docx-reader';

const MOVE = 0x4000;
const LINE = 0x0001;
const CLOSE = 0x6001;
const END = 0x8000;
const escape = (code: number, vertices = 0): number => 0xa000 | (code << 8) | vertices;
const NO_FILL = escape(0x0a);
const NO_LINE = escape(0x0b);

type Place = readonly [number, number];

interface Drawn {
  readonly places: ReadonlyArray<Place>;
  readonly filled: boolean;
  readonly lined: boolean;
}

/** Where the paths of a shape 100 by 100 go, counted from its top left. */
function drawn(shape: ShapeBlock): Array<Drawn> {
  return buildShapePaths(shape.geometry, 100, 100).map((path) => ({
    places: along(path.segments),
    filled: path.fillMode !== 'none',
    lined: path.unstroked !== true,
  }));
}

function along(segments: ReadonlyArray<PathSegment>): Array<Place> {
  const out: Array<Place> = [];
  let at: Place = [0, 0];
  for (const s of segments) {
    if (s.op === 'close') continue;
    if (s.op === 'cubic')
      for (const t of [0.25, 0.5, 0.75]) {
        const mix = (a: number, b: number, c: number, d: number): number =>
          (1 - t) ** 3 * a + 3 * t * (1 - t) ** 2 * b + 3 * t * t * (1 - t) * c + t ** 3 * d;
        out.push([mix(at[0], s.x1, s.x2, s.x), 100 - mix(at[1], s.y1, s.y2, s.y)]);
      }
    out.push([s.x, 100 - s.y]);
    at = [s.x, s.y];
  }
  return out;
}

const ends = ({ places }: Drawn): ReadonlyArray<Place> => [places[0]!, places.at(-1)!];
const near = (place: Place): ReadonlyArray<unknown> =>
  place.map((v): unknown => expect.closeTo(v, 1));

const losses: Array<string> = [];

function binary(
  vertices: ReadonlyArray<Place>,
  segments: ReadonlyArray<number>,
  sides: Parameters<typeof pathProps>[2] = [0, 0, 1000, 1000],
): ShapeBlock {
  losses.length = 0;
  const shape = { shapeType: 0, props: pathProps(vertices, segments, sides) };
  return readXlsToSheetDoc(
    buildXls({
      sheets: [{ name: 'S', records: [numberRec(0, 0, 1), msoDrawingShapesRec([shape])] }],
    }),
    (loss) => losses.push(loss.detail),
  ).sheets[0]!.shapes?.[0] as ShapeBlock;
}

function vml(path: string, attrs = 'coordsize="1000,1000"'): ShapeBlock {
  const style = 'position:absolute;margin-left:0;margin-top:0;width:100pt;height:100pt';
  const { doc } = readDocx(
    buildDocxFromBody(
      `<w:p><w:r><w:pict xmlns:v="urn:schemas-microsoft-com:vml"><v:shape style="${style}" ${attrs} path="${path}"/></w:pict></w:r></w:p>`,
    ),
  );
  return doc.body.flatMap((el) => (el.kind === 'shape' ? [el.shape] : []))[0]!;
}

// The box of an ellipse in the middle of the space, twice as wide as it is high,
// and places on the rays to its right, foot, left and top.
const BOX: ReadonlyArray<Place> = [
  [100, 300],
  [900, 700],
];
const RIGHT: Place = [2000, 500];
const FOOT: Place = [500, 5000];
const TOP: Place = [500, 0];

describe('the outline of a freeform', () => {
  it.each([
    ['with the clock', binary([...BOX, RIGHT, FOOT], [escape(6, 4), END])],
    ['with the clock, in VML', vml('wr100,300,900,700,2000,500,500,5000e')],
  ])('goes round an ellipse from ray to ray, %s', (_, shape) => {
    const [path] = drawn(shape);
    expect(ends(path!)).toEqual([near([90, 50]), near([50, 70])]);
    expect(path!.places).toHaveLength(5); // one quarter
    for (const [x, y] of path!.places)
      expect(((x - 50) / 40) ** 2 + ((y - 50) / 20) ** 2).toBeCloseTo(1, 2);
  });

  it.each([
    ['against the clock', binary([...BOX, RIGHT, FOOT], [escape(4, 4), END])],
    ['against the clock, in VML', vml('ar100,300,900,700,2000,500,500,5000e')],
  ])('goes round the other way, %s', (_, shape) => {
    const [path] = drawn(shape);
    expect(ends(path!)).toEqual([near([90, 50]), near([50, 70])]);
    expect(Math.min(...path!.places.map(([, y]) => y))).toBeCloseTo(30, 1);
  });

  it.each([
    ['binary', binary([...BOX, RIGHT, RIGHT], [escape(6, 4), END])],
    ['VML', vml('wr100,300,900,700,2000,500,2000,500e')],
  ])('goes round once where both rays are one, %s', (_, shape) => {
    const [path] = drawn(shape);
    const across = path!.places.map(([x]) => x);
    expect(ends(path!)).toEqual([near([90, 50]), near([90, 50])]);
    expect(Math.min(...across)).toBeCloseTo(10, 1);
  });

  it.each([
    ['binary', binary([[0, 500], ...BOX, TOP, RIGHT], [MOVE, escape(5, 4), END])],
    ['VML', vml('m,500wa100,300,900,700,500,,2000,500e')],
  ])('is led to an arc by a line where the arc says so, %s', (_, shape) => {
    const [path, ...more] = drawn(shape);
    expect(more).toEqual([]);
    expect(path!.places.slice(0, 2)).toEqual([near([0, 50]), near([50, 30])]);
    expect(path!.places.at(-1)).toEqual(near([90, 50]));
  });

  it.each([
    [
      'binary',
      binary(
        [
          [0, 500],
          [500, 0],
          [1000, 500],
        ],
        [MOVE, escape(7, 2), END],
      ),
    ],
    ['VML', vml('m,500qx500,,1000,500e')],
  ])('takes quarters of an ellipse, setting out by turns along either axis, %s', (_, shape) => {
    const [path] = drawn(shape);
    // The first sets out to the right and arrives going up, the second the other way about.
    const [, , middle, , end] = path!.places;
    expect(middle).toEqual(near([50 * Math.SQRT1_2, 50 * Math.SQRT1_2]));
    expect(end).toEqual(near([50, 0]));
    expect(path!.places.at(-1)).toEqual(near([100, 50]));
  });

  it.each([
    [
      'binary',
      binary(
        [
          [0, 1000],
          [0, 0],
          [1000, 0],
          [1000, 1000],
        ],
        [MOVE, escape(9, 2), LINE, END],
      ),
    ],
    ['VML', vml('m,1000qb,,1000,l1000,1000e')],
  ])('bends towards the control points of quadratic curves, %s', (_, shape) => {
    const [path] = drawn(shape);
    // Between two control points a curve ends half way.
    expect(path!.places).toContainEqual(near([50, 0]));
    expect(path!.places[2]).toEqual(near([12.5, 25]));
    expect(path!.places.at(-1)).toEqual(near([100, 100]));
  });

  const SQUARE = (x: number): Array<Place> => [
    [x, 0],
    [x + 300, 0],
    [x + 300, 300],
  ];
  it.each([
    [
      'binary',
      binary(
        [...SQUARE(0), ...SQUARE(350), ...SQUARE(700)],
        [
          [MOVE, NO_LINE, LINE, LINE, CLOSE],
          [MOVE, NO_FILL, LINE, LINE, CLOSE, END],
          [MOVE, LINE, LINE, CLOSE, END],
        ].flat(),
      ),
    ],
    ['VML', vml('m,nsl300,,300,300xem350,nfl650,,650,300xem700,l1000,,1000,300xe')],
  ])('leaves a stretch without its fill or its line, %s', (_, shape) => {
    expect(drawn(shape).map(({ filled, lined }) => [filled, lined])).toEqual([
      [true, false],
      [false, true],
      [true, true],
    ]);
  });

  it('counts its places in 21600ths of the box where it does not say in what', () => {
    const place: Place = [10800, 10800];
    const [path] = drawn(binary([[0, 0], place, [0, 10800]], [MOVE, LINE, LINE, CLOSE, END], []));
    expect(path!.places[1]).toEqual(near([50, 50]));
  });

  it('does not draw half of an outline with a piece it has no rule for', () => {
    expect(binary([...BOX, [0, 90]], [MOVE, escape(2, 3), END])).toBeUndefined();
    expect(losses).toEqual(['a freeform whose path cannot be read is not drawn']);
    expect(vml('m,al500,500,400,200,0,90e').geometry.kind).toBe('preset');
  });
});
