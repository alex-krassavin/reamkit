import { describe, expect, it } from 'vitest';

import type { LineEnd, ShapeLine } from '@/core/document-model';
import type { PathSegment, StrokeStyle, VectorPath } from '@/core/vector';
import type { EndedLine } from '@/core/drawingml/line-ends';
import { endedLine } from '@/core/drawingml/line-ends';
import { pt } from '@/core/ir';

// The heads a line ends in, by Excel for Mac's print of our probe cg2: a line of
// 100 points and every kind and size of head, from a quarter of a point to six.

type Size = NonNullable<LineEnd['width']>;
const end = (type: LineEnd['type'], width: Size = 'med', length: Size = 'med'): LineEnd => ({
  type,
  width,
  length,
});
const line = (x0: number, y0: number, x1: number, y1: number): Array<PathSegment> => [
  { op: 'move', x: x0, y: y0 },
  { op: 'line', x: x1, y: y1 },
];
const ACROSS: ReadonlyArray<VectorPath> = [{ segments: line(0, 0, 100, 0) }];
const BOX: Array<PathSegment> = [...line(0, 0, 40, 0), { op: 'line', x: 40, y: 40 }];

const ended = (
  widthPt: number,
  ends: Pick<ShapeLine, 'headEnd' | 'tailEnd'>,
  paths = ACROSS,
  isFilled = false,
  look: Partial<StrokeStyle> = {},
): EndedLine =>
  endedLine(
    paths,
    { width: pt(widthPt), ...ends },
    { colorHex: 'FF0000', widthPt, ...look },
    isFilled,
  )!;

const points = (path: VectorPath | undefined): Array<ReadonlyArray<number>> =>
  path!.segments.flatMap((s) => (s.op === 'close' ? [] : [[s.x, s.y].map((v) => +v.toFixed(2))]));
const xs = (path: VectorPath | undefined): Array<number> => points(path).map(([x]) => x!);

describe('the head of a line', () => {
  it('is 2, 3 or 5 times as long and as wide as the line, and as one of two points at least', () => {
    const triangle = (widthPt: number, width?: Size, length?: Size): unknown =>
      points(ended(widthPt, { headEnd: end('triangle', width, length) }).heads[0]);
    const medium = [
      [0, 0],
      [6, 3],
      [6, -3],
    ];
    for (const thin of [0.25, 1, 2]) expect(triangle(thin)).toEqual(medium);
    expect(triangle(6)).toEqual(medium.map(([x, y]) => [x! * 3, y! * 3]));
    expect(triangle(4.5, 'sm', 'sm')?.toString()).toBe('0,0,9,4.5,9,-4.5');
    expect(triangle(4.5, 'lg', 'lg')?.toString()).toBe('0,0,22.5,11.25,22.5,-11.25');
    expect(triangle(2, 'sm', 'lg')?.toString()).toBe('0,0,10,2,10,-2');
  });

  it('is cut in at the back where it is a stealth one, by 1, 2 or 3 of its five', () => {
    const notch = (length: Size): number =>
      xs(ended(1, { headEnd: end('stealth', 'med', length) }).heads[0])[2]!;
    expect([notch('sm'), notch('med'), notch('lg')]).toEqual([2, 4, 6]);
  });

  it('has its middle on the end of the line where it is a diamond or an oval', () => {
    const { heads, paths } = ended(2, {
      headEnd: end('oval', 'sm', 'lg'),
      tailEnd: end('diamond', 'lg', 'sm'),
    });
    expect([Math.min(...xs(heads[0])), Math.max(...xs(heads[0]))]).toEqual([-5, 5]);
    expect(Math.max(...points(heads[0]).map(([, y]) => y!))).toBe(2);
    expect([Math.min(...xs(heads[1])), Math.max(...xs(heads[1]))]).toEqual([98, 102]);
    expect(xs(paths[0])).toEqual([0, 100]);
  });

  it('is two strokes as thick as the line where it is an open arrow, their tip on the end', () => {
    // The outline's first corners in the print, from the line's end.
    const at = (widthPt: number): unknown =>
      points(ended(widthPt, { tailEnd: end('arrow') }).heads[0]).slice(0, 2);
    expect(at(1)).toEqual([
      [100, 0],
      [93.26, -3.93],
    ]);
    expect(at(6)).toEqual([
      [100, 0],
      [77.56, -13.09],
    ]);
  });
});

describe('the line that ends in a head', () => {
  const stops = (widthPt: number, headEnd: LineEnd, look?: Partial<StrokeStyle>): number =>
    xs(ended(widthPt, { headEnd }, ACROSS, false, look).paths[0])[0]!;

  it('stops inside it and does not reach its tip', () => {
    expect([1, 3, 6].map((w) => stops(w, end('triangle')))).toEqual([5, 7.5, 15]);
    expect([1, 6].map((w) => stops(w, end('stealth')))).toEqual([4, 12]);
    expect([0.25, 1, 6].map((w) => stops(w, end('arrow')))).toEqual([0.25, 0.99, 5.95]);
  });

  it('stops at its back where both are see-through', () => {
    expect(stops(3, end('triangle'), { alpha: 0.5 })).toBe(9);
  });

  it('is gone where the head is longer than it', () => {
    const { paths, heads } = ended(1, { headEnd: end('triangle') }, [
      { segments: line(0, 0, 4, 0) },
    ]);
    expect(paths[0]?.segments).toEqual([]);
    expect(xs(heads[0])).toEqual([0, 6, 6]);
  });

  it('is cut on a curve where the curve leaves the tip, and the head lies on that chord', () => {
    // The print's cubic: 80 wide, 50 deep, 2 thick, its first head from (321, 162).
    const bend: PathSegment = { op: 'cubic', x1: 0, y1: 50, x2: 80, y2: 50, x: 80, y: 0 };
    const curve = [{ segments: [{ op: 'move' as const, x: 0, y: 0 }, bend] }];
    const { heads, paths } = ended(2, { headEnd: end('triangle') }, curve);
    const print = [0, 0, -2.58, 6.19, 3.41, 5.78];
    for (const [i, v] of points(heads[0]).flat().entries()) expect(v).toBeCloseTo(print[i]!, 1);
    const [x, y] = points(paths[0])[0]!;
    expect(Math.hypot(x!, y!)).toBeCloseTo(5, 1);
    expect(paths[0]?.segments[1]).toMatchObject({ op: 'cubic', x: 80, y: 0 });
  });
});

describe('a shape of several lines', () => {
  const both = { headEnd: end('triangle'), tailEnd: end('oval') };
  const [upper, lower] = [line(0, 40, 100, 40), line(0, 0, 100, 0)];

  it('has a head on the first path and a tail on the last', () => {
    const { heads } = ended(1, both, [{ segments: upper }, { segments: lower }]);
    expect(heads.map((head) => points(head)[0])).toEqual([
      [0, 40],
      [103, 0],
    ]);
  });

  it('has both on every open piece of one path', () => {
    const { heads } = ended(1, both, [{ segments: [...upper, ...lower] }]);
    expect(heads).toHaveLength(4);
  });

  it('has none on a path that ends where it began, closed or not', () => {
    const closed: VectorPath = { segments: [...BOX, { op: 'close' }] };
    const byHand: VectorPath = { segments: [...BOX, { op: 'line', x: 0, y: 0 }] };
    const at = (paths: ReadonlyArray<VectorPath>): EndedLine | undefined => ended(1, both, paths);
    expect(at([closed])).toBeUndefined();
    expect(at([byHand])).toBeUndefined();
    for (const paths of [
      [closed, { segments: lower }],
      [{ segments: lower }, closed],
    ]) {
      expect(at(paths)?.heads.map((head) => points(head)[0])).toEqual([
        [0, 0],
        [103, 0],
      ]);
      expect(at(paths)?.paths).toContainEqual(closed);
    }
  });

  it('keeps its fill whole where its line is cut', () => {
    const { paths } = ended(1, { headEnd: end('triangle') }, [{ segments: BOX }], true);
    expect(paths).toHaveLength(2);
    expect(paths[0]).toEqual({ segments: BOX, unstroked: true });
    expect(paths[1]?.fillMode).toBe('none');
    expect(xs(paths[1])).toEqual([5, 40, 40]);
  });
});
