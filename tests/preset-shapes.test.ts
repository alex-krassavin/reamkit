// §20.1.10.55 — every preset shape, held to what Excel for Mac prints of it.

import { describe, expect, it } from 'vitest';

import { EXCEL_PRESETS } from './fixtures/excel-presets';
import type { PathSegment } from '@/core/vector';
import { isKnownPreset, presetPaths, presetTextRect } from '@/core/drawingml/preset-geometry';

type Place = readonly [number, number];

/** The straight pieces an outline is made of, each of its curves cut in thirty-two. */
function pieces(segments: ReadonlyArray<PathSegment>): Array<readonly [Place, Place]> {
  const out: Array<readonly [Place, Place]> = [];
  let start: Place = [0, 0];
  let at: Place = [0, 0];
  for (const s of segments) {
    if (s.op === 'move') {
      start = [s.x, s.y];
      at = start;
      continue;
    }
    const from = at;
    if (s.op === 'cubic') {
      for (let i = 1; i <= 32; i++) {
        const t = i / 32;
        const mix = (a: number, b: number, c: number, d: number): number =>
          (1 - t) ** 3 * a + 3 * t * (1 - t) ** 2 * b + 3 * t * t * (1 - t) * c + t ** 3 * d;
        const to: Place = [mix(from[0], s.x1, s.x2, s.x), mix(from[1], s.y1, s.y2, s.y)];
        out.push([at, to]);
        at = to;
      }
      continue;
    }
    const to: Place = s.op === 'line' ? [s.x, s.y] : start;
    out.push([at, to]);
    at = to;
  }
  return out;
}

function distance([x, y]: Place, [[x1, y1], [x2, y2]]: readonly [Place, Place]): number {
  const [dx, dy] = [x2 - x1, y2 - y1];
  const long = dx * dx + dy * dy;
  const t = long === 0 ? 0 : Math.min(1, Math.max(0, ((x - x1) * dx + (y - y1) * dy) / long));
  return Math.hypot(x - x1 - t * dx, y - y1 - t * dy);
}

const PRINTED = EXCEL_PRESETS.map((line) => {
  const [name, box, stated, places, corner] = line.split('|') as [
    string,
    string,
    string,
    string,
    string,
  ];
  const [w, h] = box.split('x').map(Number) as [number, number];
  const adjust = new Map(
    stated === ''
      ? []
      : stated.split(' ').map((guide): [string, number] => {
          const [key, value] = guide.split('=');
          return [key!, Number(value)];
        }),
  );
  const read = (place: string): Place => place.split(',').map(Number) as [number, number];
  return { name, w, h, adjust, places: places.split(' ').map(read), corner: read(corner) };
});

// Excel gives the words of a shape that is lines alone no room; we leave them the box.
const LINES_ALONE = new Set(['line', 'lineInv', 'chartPlus', 'chartStar', 'chartX']);

describe('the preset shapes beside what Excel prints of them', () => {
  it('has them all', () => {
    expect(new Set(PRINTED.map(({ name }) => name)).size).toBe(186);
    expect(PRINTED.filter(({ name }) => !isKnownPreset(name))).toEqual([]);
  });

  it("goes through every place Excel's line goes through", () => {
    const off = PRINTED.flatMap(({ name, w, h, adjust, places }) => {
      const drawn = (presetPaths(name, w, h, adjust) ?? [])
        .filter((path) => path.unstroked !== true)
        .flatMap((path) => pieces(path.segments));
      const most = Math.max(
        ...places.map(([x, y]) => Math.min(...drawn.map((piece) => distance([x, h - y], piece)))),
      );
      return most < 0.6 ? [] : [`${name} ${w}x${h}: ${most.toFixed(1)} pt off`];
    });
    expect(off).toEqual([]);
  });

  it('sets the words in the rectangle Excel sets them in', () => {
    const off = PRINTED.flatMap(({ name, w, h, adjust, corner }) => {
      if (LINES_ALONE.has(name)) return [];
      const insets = presetTextRect(name, w, h, adjust);
      const [right, bottom] = [w - (insets?.right ?? 0), h - (insets?.bottom ?? 0)];
      // A letter wider than its rectangle runs out of it on both sides.
      if (right - (insets?.left ?? 0) < 6) return [];
      const most = Math.max(Math.abs(right - corner[0]), Math.abs(bottom - corner[1]));
      return most < 1 ? [] : [`${name} ${w}x${h}: ${right},${bottom} for ${corner.join()}`];
    });
    expect(off).toEqual([]);
  });
});
