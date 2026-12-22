// See-through colour for a file that may hold no transparency (PDF/A-1, ISO
// 19005-1 §6.4), as a printing press makes it: the colour goes down whole, but
// only on some of the dots of a fine grid, and the rest of them let through
// what lies underneath. The grid is a one-bit image mask (ISO 32000-1
// §8.9.6.2), which every version of PDF has.

import { zlibSync } from 'fflate';
import type { PdfRef } from '@/pdf/objects';
import type { PdfDocument } from '@/pdf/writer';

import { name, stream } from '@/pdf/objects';

/**
 * The width of a dot, in points: 300 to the inch. Finer ones print no better,
 * and make a page's masks larger.
 */
export const DOT_PT = 0.24;

/** The dots that make up one tone, across and down. */
const CELL = 8;

/**
 * The order the dots of a cell fill up in as the colour gets denser, in two
 * patterns. The first is spread as evenly as it can be at every step (B. E.
 * Bayer's matrix): of the four quarters a dot can be in, at three scales, the
 * finest counts most. In the second the middle scale does, so a dot's place in
 * the one says next to nothing about its place in the other, and where two
 * screens lie on each other the lower one shows between the dots of the upper
 * in the share it should.
 */
const ORDERS: readonly [ReadonlyArray<number>, ReadonlyArray<number>] = (() => {
  const quarter = (x: number, y: number, scale: number): number =>
    [0, 2, 3, 1][((y >> scale) & 1) * 2 + ((x >> scale) & 1)]!;
  const order = (scales: readonly [number, number, number], down: number): Array<number> =>
    Array.from({ length: CELL * CELL }, (_, i) => {
      const [x, y] = [i % CELL, (Math.floor(i / CELL) + down) % CELL];
      const [a, b, c] = scales;
      return quarter(x, y, a) * 16 + quarter(x, y, b) * 4 + quarter(x, y, c);
    });
  return [order([0, 1, 2], 0), order([1, 0, 2], 2)];
})();

/**
 * A one-bit mask of `width` by `height` dots, its rows from the top, compressed:
 * 0 where the dot is painted, 1 where it is left out, as an image mask and an
 * explicit mask both read them (ISO 32000-1 §8.9.6.2 and §8.9.6.3).
 *
 * @param width   How many dots across.
 * @param height  How many down.
 * @param alphaAt The opacity at a dot, 0…1, by its column and row.
 * @param pattern Which of the two patterns the dots fill up in.
 * @returns The mask's rows, each padded to a byte, through Flate.
 */
export function dotMask(
  width: number,
  height: number,
  alphaAt: (x: number, y: number) => number,
  pattern: 0 | 1,
): Uint8Array {
  const order = ORDERS[pattern];
  const rowBytes = Math.ceil(width / 8);
  const bits = new Uint8Array(rowBytes * height);
  for (let y = 0; y < height; y++) {
    for (let x = 0; x < width; x++) {
      const isPainted = alphaAt(x, y) * CELL * CELL > order[(y % CELL) * CELL + (x % CELL)]! + 0.5;
      if (!isPainted) bits[y * rowBytes + (x >> 3)]! |= 0x80 >> (x & 7);
    }
  }
  return zlibSync(bits);
}

/** Where a screen lies on the page, in its y-up frame, and the XObject to draw it with. */
export interface PlacedScreen {
  readonly resourceName: string;
  readonly x: number;
  readonly y: number;
  readonly width: number;
  readonly height: number;
}

/** A part of the page, in its y-up frame. */
export interface ScreenBox {
  readonly x0: number;
  readonly y0: number;
  readonly x1: number;
  readonly y1: number;
}

/** The screens of a document, each a `/ImageMask` XObject made when it is first asked for. */
export class DotScreens {
  private readonly even = new Map<string, string>();
  private count = 0;

  /**
   * @param doc      The document the masks go into.
   * @param register Enters a mask into the pages' `/XObject` resources.
   */
  constructor(
    private readonly doc: PdfDocument,
    private readonly register: (resourceName: string, ref: PdfRef) => void,
  ) {}

  /**
   * A screen of one opacity that covers a part of the page. All of the page's
   * screens lie on one grid, so that shapes side by side meet in one pattern.
   *
   * @param alpha   The opacity, 0…1.
   * @param box     The part to cover.
   * @param pattern Which of the two patterns the dots fill up in.
   * @returns The screen, and where to draw it.
   */
  over(alpha: number, box: ScreenBox, pattern: 0 | 1): PlacedScreen {
    const tone = Math.max(0, Math.min(CELL * CELL, Math.round(alpha * CELL * CELL)));
    const { x, y, columns, rows } = onGrid(box);
    // In a few sizes, so that a page of small shapes shares one mask.
    const [across, down] = [roomFor(columns), roomFor(rows)];
    const key = `${String(pattern)} ${String(tone)} ${String(across)} ${String(down)}`;
    let resourceName = this.even.get(key);
    if (resourceName === undefined) {
      resourceName = this.add(across, down, () => tone / (CELL * CELL), pattern);
      this.even.set(key, resourceName);
    }
    return { resourceName, x, y, width: across * DOT_PT, height: down * DOT_PT };
  }

  /**
   * A screen whose opacity changes from place to place, over a part of the page.
   *
   * @param box     The part to cover.
   * @param alphaAt The opacity at a point of the page, in its y-up frame.
   * @param pattern Which of the two patterns the dots fill up in.
   * @returns The screen, and where to draw it.
   */
  varying(box: ScreenBox, alphaAt: (x: number, y: number) => number, pattern: 0 | 1): PlacedScreen {
    const { x, y, columns, rows } = onGrid(box);
    const at = (column: number, row: number): number =>
      alphaAt(x + (column + 0.5) * DOT_PT, y + (rows - row - 0.5) * DOT_PT);
    const resourceName = this.add(columns, rows, at, pattern);
    return { resourceName, x, y, width: columns * DOT_PT, height: rows * DOT_PT };
  }

  private add(
    width: number,
    height: number,
    alphaAt: (column: number, row: number) => number,
    pattern: 0 | 1,
  ): string {
    const resourceName = `Dot${String(this.count++)}`;
    const mask = stream(
      {
        Type: name('XObject'),
        Subtype: name('Image'),
        ImageMask: true,
        Width: width,
        Height: height,
        BitsPerComponent: 1,
        Filter: name('FlateDecode'),
      },
      dotMask(width, height, alphaAt, pattern),
    );
    this.register(resourceName, this.doc.add(mask));
    return resourceName;
  }
}

/** The whole cells of the page's grid that cover a box, whose rows are counted from the top. */
function onGrid(box: ScreenBox): { x: number; y: number; columns: number; rows: number } {
  const step = CELL * DOT_PT;
  const from = (v: number): number => Math.floor(v / step);
  const upTo = (v: number): number => Math.ceil(v / step);
  const [x, y] = [from(box.x0), from(box.y0)];
  return {
    x: x * step,
    y: y * step,
    columns: Math.max(1, upTo(box.x1) - x) * CELL,
    rows: Math.max(1, upTo(box.y1) - y) * CELL,
  };
}

/** The size of mask a length of dots is covered with: the next power of two, at least 128. */
function roomFor(dots: number): number {
  let size = 128;
  while (size < dots) size *= 2;
  return size;
}
