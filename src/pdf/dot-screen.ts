// See-through colour for a file that may hold no transparency (PDF/A-1, ISO
// 19005-1 §6.4), as a printing press makes it: the colour goes down whole, but
// only on some of the dots of a fine grid, and the rest of them let through
// what lies underneath. The grid is a one-bit image mask (ISO 32000-1
// §8.9.6.2), which every version of PDF has.

import { zlibSync } from 'fflate';
import type { GradientPoint } from '@/pdf/page-ground';
import type { PdfRef } from '@/pdf/objects';
import type { PdfDocument } from '@/pdf/writer';

import { hexOf, over } from '@/pdf/page-ground';
import { name, stream } from '@/pdf/objects';

/**
 * The width of a dot, in points: 300 to the inch. Finer ones print no better,
 * and make a page's masks larger.
 */
export const DOT_PT = 0.24;

/** The dots that make up one tone, across and down. */
const CELL = 8;

/** How far apart the plain colours a gradient's dots are painted in lie, of 255. */
const COLOUR_STEP = 16;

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
  const rowBytes = Math.ceil(width / 8);
  const bits = new Uint8Array(rowBytes * height);
  for (let y = 0; y < height; y++) {
    for (let x = 0; x < width; x++) {
      if (alphaAt(x, y) <= threshold(x, y, pattern)) bits[y * rowBytes + (x >> 3)]! |= bitOf(x);
    }
  }
  return zlibSync(bits);
}

/** How dense a tone must be for a dot of the grid to be painted, 0…1. */
function threshold(x: number, y: number, pattern: 0 | 1): number {
  return (ORDERS[pattern][(y % CELL) * CELL + (x % CELL)]! + 0.5) / (CELL * CELL);
}

/** The bit of a mask's byte a column has. */
const bitOf = (x: number): number => 0x80 >> (x & 7);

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
      const share = tone / (CELL * CELL);
      resourceName = this.enter(
        across,
        down,
        dotMask(across, down, () => share, pattern),
      );
      this.even.set(key, resourceName);
    }
    return { resourceName, x, y, width: across * DOT_PT, height: down * DOT_PT };
  }

  /**
   * The screens of a gradient, one for each of the plain colours its dots are
   * painted in. A gradient is a colour like any other (a shading pattern, ISO
   * 32000-1 §8.7.4), which one mask could be painted in whole; but poppler gives
   * it about twice its share wherever a dot covers a part of a pixel only. Between two of its stops the colours are
   * {@link COLOUR_STEP} apart at the most, and a dot between two of them takes
   * the one or the other, as often as it is near to it.
   *
   * @param box     The part of the page to cover.
   * @param at      What the gradient paints at a point of the page, in its y-up frame.
   * @param pattern Which of the two patterns the dots fill up in.
   * @returns The screens, each with its colour as 6-hex. No two have a dot in common.
   */
  shaded(
    box: ScreenBox,
    at: (x: number, y: number) => GradientPoint,
    pattern: 0 | 1,
  ): Array<{ readonly colorHex: string; readonly screen: PlacedScreen }> {
    const { x, y, columns, rows } = onGrid(box);
    const rowBytes = columns / 8;
    interface Ink {
      readonly bits: Uint8Array;
      first: number;
      last: number;
    }
    const inks = new Map<string, Ink>();
    const other = pattern === 0 ? 1 : 0;
    for (let row = 0; row < rows; row++) {
      for (let column = 0; column < columns; column++) {
        const point = at(x + (column + 0.5) * DOT_PT, y + (rows - row - 0.5) * DOT_PT);
        if (point.alpha <= threshold(column, row, pattern)) continue;
        const { from, share, to } = point;
        const apart = Math.max(...to.map((v, i) => Math.abs(v - from[i]!)));
        const steps = Math.max(1, Math.ceil(apart / COLOUR_STEP));
        const step = Math.floor(share * steps + threshold(column, row, other));
        const colorHex = hexOf(over(to, step / steps, from));
        let ink = inks.get(colorHex);
        if (!ink) {
          ink = { bits: new Uint8Array(rowBytes * rows).fill(0xff), first: row, last: row };
          inks.set(colorHex, ink);
        }
        ink.last = row;
        ink.bits[row * rowBytes + (column >> 3)]! &= ~bitOf(column);
      }
    }
    return [...inks].map(([colorHex, { bits, first, last }]) => {
      const height = last - first + 1;
      const mask = zlibSync(bits.subarray(first * rowBytes, (last + 1) * rowBytes));
      const screen = {
        resourceName: this.enter(columns, height, mask),
        x,
        y: y + (rows - last - 1) * DOT_PT,
        width: columns * DOT_PT,
        height: height * DOT_PT,
      };
      return { colorHex, screen };
    });
  }

  /** Enters a mask into the document, its rows as {@link dotMask} gives them. */
  private enter(width: number, height: number, rows: Uint8Array): string {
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
      rows,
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
