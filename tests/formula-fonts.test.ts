// The faces MathType sets a formula's signs in: MT Extra and MT Symbol by their
// tables, Fences as the formulas of 23884_defense_FINAL_OOimport_edit.ppt show
// it, whose equation objects say what each of their pictures draws. A computer
// without the faces drew the letters at their codes.

import { describe, expect, it } from 'vitest';

import type { PicturePrim } from '@/core/metafile/picture';
import { readEmf } from '@/core/metafile/emf';
import { readWmf } from '@/core/metafile/wmf';

const i16 = (...values: Array<number>): Array<number> =>
  values.flatMap((v) => [v & 0xff, (v >> 8) & 0xff]);
const i32 = (...values: Array<number>): Array<number> =>
  values.flatMap((v) => i16(v & 0xffff, v >> 16));
const ascii = (s: string): Array<number> => Array.from(s, (c) => c.charCodeAt(0));
const zeros = (n: number): Array<number> => new Array<number>(n).fill(0);
const meta = (fn: number, params: Array<number>): Array<number> => [
  ...i32(3 + params.length / 2),
  ...i16(fn),
  ...params,
];

/** What a WMF of 2000 by 2000 draws: a text in a face 100 units tall, at (40, 500) on its baseline. */
function drawn(
  face: string,
  ...texts: ReadonlyArray<readonly [string, number]>
): Array<PicturePrim> {
  const name = ascii(face.padEnd(32, '\0'));
  const text = ([s, y]: readonly [string, number]): Array<number> =>
    meta(0x0a32, [...i16(y, 40, s.length, 0), ...ascii(s), ...zeros(s.length % 2)]);
  return [
    ...readWmf(
      new Uint8Array([
        ...[0xd7, 0xcd, 0xc6, 0x9a],
        ...i16(0, 0, 0, 2000, 2000, 1440, 0, 0, 0),
        ...i16(1, 9, 0x300, 0, 0, 0, 0, 0, 0),
        // Text on its baseline, then the face, made and selected.
        ...meta(0x012e, i16(24)),
        ...meta(0x02fb, [...i16(-100, 0, 0, 0, 400), ...zeros(8), ...name]),
        ...meta(0x012d, i16(0)),
        ...texts.flatMap(text),
        ...meta(0, []),
      ]),
    ).prims,
  ];
}

/** Texts as `characters face size baseline`. */
const told = (prims: ReadonlyArray<PicturePrim>): Array<string> =>
  prims.map((p) =>
    p.kind === 'text'
      ? `${p.text} ${p.fontFamily ?? ''} ${p.sizeLu.toFixed(1)} ${p.y.toFixed(1)}`
      : p.kind,
  );

/** The corners of an outline's box: left, top, right, bottom. */
const boxOf = (prim: PicturePrim): Array<number> => {
  const points = prim.kind === 'path' ? prim.paths.flatMap((path) => path.segments) : [];
  const at = points.flatMap((s) => ('x' in s ? [s] : []));
  const [xs, ys] = [at.map((p) => p.x), at.map((p) => p.y)];
  return [Math.min(...xs), Math.min(...ys), Math.max(...xs), Math.max(...ys)];
};

describe('the signs of a formula in MathType’s faces', () => {
  it('are MT Extra’s: the hat over a letter, the dots, the script l', () => {
    expect(told(drawn('MT Extra', ['$', 500], ['K', 500], ['M', 500], ['l', 500]))).toEqual([
      'ˆ Times New Roman 100.0 500.0',
      '… Times New Roman 100.0 500.0',
      '⋮ Times New Roman 100.0 500.0',
      'ℓ Times New Roman 100.0 500.0',
    ]);
  });

  it('are Symbol’s in MT Symbol', () => {
    expect(told(drawn('MT Symbol', ['t', 500], ['a-', 500]))).toEqual([
      'τ Symbol 100.0 500.0',
      'α− Symbol 100.0 500.0',
    ]);
  });

  it('are parentheses, braces and the integral in Fences, drawn at half its size or some more', () => {
    const signs = told(drawn('Fences', ['a', 500], ['f', 500], ['c', 500], ['n', 500], ['z', 500]));
    expect(signs).toEqual([
      '( Times New Roman 50.0 500.0',
      ') Times New Roman 50.0 500.0',
      '( Times New Roman 64.5 508.7',
      '{ Times New Roman 58.4 493.4',
      '∫ Times New Roman 50.0 500.0',
    ]);
  });

  it('join the pieces of a tall bracket without a gap, its upright on the outer side', () => {
    // The spacing of the matrices in the deck: 0.48 of the size.
    const left = drawn('Fences', ['L', 500], ['M', 548], ['N', 596]).map(boxOf);
    const right = drawn('Fences', ['O', 500], ['P', 548], ['Q', 596]).map(boxOf);
    for (const pieces of [left, right]) {
      expect(pieces).toHaveLength(3);
      expect(pieces[1]![1]).toBeLessThan(pieces[0]![3]!);
      expect(pieces[2]![1]).toBeLessThan(pieces[1]![3]!);
      expect(pieces[1]![2]! - pieces[1]![0]!).toBeLessThan(5);
      expect(pieces[0]![2]! - pieces[0]![0]!).toBeGreaterThan(15);
    }
    expect(left[1]![0]).toBeCloseTo(left[0]![0]!, 6);
    expect(right[1]![2]).toBeCloseTo(right[0]![2]!, 6);
  });

  it('leaves a code of Fences no file explains, and any other face, as they are', () => {
    expect(told(drawn('Fences', ['g', 500]))).toEqual(['g Fences 100.0 500.0']);
    expect(told(drawn('Arial', ['a$K', 500]))).toEqual(['a$K Arial 100.0 500.0']);
  });

  it('are read in an EMF too', () => {
    const utf16 = (s: string): Array<number> => i16(...ascii(s));
    const emr = (type: number, body: Array<number>): Array<number> => [
      ...i32(type, 8 + body.length),
      ...body,
    ];
    const { prims } = readEmf(
      new Uint8Array([
        ...i32(1, 88, 0, 0, 100, 50, 0, 0, 0, 0),
        ...ascii(' EMF'),
        ...zeros(44),
        ...emr(82, [
          ...i32(1, -20, 0, 0, 0, 400),
          ...zeros(8),
          ...utf16('MT Extra'.padEnd(32, '\0')),
        ]),
        ...emr(37, i32(1)),
        ...emr(84, [
          ...zeros(16),
          ...i32(1, 0, 0, 10, 30, 1, 76, 0),
          ...zeros(16),
          ...i32(0),
          ...utf16('$\0'),
        ]),
        ...emr(14, zeros(12)),
      ]),
    );
    expect(told(prims)).toEqual(['ˆ Times New Roman 20.0 30.0']);
  });
});
