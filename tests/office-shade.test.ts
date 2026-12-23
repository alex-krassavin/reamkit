import { describe, expect, it } from 'vitest';
import type { OfficeShade } from '@/core/drawingml/office-shade';
import { changedColor, officeGradient } from '@/core/drawingml/office-shade';

// The shaded fill of the formats before DrawingML, as Word for Mac printed a
// grid of them: probes grd15 and grd15b, red or brown first and blue last.
describe('the gradient of a .ppt, a .doc and VML', () => {
  const shade = (over: Partial<OfficeShade> = {}): OfficeShade => ({
    fromHex: 'FF0000',
    toHex: '0000FF',
    angleDeg: 0,
    focusPct: 0,
    turnsWithShape: false,
    ...over,
  });
  const NAMES: Readonly<Record<string, string>> = { FF0000: 'first', '0000FF': 'last' };
  /** Where a shade is one of its two colours, and which way it runs. */
  const read = (over: Partial<OfficeShade>): string => {
    const g = officeGradient(shade(over));
    const ends = g.stops.flatMap((s) => {
      const name = NAMES[s.colorHex];
      return name !== undefined ? [`${name} ${s.offset}`] : [];
    });
    return `${g.angle}: ${ends.join(', ')}`;
  };

  it('begins with its last colour and ends with its first, unless its focus turns it round', () => {
    // Down the page: blue at the top, red at the foot.
    expect(read({})).toBe('90: last 0, first 1');
    expect(read({ focusPct: 100 })).toBe('90: first 0, last 1');
    expect(read({ focusPct: 50 })).toBe('90: first 0, last 0.5, first 1');
    expect(read({ focusPct: -50 })).toBe('90: last 0, first 0.5, last 1');
    expect(read({ focusPct: -100 })).toBe('90: first 0, last 1');
    // Nothing the corpus has: by the standard's words, not by a print.
    expect(read({ focusPct: 25 })).toBe('90: first 0, last 0.25, first 1');
  });

  it('counts its angle from downwards, against the clock', () => {
    const angles = [45, 90, 135, 180, 225, 315, 360];
    expect(angles.map((angleDeg) => read({ angleDeg }).split(':')[0])).toEqual([
      '45',
      '0',
      '315',
      '270',
      '225',
      '135',
      '90',
    ]);
  });

  it('changes its colours round under a negative angle', () => {
    expect(read({ angleDeg: 90 })).toBe('0: last 0, first 1');
    // The other way across the page and the other way round: the same picture.
    expect(read({ angleDeg: -90 })).toBe('180: first 0, last 1');
    expect(read({ angleDeg: 270 })).toBe('180: last 0, first 1');
    // …but not where the shade is folded: red in the middle and not blue.
    expect(read({ angleDeg: 90, focusPct: 50 })).toBe('0: first 0, last 0.5, first 1');
    expect(read({ angleDeg: -90, focusPct: 50 })).toBe('180: last 0, first 0.5, last 1');
    expect(read({ angleDeg: -210, focusPct: 50 })).toBe('300: last 0, first 0.5, last 1');
  });

  it('mixes two colours along a curve, each channel fast from its low end', () => {
    const { stops } = officeGradient(shade({ fromHex: '000000', toHex: 'FFFFFF', focusPct: 100 }));
    // The colour at a share of the way, straight between the stops around it.
    const at = (t: number): number => {
      const i = Math.min(stops.length - 2, Math.floor(t * (stops.length - 1)));
      const [a, b] = [stops[i]!, stops[i + 1]!];
      const grey = (s: typeof a): number => Number.parseInt(s.colorHex.slice(0, 2), 16);
      return grey(a) + ((grey(b) - grey(a)) * (t - a.offset)) / (b.offset - a.offset);
    };
    // Word's print of black to white, read at twelve places.
    const word = [12, 52, 88, 120, 150, 174, 196, 215, 229, 241, 250, 254];
    for (const [i, grey] of word.entries()) {
      expect(Math.abs(at((i + 0.5) / word.length) - grey)).toBeLessThan(i === 0 ? 7 : 4);
    }
    // Brown to its negative: red falls while green stands and blue rises.
    const brown = officeGradient(shade({ fromHex: 'C08040', toHex: '3F7FBF', focusPct: 100 }));
    expect(brown.stops[4]!.colorHex).toBe('9E809D');
    // One colour is one colour.
    expect(officeGradient(shade({ toHex: 'FF0000' })).stops).toEqual([
      { offset: 0, colorHex: 'FF0000' },
      { offset: 1, colorHex: 'FF0000' },
    ]);
  });

  it('lays a list of colours out the same way, evenly between them', () => {
    const colors = [
      { offset: 0, colorHex: 'FF0000' },
      { offset: 0.25, colorHex: 'FFFF00' },
      { offset: 1, colorHex: '0000FF' },
    ];
    const laid = (over: Partial<OfficeShade>): ReadonlyArray<readonly [number, string]> =>
      officeGradient(shade({ colors, ...over })).stops.map((s) => [s.offset, s.colorHex]);
    expect(laid({ focusPct: 100 })).toEqual([
      [0, 'FF0000'],
      [0.25, 'FFFF00'],
      [1, '0000FF'],
    ]);
    expect(laid({})).toEqual([
      [0, '0000FF'],
      [0.75, 'FFFF00'],
      [1, 'FF0000'],
    ]);
    expect(laid({ focusPct: 50 })).toEqual([
      [0, 'FF0000'],
      [0.125, 'FFFF00'],
      [0.5, '0000FF'],
      [0.875, 'FFFF00'],
      [1, 'FF0000'],
    ]);
  });

  it('runs out of a point to the edges, its colours the same way round at any angle', () => {
    const corner = officeGradient(shade({ centre: { x: 0, y: 0 }, angleDeg: -135, focusPct: 100 }));
    expect(corner).toMatchObject({ kind: 'radial', sweep: 'rect', center: { x: 0, y: 0 } });
    expect(corner.stops[0]).toEqual({ offset: 0, colorHex: 'FF0000' });
    const middle = officeGradient(shade({ centre: { x: 0.5, y: 0.5 }, contour: 'oval' }));
    expect(middle).toMatchObject({ kind: 'radial', sweep: 'oval' });
    expect(middle.center).toBeUndefined();
    expect(middle.stops[0]).toEqual({ offset: 0, colorHex: '0000FF' });
  });

  it('is held against the page, or turns with its shape where it says so', () => {
    const turn = { rotationDeg: 90, flipH: true };
    expect(officeGradient(shade({ angleDeg: 90 }), turn).angle).toBe(270);
    expect(officeGradient(shade({ angleDeg: 90, turnsWithShape: true }), turn).angle).toBe(0);
  });

  it('makes a colour of another one', () => {
    expect(changedColor('C08040', 'darken', 51)).toBe('261A0D');
    expect(changedColor('C08040', 'darken', 255)).toBe('C08040');
    expect(changedColor('C08040', 'lighten', 0)).toBe('FFFFFF');
    expect(changedColor('C08040', 'lighten', 127)).toBe('E0C0A0');
    expect(changedColor('C08040', 'add', 64)).toBe('FFC080');
    expect(changedColor('C08040', 'subtract', 64)).toBe('804000');
    expect(changedColor('C08040', 'reversesubtract', 255)).toBe('3F7FBF');
    expect(changedColor('C08040', 'blackwhite', 128)).toBe('FFFF00');
    expect(changedColor('C08040', 'invert', 0)).toBe('3F7FBF');
  });
});
