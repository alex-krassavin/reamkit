import { describe, expect, it } from 'vitest';

import { lines, p, pagesOf, picture, t, words } from './fixtures/wrapped-text';
import type { Picture, Profile } from './fixtures/wrapped-text';

// §20.4.2.3 — a paragraph that goes round one drawing after another, and one
// beside a drawing that reaches down to the page's foot (probe wfd in
// .git/wip-wsym/twr, compatibility modes 14 and 15). A page holds 32 lines.

const PROFILES: ReadonlyArray<Profile> = ['word', 'libreoffice'];
const MODES = [14, 15] as const;
/** Where the text of a page stands, a line each: the stretches' x and the line's y. */
const stretches = (page: ReadonlyArray<string>): Array<string> => {
  const down = new Map<string, Array<string>>();
  for (const [, x, y] of page.filter((s) => s.startsWith('n')).map((s) => s.split(' '))) {
    down.set(y!, [...(down.get(y!) ?? []), x!]);
  }
  return [...down].map(([y, xs]) => `${xs.join('+')} at ${y}`);
};

describe('text beside drawings further down (§20.4.2.3 wp:anchor)', () => {
  it('goes round the second of two with full lines between them', () => {
    const at = (x: number): string =>
      p(picture({ h: 40, x }) + picture({ h: 40, y: 80, x }) + t(words(120)));
    for (const profile of PROFILES) {
      for (const mode of MODES) {
        const label = `${profile} ${String(mode)}`;
        // At the left, two lines beside each and two between.
        const [page] = pagesOf(at(0), mode, profile);
        const x = ['132', '132', '72', '72', '132', '132', '72', '72'];
        const down = x.map((from, i) => `${from} at ${String(72 + 20 * i)}`);
        expect(stretches(page!).slice(0, 8), label).toEqual(down);
        // At the right, a word less beside each: 408 pt in, of 468.
        const [other] = pagesOf(at(408), mode, profile);
        const held = other!.filter((s) => s.startsWith('n')).map((s) => Number(/\d+/u.exec(s)));
        const [beside, across] = [held[0]!, held[2]!];
        expect(beside, label).toBeLessThan(across);
        expect(held.slice(0, 7), label).toEqual([
          beside,
          beside,
          across,
          across,
          beside,
          beside,
          across,
        ]);
      }
    }
  });

  it('keeps both sides of a line at the page’s foot on that page', () => {
    // From the 29th line on, 100 pt in and 100 wide, down past the foot.
    const beside: Picture = { from: 'page', x: 172, y: 630, w: 100, h: 140 };
    const body = p(picture(beside) + t('a')) + lines('f', 27) + p(t(words(80)));
    for (const profile of PROFILES) {
      for (const mode of MODES) {
        const label = `${profile} ${String(mode)}`;
        const [first, second] = pagesOf(body, mode, profile);
        const both = [632, 652, 672, 692].map((y) => `72+272 at ${String(y)}`);
        expect(stretches(first!), label).toEqual(both);
        expect(stretches(second!)[0], label).toBe('72 at 72');
      }
    }
  });

  it('begins a page at its head after a page break beside a drawing', () => {
    const broken = t(`${words(2)} `) + '<w:r><w:br w:type="page"/></w:r>' + t(words(20));
    const [first, second] = pagesOf(p(picture({ x: 100, w: 100, h: 60 }) + broken));
    expect(stretches(first!)).toEqual(['72 at 72']);
    expect(stretches(second!)).toEqual(['72 at 72', '72 at 92']);
  });
});
