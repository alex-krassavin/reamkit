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

  it('counts a line once for widow control and w:keepLines, in however many stretches', () => {
    // Words to a line beside the drawing, both sides of it, and to a full one.
    const beside: Picture = { from: 'page', x: 172, y: 630, w: 100, h: 140 };
    const foot = (n: number, pPr: string, fill = 27): string =>
      p(picture(beside) + t('a')) +
      lines('f', fill) +
      p(t(words(n))).replace('<w:pPr>', `<w:pPr>${pPr}`);
    const held = (page: ReadonlyArray<string>, y: number): number =>
      page
        .filter((s) => s.startsWith('n') && s.endsWith(` ${String(y)}`))
        .reduce((sum, s) => sum + Number(/\d+/u.exec(s)), 0);
    for (const profile of PROFILES) {
      for (const mode of MODES) {
        const [first, second] = pagesOf(foot(120, ''), mode, profile);
        const row = held(first!, 632);
        const full = held(second!, 72);
        const label = `${profile} ${String(mode)}`;
        /** The lines of the paragraph on each page. */
        const down = (n: number, pPr: string, fill?: number): Array<number> =>
          pagesOf(foot(n, pPr, fill), mode, profile).map((page) => stretches(page).length);
        // One line over would stand alone on the next page: it takes one along,
        // and the two of them fill more than a line there.
        const over = full - row + 2;
        // …but not in Word up to mode 14, where the last has text at both sides.
        const upTo2010 = profile === 'word' && mode === 14;
        const alone = upTo2010 ? [4, 1] : [3, 2];
        expect(down(4 * row + over, '<w:widowControl/>'), label).toEqual(alone);
        expect(down(4 * row + over, '<w:widowControl w:val="0"/>'), label).toEqual([4, 1]);
        expect(down(4 * row + full + 2, '<w:widowControl/>'), label).toEqual([4, 2]);
        // A word or two over would fill one of two stretches there.
        expect(down(4 * row + 1, '<w:widowControl/>'), label).toEqual(upTo2010 ? [4, 1] : [3, 1]);
        // One line at the foot, of two stretches, goes with the rest.
        expect(down(row + full + 2, '<w:widowControl/>', 30), label).toEqual([0, 2]);
        expect(down(row + full + 2, '<w:widowControl w:val="0"/>', 30), label).toEqual([1, 2]);
        expect(down(4 * row + full + 2, '<w:keepLines/>')[0], label).toBe(0);
      }
    }
  });

  it('counts the line left alone as it would stand beside the drawing, up to mode 14', () => {
    // From the 29th line on at the left, so high; the page ends 4 lines down.
    const foot = (n: number, h: number): string =>
      p(picture({ from: 'page', x: 72, y: 630, w: 200, h }) + t('a')) +
      lines('f', 27) +
      p(t(words(n))).replace('<w:pPr>', '<w:pPr><w:widowControl/>');
    const wordsOf = (page: ReadonlyArray<string>, y: number): number =>
      page
        .filter((s) => s.startsWith('n') && s.endsWith(` ${String(y)}`))
        .reduce((sum, s) => sum + Number(/\d+/u.exec(s)), 0);
    const down = (n: number, h: number, mode: 14 | 15): Array<number> =>
      pagesOf(foot(n, h), mode).map((page) => stretches(page).length);
    const row = wordsOf(pagesOf(foot(80, 140), 14)[0]!, 632);
    expect(row).toBeGreaterThan(2);
    // What is left fills no line there: it takes one along in both modes.
    expect(down(4 * row + 2, 140, 14)).toEqual([3, 1]);
    expect(down(4 * row + 2, 140, 15)).toEqual([3, 1]);
    // It would be two lines there and is one on the next page.
    expect(down(5 * row + 1, 140, 14)).toEqual([4, 1]);
    expect(down(5 * row + 1, 140, 15)[0]).toBe(3);
    // The drawing ends with the page's last line, and the next would be wider.
    expect(down(4 * row + 2, 80, 14)).toEqual([4, 1]);
    expect(down(4 * row + 2, 80, 15)).toEqual([3, 1]);
  });

  it('begins a page at its head after a page break beside a drawing', () => {
    const broken = t(`${words(2)} `) + '<w:r><w:br w:type="page"/></w:r>' + t(words(20));
    const [first, second] = pagesOf(p(picture({ x: 100, w: 100, h: 60 }) + broken));
    expect(stretches(first!)).toEqual(['72 at 72']);
    expect(stretches(second!)).toEqual(['72 at 72', '72 at 92']);
  });
});
