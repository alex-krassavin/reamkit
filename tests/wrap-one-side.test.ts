import { describe, expect, it } from 'vitest';

import { p, pagesOf, picture, t, words } from './fixtures/wrapped-text';
import type { Picture, Profile } from './fixtures/wrapped-text';

// §20.4.2.3 `@wrapText` — a square drawing that has text at one side only, as
// Word for Mac and LibreOffice set it (probe cwn 10–15 in .git/wip-wsym/cw, in
// compatibility modes 14 and 15). The column runs from x 72 to 540.

const PROFILES: ReadonlyArray<Profile> = ['word', 'libreoffice'];
const MODES = [14, 15] as const;
const beside = (f: Picture, mode?: 14 | 15, profile?: Profile): Array<string> =>
  pagesOf(p(picture(f) + t(words(30))), mode, profile)[0]!.filter((s) => !s.startsWith('[pic]'));
/** Where the lines of the text begin. */
const starts = (at: ReadonlyArray<string>): Array<string> =>
  at.map((s) => s.split(' ').slice(1).join(' '));

describe('text at one side of a drawing (§20.4.2.3 wrapText)', () => {
  it('stands at the side the drawing names, the narrower one too', () => {
    for (const profile of PROFILES) {
      for (const mode of MODES) {
        const label = `${profile} ${String(mode)}`;
        expect(starts(beside({ side: 'left', x: 200 }, mode, profile)).slice(0, 4), label).toEqual([
          '72 72',
          '72 92',
          '72 112',
          '72 132',
        ]);
        // 40 pt hold one word, and the 368 at the other side are left empty.
        expect(beside({ side: 'left', x: 40 }, mode, profile).slice(0, 3), label).toEqual([
          'n*1 72 72',
          'n*1 72 92',
          'n*1 72 112',
        ]);
        expect(starts(beside({ side: 'right', x: 300 }, mode, profile)).slice(0, 4), label).toEqual(
          ['432 72', '432 92', '432 112', '72 132'],
        );
      }
    }
  });

  it('takes a room of 18 pt, which is the least in Word', () => {
    const at = (x: number): string =>
      pagesOf(p(picture({ side: 'right', x }) + t('x x x')))[0]!.find((s) => s.startsWith('x'))!;
    expect(at(390)).toBe('x x 522 72');
    expect(at(391)).toBe('x x x 72 122');
  });

  it('stands at the wider side of one that names the largest', () => {
    for (const mode of MODES) {
      expect(starts(beside({ side: 'largest', x: 100 }, mode)).slice(0, 4)).toEqual([
        '232 72',
        '232 92',
        '232 112',
        '72 132',
      ]);
      expect(starts(beside({ side: 'largest', x: 300 }, mode)).slice(0, 2)).toEqual([
        '72 72',
        '72 92',
      ]);
    }
  });

  it('goes below one with no room at that side, but to the other up to mode 14', () => {
    for (const f of [
      { side: 'left', x: 0 },
      { side: 'left', x: 12 },
      { side: 'right', x: 408 },
    ] as const) {
      const label = JSON.stringify(f);
      const right = String(72 + f.x + 60);
      const other = f.side === 'left' ? `${right} 72` : '72 72';
      expect(starts(beside(f, 14))[0], label).toBe(other);
      expect(starts(beside(f, 15))[0], label).toBe('72 122');
      for (const mode of MODES) {
        expect(starts(beside(f, mode, 'libreoffice'))[0], label).toBe('72 122');
      }
    }
  });

  it('keeps out of the room between two where either has none there', () => {
    const between = (left: Picture, right: Picture): Array<string> =>
      starts(
        pagesOf(p(picture({ x: 60, ...left }) + picture({ x: 300, ...right }) + t(words(40))))[0]!
          .filter((s) => !s.startsWith('[pic]'))
          .slice(0, 1),
      );
    // 60 pt, 180 between the two and 108.
    expect(between({}, {})).toEqual(['72 72']);
    expect(between({ side: 'largest' }, {})).toEqual(['192 72']);
    expect(between({ side: 'left' }, {})).toEqual(['432 72']);
    expect(between({}, { side: 'right' })).toEqual(['432 72']);
    expect(between({ side: 'right' }, { side: 'left' })).toEqual(['192 72']);
  });
});
