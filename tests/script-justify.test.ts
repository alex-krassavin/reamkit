import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import { PAIRS_FACE } from './fixtures/pairs-face';
import type { Line } from '@/layout/page-doc';
import type { LayoutProfile } from '@/layout/styled-layout';
import { flowRenderOptions } from '@/core/converter/project';
import { Ream } from '@/core/converter/ream';
import { FontRegistry } from '@/core/font';
import { greedyBreakLines } from '@/core/line-breaker';
import { computeJustifyExtra, tokenPlaces } from '@/layout/line-paint';
import { layoutStyledDocument } from '@/layout/styled-layout';

// Justified lines with East Asian letters, by Word's prints of our probes asp33 and asp37
// and by LibreOffice's page of asp37.

// 漢 is as wide as it is high; the Latin letters are drawn in the same face, as its missing
// glyph, which is as wide.
const FONTS = {
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/NotoSansJP-subset.ttf')),
};
const SIZE = 24;
const run = (text: string, more = '', size = SIZE): string =>
  '<w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:eastAsia="MS Mincho"/>' +
  `${more}<w:sz w:val="${String(size * 2)}"/></w:rPr><w:t xml:space="preserve">${text}</w:t></w:r>`;
const BREAK = '<w:r><w:br/></w:r>' + run('x');

interface Setting {
  readonly jc?: string;
  readonly pPr?: string;
  readonly profile?: LayoutProfile;
  /** The face all is drawn in. */
  readonly face?: Uint8Array;
}

/** The lines of a paragraph set to a measure, in a document of Word 2013 and later. */
const lines = (
  runs: string,
  widthPt: number,
  { jc = 'both', pPr = '', profile = 'word', face = FONTS.regular }: Setting = {},
): ReadonlyArray<Line> => {
  const width = String(Math.round(widthPt * 20) + 1440);
  const body =
    `<w:p><w:pPr>${pPr}<w:jc w:val="${jc}"/></w:pPr>${runs}</w:p>` +
    `<w:sectPr><w:pgSz w:w="${width}" w:h="12000"/><w:pgMar w:top="720" w:right="720" ` +
    'w:bottom="720" w:left="720" w:header="200" w:footer="200"/></w:sectPr>';
  const settingsXml =
    '<w:compat><w:compatSetting w:name="compatibilityMode" ' +
    'w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat>';
  const { flow } = Ream.parse(buildDocxFromBody(body, { settingsXml }));
  return layoutStyledDocument(flow.body, {
    registry: FontRegistry.fromBytes({ regular: face }),
    ...flowRenderOptions(flow),
    layoutProfile: profile,
  }).pages[0]!.commands.flatMap((c) => (c.type === 'line' ? [c.line] : []));
};
const near = (n: number): number => Math.round(n * 100) / 100;
/** The same but for the twentieth of a point a page's width is stated in. */
const agree = (got: ReadonlyArray<number>, wanted: ReadonlyArray<number>): void => {
  expect(got).toHaveLength(wanted.length);
  for (const [i, n] of got.entries()) expect(Math.abs(n - wanted[i]!)).toBeLessThan(0.04);
};

/** How far each letter of a line stands from the next, the last from the line's end. */
const steps = (line: Line): ReadonlyArray<number> => {
  const at = tokenPlaces(line);
  const places = line.tokens.flatMap((t, i) => {
    if (t.kind !== 'text') return [];
    const chars = [...t.text];
    const step = (t.widthPt - (t.gapAfterPt ?? 0)) / chars.length;
    return chars.map((_, k) => at[i]! + k * step);
  });
  return [...places, line.availableWidthPt].slice(1).map((x, i) => near(x - places[i]!));
};
const natural = (runs: string, setting: Setting = {}): ReadonlyArray<number> => {
  const [line] = lines(runs + BREAK, 400, { ...setting, jc: 'left' });
  return steps(line!).slice(0, -1);
};
const total = (all: ReadonlyArray<number>): number => all.reduce((sum, n) => sum + n, 0);
/** What each letter has more than by itself when its line is `morePt` wider than it is. */
const more = (runs: string, morePt: number, setting: Setting = {}): ReadonlyArray<number> => {
  const own = natural(runs, setting);
  const [line] = lines(runs + BREAK, total(own) + SIZE + morePt, setting);
  return steps(line!)
    .slice(0, -1)
    .map((n, i) => near(n - own[i]!));
};

const EA = SIZE / 4;
const ARIAL = (SIZE * 904) / 4096;

describe('a justified line of Latin words in Word', () => {
  // Two blanks, the first at twice the size of the second (our probe kern1).
  const runs = run('AA ') + run('A ', '', SIZE / 2) + run('A');
  const own = natural(runs);
  const [wide, narrow] = [own[2]!, own[4]!];

  it('has its blanks let out by half of their width, and then all alike', () => {
    expect(wide).toBeCloseTo(2 * narrow, 1);
    agree(more(runs, narrow), [0, 0, (narrow * 2) / 3, 0, narrow / 3].map(near));
    const s = 5;
    agree(
      more(runs, (wide + narrow) / 2 + 2 * s),
      [0, 0, wide / 2 + s, 0, narrow / 2 + s].map(near),
    );
  });

  it('has them let out alike in LibreOffice', () => {
    agree(more(runs, 2 * narrow, { profile: 'libreoffice' }), [0, 0, narrow, 0, narrow].map(near));
  });

  it('has them give way by their width where it is pulled in', () => {
    const all = total(natural(runs + run('A'))) + SIZE;
    const text = runs + run('A') + run(' ') + run('A');
    const [line] = lines(text, all - (wide + narrow) / 8);
    const at = steps(line!);
    agree([at[2]!, at[4]!], [wide * 0.875, narrow * 0.875].map(near));
  });
});

describe('a justified line with East Asian letters in Word', () => {
  it('has its letters part alike, but for the last', () => {
    agree(more(run('漢漢漢漢'), 9), [3, 3, 3]);
    agree(more(run('漢漢') + run('漢漢', '<w:color w:val="FF0000"/>'), 9), [3, 3, 3]);
    agree(more(run('漢、漢。漢'), 8), [2, 2, 2, 2]);
  });

  it('lets out the spaces between the scripts first, to twice their width', () => {
    const all = EA + ARIAL;
    const part = (pt: number): ReadonlyArray<number> =>
      [0, (pt * EA) / all, 0, (pt * ARIAL) / all, 0].map(near);
    agree(more(run('漢漢AB漢漢'), 5), part(5));
    agree(more(run('漢漢AB漢漢'), all), part(all));
  });

  it('lets out the letters by a 64th of their size next, and then all alike', () => {
    const all = EA + ARIAL;
    const first = SIZE / 64;
    agree(more(run('漢漢AB漢漢'), all + first), [first / 2, EA, 0, ARIAL, first / 2].map(near));
    const s = 5;
    agree(
      more(run('漢漢AB漢漢'), all + 2 * first + 4 * s),
      [first + s, EA + s, 0, ARIAL + s, first + s].map(near),
    );
    // The size is that of the letter before.
    const small = run('漢', '', 12);
    agree(more(run('漢') + small + run('漢') + small + run('漢'), 3 * first + 4 * s), [
      first + s,
      first / 2 + s,
      first + s,
      first / 2 + s,
    ]);
  });

  it('lets out the blanks before all else, by half of their width', () => {
    const own = natural(run('漢漢 漢漢'))[2]!;
    agree(more(run('漢漢 漢漢'), own / 4), [0, 0, near(own / 4), 0]);
    const s = 5;
    const first = SIZE / 64;
    agree(
      more(run('漢漢 漢漢'), own / 2 + 2 * first + 3 * s),
      [first + s, 0, own / 2 + s, first + s].map(near),
    );
  });

  it('leaves alone a border without such a space, and Hangul', () => {
    const off = '<w:autoSpaceDE w:val="0"/><w:autoSpaceDN w:val="0"/>';
    agree(more(run('漢漢AB漢漢'), 6, { pPr: off }), [3, 0, 0, 0, 3]);
    agree(more(run('漢漢(漢)漢'), 6), [6, 0, 0, 0, 0]);
    agree(more(run('가나 다漢'), 6), [0, 0, 6, 0]);
  });

  it('takes the pair of two kerned runs for no space between scripts', () => {
    const kern = '<w:kern w:val="2"/>';
    const runs = run('漢') + run('A', kern) + run('V', `<w:color w:val="FF0000"/>${kern}`);
    const [first, pair] = more(runs + run('漢'), 2, { face: PAIRS_FACE });
    expect(first).toBeGreaterThan(0);
    expect(pair).toBe(0);
  });

  it('takes the ideographic blank for a letter', () => {
    agree(more(run('漢\u3000漢漢'), 9), [3, 3, 3]);
  });

  it('is let out at the end of a paragraph only where that is asked for', () => {
    const text = run('漢漢漢');
    expect(steps(lines(text, 84)[0]!)).toEqual([24, 24, 36]);
    expect(steps(lines(text, 84, { jc: 'distribute' })[0]!)).toEqual([30, 30, 24]);
    expect(steps(lines(text + BREAK, 84, { jc: 'center' })[0]!)).toEqual([24, 24, 36]);
  });

  it('is filled out in its tokens, which every painter reads', () => {
    const [line] = lines(run('漢漢AB漢漢') + BREAK, 200);
    expect(near(total(line!.tokens.map((t) => t.widthPt)))).toBe(200);
    expect(near(line!.contentWidthPt)).toBe(200);
    expect(computeJustifyExtra(line!)).toBe(0);
  });

  it('is pulled in for one more letter by a third of those spaces at the most', () => {
    // Seven letters and the two spaces are 168 + 11.3pt wide.
    const text = run('漢漢AB漢漢漢漢漢漢');
    const all = EA + ARIAL;
    const wide = total(natural(run('漢漢AB漢漢漢'))) + SIZE;
    const held = (overPt: number): number =>
      lines(text, wide - overPt)[0]!.tokens.flatMap((t) => (t.kind === 'text' ? [...t.text] : []))
        .length;
    expect(held(all / 3 - 0.1)).toBe(7);
    expect(held(all / 3 + 0.1)).toBe(6);
    const [tight] = lines(text, wide - 3);
    agree([total(steps(tight!)), steps(tight!)[1]!], [wide - 3, SIZE + EA - (3 * EA) / all]);
  });
});

describe('a justified line with East Asian letters in LibreOffice', () => {
  it('has every blank and every border with one of them let out alike', () => {
    const profile = 'libreoffice';
    const [line] = lines(run('漢漢AB漢漢') + BREAK, 200, { profile });
    const own = [24, 24 + SIZE / 5, 24, 24 + SIZE / 5, 24, 24];
    const s = (200 - total(own)) / 4;
    expect(steps(line!)).toEqual([own[0]! + s, own[1]! + s, 24, own[3]! + s, 24 + s, 24].map(near));
  });
});

describe('the shrink of a box', () => {
  const box = { type: 'box', width: 10, shrink: 2 } as const;
  const end = { type: 'penalty', width: 0, penalty: -Infinity, flagged: false } as const;
  const between = (width: number) =>
    ({ type: 'penalty', width, penalty: 0, flagged: false }) as const;
  const words = (width: number) => [
    box,
    between(width),
    box,
    between(width),
    { type: 'box', width: 10 } as const,
    end,
  ];

  it('counts where the line may shrink, but not that of the space its end takes away', () => {
    expect(greedyBreakLines(words(0), 16, { shrink: 'word' })).toEqual([3, 5]);
    expect(greedyBreakLines(words(0), 17)).toEqual([1, 3, 5]);
    // The last box's space goes with the break: 10 + 9, and the first may give up 2.
    expect(greedyBreakLines(words(-1), 17, { shrink: 'word' })).toEqual([3, 5]);
    expect(greedyBreakLines(words(-1), 16.5, { shrink: 'word' })).toEqual([1, 3, 5]);
  });
});
