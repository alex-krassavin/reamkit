import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import type { UnderlineStyle } from '@/core/document-model';
import type { LetterRule } from '@/layout/letter-rules';
import type { TextToken } from '@/layout/page-doc';
import { letterRules, ruleOutlines } from '@/layout/letter-rules';
import { faceRules } from '@/core/fonts/face-rules';
import { parseTtf } from '@/core/font';

// §21.1.2.3.9 `u` and `strike` — where the lines of letters stand in a drawing, as Excel
// for Mac prints our probe x8y: Calibri at 20 pt and Calibri Bold at 28, each kind a line.
// It rounds each number to whole points before it adds them up, so ours are held to its
// within one and a quarter.

const ROBOTO = parseTtf(new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')));

const rules = (
  underline: UnderlineStyle,
  sizePt: number,
  { bold = false, family = 'Calibri', drawing = true, strike = false } = {},
): ReturnType<typeof letterRules> =>
  letterRules(drawing ? { ruledAsDrawing: true } : {}, {
    kind: 'text',
    text: 'words',
    fontSizePt: sizePt,
    isSpace: false,
    font: { parsed: ROBOTO },
    resolvedRun: { underline, strike, bold, italic: false, fontFamily: { ascii: family } },
  } as unknown as TextToken);
const under = (...asked: Parameters<typeof rules>): ReadonlyArray<LetterRule> =>
  rules(...asked).under;

describe('the lines a face has', () => {
  it('are its own, by its name, and by the cut', () => {
    expect(faceRules('Calibri')).toEqual({
      under: { over: -232 / 2048, depth: 134 / 2048 },
      through: { over: 512 / 2048, depth: 134 / 2048 },
    });
    expect(faceRules(' ARIAL ', true)?.under.depth).toBe(215 / 2048);
    expect(faceRules('Arial', true, true)).toEqual(faceRules('Arial', true));
    expect(faceRules('Arial', false, true)).toEqual(faceRules('Arial'));
    expect(faceRules('Georgia', true, true)).not.toEqual(faceRules('Georgia', true));
    expect(faceRules('Courier')?.through).toBeUndefined();
    expect(faceRules('No Such Face')).toBeUndefined();
  });

  it('are where the lines of its letters stand, whatever face they are drawn in', () => {
    const [plain] = under('single', 28, { bold: true });
    expect(plain!.topPt).toBeCloseTo((28 * 232) / 2048, 5);
    expect(plain!.depthPt).toBeCloseTo((28 * 134) / 2048, 5);
    const [through] = rules('none', 28, { bold: true, strike: true }).through;
    expect(through!.topPt).toBeCloseTo((-28 * 512) / 2048, 5);
    expect(through!.depthPt).toBeCloseTo((28 * 186) / 2048, 5);
    // One of a family not known here stands where the face that draws it says.
    const [drawn] = under('single', 28, { family: 'No Such Face' });
    expect(drawn!.topPt).toBeCloseTo((-28 * ROBOTO.underline!.position) / ROBOTO.unitsPerEm, 5);
  });
});

describe('a line under the letters of a drawing', () => {
  // [style, at 20 pt: top and foot of each, at 28 pt]
  it.each<[UnderlineStyle, Array<[number, number]>, Array<[number, number]>]>([
    ['single', [[2, 3]], [[3, 5]]],
    [
      'double',
      [
        [1, 2],
        [2, 3],
      ],
      [
        [1, 2],
        [4, 5],
      ],
    ],
    ['thick', [[1, 3]], [[1, 4]]],
    ['dash', [[2, 3]], [[3, 5]]],
    ['dashHeavy', [[1, 2]], [[1, 4]]],
    ['wave', [[1, 3]], [[2, 6]]],
    ['wavyHeavy', [[1, 4]], [[2, 6]]],
    [
      'wavyDouble',
      [
        [0, 2],
        [2, 4],
      ],
      [
        [1, 3],
        [3, 5],
      ],
    ],
  ])('of the kind %s is where Excel prints it', (style, at20, at28) => {
    for (const [size, bold, printed] of [
      [20, false, at20],
      [28, true, at28],
    ] as const) {
      const drawn = under(style, size, { bold }).map(({ topPt, depthPt, wave }) => [
        topPt,
        topPt + depthPt + (wave?.downPt ?? 0),
      ]);
      expect(drawn).toHaveLength(printed.length);
      drawn.flat().forEach((y, i) => {
        expect(Math.abs(y - printed.flat()[i]!)).toBeLessThan(1.25);
      });
    }
  });

  it('is broken into pieces as long as a plain one is deep, times what its kind says', () => {
    const plain = under('single', 28)[0]!.depthPt;
    for (const [style, pieces] of [
      ['dotted', [0, 1, 2, 3, 4, 5]],
      ['dash', [0, 3, 5, 8, 10, 13]],
      ['dashLongHeavy', [0, 7, 11, 18, 22, 29]],
      ['dotDash', [0, 3, 5, 6, 8, 11]],
      ['dashDotDotHeavy', [0, 3, 5, 6, 8, 9]],
    ] as const) {
      const [rule] = under(style, 28);
      const ends = ruleOutlines(rule!, 0, 200)
        .slice(0, 3)
        .flatMap((corners) => [corners[0]![0] / plain, corners[1]![0] / plain]);
      ends.forEach((at, i) => expect(at).toBeCloseTo(pieces[i]!, 5));
    }
    // The last piece ends where the words do.
    const [rule] = under('dash', 28);
    expect(ruleOutlines(rule!, 10, 7 * plain).map((c) => c[1]![0])).toEqual([
      10 + 3 * plain,
      10 + 7 * plain,
    ]);
  });

  it('is a zigzag where it is wavy, and ends where the words do', () => {
    const [rule] = under('wave', 28);
    const { downPt, alongPt } = rule!.wave!;
    const [corners] = ruleOutlines(rule!, 0, alongPt * 2.5);
    expect(corners).toHaveLength(8);
    const upper = corners!.slice(0, 4);
    expect(upper.map(([x]) => x / alongPt)).toEqual([0, 1, 2, 2.5]);
    upper
      .map(([, y]) => (y - rule!.topPt) / downPt)
      .forEach((y, i) => expect(y).toBeCloseTo([0, 1, 0, 0.5][i]!, 5));
    expect(corners![4]![1] - upper[3]![1]).toBeCloseTo(rule!.depthPt, 5);
    // Elsewhere too, a depth of the size of the letters.
    expect(under('wave', 20, { drawing: false })[0]).toMatchObject({ depthPt: 0.6 });
  });
});
