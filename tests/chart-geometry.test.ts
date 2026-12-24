import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import type {
  Chart,
  ChartDataPoint,
  ChartLineStyle,
  ChartMarkerSymbol,
  ChartPointLabel,
} from '@/core/document-model';
import type { ChartScene } from '@/core/drawingml/chart-geometry';
import { lineHeight } from '@/core/drawingml/chart-axis-labels';
import { FontRegistry } from '@/core/font';
import { pt } from '@/core/ir';
import { layoutStyledDocument } from '@/layout/styled-layout';
import {
  buildCategoryScene,
  buildChartScene,
  buildPieScene,
  buildScatterScene,
  formatTick,
  niceScale,
} from '@/core/drawingml/chart-geometry';

// Crude monospace-ish measure for layout tests.
const measure = (t: string, sz: number): number => t.length * sz * 0.5;

const W = 400;
const H = 240;

function inBounds(items: ReadonlyArray<{ x: number; y: number; w?: number; h?: number }>): boolean {
  return items.every(
    (i) => i.x >= -1 && i.y >= -1 && i.x + (i.w ?? 0) <= W + 1 && i.y + (i.h ?? 0) <= H + 1,
  );
}

const barChart = (barDir: 'col' | 'bar'): Chart => ({
  type: 'bar',
  barDir,
  grouping: 'clustered',
  title: 'T',
  categories: ['A', 'B', 'C'],
  hasLegend: true,
  legendPos: 'b',
  series: [
    { name: 'S1', values: [10, 20, 15], colorHex: '4472C4' },
    { name: 'S2', values: [12, 18, 25], colorHex: 'ED7D31' },
  ],
});

describe('niceScale', () => {
  it("scales an axis as Excel does: the ends from the data's spread, the step 1-2-5", () => {
    // Measured against Excel's own PDF of its column charts (2026-10-01/02).
    // The near end at zero unless the spread is under a sixth of the far one,
    // 5% of the far end's reach from the near one beyond the data, then the
    // smallest 1/2/5 × 10ⁿ step that leaves at most ten intervals.
    expect(niceScale(2336, 3750)).toEqual({ min: 0, max: 4000, step: 500 });
    expect(niceScale(-1, 1.2)).toEqual({ min: -1.5, max: 1.5, step: 0.5 });
    expect(niceScale(0.3, 4.7)).toEqual({ min: 0, max: 5, step: 0.5 });
    expect(niceScale(120, 950)).toEqual({ min: 0, max: 1000, step: 100 });
    expect(niceScale(93, 97)).toEqual({ min: 91, max: 98, step: 1 });
    expect(niceScale(0.012, 0.047)).toEqual({ min: 0, max: 0.05, step: 0.005 });
    // 57362.xlsx's 12-value bar: room above it, the axis labelled to 14.
    expect(niceScale(0, 12)).toEqual({ min: 0, max: 14, step: 2 });
    // 96 reaches 100.8 from zero, past ten steps of 10, and Excel runs it
    // 0…120 by 20. Five per cent of the data's own spread stopped at 97.3.
    expect(niceScale(70, 96)).toEqual({ min: 0, max: 120, step: 20 });
  });

  it('steps more coarsely only where the labels would not fit', () => {
    expect(niceScale(0, 3750, 4)).toEqual({ min: 0, max: 4000, step: 1000 });
  });

  it('handles a flat range', () => {
    const s = niceScale(5, 5);
    expect(s.max).toBeGreaterThan(s.min);
  });
});

describe('formatTick', () => {
  it('keeps integers integral and trims fractional zeros', () => {
    expect(formatTick(100)).toBe('100');
    expect(formatTick(0)).toBe('0');
    expect(formatTick(0.5)).toBe('0.5');
    // General shows no trailing zero, whatever the step's decimals.
    expect(formatTick(0.05)).toBe('0.05');
    expect(formatTick(0.045)).toBe('0.045');
    expect(formatTick(1)).toBe('1');
  });

  it("writes a tick in the nine characters Excel's axis gives General", () => {
    // Each a label in Excel's own PDF of its charts (2026-10-01/02): the
    // number as it is where it fits, the sign counted; else rounded to the
    // places that fit, down to 0.0001; else scientific, rounded to fit.
    const excel: ReadonlyArray<readonly [number, string]> = [
      [0.25, '0.25'],
      [0.75, '0.75'],
      [0.1 + 0.2, '0.3'],
      [26.1975, '26.1975'],
      [500000000, '500000000'],
      [-50000000, '-50000000'],
      [0.0000003, '0.0000003'],
      [0.123456789, '0.1234568'],
      [-0.123456789, '-0.123457'],
      [9 * 1.23456789, '11.111111'],
      [0.000123456789, '0.0001235'],
      [123456771.2, '123456771'],
      [1e9, '1E+09'],
      [-1e8, '-1E+08'],
      [1234567890, '1.235E+09'],
      [-1234567890, '-1.23E+09'],
      [0.0000123456789, '1.235E-05'],
      [3.5e-7, '3.5E-07'],
      [1.23456789e300, '1.23E+300'],
      [5e-151, '5E-151'],
    ];
    expect(excel.map(([v]) => formatTick(v))).toEqual(excel.map(([, label]) => label));
  });

  it('writes any double in nine characters, without throwing', () => {
    // Places counted from the step and written by toFixed threw past a
    // hundred of them, which a step of 1E-150 asked for.
    for (let e = -323; e <= 307; e++) {
      for (const v of [10 ** e, -7.5 * 10 ** e, 9.99999 * 10 ** e]) {
        expect(formatTick(v).length).toBeLessThanOrEqual(9);
      }
    }
  });
});

describe('font subsetting reaches every string a chart draws', () => {
  /** Whether the font embedded for a page holding `chart` keeps every one of `chars`. */
  const keeps = (chart: Chart, chars: ReadonlyArray<string>): boolean => {
    const registry = FontRegistry.fromBytes({
      regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
    });
    const laid = layoutStyledDocument(
      [
        {
          kind: 'chart',
          chart: { chartRelId: 'c1', width: pt(300), height: pt(200), paragraphProperties: {} },
        },
      ],
      {
        registry,
        charts: new Map([['c1', chart]]),
        styles: {
          defaultRunProperties: {},
          defaultParagraphProperties: {},
          styles: new Map(),
        },
      },
    );
    const res = [...laid.fontResources.values()][0]!;
    return chars.every((ch) => {
      const gid = res.parsed.glyphForCodepoint(ch.codePointAt(0)!);
      return gid > 0 && res.gids.has(gid);
    });
  };

  it('keeps the glyphs an axis title and a typed data label need', () => {
    // The subset is built from the strings the document draws. Axis titles and
    // author-typed data labels were left out of that walk, so a character
    // appearing ONLY there was dropped from the embedded font and drew blank —
    // with the text layer still claiming it. shape-macro-ext-ref.xlsx printed
    // "Translation X [mm]" as "Translation    mm".
    const { title: _title, ...noTitle } = barChart('col');
    const chart: Chart = {
      ...noTitle,
      categories: ['a', 'b', 'c'],
      series: [{ name: 'n', values: [1, 2, 3], pointLabels: [{ idx: 0, text: 'Ж' }] }],
      catAxisTitle: 'Щ',
      valAxisTitle: 'Э',
    };
    expect(keeps(chart, ['Щ', 'Э', 'Ж'])).toBe(true);
  });

  it('keeps the E and the + of a tick in scientific notation', () => {
    // An axis to 3E+09 is labelled 1E+09, 1.5E+09…, and an E and a + found
    // nowhere else on the page drew blank between the digits: "1.5   09".
    const chart: Chart = {
      type: 'bar',
      barDir: 'col',
      hasLegend: false,
      categories: ['a', 'b'],
      series: [{ name: 'n', values: [1e9, 2.5e9] }],
    };
    expect(buildCategoryScene(chart, W, H, measure).labels.map((l) => l.text)).toContain('1.5E+09');
    expect(keeps(chart, ['E', '+'])).toBe(true);
  });
});

describe('a crowded category axis', () => {
  it('labels every Nth category so they do not collide', () => {
    // 47813.xlsx plots 1700 points. Drawing every label turned the axis into a
    // solid black bar under the plot; Excel and Calc both thin it.
    const many: Chart = {
      ...barChart('col'),
      categories: Array.from({ length: 400 }, (_, i) => String(i + 1)),
      series: [{ name: 'S', values: Array.from({ length: 400 }, () => 1) }],
    };
    const drawn = buildCategoryScene(many, W, H, measure).labels.filter((l) =>
      /^\d+$/.test(l.text),
    ).length;
    // Far fewer than 400, and not none.
    expect(drawn).toBeGreaterThan(2);
    expect(drawn).toBeLessThan(120);
    // A short axis still labels every category.
    const few = buildCategoryScene(barChart('col'), W, H, measure).labels.map((l) => l.text);
    expect(few).toContain('A');
    expect(few).toContain('B');
    expect(few).toContain('C');
  });
});

describe('how many ticks an axis carries', () => {
  // A tall axis takes more of them — a fixed six drew 0/100/200/300 down a plot
  // where both references fit 0/50/…/300 — but not one per 32pt: at that rate a
  // 427pt chart asked for ten, and Excel labels the same 0…5 data 0/1/…/6 where
  // we drew half-steps (chart-texture-bg.pptx).
  const axisLabels = (h: number, values: ReadonlyArray<number>): Array<string> =>
    buildCategoryScene(
      { ...barChart('col'), series: [{ name: 'S', values }], categories: ['A', 'B', 'C'] },
      W,
      h,
      measure,
    )
      .labels.map((l) => l.text)
      .filter((t) => /^[\d.]+$/.test(t));

  it('gives a tall chart whole steps where the data is small', () => {
    const tall = axisLabels(427, [1.8, 3, 5]);
    expect(tall).toContain('6');
    expect(tall.some((t) => t.includes('.'))).toBe(false); // no 0.5 half-steps
  });

  it('still fills a tall axis when the data is large', () => {
    // The case the height-dependence exists for: 0/50/…/300, not 0/100/200/300.
    expect(axisLabels(400, [120, 250, 300])).toContain('50');
  });

  it('thins out on a short axis', () => {
    expect(axisLabels(90, [120, 250, 300]).length).toBeLessThanOrEqual(6);
  });
});

describe('the chart-space frame (§21.2.2.198)', () => {
  it('draws it first, behind everything else', () => {
    const framed: Chart = { ...barChart('col'), frameFillHex: 'FFFFFF', frameLineHex: 'D9D9D9' };
    const scene = buildChartScene(framed, W, H, measure)!;
    // Its own layer, drawn under the gridlines and the data alike.
    expect(scene.background).toMatchObject({
      x: 0,
      y: 0,
      w: W,
      h: H,
      fillHex: 'FFFFFF',
      strokeHex: 'D9D9D9',
    });
    // A chart without one keeps exactly the rects it had, and no background.
    const plain = buildChartScene(barChart('col'), W, H, measure)!;
    expect(plain.background).toBeUndefined();
    expect(plain.rects).toHaveLength(scene.rects.length);
  });
});

describe('a category axis labelled on two levels (§21.2.2.115)', () => {
  it('puts each group under the categories it spans, a row below their labels', () => {
    const chart: Chart = {
      ...barChart('col'),
      title: '',
      hasLegend: false,
      categories: ['Cost', 'Revenue', 'Cost', 'Revenue'],
      categoryGroups: [
        [
          { start: 0, label: '2005' },
          { start: 2, label: '2006' },
        ],
      ],
      series: [{ name: 'S1', values: [1, 2, 3, 4], colorHex: '4472C4' }],
    };
    const scene = buildCategoryScene(chart, W, H, measure);
    const at = (text: string) => scene.labels.filter((l) => l.text === text);
    const [cost1, cost2] = at('Cost').sort((a, b) => a.x - b.x);
    const [rev1] = at('Revenue').sort((a, b) => a.x - b.x);
    const [y2005] = at('2005');
    const [y2006] = at('2006');
    expect(y2005!.x).toBeCloseTo((cost1!.x + rev1!.x) / 2, 5);
    expect(y2006!.x).toBeGreaterThan(cost2!.x);
    expect(y2005!.y).toBeLessThan(cost1!.y);
    expect(y2005!.y).toBeGreaterThanOrEqual(0);
  });
});

describe('where the category axis crosses (§21.2.2.33, §21.2.2.207)', () => {
  // Values both sides of zero: the category axis lies on the zero line.
  const signed: Chart = {
    ...barChart('col'),
    title: '',
    hasLegend: false,
    series: [{ name: 'S1', values: [-10, 20, 15], colorHex: '4472C4' }],
  };
  const labelY = (scene: ChartScene, text: string): number =>
    scene.labels.find((l) => l.text === text)!.y;
  // The zero line: the top of the bar below it.
  const zeroY = (scene: ChartScene): number =>
    Math.max(...scene.rects.filter((r) => r.fillHex === '4472C4').map((r) => r.y));

  it('labels the categories beside it, on the zero line', () => {
    const scene = buildCategoryScene(signed, W, H, measure);
    const zero = zeroY(scene);
    expect(labelY(scene, 'A')).toBeLessThan(zero);
    expect(labelY(scene, 'A')).toBeGreaterThan(zero - 2 * 9);
    // …and draws the axis there, not along the plot's foot.
    const flat = scene.polylines.filter(
      (p) => p.points.length === 2 && p.points[0]![1] === p.points[1]![1],
    );
    expect(flat.some((p) => Math.abs(p.points[0]![1] - zero) < 0.01)).toBe(true);
  });

  it('labels them under it as well where it is the top of the plot, unless told to cross there', () => {
    const below = { ...signed, series: [{ values: [-3, -5, -1], colorHex: '4472C4' }] };
    const [under, past] = [below, { ...below, catAxisCrosses: 'max' as const }].map((chart) => {
      const scene = buildCategoryScene(chart, W, H, measure);
      return { y: labelY(scene, 'A'), top: Math.max(...scene.rects.map((r) => r.y + r.h)) };
    });
    expect(under!.y).toBeLessThan(under!.top);
    expect(past!.y).toBeGreaterThan(past!.top);
  });

  it('labels them at the low end when the file says so', () => {
    const low = buildCategoryScene({ ...signed, catTickLabelPos: 'low' }, W, H, measure);
    expect(labelY(low, 'A')).toBeLessThan(zeroY(low) - 2 * 9);
    expect(
      buildCategoryScene({ ...signed, catTickLabelPos: 'none' }, W, H, measure).labels,
    ).not.toContainEqual(expect.objectContaining({ text: 'A' }));
  });

  it('grows the bars from where it crosses', () => {
    // Crossing at the minimum, the bars all stand on the plot's foot.
    const scene = buildCategoryScene({ ...signed, catAxisCrosses: 'min' }, W, H, measure);
    const bars = scene.rects.filter((r) => r.fillHex === '4472C4');
    const foot = Math.min(...bars.map((r) => r.y));
    for (const r of bars) expect(r.y).toBeCloseTo(foot, 5);
  });

  it("steps a crowded axis by the labels it draws, a point's index among them", () => {
    // No categories: the axis is labelled 1…716, and the labels must not run
    // into one another.
    const many: Chart = {
      ...signed,
      categories: [],
      series: [{ name: 'S1', values: Array.from({ length: 716 }, (_, i) => Math.sin(i / 50)) }],
    };
    const shown = buildCategoryScene(many, W, H, measure)
      .labels.filter((l) => /^\d+$/.test(l.text) && l.rotationDeg === 90)
      .sort((a, b) => a.x - b.x);
    expect(shown.length).toBeGreaterThan(3);
    for (let i = 1; i < shown.length; i++) {
      expect(shown[i]!.x - shown[i - 1]!.x).toBeGreaterThanOrEqual(lineHeight(9));
    }
  });
});

describe('a chart title longer than the chart is wide', () => {
  it('wraps at its spaces, each line within four fifths of the width', () => {
    const title = 'Ranking of Washington Counties on Days per Patient (ALOS) in 2015';
    for (const chart of [
      { ...barChart('bar'), title },
      { ...barChart('col'), title },
      { ...barChart('col'), type: 'pie' as const, title },
    ]) {
      const scene = buildChartScene(chart, W, H, measure)!;
      const lines = scene.labels.filter((l) => title.includes(l.text) && l.sizePt > 10);
      expect(lines.length).toBeGreaterThan(1);
      expect(lines.map((l) => l.text).join(' ')).toBe(title);
      for (const l of lines) expect(measure(l.text, l.sizePt)).toBeLessThanOrEqual(W * 0.8);
      // Top line first, each below the one before.
      for (let i = 1; i < lines.length; i++) expect(lines[i]!.y).toBeLessThan(lines[i - 1]!.y);
    }
  });

  it('pushes the plot down by the lines it takes', () => {
    const short = buildCategoryScene(barChart('col'), W, H, measure);
    const long = buildCategoryScene(
      { ...barChart('col'), title: 'A title far too long to stand on a single line of this chart' },
      W,
      H,
      measure,
    );
    const top = (s: ChartScene): number =>
      Math.max(...s.rects.filter((r) => r.fillHex === '4472C4').map((r) => r.y + r.h));
    expect(top(long)).toBeLessThan(top(short));
  });
});

describe('a value axis the author fixed (§21.2.2.157)', () => {
  it('draws to the declared max, not to the data', () => {
    // Every value here is 0. Left to the data the axis would run 0…1; the
    // author pinned it at 300 and every reader honours that.
    const flat: Chart = {
      ...barChart('col'),
      series: [{ name: 'S1', values: [0, 0, 0], colorHex: '4472C4' }],
      valAxisMax: 300,
    };
    const ticks = buildCategoryScene(flat, W, H, measure)
      .labels.map((l) => l.text)
      .filter((t) => /^\d+$/.test(t));
    expect(ticks).toContain('300');
    expect(ticks).toContain('0');

    // Without it, the same chart scales to its (degenerate) data.
    const auto = { ...flat };
    delete (auto as { valAxisMax?: number }).valAxisMax;
    expect(
      buildCategoryScene(auto, W, H, measure)
        .labels.map((l) => l.text)
        .filter((t) => /^\d+$/.test(t)),
    ).not.toContain('300');
  });
});

describe('a step the author fixed (§21.2.2.103)', () => {
  /** The value axis's labels, bottom up, of a column chart of `values`. */
  const axisLabels = (
    axis: Partial<Chart>,
    values: ReadonlyArray<number> = [10, 25],
  ): Array<string> =>
    buildCategoryScene(
      {
        type: 'bar',
        barDir: 'col',
        grouping: 'clustered',
        hasLegend: false,
        categories: ['a', 'b'],
        series: [{ name: 'S', values }],
        ...axis,
      },
      W,
      H,
      measure,
    )
      .labels.map((l) => l.text)
      .filter((t) => t !== 'a' && t !== 'b');

  it('rounds the automatic ends out to it from where the padding leaves them', () => {
    // Excel's own PDF: 10…25 by 0.1 runs 0…26.3 — 25 and 5% of 25 — and
    // 100…110 by 0.1 runs 95…110.8 — 110 and 5% of 15. We ran the first to 30.
    const tenths = axisLabels({ valAxisMajorUnit: 0.1 });
    expect(tenths).toHaveLength(264);
    expect([tenths[0], tenths[1], tenths.at(-1)]).toEqual(['0', '0.1', '26.3']);
    const far = axisLabels({ valAxisMajorUnit: 0.1 }, [100, 110]);
    expect([far[0], far.at(-1)]).toEqual(['95', '110.8']);
  });

  it('is widened to a 500th of the axis where it would cut it finer', () => {
    // Excel's own PDF: steps of 0.05, 0.01 and 0.001 on 0…26.25 all run by
    // 0.0525. A step of 0.001 drew 30 003 labels, 0.00001 ran out of stack,
    // and 1E-200 asked for more labels than an array holds.
    for (const step of [0.05, 0.01, 0.001, 0.00001, 1e-200, 1e-320]) {
      const labels = axisLabels({ valAxisMajorUnit: step });
      expect(labels).toHaveLength(501);
      expect([labels[0], labels[1], labels[3], labels.at(-1)]).toEqual([
        '0',
        '0.0525',
        '0.1575',
        '26.25',
      ]);
    }
    // A step that cuts it into exactly 500 is kept…
    expect(axisLabels({ valAxisMajorUnit: 0.0525 })).toHaveLength(501);
    // …and the automatic ends round out to the widened step: −10…25 by 0.01
    // runs −11.781…26.796 by 0.077, a 500th of −11.75…26.75.
    const across = axisLabels({ valAxisMajorUnit: 0.01 }, [-10, 25]);
    expect(across).toHaveLength(502);
    expect([across[0], across[1], across[153], across.at(-1)]).toEqual([
      '-11.781',
      '-11.704',
      '0',
      '26.796',
    ]);
  });

  it('leaves the step of two fixed ends to divide the span they fix', () => {
    // −1E+300…1E+300 runs by 2E+299 in Excel; padding the ends first stepped
    // it by 5E+299, and JavaScript wrote the labels -1e+300.
    expect(axisLabels({ valAxisMin: -1e300, valAxisMax: 1e300 })).toEqual([
      '-1E+300',
      '-8E+299',
      '-6E+299',
      '-4E+299',
      '-2E+299',
      '0',
      '2E+299',
      '4E+299',
      '6E+299',
      '8E+299',
      '1E+300',
    ]);
  });
});

describe('an axis over values a file can choose', () => {
  const numbersIn = (scene: unknown): Array<number> => {
    const out: Array<number> = [];
    const walk = (o: unknown): void => {
      if (typeof o === 'number') out.push(o);
      else if (Array.isArray(o)) o.forEach(walk);
      else if (o !== null && typeof o === 'object') Object.values(o).forEach(walk);
    };
    walk(scene);
    return out;
  };

  it('scales the far ends of the double range in finite numbers', () => {
    // The spread of −1.7E+308…1.7E+308 is Infinity, and the search for its
    // step never ended.
    const huge = [-1.7e308, 1.7e308];
    const bars = buildCategoryScene(
      { ...barChart('col'), categories: ['a', 'b'], series: [{ name: 'S', values: huge }] },
      W,
      H,
      measure,
    );
    const scatter = buildScatterScene(
      {
        type: 'scatter',
        categories: [],
        hasLegend: false,
        series: [{ name: 'S', values: [1, 2], xValues: huge }],
      },
      W,
      H,
      measure,
    );
    for (const scene of [bars, scatter]) {
      expect(numbersIn(scene).every(Number.isFinite)).toBe(true);
      expect(scene.labels.map((l) => l.text)).toContain('-1.8E+308');
    }
  });

  it('labels values far under 1E-9, as Excel does', () => {
    // Ticks were summed with a tolerance of 1E-9 and ran on to it — more than
    // an array holds. Excel's own PDF: 0, 5E-151, … 3.5E-150.
    const tiny = buildCategoryScene(
      {
        type: 'bar',
        barDir: 'col',
        grouping: 'clustered',
        hasLegend: false,
        categories: ['a', 'b'],
        series: [{ name: 'S', values: [1e-150, 3e-150] }],
      },
      W,
      H,
      measure,
    );
    expect(tiny.labels.map((l) => l.text).filter((t) => t !== 'a' && t !== 'b')).toEqual([
      '0',
      '5E-151',
      '1E-150',
      '1.5E-150',
      '2E-150',
      '2.5E-150',
      '3E-150',
      '3.5E-150',
    ]);
  });

  it('reads a series too long to spread into one call', () => {
    // Math.min(...values) throws once there are more values than the stack
    // takes arguments; 200 000 is past that.
    const values = Array.from({ length: 200_000 }, (_, i) => i % 97);
    const series = [{ name: 'S', values, xValues: values }];
    const chart: Chart = { type: 'bar', barDir: 'col', categories: [], hasLegend: true, series };
    expect(() => buildCategoryScene(chart, W, H, measure)).not.toThrow();
    expect(() => buildCategoryScene({ ...chart, type: 'line' }, W, H, measure)).not.toThrow();
    expect(() => buildScatterScene({ ...chart, type: 'scatter' }, W, H, measure)).not.toThrow();
  });
});

describe('a series that overrides many of its points', () => {
  it("finds each point's own colour and label in time linear in them", () => {
    // §21.2.2.52 c:dPt, §21.2.2.47 c:dLbl — every point's override was searched
    // for through the whole list: 100 000 of them took four seconds a chart.
    // Counted, not timed: how often each entry of the list says which point it
    // is for. Searched for, that is once for about every second point.
    const askedPerEntry = <T extends object>(
      n: number,
      entry: (idx: number) => T,
      build: (entries: ReadonlyArray<T & { readonly idx: number }>) => unknown,
    ): number => {
      let asked = 0;
      build(
        Array.from({ length: n }, (_, idx) => ({
          ...entry(idx),
          get idx() {
            asked++;
            return idx;
          },
        })),
      );
      return asked / n;
    };
    const values = (n: number): Array<number> => Array.from({ length: n }, () => 1);
    const bars = (pointColors: ReadonlyArray<ChartDataPoint>) =>
      buildCategoryScene(
        {
          type: 'bar',
          barDir: 'col',
          hasLegend: false,
          categories: [],
          series: [{ name: 'S', values: values(pointColors.length), pointColors }],
        },
        W,
        H,
        measure,
      );
    const pie = (pointLabels: ReadonlyArray<ChartPointLabel>) =>
      buildPieScene(
        {
          type: 'pie',
          hasLegend: false,
          categories: [],
          series: [{ name: 'S', values: values(pointLabels.length), pointLabels }],
        },
        W,
        H,
        measure,
      );
    const colour = (idx: number) => ({ colorHex: idx % 2 === 1 ? 'FF0000' : '00FF00' });
    const label = (idx: number) => ({ text: `p${String(idx)}` });
    for (const n of [200, 3200]) {
      expect(askedPerEntry(n, colour, bars)).toBeLessThanOrEqual(8);
      expect(askedPerEntry(n, label, pie)).toBeLessThanOrEqual(8);
    }
    const n = 200;
    const each = <T>(entry: (idx: number) => T) =>
      Array.from({ length: n }, (_, idx) => ({ idx, ...entry(idx) }));
    expect(bars(each(colour)).rects.filter((r) => r.fillHex === 'FF0000')).toHaveLength(n / 2);
    expect(pie(each(label)).labels.filter((l) => l.text.startsWith('p'))).toHaveLength(n);
  });
});

describe('buildCategoryScene', () => {
  it('emits one bar per (series, category) plus legend swatches, in bounds', () => {
    const scene = buildCategoryScene(barChart('col'), W, H, measure);
    // 2 series × 3 categories = 6 bars + 2 legend swatches.
    expect(scene.rects).toHaveLength(8);
    expect(inBounds(scene.rects)).toBe(true);
    // Bars carry the series fill colours.
    const fills = scene.rects.map((r) => r.fillHex);
    expect(fills).toContain('4472C4');
    expect(fills).toContain('ED7D31');
    // Axis lines + gridlines present.
    expect(scene.polylines.length).toBeGreaterThanOrEqual(2);
    // Title + category + tick + legend labels present.
    expect(scene.labels.some((l) => l.text === 'T')).toBe(true);
    expect(scene.labels.some((l) => l.text === 'A')).toBe(true);
  });

  it('keys filled series by a square, and by a bar beside a line’s key', () => {
    // As Excel for Mac prints probes x9r and ch6: 0.45 of a line, ruled as the
    // series but by no more than 0.4 of the size. 57362.xlsx: bars and a line.
    const base = barChart('col');
    const ruled = (widthPt: number): Chart => ({
      ...base,
      series: base.series.map((s) => ({ ...s, line: { colorHex: '000000', widthPt } })),
    });
    const keyOf = (chart: Chart) =>
      buildCategoryScene(chart, W, H, measure).rects.reduce((low, r) => (r.y < low.y ? r : low));
    const size = keyOf(ruled(1)).w / 0.45 / 1.2207;
    expect(keyOf(ruled(1))).toMatchObject({ strokeHex: '000000', strokeWidthPt: 1 });
    expect(keyOf(ruled(1)).h).toBeCloseTo(keyOf(ruled(1)).w, 6);
    expect(keyOf(ruled(6)).strokeWidthPt).toBeCloseTo(size * 0.4, 6);
    const [bars, line] = base.series;
    const combo: Chart = { ...base, series: [bars!, { ...line!, type: 'line' }] };
    expect(keyOf(combo).w).toBeCloseTo(19.2, 6);
  });

  it('gives the legend room on the side it stands on', () => {
    const at = (legendPos: 'b' | 'l' | 'r' | 't') => {
      const scene = buildCategoryScene({ ...barChart('col'), legendPos }, W, H, measure);
      const bars = scene.rects.filter((r) => r.h > 10 && r.w > 10);
      const name = scene.labels.find((l) => l.text === 'S1')!;
      return {
        name,
        left: Math.min(...bars.map((r) => r.x)),
        right: Math.max(...bars.map((r) => r.x + r.w)),
        top: Math.max(...bars.map((r) => r.y + r.h)),
        title: scene.labels.find((l) => l.text === 'T')!,
      };
    };
    expect(at('l').name.x).toBeLessThan(at('l').left);
    expect(at('l').left).toBeGreaterThan(at('b').left);
    expect(at('r').name.x).toBeGreaterThan(at('r').right);
    // Between the title and the plot, as Excel prints x9l's twelfth chart.
    expect(at('t').name.y).toBeGreaterThan(at('t').top);
    expect(at('t').name.y).toBeLessThan(at('t').title.y);
  });

  it('lists a stack’s series top down beside it, and in order elsewhere', () => {
    // As Excel for Mac prints probe x9l's second, third and seventh charts.
    const names = (over: Partial<Chart>): Array<string> => {
      const { labels } = buildCategoryScene({ ...barChart('col'), ...over }, W, H, measure);
      return labels
        .filter((l) => l.text === 'S1' || l.text === 'S2')
        .sort((a, b) => b.y - a.y || a.x - b.x)
        .map((l) => l.text);
    };
    expect(names({ legendPos: 'r', grouping: 'stacked' })).toEqual(['S2', 'S1']);
    expect(names({ legendPos: 'r' })).toEqual(['S1', 'S2']);
    expect(names({ legendPos: 'b', grouping: 'stacked' })).toEqual(['S1', 'S2']);
    expect(names({ legendPos: 'r', grouping: 'stacked', barDir: 'bar' })).toEqual(['S1', 'S2']);
  });

  it('runs a secondary axis as its author fixed it, its title clear of the legend', () => {
    const base = barChart('col');
    const [bars, line] = base.series;
    const combo: Chart = {
      ...base,
      legendPos: 'r',
      series: [bars!, { ...line!, values: [0.7, 0.72, 0.8], type: 'line', secondaryAxis: true }],
      secondaryValAxisTitle: 'Share',
      secondaryValAxisMin: 0.65,
      secondaryValAxisMax: 0.85,
      secondaryValAxisMajorUnit: 0.05,
      secondaryNumberFormat: '0%',
    };
    const { labels } = buildCategoryScene(combo, W, H, measure);
    expect(labels.filter((l) => l.text.endsWith('%')).map((l) => l.text)).toEqual([
      '65%',
      '70%',
      '75%',
      '80%',
      '85%',
    ]);
    const title = labels.find((l) => l.text === 'Share')!;
    expect(title.x).toBeLessThan(labels.find((l) => l.text === 'S1')!.x);
    const deleted = buildCategoryScene({ ...combo, secondaryValAxisDeleted: true }, W, H, measure);
    expect(deleted.labels.some((l) => l.text.endsWith('%'))).toBe(false);
  });

  it('lays out a horizontal bar chart within bounds too', () => {
    const scene = buildCategoryScene(barChart('bar'), W, H, measure);
    expect(scene.rects).toHaveLength(8);
    expect(inBounds(scene.rects)).toBe(true);
  });

  it("keeps a bar chart's category names and its last value inside the frame", () => {
    // The names stand right-aligned left of the plot, so the left of it is
    // sized by them, not by the value ticks that run along the foot; and the
    // last tick's label, centred under the plot's end, is given room too.
    const named: Chart = {
      ...barChart('bar'),
      categories: ['Grays Harbor', 'Walla Walla', 'Pend Oreille'],
      hasLegend: false,
    };
    const scene = buildCategoryScene(named, W, H, measure);
    for (const name of named.categories) {
      const label = scene.labels.find((l) => l.text === name)!;
      expect(label.align).toBe('right');
      expect(label.x - measure(name, label.sizePt)).toBeGreaterThanOrEqual(0);
    }
    const ticks = scene.labels.filter((l) => /^\d+$/.test(l.text));
    const last = ticks.reduce((a, b) => (b.x > a.x ? b : a));
    expect(last.x + measure(last.text, last.sizePt) / 2).toBeLessThanOrEqual(W);
  });

  it('runs the categories the other way when the axis says maxMin', () => {
    // §21.2.2.134 — dataValidationTableRange.xlsx ranks 38 counties and writes
    // `maxMin` so the ranking reads top-down; plotted in file order it comes out
    // upside down. A horizontal bar chart's first category is at the BOTTOM by
    // default, so reversing puts it at the top.
    const chart = { ...barChart('bar'), series: [barChart('bar').series[0]!], hasLegend: false };
    // Bars of the one series, top of the plot downwards.
    const barLengths = (c: Chart): Array<number> =>
      (buildChartScene(c, W, H, measure)?.rects ?? [])
        .filter((r) => r.fillHex === '4472C4')
        .sort((a, b) => b.y - a.y)
        .map((r) => Math.round(r.w));
    const labelOrder = (c: Chart): Array<string> =>
      (buildChartScene(c, W, H, measure)?.labels ?? [])
        .filter((l) => ['A', 'B', 'C'].includes(l.text))
        .sort((a, b) => b.y - a.y)
        .map((l) => l.text);

    expect(labelOrder(chart)).toEqual(['C', 'B', 'A']);
    expect(labelOrder({ ...chart, catAxisReversed: true })).toEqual(['A', 'B', 'C']);
    // The bars follow their categories rather than staying put.
    expect(barLengths({ ...chart, catAxisReversed: true })).toEqual(
      [...barLengths(chart)].reverse(),
    );
  });

  it('reads the values along the top of a ranking that runs top down (§21.2.2.33)', () => {
    // The value axis lies at the first category, which a reversed axis puts at
    // the top — unless the file says it crosses at the last.
    const chart: Chart = {
      ...barChart('bar'),
      series: [barChart('bar').series[0]!],
      hasLegend: false,
      catAxisReversed: true,
    };
    const valueLabels = (c: Chart) =>
      buildChartScene(c, W, H, measure)!.labels.filter((l) => /^\d+$/.test(l.text));
    const plotTop = (c: Chart) =>
      Math.max(
        ...buildChartScene(c, W, H, measure)!
          .rects.filter((r) => r.fillHex === '4472C4')
          .map((r) => r.y + r.h),
      );
    for (const l of valueLabels(chart)) expect(l.y).toBeGreaterThan(plotTop(chart));
    const atFoot = { ...chart, valAxisCrosses: 'max' as const };
    for (const l of valueLabels(atFoot)) expect(l.y).toBeLessThan(plotTop(atFoot));
  });

  it('labels a crowded axis from where it starts, and counts its points down when reversed', () => {
    // No categories: the points' indices, which a reversed axis counts from the
    // top — and the first is labelled, wherever the thinning falls.
    const many: Chart = {
      ...barChart('bar'),
      categories: [],
      hasLegend: false,
      catAxisReversed: true,
      series: [{ name: 'S', values: Array.from({ length: 60 }, (_, i) => i + 1) }],
    };
    const names = buildChartScene(many, W, H, measure)!
      .labels.filter((l) => l.align === 'right')
      .sort((a, b) => b.y - a.y)
      .map((l) => l.text);
    expect(names[0]).toBe('1');
    expect(Number(names[1])).toBeGreaterThan(1);
  });

  it('fills the whole slot when the file asks for no gap', () => {
    // §21.2.2.75 `gapWidth="0"` — both references draw bars that touch.
    const scene = buildCategoryScene(
      {
        ...barChart('col'),
        series: [barChart('col').series[0]!],
        gapPercent: 0,
        hasLegend: false,
      },
      W,
      H,
      measure,
    );
    const bars = scene.rects.filter((r) => r.fillHex === '4472C4');
    expect(bars).toHaveLength(3);
    const xs = bars.map((b) => b.x).sort((a, b) => a - b);
    // Each bar starts exactly where the one before it ends.
    expect(xs[1]! - xs[0]!).toBeCloseTo(bars[0]!.w, 6);
  });

  it('stands a stack one bar wide, its gap a percentage of that width (§21.2.2.75)', () => {
    // Excel's PDF: a stack at `gapWidth="150"` is 0.4 of its slot, as one bar is.
    const widths = (gapPercent: number | undefined): Array<number> => {
      const chart: Chart = {
        ...barChart('col'),
        grouping: 'stacked',
        hasLegend: false,
        ...(gapPercent === undefined ? {} : { gapPercent }),
      };
      const bars = buildCategoryScene(chart, W, H, measure).rects.filter(
        (r) => r.fillHex === '4472C4',
      );
      const pitch = bars[1]!.x - bars[0]!.x;
      return bars.map((b) => b.w / pitch);
    };
    for (const w of widths(undefined)) expect(w).toBeCloseTo(0.4, 6);
    for (const w of widths(0)) expect(w).toBeCloseTo(1, 6);
  });

  it("spaces a cluster's bars by their overlap (§21.2.2.131)", () => {
    // Excel's PDF: three series at `overlap="-27"`, `gapWidth="219"` — each bar
    // a 5.73rd of its slot, the next 1.27 of a width on.
    const three: Chart = {
      ...barChart('col'),
      hasLegend: false,
      gapPercent: 219,
      overlapPercent: -27,
      series: [
        { name: 'S1', values: [10, 20, 15], colorHex: '4472C4' },
        { name: 'S2', values: [12, 18, 25], colorHex: 'ED7D31' },
        { name: 'S3', values: [4, 14, 8], colorHex: 'A5A5A5' },
      ],
    };
    const firstOf = (scene: ChartScene, hex: string) =>
      scene.rects.filter((r) => r.fillHex === hex).sort((a, b) => a.x - b.x)[0]!;
    const scene = buildCategoryScene(three, W, H, measure);
    const [a, b, c] = ['4472C4', 'ED7D31', 'A5A5A5'].map((hex) => firstOf(scene, hex));
    const slot =
      firstOf({ ...scene, rects: scene.rects.filter((r) => r !== a) }, '4472C4').x - a!.x;
    expect(a!.w / slot).toBeCloseTo(1 / 5.73, 6);
    expect((b!.x - a!.x) / a!.w).toBeCloseTo(1.27, 6);
    expect((c!.x - b!.x) / a!.w).toBeCloseTo(1.27, 6);
    // …and `overlap="100"` lays the cluster's bars one on the next.
    const piled = buildCategoryScene({ ...three, overlapPercent: 100 }, W, H, measure);
    const xs = ['4472C4', 'ED7D31', 'A5A5A5'].map((hex) => firstOf(piled, hex).x);
    expect(new Set(xs.map((x) => x.toFixed(6))).size).toBe(1);
  });

  it('rescales the value axis to summed totals when stacked', () => {
    // Clustered tops out at the max single value (25). Stacked tops at the max
    // category sum (cat2 = 15+25 = 40).
    const clustered = buildCategoryScene(
      { ...barChart('col'), grouping: 'clustered' },
      W,
      H,
      measure,
    );
    const stacked = buildCategoryScene({ ...barChart('col'), grouping: 'stacked' }, W, H, measure);
    const topTick = (s: ChartScene): number =>
      Math.max(...s.labels.filter((l) => /^\d+$/u.test(l.text)).map((l) => Number(l.text)));
    // The clustered axis reaches over the tallest BAR and no further; the
    // stacked one has to reach over the tallest SUM.
    expect(topTick(clustered)).toBe(30);
    expect(clustered.labels.some((l) => l.text === '40')).toBe(false);
    expect(topTick(stacked)).toBeGreaterThanOrEqual(40);
    expect(stacked.labels.some((l) => l.text === '40')).toBe(true);
    expect(inBounds(stacked.rects)).toBe(true);
  });

  it('labels the value axis as a percentage when percentStacked', () => {
    const scene = buildCategoryScene(
      { ...barChart('col'), grouping: 'percentStacked' },
      W,
      H,
      measure,
    );
    expect(scene.labels.some((l) => l.text === '100%')).toBe(true);
    expect(inBounds(scene.rects)).toBe(true);
  });
});

const pointsInBounds = (
  polys: ReadonlyArray<{ points: ReadonlyArray<readonly [number, number]> }>,
) => polys.every((p) => p.points.every(([x, y]) => x >= -1 && y >= -1 && x <= W + 1 && y <= H + 1));

describe('chart polish (#57)', () => {
  it('prints datum values as labels when showValues is set', () => {
    // 12 and 25 are data values but not axis ticks (ticks: 0/10/20/30).
    const plain = buildCategoryScene(barChart('col'), W, H, measure);
    const labelled = buildCategoryScene({ ...barChart('col'), showValues: true }, W, H, measure);
    expect(plain.labels.some((l) => l.text === '12')).toBe(false);
    expect(labelled.labels.some((l) => l.text === '12')).toBe(true);
    expect(labelled.labels.some((l) => l.text === '25')).toBe(true);
  });

  it('emits axis-title labels', () => {
    const scene = buildCategoryScene(
      { ...barChart('col'), catAxisTitle: 'Quarter', valAxisTitle: 'Sales' },
      W,
      H,
      measure,
    );
    expect(scene.labels.some((l) => l.text === 'Quarter')).toBe(true);
    expect(scene.labels.some((l) => l.text === 'Sales')).toBe(true);
  });

  it('auto-mins the line value axis away from 0 when data is far from it', () => {
    const line: Chart = {
      type: 'line',
      categories: ['A', 'B', 'C'],
      hasLegend: false,
      series: [{ name: 'S', values: [100, 110, 105], colorHex: '4472C4' }],
    };
    const scene = buildCategoryScene(line, W, H, measure);
    expect(scene.labels.some((l) => l.text === '100')).toBe(true);
    expect(scene.labels.some((l) => l.text === '0')).toBe(false);
  });
});

describe('buildCategoryScene', () => {
  it('draws each area over the ones before it', () => {
    // Excel for Mac prints x9r's last series in front; WithThreeCharts.xlsx's
    // second lay hidden behind its first.
    const scene = buildCategoryScene({ ...barChart('col'), type: 'area' }, W, H, measure);
    expect(scene.polygons!.map((p) => p.fillHex)).toEqual(['4472C4', 'ED7D31']);
  });

  it('emits one filled band per series, in bounds', () => {
    const scene = buildCategoryScene({ ...barChart('col'), type: 'area' }, W, H, measure);
    expect(scene.polygons).toHaveLength(2);
    expect(pointsInBounds(scene.polygons!)).toBe(true);
    expect(scene.polygons!.every((p) => p.fillHex?.length === 6)).toBe(true);
  });

  it('stacks bands and pins the percent axis at 100%', () => {
    const scene = buildCategoryScene(
      { ...barChart('col'), type: 'area', grouping: 'percentStacked' },
      W,
      H,
      measure,
    );
    expect(scene.polygons).toHaveLength(2);
    expect(scene.labels.some((l) => l.text === '100%')).toBe(true);
  });
});

describe('buildScatterScene', () => {
  const scatter: Chart = {
    type: 'scatter',
    categories: [],
    hasLegend: false,
    series: [{ name: 'S', values: [2, 4, 8, 6], xValues: [1, 2, 3, 4], colorHex: '4472C4' }],
  };

  it('plots one marker per (x,y) point, in bounds', () => {
    const scene = buildScatterScene(scatter, W, H, measure);
    expect(scene.rects).toHaveLength(0); // no legend swatches
    expect(scene.marks).toHaveLength(4);
    const at = scene.marks!.flatMap((m) => m.points.map(([x, y]) => ({ x, y, w: 0, h: 0 })));
    expect(inBounds(at)).toBe(true);
    expect(scene.marks!.every((m) => m.fillHex === '4472C4')).toBe(true);
    // Both axes drawn (≥ 2 axis lines + gridlines).
    expect(scene.polylines.length).toBeGreaterThanOrEqual(2);
  });
});

describe('point markers', () => {
  // Excel for Mac's print of our probe x9g: a 10 pt marker of each symbol, red
  // under a 2.25 pt blue line, as boxes about its point.
  const marked = (symbol: ChartMarkerSymbol | undefined, line?: ChartLineStyle) => {
    const scene = buildCategoryScene(
      {
        type: 'line',
        categories: ['A'],
        hasLegend: false,
        lineMarkers: true,
        series: [
          {
            values: [1],
            line: { none: true },
            ...(symbol
              ? { marker: { symbol, sizePt: 10, fillHex: 'FF0000', ...(line ? { line } : {}) } }
              : {}),
          },
        ],
      },
      W,
      H,
      measure,
    );
    const mid = scene.wedges[0] ?? { cx: 0, cy: 0 };
    const all = scene.marks!.flatMap((m) => m.points);
    const [cx, cy] = all.length
      ? [
          symbol === 'dot'
            ? all[0]![0]
            : (Math.min(...all.map((p) => p[0])) + Math.max(...all.map((p) => p[0]))) / 2,
          (Math.min(...all.map((p) => p[1])) + Math.max(...all.map((p) => p[1]))) / 2,
        ]
      : [mid.cx, mid.cy];
    return {
      discs: scene.wedges.map((w) => [w.r, w.fillHex, w.strokeHex, w.strokeWidthPt]),
      marks: scene.marks!.map((m) => [
        m.fillHex,
        m.strokeHex,
        m.points.map(([x, y]) => [
          Math.round((x - cx) * 10) / 10 + 0,
          Math.round((y - cy) * 10) / 10 + 0,
        ]),
      ]),
    };
  };
  const blue: ChartLineStyle = { colorHex: '0000CC', widthPt: 2.25 };
  const box = (l: number, r: number, h: number) => [
    [l, -h],
    [r, -h],
    [r, h],
    [l, h],
  ];

  it('draws each symbol to its size as Excel does (§21.2.2.107)', () => {
    expect(marked('circle', blue).discs).toEqual([[5, 'FF0000', '0000CC', 2.25]]);
    expect(marked('square', blue).marks).toEqual([['FF0000', '0000CC', box(-5, 5, 5)]]);
    expect(marked('diamond', blue).marks).toEqual([
      [
        'FF0000',
        '0000CC',
        [
          [0, -5],
          [5, 0],
          [0, 5],
          [-5, 0],
        ],
      ],
    ]);
    expect(marked('triangle', blue).marks).toEqual([
      [
        'FF0000',
        '0000CC',
        [
          [-5, -5],
          [5, -5],
          [0, 5],
        ],
      ],
    ]);
    expect(marked('dash', blue).marks).toEqual([['FF0000', '0000CC', box(-5, 5, 1)]]);
    expect(marked('dot', blue).marks).toEqual([['FF0000', '0000CC', box(0, 5, 1)]]);
    expect(marked('plus', blue).marks).toEqual([
      ['FF0000', undefined, box(-5, 5, 5)],
      [
        undefined,
        '0000CC',
        [
          [0, -5],
          [0, 5],
        ],
      ],
      [
        undefined,
        '0000CC',
        [
          [-5, 0],
          [5, 0],
        ],
      ],
    ]);
    expect(marked('x', blue).marks).toHaveLength(3);
    expect(marked('star', blue).marks).toHaveLength(4);
    expect(marked('none', blue)).toEqual({ discs: [], marks: [] });
  });

  it('strokes no outline the marker hides, and the series’ colour where it states none', () => {
    expect(marked('square', { none: true }).marks).toEqual([['FF0000', undefined, box(-5, 5, 5)]]);
    expect(marked('star', { none: true }).marks).toHaveLength(1);
    expect(marked('circle').discs[0]!.slice(2)).toEqual(['4472C4', 0.75]);
  });
});

describe('buildCategoryScene', () => {
  const lineChart: Chart = {
    type: 'line',
    categories: ['A', 'B', 'C'],
    hasLegend: false,
    series: [
      { name: 'S1', values: [1, 2, 3], colorHex: '4472C4' },
      { name: 'S2', values: [3, 1, 2], colorHex: 'ED7D31' },
    ],
  };

  it('emits one polyline per series, each with a point per category', () => {
    const scene = buildCategoryScene(lineChart, W, H, measure);
    const seriesLines = scene.polylines.filter((p) => p.widthPt === 1.5);
    expect(seriesLines).toHaveLength(2);
    expect(seriesLines[0]!.points).toHaveLength(3);
    expect(seriesLines[0]!.strokeHex).toBe('4472C4');
    expect(seriesLines[1]!.strokeHex).toBe('ED7D31');
    // All points within the box.
    for (const pl of seriesLines) {
      for (const [x, y] of pl.points) {
        expect(x).toBeGreaterThanOrEqual(-1);
        expect(x).toBeLessThanOrEqual(W + 1);
        expect(y).toBeGreaterThanOrEqual(-1);
        expect(y).toBeLessThanOrEqual(H + 1);
      }
    }
  });
});

describe('buildPieScene', () => {
  const pie: Chart = {
    type: 'pie',
    categories: ['A', 'B', 'C', 'D'],
    hasLegend: true,
    legendPos: 'r',
    series: [{ values: [40, 30, 20, 10] }],
  };

  it('emits one wedge per slice, sweeping a full clockwise turn', () => {
    const scene = buildPieScene(pie, W, H, measure);
    expect(scene.wedges).toHaveLength(4);
    const total = scene.wedges.reduce((a, w) => a + w.sweepRad, 0);
    expect(total).toBeCloseTo(-2 * Math.PI, 5); // clockwise
    expect(scene.wedges[0]!.sweepRad).toBeCloseTo(-0.4 * 2 * Math.PI, 5); // 40%
    // Slice colours cycle the accent palette.
    expect(scene.wedges[0]!.fillHex).toBe('4472C4');
    expect(scene.wedges[1]!.fillHex).toBe('ED7D31');
  });

  it('produces no wedges when the total is zero', () => {
    const empty: Chart = { ...pie, series: [{ values: [0, 0] }] };
    expect(buildPieScene(empty, W, H, measure).wedges).toHaveLength(0);
  });

  it('leaves a doughnut its hole', () => {
    const plain = buildPieScene(pie, W, H, measure);
    const ring = buildPieScene({ ...pie, doughnut: true }, W, H, measure);
    expect(plain.wedges.map((w) => w.innerR)).toEqual([undefined, undefined, undefined, undefined]);
    expect(ring.wedges.map((w) => w.innerR! / w.r)).toEqual([0.5, 0.5, 0.5, 0.5]);
  });
});

// Excel for Mac's PDFs of our probes x9s, x9t, x9v and x9y: an interval of an
// upright axis is never under 1.1 lines of its labels, and never over ten to it.
describe('how finely a value axis is cut', () => {
  const width = (t: string, sizePt = 10): number => t.length * sizePt * 0.5;
  const VALUES = [30, 45, 60, 90, 20, 70, 50, 40];
  const stepOf = (sizePt: number, more: Partial<Chart> = {}, h = 195): number => {
    const chart: Chart = {
      type: 'bar',
      categories: [...'abcdefgh'],
      series: [{ name: 'S', values: VALUES }],
      hasLegend: false,
      text: { catAxis: { sizePt }, valAxis: { sizePt } },
      ...more,
    };
    const ticks = buildChartScene(chart, 325, h, width)!
      .labels.map((l) => Number(l.text))
      .filter((v) => Number.isFinite(v));
    const sorted = [...new Set(ticks)].sort((a, b) => a - b);
    return sorted[1]! - sorted[0]!;
  };

  it('goes by the size of its labels', () => {
    expect([6, 8, 9, 10, 12, 14, 18, 24].map((n) => stepOf(n))).toEqual([
      10, 10, 10, 10, 20, 20, 20, 50,
    ]);
  });

  it('goes by its own length, not the chart’s', () => {
    // Ten intervals of 13.43pt, and 36.1pt under and over the plot.
    expect(stepOf(10, {}, 171)).toBe(10);
    expect(stepOf(10, {}, 170)).toBe(20);
    expect(stepOf(10, { title: 'T' }, 171)).toBe(20);
    expect(stepOf(10, { plotBox: { x: 0.1, y: 0.1, w: 0.8, h: 0.5, inner: true } })).toBe(20);
  });

  it('goes by it on both axes of a scatter, and on a second one', () => {
    const scatter = (sizePt: number) =>
      stepOf(sizePt, {
        type: 'scatter',
        categories: [],
        xAxisMajorUnit: 50,
        series: [{ name: 'S', values: VALUES, xValues: VALUES }],
      });
    expect([scatter(10), scatter(12), scatter(24)]).toEqual([10, 20, 50]);
    const second = (sizePt: number) =>
      stepOf(10, {
        valAxisDeleted: true,
        series: [
          { name: 'S', values: VALUES },
          { name: 'T', values: VALUES, secondaryAxis: true },
        ],
        text: { catAxis: { sizePt: 10 }, valAxis: { sizePt: 10 }, secondaryValAxis: { sizePt } },
      });
    expect([second(10), second(18)]).toEqual([10, 20]);
  });
});
