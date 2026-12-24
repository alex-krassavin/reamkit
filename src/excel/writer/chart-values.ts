// ECMA-376 Part 1 §21.2.2 — the copies a written chart keeps of the cells it names.

import type { Chart, ChartErrorBars, ChartSeries } from '@/core/document-model';
import type { ChartCell, ChartCellSource } from '@/core/drawingml/chart-caches';
import { nameOfCells } from '@/core/drawingml/chart-caches';
import { pointsPerSeries } from '@/core/drawingml/chart-parser';

/**
 * A chart with the numbers and names its cells hold now. It was read with a copy of
 * them, and a workbook whose cells were changed since is not to bring that copy back.
 *
 * @param chart The chart, as it was read.
 * @param cells The workbook's cells.
 * @returns The chart, itself where its cells are the ones it was read with.
 */
export function withValuesOf(chart: Chart, cells: ChartCellSource): Chart {
  const most = pointsPerSeries(chart.series.length);
  const held = (ref: string | undefined, isName = false) => {
    const columns = ref && cells.cellsOf(ref, !isName && !chart.plotsHiddenCells, most);
    // Of cells not all worked out, the copy is the better witness.
    return columns && !columns.some((c) => c.some((cell) => cell?.kind === 'uncalculated'))
      ? columns
      : undefined;
  };
  const series = chart.series.map((s): ChartSeries => {
    const now: { -readonly [K in keyof ChartSeries]?: ChartSeries[K] } = {};
    const names = held(s.nameRef, true);
    const name = names && nameOfCells(names);
    if (name !== undefined && name !== (s.name ?? '')) now.name = name;

    const values = held(s.valuesRef)?.flat();
    if (values && !areThese(s.values, values)) {
      now.values = values.map(numberOf);
      now.blanks = placesOf(values, (cell) => cell === undefined);
      now.notAvailable = placesOf(values, (cell) => cell?.kind === 'notAvailable');
    }
    const xs = s.xValues && held(s.xValuesRef)?.flat();
    // One text among them, and Excel counts the points instead.
    if (xs && !xs.some((cell) => cell?.kind === 'text') && !areThese(s.xValues, xs)) {
      now.xValues = xs.map(numberOf);
    }
    const sizes = s.bubbleSizes && held(s.bubbleSizesRef)?.flat();
    if (sizes && !areThese(s.bubbleSizes, sizes)) now.bubbleSizes = sizes.map(numberOf);
    const errorBars = s.errorBars?.map((bars): ChartErrorBars => {
      const [plus, minus] = [bars.plusRef, bars.minusRef].map((ref) => ref && held(ref)?.flat());
      const isPlusNew = bars.plus && plus && !areThese(bars.plus, plus);
      const isMinusNew = bars.minus && minus && !areThese(bars.minus, minus);
      if (!isPlusNew && !isMinusNew) return bars;
      return {
        ...bars,
        ...(isPlusNew ? { plus: plus.map(numberOf) } : {}),
        ...(isMinusNew ? { minus: minus.map(numberOf) } : {}),
      };
    });
    if (errorBars?.some((bars, i) => bars !== s.errorBars![i])) now.errorBars = errorBars;
    return Object.keys(now).length > 0 ? { ...s, ...now } : s;
  });
  return series.some((s, i) => s !== chart.series[i]) ? { ...chart, series } : chart;
}

type Cells = ReadonlyArray<ChartCell | undefined>;

const numberOf = (cell: ChartCell | undefined): number => cell?.value ?? 0;

const areThese = (numbers: ReadonlyArray<number>, cells: Cells): boolean =>
  numbers.length === cells.length && cells.every((cell, i) => numberOf(cell) === numbers[i]);

const placesOf = (
  cells: Cells,
  isMeant: (cell: ChartCell | undefined) => boolean,
): ReadonlyArray<number> => cells.flatMap((cell, i) => (isMeant(cell) ? [i] : []));
