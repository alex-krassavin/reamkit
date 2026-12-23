// What the parts of a chart are filled with where one opaque colour does not say
// it: a gradient, a picture, a colour one sees through, nothing at all. The model
// keeps such a fill beside the one colour that stands in for it wherever there is
// only room for a colour: a line's stroke, the side of a 3-D bar behind a picture.

import type { Chart, ChartSeries, ShapeFill } from '@/core/document-model';
import type { ColorResolver } from '@/core/drawingml/colors';
import type { PoNode } from '@/core/po-helpers';
import type { ResourceId } from '@/core/ir';
import { parseFill } from '@/core/drawingml/fill-parser';

/** Maps the relationship id of a blip in the chart's part to its picture. */
export type ChartImageResolver = (relId: string) => ResourceId | undefined;

/**
 * The fill a chart part's `c:spPr` states where one opaque colour is not all of it.
 *
 * @param spPr         The part's shape properties, if it has them.
 * @param resolveColor Maps a DrawingML colour reference to a 6-hex string.
 * @param resolveImage Maps a blip's relationship id to its picture.
 * @returns The fill; `undefined` for an opaque colour, for a pattern, which is
 *          drawn as its even tone, and where nothing is stated.
 */
export function chartFillOf(
  spPr: PoNode | undefined,
  resolveColor: ColorResolver,
  resolveImage?: ChartImageResolver,
): ShapeFill | undefined {
  if (!spPr) return undefined;
  const fill = parseFill(spPr, resolveColor, resolveImage);
  if (fill.kind === 'gradient') return fill.gradient ? fill : undefined;
  if (fill.kind === 'picture') return fill;
  return fill.kind === 'solid' && (fill.alpha ?? 1) < 1 ? fill : undefined;
}

/** `{ fill }`, or nothing where there is none. */
export const withFill = (fill: ShapeFill | undefined): { readonly fill?: ShapeFill } =>
  fill ? { fill } : {};

/**
 * A fill as a face turned from the light shows it. A picture is on the front of
 * a 3-D part alone: its other faces are in the colour that stands in for it.
 *
 * @param fill  The fill of the part's front.
 * @param shade Darkens an RRGGBB colour as that face is darkened.
 * @returns The face's fill, `undefined` where the darkened stand-in is all of it.
 */
export function shadedFill(
  fill: ShapeFill | undefined,
  shade: (hex: string) => string,
): ShapeFill | undefined {
  if (!fill || fill.kind === 'picture') return undefined;
  const { gradient, colorHex } = fill;
  return {
    ...fill,
    ...(colorHex ? { colorHex: shade(colorHex) } : {}),
    ...(gradient
      ? {
          gradient: {
            ...gradient,
            stops: gradient.stops.map((s) => ({ ...s, colorHex: shade(s.colorHex) })),
          },
        }
      : {}),
  };
}

/** Every fill of a chart's parts that one opaque colour does not say. */
export function chartFills(chart: Chart): ReadonlyArray<ShapeFill> {
  const ofSeries = (s: ChartSeries): ReadonlyArray<ShapeFill | undefined> => [
    s.fill,
    s.marker?.fill,
    ...(s.pointColors ?? []).map((p) => p.fill),
    ...(s.pointMarkers ?? []).map((p) => p.marker.fill),
  ];
  return [
    chart.frameFill,
    chart.plotFill,
    chart.floor?.fill,
    chart.sideWall?.fill,
    chart.backWall?.fill,
    ...Object.values(chart.boxes ?? {}).map((box) => box.fill),
    ...(chart.lineGroups ?? []).flatMap(({ upDownBars: b }) => [b?.up.fill, b?.down.fill]),
    ...chart.series.flatMap(ofSeries),
  ].filter((fill) => fill !== undefined);
}

/** The pictures a chart's parts are filled with. */
export const chartPictures = (chart: Chart): ReadonlySet<ResourceId> =>
  new Set(
    chartFills(chart).flatMap((f) => (f.imageResource === undefined ? [] : [f.imageResource])),
  );
