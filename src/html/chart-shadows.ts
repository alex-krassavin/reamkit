// The shadows of a chart's parts as SVG, among the parts themselves.

import type { ShapeFill, ShapeShadow } from '@/core/document-model';
import type { StrokeStyle, VectorPath, VectorShape } from '@/core/vector';

import { castShadow, shadowParts } from '@/core/drawingml/shape-shadow';
import { shadowSvg } from '@/core/drawingml/shadow-svg';

/** A part of a chart as its shadow is cast: its outline, its fill and its rule. */
export interface CastingPart {
  readonly path: VectorPath;
  readonly fillHex?: string;
  readonly fill?: ShapeFill;
  readonly stroke?: StrokeStyle;
}

/**
 * The shadow of a part of a chart, for a drawing whose y runs up from the chart's
 * foot: turned back, since a shadow falls down the page.
 *
 * @param shadow  The shadow it states, if it does.
 * @param part    The part.
 * @param heightPt The chart's height.
 * @param nextId  Names what the shadow defines, each name used once.
 * @param fmt     How the writer writes a number.
 * @returns The markup to put before the part, empty where it casts none.
 */
export function chartShadowSvg(
  shadow: ShapeShadow | undefined,
  { path, fillHex, fill, stroke }: CastingPart,
  heightPt: number,
  nextId: () => string,
  fmt: (n: number) => string,
): string {
  if (!shadow) return '';
  const transform: VectorShape['transform'] = [1, 0, 0, -1, 0, heightPt];
  const outline = { paths: [path], transform, ...(stroke ? { stroke } : {}) };
  const shape: VectorShape = {
    ...outline,
    ...(fill?.gradient ? { fillGradient: fill.gradient } : {}),
    ...(fill?.alpha !== undefined ? { fillAlpha: fill.alpha } : {}),
    shadow: castShadow(shadow, outline, {}),
  };
  const isFilled = fill ? fill.kind !== 'none' : fillHex !== undefined;
  const cast = shadowParts(shape, isFilled).map((s) => shadowSvg(s, nextId(), fmt));
  return `<g transform="matrix(1 0 0 -1 0 ${fmt(heightPt)})">${cast.join('')}</g>`;
}
