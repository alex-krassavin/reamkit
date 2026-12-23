/**
 * A chart as a member of a group of shapes.
 *
 * §20.5.2.17 — a group holds shapes, pictures, groups and GRAPHIC FRAMES, and
 * the frame is what a chart stands in. {@link ShapeGroupChild} holds shapes
 * alone; a picture comes in as a shape whose fill is the picture, and a chart
 * as a shape that paints nothing of its own and holds the chart for its text,
 * edge to edge. Every reader of a shape's text — the fonts it needs, the lines
 * it is laid out in, what a format cannot say — then meets the chart too.
 */

import type {
  Chart,
  ChartBlock,
  ParagraphProperties,
  ShapeBlock,
  ShapeGeometry,
  ShapeGroupChild,
} from '@/core/document-model/types';
import type { Pt } from '@/core/ir';
import { pt } from '@/core/ir';

const NO_OUTLINE: ShapeGeometry = {
  kind: 'custom',
  custom: { pathWidth: 0, pathHeight: 0, commands: [] },
};
const NO_ROOM = {
  insetLeft: pt(0),
  insetTop: pt(0),
  insetRight: pt(0),
  insetBottom: pt(0),
};

const SINGLE: ParagraphProperties = { spacingLine: pt(12), spacingLineRule: 'auto' };

/**
 * The shape that stands for a chart's frame.
 *
 * @param chart The chart, at the size its frame has.
 * @returns A shape of that size with the chart for its text.
 */
export function chartFrame(chart: ChartBlock): ShapeBlock {
  return {
    width: chart.width,
    height: chart.height,
    geometry: NO_OUTLINE,
    fill: { kind: 'none' },
    // Its own spacing, not the document's: a style of lines an exact height tall
    // would stand the chart out of its frame.
    text: {
      content: [{ kind: 'chart', chart: { ...chart, paragraphProperties: SINGLE } }],
      ...NO_ROOM,
      anchor: 't',
    },
    paragraphProperties: {},
  };
}

/**
 * The chart a shape is the frame of, if it is one: the inverse of
 * {@link chartFrame}. A text box that happens to hold a chart has an outline of
 * its own, painted or not, and is not a frame.
 */
export function framedChart(shape: ShapeBlock): ChartBlock | undefined {
  if (shape.geometry.kind !== 'custom' || shape.geometry.custom?.commands.length !== 0) {
    return undefined;
  }
  const content = shape.text?.content ?? [];
  const only = content.length === 1 ? content[0] : undefined;
  return only?.kind === 'chart' ? only.chart : undefined;
}

/** A shape at another size, and the chart it frames with it. */
export function shapeAtSize(shape: ShapeBlock, width: Pt, height: Pt): ShapeBlock {
  const chart = framedChart(shape);
  return chart
    ? { ...shape, ...chartFrame({ ...chart, width, height }) }
    : { ...shape, width, height };
}

/**
 * The shapes drawn over a chart, where they stand in a frame of a size.
 *
 * @param chart    The chart.
 * @param widthPt  Its frame's width.
 * @param heightPt Its frame's height.
 * @returns Each shape at the size it has there, and its corner from the frame's
 *          top left, as the members of a group stand in theirs.
 */
export function chartShapesAt(
  chart: Chart,
  widthPt: number,
  heightPt: number,
): ReadonlyArray<ShapeGroupChild> {
  return (chart.shapesOver ?? []).map(({ shape, x, y, width, height }) => ({
    shape:
      width === undefined || height === undefined
        ? shape
        : { ...shape, width: pt(width * widthPt), height: pt(height * heightPt) },
    xPt: pt(x * widthPt),
    yPt: pt(y * heightPt),
  }));
}
