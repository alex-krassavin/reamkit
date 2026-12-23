// A drawing at a scale, everything in it with it, as a sheet that is fitted to its
// pages shrinks one.

import type {
  BodyElement,
  ChartBlock,
  RunProperties,
  ShapeBlock,
} from '@/core/document-model/types';
import type { Pt } from '@/core/ir';
import { DEFAULT_RESOLVED_RUN } from '@/core/style-cascade';
import { DEFAULT_INSET_LR_PT, DEFAULT_INSET_TB_PT } from '@/core/drawingml/shape-render';
import { pt } from '@/core/ir';

/**
 * A drawing's own size and everything drawn inside it at the print scale: its
 * text, the room round its text, its outline, its shadow and, in a group, each
 * member. Excel shrinks a shape on a fitted sheet as one picture: our probe
 * x8h fits a sheet at 31% and its text box's 20pt text prints at 6.2pt, its
 * 7.2pt inset at 2.2pt and its 2pt outline at 0.62pt. Shrunk as a box alone,
 * the text kept its size in a box a third as big and ran out of it.
 */
export function scaledShape(shape: ShapeBlock, scale: number): ShapeBlock {
  const line = shape.line;
  const shadow = shape.shadow;
  const text = shape.text;
  return {
    ...shape,
    width: pt(shape.width * scale),
    height: pt(shape.height * scale),
    ...(line && line.fill !== 'none'
      ? { line: { ...line, width: pt((line.width ?? 0.75) * scale) } }
      : {}),
    ...(shadow
      ? {
          shadow: {
            ...shadow,
            dxPt: shadow.dxPt * scale,
            dyPt: shadow.dyPt * scale,
            blurPt: shadow.blurPt * scale,
          },
        }
      : {}),
    ...(text
      ? {
          text: {
            ...text,
            content: text.content.map((el) => scaledBlock(el, scale)),
            // The room DrawingML gives text a body states none for
            // (§20.1.2.1.1) shrinks with the rest.
            insetLeft: pt((text.insetLeft ?? DEFAULT_INSET_LR_PT) * scale),
            insetTop: pt((text.insetTop ?? DEFAULT_INSET_TB_PT) * scale),
            insetRight: pt((text.insetRight ?? DEFAULT_INSET_LR_PT) * scale),
            insetBottom: pt((text.insetBottom ?? DEFAULT_INSET_TB_PT) * scale),
          },
        }
      : {}),
    ...(shape.children
      ? {
          children: shape.children.map((child) => ({
            ...child,
            shape: scaledShape(child.shape, scale),
            xPt: pt(child.xPt * scale),
            yPt: pt(child.yPt * scale),
          })),
        }
      : {}),
  };
}

/**
 * A chart at the print scale: Excel shrinks it as it does a shape, its words,
 * its rules and its markers with its frame.
 *
 * @param chart The chart, at its own size or at a scale already.
 * @param scale How large it is to be against that, 1 the same.
 * @returns The chart; as it was at 1.
 */
export function scaledChart(chart: ChartBlock, scale: number): ChartBlock {
  if (!(scale > 0) || scale === 1) return chart;
  return {
    ...chart,
    width: pt(chart.width * scale),
    height: pt(chart.height * scale),
    scale: (chart.scale ?? 1) * scale,
  };
}

/** What a drawing holds for its text at the print scale: a paragraph, or the chart it frames. */
function scaledBlock(el: BodyElement, scale: number): BodyElement {
  if (el.kind === 'chart') return { ...el, chart: scaledChart(el.chart, scale) };
  if (el.kind !== 'paragraph') return el;
  const p = el.paragraph.properties;
  const by = (v: number | undefined): Pt | undefined =>
    v === undefined ? undefined : pt(v * scale);
  // A line spacing in points is a length; a multiple of the line is not.
  const lineInPoints = p.spacingLineRule === 'exact' || p.spacingLineRule === 'atLeast';
  return {
    ...el,
    paragraph: {
      ...el.paragraph,
      properties: {
        ...p,
        ...defined('spacingBefore', by(p.spacingBefore)),
        ...defined('spacingAfter', by(p.spacingAfter)),
        ...(lineInPoints ? defined('spacingLine', by(p.spacingLine)) : {}),
        ...defined('indentLeft', by(p.indentLeft)),
        ...defined('indentRight', by(p.indentRight)),
        ...defined('indentFirstLine', by(p.indentFirstLine)),
        ...(p.tabs
          ? { tabs: p.tabs.map((tab) => ({ ...tab, positionPt: pt(tab.positionPt * scale) })) }
          : {}),
        ...(p.runProperties ? { runProperties: scaledRun(p.runProperties, scale) } : {}),
      },
      runs: el.paragraph.runs.map((run) => ({
        ...run,
        properties: scaledRun(run.properties, scale),
      })),
    },
  };
}

/**
 * A run's sizes at the print scale (scaledShape). A run that states no size
 * is set in the cascade's root size once the sheet is projected, so that is
 * the size it shrinks from.
 */
function scaledRun(props: RunProperties, scale: number): RunProperties {
  const by = (v: number | undefined): Pt | undefined =>
    v === undefined ? undefined : pt(v * scale);
  return {
    ...props,
    fontSizePt: pt((props.fontSizePt ?? DEFAULT_RESOLVED_RUN.fontSizePt) * scale),
    ...defined('fontSizeCsPt', by(props.fontSizeCsPt)),
    ...defined('letterSpacingPt', by(props.letterSpacingPt)),
    ...defined('raisePt', by(props.raisePt)),
  };
}

/** `{ [key]: value }`, or nothing when the value is not there. */
function defined<TKey extends string, TValue>(
  key: TKey,
  value: TValue | undefined,
): { [P in TKey]?: TValue } {
  return value === undefined ? {} : ({ [key]: value } as { [P in TKey]?: TValue });
}
