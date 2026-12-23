import type { BodyElement, ShapeBlock, UndrawnEffect } from '@/core/document-model';
import type { FlowDoc } from '@/core/ir/flow';
import type { Loss } from '@/core/ir';
import { FEATURES } from '@/core/ir';
import { isKnownPreset } from '@/core/drawingml/preset-geometry';
import { buildStroke } from '@/core/drawingml/shape-render';
import { forEachElementInFlow } from '@/core/ir/walk-flow';

/**
 * What of a document's shapes is not drawn as the file has it: an outline that
 * goes by a name §20.1.10.55 does not have is drawn as the box it fills, and the
 * shadow words cast where the shape has neither a fill nor a line is left out, as
 * are the effects Ream does not draw.
 *
 * @param flow The parsed document.
 * @returns One loss for each such name and each such effect, and one for the shadows.
 */
export function shapeLosses(flow: FlowDoc): ReadonlyArray<Loss> {
  const names = new Set<string>();
  const effects = new Set<UndrawnEffect>();
  let castByWords = 0;
  forEachElementInFlow(flow, (element) => {
    if (element.kind !== 'shape') return;
    const { preset } = element.shape.geometry;
    if (preset !== undefined) names.add(preset);
    for (const effect of element.shape.undrawnEffects ?? []) effects.add(effect);
    if (wordsCastShadow(element.shape)) castByWords++;
  });
  const unknown = [...names].filter((name) => !isKnownPreset(name));
  return [
    ...unknown.map((name) => ({
      severity: 'degraded' as const,
      feature: FEATURES.shapes,
      detail: `a shape named "${name}" is not one we know: it is drawn as its box`,
    })),
    ...[...effects].map((effect) => ({
      severity: 'dropped' as const,
      feature: FEATURES.shapes,
      detail: `the ${effect} of a shape`,
    })),
    ...(castByWords > 0
      ? [
          {
            severity: 'dropped' as const,
            feature: FEATURES.shapes,
            detail: 'the shadow the words of a shape cast that has no fill and no line',
          },
        ]
      : []),
  ];
}

// §20.1.8.45 — with nothing else of the shape to be seen, its words cast the shadow.
function wordsCastShadow({ shadow, fill, line, text, children }: ShapeBlock): boolean {
  if (!shadow || shadow.alpha <= 0 || children !== undefined) return false;
  if (fill.kind !== 'none' || (line && buildStroke(line))) return false;
  return text?.content.some(hasWords) === true;
}

const hasWords = (element: BodyElement): boolean =>
  element.kind === 'paragraph' &&
  element.paragraph.runs.some((run) => 'text' in run && String(run.text).trim() !== '');
