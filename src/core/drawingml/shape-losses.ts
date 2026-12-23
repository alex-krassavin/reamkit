import type { FlowDoc } from '@/core/ir/flow';
import type { Loss } from '@/core/ir';
import { FEATURES } from '@/core/ir';
import { isKnownPreset } from '@/core/drawingml/preset-geometry';
import { forEachElementInFlow } from '@/core/ir/walk-flow';

/**
 * The losses of a document's shapes whose outline goes by a name §20.1.10.55
 * does not have. Each is drawn as the box it fills.
 *
 * @param flow The parsed document.
 * @returns One loss for each such name.
 */
export function unknownShapeLosses(flow: FlowDoc): ReadonlyArray<Loss> {
  const seen = new Set<string>();
  forEachElementInFlow(flow, (element) => {
    if (element.kind !== 'shape') return;
    const { preset } = element.shape.geometry;
    if (preset !== undefined) seen.add(preset);
  });
  const unknown = [...seen].filter((name) => !isKnownPreset(name));
  return unknown.map((name) => ({
    severity: 'degraded',
    feature: FEATURES.shapes,
    detail: `a shape named "${name}" is not one we know: it is drawn as its box`,
  }));
}
