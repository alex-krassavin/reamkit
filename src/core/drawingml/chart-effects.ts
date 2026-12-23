// The effects of a chart's parts (§20.1.8.25 `a:effectLst`): the shadows a page
// shows, and whether a chart asks for anything beyond them.

import type { ChartSeries, ShapeShadow } from '@/core/document-model';
import type { ColorResolver } from '@/core/drawingml/colors';
import type { PoNode } from '@/core/po-helpers';
import { poChildren, poIntAttr, poIs, poTag } from '@/core/po-helpers';
import { shapeEffects, statesEffects } from '@/core/drawingml/shape-effects';

const childOf = (node: PoNode | undefined, tag: string): PoNode | undefined =>
  node ? poChildren(node).find((c) => poIs(c, tag)) : undefined;

/** `{ shadow }`, or nothing where there is none. */
export const withShadow = (shadow: ShapeShadow | undefined): { readonly shadow?: ShapeShadow } =>
  shadow ? { shadow } : {};

/**
 * The shadow the `c:spPr` of a chart's part states.
 *
 * @param spPr         The part's shape properties, if it has them.
 * @param resolveColor Maps a DrawingML colour reference to a 6-hex string.
 * @returns The shadow, `undefined` where the part casts none.
 */
export const chartShadowOf = (
  spPr: PoNode | undefined,
  resolveColor: ColorResolver,
): ShapeShadow | undefined =>
  spPr && statesEffects(spPr) ? shapeEffects(spPr, undefined, resolveColor).shadow : undefined;

/**
 * The shadow a series casts, and those of its points that state effects of their
 * own, a point that casts none among them.
 *
 * @param ser          The `c:ser`.
 * @param resolveColor Maps a DrawingML colour reference to a 6-hex string.
 * @returns What it states.
 */
export function seriesShadows(
  ser: PoNode,
  resolveColor: ColorResolver,
): Pick<ChartSeries, 'shadow' | 'pointShadows'> {
  const pointShadows = poChildren(ser).flatMap((dPt) => {
    if (!poIs(dPt, 'c:dPt')) return [];
    const spPr = childOf(dPt, 'c:spPr');
    const at = childOf(dPt, 'c:idx');
    if (!spPr || !statesEffects(spPr)) return [];
    const shadow = chartShadowOf(spPr, resolveColor);
    return [{ idx: at ? (poIntAttr(at, 'val') ?? 0) : 0, ...withShadow(shadow) }];
  });
  const own = chartShadowOf(childOf(ser, 'c:spPr'), resolveColor);
  return { ...withShadow(own), ...(pointShadows.length > 0 ? { pointShadows } : {}) };
}

/**
 * The parts whose shadow is drawn: a chart's frame, its plot, its titles, its
 * legend, its series, their points and markers.
 */
const CASTING: ReadonlySet<string> = new Set([
  'c:chartSpace',
  'c:plotArea',
  'c:title',
  'c:legend',
  'c:ser',
  'c:dPt',
  'c:marker',
]);

/**
 * Whether a chart asks for an effect that is not drawn: anything but a shadow,
 * and the shadow of a part that casts none here — its words, its axes and grid
 * lines, its labels, the parts of a 3-D chart.
 *
 * @param chartSpace The part's root.
 * @param flat       Whether the chart is one without a depth.
 */
export function losesEffects(chartSpace: PoNode, flat: boolean): boolean {
  const colors: ColorResolver = () => '000000';
  const look = (node: PoNode, casts: boolean): boolean =>
    poChildren(node).some((child) => {
      const tag = poTag(child) ?? '';
      if (tag === 'c:spPr') {
        const { shadow, undrawnEffects = [] } = shapeEffects(child, undefined, colors);
        // A contour is the rule round a 3-D part, which its line states as well.
        const others = undrawnEffects.filter((e) => e !== 'bevel' || isBevelled(child));
        return others.length > 0 || (shadow !== undefined && !casts);
      }
      if (tag === 'a:effectLst') return poChildren(child).length > 0;
      const inSeries = tag === 'c:ser' || tag === 'c:dPt' || tag === 'c:marker';
      return look(child, CASTING.has(tag) && (flat || !inSeries));
    });
  return look(chartSpace, true);
}

/** §20.1.5.12 `a:sp3d` with an edge that is rounded off, 76200 EMU each way where it does not say. */
const isBevelled = (spPr: PoNode): boolean =>
  poChildren(childOf(spPr, 'a:sp3d')).some(
    (c) =>
      (poIs(c, 'a:bevelT') || poIs(c, 'a:bevelB')) &&
      poIntAttr(c, 'w') !== 0 &&
      poIntAttr(c, 'h') !== 0,
  );
