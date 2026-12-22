// ECMA-376 Part 1 §21.2.2.104 — where an author put a chart's title, legend or
// data label: `c:layout/c:manualLayout`, read, written and carried out.

import type { ChartPlacement, ChartTitlePlacement } from '@/core/document-model';
import type { PoNode } from '@/core/po-helpers';
import { poAttr, poChildren, poFindDescendant, poIs, poVal } from '@/core/po-helpers';

/** 60000ths of a degree, clockwise, in a degree counter-clockwise. */
const ROT_PER_DEG = -60_000;

/**
 * The place an element's own `c:layout` states.
 *
 * @param owner The `c:title`, `c:legend` or `c:dLbl` node, where there is one.
 * @returns The place, or `undefined` where the chart sets the element itself.
 */
export function placementOf(owner: PoNode | undefined): ChartPlacement | undefined {
  const child = (node: PoNode | undefined, tag: string): PoNode | undefined =>
    node && poChildren(node).find((c) => poIs(c, tag));
  const manual = child(child(owner, 'c:layout'), 'c:manualLayout');
  if (!manual) return undefined;
  const num = (tag: string): number | undefined => {
    const v = Number(poVal(child(manual, tag)) ?? NaN);
    return Number.isFinite(v) ? v : undefined;
  };
  const isEdge = (tag: string): boolean => poVal(child(manual, tag)) === 'edge';
  const [x, y] = [num('c:x'), num('c:y')];
  // A size may be stated as where the element ends (`c:wMode` `edge`).
  const sizeOf = (tag: string, from: number | undefined): number | undefined => {
    const v = num(tag);
    const size = v !== undefined && isEdge(`${tag}Mode`) ? v - (from ?? 0) : v;
    return size !== undefined && size > 0 ? size : undefined;
  };
  const [w, h] = [sizeOf('c:w', x), sizeOf('c:h', y)];
  if ([x, y, w, h].every((v) => v === undefined)) return undefined;
  return {
    ...(x !== undefined ? { x } : {}),
    ...(y !== undefined ? { y } : {}),
    ...(w !== undefined ? { w } : {}),
    ...(h !== undefined ? { h } : {}),
    ...(isEdge('c:xMode') && isEdge('c:yMode') ? { edge: true } : {}),
  };
}

/** Which way an axis' title reads where nothing says: upwards beside an upright axis. */
export const titleTurn = (upright: boolean): number => (upright ? 90 : 0);

/**
 * An axis title's place, and how its `a:bodyPr@rot` turns it where that is not
 * what the chart would do.
 *
 * @param title   The axis' `c:title` node, where there is one.
 * @param upright Whether its axis stands upright.
 * @returns What it states, or `undefined` where that is nothing.
 */
export function titlePlacementOf(
  title: PoNode | undefined,
  upright: boolean,
): ChartTitlePlacement | undefined {
  const place = placementOf(title);
  const body = title && poFindDescendant(title, 'a:bodyPr');
  const rot = Number((body && poAttr(body, 'rot')) ?? NaN);
  const turned = Number.isFinite(rot) ? rot / ROT_PER_DEG + 0 : titleTurn(upright);
  if (turned === titleTurn(upright)) return place;
  return { ...place, rotationDeg: turned };
}

/** A placement as the `c:layout` that states it; nothing, where it states no place. */
export function placementXml(place: ChartPlacement | undefined): string {
  if (!place) return '';
  const { x, y, w, h, edge } = place;
  const val = (tag: string, v: number | undefined): string =>
    v === undefined || !Number.isFinite(v) ? '' : `<c:${tag} val="${v}"/>`;
  const values = val('x', x) + val('y', y) + val('w', w) + val('h', h);
  if (values === '') return '';
  const modes = edge ? '<c:xMode val="edge"/><c:yMode val="edge"/>' : '';
  return `<c:layout><c:manualLayout>${modes}${values}</c:manualLayout></c:layout>`;
}

/** A rectangle of the chart, its top edge highest: the scene counts upwards. */
export interface PlacedBox {
  readonly left: number;
  readonly top: number;
  readonly width: number;
  readonly height: number;
}

/**
 * How far an element goes from the place the chart gave it to its author's, kept
 * inside the chart where it fits there.
 *
 * @param place The author's place for it.
 * @param box   Where the chart set it.
 * @param wPt   The chart's width.
 * @param hPt   Its height.
 * @returns The way right and up, in points.
 */
export function moveOf(
  { x, y, edge }: ChartPlacement,
  { left, top, width, height }: PlacedBox,
  wPt: number,
  hPt: number,
): { readonly dx: number; readonly dy: number } {
  const across = x === undefined ? left : edge ? x * wPt : left + x * wPt;
  const down = y === undefined ? hPt - top : edge ? y * hPt : hPt - top + y * hPt;
  const within = (at: number, size: number, room: number): number =>
    Math.max(0, Math.min(at, room - size));
  return {
    dx: (x === undefined ? left : within(across, width, wPt)) - left,
    dy: hPt - (y === undefined ? hPt - top : within(down, height, hPt)) - top,
  };
}
