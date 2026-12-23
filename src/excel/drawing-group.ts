/**
 * §20.5.2.17 `xdr:grpSp` — the objects a group on a sheet holds, and `cdr:grpSp`,
 * those of a group over a chart.
 *
 * A group gives its members a coordinate space of its own: `a:xfrm/a:chOff` and
 * `a:chExt` name that space, and each member's own `a:xfrm` is a rectangle
 * inside it. Mapping the rectangle onto the group's box places the member; a
 * group inside a group goes through the same map. A group that is turned or
 * mirrored takes its members with it, as one piece.
 */

import type { PoNode } from '@/core/po-helpers';
import type { ShapeTransform } from '@/core/document-model';

import { carriedByGroup, isTurned, scaleOf, turnWithin } from '@/core/drawingml/group-turn';
import { quarterTurns } from '@/core/drawingml/shape-render';
import { isHiddenObject } from '@/core/drawingml/hidden-object';
import { emuToPt } from '@/core/ir';
import { poChildren, poIntAttr, poIs, poIsLocal } from '@/core/po-helpers';
import { parseXfrm } from '@/word/drawing-parser';

/** The box an object fills on the sheet, in points from the grid's top-left. */
export interface SheetBox {
  readonly xPt: number;
  readonly yPt: number;
  readonly widthPt: number;
  readonly heightPt: number;
}

/** One object of a group: its node, its box, and when it is painted. */
export interface GroupMember {
  readonly node: PoNode;
  /** Its frame before its own turn, where the groups round it have taken it. */
  readonly box: SheetBox;
  /** How the groups round it are turned and mirrored, as one. */
  readonly groupTurn: ShapeTransform;
  /** Its anchor's place among the drawing's anchors, and a part of one for its own. */
  readonly order: number;
}

/**
 * Every object the groups of an anchor hold, however deep, in the order they
 * are written — which is the order they are painted in, one over another.
 *
 * @param anchor The anchor's node.
 * @param box    The box the anchor gives its group.
 * @param order  The anchor's place among the drawing's anchors.
 * @returns The objects; a hidden one, one of a hidden group, and a member that
 *          states no box of its own are left out.
 */
export function groupMembers(anchor: PoNode, box: SheetBox, order: number): Array<GroupMember> {
  const found: Array<Found> = [];
  for (const group of poChildren(anchor)) {
    if (!poIsLocal(group, 'grpSp') || isHiddenObject(group)) continue;
    const xfrm = transformOf(group);
    const turn = xfrm ? parseXfrm(xfrm) : {};
    collect(group, unanchored(box, turn), turn, found);
  }
  return found.map((m, i) => ({ ...m, order: order + (i + 1) / (found.length + 1) }));
}

type Found = Omit<GroupMember, 'order'>;

/**
 * The frame of an object by the box its anchor gives: for one turned nearer to
 * a quarter than to none that box with its sides swapped about its centre (our
 * probe xr1 measured it in Excel for a shape).
 *
 * @param box  The anchor's box.
 * @param turn How the object is turned.
 * @returns The frame, before it is turned.
 */
export function unanchored<TBox extends SheetBox>(box: TBox, turn: ShapeTransform): TBox {
  if (quarterTurns(turn.rotation60k ?? 0) % 2 === 0) return box;
  return {
    ...box,
    xPt: box.xPt + (box.widthPt - box.heightPt) / 2,
    yPt: box.yPt + (box.heightPt - box.widthPt) / 2,
    widthPt: box.heightPt,
    heightPt: box.widthPt,
  };
}

/** What a group holds, `box` being its frame before the turn it has. */
function collect(group: PoNode, box: SheetBox, turn: ShapeTransform, out: Array<Found>): void {
  const space = transformOf(group);
  const origin = point(space, 'a:chOff', 'x', 'y') ?? { x: 0, y: 0 };
  const size = point(space, 'a:chExt', 'cx', 'cy');
  if (!size || !hasExtent(size.x, size.y)) return;
  // A group of lines all one way has no breadth, and neither has its space.
  const sx = size.x > 0 ? box.widthPt / size.x : emuToPt(1);
  const sy = size.y > 0 ? box.heightPt / size.y : emuToPt(1);
  const centre = { x: box.xPt + box.widthPt / 2, y: box.yPt + box.heightPt / 2 };
  for (const node of poChildren(group)) {
    if (isHiddenObject(node) || poIsLocal(node, 'grpSpPr')) continue;
    const xfrm = transformOf(node);
    const off = point(xfrm, 'a:off', 'x', 'y');
    const ext = point(xfrm, 'a:ext', 'cx', 'cy');
    if (!off || !ext) continue;
    const own = xfrm ? parseXfrm(xfrm) : {};
    const { across, down } = scaleOf(own, sx, sy);
    const widthPt = ext.x * across;
    const heightPt = ext.y * down;
    if (!hasExtent(widthPt, heightPt)) continue;
    const x = box.xPt + (off.x + ext.x / 2 - origin.x) * sx;
    const y = box.yPt + (off.y + ext.y / 2 - origin.y) * sy;
    const to = isTurned(turn) ? carriedByGroup(turn, centre, { x, y }) : { x, y };
    const at = { xPt: to.x - widthPt / 2, yPt: to.y - heightPt / 2, widthPt, heightPt };
    if (poIsLocal(node, 'grpSp')) collect(node, at, turnWithin(turn, own), out);
    else out.push({ node, box: at, groupTurn: turn });
  }
}

/** Whether a box is one: a line that lies or stands has no breadth, but it has a length. */
function hasExtent(width: number, height: number): boolean {
  return width >= 0 && height >= 0 && width + height > 0;
}

/**
 * §20.1.7.6 `a:xfrm` — a shape, a picture and a group state it among their
 * properties, a graphic frame on its own.
 *
 * @param node The object.
 * @returns Its transform, where it states one.
 */
export function transformOf(node: PoNode | undefined): PoNode | undefined {
  const own = poChildren(node).find((c) => poIsLocal(c, 'xfrm'));
  if (own) return own;
  const pr = poChildren(node).find((c) => poIsLocal(c, 'spPr') || poIsLocal(c, 'grpSpPr'));
  return poChildren(pr).find((c) => poIs(c, 'a:xfrm'));
}

function point(
  xfrm: PoNode | undefined,
  tag: string,
  ax: string,
  ay: string,
): { readonly x: number; readonly y: number } | undefined {
  const node = poChildren(xfrm).find((c) => poIs(c, tag));
  return node ? { x: poIntAttr(node, ax) ?? 0, y: poIntAttr(node, ay) ?? 0 } : undefined;
}
