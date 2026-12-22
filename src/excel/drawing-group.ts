/**
 * §20.5.2.17 `xdr:grpSp` — the objects a group on a sheet holds.
 *
 * A group gives its members a coordinate space of its own: `a:xfrm/a:chOff` and
 * `a:chExt` name that space, and each member's own `a:xfrm` is a rectangle
 * inside it. Mapping the rectangle onto the group's box places the member; a
 * group inside a group goes through the same map.
 */

import type { PoNode } from '@/core/po-helpers';
import { poChildren, poIntAttr, poIs, poIsLocal } from '@/core/po-helpers';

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
  readonly box: SheetBox;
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
 * @returns The objects; a member that states no box of its own is left out.
 */
export function groupMembers(anchor: PoNode, box: SheetBox, order: number): Array<GroupMember> {
  const found: Array<{ node: PoNode; box: SheetBox }> = [];
  for (const group of poChildren(anchor)) {
    if (poIs(group, 'xdr:grpSp')) collect(group, box, found);
  }
  return found.map((m, i) => ({ ...m, order: order + (i + 1) / (found.length + 1) }));
}

function collect(group: PoNode, box: SheetBox, out: Array<{ node: PoNode; box: SheetBox }>): void {
  const space = transformOf(group);
  const origin = point(space, 'a:chOff', 'x', 'y') ?? { x: 0, y: 0 };
  const size = point(space, 'a:chExt', 'cx', 'cy');
  if (!size || !(size.x > 0) || !(size.y > 0)) return;
  const sx = box.widthPt / size.x;
  const sy = box.heightPt / size.y;
  for (const node of poChildren(group)) {
    const xfrm = transformOf(node);
    const off = point(xfrm, 'a:off', 'x', 'y');
    const ext = point(xfrm, 'a:ext', 'cx', 'cy');
    if (!off || !ext) continue;
    const at = {
      xPt: box.xPt + (off.x - origin.x) * sx,
      yPt: box.yPt + (off.y - origin.y) * sy,
      widthPt: ext.x * sx,
      heightPt: ext.y * sy,
    };
    if (!(at.widthPt > 0) || !(at.heightPt > 0)) continue;
    if (poIs(node, 'xdr:grpSp')) collect(node, at, out);
    else out.push({ node, box: at });
  }
}

/**
 * §20.1.7.6 `a:xfrm` — a shape, a picture and a group state it among their
 * properties, a graphic frame on its own.
 */
function transformOf(node: PoNode): PoNode | undefined {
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
