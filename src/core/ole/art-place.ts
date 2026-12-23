// [MS-ODRAW] — where the shapes of a binary drawing stand: how each is mirrored
// and turned, and the groups that carry them. One set of rules for the slides of
// a .ppt and the sheets of an .xls, which differ in how a drawing's outermost
// shapes are anchored and in nothing below that.

import type { ShapeTransform } from '@/core/document-model';

import { carriedByGroup, isTurned, turnWithin } from '@/core/drawingml/group-turn';
import { isQuarterTurned, turnAfterFlips } from '@/core/ole/office-art';

/** A rectangle on the page, in points from its top left corner. */
export interface ArtRect {
  readonly x: number;
  readonly y: number;
  readonly w: number;
  readonly h: number;
}

/**
 * A group on the page: its box as it lies unturned about its centre, how it and
 * the groups round it are turned, and the space its members' places count in.
 */
export interface ArtGroup {
  readonly rect: ArtRect;
  readonly transform: ShapeTransform;
  readonly x: number;
  readonly y: number;
  readonly w: number;
  readonly h: number;
}

// §2.2.40 OfficeArtFSP — the shape is mirrored left to right, top to bottom.
const FSP_FLAG_FLIP_H = 0x0040;
const FSP_FLAG_FLIP_V = 0x0080;

/**
 * How a shape is mirrored and turned, as DrawingML counts it.
 *
 * @param rotation The FOPT `rotation` (§2.3.18.5), 16.16 fixed-point degrees.
 * @param fspFlags The flags of the shape's FSP record (§2.2.40).
 * @returns The transform, empty for a shape that lies as it is.
 */
export function artTransform(rotation: number | undefined, fspFlags: number): ShapeTransform {
  const flipH = (fspFlags & FSP_FLAG_FLIP_H) !== 0;
  const flipV = (fspFlags & FSP_FLAG_FLIP_V) !== 0;
  const degrees = turnAfterFlips(((rotation ?? 0) | 0) / 65536, flipH, flipV);
  return {
    ...(degrees !== 0 ? { rotation60k: degrees * 60000 } : {}),
    ...(flipH ? { flipH } : {}),
    ...(flipV ? { flipV } : {}),
  };
}

/**
 * [MS-ODRAW] §2.3.18.5 — a shape turned nearer to a quarter than to none is
 * anchored by its box as it lies on its side: that box's own is the anchor with
 * its width and height swapped about the centre, and the other way round.
 *
 * @param rect      The anchor, or the box.
 * @param transform How the shape is turned.
 * @returns The one of the two that was not given.
 */
export function turnedBox(rect: ArtRect, transform: ShapeTransform): ArtRect {
  if (!isQuarterTurned(Math.round(((transform.rotation60k ?? 0) / 60000) * 65536))) return rect;
  return {
    x: rect.x + (rect.w - rect.h) / 2,
    y: rect.y + (rect.h - rect.w) / 2,
    w: rect.h,
    h: rect.w,
  };
}

/**
 * A member of a group that is turned or mirrored: it goes round the group's
 * centre and is turned with it. The satellites of 23884's slide 8 are groups
 * turned a few degrees each, and lay level.
 *
 * @param anchor The member's anchor in the group as it lies unturned.
 * @param own    How the member itself is turned.
 * @param group  The group.
 * @returns Its anchor and its turn on the page, or nothing where the group is
 *          neither turned nor mirrored.
 */
export function inTurnedGroup(
  anchor: ArtRect,
  own: ShapeTransform,
  group: ArtGroup,
): { readonly rect: ArtRect; readonly transform: ShapeTransform } | undefined {
  if (!isTurned(group.transform)) return undefined;
  const box = turnedBox(anchor, own);
  const { rect } = group;
  const centre = carriedByGroup(
    group.transform,
    { x: rect.x + rect.w / 2, y: rect.y + rect.h / 2 },
    { x: box.x + box.w / 2, y: box.y + box.h / 2 },
  );
  const transform = turnWithin(group.transform, own);
  const moved = { x: centre.x - box.w / 2, y: centre.y - box.h / 2, w: box.w, h: box.h };
  return { rect: turnedBox(moved, transform), transform };
}

/**
 * §2.2.39 OfficeArtChildAnchor — four LONGs in the group's space.
 *
 * @param d The record's data.
 * @param g The group.
 * @returns The rectangle they work out to on the page, or nothing for one that
 *          is no rectangle. A RULE has no area: a vertical one is zero wide and a
 *          horizontal one zero tall, and both are perfectly good shapes.
 *          Demanding area of every child rectangle threw out all hundred-odd rules
 *          the master of 37625.ppt draws its pale blue grid with.
 */
export function childRect(d: Uint8Array, g: ArtGroup): ArtRect | undefined {
  if (d.length < 16) return undefined;
  const v = new DataView(d.buffer, d.byteOffset, d.length);
  // A group of upright lines, one above the other, has no width of its own.
  const across = g.w > 0 ? g.rect.w / g.w : 0;
  const down = g.h > 0 ? g.rect.h / g.h : 0;
  const x = g.rect.x + (v.getInt32(0, true) - g.x) * across;
  const y = g.rect.y + (v.getInt32(4, true) - g.y) * down;
  const w = g.rect.x + (v.getInt32(8, true) - g.x) * across - x;
  const h = g.rect.y + (v.getInt32(12, true) - g.y) * down - y;
  return (w > 0 || h > 0) && w >= 0 && h >= 0 ? { x, y, w, h } : undefined;
}

/**
 * The group a group shape makes.
 *
 * @param space  Its §2.2.38 OfficeArtFSPGR: the corners of its members' space.
 * @param anchor Its own anchor on the page, or within the group round it.
 * @param own    How it is mirrored and turned itself.
 * @param parent The group round it.
 * @returns The group, or nothing where its space is inside out.
 */
export function artGroup(
  space: Uint8Array,
  anchor: ArtRect,
  own: ShapeTransform,
  parent?: ArtGroup,
): ArtGroup | undefined {
  if (space.length < 16) return undefined;
  const v = new DataView(space.buffer, space.byteOffset, space.length);
  const x = v.getInt32(0, true);
  const y = v.getInt32(4, true);
  const w = v.getInt32(8, true) - x;
  const h = v.getInt32(12, true) - y;
  if (w < 0 || h < 0) return undefined;
  const placed = parent ? inTurnedGroup(anchor, own, parent) : undefined;
  const transform = placed?.transform ?? own;
  return { rect: turnedBox(placed?.rect ?? anchor, transform), transform, x, y, w, h };
}
