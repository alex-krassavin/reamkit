/**
 * §20.1.7.5 `a:xfrm` of a group — a group is turned and mirrored as one piece
 * about its own centre, and everything in it goes with it: a member stands
 * elsewhere, and is turned and mirrored itself on top of what it states.
 */

import type { ShapeBlock, ShapeGroupChild, ShapeTransform } from '@/core/document-model';

import { quarterTurns } from '@/core/drawingml/shape-render';
import { pt } from '@/core/ir';

/** A whole turn in the 60 000ths of a degree of `a:xfrm@rot`. */
export const FULL_TURN_60K = 21_600_000;

/**
 * A member's turn and flips as it is drawn, its own under its group's. Each
 * mirrors first and turns then, so a group that is mirrored one way turns its
 * members' own turns round.
 *
 * @param group The group's.
 * @param own   The member's.
 * @returns The two as one; empty where they come to nothing.
 */
export function turnWithin(group: ShapeTransform, own: ShapeTransform): ShapeTransform {
  const mirrored = (group.flipH ?? false) !== (group.flipV ?? false);
  const turn = (group.rotation60k ?? 0) + (mirrored ? -1 : 1) * (own.rotation60k ?? 0);
  const rotation60k = ((turn % FULL_TURN_60K) + FULL_TURN_60K) % FULL_TURN_60K;
  const flipH = (group.flipH ?? false) !== (own.flipH ?? false);
  const flipV = (group.flipV ?? false) !== (own.flipV ?? false);
  return {
    ...(rotation60k !== 0 ? { rotation60k } : {}),
    ...(flipH ? { flipH } : {}),
    ...(flipV ? { flipV } : {}),
  };
}

/**
 * Where a group's turn and flips take a point of it.
 *
 * @param group  The group's turn and flips.
 * @param centre The group's centre.
 * @param at     The point, as the group lies unturned, in the same frame.
 * @returns The point as drawn.
 */
export function carriedByGroup(
  group: ShapeTransform,
  centre: { readonly x: number; readonly y: number },
  at: { readonly x: number; readonly y: number },
): { readonly x: number; readonly y: number } {
  const dx = (at.x - centre.x) * (group.flipH ? -1 : 1);
  const dy = (at.y - centre.y) * (group.flipV ? -1 : 1);
  const rad = ((group.rotation60k ?? 0) / FULL_TURN_60K) * 2 * Math.PI;
  const [cos, sin] = [Math.cos(rad), Math.sin(rad)];
  return { x: centre.x + dx * cos - dy * sin, y: centre.y + dx * sin + dy * cos };
}

/**
 * A group's members as the group's own turn and flips leave them: each carried
 * about its centre, and turned and mirrored itself on top of what it states.
 *
 * @param group The group, its members placed as it lies unturned.
 * @returns The members where they are drawn.
 */
export function turnedMembers(group: ShapeBlock): ReadonlyArray<ShapeGroupChild> {
  const { children = [], transform, width, height } = group;
  if (!transform || !isTurned(transform)) return children;
  const centre = { x: width / 2, y: height / 2 };
  return children.map(({ shape, xPt, yPt }) => {
    const [halfW, halfH] = [shape.width / 2, shape.height / 2];
    const at = carriedByGroup(transform, centre, { x: xPt + halfW, y: yPt + halfH });
    const { transform: own = {}, ...rest } = shape;
    const both = turnWithin(transform, own);
    return {
      shape: { ...rest, ...(isTurned(both) ? { transform: both } : {}) },
      xPt: pt(at.x - halfW),
      yPt: pt(at.y - halfH),
    };
  });
}

/** Whether a transform turns or mirrors anything. */
export function isTurned(transform: ShapeTransform): boolean {
  return (
    (transform.rotation60k ?? 0) % FULL_TURN_60K !== 0 ||
    transform.flipH === true ||
    transform.flipV === true
  );
}

/**
 * How a group's scale takes the sides of a member's frame: one turned nearer to
 * a quarter than to none lies on its side in the group, so what the group does
 * across it does to the frame's height. Excel for Mac sets an arrow turned a
 * quarter, in a group pressed to half its height, half as long and as broad as
 * it was (our probe grp3, case 12), and LibreOffice does the same.
 *
 * @param own The member's turn in the group.
 * @param sx  The group's scale across.
 * @param sy  Its scale down.
 * @returns What to multiply the frame's width and height by.
 */
export function scaleOf(
  own: ShapeTransform,
  sx: number,
  sy: number,
): { readonly across: number; readonly down: number } {
  const onSide = quarterTurns(own.rotation60k ?? 0) % 2 === 1;
  return onSide ? { across: sy, down: sx } : { across: sx, down: sy };
}
