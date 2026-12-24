// The boxes of a diagram whose words are of one size (`op="equ"` on the size its layout states).

import type { ShapeBlock } from '@/core/document-model';

/** A box of a diagram, and the kind of those whose words have the size of its own. */
export interface SizedBox {
  readonly shape: ShapeBlock;
  readonly sizedWith?: string;
}

/**
 * The boxes of a diagram, each told of the others its words share a size with. What that size
 * is only who has the faces can say.
 *
 * @param boxes The diagram's boxes.
 * @returns Their shapes, in the same order.
 */
export function withSharedSizes(boxes: ReadonlyArray<SizedBox>): Array<ShapeBlock> {
  return boxes.map(({ shape, sizedWith }) => {
    if (sizedWith === undefined || shape.text === undefined) return shape;
    const others = boxes.filter((b) => b.sizedWith === sizedWith && b.shape !== shape);
    if (others.length === 0) return shape;
    return { ...shape, text: { ...shape.text, sizedWith: others.map((b) => b.shape) } };
  });
}
