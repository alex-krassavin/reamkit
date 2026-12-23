// What stands behind a picture on a slide, for .pptx and .ppt alike.

import type { BehindPicture, ShapeBlock } from '@/core/document-model';
import type { Pt } from '@/core/ir';

import { DEFAULT_LINE_WIDTH_PT } from '@/core/drawingml/shape-render';
import { pt } from '@/core/ir';

/**
 * A shape as what stands behind a picture. Its line stands wholly outside the
 * picture, as LibreOffice draws it: the white one of 60810.pptx's portraits,
 * 15 pt wide, leaves all of them to be seen.
 *
 * @param shape   The shape, of the size of the picture's frame.
 * @param picture The picture and how it lies in its frame.
 * @returns The shape with the line's middle half its width out of the frame.
 */
export function behindPicture(shape: ShapeBlock, picture: BehindPicture): ShapeBlock {
  const { float, line } = shape;
  const { posH, posV } = float ?? {};
  const widthPt = line && line.fill !== 'none' ? (line.width ?? DEFAULT_LINE_WIDTH_PT) : 0;
  if (widthPt === 0 || !float || !posH || !posV) return { ...shape, behindPicture: picture };
  const out = (at: number | undefined): Pt => pt((at ?? 0) - widthPt / 2);
  return {
    ...shape,
    float: {
      ...float,
      posH: { ...posH, offsetPt: out(posH.offsetPt) },
      posV: { ...posV, offsetPt: out(posV.offsetPt) },
    },
    width: pt(shape.width + widthPt),
    height: pt(shape.height + widthPt),
    behindPicture: { ...picture, outsetPt: pt(widthPt / 2) },
  };
}
