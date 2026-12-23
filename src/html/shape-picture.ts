// The picture that fills a shape (§20.1.8.14 `a:blipFill`), as the SVG the page
// holds the shape in paints it: a slide's picture with an outline of its own is
// one of these too.

import type { ShapeBlock } from '@/core/document-model';
import type { ShadowPicture } from '@/core/vector';
import { prepareImage } from '@/core/images';
import { tileOf } from '@/html/chart-fills';

/** How a shape's picture lies in the frame of the shape's paths, whose y counts up. */
export interface ShapePicture {
  readonly paint: ShadowPicture;
  /** The page shows through it somewhere within the shape's outline. */
  readonly isClear: boolean;
}

/**
 * Where a shape's picture lies: stretched over its box or a part of it, or laid
 * side by side from where the first copy stands (§20.1.8.58 `a:tile`).
 *
 * @param shape The shape.
 * @param bytes Its picture.
 * @param uri   The picture as an address.
 */
export function shapePicture(shape: ShapeBlock, bytes: Uint8Array, uri: string): ShapePicture {
  const { fill, width, height } = shape;
  const { imageFillRect: part, imageCrop: crop, alpha = 1 } = fill;
  const look = { resourceName: uri, ...(crop ? { crop } : {}), ...(alpha < 1 ? { alpha } : {}) };
  const isClear = alpha < 1 || part !== undefined || hasClearPixels(bytes);
  const tile = fill.tiled ? tileOf(fill, bytes) : undefined;
  if (tile) {
    const from = fill.tileFromCentre ? { x: 0.5, y: 0.5 } : (fill.tileAnchor ?? { x: 0, y: 0 });
    const x = from.x * (width - tile.width) + (fill.tileOffsetPt?.x ?? 0);
    const y = from.y * (height - tile.height) + (fill.tileOffsetPt?.y ?? 0);
    const map = [tile.width, 0, 0, -tile.height, x, height - y] as const;
    const { tileFlip: flip } = fill;
    return { paint: { ...look, map, repeats: true, ...(flip ? { flip } : {}) }, isClear };
  }
  const { left, top, right, bottom } = part ?? { left: 0, top: 0, right: 0, bottom: 0 };
  const [w, h] = [width * (1 - left - right), height * (1 - top - bottom)];
  return { paint: { ...look, map: [w, 0, 0, -h, width * left, height * (1 - top)] }, isClear };
}

function hasClearPixels(bytes: Uint8Array): boolean {
  try {
    return prepareImage(bytes).smaskData !== undefined;
  } catch {
    // One that cannot be read here casts the shadow of its whole outline.
    return false;
  }
}
