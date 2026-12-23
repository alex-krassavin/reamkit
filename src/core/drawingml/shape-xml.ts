// DrawingML spelled from the model, for the writers: what a picture and a shape
// say in the same words in a Word file and in a workbook.

import type { ImageCrop, ShapeTransform } from '@/core/document-model';

/**
 * §20.1.8.55 `a:srcRect` — each edge cut away, in thousandths of a percent; below
 * nought where the frame reaches past the picture.
 *
 * @param crop The part of the picture its frame shows.
 * @returns The element; nothing for a whole picture.
 */
export function srcRectXml(crop: ImageCrop | undefined): string {
  if (!crop) return '';
  const edge = (name: string, share: number): string => {
    const v = Math.round(share * 100000);
    return v === 0 ? '' : ` ${name}="${String(v)}"`;
  };
  const attrs =
    edge('l', crop.left) + edge('t', crop.top) + edge('r', crop.right) + edge('b', crop.bottom);
  return attrs === '' ? '' : `<a:srcRect${attrs}/>`;
}

/**
 * The attributes of an `a:xfrm` that say how a shape or a group is turned and mirrored.
 *
 * @param t How it is.
 * @returns The attributes, each after a space.
 */
export function turnAttrs(t: ShapeTransform | undefined): string {
  const rot = t?.rotation60k !== undefined ? ` rot="${t.rotation60k}"` : '';
  return `${rot}${t?.flipH ? ' flipH="1"' : ''}${t?.flipV ? ' flipV="1"' : ''}`;
}
