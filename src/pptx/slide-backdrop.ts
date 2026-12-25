// The ground of a slide, for the readers of both formats.

import type { BodyElement, ShapeFill } from '@/core/document-model/types';
import type { Pt } from '@/core/ir/units';
import { pt } from '@/core/ir';

/**
 * A full-slide backdrop element for a background fill: a rectangle covering the
 * page, anchored behind the content (PX5b).
 *
 * @param fill     The resolved background fill.
 * @param widthPt  The page width in points.
 * @param heightPt The page height in points.
 */
export function backdropElement(fill: ShapeFill, widthPt: Pt, heightPt: Pt): BodyElement {
  return {
    kind: 'shape',
    shape: {
      float: {
        wrap: 'none',
        behind: true,
        posH: { relativeFrom: 'page', offsetPt: pt(0) },
        posV: { relativeFrom: 'page', offsetPt: pt(0) },
      },
      width: widthPt,
      height: heightPt,
      geometry: { kind: 'preset', preset: 'rect', adjust: new Map() },
      fill,
      paragraphProperties: {},
      isSlideGround: true,
    },
  };
}
