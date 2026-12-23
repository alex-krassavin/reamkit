// How large a metafile's text comes out in the box its picture is drawn in, for
// whoever sets it: a page and an SVG inside a web page.

import type { PictureText } from '@/core/metafile/picture';

/** A text of a metafile at the scale its picture is drawn at. */
export interface ScaledText {
  /** The em's height. */
  readonly sizePt: number;
  /** What a logical unit along the line comes to. */
  readonly along: number;
  /** How much wider its letters are drawn than they are tall. */
  readonly widthScale: number;
  /** How far under the point its record names the baseline lies. */
  readonly dropPt: number;
}

/**
 * A picture drawn wider or narrower than it is tall takes its letters with it:
 * ole-anchor.docx squeezes a formula to a third of its width.
 *
 * @param prim The text, in the metafile's own units.
 * @param sx   What such a unit comes to across.
 * @param sy   What it comes to down.
 * @returns Its size, and where its baseline is.
 */
export function scaledText(prim: PictureText, sx: number, sy: number): ScaledText {
  const turn = ((prim.escapement ?? 0) / 10) * (Math.PI / 180);
  const along = Math.hypot(Math.cos(turn) * sx, Math.sin(turn) * sy);
  const sizePt = Math.max(1, prim.sizeLu * Math.hypot(Math.sin(turn) * sx, Math.cos(turn) * sy));
  return {
    sizePt,
    along,
    widthScale: (along * prim.sizeLu) / sizePt,
    // MS-WMF §2.1.2.4 — the point is the text's TOP unless TA_BASELINE says otherwise,
    // and a baseline sits about four fifths of the em below the top.
    dropPt: prim.alignBaseline ? 0 : sizePt * 0.8,
  };
}
