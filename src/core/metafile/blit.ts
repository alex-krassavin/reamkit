// MS-WMF §2.1.1.31 — what a blit's ternary raster operation asks for, and the
// one idiom that needs two records to say it.
//
// A blit combines the source, the destination and the current brush through a
// boolean function named by its ROP code. Only a handful of the 256 appear in
// documents, and they divide into: paint the source (SRCCOPY), paint the brush
// (PATCOPY and the two constants), and the AND/OR pair a transparent picture is
// drawn with — a monochrome mask blitted with SRCAND to knock a hole in the
// ground, then the picture itself ORed into the hole with SRCPAINT.
//
// That pair is one bitmap with an alpha channel, and this is where the two
// records are put back together: both readers hand their blits to a blitter,
// which draws a mask where it stands and, when the picture it belongs to
// follows, puts the two back together in its place.
//
// A mask alone is drawn too, as the AND draws it: its dark darkens the ground
// and its white leaves the ground as it was. A monochrome logo blitted this way
// IS the picture: 53379.doc's crest is one SRCAND bitmap and nothing else, and
// GDI and LibreOffice both print it black.

import type { DibImage } from '@/core/metafile/dib';
import type { PictureImage } from '@/core/metafile/picture';
import { dibToPng, maskedDib } from '@/core/metafile/dib';

/** How a blit's ROP wants the source drawn. */
export type BlitMode =
  /** SRCCOPY and its neighbours: the source replaces what is under it. */
  | 'opaque'
  /** SRCAND: drawn with its white see-through, and the mask of a picture that may follow. */
  | 'mask'
  /** SRCPAINT: ORed in, so the source's BLACK leaves the ground showing. */
  | 'or'
  /**
   * SRCINVERT: XORed in. After a mask it is the icon idiom, the picture drawn
   * into the hole as an OR draws it; alone it is a rubber band, not a picture.
   */
  | 'xor'
  /** A ROP that ignores the source, or one whose result is not a picture. */
  | 'skip';

/** The destination rectangle a blit paints, in the metafile's own units. */
export interface BlitRect {
  readonly x: number;
  readonly y: number;
  readonly width: number;
  readonly height: number;
}

/**
 * What a ternary raster operation asks a reader to draw.
 *
 * @param rop The ROP code, as the record states it.
 */
export function blitMode(rop: number): BlitMode {
  switch (rop >>> 0) {
    case 0x00cc0020: // SRCCOPY
    case 0x00e20746: // DSPDxax — the source through the brush, drawn as itself
      return 'opaque';
    case 0x008800c6: // SRCAND
      return 'mask';
    case 0x00ee0086: // SRCPAINT
      return 'or';
    case 0x00660046: // SRCINVERT
      return 'xor';
    case 0x00f00021: // PATCOPY, and the constants: no source at all
    case 0x00000042:
    case 0x00ff0062:
      return 'skip';
    default:
      // The rest are rare enough that no corpus file draws one. A ROP that
      // reads the source is drawn as itself; one that does not is not a
      // picture at all. MS-WMF §2.1.1.31: the source bits of the code are the
      // ones that move when the source does.
      return ((rop >>> 2) & 0x00330000) !== (rop & 0x00330000) ? 'opaque' : 'skip';
  }
}

/**
 * Where a reader puts one of the blitter's pictures: it draws it, and hands
 * back how to put another in its place — or nothing when the picture is
 * clipped away.
 */
export type BlitSink = (prim: PictureImage) => ((next: PictureImage) => void) | undefined;

/**
 * A sink for a metafile's blits that puts the AND/OR pair back together.
 *
 * @param emit Where a finished picture goes — the reader's primitive list.
 */
export function makeBlitter(emit: BlitSink): {
  blit: (img: DibImage, dest: BlitRect, rop: number) => void;
} {
  let pending:
    | { img: DibImage; dest: BlitRect; replace: ((next: PictureImage) => void) | undefined }
    | undefined;
  const image = (img: DibImage, dest: BlitRect): PictureImage => ({
    kind: 'image',
    ...dest,
    png: dibToPng(img),
  });
  return {
    blit: (img, dest, rop) => {
      const mode = blitMode(rop);
      if (mode === 'skip') return;
      if (mode === 'mask') {
        // Drawn now, where the record stands: if no picture follows, this is
        // what the AND leaves on the page.
        pending = { img, dest, replace: emit(image(keyWhite(img), dest)) };
        return;
      }
      const mask = pending;
      pending = undefined;
      if (mode === 'xor') {
        // DrawIcon's two records: the mask knocks the hole, and the colour
        // bitmap XORed into it shows where the hole is and leaves the ground
        // where it is not, its black there being XOR's identity.
        // WordWithAttachments.docx draws its attachment icons so.
        if (mask && sameRect(mask.dest, dest)) {
          const pair = image(maskedDib(img, mask.img), dest);
          if (mask.replace) mask.replace(pair);
          else emit(pair);
        }
        return;
      }
      if (mode === 'or') {
        // Its own black is the transparent part either way — through the mask
        // when there is one, and by the OR's own arithmetic when there is not.
        // The pair is one picture, which takes the mask's place.
        if (mask && sameRect(mask.dest, dest)) {
          const pair = image(maskedDib(img, mask.img), dest);
          if (mask.replace) mask.replace(pair);
          else emit(pair);
          return;
        }
        emit(image(keyBlack(img), dest));
        return;
      }
      emit(image(img, dest));
    },
  };
}

function sameRect(a: BlitRect, b: BlitRect): boolean {
  return a.x === b.x && a.y === b.y && a.width === b.width && a.height === b.height;
}

// An AND blit leaves the destination as it was wherever the source is white,
// so white is the transparency of a mask drawn alone.
function keyWhite(img: DibImage): DibImage {
  const rgba = new Uint8Array(img.rgba);
  for (let i = 0; i < rgba.length; i += 4) {
    if (rgba[i] === 255 && rgba[i + 1] === 255 && rgba[i + 2] === 255) rgba[i + 3] = 0;
  }
  return { width: img.width, height: img.height, rgba };
}

// An OR blit leaves the destination showing wherever the source is black, so
// black IS the transparency when no mask says otherwise.
function keyBlack(img: DibImage): DibImage {
  const rgba = new Uint8Array(img.rgba);
  for (let i = 0; i < rgba.length; i += 4) {
    if (rgba[i] === 0 && rgba[i + 1] === 0 && rgba[i + 2] === 0) rgba[i + 3] = 0;
  }
  return { width: img.width, height: img.height, rgba };
}
