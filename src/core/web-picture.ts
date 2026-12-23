// What a browser makes of a picture, for the writers whose pages one shows (HTML, SVG and
// Markdown): which of them it cannot draw, and how that is told.

import type { ImageFormat } from '@/core/images';
import type { Loss, LossSeverity, ResourceId, ResourceStore } from '@/core/ir';
import { asPng, detectImageFormat } from '@/core/images';
import { isMetafile } from '@/core/metafile/read';

/** What is told of a picture that is not seen, or not by everyone. */
export interface PictureLoss {
  readonly severity: LossSeverity;
  readonly detail: string;
}

/** What is told of a picture that fills a shape, where only the shape is drawn. */
export const FILLS_A_SHAPE: PictureLoss = {
  severity: 'dropped',
  detail: 'a picture that fills a shape is left out',
};

/** What is told of a picture laid behind the pages of a document. */
export const BEHIND_THE_PAGES: PictureLoss = {
  severity: 'dropped',
  detail: 'the picture behind the pages is left out',
};

/** What is told of a picture the file does not hold: one it links to, or one it only names. */
export const NOT_HELD = {
  linked: 'a picture the file links to and does not hold',
  named: 'a picture the file names and does not hold',
} as const;

/** What is told of an EMF or WMF Ream makes nothing of, or that a page cannot take. */
export const METAFILE_LEFT_OUT = 'an EMF or WMF picture is left out';

const isNotHeld = ({ detail }: Loss): boolean =>
  detail === NOT_HELD.linked || detail === NOT_HELD.named;

/**
 * What a writer tells that the reader of the file has not: both see that it does not hold
 * a picture.
 *
 * @param told  What has been told.
 * @param added What the writer tells.
 * @returns What is new of it.
 */
export function notYetTold(
  told: ReadonlyArray<Loss>,
  added: ReadonlyArray<Loss>,
): ReadonlyArray<Loss> {
  return told.some(isNotHeld) ? added.filter((loss) => !isNotHeld(loss)) : added;
}

const loss = (severity: LossSeverity, detail: string): { readonly loss: PictureLoss } => ({
  loss: { severity, detail },
});

/** A picture as a page takes it, and what is lost with it. */
interface WebPicture {
  readonly shown?: { readonly bytes: Uint8Array; readonly format: ImageFormat };
  readonly loss?: PictureLoss;
}

/** The formats that few browsers show; what Ream does not decode of them goes out as it is. */
const RARELY_SHOWN: Partial<Record<ImageFormat, string>> = {
  jpeg2000: 'JPEG 2000',
  tiff: 'TIFF',
};

/** The TIFFs shown already, by their bytes: the logo of a deck is on every slide. */
const decoded = new WeakMap<Uint8Array, { readonly png: Uint8Array | undefined }>();

function tiffAsPng(bytes: Uint8Array): Uint8Array | undefined {
  const known = decoded.get(bytes) ?? { png: asPng(bytes) };
  decoded.set(bytes, known);
  return known.png;
}

/**
 * A picture as a browser takes it: a TIFF, which few of them show, as a PNG.
 *
 * @param bytes  The picture's own bytes.
 * @param format What they are.
 * @param isStored Whether the page only names it, and its bytes stay those of the file.
 * @returns Its bytes and format as they go out, and what is told of one few browsers show.
 */
export function shownPicture(
  bytes: Uint8Array,
  format: ImageFormat,
  isStored = false,
): WebPicture & Required<Pick<WebPicture, 'shown'>> {
  const png = format === 'tiff' && !isStored ? tiffAsPng(bytes) : undefined;
  if (png) return { shown: { bytes: png, format: 'png' } };
  const rare = RARELY_SHOWN[format];
  return {
    shown: { bytes, format },
    ...(rare
      ? loss('degraded', `a ${rare} picture is kept as it is, and few browsers show one`)
      : {}),
  };
}

/**
 * A picture of the document as a browser takes it.
 *
 * @param resource The picture's name in the store, `undefined` where the file names none it holds.
 * @param store    The document's pictures.
 * @param isStored Whether the page only names it (see {@link shownPicture}).
 * @returns Its bytes and format where a page can carry it, and what is lost with it.
 */
export function webPicture(
  resource: ResourceId | undefined,
  store: ResourceStore,
  isStored = false,
): WebPicture {
  const bytes = resource === undefined ? undefined : store.get(resource);
  if (!bytes) return loss('dropped', NOT_HELD.named);
  const format = detectImageFormat(bytes);
  if (!format) {
    return isMetafile(bytes)
      ? loss('dropped', METAFILE_LEFT_OUT)
      : loss('dropped', 'a picture is left out that is in a format no browser shows');
  }
  return shownPicture(bytes, format, isStored);
}
