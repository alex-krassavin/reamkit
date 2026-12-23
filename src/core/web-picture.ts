// What a browser makes of a picture, for the writers whose pages one shows (HTML and
// Markdown): which of them it cannot draw, and how that is told.

import type { ImageFormat } from '@/core/images';
import type { Loss, LossSeverity, ResourceId, ResourceStore } from '@/core/ir';
import { detectImageFormat } from '@/core/images';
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

/** The formats that few browsers show; they go out as they are. */
const RARELY_SHOWN: Partial<Record<ImageFormat, string>> = {
  jpeg2000: 'JPEG 2000',
  tiff: 'TIFF',
};

/**
 * A picture of the document as a browser takes it.
 *
 * @param resource The picture's name in the store, `undefined` where the file names none it holds.
 * @param store    The document's pictures.
 * @returns Its bytes and format where a page can carry it, and what is lost with it.
 */
export function webPicture(
  resource: ResourceId | undefined,
  store: ResourceStore,
): {
  readonly shown?: { readonly bytes: Uint8Array; readonly format: ImageFormat };
  readonly loss?: PictureLoss;
} {
  const bytes = resource === undefined ? undefined : store.get(resource);
  if (!bytes) return loss('dropped', NOT_HELD.named);
  const format = detectImageFormat(bytes);
  if (!format) {
    return isMetafile(bytes)
      ? loss('dropped', 'an EMF or WMF picture is left out')
      : loss('dropped', 'a picture is left out that is in a format no browser shows');
  }
  const rare = RARELY_SHOWN[format];
  return {
    shown: { bytes, format },
    ...(rare
      ? loss('degraded', `a ${rare} picture is kept as it is, and few browsers show one`)
      : {}),
  };
}
