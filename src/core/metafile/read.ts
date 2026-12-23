// One door to both metafiles: which of the two the bytes are, and what they draw.

import type { ResourceStore } from '@/core/ir/resources';
import type { MetaPicture, PictureText } from '@/core/metafile/picture';
import { isEmf, readEmf } from '@/core/metafile/emf';
import { isWmf, readWmf } from '@/core/metafile/wmf';

// A picture is asked for its fonts, for whether it can be played and for what
// it draws, and reading one that blits a photograph into itself decodes it.
const read = new WeakMap<Uint8Array, MetaPicture | null>();

/** Whether the bytes are a metafile, an EMF or a WMF. */
export const isMetafile = (bytes: Uint8Array): boolean => isEmf(bytes) || isWmf(bytes);

/**
 * What a metafile draws, read once for the same bytes.
 *
 * @param bytes The file.
 * @returns The picture, or nothing where the bytes are no metafile or are a malformed one.
 */
export function metafileOf(bytes: Uint8Array): MetaPicture | undefined {
  const known = read.get(bytes);
  if (known !== undefined) return known ?? undefined;
  let picture: MetaPicture | null = null;
  try {
    if (isEmf(bytes)) picture = readEmf(bytes);
    else if (isWmf(bytes)) picture = readWmf(bytes);
  } catch {
    // A malformed metafile is one that draws nothing.
  }
  read.set(bytes, picture);
  return picture ?? undefined;
}

/**
 * Whether a metafile holds nothing but records that are not played. Such a picture is
 * left out, where one that draws nothing at all is shown as empty as it is.
 */
export const isUnplayed = ({ prims, skipped }: MetaPicture): boolean =>
  prims.length === 0 && skipped.some((name) => name !== 'escape');

/** Every text a document's metafiles set, for whoever gathers the faces it needs. */
export function* metafileTexts(resources: ResourceStore): Generator<PictureText> {
  for (const id of resources.ids()) {
    const bytes = resources.get(id);
    for (const prim of (bytes && metafileOf(bytes)?.prims) ?? []) {
      if (prim.kind === 'text') yield prim;
    }
  }
}
