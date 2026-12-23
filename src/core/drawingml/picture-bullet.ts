// The picture bullets of slides (ECMA-376 §21.1.2.4.2 `a:buBlip`, [MS-PPT]
// BlipEntityAtom): the picture, how large it is drawn, and its runs.

import type { Run, RunProperties } from '@/core/document-model';
import type { Loss, Pt, ResourceId, ResourceStore } from '@/core/ir';
import { prepareImage } from '@/core/images';
import { FEATURES, pt } from '@/core/ir';
import { metafileOf } from '@/core/metafile/read';

/** A picture that leads a paragraph in place of a character. */
export interface BulletPicture {
  readonly resource: ResourceId;
  /** Its width over its height. */
  readonly aspect: number;
}

/** The picture a relationship of the text's own part names, or `undefined` where it is none we can read. */
export type BulletPictures = (relId: string) => BulletPicture | undefined;

/**
 * The bullets of one part.
 *
 * @param resolveImage The part's own image resolver.
 * @param resources    Where it puts the bytes.
 * @param onLoss       Told of a picture that cannot be read.
 * @returns Its resolver for `a:buBlip/a:blip @r:embed`.
 */
export function bulletPictures(
  resolveImage: (relId: string) => ResourceId | undefined,
  resources: ResourceStore,
  onLoss?: (loss: Loss) => void,
): BulletPictures {
  const read = new Map<string, BulletPicture | undefined>();
  return (relId) => {
    if (read.has(relId)) return read.get(relId);
    const resource = resolveImage(relId);
    const bytes = resource === undefined ? undefined : resources.get(resource);
    const aspect = bytes && pictureAspect(bytes);
    const picture =
      resource === undefined || aspect === undefined ? undefined : { resource, aspect };
    read.set(relId, picture);
    if (!picture) onLoss?.(unreadBulletLoss());
    return picture;
  };
}

/** A bullet whose picture is missing or no picture: a dot stands in for it. */
export const unreadBulletLoss = (): Loss => ({
  severity: 'degraded',
  feature: FEATURES.images,
  detail: 'the picture of a bullet cannot be read, and a dot is drawn in its place',
});

/** A picture's width over its height, or `undefined` for bytes that are no picture we draw. */
export function pictureAspect(bytes: Uint8Array): number | undefined {
  const drawn = metafileOf(bytes);
  if (drawn) return drawn.width > 0 && drawn.height > 0 ? drawn.width / drawn.height : undefined;
  try {
    const { widthPx, heightPx } = prepareImage(bytes);
    return widthPx > 0 && heightPx > 0 ? widthPx / heightPx : undefined;
  } catch {
    return undefined;
  }
}

/**
 * How tall PowerPoint draws a picture bullet, over the size a character would
 * have in its place. Measured in the thumbnails PowerPoint saved with
 * tdf114913.pptx (19.6 pt before words of 28) and, as far as so small a picture
 * tells, tdf138148.pptx; LibreOffice has the same.
 */
const HEIGHT_OF_SIZE = 0.7;

/** The size of a bullet whose words state none. */
const DEFAULT_SIZE_PT = 18;

/**
 * The runs a paragraph with a picture bullet opens with: the picture, its foot
 * on the line's baseline, and the room up to the words.
 *
 * @param picture    The picture.
 * @param properties What a character in its place would be set in.
 * @param hang       How far the first line hangs, 0 where it does not (see `Run.listMarkerIndentPt`).
 */
export function pictureBulletRuns(
  picture: BulletPicture,
  properties: RunProperties,
  hang: Pt,
): [Run, Run] {
  const height = HEIGHT_OF_SIZE * (properties.fontSizePt ?? DEFAULT_SIZE_PT);
  const inlineImage = {
    resource: picture.resource,
    width: pt(height * picture.aspect),
    height: pt(height),
  };
  return [
    { text: '', properties, listMarker: true, inlineImage },
    {
      text: hang > 0 ? '\t' : '  ',
      properties,
      listMarker: true,
      listMarkerIndentPt: hang,
    },
  ];
}
