// The pictures a page draws through a wash (§14.1.2.10 `v:imagedata @gain` and
// `@blacklevel`, §20.1.8.42 `a:lum`), as image resources of their own. The
// wash is a straight line on each channel, cut off at black and white, and an
// image's colour space can state it (see `addImage`): the picture's own data
// goes into the file as it is, once per wash it is seen in. So does one drawn in
// two tones that its soft mask alone cannot give (§20.1.8.23, §20.1.8.11).

import type {
  ImageItem,
  ImageResource,
  ImageToken,
  LaidOutDocument,
  LaidOutPage,
  MetafileDrawing,
  TextLineItem,
} from '@/layout/page-doc';
import type { Loss, ResourceId } from '@/core/ir';
import type { PictureWash } from '@/core/drawingml/picture-colors';
import { FEATURES } from '@/core/ir';
import { washLine } from '@/core/drawingml/picture-colors';
import { tellOnce } from '@/core/drawingml/shape-losses';
import { toneSteps, unpackedJpeg, washStep, withSteps } from '@/pdf/flat-pictures';

const UNREADABLE = 'a picture whose data cannot be read is not drawn in its two tones';

/** What a picture is drawn through. */
type Look = Pick<ImageItem, 'wash' | 'duotone'>;

/**
 * Give each washed picture a resource that states its wash. A picture nothing
 * draws plain is left out in its plain form. A JPEG 2000 picture keeps its wash,
 * since its colour space is inside its own data: the page lays a veil over it.
 *
 * A picture drawn in two tones is painted through its own light (see
 * `paintImageBody`), which would paint what is see-through of it as well and
 * knows neither a threshold nor a place in a line of words. Such a one gets a
 * resource in its two tones here, and a loss where its data cannot be read.
 *
 * @param laid        The laid-out document.
 * @param losses      Takes the loss of what cannot be drawn.
 * @param inSamples   Only where a picture's own samples can be changed: a PDF/A
 *                    wants each ink of a colour space of its own described.
 * @param bitmapsOnly Only what the metafiles in the lines blit: the rest is made for
 *                    where it stands (see {@link flattenTransparency}).
 * @returns The same document where nothing is washed, else one whose pictures
 *          name the resources to draw.
 */
export function washPictures<T extends LaidOutDocument>(
  laid: T,
  losses?: Array<Loss>,
  inSamples = false,
  bitmapsOnly = false,
): T {
  const byName = new Map(
    [...laid.imageResources].map(([id, res]) => [res.resourceName, { id, res }]),
  );
  const washed = new Map<string, { of: string; resource: ImageResource }>();
  const plain = new Set<string>();
  const tell = losses && tellOnce(losses);
  const nameFor = (name: string, { wash, duotone }: Look, isInLine: boolean) => {
    const held = byName.get(name)?.res.prepared;
    const tones =
      duotone && (duotone.threshold !== undefined || held?.smaskData || isInLine)
        ? duotone
        : undefined;
    const isSampled = held?.filter === 'FlateDecode' && held.bitsPerComponent === 8;
    const prepared =
      held?.filter === 'JPXDecode'
        ? undefined
        : inSamples && !isSampled
          ? held && tones && unpackedJpeg(held)
          : held;
    if (!prepared) {
      if (held && tones) tell?.('degraded', FEATURES.images, UNREADABLE);
      plain.add(name);
      return undefined;
    }
    if (!tones && !wash) {
      plain.add(name);
      return undefined;
    }
    const key = `${name}|${JSON.stringify([wash, tones])}`;
    const known = washed.get(key);
    if (known) return known.resource.resourceName;
    const resourceName = `${name}w${String(washed.size)}`;
    const drawn =
      wash && !tones && !inSamples
        ? { ...prepared, line: washLine(wash) }
        : withSteps(prepared, [
            ...(wash ? [washStep(wash)] : []),
            ...(tones ? toneSteps(tones) : []),
          ]);
    washed.set(key, { of: name, resource: { resourceName, prepared: drawn } });
    return resourceName;
  };
  const drawnAs = <T extends Look & { imageResourceName: string }>(item: T, inLine = false): T => {
    const name = nameFor(item.imageResourceName, item, inLine);
    if (name === undefined) return item;
    const { wash: _wash, duotone, ...rest } = item;
    // Its two tones stay to be painted where the resource has only the wash.
    const isWashed =
      duotone && !washed.get(`${item.imageResourceName}|${JSON.stringify([item.wash, duotone])}`);
    return { ...rest, ...(isWashed ? { duotone } : {}), imageResourceName: name } as unknown as T;
  };
  const alone = <T extends Look & { imageResourceName: string }>(item: T, inLine = false): T => {
    if (!bitmapsOnly) return drawnAs(item, inLine);
    plain.add(item.imageResourceName);
    return item;
  };
  // What a metafile in a line blits, in the colours of the metafile.
  const withBitmaps = (token: ImageToken, metafile: MetafileDrawing): ImageToken => {
    const images = metafile.images?.map((image) => {
      const name = nameFor(image.resourceName, image, true);
      if (name === undefined) return image;
      const { wash: _wash, duotone: _duotone, ...rest } = image;
      return { ...rest, resourceName: name };
    });
    return images ? { ...token, metafile: { ...metafile, images } } : token;
  };
  const line = (item: TextLineItem): TextLineItem => {
    if (!item.line.tokens.some((t) => t.kind === 'image')) return item;
    const tokens = item.line.tokens.map((t) => {
      if (t.kind !== 'image') return t;
      return t.metafile ? withBitmaps(t, t.metafile) : alone(t, true);
    });
    return tokens.some((t, i) => t !== item.line.tokens[i])
      ? { ...item, line: { ...item.line, tokens } }
      : item;
  };
  const pages = laid.pages.map(
    (page): LaidOutPage => ({
      ...page,
      commands: page.commands.map((c) =>
        c.type === 'image' ? alone<ImageItem>(c) : c.type === 'line' ? line(c) : c,
      ),
    }),
  );
  if (washed.size === 0) return laid;
  const covered = new Set([...washed.values()].map((w) => w.of));
  const imageResources = new Map<ResourceId, ImageResource>();
  for (const [id, res] of laid.imageResources) {
    if (plain.has(res.resourceName) || !covered.has(res.resourceName)) imageResources.set(id, res);
  }
  for (const [key, { resource }] of washed) imageResources.set(key as ResourceId, resource);
  return { ...laid, pages, imageResources };
}
