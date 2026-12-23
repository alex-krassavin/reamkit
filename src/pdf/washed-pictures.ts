// The pictures a page draws through a wash (§14.1.2.10 `v:imagedata @gain` and
// `@blacklevel`, §20.1.8.42 `a:lum`), as image resources of their own. The
// wash is a straight line on each channel, cut off at black and white, and an
// image's colour space can state it (see `addImage`): the picture's own data
// goes into the file as it is, once per wash it is seen in. So does one drawn in
// two tones that its soft mask alone cannot give (§20.1.8.23, §20.1.8.11).

import type {
  ImageItem,
  ImageResource,
  LaidOutDocument,
  LaidOutPage,
  TextLineItem,
} from '@/layout/page-doc';
import type { ResourceId } from '@/core/ir';
import type { PictureWash } from '@/core/drawingml/picture-colors';
import { washLine } from '@/core/drawingml/picture-colors';
import { toneSteps, washStep, withSteps } from '@/pdf/flat-pictures';

/** What a picture is drawn through. */
type Look = Pick<ImageItem, 'wash' | 'duotone'>;

/**
 * Give each washed picture a resource that states its wash. A picture nothing
 * draws plain is left out in its plain form. A JPEG 2000 picture keeps its wash,
 * since its colour space is inside its own data: the page lays a veil over it.
 *
 * A picture drawn in two tones is painted through its own light (see
 * `paintImageBody`), which would paint what is see-through of it as well and
 * knows no threshold. Such a one gets a resource in its two tones here.
 *
 * @param laid        The laid-out document.
 * @param inSamples   Only where a picture's own samples can be changed: a PDF/A
 *                    wants each ink of a colour space of its own described.
 * @returns The same document where nothing is washed, else one whose pictures
 *          name the resources to draw.
 */
export function washPictures<T extends LaidOutDocument>(laid: T, inSamples = false): T {
  const byName = new Map(
    [...laid.imageResources].map(([id, res]) => [res.resourceName, { id, res }]),
  );
  const washed = new Map<string, { of: string; resource: ImageResource }>();
  const plain = new Set<string>();
  const nameFor = (name: string, { wash, duotone }: Look): string | undefined => {
    const prepared = byName.get(name)?.res.prepared;
    const isSampled = prepared?.filter === 'FlateDecode' && prepared.bitsPerComponent === 8;
    if (!prepared || prepared.filter === 'JPXDecode' || (inSamples && !isSampled)) {
      plain.add(name);
      return undefined;
    }
    const tones =
      duotone && (duotone.threshold !== undefined || prepared.smaskData) ? duotone : undefined;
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
  const drawnAs = <T extends Look & { imageResourceName: string }>(item: T): T => {
    const name = nameFor(item.imageResourceName, item);
    if (name === undefined) return item;
    const { wash: _wash, duotone, ...rest } = item;
    // Its two tones stay to be painted where the resource has only the wash.
    const isWashed =
      duotone && !washed.get(`${item.imageResourceName}|${JSON.stringify([item.wash, duotone])}`);
    return { ...rest, ...(isWashed ? { duotone } : {}), imageResourceName: name } as unknown as T;
  };
  const line = (item: TextLineItem): TextLineItem => {
    if (!item.line.tokens.some((t) => t.kind === 'image')) return item;
    const tokens = item.line.tokens.map((t) => (t.kind === 'image' ? drawnAs(t) : t));
    return tokens.some((t, i) => t !== item.line.tokens[i])
      ? { ...item, line: { ...item.line, tokens } }
      : item;
  };
  const pages = laid.pages.map(
    (page): LaidOutPage => ({
      ...page,
      commands: page.commands.map((c) =>
        c.type === 'image' ? drawnAs<ImageItem>(c) : c.type === 'line' ? line(c) : c,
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
