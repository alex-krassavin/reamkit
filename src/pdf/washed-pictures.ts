// The pictures a page draws through a wash (§14.1.2.10 `v:imagedata @gain` and
// `@blacklevel`, §20.1.8.42 `a:lum`), as image resources of their own. The
// wash is a straight line on each channel, cut off at black and white, and an
// image's colour space can state it (see `addImage`): the picture's own data
// goes into the file as it is, once per wash it is seen in.

import type {
  ImageItem,
  ImageResource,
  LaidOutDocument,
  LaidOutPage,
  TextLineItem,
} from '@/layout/page-doc';
import type { ResourceId } from '@/core/ir';
import type { PictureWash } from '@/layout/line-paint';
import { washLine } from '@/layout/line-paint';

/**
 * Give each washed picture a resource that states its wash. A picture nothing
 * draws plain is left out in its plain form. A JPEG 2000 picture keeps its wash,
 * since its colour space is inside its own data: the page lays a veil over it.
 *
 * @param laid The laid-out document.
 * @returns The same document where nothing is washed, else one whose pictures
 *          name the resources to draw.
 */
export function washPictures<T extends LaidOutDocument>(laid: T): T {
  const byName = new Map(
    [...laid.imageResources].map(([id, res]) => [res.resourceName, { id, res }]),
  );
  const washed = new Map<string, { of: string; resource: ImageResource }>();
  const plain = new Set<string>();
  const nameFor = (name: string, wash: PictureWash | undefined): string | undefined => {
    const prepared = byName.get(name)?.res.prepared;
    if (!wash || !prepared || prepared.filter === 'JPXDecode') {
      plain.add(name);
      return undefined;
    }
    const key = `${name}|${String(wash.gain)}|${String(wash.black)}`;
    const known = washed.get(key);
    if (known) return known.resource.resourceName;
    const resourceName = `${name}w${String(washed.size)}`;
    washed.set(key, {
      of: name,
      resource: { resourceName, prepared: { ...prepared, line: washLine(wash) } },
    });
    return resourceName;
  };
  const drawnAs = <T extends { imageResourceName: string; wash?: PictureWash }>(item: T): T => {
    const name = nameFor(item.imageResourceName, item.wash);
    if (name === undefined) return item;
    const { wash: _wash, ...rest } = item;
    return { ...rest, imageResourceName: name } as unknown as T;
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
