// The pictures of a written workbook, each stored once however many places
// show it: the parts, the names they go by and what the package calls them.

import type { ResourceId, ResourceStore } from '@/core/ir/resources';
import type { OpcPart } from '@/core/opc';

import { detectImageFormat } from '@/core/images';
import { isEmf } from '@/core/metafile/emf';
import { isWmf } from '@/core/metafile/wmf';

/** §15.2.14 — the image parts a workbook may hold, JPEG 2000 not among them. */
const KINDS: Readonly<Record<string, readonly [extension: string, contentType: string]>> = {
  png: ['png', 'image/png'],
  jpeg: ['jpeg', 'image/jpeg'],
  gif: ['gif', 'image/gif'],
  bmp: ['bmp', 'image/bmp'],
  tiff: ['tiff', 'image/tiff'],
  emf: ['emf', 'image/x-emf'],
  wmf: ['wmf', 'image/x-wmf'],
};

/** Collects the pictures a workbook is written with. */
export class MediaParts {
  readonly parts: Array<OpcPart> = [];
  private readonly names = new Map<ResourceId, string>();

  constructor(private readonly resources: ResourceStore) {}

  /**
   * The name of a picture's part under `xl/media/`, written if it was not yet.
   *
   * @param id The picture.
   * @returns The name; undefined for bytes no workbook can hold as a picture.
   */
  nameOf(id: ResourceId): string | undefined {
    const known = this.names.get(id);
    if (known !== undefined) return known;
    const data = this.resources.get(id);
    if (!data) return undefined;
    const kind = isEmf(data) ? 'emf' : isWmf(data) ? 'wmf' : detectImageFormat(data);
    const [extension, contentType] = KINDS[kind ?? ''] ?? [];
    if (extension === undefined || contentType === undefined) return undefined;
    const name = `image${this.parts.length + 1}.${extension}`;
    this.parts.push({ path: `xl/media/${name}`, data, contentType });
    this.names.set(id, name);
    return name;
  }
}
