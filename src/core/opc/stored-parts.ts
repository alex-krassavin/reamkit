// Parts of a package carried along as they are: out of the package they were read
// from, with everything they lead to, and into the one that is written.

import type { OpcPart, OpcPartRelationships } from '@/core/opc/opc-writer';
import type { OpcPackage } from '@/core/opc/package';
import type { Relationship } from '@/core/opc/relationships';

import { bytesInclude } from '@/core/bytes';
import { transitional, transitionalPart } from '@/core/opc/strict-names';

/** A part of a package, as it is in the file. */
export interface StoredPart {
  /** Its place in the package it came from, which it keeps where that is free. */
  readonly path: string;
  readonly contentType: string;
  readonly data: Uint8Array;
  readonly relationships: ReadonlyArray<StoredRelationship>;
}

/** What an id in a stored part leads to. */
export interface StoredRelationship {
  readonly id: string;
  readonly type: string;
  /** Another part, or an address outside the package. */
  readonly target: StoredPart | string;
}

const isXml = (contentType: string): boolean => /[+/]xml$|vmlDrawing$/.test(contentType);

/**
 * Whether a part's XML can be handed on unread: in UTF-8 and without a document type,
 * which no part may have (ECMA-376 Part 2 §9.1.4) and which can name files of whoever
 * opens it.
 */
function isPlainXml(data: Uint8Array): boolean {
  const start = new TextDecoder('latin1').decode(data.subarray(0, 200));
  const encoding = /^[^<]{0,3}<\?xml[^>]*?\sencoding\s{0,9}=\s{0,9}["']([^"']*)/.exec(start)?.[1];
  return (
    !start.includes('\0') &&
    /^(?:utf-?8|us-ascii)$/i.test(encoding ?? 'UTF-8') &&
    !bytesInclude(data, '<!DOCTYPE')
  );
}

/** Takes parts out of a package, each once however many others lead to it. */
export class PartKeeper {
  private readonly kept = new Map<string, StoredPart | undefined>();

  /**
   * @param pkg     The package.
   * @param follows Which relationships of a part that is kept are kept with it.
   */
  constructor(
    private readonly pkg: OpcPackage,
    private readonly follows: (rel: Relationship) => boolean,
  ) {}

  /**
   * What a part leads to.
   *
   * @param path  The part.
   * @param wants Which of its relationships to keep.
   * @returns The relationships whose targets are there and can be kept.
   */
  relationshipsOf(path: string, wants: (rel: Relationship) => boolean): Array<StoredRelationship> {
    const out: Array<StoredRelationship> = [];
    for (const rel of this.pkg.getPartRelationships(path)) {
      if (!wants(rel)) continue;
      const { id, type } = rel;
      if (rel.targetMode === 'External') {
        out.push({ id, type, target: rel.target });
        continue;
      }
      const found = this.pkg.resolveRelatedPart(path, rel);
      const part = found && this.keep(found.path, found.data);
      if (part) out.push({ id, type, target: part });
    }
    return out;
  }

  /**
   * A part, with those it leads to.
   *
   * @param path Its place in the package.
   * @param data Its bytes.
   * @returns The part; undefined for XML that cannot be handed on unread.
   */
  keep(path: string, data: Uint8Array): StoredPart | undefined {
    if (this.kept.has(path)) return this.kept.get(path);
    const contentType = this.pkg.contentTypeOf(path);
    if (isXml(contentType) && !isPlainXml(data)) {
      this.kept.set(path, undefined);
      return undefined;
    }
    // Known before what it leads to is looked at: a part may lead back to it.
    const relationships: Array<StoredRelationship> = [];
    const part: StoredPart = { path, contentType, data, relationships };
    this.kept.set(path, part);
    relationships.push(...this.relationshipsOf(path, this.follows));
    return part;
  }
}

/** The parts of a package that is being written, no two in one place. */
export class PartCollection {
  readonly parts: Array<OpcPart> = [];
  readonly relationships: Array<OpcPartRelationships> = [];
  private readonly taken = new Set<string>();
  private readonly placed = new Map<StoredPart, string>();

  /**
   * Put a part in.
   *
   * @param path        The place it is to have; where that is taken it gets the
   *                    next number that is not.
   * @param contentType What kind of part it is.
   * @param content     Its bytes, or its text.
   * @returns Its place.
   */
  add(path: string, contentType: string, content: Uint8Array | string): string {
    const free = this.freePath(path);
    this.taken.add(free.toLowerCase());
    const data = typeof content === 'string' ? new TextEncoder().encode(content) : content;
    this.parts.push({ path: free, contentType, data });
    return free;
  }

  /**
   * Put a stored part in, once, and those it leads to.
   *
   * @param part The part.
   * @returns Its place in the package.
   */
  place(part: StoredPart): string {
    const known = this.placed.get(part);
    if (known !== undefined) return known;
    const { contentType, data } = part;
    const named = isXml(contentType) ? transitionalPart(data) : data;
    const path = this.add(part.path, contentType, named);
    this.placed.set(part, path);
    this.relate(
      path,
      part.relationships.map((rel) => this.lead(path, rel)),
    );
    return path;
  }

  /**
   * A stored relationship as the written package has it, its target put in.
   *
   * @param from The place of the part it is of.
   * @param rel  The relationship.
   * @returns The relationship.
   */
  lead(from: string, { id, type, target }: StoredRelationship): Relationship {
    return typeof target === 'string'
      ? { id, type: transitional(type), target, targetMode: 'External' }
      : leadTo(from, id, transitional(type), this.place(target));
  }

  /**
   * Say what a part leads to.
   *
   * @param sourcePart    The part's place.
   * @param relationships The relationships.
   */
  relate(sourcePart: string, relationships: ReadonlyArray<Relationship>): void {
    if (relationships.length > 0) this.relationships.push({ sourcePart, relationships });
  }

  private freePath(path: string): string {
    if (!this.taken.has(path.toLowerCase())) return path;
    const dot = path.lastIndexOf('.');
    const end = dot > path.lastIndexOf('/') ? dot : path.length;
    let stem = end;
    while (stem > 0 && path[stem - 1]! >= '0' && path[stem - 1]! <= '9') stem--;
    for (let n = 1; ; n++) {
      const next = `${path.slice(0, stem)}${n}${path.slice(end)}`;
      if (!this.taken.has(next.toLowerCase())) return next;
    }
  }
}

/**
 * ECMA-376 Part 2 §9.3.2 — a relationship to another part of the package, whose
 * address counts from the folder of the one that has it.
 *
 * @param from The part whose relationship it is.
 * @param id   The id that part names it by.
 * @param type The kind of relationship.
 * @param to   The part it leads to.
 * @returns The relationship.
 */
export function leadTo(from: string, id: string, type: string, to: string): Relationship {
  const folders = from.split('/').slice(0, -1);
  const target = to.split('/');
  let same = 0;
  while (same < folders.length && same < target.length - 1 && folders[same] === target[same]) {
    same++;
  }
  const up = folders.slice(same).map(() => '..');
  return { id, type, target: [...up, ...target.slice(same)].join('/'), targetMode: 'Internal' };
}
