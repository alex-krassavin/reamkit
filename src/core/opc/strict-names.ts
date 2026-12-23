// ISO/IEC 29500-1 Strict calls the elements and the relationships of a
// transitional file by other names, and a package holds the ones or the others.

import { bytesInclude } from '@/core/bytes';

const STRICT = 'http://purl.oclc.org/ooxml/';
// `…/ooxml/drawingml/chart` is `…/drawingml/2006/chart`, and so are they all.
const STRICT_NAME = /http:\/\/purl\.oclc\.org\/ooxml\/([A-Za-z]+)\/([A-Za-z]+)/g;
const RESPELLED: Readonly<Record<string, string>> = {
  extendedProperties: 'extended-properties',
  customProperties: 'custom-properties',
};

/**
 * A part's text, or a relationship's type, by the names of a transitional file.
 *
 * @param text What a strict or a transitional file says.
 * @returns The same in the transitional names.
 */
export function transitional(text: string): string {
  if (!text.includes(STRICT)) return text;
  return text.replace(
    STRICT_NAME,
    (_, family: string, name: string) =>
      `http://schemas.openxmlformats.org/${family}/2006/${RESPELLED[name] ?? name}`,
  );
}

/**
 * {@link transitional} for a part's bytes.
 *
 * @param data The part.
 * @returns The part by the transitional names; `data` itself where it has them.
 */
export function transitionalPart(data: Uint8Array): Uint8Array {
  if (!bytesInclude(data, STRICT)) return data;
  return new TextEncoder().encode(transitional(new TextDecoder().decode(data)));
}
