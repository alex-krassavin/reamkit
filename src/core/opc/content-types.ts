// ECMA-376 Part 2 §10.1.2 — `[Content_Types].xml`: what kind of part each is.

import { XMLParser } from 'fast-xml-parser';

const parser = new XMLParser({
  htmlEntities: true,
  ignoreAttributes: false,
  attributeNamePrefix: '@_',
  parseAttributeValue: false,
  removeNSPrefix: true,
  isArray: (tagName) => tagName === 'Default' || tagName === 'Override',
});

type Entry = Readonly<Record<string, string | undefined>>;

/**
 * Parse the package's content types.
 *
 * @param data The part; undefined for a package without one.
 * @returns The types, in lower case as part names are compared: by part
 *          (`/xl/workbook.xml`) and by extension (`png`).
 */
export function parseContentTypes(data: Uint8Array | undefined): ReadonlyMap<string, string> {
  const types = new Map<string, string>();
  if (!data) return types;
  const tree = parser.parse(new TextDecoder().decode(data)) as {
    Types?: { Default?: ReadonlyArray<Entry>; Override?: ReadonlyArray<Entry> };
  };
  const add = (name: string | undefined, type: string | undefined): void => {
    if (name !== undefined && type !== undefined) types.set(name.toLowerCase(), type);
  };
  for (const entry of tree.Types?.Default ?? []) add(entry['@_Extension'], entry['@_ContentType']);
  for (const entry of tree.Types?.Override ?? []) add(entry['@_PartName'], entry['@_ContentType']);
  return types;
}
