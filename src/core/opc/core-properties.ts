// ECMA-376 Part 2 §11.1 — docProps/core.xml uses the Dublin Core / OPC core
// vocabulary to describe package-level metadata. Both docx and xlsx packages
// use the same schema, so we share the parser.

import { XMLParser } from 'fast-xml-parser';
import type { DocumentInfo } from '@/core/document-model/types';

import { escapeXmlText } from '@/core/opc/xml-entities';

const decoder = new TextDecoder('utf-8');

const parser = new XMLParser({
  // §4.1 of XML 1.0: a numeric character reference is not an entity — `&#10;`
  // IS a line feed and every parser must decode it. fast-xml-parser gates that
  // on `htmlEntities`, which defaults to false, so `&#10;` reached the page as
  // five literal characters (formats.xlsx writes "Hello,&#10;Calc!"). Named
  // HTML entities come along with the switch; in XML they are undefined anyway,
  // and reading `&nbsp;` as a space beats drawing it. Nested DOCTYPE entities
  // stay unexpanded either way — the parser never registers them (54764-2.xlsx).
  htmlEntities: true,
  ignoreAttributes: false,
  attributeNamePrefix: '@_',
  textNodeName: '#text',
  parseAttributeValue: false,
  parseTagValue: false,
  trimValues: false,
});

/**
 * Package-level metadata from `docProps/core.xml` (ECMA-376 Part 2 §11.1), in
 * the Dublin Core / OPC core vocabulary. Shared by docx and xlsx packages.
 */
export interface CoreProperties {
  readonly title?: string;
  readonly subject?: string;
  /** `dc:creator` → PDF "Author". */
  readonly creator?: string; // dc:creator → PDF "Author"
  readonly keywords?: string;
  readonly description?: string;
  readonly lastModifiedBy?: string;
  /** `dcterms:created` timestamp. */
  readonly created?: Date; // dcterms:created
  /** `dcterms:modified` timestamp. */
  readonly modified?: Date; // dcterms:modified
}

/**
 * Parse `docProps/core.xml` into {@link CoreProperties}. Tolerates the
 * `cp:`/`dc:`/`dcterms:` prefixed and the bare element forms; returns `{}` when
 * the root element is absent.
 */
export function parseCoreProperties(data: Uint8Array): CoreProperties {
  const tree = parser.parse(decoder.decode(data)) as Record<string, unknown>;
  // The root is <cp:coreProperties> but fast-xml-parser strips namespaces by
  // default if `removeNSPrefix` is false (it's false here), so we look up the
  // tag in its prefixed form.
  const root = (tree['cp:coreProperties'] ?? tree['coreProperties']) as
    | Record<string, unknown>
    | undefined;
  if (!root) return {};

  const out: { -readonly [K in keyof CoreProperties]: CoreProperties[K] } = {};
  const title = textValue(root['dc:title'] ?? root['title']);
  if (title) out.title = title;
  const subject = textValue(root['dc:subject'] ?? root['subject']);
  if (subject) out.subject = subject;
  const creator = textValue(root['dc:creator'] ?? root['creator']);
  if (creator) out.creator = creator;
  const keywords = textValue(root['cp:keywords'] ?? root['keywords']);
  if (keywords) out.keywords = keywords;
  const description = textValue(root['dc:description'] ?? root['description']);
  if (description) out.description = description;
  const lastModifiedBy = textValue(root['cp:lastModifiedBy'] ?? root['lastModifiedBy']);
  if (lastModifiedBy) out.lastModifiedBy = lastModifiedBy;

  const created = parseIsoDate(textValue(root['dcterms:created'] ?? root['created']));
  if (created) out.created = created;
  const modified = parseIsoDate(textValue(root['dcterms:modified'] ?? root['modified']));
  if (modified) out.modified = modified;

  return out;
}

/**
 * Write `docProps/core.xml`: what the document says of itself, its title, its
 * author and the rest a file manager shows and Office lists under Info.
 *
 * @param info   The document's metadata.
 * @param escape How a text is put into XML: Word opens no file with some of the
 *               characters XML allows.
 * @returns The part's XML; undefined where the document says nothing.
 */
export function corePropertiesXml(
  info: DocumentInfo | undefined,
  escape: (text: string) => string = escapeXmlText,
): string | undefined {
  const date = (at: Date | undefined, name: string): string =>
    at !== undefined && Number.isFinite(at.getTime())
      ? `<dcterms:${name} xsi:type="dcterms:W3CDTF">${at.toISOString().replace(/\.\d+Z$/u, 'Z')}</dcterms:${name}>`
      : '';
  const text = (value: string | undefined, name: string): string =>
    value ? `<${name}>${escape(value)}</${name}>` : '';
  const said =
    text(info?.title, 'dc:title') +
    text(info?.subject, 'dc:subject') +
    text(info?.author, 'dc:creator') +
    text(info?.keywords, 'cp:keywords') +
    date(info?.creationDate, 'created') +
    date(info?.modificationDate, 'modified');
  if (said === '') return undefined;
  return (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties"' +
    ' xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/"' +
    ` xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">${said}</cp:coreProperties>`
  );
}

function textValue(node: unknown): string | undefined {
  if (node === undefined || node === null) return undefined;
  if (typeof node === 'string') return node.length > 0 ? node : undefined;
  if (typeof node === 'number') return String(node);
  if (typeof node === 'object') {
    const inner = (node as Record<string, unknown>)['#text'];
    if (typeof inner === 'string' && inner.length > 0) return inner;
    if (typeof inner === 'number') return String(inner);
  }
  return undefined;
}

function parseIsoDate(value: string | undefined): Date | undefined {
  if (!value) return undefined;
  const d = new Date(value);
  return Number.isFinite(d.getTime()) ? d : undefined;
}
