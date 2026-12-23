// What a written workbook says of itself (ECMA-376 Part 1 §22.2, §22.3, Part 2 §11):
// the parts of its package that no sheet shows, and the data it carries for others.

import type { SheetDoc } from '@/core/ir/sheet';
import type { PartCollection, Relationship, StoredPart, StoredRelationship } from '@/core/opc';
import type { WorkbookSource } from '@/excel/workbook-source';

import {
  REL_CORE_PROPERTIES,
  corePropertiesXml,
  leadTo,
  openElement,
  transitional,
} from '@/core/opc';
import { keptHref } from '@/core/links';
import { sameTree } from '@/core/same-tree';
import { XML_DECL } from '@/excel/writer/xml';

const CT_CORE_PROPERTIES = 'application/vnd.openxmlformats-package.core-properties+xml';
const CORE_PART = 'docProps/core.xml';
const EXTENDED = /\/extended-?properties$/i;
const EXTENDED_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/extended-properties';

/**
 * Put in what the workbook says of itself.
 *
 * @param info   What the tree says of the workbook.
 * @param source The workbook it was read from.
 * @param parts  The package that is written.
 * @returns What the package leads to beside the workbook.
 */
export function writeProperties(
  info: SheetDoc['info'],
  source: WorkbookSource | undefined,
  parts: PartCollection,
): Array<Relationship> {
  const leads: Array<Relationship> = [];
  const lead = (type: string, place: string): void => {
    leads.push(leadTo('', `rId${leads.length + 2}`, transitional(type), place));
  };
  const core = source?.core;
  const said = core && sameTree(core.read, info) ? core.xml : corePropertiesXml(info);
  if (said) lead(REL_CORE_PROPERTIES, parts.add(CORE_PART, CT_CORE_PROPERTIES, said));
  for (const { type, target } of source?.properties ?? []) {
    if (typeof target === 'string') continue;
    if (!EXTENDED.test(type)) lead(type, parts.place(target));
    else {
      const xml = ownersXml(target);
      if (xml) lead(type, parts.add(target.path, target.contentType, xml));
    }
  }
  return leads;
}

/**
 * Put in the data the workbook carries.
 *
 * @param data   What it is.
 * @param parts  The package that is written.
 * @param relate Has the workbook lead to a part.
 */
export function writeCarriedData(
  data: ReadonlyArray<StoredRelationship>,
  parts: PartCollection,
  relate: (type: string, place: string) => void,
): void {
  for (const { type, target } of data) {
    if (typeof target !== 'string') relate(transitional(type), parts.place(target));
  }
}

// §22.3.2.2 `linkTarget` — a property that repeats a cell, by its name.
const isLinked = ({ target }: StoredRelationship): boolean =>
  typeof target !== 'string' && /\slinkTarget\s{0,9}=/.test(new TextDecoder().decode(target.data));

/**
 * Take from what a workbook carries all that may repeat its cells: data only others
 * can read, and properties that are linked to one.
 *
 * @param source The workbook as its file had it.
 * @returns It without those, and their names in words.
 */
export function withoutRepeats(source: WorkbookSource): {
  readonly source: WorkbookSource;
  readonly left: ReadonlyArray<string>;
} {
  const properties = source.properties.filter((rel) => !isLinked(rel));
  return {
    source: { ...source, properties, data: [] },
    left: [
      ...(source.data.length > 0 ? ['data of other programs'] : []),
      ...(properties.length < source.properties.length ? ['properties linked to its cells'] : []),
    ],
  };
}

/** Whether a workbook carries something that may repeat its cells. */
export const mayRepeat = ({ data, properties }: WorkbookSource): boolean =>
  data.length > 0 || properties.some(isLinked);

/** §22.2.2 — whose the workbook is. */
const OWNERS = new Set(['Company', 'Manager']);

// The rest of `docProps/app.xml` tells which program saved the file and what it
// counted in it then. This one is written by another: LibreOffice takes a file that
// says Excel made it for one whose results need no second look.
function ownersXml(part: StoredPart): string | undefined {
  const root = openElement(transitional(new TextDecoder().decode(part.data)));
  const kept =
    root?.children.filter(
      (child) => OWNERS.has(child.name) || (child.name === LINK_BASE && isKeptBase(child.xml)),
    ) ?? [];
  if (kept.length === 0) return undefined;
  const values = kept.map(({ name, xml }) => {
    const text = openElement(xml);
    return text ? `<${name}>${xml.slice(text.start.length, -text.end.length)}</${name}>` : '';
  });
  return `${XML_DECL}<Properties xmlns="${EXTENDED_NS}">${values.join('')}</Properties>`;
}

/** §22.2.2.10 — what the addresses of a workbook's links count from. */
const LINK_BASE = 'HyperlinkBase';

/** Whether a base is an address a link may have; one that is blank is none. */
function isKeptBase(xml: string): boolean {
  const base = xml.replace(/<[^>]*>/g, '').trim();
  return base !== '' && !/&(?!amp;)/.test(base) && keptHref(base) !== undefined;
}

/**
 * Whether a part says what the links of its workbook count from, and that is no address
 * a link may have.
 *
 * @param rel The way to a part about the workbook.
 * @returns Whether it does.
 */
export function hasUnkeptBase({ target }: StoredRelationship): boolean {
  if (typeof target === 'string') return false;
  const root = openElement(transitional(new TextDecoder().decode(target.data)));
  const base = root?.children.find(({ name }) => name === LINK_BASE)?.xml;
  return base !== undefined && base.replace(/<[^>]*>/g, '').trim() !== '' && !isKeptBase(base);
}
