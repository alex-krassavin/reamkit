// The elements of a part as the file it was read from had them, to stand in the part
// that is written.

import { openElement, transitional, withoutComments } from '@/core/opc';
import { MAIN_NS, R_NS } from '@/excel/writer/xml';

/** The pieces of a part of SpreadsheetML. */
export class StoredElements {
  /** The names its root binds, all but those every written part has. */
  readonly namespaces: string;
  private readonly elements = new Map<string, string>();
  /** The start tag of its root; nothing for one that is not there. */
  readonly start: string;
  private readonly end: string;

  /** @param part The part; undefined for one that is not there, which has no pieces. */
  constructor(part: Uint8Array | undefined) {
    const root = part && openElement(transitional(new TextDecoder().decode(part)));
    const names = root && boundNames(root.start);
    this.namespaces = names ?? '';
    [this.start, this.end] = root && names !== undefined ? [root.start, root.end] : ['', ''];
    for (const { name, xml } of names === undefined ? [] : root!.children) {
      this.elements.set(name, (this.elements.get(name) ?? '') + xml);
    }
  }

  /** The names of its root's own elements, without a prefix. */
  get names(): ReadonlyArray<string> {
    return [...this.elements.keys()];
  }

  /**
   * One of the root's own elements.
   *
   * @param name Its name without a prefix.
   * @returns Its XML; nothing where the part has none.
   */
  element(name: string): string {
    return this.elements.get(name) ?? '';
  }

  /**
   * The part without some of its elements, to be read again.
   *
   * @param names Their names.
   * @returns Its XML; undefined for a part that is not there.
   */
  without(names: ReadonlySet<string>): string | undefined {
    if (this.start === '') return undefined;
    const rest = [...this.elements].filter(([name]) => !names.has(name)).map(([, xml]) => xml);
    return this.start + rest.join('') + this.end;
  }
}

// The names a root binds, for the elements taken from under it. One that calls
// something else by a name the written part has is none to take from.
function boundNames(start: string): string | undefined {
  let bound = '';
  for (const [attribute, prefix, , name] of start.matchAll(
    /\s(?:xmlns(?::([\w.-]+))?|[\w.-]+:Ignorable)\s{0,9}=\s{0,9}(["'])([^"']*)\2/g,
  )) {
    if (!attribute.trimStart().startsWith('xmlns')) bound += attribute;
    else if (prefix === undefined || prefix === 'r') {
      if (name !== (prefix ? R_NS : MAIN_NS)) return undefined;
    } else bound += attribute;
  }
  return bound;
}

/** The elements that go back into a written part, by their names, with their attributes. */
export type Vocabulary = ReadonlyMap<string, ReadonlySet<string>>;

/**
 * Spell a vocabulary out.
 *
 * @param words By the name of an element, the attributes it can have, a space between two.
 * @returns The vocabulary.
 */
export const vocabulary = (words: Readonly<Record<string, string>>): Vocabulary =>
  new Map(Object.entries(words).map(([name, own]) => [name, new Set(own.split(' '))]));

const TAG = /<(\/?)((?:[\w.-]+:)?)([\w.-]+)((?:"[^"<]*"|'[^'<]*'|[^"'<>/])*)(\/?)>/g;
const ATTRIBUTE = /\s([\w.:-]+)\s{0,9}=\s{0,9}("[^"]*"|'[^']*')/g;
/** Names of ISO 29500 Strict that a transitional file has others for (§18.8.4). */
const RENAMED: Readonly<Record<string, string>> = { start: 'left', end: 'right' };

/**
 * An element with nothing in it but what the standard has there. Files not made by a
 * spreadsheet program hold attributes of their own, at which Excel stops.
 *
 * @param xml   The element, with all that is in it.
 * @param known What it may hold. An attribute with a prefix stays: its namespace says
 *              whose it is, and `mc:Ignorable` that it can be passed over.
 * @returns The element; undefined for one that holds an element or a text it cannot,
 *          an extension among them.
 */
export function knownElement(xml: string, known: Vocabulary): string | undefined {
  let out = '';
  let past = 0;
  for (const tag of withoutComments(xml).matchAll(TAG)) {
    const [text, close = '', prefix = '', name = '', said = '', alone = ''] = tag;
    const own = known.get(name);
    if (!own || tag.input.slice(past, tag.index).trim() !== '') return undefined;
    const attributes = [...said.matchAll(ATTRIBUTE)].filter(
      ([, attribute = '']) => attribute.includes(':') || own.has(attribute),
    );
    const stated = attributes.map(([, attribute, value]) => ` ${attribute}=${value}`).join('');
    out += `<${close}${prefix}${RENAMED[name] ?? name}${stated}${alone}>`;
    past = tag.index + text.length;
  }
  return out;
}

/**
 * Give an element attributes in place of those of the same names.
 *
 * @param xml    The element; may be missing.
 * @param values The attributes; an undefined one is taken off.
 * @returns The element with them; nothing for one that is not there.
 */
export function withAttributes(
  xml: string,
  values: Readonly<Record<string, string | number | undefined>>,
): string {
  if (xml === '') return '';
  // A `>` may stand in an attribute as it is.
  const end = /^<(?:[^"'>]|"[^"]*"|'[^']*')*/.exec(xml)?.[0].length ?? 0;
  const names = Object.keys(values).join('|');
  const stated = new RegExp(`\\s(?:${names})\\s{0,9}=\\s{0,9}(?:"[^"]*"|'[^']*')`, 'g');
  const said = Object.entries(values)
    .filter(([, value]) => value !== undefined)
    .map(([name, value]) => ` ${name}="${value}"`)
    .join('');
  const start = xml.slice(0, end).replace(stated, '');
  return start.replace(/^<[^\s/>]+/, (tag) => tag + said) + xml.slice(end);
}

/**
 * §18.2.10 — a list of extensions with those of its own that are known.
 *
 * @param stored The list; may be missing.
 * @param known  The extensions that go back, by their `uri`.
 * @returns The list; nothing where none is left.
 */
export function extensionsXml(stored: string, known: ReadonlySet<string>): string {
  const list = openElement(stored);
  const kept = list?.children.filter(({ xml }) => known.has(extensionOf(xml))) ?? [];
  return kept.length > 0 ? list!.start + kept.map(({ xml }) => xml).join('') + list!.end : '';
}

/** Which extension an element is. */
export const extensionOf = (xml: string): string =>
  /\suri\s{0,9}=\s{0,9}["']([^"']*)/.exec(xml)?.[1] ?? '';
