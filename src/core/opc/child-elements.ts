// A part's own children as the text they are, to be put into another part.

/** An element inside another's text. */
export interface ElementText {
  /** Its name without the prefix. */
  readonly name: string;
  /** All of it, from its start tag to its end tag. */
  readonly xml: string;
}

/** An element as its tags and what stands between them. */
export interface OpenedElement {
  /** The start tag. */
  readonly start: string;
  readonly end: string;
  /** Its child elements in the order they are written; text between them is left out. */
  readonly children: ReadonlyArray<ElementText>;
}

/**
 * Take an element's text apart into its children's.
 *
 * @param xml A part's text, or an element's.
 * @returns Its root and that one's children; undefined for a text that is not
 *          one well-formed element.
 */
export function openElement(xml: string): OpenedElement | undefined {
  const children: Array<ElementText> = [];
  let start: string | undefined;
  let depth = 0;
  let childAt = 0;
  let childName = '';
  for (let at = xml.indexOf('<'); at >= 0; ) {
    const end = markupEnd(xml, at);
    if (end < 0) return undefined;
    const next = xml[at + 1];
    if (next === '/') {
      depth--;
      if (depth === 1) children.push({ name: childName, xml: xml.slice(childAt, end) });
      if (depth === 0) return { start: start!, end: xml.slice(at, end), children };
    } else if (next !== '!' && next !== '?') {
      const alone = xml[end - 2] === '/';
      const name = localNameAt(xml, at + 1);
      if (depth === 0) {
        start = xml.slice(at, end);
        if (alone) return { start: `${start.slice(0, -2)}>`, end: endTag(start), children };
      } else if (depth === 1) {
        if (alone) children.push({ name, xml: xml.slice(at, end) });
        childAt = at;
        childName = name;
      }
      if (!alone) depth++;
    }
    at = xml.indexOf('<', end);
  }
  return undefined;
}

/**
 * An element's text without its comments.
 *
 * @param xml The text.
 * @returns The rest of it.
 */
export function withoutComments(xml: string): string {
  let out = '';
  let past = 0;
  for (let at = xml.indexOf('<'); at >= 0; ) {
    const end = markupEnd(xml, at);
    if (end < 0) break;
    if (xml.startsWith('<!--', at)) {
      out += xml.slice(past, at);
      past = end;
    }
    at = xml.indexOf('<', end);
  }
  return out + xml.slice(past);
}

const endTag = (start: string): string => `</${/^<([^\s/>]+)/.exec(start)?.[1] ?? ''}>`;

// Past the markup that begins at `at`: a tag's `>` is the first outside its
// attributes' values.
function markupEnd(xml: string, at: number): number {
  const past = (mark: string, from: number): number => {
    const found = xml.indexOf(mark, from);
    return found < 0 ? -1 : found + mark.length;
  };
  if (xml.startsWith('<!--', at)) return past('-->', at + 4);
  if (xml.startsWith('<![CDATA[', at)) return past(']]>', at + 9);
  if (xml.startsWith('<?', at)) return past('?>', at + 2);
  for (let i = at + 1; i < xml.length; i++) {
    const c = xml[i];
    if (c === '>') return i + 1;
    if (c === '"' || c === "'") {
      i = xml.indexOf(c, i + 1);
      if (i < 0) return -1;
    }
  }
  return -1;
}

function localNameAt(xml: string, at: number): string {
  let from = at;
  let to = at;
  for (; to < xml.length; to++) {
    const c = xml[to]!;
    if (c === ':') from = to + 1;
    else if (c === '>' || c === '/' || c === ' ' || c === '\t' || c === '\n' || c === '\r') break;
  }
  return xml.slice(from, to);
}
