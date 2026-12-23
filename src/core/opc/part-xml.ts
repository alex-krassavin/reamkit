/**
 * A part's bytes as the tree the drawing readers walk.
 *
 * Slides, the drawings of a sheet and the shapes over a chart are all read in
 * document order, elements and text alike, which is how fast-xml-parser's
 * `preserveOrder` gives them.
 */

import { XMLParser } from 'fast-xml-parser';
import type { PoNode } from '@/core/po-helpers';
import { resolveAlternateContent } from '@/core/opc/alternate-content';

const decoder = new TextDecoder();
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
  // The parser's runaway-nesting guard defaults to 100 tags, which a slide of
  // nested groups reaches (see word/document-parser).
  maxNestedTags: 1000,
  preserveOrder: true,
  parseAttributeValue: false,
  parseTagValue: false,
  trimValues: false,
});

/**
 * Parse an OOXML part's bytes into preserve-order {@link PoNode} roots with the
 * module's {@link XMLParser} (attributes kept, values not coerced, whitespace
 * preserved).
 *
 * ISO/IEC 29500-3 §10.2 — `mc:AlternateContent` is resolved first, to the
 * `mc:Fallback` a reader takes when it implements none of the namespaces the
 * choices require. A deck writes the same shape twice this way, and reading the
 * CHOICE means reading markup written for someone else: tdf143222's whole slide
 * is an embedded worksheet whose preview picture lives in the fallback alone,
 * and the choice — written for VML — carries no picture at all, so the slide
 * came out blank. 82 of the corpus's decks carry such a block.
 */
export function parseXml(data: Uint8Array): Array<PoNode> {
  return parser.parse(resolveAlternateContent(decoder.decode(data))) as Array<PoNode>;
}
