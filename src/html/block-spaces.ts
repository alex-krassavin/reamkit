// The spaces between blocks of HTML that the page leaves out.

import type { BodyElement, ParagraphProperties } from '@/core/document-model/types';
import type { SpacedParagraph } from '@/core/style-cascade/paragraph-spaces';
import { pt } from '@/core/ir/units';
import { EMPTY_STYLE_SHEET, resolveParagraphProperties } from '@/core/style-cascade';
import { droppedSpaces } from '@/core/style-cascade/paragraph-spaces';

/** The same block without the space before it, or after it, where it is a paragraph. */
export function withoutSpace(el: BodyElement, side: 'before' | 'after'): BodyElement {
  if (el.kind !== 'paragraph') return el;
  const { paragraph } = el;
  return { ...el, paragraph: { ...paragraph, properties: bare(paragraph.properties, side) } };
}

function bare(p: ParagraphProperties, side: 'before' | 'after'): ParagraphProperties {
  if (side === 'before') {
    const { spacingBeforeAuto: _auto, spacingBeforeLines: _lines, ...rest } = p;
    return { ...rest, spacingBefore: pt(0) };
  }
  const { spacingAfterAuto: _auto, spacingAfterLines: _lines, ...rest } = p;
  return { ...rest, spacingAfter: pt(0) };
}

/** Whether a block may have a space that is left out. */
function mayDrop(el: BodyElement): boolean {
  if (el.kind !== 'paragraph') return false;
  const { contextualSpacing, spacingBeforeAuto, spacingAfterAuto } = el.paragraph.properties;
  return contextualSpacing === true || Boolean(spacingBeforeAuto ?? spacingAfterAuto);
}

const spacedOf = (el: BodyElement | undefined): SpacedParagraph | undefined => {
  if (el?.kind !== 'paragraph') return undefined;
  const { properties } = el.paragraph;
  return {
    resolved: resolveParagraphProperties(properties, EMPTY_STYLE_SHEET),
    styleId: properties.styleId,
  };
};

/**
 * The blocks of one story, less the spaces the page does not give them (styled-layout's rules, Word's):
 * those between two paragraphs of one style, where one of them asks (§17.3.1.9), and an automatic one
 * (§17.3.1.1, §17.3.1.3) between two items of one list, over the first paragraph of the document or a
 * cell, and under a cell's last, unless that is a list's item.
 *
 * @param content The blocks in order.
 * @param story   What they stand in.
 * @returns As many blocks, in the same order.
 */
export function withPageSpaces(
  content: ReadonlyArray<BodyElement>,
  story: 'document' | 'cell' | 'other',
): ReadonlyArray<BodyElement> {
  if (!content.some(mayDrop)) return content;
  const spaced = content.map(spacedOf);
  const between = spaced.map((above, i) => {
    const below = spaced[i + 1];
    return above && below ? droppedSpaces(above, below, false) : undefined;
  });
  const last = content.length - 1;
  return content.map((el, i) => {
    const { spacingBeforeAuto, spacingAfterAuto, numbering } = spaced[i]?.resolved ?? {};
    const opens = i === 0 && story !== 'other' && spacingBeforeAuto !== undefined;
    const closes = i === last && story === 'cell' && spacingAfterAuto !== undefined && !numbering;
    const under = opens || between[i - 1]?.before === true ? withoutSpace(el, 'before') : el;
    return closes || between[i]?.after === true ? withoutSpace(under, 'after') : under;
  });
}
