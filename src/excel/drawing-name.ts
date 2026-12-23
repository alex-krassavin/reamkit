// §20.1.2.2.8 `cNvPr` — what a drawing on a sheet says of itself beside its name:
// its content in words, and where a click on it leads.

import type { LinkTarget } from '@/core/document-model';
import type { Relationship } from '@/core/opc';
import type { PoNode } from '@/core/po-helpers';

import { poAttr, poChildren, poIsLocal, poTag } from '@/core/po-helpers';

/** What a drawing says of itself. */
export interface DrawingName {
  /** `@descr`, else `@title`: what it shows, in words. */
  readonly altText?: string;
  /**
   * §21.1.2.3.5 `a:hlinkClick` — where a click on it leads: an address, or as
   * `anchor` a place in the workbook (`Sheet2!A1`).
   */
  readonly link?: LinkTarget;
}

/**
 * Read what a drawing says of itself.
 *
 * @param drawing       The picture, the shape or the connector.
 * @param relationships Those of the part it stands in.
 * @returns What there is of it, ready to spread.
 */
export function drawingName(
  drawing: PoNode | undefined,
  relationships: ReadonlyArray<Relationship>,
): DrawingName {
  const nv = poChildren(drawing).find((c) => /(?:^|:)nv[A-Z]\w*Pr$/.test(poTag(c) ?? ''));
  const name = poChildren(nv).find((c) => poIsLocal(c, 'cNvPr'));
  if (!name) return {};
  const altText = (poAttr(name, 'descr') || poAttr(name, 'title'))?.trim();
  const click = poChildren(name).find((c) => poIsLocal(c, 'hlinkClick'));
  const id = click && poAttr(click, 'id');
  const rel = relationships.find((r) => r.id === id);
  const link = rel && targetOf(rel);
  return { ...(altText ? { altText } : {}), ...(link ? { link } : {}) };
}

// Excel leads to a place in the workbook by `#Sheet2!A1`, whatever it says of the mode.
function targetOf({ target, targetMode }: Relationship): LinkTarget | undefined {
  if (target.startsWith('#')) return target.length > 1 ? { anchor: target.slice(1) } : undefined;
  return targetMode === 'External' && target !== '' ? { href: target } : undefined;
}

/**
 * What a page has of it: a place in the workbook is none there.
 *
 * @param drawing The drawing, as a sheet has it.
 * @returns Its description and its link to an address, ready to spread.
 */
export const nameOnPage = ({ altText, link }: DrawingName): DrawingName => ({
  ...(altText !== undefined ? { altText } : {}),
  ...(link?.href !== undefined ? { link: { href: link.href } } : {}),
});
