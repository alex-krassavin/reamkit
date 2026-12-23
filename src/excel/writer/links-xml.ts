// ECMA-376 Part 1 §18.3.1.47 `<hyperlink>` — where the cells of a written sheet
// lead: to an address, which stands among the sheet's relationships, or to a
// place in the workbook itself.

import type { Sheet, SheetHyperlink } from '@/core/ir/sheet';

import { keptHref } from '@/core/links';
import { parseAreaRef } from '@/excel/defined-name-ref';
import { escapeAttr, rangeRef } from '@/excel/writer/xml';

/**
 * Write a sheet's links, each once. One whose address would run something
 * (`javascript:`), or do nobody here knows what, is not written: its cell keeps its words.
 *
 * @param sheet  The sheet. Its `hyperlinks` have the addresses; what else its
 *               file says of a link (the place in what it leads to, the hint a
 *               pointer shows) is in the grid's.
 * @param relate Gives the id an address goes by in the sheet's relationships.
 * @returns The `<hyperlinks>` element, or nothing, and how many links are left out.
 */
export function hyperlinksXml(
  { hyperlinks, grid }: Sheet,
  relate: (url: string) => string,
): { readonly xml: string; readonly refused: number } {
  let refused = 0;
  const isKept = ({ url }: SheetHyperlink): boolean => {
    if (keptHref(url) !== undefined) return true;
    refused++;
    return false;
  };
  const addresses = [...(hyperlinks ?? [])];
  const links: Array<string> = [];
  const add = (ref: string, attributes: Readonly<Record<string, string | undefined>>): void => {
    const stated = Object.entries(attributes).flatMap(([name, value]) =>
      value === undefined ? [] : [` ${name}="${escapeAttr(value)}"`],
    );
    links.push(`<hyperlink ref="${ref}"${stated.join('')}/>`);
  };
  for (const { ref, relId, location, tooltip, display } of grid.hyperlinks ?? []) {
    const area = parseAreaRef(ref);
    if (!area) continue;
    const at = rangeRef(area);
    // The address of a link the tree no longer has is not written: whoever took
    // it out took it out of `hyperlinks`.
    const own = relId === undefined ? -1 : addresses.findIndex((link) => rangeRef(link.ref) === at);
    const [address] = own < 0 ? [] : addresses.splice(own, 1);
    if (!address && (location === undefined || relId !== undefined)) continue;
    if (address && !isKept(address)) continue;
    add(at, { 'r:id': address && relate(address.url), location, tooltip, display });
  }
  for (const { ref, url } of addresses.filter(isKept)) add(rangeRef(ref), { 'r:id': relate(url) });
  const xml = links.length > 0 ? `<hyperlinks>${links.join('')}</hyperlinks>` : '';
  return { xml, refused };
}
