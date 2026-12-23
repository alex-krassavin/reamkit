// What a sheet's drawing says that the tree has no place for: no page shows it, and
// a workbook written from the tree lacks it.

import type { PoNode } from '@/core/po-helpers';

import { isHiddenObject } from '@/core/drawingml/hidden-object';
import { poChildren, poIsLocal, poTag } from '@/core/po-helpers';
import { parseXml } from '@/core/opc/part-xml';
import { isSheetAnchor } from '@/excel/sheet-drawing';

const SAID: ReadonlyArray<readonly [RegExp, string]> = [
  [/\smacro="[^"]/, 'the macros its drawings run'],
  [/\stextlink="[^"]/, 'the links of shapes to the cells whose text they show'],
  [/<a:(?:stCxn|endCxn)\s/, 'the shapes its connectors hold on to'],
  [/<dgm:relIds\s/, 'the data of its diagrams'],
  [
    /<xdr:nvGrpSpPr>\s*<xdr:cNvPr\s(?:[^>]*\s(?:descr|title)="[^"]|[^>]*[^/]>\s*<a:hlinkClick\s)/,
    'the descriptions and the links of its groups of drawings',
  ],
];

/**
 * What of a drawing the tree lacks.
 *
 * @param drawingXml The bytes of the drawing's part.
 * @returns It in the words that a written workbook says it lacks it by (see
 *          `SheetDoc.unread`).
 */
export function leftOfDrawing(drawingXml: Uint8Array): Array<string> {
  const xml = new TextDecoder().decode(drawingXml);
  const left = SAID.flatMap(([says, what]) => (says.test(xml) ? [what] : []));
  if (/\shidden="(?:1|true)"/.test(xml) && hidesOne(drawingXml)) left.push('hidden drawings');
  return left;
}

// Whether an object is there and not to be shown. One that stands for a control in a
// newer Excel is left out: it is no drawing of the author's.
function hidesOne(drawingXml: Uint8Array): boolean {
  const wsDr = parseXml(drawingXml).find((n) => poIsLocal(n, 'wsDr'));
  const isHidden = (node: PoNode): boolean =>
    isHiddenObject(node) ||
    (poIsLocal(node, 'grpSp') && poChildren(node).some((held) => poTag(held) && isHidden(held)));
  return poChildren(wsDr)
    .filter(isSheetAnchor)
    .some((anchor) => poChildren(anchor).some((held) => poTag(held) && isHidden(held)));
}
