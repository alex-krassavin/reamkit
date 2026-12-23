/**
 * Whether a drawing, a shape, a picture, a frame or a group says it is not to
 * be shown: Office's Selection Pane hides an object so, and the object stays in
 * the file. DrawingML, VML and the binary formats each have a word for it, and
 * what is hidden is on no page, slide or sheet.
 */

import type { PoNode } from '@/core/po-helpers';
import { poAttr, poChildren, poIsLocal, poTag } from '@/core/po-helpers';

/**
 * [MS-ODRAW] Group Shape Boolean Properties — the property that holds a binary
 * shape's `fHidden`, by its id in the shape's property table.
 */
export const ART_GROUP_SHAPE_BOOLS = 0x03bf;
const F_HIDDEN = 0x00000002;
const F_USE_HIDDEN = 0x00020000;
const F_ALLOW_OVERLAP = 0x00000200;
const F_USE_ALLOW_OVERLAP = 0x02000000;

/**
 * §20.1.2.2.8 `cNvPr@hidden` — "Specifies whether this DrawingML object shall
 * be displayed", false where it is not stated. Every kind of object has the
 * element in a wrapper of its own (`p:nvSpPr`, `xdr:nvPicPr`,
 * `p:nvGrpSpPr`…), but for a shape and a group of a `.docx`, which have it
 * among their children.
 *
 * @param object The shape, picture, connector, frame or group.
 * @returns True where it says it is hidden. What a hidden group holds is hidden
 *          with it, whatever a member says of itself.
 */
export function isHiddenObject(object: PoNode | undefined): boolean {
  for (const child of poChildren(object)) {
    if (poIsLocal(child, 'cNvPr')) return saysHidden(child);
    if (!/^(?:\w+:)?nv[A-Z]\w*Pr$/u.test(poTag(child) ?? '')) continue;
    const named = poChildren(child).find((c) => poIsLocal(c, 'cNvPr'));
    if (named) return saysHidden(named);
  }
  return false;
}

/**
 * Whether an object's own `hidden` attribute is on: a `cNvPr`'s, or the
 * `wp:docPr`'s (§20.4.2.5) that names a whole drawing of a `.docx`.
 *
 * @param properties The element that carries the attribute.
 */
export function saysHidden(properties: PoNode | undefined): boolean {
  const hidden = poAttr(properties, 'hidden');
  return hidden === '1' || hidden === 'true';
}

/**
 * §14.1.2.19 — whether a VML shape's `style` hides it (`visibility:hidden`).
 *
 * @param style The shape's `style` attribute.
 */
export function isHiddenVmlStyle(style: string | undefined): boolean {
  return style !== undefined && /(?:^|;)\s*visibility\s*:\s*hidden/iu.test(style);
}

/**
 * Whether a binary shape's Group Shape Boolean Properties hide it: `fHidden`,
 * which counts where `fUsefHidden` says it is stated.
 *
 * @param bools The property's value; absent where the shape states none.
 */
export function isHiddenArt(bools: number | undefined): boolean {
  return bools !== undefined && (bools & F_USE_HIDDEN) !== 0 && (bools & F_HIDDEN) !== 0;
}

/**
 * Whether the same property says that a drawing may overlap no other:
 * `fAllowOverlap` stated, by `fUsefAllowOverlap`, and off.
 *
 * @param bools The property's value; absent where the shape states none.
 */
export function isKeptApartArt(bools: number | undefined): boolean {
  return (
    bools !== undefined && (bools & F_USE_ALLOW_OVERLAP) !== 0 && (bools & F_ALLOW_OVERLAP) === 0
  );
}
