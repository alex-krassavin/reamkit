// The links on the words of a slide's or a sheet's shape, `a:hlinkClick` and
// `a:hlinkMouseOver`: where they lead and what they make of the words' look.

import type { RunProperties } from '@/core/document-model';
import type { ColorResolver } from '@/core/drawingml/colors';
import type { PoNode } from '@/core/po-helpers';
import { poAttr, poChildren, poFindDescendant, poIs } from '@/core/po-helpers';
import { settleRunProps } from '@/pptx/sp-helpers';

/** A link on words. */
export interface TextLink {
  /** Its external URL; a jump inside the deck, a macro or a dead one has none. */
  readonly href?: string;
  /** Whether the words keep their colour: `ahyp:hlinkClr` of `tx` ([MS-ODRAWXML] ST_HyperlinkColor). */
  readonly ownColor: boolean;
  /** Whether the run itself says `u="none"`. */
  readonly saysUnruled: boolean;
}

/**
 * The link of a run.
 *
 * @param rPr     The run's `a:rPr`.
 * @param resolve A relationship id → the external URL it names; `undefined` where
 *                the part's relationships are not known.
 * @returns The link, or `undefined` for a run with none, or with one that names
 *          neither a target nor an action, which is none to LibreOffice either.
 */
export function textLinkOf(
  rPr: PoNode | undefined,
  resolve: ((relId: string) => string | undefined) | undefined,
): TextLink | undefined {
  const links = (rPr ? poChildren(rPr) : []).filter(
    (c) => poIs(c, 'a:hlinkClick') || poIs(c, 'a:hlinkMouseOver'),
  );
  const urlOf = (link: PoNode | undefined): string | undefined => {
    const id = link && poAttr(link, 'id'); // r:id
    return id ? resolve?.(id) : undefined;
  };
  const leads = links.some((l) => poAttr(l, 'action') || urlOf(l) || (!resolve && poAttr(l, 'id')));
  if (!rPr || !leads) return undefined;
  const click = links.find((c) => poIs(c, 'a:hlinkClick'));
  const href = urlOf(click);
  const colored = click && poFindDescendant(click, 'ahyp:hlinkClr');
  return {
    ...(href ? { href } : {}),
    ownColor: colored !== undefined && poAttr(colored, 'val') === 'tx',
    saysUnruled: poAttr(rPr, 'u') === 'none',
  };
}

/**
 * The look of linked words. PowerPoint gives them the theme's link colour, over
 * one the run states, and a line under them, which nothing takes away; its
 * thumbnails in tdf148966.pptx, tdf54037.pptx and tdf137367.pptx. The colour
 * stands for the whole fill but for how far the page shows through it, as in
 * LibreOffice, not seen in PowerPoint.
 *
 * @param props  The run's properties, every layer laid.
 * @param link   Its link.
 * @param colors The colours the names of a scheme stand for.
 * @returns The properties the words are drawn with.
 */
export function linkedLook(
  props: RunProperties,
  link: TextLink,
  colors: ColorResolver,
): RunProperties {
  const colorHex = link.ownColor ? undefined : colors({ scheme: 'hlink' });
  const { textGradient: _sweep, textAlpha, ...unpainted } = props;
  const painted: RunProperties =
    colorHex === undefined
      ? props
      : { ...unpainted, ...(textAlpha ? { textAlpha } : {}), colorHex };
  const ruled = props.underline !== undefined && props.underline !== 'none';
  const out = settleRunProps(ruled ? painted : { ...painted, underline: 'single' });
  if (!link.saysUnruled) return out;
  const { textAlpha: seen = 1 } = out;
  return { ...out, plainColor: { textAlpha: seen, ...out.plainColor, underline: 'none' } };
}
