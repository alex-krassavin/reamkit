// PowerPoint's own text styles — what a deck that states none is written in.
//
// The deck's `p:defaultTextStyle` and each family of a master's `p:txStyles`
// (`p:titleStyle`, `p:bodyStyle`, `p:otherStyle`) are optional, and where one
// is MISSING PowerPoint does not read nothing: it reads its own, the very ones
// it writes into the deck when it saves it. LibreOffice wrote neither in 2012
// (ececapstonespring2012, and some forty more decks of the corpus), and
// PowerPoint sets such a deck's text box at its second level 36 pt in, a body
// placeholder's first level in 28 pt behind a bullet and its second 54 pt in
// at 24 pt, and a title in the theme's major face at 44 pt (probes i8d, i8f).
// A family a master leaves out is PowerPoint's own even where the master
// states the others (i8e).
//
// A style that IS there is read as it stands: a level or a property it leaves
// out is nothing, over the 18 pt floor, and not filled in from these (i8c, and
// i8e's title, which stays 18 pt under a title style that only centres it).
//
// The definitions are the ones PowerPoint wrote saving those probes, less the
// language tag.

import type { PoNode } from '@/core/po-helpers';
import { poIs } from '@/core/po-helpers';

/** The four styles a deck may leave out, by the element that would state them. */
export type TextStyleTag = 'p:defaultTextStyle' | 'p:titleStyle' | 'p:bodyStyle' | 'p:otherStyle';

const LEVELS = [1, 2, 3, 4, 5, 6, 7, 8, 9] as const;
const EMU_PER_HALF_INCH = 457200;
const LEVEL_ATTRS = 'defTabSz="914400" rtl="0" eaLnBrk="1" latinLnBrk="0" hangingPunct="1"';

// A level's runs: tx1, in the theme's minor (or major) faces.
const run = (sz: number, face: 'mn' | 'mj'): string =>
  `<a:defRPr sz="${String(sz)}" kern="1200"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill>` +
  `<a:latin typeface="+${face}-lt"/><a:ea typeface="+${face}-ea"/><a:cs typeface="+${face}-cs"/></a:defRPr>`;

// The deck default and otherStyle: 18 pt at every level, each half an inch
// further in than the one before, no bullet.
const plain = (tag: TextStyleTag): string =>
  `<${tag}>` +
  LEVELS.map(
    (n) =>
      `<a:lvl${String(n)}pPr marL="${String((n - 1) * EMU_PER_HALF_INCH)}" algn="l" ${LEVEL_ATTRS}>` +
      `${run(1800, 'mn')}</a:lvl${String(n)}pPr>`,
  ).join('') +
  `</${tag}>`;

const BODY_SIZES = [2800, 2400, 2000, 1800, 1800, 1800, 1800, 1800, 1800] as const;

// bodyStyle: a bullet hanging a quarter inch, each level half an inch further
// in; lines at 90 %, 10 pt before the first level and 5 pt before the rest.
const BODY =
  '<p:bodyStyle>' +
  LEVELS.map(
    (n) =>
      `<a:lvl${String(n)}pPr marL="${String(228600 + (n - 1) * EMU_PER_HALF_INCH)}" indent="-228600" algn="l" ${LEVEL_ATTRS}>` +
      `<a:lnSpc><a:spcPct val="90000"/></a:lnSpc><a:spcBef><a:spcPts val="${n === 1 ? '1000' : '500'}"/></a:spcBef>` +
      '<a:buFont typeface="Arial" panose="020B0604020202020204" pitchFamily="34" charset="0"/><a:buChar char="•"/>' +
      `${run(BODY_SIZES[n - 1] ?? 1800, 'mn')}</a:lvl${String(n)}pPr>`,
  ).join('') +
  '</p:bodyStyle>';

// titleStyle states its first level only: 44 pt in the major face, lines at
// 90 %, no bullet.
const TITLE =
  `<p:titleStyle><a:lvl1pPr algn="l" ${LEVEL_ATTRS}>` +
  '<a:lnSpc><a:spcPct val="90000"/></a:lnSpc><a:spcBef><a:spcPct val="0"/></a:spcBef><a:buNone/>' +
  `${run(4400, 'mj')}</a:lvl1pPr></p:titleStyle>`;

const XML: Readonly<Record<TextStyleTag, string>> = {
  'p:defaultTextStyle': plain('p:defaultTextStyle'),
  'p:titleStyle': TITLE,
  'p:bodyStyle': BODY,
  'p:otherStyle': plain('p:otherStyle'),
};

// Parsed on first use and kept: every slide of such a deck asks again.
const parsed = new Map<TextStyleTag, PoNode | undefined>();

/**
 * PowerPoint's own definition of a text style a deck leaves out: what it
 * writes, and draws in, where the presentation states no
 * `p:defaultTextStyle` or a master's `p:txStyles` no such family.
 *
 * @param tag   The style's element: `p:defaultTextStyle`, or a `p:txStyles` family.
 * @param parse The module's XML reader, injected so this file needs none.
 * @returns The style's element, in the vocabulary a deck would write it in.
 */
export function powerPointTextStyle(
  tag: TextStyleTag,
  parse: (xml: string) => ReadonlyArray<PoNode>,
): PoNode | undefined {
  if (parsed.has(tag)) return parsed.get(tag);
  const style = parse(XML[tag]).find((n) => poIs(n, tag));
  parsed.set(tag, style);
  return style;
}
