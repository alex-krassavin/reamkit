// ECMA-376 §20.1.6.9 — the theme part a written `.docx` carries where its
// text goes by the theme's body font alone.

import type { FontFamilyMap } from '@/core/document-model/types';
import { DEFAULT_THEME_PALETTE } from '@/core/drawingml/colors';

/** An attribute's value, escaped. */
function escapeAttr(s: string): string {
  return s.replaceAll('&', '&amp;').replaceAll('<', '&lt;').replaceAll('"', '&quot;');
}

/** Where the part goes, and what the package says it is. */
export const THEME_PART = 'word/theme/theme1.xml';
export const THEME_CONTENT_TYPE = 'application/vnd.openxmlformats-officedocument.theme+xml';
export const REL_THEME =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme';

const SOLID = '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>';
const EFFECT = '<a:effectStyle><a:effectLst/></a:effectStyle>';

/**
 * A theme naming the font a package without `w:rPrDefault` is set in (§17.7.5,
 * see `StyleSheet.wordTemplate`): Word takes the theme's minor font there, and
 * its own Aptos where the package has no theme. The colours are the ones a
 * reader takes without one, and the three line widths are Office's.
 *
 * @param fonts The template's faces, by script.
 * @returns The part's XML.
 */
export function themeXml(fonts: FontFamilyMap): string {
  const colors = [...DEFAULT_THEME_PALETTE]
    .map(([slot, hex]) => `<a:${slot}><a:srgbClr val="${hex}"/></a:${slot}>`)
    .join('');
  const faces =
    `<a:latin typeface="${escapeAttr(fonts.ascii ?? '')}"/>` +
    `<a:ea typeface="${escapeAttr(fonts.eastAsia ?? '')}"/>` +
    `<a:cs typeface="${escapeAttr(fonts.cs ?? '')}"/>`;
  const lines = [6350, 12700, 19050].map((w) => `<a:ln w="${String(w)}">${SOLID}</a:ln>`).join('');
  return (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Office Theme">' +
    `<a:themeElements><a:clrScheme name="Office">${colors}</a:clrScheme>` +
    `<a:fontScheme name="Office"><a:majorFont>${faces}</a:majorFont>` +
    `<a:minorFont>${faces}</a:minorFont></a:fontScheme>` +
    `<a:fmtScheme name="Office"><a:fillStyleLst>${SOLID.repeat(3)}</a:fillStyleLst>` +
    `<a:lnStyleLst>${lines}</a:lnStyleLst>` +
    `<a:effectStyleLst>${EFFECT.repeat(3)}</a:effectStyleLst>` +
    `<a:bgFillStyleLst>${SOLID.repeat(3)}</a:bgFillStyleLst></a:fmtScheme>` +
    '</a:themeElements></a:theme>'
  );
}
