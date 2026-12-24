// ECMA-376 Part 1 §18.8 — xl/styles.xml.
//
// xlsx separates style attributes (fonts, fills, borders, numFmts) from
// "cell formats" (cellXfs). A cell carries an s="N" attribute that indexes
// into cellXfs. Each cellXf references font/fill/border/numFmt indices and
// optionally bundles its own alignment.
//
// We extract only what the renderer currently uses:
//   - fonts: size, bold, italic, color, name
//   - fills: solid foreground color (gray125/etc. ignored)
//   - cellXfs: numFmtId, fontId, fillId, alignment, applyXxx flags
//   - numFmts: custom format codes keyed by numFmtId
// Borders are deferred — the table renderer uses table-level borders.

import { XMLParser } from 'fast-xml-parser';

import type {
  Dxf,
  TableStyleElementType,
  XlsxBorder,
  XlsxBorderEdge,
  XlsxBorderStyleName,
  XlsxCellAlignment,
  XlsxCellStyle,
  XlsxCellXf,
  XlsxFill,
  XlsxFont,
  XlsxHorizontalAlign,
  XlsxStyles,
  XlsxTableStyle,
  XlsxVerticalAlign,
} from '@/core/spreadsheet-model';
import type { Underlined } from '@/excel/underline';
import { resolveAlternateContent } from '@/core/opc/alternate-content';
import { resolveInternalEntities } from '@/core/opc/xml-entities';

import { INDEXED_COLORS } from '@/core/indexed-colors';
import { applyTint } from '@/excel/tint';
import { underlineNamed } from '@/excel/underline';
import { decodeXstring } from '@/excel/escaped-text';

export { INDEXED_COLORS };

const decoder = new TextDecoder('utf-8');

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
  textNodeName: '#text',
  parseAttributeValue: false,
  parseTagValue: false,
  trimValues: false,
  // Tolerate an explicit `x:` namespace prefix (<x:styleSheet>, <x:fonts>, …)
  // used by some producers — see workbook-parser.ts.
  removeNSPrefix: true,
});

// The font/fill/border/xf/styles model types now live in
// @/core/spreadsheet-model; this parser imports them above and produces them.

/** The empty style table, returned for a workbook with no (or a malformed) `styles.xml`. */
export const EMPTY_XLSX_STYLES: XlsxStyles = {
  numFmts: new Map(),
  fonts: [],
  fills: [],
  borders: [],
  cellXfs: [],
};

/** A workbook theme's colour scheme, slot name → RRGGBB (see `parseTheme`). */
export type ThemePalette = ReadonlyMap<string, string>;

/**
 * Everything a `<color>` in this workbook can point AT: the theme's scheme
 * (§18.8.3 `theme`) and the legacy palette (§18.8.27 `indexed`), which the
 * workbook may replace with one of its own.
 */
export interface WorkbookColors {
  readonly theme?: ThemePalette;
  readonly indexed: ReadonlyArray<string>;
}

/** The colours of a workbook without a theme or a palette of its own. */
export const DEFAULT_WORKBOOK_COLORS: WorkbookColors = { indexed: INDEXED_COLORS };

/**
 * What a colour outside the style table can point at: a run's of a text, a note's, a rule's.
 *
 * @param theme  The workbook's theme colours.
 * @param styles Its style table, which may have indexed colours of its own.
 * @returns The colours.
 */
export const workbookColorsOf = (
  theme: ThemePalette,
  styles: Pick<XlsxStyles, 'palette'> | undefined,
): WorkbookColors => ({ theme, indexed: styles?.palette ?? DEFAULT_WORKBOOK_COLORS.indexed });

/**
 * Parse `xl/styles.xml` (§18.8) into the {@link XlsxStyles} table the renderer
 * consumes: custom number formats, fonts, fills, borders, the cell formats
 * (`cellXfs` — each indexing font/fill/border/numFmt + optional alignment) and the
 * differential formats (`dxfs`) conditional formatting applies. Returns
 * {@link EMPTY_XLSX_STYLES} when the root is absent or malformed.
 *
 * @param theme The workbook's theme palette, resolving `<color theme="N">`.
 *              Without it those colours are dropped, and a sheet styled from the
 *              theme loses every fill and font colour it has.
 */
export function parseXlsxStyles(data: Uint8Array, theme?: ThemePalette): XlsxStyles {
  const xml = resolveAlternateContent(resolveInternalEntities(decoder.decode(data)));
  const tree = parser.parse(xml) as Record<string, unknown>;
  const root = asObject(tree['styleSheet']);
  if (!root) return EMPTY_XLSX_STYLES;

  const colors: WorkbookColors = {
    ...(theme ? { theme } : {}),
    indexed: parseIndexedColors(root),
  };
  const dxfs = parseDxfs(root, colors);
  const tableStyles = parseTableStyles(root);
  return {
    numFmts: parseNumFmts(root),
    fonts: parseFonts(root, colors),
    fills: parseFills(root, colors),
    borders: parseBorders(root, colors),
    ...parseCellFormats(root),
    ...(dxfs.length > 0 ? { dxfs } : {}),
    ...(tableStyles.size > 0 ? { tableStyles } : {}),
    ...(colors.indexed === INDEXED_COLORS ? {} : { palette: colors.indexed }),
  };
}

const TABLE_STYLE_TYPES: ReadonlySet<string> = new Set<TableStyleElementType>([
  'wholeTable',
  'firstColumnStripe',
  'secondColumnStripe',
  'firstRowStripe',
  'secondRowStripe',
  'lastColumn',
  'firstColumn',
  'headerRow',
  'totalRow',
  'firstHeaderCell',
  'lastHeaderCell',
  'firstTotalCell',
  'lastTotalCell',
]);

// §18.8.42 <tableStyles> — the table styles the workbook defines itself: each
// region names a dxf (zero-based) in the workbook's <dxfs>. A PivotTable
// style's regions that a table has no use for are left out.
function parseTableStyles(root: Record<string, unknown>): Map<string, XlsxTableStyle> {
  const out = new Map<string, XlsxTableStyle>();
  for (const raw of asArray(asObject(root['tableStyles'])?.['tableStyle'])) {
    const style = asObject(raw);
    const name = style ? strAttr(style, 'name') : undefined;
    if (!style || name === undefined) continue;
    const elements: Array<XlsxTableStyle['elements'][number]> = [];
    for (const el of asArray(style['tableStyleElement'])) {
      const node = asObject(el);
      const type = node ? strAttr(node, 'type') : undefined;
      const dxfId = node ? numAttr(node, 'dxfId') : undefined;
      if (!node || type === undefined || !TABLE_STYLE_TYPES.has(type) || dxfId === undefined) {
        continue;
      }
      const size = numAttr(node, 'size');
      elements.push({
        type: type as TableStyleElementType,
        dxfId,
        ...(size !== undefined && size > 1 ? { size } : {}),
      });
    }
    out.set(name, { elements });
  }
  return out;
}

// §18.8.10 <dxfs> — differential formats a conditional-format rule applies on
// match. We read the font (bold/italic/color) and fill (solid highlight); a dxf
// fill's solid colour conventionally rides <bgColor> (Excel quirk).
function parseDxfs(root: Record<string, unknown>, colors: WorkbookColors): Array<Dxf> {
  const node = asObject(root['dxfs']);
  if (!node) return [];
  return asArray(node['dxf']).map((item) => parseDxf(item, colors));
}

/**
 * Read one §18.8.14 `<dxf>` — the differential format a conditional-format rule
 * applies on match. Exported because the 2009 extension writes its dxf INSIDE
 * the rule (`<x14:dxf>`) rather than into the workbook's `<dxfs>` table, and
 * the sheet reader has to resolve it there.
 *
 * @param item   The `<dxf>` node, as parsed.
 * @param colors The workbook palette, resolving theme and indexed colours.
 * @returns The format; empty when the node states nothing.
 */
export function parseDxf(item: unknown, colors: WorkbookColors): Dxf {
  {
    const obj = asObject(item);
    if (!obj) {
      return {};
    }
    const dxf: Mutable<Dxf> = {};
    const fontObj = asObject(obj['font']);
    if (fontObj) {
      const font: Mutable<XlsxFont> = {};
      if (hasChild(fontObj, 'b')) font.bold = childToggle(fontObj, 'b');
      if (hasChild(fontObj, 'i')) font.italic = childToggle(fontObj, 'i');
      if (hasChild(fontObj, 'strike')) font.strike = childToggle(fontObj, 'strike');
      if (hasChild(fontObj, 'u')) Object.assign(font, childUnderline(fontObj));
      const colorHex = colorOf(asObject(fontObj['color']), colors);
      if (colorHex) font.colorHex = colorHex;
      if (Object.keys(font).length > 0) dxf.font = font;
    }
    const pf = asObject(asObject(obj['fill'])?.['patternFill']);
    if (pf) {
      const fill: Mutable<XlsxFill> = {};
      const pt = strAttr(pf, 'patternType');
      if (pt) fill.patternType = pt;
      const fg = colorOf(asObject(pf['fgColor']), colors);
      const bg = colorOf(asObject(pf['bgColor']), colors);
      if (fg) fill.fgColorHex = fg;
      if (bg) fill.bgColorHex = bg;
      if (Object.keys(fill).length > 0) dxf.fill = fill;
    }
    // §18.8.9 — a dxf may format with nothing but an edge. Reading only font
    // and fill made such a rule a no-op: tdf171828.xlsx rules the boundary
    // under every year with one, and six of its twelve dxfs are border-only.
    // §18.8.9 — a dxf may carry a number format, which changes what the cell
    // SAYS and not just how it looks.
    const numFmtObj = asObject(obj['numFmt']);
    const code = numFmtObj ? formatCodeOf(numFmtObj) : undefined;
    if (code !== undefined && code.length > 0) dxf.numberFormat = code;
    const borderObj = asObject(obj['border']);
    if (borderObj) {
      const border: Mutable<XlsxBorder> = {};
      // …and the lines between the cells it covers, which a table style uses.
      for (const side of ['top', 'right', 'bottom', 'left', 'vertical', 'horizontal'] as const) {
        const edge = parseBorderEdge(borderSide(borderObj, side), colors);
        if (edge) border[side] = edge;
      }
      if (Object.keys(border).length > 0) dxf.border = border;
    }
    return dxf;
  }
}

const VALID_BORDER_STYLES: ReadonlySet<XlsxBorderStyleName> = new Set([
  'none',
  'thin',
  'medium',
  'thick',
  'hair',
  'dashed',
  'dotted',
  'double',
  'mediumDashed',
  'dashDot',
  'mediumDashDot',
  'dashDotDot',
  'mediumDashDotDot',
  'slantDashDot',
]);

function parseBorders(root: Record<string, unknown>, colors: WorkbookColors): Array<XlsxBorder> {
  const node = asObject(root['borders']);
  if (!node) return [];
  const out: Array<XlsxBorder> = [];
  for (const item of asArray(node['border'])) {
    const obj = asObject(item);
    if (!obj) {
      out.push({});
      continue;
    }
    const border: Mutable<XlsxBorder> = {};
    const top = parseBorderEdge(asObject(obj['top']), colors);
    const right = parseBorderEdge(borderSide(obj, 'right'), colors);
    const bottom = parseBorderEdge(asObject(obj['bottom']), colors);
    const left = parseBorderEdge(borderSide(obj, 'left'), colors);
    if (top) border.top = top;
    if (right) border.right = right;
    if (bottom) border.bottom = bottom;
    if (left) border.left = left;
    // §18.8.4 diagonal stroke + which corners it spans (E-SHEET W6).
    const diagonal = parseBorderEdge(asObject(obj['diagonal']), colors);
    if (diagonal) {
      border.diagonal = diagonal;
      if (boolAttr(obj, 'diagonalUp')) border.diagonalUp = true;
      if (boolAttr(obj, 'diagonalDown')) border.diagonalDown = true;
    }
    out.push(border);
  }
  return out;
}

// §18.8.4 — a Strict workbook says `start` and `end` for `left` and `right`.
const STRICT_SIDES: Readonly<Record<string, string>> = { left: 'start', right: 'end' };

const borderSide = (
  border: Record<string, unknown>,
  side: string,
): Record<string, unknown> | undefined =>
  asObject(border[side]) ?? asObject(border[STRICT_SIDES[side] ?? side]);

function parseBorderEdge(
  node: Record<string, unknown> | undefined,
  colors: WorkbookColors,
): XlsxBorderEdge | undefined {
  if (!node) return undefined;
  const styleRaw = strAttr(node, 'style');
  if (!styleRaw) return undefined;
  if (!VALID_BORDER_STYLES.has(styleRaw as XlsxBorderStyleName)) return undefined;
  const colorHex = colorOf(asObject(node['color']), colors);
  const edge: Mutable<XlsxBorderEdge> = { style: styleRaw as XlsxBorderStyleName };
  if (colorHex) edge.colorHex = colorHex;
  return edge;
}

function parseNumFmts(root: Record<string, unknown>): Map<number, string> {
  const result = new Map<number, string>();
  const node = asObject(root['numFmts']);
  if (!node) return result;
  for (const item of asArray(node['numFmt'])) {
    const obj = asObject(item);
    if (!obj) continue;
    const id = numAttr(obj, 'numFmtId');
    const code = formatCodeOf(obj);
    if (id !== undefined && code !== undefined) result.set(id, code);
  }
  return result;
}

/**
 * A numFmt's code: its `x16r2:formatCode16` where it has one, else its
 * `formatCode`. Excel writes the second for readers that know no locale tag
 * (`[$]ggge"年"…` beside `[$-ja-JP-x-gannen]ggge"年"…` in tdf161301.xlsx)
 * and reads the first: our probe erafc1, that pair, showed 令和元年5月1日 and
 * 令和6年5月28日 in Excel for Mac, where the formatCode alone reads 2019年….
 */
function formatCodeOf(numFmt: Record<string, unknown>): string | undefined {
  const tagged = strAttr(numFmt, 'formatCode16');
  return tagged !== undefined && tagged.length > 0 ? tagged : strAttr(numFmt, 'formatCode');
}

function parseFonts(root: Record<string, unknown>, colors: WorkbookColors): Array<XlsxFont> {
  const node = asObject(root['fonts']);
  if (!node) return [];
  const out: Array<XlsxFont> = [];
  for (const item of asArray(node['font'])) {
    // An empty element (`<font/>`, `<fill/>`, `<xf/>`) parses to a string, not
    // an object — but it still OCCUPIES ITS INDEX. Skipping it shifts every
    // later entry down one, and the ids in cellXfs then point at the wrong
    // record: tdf122336.xlsx writes `<font/><font><b/></font>`, so its bold
    // font landed at 0, `fontId="1"` resolved to nothing, and the header row
    // came out in the body weight.
    const obj = asObject(item);
    if (!obj) {
      out.push({});
      continue;
    }
    const font: Mutable<XlsxFont> = {};
    const sz = childValAttr(obj, 'sz');
    if (sz !== undefined) {
      const n = Number(sz);
      if (Number.isFinite(n)) font.sizePt = n;
    }
    if (hasChild(obj, 'b')) font.bold = childToggle(obj, 'b');
    if (hasChild(obj, 'i')) font.italic = childToggle(obj, 'i');
    if (hasChild(obj, 'u')) Object.assign(font, childUnderline(obj));
    // §18.8.37 `<strike/>` — a CT_BooleanProperty beside `b` and `i`, and the
    // one of the three we never read. 48962.xlsx strikes a whole cancelled row
    // (its text, its status, its priority and its date) and we drew all four
    // plain.
    if (hasChild(obj, 'strike')) font.strike = childToggle(obj, 'strike');
    const vert = childValAttr(obj, 'vertAlign');
    if (vert === 'superscript' || vert === 'subscript') font.vertAlign = vert;
    const colorNode = asObject(obj['color']);
    const colorRgb = colorOf(colorNode, colors);
    if (colorRgb) font.colorHex = colorRgb;
    const colorRef = colorNode ? colorRefOf(colorNode) : undefined;
    if (colorRef !== undefined) font.colorRef = colorRef;
    const nameVal = childValAttr(obj, 'name');
    if (nameVal) font.name = nameVal;
    const scheme = childValAttr(obj, 'scheme');
    if (scheme === 'minor' || scheme === 'major') font.scheme = scheme;
    const charset = Number(childValAttr(obj, 'charset'));
    if (Number.isInteger(charset)) font.charset = charset;
    const family = Number(childValAttr(obj, 'family'));
    if (Number.isInteger(family)) font.family = family;
    out.push(font);
  }
  return out;
}

function parseFills(root: Record<string, unknown>, colors: WorkbookColors): Array<XlsxFill> {
  const node = asObject(root['fills']);
  if (!node) return [];
  const out: Array<XlsxFill> = [];
  for (const item of asArray(node['fill'])) {
    const obj = asObject(item);
    if (!obj) {
      out.push({});
      continue;
    }
    const fill: Mutable<XlsxFill> = {};
    const pf = asObject(obj['patternFill']);
    if (pf) {
      const pt = strAttr(pf, 'patternType');
      if (pt) fill.patternType = pt;
      const fg = colorOf(asObject(pf['fgColor']), colors);
      const bg = colorOf(asObject(pf['bgColor']), colors);
      if (fg) fill.fgColorHex = fg;
      if (bg) fill.bgColorHex = bg;
    }
    // §18.8.24 <gradientFill> (E-SHEET W6): the print model has no gradient, so
    // summarise the stops to their average colour and carry it as a solid fill —
    // the cell gets its intended background; on write-back it round-trips as solid.
    if (!fill.patternType) {
      const avg = averageGradientColor(asObject(obj['gradientFill']), colors);
      if (avg) {
        fill.patternType = 'solid';
        fill.fgColorHex = avg;
      }
    }
    out.push(fill);
  }
  return out;
}

/**
 * §18.8.10 `<cellXfs>` with §18.8.8 `<cellStyles>`: the formats of the cells, each with
 * the style it is in, and the styles that have a name.
 */
function parseCellFormats(
  root: Record<string, unknown>,
): Pick<XlsxStyles, 'cellXfs' | 'cellStyles'> {
  const cellXfs = parseXfs(root['cellXfs']);
  const formats = parseXfs(root['cellStyleXfs']);
  const cellStyles: Array<XlsxCellStyle> = [];
  const byFormat = new Map<number, number>();
  for (const item of asArray(asObject(root['cellStyles'])?.['cellStyle'])) {
    const obj = asObject(item);
    const name = obj ? strAttr(obj, 'name') : undefined;
    const xfId = obj ? numAttr(obj, 'xfId') : undefined;
    const xf = xfId === undefined ? undefined : formats[xfId];
    if (!obj || !name || xfId === undefined || !xf) continue;
    const builtinId = numAttr(obj, 'builtinId');
    const outlineLevel = numAttr(obj, 'iLevel');
    if (builtinId !== 0 && !byFormat.has(xfId)) byFormat.set(xfId, cellStyles.length);
    cellStyles.push({
      name: decodeXstring(name),
      xf,
      ...(builtinId === undefined ? {} : { builtinId }),
      ...(outlineLevel === undefined ? {} : { outlineLevel }),
      ...(boolAttr(obj, 'hidden') ? { hidden: true as const } : {}),
      ...(boolAttr(obj, 'customBuiltin') ? { customBuiltin: true as const } : {}),
    });
  }
  if (cellStyles.length === 0) return { cellXfs };
  const items = asArray(asObject(root['cellXfs'])?.['xf']);
  const inStyle = cellXfs.map((xf, i): XlsxCellXf => {
    const obj = asObject(items[i]);
    const cellStyle = byFormat.get(obj ? (numAttr(obj, 'xfId') ?? 0) : 0);
    return cellStyle === undefined ? xf : { ...xf, cellStyle };
  });
  return { cellXfs: inStyle, cellStyles };
}

/** The formats of a list, whichever: `<cellXfs>` or `<cellStyleXfs>`. */
function parseXfs(list: unknown): Array<XlsxCellXf> {
  const node = asObject(list);
  if (!node) return [];
  const out: Array<XlsxCellXf> = [];
  for (const item of asArray(node['xf'])) {
    const obj = asObject(item);
    if (!obj) {
      out.push({ numFmtId: 0, fontId: 0, fillId: 0, borderId: 0 });
      continue;
    }
    const numFmtId = numAttr(obj, 'numFmtId') ?? 0;
    const fontId = numAttr(obj, 'fontId') ?? 0;
    const fillId = numAttr(obj, 'fillId') ?? 0;
    const borderId = numAttr(obj, 'borderId') ?? 0;
    const xf: Mutable<XlsxCellXf> = { numFmtId, fontId, fillId, borderId };
    const applyNumberFormat = boolAttr(obj, 'applyNumberFormat');
    const applyFont = boolAttr(obj, 'applyFont');
    const applyFill = boolAttr(obj, 'applyFill');
    const applyBorder = boolAttr(obj, 'applyBorder');
    const applyAlignment = boolAttr(obj, 'applyAlignment');
    if (applyNumberFormat !== undefined) xf.applyNumberFormat = applyNumberFormat;
    if (applyFont !== undefined) xf.applyFont = applyFont;
    if (applyFill !== undefined) xf.applyFill = applyFill;
    if (applyBorder !== undefined) xf.applyBorder = applyBorder;
    if (applyAlignment !== undefined) xf.applyAlignment = applyAlignment;
    const applyProtection = boolAttr(obj, 'applyProtection');
    if (applyProtection !== undefined) xf.applyProtection = applyProtection;
    const locks = asObject(obj['protection']);
    const isOpen = locks !== undefined && boolAttr(locks, 'locked') === false;
    const isHidden = locks !== undefined && boolAttr(locks, 'hidden') === true;
    if (isOpen || isHidden) {
      xf.protection = {
        ...(isOpen ? { locked: false } : {}),
        ...(isHidden ? { hidden: true } : {}),
      };
    }
    const align = asObject(obj['alignment']);
    if (align) {
      const a: Mutable<XlsxCellAlignment> = {};
      const h = strAttr(align, 'horizontal');
      const v = strAttr(align, 'vertical');
      const wrap = boolAttr(align, 'wrapText');
      if (h) a.horizontal = h as XlsxHorizontalAlign;
      if (v) a.vertical = v as XlsxVerticalAlign;
      if (wrap !== undefined) a.wrapText = wrap;
      const indent = numAttr(align, 'indent');
      if (indent !== undefined && indent > 0) a.indent = indent;
      const rotation = numAttr(align, 'textRotation');
      if (rotation !== undefined && rotation !== 0) a.textRotation = rotation;
      const shrink = boolAttr(align, 'shrinkToFit');
      if (shrink) a.shrinkToFit = true;
      const order = numAttr(align, 'readingOrder');
      if (order === 1) a.readingOrder = 'ltr';
      else if (order === 2) a.readingOrder = 'rtl';
      if (Object.keys(a).length > 0) xf.alignment = a;
    }
    out.push(xf);
  }
  return out;
}

type Mutable<T> = { -readonly [K in keyof T]: T[K] };

function asObject(v: unknown): Record<string, unknown> | undefined {
  if (!v || typeof v !== 'object' || Array.isArray(v)) return undefined;
  return v as Record<string, unknown>;
}

function asArray(v: unknown): ReadonlyArray<unknown> {
  if (v === null || v === undefined) return [];
  return Array.isArray(v) ? v : [v];
}

function strAttr(obj: Record<string, unknown>, name: string): string | undefined {
  const v = obj[`@_${name}`];
  return typeof v === 'string' ? v : undefined;
}

function numAttr(obj: Record<string, unknown>, name: string): number | undefined {
  const v = strAttr(obj, name);
  if (v === undefined) return undefined;
  const n = Number(v);
  return Number.isFinite(n) ? n : undefined;
}

function boolAttr(obj: Record<string, unknown>, name: string): boolean | undefined {
  const v = strAttr(obj, name);
  if (v === undefined) return undefined;
  return v === '1' || v === 'true';
}

function childValAttr(obj: Record<string, unknown>, childName: string): string | undefined {
  const child = asObject(obj[childName]);
  if (!child) return undefined;
  return strAttr(child, 'val');
}

function hasChild(obj: Record<string, unknown>, childName: string): boolean {
  return childName in obj;
}

// §18.8.22 `<u>` is a CT_UnderlineProperty, not the CT_BooleanProperty its
// neighbours `b`/`i`/`strike` are: its `val` is an ST_UnderlineValues NAME —
// none, single, double, singleAccounting, doubleAccounting — and the element
// with no val at all means single. Read as a boolean, `val="none"` is neither
// "false" nor "0" and so came out TRUE, which put a rule under every text cell
// of 52348.xlsx: its two fonts both spell the default out as `<u val="none"/>`.
const childUnderline = (obj: Record<string, unknown>): Underlined =>
  underlineNamed(childValAttr(obj, 'u'));

function childToggle(obj: Record<string, unknown>, childName: string): boolean {
  const child = obj[childName];
  if (child === '' || child === null || child === undefined) return true;
  if (typeof child !== 'object') return true;
  const val = strAttr(child as Record<string, unknown>, 'val');
  if (val === undefined) return true;
  return !(val === 'false' || val === '0');
}

// The mean of a gradientFill's stop colours (E-SHEET W6) — a representative solid.
function averageGradientColor(
  gf: Record<string, unknown> | undefined,
  colors: WorkbookColors,
): string | undefined {
  if (!gf) return undefined;
  let r = 0;
  let g = 0;
  let b = 0;
  let n = 0;
  for (const s of asArray(gf['stop'])) {
    const so = asObject(s);
    const hex = so ? colorOf(asObject(so['color']), colors) : undefined;
    if (!hex) continue;
    r += parseInt(hex.slice(0, 2), 16);
    g += parseInt(hex.slice(2, 4), 16);
    b += parseInt(hex.slice(4, 6), 16);
    n++;
  }
  if (n === 0) return undefined;
  const h = (x: number): string =>
    Math.round(x / n)
      .toString(16)
      .padStart(2, '0')
      .toUpperCase();
  return `${h(r)}${h(g)}${h(b)}`;
}

/**
 * A `<color>` of this workbook as 6-hex: its `rgb`, its `indexed` entry or its
 * `theme` slot, with the `tint` applied (§18.8.3).
 *
 * @param node   The `<color>` element, parsed.
 * @param colors What the workbook's colours point at.
 * @returns The colour, or undefined for one that names nothing reachable.
 */
export function workbookColorHex(node: unknown, colors: WorkbookColors): string | undefined {
  return colorOf(asObject(node), colors);
}

function colorOf(
  node: Record<string, unknown> | undefined,
  colors: WorkbookColors,
): string | undefined {
  if (!node) return undefined;
  const base = baseColorOf(node, colors);
  // §18.8.19 — the tint is "applied to the RGB value of the color", however the
  // colour is named: Excel lightens `rgb="FF4472C4" tint="0.8"` to D9E1F2 as
  // it does the theme slot of that colour. We tinted theme colours only.
  return base === undefined ? undefined : applyTint(base, Number(strAttr(node, 'tint') ?? '0'));
}

/**
 * How a `<color>` names its colour, whatever that comes to.
 *
 * @param node The element, parsed.
 * @returns The name (see {@link XlsxFont.colorRef}); undefined for no element.
 */
export function workbookColorRef(node: unknown): string | undefined {
  const color = asObject(node);
  return color && colorRefOf(color);
}

/** A `<color>` element's own spelling of its colour (see {@link XlsxFont.colorRef}). */
function colorRefOf(node: Record<string, unknown>): string {
  const theme = strAttr(node, 'theme');
  const tint = Number(strAttr(node, 'tint') ?? '0') || 0;
  if (theme !== undefined) return `theme:${theme}:${tint}`;
  const rgb = strAttr(node, 'rgb');
  if (rgb !== undefined) return `rgb:${rgb.toUpperCase()}:${tint}`;
  const indexed = strAttr(node, 'indexed');
  if (indexed !== undefined) return `indexed:${indexed}:${tint}`;
  return 'auto';
}

function baseColorOf(node: Record<string, unknown>, colors: WorkbookColors): string | undefined {
  // The theme's slot comes before an `rgb` stated beside it, as LibreOffice has
  // it: tdf113271.xlsx writes `theme="1" rgb="FFFFFF"` for its black text, and
  // read by the rgb its names and figures were white on white paper.
  const themeIdx = strAttr(node, 'theme');
  const slot = themeIdx !== undefined ? THEME_SLOTS[Number(themeIdx)] : undefined;
  const themed = slot ? colors.theme?.get(slot) : undefined;
  if (themed !== undefined) return themed;
  const rgb = strAttr(node, 'rgb');
  if (rgb) {
    // Excel stores ARGB; strip leading alpha if 8 hex digits
    if (/^[0-9A-Fa-f]{8}$/.test(rgb)) return rgb.substring(2).toUpperCase();
    if (/^[0-9A-Fa-f]{6}$/.test(rgb)) return rgb.toUpperCase();
  }
  const indexed = strAttr(node, 'indexed');
  if (indexed !== undefined) {
    const i = Number(indexed);
    if (Number.isInteger(i) && i >= 0 && i < colors.indexed.length) return colors.indexed[i];
  }
  return undefined;
}

/** §18.8.27 — the indexed palette proper; 56 and 57+ are system colours. */
const PALETTE_ENTRIES = 56;

/**
 * §18.8.27 `<colors><indexedColors>` — the workbook's OWN legacy palette. It
 * replaces the built-in one wholesale (Excel writes all 56 entries), and a
 * workbook that ships one means it: customIndexedColors.xlsx paints a cell from
 * index 61, which is a plum in the default table and the light grey #E8E8E8 in
 * its own.
 */
function parseIndexedColors(root: Record<string, unknown>): ReadonlyArray<string> {
  const colors = asObject(root['colors']);
  const node = colors ? asObject(colors['indexedColors']) : undefined;
  if (!node) return INDEXED_COLORS;
  const out: Array<string> = [];
  for (const item of asArray(node['rgbColor'])) {
    const obj = asObject(item);
    const rgb = obj ? strAttr(obj, 'rgb') : undefined;
    if (rgb === undefined) break;
    const hex = rgb.length === 8 ? rgb.slice(2) : rgb;
    if (!/^[0-9A-Fa-f]{6}$/.test(hex)) break;
    out.push(hex.toUpperCase());
  }
  // The palette proper is the first 56 (§18.8.27); the entries past it — the
  // system foreground/background sentinels — are not the workbook's to redefine
  // and keep their defaults. Anything shorter than the palette is not one.
  if (out.length < PALETTE_ENTRIES) return INDEXED_COLORS;
  return [...out, ...INDEXED_COLORS.slice(out.length)];
}

/**
 * ECMA-376 §18.8.3 `<color theme>` — the index into the workbook theme's colour
 * scheme. Excel's order is NOT the order the theme part declares them in: the
 * first two slots are swapped, so `theme="0"` is the light background and
 * `theme="1"` the dark text, while `theme1.xml` writes `dk1` before `lt1`.
 */
export const THEME_SLOTS: ReadonlyArray<string> = [
  'lt1',
  'dk1',
  'lt2',
  'dk2',
  'accent1',
  'accent2',
  'accent3',
  'accent4',
  'accent5',
  'accent6',
  'hlink',
  'folHlink',
];
