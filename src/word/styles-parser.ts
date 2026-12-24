// ECMA-376 Part 1 §17.7 — Styles.xml parser.
//
// Produces a StyleSheet of document defaults + named styles. Inheritance
// (basedOn) is recorded but not resolved here — that happens in the
// style-cascade module so callers can decide which paragraph/run a style
// applies to.

import { XMLParser } from 'fast-xml-parser';

import type {
  Border,
  BorderStyle,
  CellBorders,
  CellMargins,
  CellShading,
  RunProperties,
  Style,
  StyleSheet,
  StyleType,
  TableStyleCondition,
  TableStyleConditionType,
  TableStyleLayer,
} from '@/core/document-model';
import type { ThemeFonts } from '@/core/drawingml/theme-parser';
import { EMPTY_STYLE_SHEET } from '@/core/style-cascade';
import { halfPtToPt, twipsToPt } from '@/core/ir';

import { parseParagraphProperties } from '@/word/paragraph-properties';
import { parseRunProperties } from '@/word/run-properties';
import { shadingFillHex } from '@/word/shading';
import { stBorderWidth } from '@/word/st-border';
import { cellMarginTwips, heldTwips, readTableMeasure } from '@/word/table-width';
import { asArray, asElement, getAttr, getVal } from '@/word/xml-helpers';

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
});

const STYLE_TYPES = new Set<StyleType>(['paragraph', 'character', 'table', 'numbering']);

/**
 * Parse `word/styles.xml` (ECMA-376 Part 1 §17.7) into a {@link StyleSheet}: the
 * document defaults (`w:docDefaults` run/paragraph properties) plus the named
 * styles, keyed by `styleId`. Table styles additionally carry their base layer,
 * conditional (`w:tblStylePr`) layers and banding sizes. `basedOn` inheritance is
 * recorded but not resolved — that happens in the style-cascade module.
 *
 * @param stylesXml The raw `styles.xml` bytes.
 * @returns The parsed stylesheet, or `EMPTY_STYLE_SHEET` when the root is absent.
 */
export function parseStyles(stylesXml: Uint8Array, themeFonts?: ThemeFonts): StyleSheet {
  const xml = decoder.decode(stylesXml);
  const tree = parser.parse(xml) as Record<string, unknown>;

  const root = asElement(tree['w:styles']);
  if (!root) return stylesWithoutPart(themeFonts);

  const docDefaults = asElement(root['w:docDefaults']);
  let defaultRunProperties: RunProperties = {};
  let defaultParagraphProperties = {};
  // An empty `<w:rPrDefault/>` is stated all the same: parsed, it is ''.
  const rPrDef = docDefaults?.['w:rPrDefault'];
  const pPrDef = docDefaults?.['w:pPrDefault'];
  const rPr = asElement(rPrDef);
  if (rPr) defaultRunProperties = parseRunProperties(rPr['w:rPr'], themeFonts);
  defaultRunProperties = withComplexScriptSize(defaultRunProperties, rPrDef === undefined);
  const pPr = asElement(pPrDef);
  if (pPr) defaultParagraphProperties = parseParagraphProperties(pPr['w:pPr'], themeFonts);
  const wordTemplate = wordTemplateDefaults(themeFonts, rPrDef === undefined, pPrDef === undefined);

  const styles = new Map<string, Style>();
  for (const s of asArray(root['w:style'])) {
    const el = asElement(s);
    if (!el) continue;
    const styleName = getVal(el['w:name']);
    // §17.7.4.17 — a style that states no type is a paragraph's, and Word finds one that
    // states no id by its name, as LibreOffice does (our probe styb15). One that has an id
    // is not found by its name.
    const id = getAttr(el, 'styleId') ?? styleName;
    const typeAttr = getAttr(el, 'type') ?? 'paragraph';
    if (!id) continue;
    if (!STYLE_TYPES.has(typeAttr as StyleType)) continue;
    const type = typeAttr as StyleType;

    const basedOnVal = getVal(el['w:basedOn']);
    const isDefault = getAttr(el, 'default') === '1';
    const builtIn = type === 'paragraph' ? builtInHeadingLevel(styleName) : undefined;
    const paragraphProperties = parseParagraphProperties(el['w:pPr'], themeFonts);

    const style: Style = {
      id,
      type,
      ...(basedOnVal ? { basedOn: basedOnVal } : {}),
      isDefault,
      ...(styleName !== undefined ? { name: styleName } : {}),
      ...(builtIn !== undefined ? { builtInOutlineLevel: builtIn } : {}),
      runProperties: parseRunProperties(el['w:rPr'], themeFonts),
      // The built-in heading's level is the style's own, so the styles based
      // on it inherit it as they inherit everything else.
      paragraphProperties:
        builtIn !== undefined
          ? { ...paragraphProperties, outlineLevel: builtIn }
          : paragraphProperties,
      ...(type === 'table' ? parseTableStyleParts(el, themeFonts) : {}),
    };
    styles.set(id, style);
  }

  return {
    defaultRunProperties,
    defaultParagraphProperties,
    styles,
    ...(wordTemplate ? { wordTemplate } : {}),
  };
}

/**
 * The style sheet of a Word package with no styles part (or one with no
 * `w:styles` in it): no styles and no defaults of its own, so that Word sets
 * it in its template's (see `StyleSheet.wordTemplate`).
 *
 * @param themeFonts The package's theme fonts, if it has a theme.
 * @returns The empty sheet, with Word's template defaults for both halves.
 */
export function stylesWithoutPart(themeFonts?: ThemeFonts): StyleSheet {
  return {
    ...EMPTY_STYLE_SHEET,
    defaultRunProperties: withComplexScriptSize({}, true),
    wordTemplate: wordTemplateDefaults(themeFonts, true, true)!,
  };
}

// §17.3.2.39 — the size of a run marked w:rtl or w:cs that no layer states a
// `w:szCs` for: 10 pt under any `w:rPrDefault`, whatever its `w:sz`, and the
// template's 12 where the package writes none (our probes cs2a, cs2b and cs2c,
// Word for Mac, 20.12; LibreOffice sets the three alike). Stated at the root,
// it holds in every profile, and it marks the cascade as Word's (see
// `withComplexScriptForm`).
const WORD_CS_SIZE_HALF_POINTS = 20;
const TEMPLATE_CS_SIZE_HALF_POINTS = 24;

function withComplexScriptSize(defaults: RunProperties, template: boolean): RunProperties {
  if (defaults.fontSizeCsPt !== undefined) return defaults;
  const half = template ? TEMPLATE_CS_SIZE_HALF_POINTS : WORD_CS_SIZE_HALF_POINTS;
  return { ...defaults, fontSizeCsPt: halfPtToPt(half) };
}

// §17.7.5 — the run defaults of Word's own template (Normal.dotm, Word for
// Mac 16): its four slots point at the theme's minor font, at 12 pt.
const TEMPLATE_RUN_FONTS = {
  '@_w:asciiTheme': 'minorHAnsi',
  '@_w:hAnsiTheme': 'minorHAnsi',
  '@_w:eastAsiaTheme': 'minorEastAsia',
  '@_w:cstheme': 'minorBidi',
};

/** The face of the minor font of Word's own theme, for a package with none. */
export const WORD_THEME_MINOR_FACE = 'Aptos';

/**
 * Word's template defaults for the halves of `w:docDefaults` a package leaves
 * out (see `StyleSheet.wordTemplate`), or `undefined` where it states both.
 * The theme names the run's faces as it names them for `w:asciiTheme`
 * (languages and font table included); a package with no theme is set in the
 * minor font of Word's, Aptos, in its Latin slots (our probe dn, 16.12: dnA
 * draws its unstated marks in Aptos, dnM in its theme's Georgia).
 *
 * @param themeFonts The package's theme fonts, if it has a theme.
 * @param run        Whether the package leaves out `w:rPrDefault`.
 * @param paragraph  Whether it leaves out `w:pPrDefault`.
 * @returns The template's defaults for those halves.
 */
function wordTemplateDefaults(
  themeFonts: ThemeFonts | undefined,
  run: boolean,
  paragraph: boolean,
): StyleSheet['wordTemplate'] {
  if (!run && !paragraph) return undefined;
  const themed = run
    ? parseRunProperties({ 'w:rFonts': TEMPLATE_RUN_FONTS }, themeFonts).fontFamily
    : undefined;
  const fontFamily = {
    ...themed,
    ascii: themed?.ascii ?? WORD_THEME_MINOR_FACE,
    hAnsi: themed?.hAnsi ?? WORD_THEME_MINOR_FACE,
  };
  return {
    // Kerned from 1 pt up and with ligatures (our probes kern2a, and kern2b with an empty `w:rPrDefault`, which is neither).
    ...(run
      ? {
          run: {
            fontFamily,
            fontSizePt: halfPtToPt(24),
            kerningMinPt: halfPtToPt(2),
            ligatures: 'standardContextual',
          },
        }
      : {}),
    // 8 pt after, lines of 278/240: dnA's paragraphs step 24.00 pt in Times
    // New Roman 12 (15.985 + 8), its long paragraph's lines 15.984.
    ...(paragraph
      ? {
          paragraph: {
            spacingAfter: twipsToPt(160),
            spacingLine: twipsToPt(278),
            spacingLineRule: 'auto' as const,
          },
        }
      : {}),
  };
}

/**
 * The outline level (0–8) Word's built-in heading style of this primary name
 * stands at, or `undefined` for any other style.
 *
 * Word knows its built-in styles by NAME — §17.7.4.9 `w:name`, written in
 * English ("heading 1") in every locale, while the id is free (a Russian Word
 * writes `w:styleId="1"`). Measured in Word 16 for Mac on a probe
 * (`outline level of paragraph format`, 2026-11-20): "heading 4" with no
 * `w:outlineLvl` of its own is level 4; "heading 5" under the id `X5` is level
 * 5; a style named "Fancy" under the id `Heading6` is body text.
 *
 * @param name The style's `w:name`, if it has one.
 * @returns The 0-based outline level, or `undefined` when the name is no
 *          built-in heading's.
 */
function builtInHeadingLevel(name: string | undefined): number | undefined {
  const m = name !== undefined ? /^heading ([1-9])$/i.exec(name.trim()) : null;
  return m ? Number(m[1]) - 1 : undefined;
}

// ---------------------------------------------------------------------------
// §17.7.6 table styles. This file works on fast-xml-parser's FLAT tree (the
// table parser's border/margin readers work on PoNodes — the same flat/po
// duality rPr/pPr already live with), so the §17.4 border/shading/margin
// grammar is read here against the flat shape.
// ---------------------------------------------------------------------------

const CONDITION_TYPES = new Set<TableStyleConditionType>([
  'wholeTable',
  'band1Vert',
  'band2Vert',
  'band1Horz',
  'band2Horz',
  'firstCol',
  'lastCol',
  'firstRow',
  'lastRow',
  'nwCell',
  'neCell',
  'swCell',
  'seCell',
]);

function parseTableStyleParts(
  el: Record<string, unknown>,
  themeFonts?: ThemeFonts,
): Partial<Style> {
  const out: {
    tableLayer?: TableStyleLayer;
    tableConditions?: Array<TableStyleCondition>;
    rowBandSize?: number;
    colBandSize?: number;
  } = {};

  const base = parseTableStyleLayer(el, themeFonts);
  if (base) out.tableLayer = base;

  const tblPr = asElement(el['w:tblPr']);
  if (tblPr) {
    const rowBand = intVal(tblPr['w:tblStyleRowBandSize']);
    const colBand = intVal(tblPr['w:tblStyleColBandSize']);
    // A 0 is kept: stated by a derived style, it turns its parent's bands off.
    if (rowBand !== undefined && rowBand >= 0) out.rowBandSize = rowBand;
    if (colBand !== undefined && colBand >= 0) out.colBandSize = colBand;
  }

  const conditions: Array<TableStyleCondition> = [];
  for (const c of asArray(el['w:tblStylePr'])) {
    const cond = asElement(c);
    if (!cond) continue;
    const typeAttr = getAttr(cond, 'type');
    if (!typeAttr || !CONDITION_TYPES.has(typeAttr as TableStyleConditionType)) continue;
    const layer = parseTableStyleLayer(cond, themeFonts, true);
    if (layer) conditions.push({ type: typeAttr as TableStyleConditionType, layer });
  }
  if (conditions.length > 0) out.tableConditions = conditions;
  return out;
}

// One layer = the element's tblPr (table borders + cell margins) + tcPr
// (region cell borders + shading + cell margins) + rPr/pPr. tblBorders wins
// over tcBorders when both appear (the base layer's table grid vs a region's
// own edges). `region` marks a `w:tblStylePr`.
function parseTableStyleLayer(
  el: Record<string, unknown>,
  themeFonts?: ThemeFonts,
  region = false,
): TableStyleLayer | undefined {
  const tblPr = asElement(el['w:tblPr']);
  const tcPr = asElement(el['w:tcPr']);

  const borders =
    parseFlatBorders(tblPr ? asElement(tblPr['w:tblBorders']) : undefined) ??
    parseFlatBorders(tcPr ? asElement(tcPr['w:tcBorders']) : undefined);
  const cellMargins = parseFlatCellMargins(
    tblPr ? asElement(tblPr['w:tblCellMar']) : undefined,
    true,
  );
  // §17.4.42 — a style's `w:tcMar` is honoured too, and as the CELL's own
  // margin rather than the table's default: Word 16.114 insets a style's
  // `w:tcPr/w:tcMar` of 1080 by 54pt even under a table that states its own
  // `w:tblCellMar` of 720 (style-cellmar probes t14, t20, t13, t16).
  const cellLevelMargins = parseFlatCellMargins(
    tcPr ? asElement(tcPr['w:tcMar']) : undefined,
    false,
  );
  // §17.4.65 `w:tblInd` — the table indent a whole-table layer declares, read
  // as the table's own is (table-parser.ts): only an absolute measure indents.
  const tblInd = tblPr ? asElement(tblPr['w:tblInd']) : undefined;
  const indType = tblInd ? getAttr(tblInd, 'type') : undefined;
  const ind = tblInd ? readTableMeasure(getAttr(tblInd, 'w'), indType) : undefined;
  const indentPt =
    ind?.kind === 'dxa' && (ind.spelled || indType === undefined || indType === 'dxa')
      ? twipsToPt(heldTwips(ind.twips))
      : undefined;
  const shading = parseFlatShading(tcPr ? tcPr['w:shd'] : undefined);
  const runProperties = parseRunProperties(el['w:rPr'], themeFonts);
  const paragraphProperties = parseParagraphProperties(el['w:pPr'], themeFonts);

  const layer: TableStyleLayer = {
    ...(borders ? { borders } : {}),
    ...(cellMargins ? { cellMargins } : {}),
    ...(cellLevelMargins ? { cellLevelMargins } : {}),
    // A region that states a tblPr or tcPr at all, margins or not, takes the
    // place of its namesake's margins up the basedOn chain. A derived style's
    // firstRow with nothing but a `w:shd` in its tcPr lost the 54pt its
    // parent's firstRow `w:tcMar` gave, one with only an `w:rPr` kept them
    // (style-cellmar probes k03, q02, q03, k01, k04).
    ...(region && (tblPr || tcPr) ? { restatesMargins: true } : {}),
    ...(indentPt !== undefined ? { indentPt } : {}),
    ...(shading ? { shading } : {}),
    ...(Object.keys(runProperties).length > 0 ? { runProperties } : {}),
    ...(Object.keys(paragraphProperties).length > 0 ? { paragraphProperties } : {}),
  };
  return Object.keys(layer).length > 0 ? layer : undefined;
}

const FLAT_BORDER_STYLES = new Set<BorderStyle>([
  'none',
  'single',
  'double',
  'thick',
  'dotted',
  'dashed',
  'dashSmallGap',
]);

function parseFlatBorder(node: unknown): Border | undefined {
  const el = asElement(node);
  if (!el) return undefined;
  const val = getAttr(el, 'val');
  if (!val || !FLAT_BORDER_STYLES.has(val as BorderStyle)) return undefined;
  const szRaw = getAttr(el, 'sz');
  const sz = szRaw !== undefined ? Number(szRaw) : NaN;
  const color = getAttr(el, 'color');
  return {
    style: val as BorderStyle,
    // The width as a table's own border takes it (st-border.ts): a double's
    // w:sz is one of its two lines.
    ...(Number.isFinite(sz) ? { width: stBorderWidth(val, sz) } : {}),
    ...(color && color !== 'auto' && /^[0-9A-Fa-f]{6}$/.test(color)
      ? { colorHex: color.toUpperCase() }
      : {}),
  };
}

function parseFlatBorders(el: Record<string, unknown> | undefined): CellBorders | undefined {
  if (!el) return undefined;
  const top = parseFlatBorder(el['w:top']);
  const right = parseFlatBorder(el['w:right'] ?? el['w:end']);
  const bottom = parseFlatBorder(el['w:bottom']);
  const left = parseFlatBorder(el['w:left'] ?? el['w:start']);
  const insideH = parseFlatBorder(el['w:insideH']);
  const insideV = parseFlatBorder(el['w:insideV']);
  const out: CellBorders = {
    ...(top ? { top } : {}),
    ...(right ? { right } : {}),
    ...(bottom ? { bottom } : {}),
    ...(left ? { left } : {}),
    ...(insideH ? { insideH } : {}),
    ...(insideV ? { insideV } : {}),
  };
  return Object.keys(out).length > 0 ? out : undefined;
}

function parseFlatCellMargins(
  el: Record<string, unknown> | undefined,
  tableDefault: boolean,
): CellMargins | undefined {
  if (!el) return undefined;
  // A style's `w:tblCellMar` is the table's default layer: a side given as a
  // share or as auto/nil is no inset (cellMarginTwips), nor is a negative one.
  // Its `w:tcMar` reads as a cell's own, which drops such a side instead.
  const read = (node: unknown): number | undefined => {
    const m = asElement(node);
    return m ? cellMarginTwips(getAttr(m, 'w'), getAttr(m, 'type'), tableDefault) : undefined;
  };
  const top = read(el['w:top']);
  const bottom = read(el['w:bottom']);
  const left = read(el['w:left'] ?? el['w:start']);
  const right = read(el['w:right'] ?? el['w:end']);
  const out: CellMargins = {
    ...(top !== undefined ? { top: twipsToPt(top) } : {}),
    ...(bottom !== undefined ? { bottom: twipsToPt(bottom) } : {}),
    ...(left !== undefined ? { left: twipsToPt(left) } : {}),
    ...(right !== undefined ? { right: twipsToPt(right) } : {}),
  };
  return Object.keys(out).length > 0 ? out : undefined;
}

// §17.4.33 w:shd — the colour the shading paints, its pattern blended in (the
// table parser's policy; see `shadingFillHex`).
function parseFlatShading(node: unknown): CellShading | undefined {
  const el = asElement(node);
  if (!el) return undefined;
  const hex = shadingFillHex(getVal(el), getAttr(el, 'color'), getAttr(el, 'fill'));
  return hex !== undefined ? { colorHex: hex } : undefined;
}

function intVal(node: unknown): number | undefined {
  const v = getVal(node);
  if (v === undefined) return undefined;
  const n = Number(v);
  return Number.isFinite(n) ? n : undefined;
}
