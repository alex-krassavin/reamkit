// How a chart sets its text — face, size, weight and colour — role by role.
//
// §21.2.2.216 `c:txPr` and §21.2.2.156 `c:rich` carry DrawingML run properties
// (§21.1.2.3.2 `a:defRPr`, §21.1.2.3.9 `a:rPr`) for one element of a chart; the
// chart's own `c:chartSpace/c:txPr` stands under all of them, and under that the
// application decides. Excel decides as its own PDF of probe workbooks shows
// (2026-10-02): every text in the theme's minor font at 10pt, in the theme's
// text colour, the chart title and the axis titles bold — not in the workbook's
// Normal font, which a chart never looks at. The chart title is a fifth larger than
// the chart says its text is, and where the chart says nothing 18pt in a file of
// Office 2007 or with Office 2010's style, and no larger elsewhere (probe ch11). Word prints our probes wc1 and wc2
// alike, in Aptos where the document has no theme; PowerPoint, unmeasured, is
// taken to do the same. A workbook without a theme part
// has Calibri when its Normal font is Calibri and Aptos Narrow, the Office 2023
// theme's minor font, when it is anything else.

import type { PoNode } from '@/core/po-helpers';
import type { ChartAutomatic, ChartTextStyle, ChartTextStyles } from '@/core/document-model';
import type { ColorResolver } from '@/core/drawingml/colors';
import type { ThemeFonts } from '@/core/drawingml/theme-parser';
import { resolveThemeFont } from '@/core/drawingml/theme-parser';
import { hanFaceOfLang } from '@/core/fonts/scripts';
import { poAttr, poChildren, poIs } from '@/core/po-helpers';

/**
 * What a host application sets the chart text a chart leaves unsaid in.
 * Passing it asks for the text to be resolved at all; without it a chart
 * carries no {@link ChartTextStyles} and the renderer keeps its own defaults.
 */
export interface ChartTextDefaults {
  /** The theme's font scheme — what `+mn-lt` and `+mj-lt` stand for. */
  readonly themeFonts?: ThemeFonts;
  /** The family of text no run names. */
  readonly family?: string;
  /** The language of the document's East Asian text, where it is known. */
  readonly eastAsianLang?: string;
  /** The size of the chart's title where nothing says any; absent, that of its text. */
  readonly titlePt?: number;
}

/** Excel's and Word's size for chart text no run sizes. */
export const OFFICE_CHART_TEXT_PT = 10;
/** …and for a chart's title, in a file of Office 2007 or with Office 2010's style. */
export const OFFICE_CHART_TITLE_PT = 18;

/** The nodes each role's own text properties hang from. */
export interface ChartTextNodes {
  readonly chartSpace?: PoNode;
  readonly title?: PoNode;
  readonly legend?: PoNode;
  readonly catAxis?: PoNode;
  readonly valAxis?: PoNode;
  readonly seriesAxis?: PoNode;
  readonly secondaryValAxis?: PoNode;
  /** `c:dLbls` — the first series' own, else its group's. */
  readonly dataLabels?: PoNode;
  /** `c:dTable`. */
  readonly dataTable?: PoNode;
}

/** Reads an `a:solidFill` as a chart reads it, to RRGGBB. */
export type ChartFillReader = (solidFill: PoNode) => string | undefined;

/**
 * Resolve a chart's text, role by role: the element's own run properties over
 * the chart's over the host's defaults.
 *
 * @param nodes        Where each role's properties hang.
 * @param resolveColor Maps a colour reference to RRGGBB — the default text colour.
 * @param readFill     Reads a run's `a:solidFill`.
 * @param defaults     The host's defaults and theme fonts.
 * @returns Every role, resolved.
 */
export function chartTextStyles(
  nodes: ChartTextNodes,
  resolveColor: ColorResolver,
  readFill: ChartFillReader,
  defaults: ChartTextDefaults,
): ChartTextStyles {
  return stylesOf(nodes, resolveColor, readFill, defaults, bareTitle);
}

/**
 * …and the titles LibreOffice sets otherwise: a chart's, no size stated anywhere, in
 * 18pt whoever wrote the file, and one without paragraph properties as any other.
 *
 * @returns Those titles alone, `undefined` where there is none.
 */
export function titlesByLibreOffice(
  office: ChartTextStyles,
  nodes: ChartTextNodes,
  resolveColor: ColorResolver,
  readFill: ChartFillReader,
  defaults: ChartTextDefaults,
): Partial<ChartTextStyles> | undefined {
  const sized = { ...defaults, titlePt: OFFICE_CHART_TITLE_PT };
  const own = stylesOf(nodes, resolveColor, readFill, sized, () => false);
  const others = TITLES.filter(
    (role) => JSON.stringify(own[role]) !== JSON.stringify(office[role]),
  );
  return others.length > 0
    ? Object.fromEntries(others.map((role) => [role, own[role]]))
    : undefined;
}

const TITLES = [
  'title',
  'catAxisTitle',
  'valAxisTitle',
  'secondaryValAxisTitle',
  'seriesAxisTitle',
] as const satisfies ReadonlyArray<keyof ChartTextStyles>;

function stylesOf(
  nodes: ChartTextNodes,
  resolveColor: ColorResolver,
  readFill: ChartFillReader,
  defaults: ChartTextDefaults,
  isBare: (title: PoNode | undefined) => boolean,
): ChartTextStyles {
  const ctx: ReadContext = { readFill, fonts: defaults.themeFonts };
  const space = spaceStyle(nodes.chartSpace, resolveColor, ctx, defaults);
  const titled = { ...space, bold: space.bold ?? true };
  const bare = { ...plainStyle(nodes.chartSpace, resolveColor, defaults), ...BARE_TITLE };
  const ofTitle = (title: PoNode | undefined, sizePt = titled.sizePt): ChartTextStyle => ({
    ...(isBare(title) ? bare : { ...titled, ...(sizePt !== undefined ? { sizePt } : {}) }),
    ...titleStyle(title, ctx),
  });
  const ofText = (node: PoNode | undefined): ChartTextStyle => ({
    ...space,
    ...bodyStyle(child(node, 'c:txPr'), ctx),
  });
  return {
    title: ofTitle(nodes.title, titlePtOf(nodes.chartSpace, defaults)),
    legend: ofText(nodes.legend),
    catAxis: ofText(nodes.catAxis),
    valAxis: ofText(nodes.valAxis),
    ...(nodes.seriesAxis
      ? {
          seriesAxis: ofText(nodes.seriesAxis),
          seriesAxisTitle: ofTitle(child(nodes.seriesAxis, 'c:title')),
        }
      : {}),
    secondaryValAxis: ofText(nodes.secondaryValAxis ?? nodes.valAxis),
    catAxisTitle: ofTitle(child(nodes.catAxis, 'c:title')),
    valAxisTitle: ofTitle(child(nodes.valAxis, 'c:title')),
    secondaryValAxisTitle: ofTitle(child(nodes.secondaryValAxis, 'c:title')),
    dataLabels: ofText(nodes.dataLabels),
    ...(nodes.dataTable ? { dataTable: ofText(nodes.dataTable) } : {}),
  };
}

/**
 * What one series' data labels are set in: its own text over its group's, and
 * for each label that states one, its own over that.
 *
 * @param chartSpace The chart's root, whose text stands under every label's.
 * @param owners     The `c:dLbls` they take it from, the nearest last.
 * @param own        The series' own `c:dLbl`s, by point index.
 */
export function seriesLabelStyles(
  chartSpace: PoNode | undefined,
  owners: ReadonlyArray<PoNode | undefined>,
  own: ReadonlyArray<{ readonly idx: number; readonly dLbl: PoNode }>,
  resolveColor: ColorResolver,
  readFill: ChartFillReader,
  defaults: ChartTextDefaults,
): {
  readonly all: ChartTextStyle;
  readonly points: ReadonlyArray<ChartTextStyle & { readonly idx: number }>;
} {
  const ctx: ReadContext = { readFill, fonts: defaults.themeFonts };
  const all = owners.reduce<ChartTextStyle>(
    (style, owner) => ({ ...style, ...bodyStyle(child(owner, 'c:txPr'), ctx) }),
    spaceStyle(chartSpace, resolveColor, ctx, defaults),
  );
  const points = own.flatMap(({ idx, dLbl }) => {
    const { eastAsianLang, ...style } = titleStyle(dLbl, ctx);
    if (Object.keys(style).length === 0) return [];
    return [{ ...all, ...style, ...(eastAsianLang !== undefined ? { eastAsianLang } : {}), idx }];
  });
  return { all, points };
}

/**
 * What the words beside a trend line are set in: their own style over the chart's.
 *
 * @param chartSpace The chart's root.
 * @param label      The `c:trendlineLbl`, where there is one.
 */
export function trendLabelStyle(
  chartSpace: PoNode | undefined,
  label: PoNode | undefined,
  resolveColor: ColorResolver,
  readFill: ChartFillReader,
  defaults: ChartTextDefaults,
): ChartTextStyle {
  const ctx: ReadContext = { readFill, fonts: defaults.themeFonts };
  return { ...spaceStyle(chartSpace, resolveColor, ctx, defaults), ...titleStyle(label, ctx) };
}

/**
 * What one entry of a legend is set in: its own `c:txPr` over the legend's.
 *
 * @param entry  The `c:legendEntry`.
 * @param legend What the legend is set in.
 * @returns The entry's style, `undefined` where it says nothing of its own.
 */
export function legendEntryStyle(
  entry: PoNode,
  legend: ChartTextStyle | undefined,
  readFill: ChartFillReader,
  defaults: ChartTextDefaults,
): ChartTextStyle | undefined {
  const own = bodyStyle(child(entry, 'c:txPr'), { readFill, fonts: defaults.themeFonts });
  return Object.keys(own).length > 0 ? { ...legend, ...own } : undefined;
}

/**
 * What stands under every text of a chart.
 *
 * @param chartSpace   The chart's root.
 * @param resolveColor Maps a colour reference to RRGGBB — the default text colour.
 * @param readFill     Reads a run's `a:solidFill`.
 * @param defaults     The host's defaults and theme fonts.
 * @returns What the host sets a text in, and the chart's own over that.
 */
export function chartBaseText(
  chartSpace: PoNode | undefined,
  resolveColor: ColorResolver,
  readFill: ChartFillReader,
  defaults: ChartTextDefaults,
): Pick<ChartAutomatic, 'plainText' | 'text' | 'titlePt'> {
  const { sizePt, ...rest } = plainStyle(chartSpace, resolveColor, defaults);
  const ctx: ReadContext = { readFill, fonts: defaults.themeFonts };
  return {
    // A size the chart states is no plain one, though it be the same: its title goes by it.
    plainText: { ...rest, ...(statedPt(chartSpace) === undefined ? { sizePt } : {}) },
    text: spaceStyle(chartSpace, resolveColor, ctx, defaults),
    titlePt: titlePtOf(chartSpace, defaults),
  };
}

/** A chart's own text over the host's defaults. */
const spaceStyle = (
  chartSpace: PoNode | undefined,
  resolveColor: ColorResolver,
  ctx: ReadContext,
  defaults: ChartTextDefaults,
): ChartTextStyle => ({
  ...plainStyle(chartSpace, resolveColor, defaults),
  ...bodyStyle(child(chartSpace, 'c:txPr'), ctx),
});

/** §21.1.2.3.2 — the size a chart states for its text, in points. */
const statedPt = (chartSpace: PoNode | undefined): number | undefined =>
  bodyStyle(child(chartSpace, 'c:txPr'), { readFill: () => undefined, fonts: undefined }).sizePt;

/** What a chart's title is set in where it states no size: a fifth over the chart's stated one. */
export function titlePtOf(chartSpace: PoNode | undefined, defaults: ChartTextDefaults): number {
  const stated = statedPt(chartSpace);
  return stated !== undefined
    ? Math.round(stated * 120) / 100
    : (defaults.titlePt ?? OFFICE_CHART_TEXT_PT);
}

/**
 * What a title is set in whose text has no paragraph properties to say it (no
 * `a:pPr/a:defRPr`): nothing of the chart's reaches it, and it is in the face and the
 * size DrawingML starts from. Its run may still say otherwise.
 */
const BARE_TITLE = { family: 'Arial', sizePt: 18, bold: false } as const;

function bareTitle(title: PoNode | undefined): boolean {
  const rich = child(child(title, 'c:tx'), 'c:rich');
  return rich !== undefined && !child(child(child(rich, 'a:p'), 'a:pPr'), 'a:defRPr');
}

/** What the host sets a text in where nothing in the chart says how. */
function plainStyle(
  chartSpace: PoNode | undefined,
  resolveColor: ColorResolver,
  defaults: ChartTextDefaults,
): ChartTextStyle {
  // §21.2.2.87 `c:lang` — the language of the application that saved the chart.
  const lang =
    eastAsianLangOf(poAttr(child(chartSpace, 'c:lang'), 'val')) ?? defaults.eastAsianLang;
  return {
    ...(defaults.family ? { family: defaults.family } : {}),
    ...(lang !== undefined ? { eastAsianLang: lang } : {}),
    sizePt: OFFICE_CHART_TEXT_PT,
    colorHex: resolveColor({ scheme: 'tx1' }) ?? '000000',
  };
}

/**
 * A title's text: its `c:txPr`, then the rich text's paragraph defaults, then
 * the first run's own properties — Excel keeps one style for a whole title. A
 * data label with words of its own holds them alike, in runs or in fields.
 */
function titleStyle(title: PoNode | undefined, ctx: ReadContext): ChartTextStyle {
  if (!title) return {};
  const rich = child(child(title, 'c:tx'), 'c:rich');
  const firstRun = rich
    ? poChildren(rich)
        .filter((c) => poIs(c, 'a:p'))
        .flatMap((p) => poChildren(p))
        .find((c) => poIs(c, 'a:r') || poIs(c, 'a:fld'))
    : undefined;
  return {
    ...bodyStyle(child(title, 'c:txPr'), ctx),
    ...bodyStyle(rich, ctx),
    ...runStyle(child(firstRun, 'a:rPr'), ctx),
  };
}

/**
 * A text body's paragraph defaults — the first paragraph's `a:pPr/a:defRPr`,
 * and its language from the `a:endParaRPr` Excel writes it on.
 */
function bodyStyle(body: PoNode | undefined, ctx: ReadContext): ChartTextStyle {
  const p = body ? poChildren(body).find((c) => poIs(c, 'a:p')) : undefined;
  const lang = eastAsianLangOf(poAttr(child(p, 'a:endParaRPr'), 'lang'));
  return {
    ...(lang !== undefined ? { eastAsianLang: lang } : {}),
    ...runStyle(child(child(p, 'a:pPr'), 'a:defRPr'), ctx),
  };
}

/**
 * The first of a run's languages that is an East Asian one: a chart in a book
 * saved in English says `en-US` over whatever its cells hold, which is no word
 * on them (see `scriptsInFlow`).
 */
function eastAsianLangOf(...langs: ReadonlyArray<string | undefined>): string | undefined {
  return langs.find((lang) => hanFaceOfLang(lang) !== undefined);
}

/** §21.1.2.3.2 — one run-property node, read for what it states. */
function runStyle(node: PoNode | undefined, ctx: ReadContext): ChartTextStyle {
  if (!node) return {};
  const size = Number(poAttr(node, 'sz') ?? NaN);
  const bold = flag(poAttr(node, 'b'));
  const italic = flag(poAttr(node, 'i'));
  const typeface = poAttr(child(node, 'a:latin'), 'typeface')?.trim();
  const family = typeface ? resolveThemeFont(typeface, ctx.fonts) : undefined;
  const eastAsia = resolveThemeFont(poAttr(child(node, 'a:ea'), 'typeface')?.trim(), ctx.fonts);
  const eastAsianLang = eastAsianLangOf(poAttr(node, 'lang'), poAttr(node, 'altLang'));
  const fill = child(node, 'a:solidFill');
  const colorHex = fill ? ctx.readFill(fill) : undefined;
  return {
    ...(family ? { family } : {}),
    ...(eastAsia ? { eastAsia } : {}),
    ...(eastAsianLang !== undefined ? { eastAsianLang } : {}),
    // ST_TextFontSize — hundredths of a point, 100…400000.
    ...(Number.isFinite(size) && size >= 100 ? { sizePt: size / 100 } : {}),
    ...(bold !== undefined ? { bold } : {}),
    ...(italic !== undefined ? { italic } : {}),
    ...(colorHex ? { colorHex } : {}),
  };
}

/** What reading one element's text properties needs. */
interface ReadContext {
  readonly readFill: ChartFillReader;
  readonly fonts: ThemeFonts | undefined;
}

/** xsd:boolean, as an attribute states it. */
function flag(value: string | undefined): boolean | undefined {
  if (value === '1' || value === 'true') return true;
  if (value === '0' || value === 'false') return false;
  return undefined;
}

function child(node: PoNode | undefined, tag: string): PoNode | undefined {
  return node ? poChildren(node).find((c) => poIs(c, tag)) : undefined;
}
