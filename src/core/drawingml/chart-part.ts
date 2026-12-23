// A chart part as a file's reader meets it: read in the theme it is under, with the
// series colours its colour part states. The three readers — .docx, .xlsx, .pptx —
// go through here, so that none of them reads a chart otherwise than the others.

import type { Chart } from '@/core/document-model';
import type { ColorResolver } from '@/core/drawingml/colors';
import type { ChartImageResolver } from '@/core/drawingml/chart-fill';
import type { ChartHost } from '@/core/drawingml/chart-parser';
import type { ChartTextDefaults } from '@/core/drawingml/chart-text';
import type { ResourceStore } from '@/core/ir';
import type { OpcPackage } from '@/core/opc';
import { parseChart, withChartColorStyle } from '@/core/drawingml/chart-parser';
import { DEFAULT_THEME_PALETTE, makeColorResolver } from '@/core/drawingml/colors';
import { parseTheme, parseThemeFonts, parseThemeLineWidths } from '@/core/drawingml/theme-parser';
import { isOoxmlRel } from '@/core/opc';

const decoder = new TextDecoder();

/** What a chart takes from the file around it. */
export interface ChartSurroundings {
  /** Maps a DrawingML colour reference to RRGGBB, through the file's theme. */
  readonly resolveColor: ColorResolver;
  /** The file's defaults for chart text. */
  readonly textDefaults: ChartTextDefaults;
  /** What the file says of the rules a chart leaves automatic. */
  readonly host: ChartHost;
}

/**
 * Read the chart in the part at `path`.
 *
 * @param pkg       The file's package.
 * @param path      The chart part's path.
 * @param chartXml  Its bytes.
 * @param around    What the chart takes from the file around it.
 * @param resources Takes the pictures its parts are filled with, which the chart
 *                  names through its own relationships.
 * @returns The chart, or `null` where the part holds none.
 */
export function parseChartPart(
  pkg: OpcPackage,
  path: string,
  chartXml: Uint8Array,
  around: ChartSurroundings,
  resources: ResourceStore,
): Chart | null {
  const { resolveColor, textDefaults, host } = underItsOwnTheme(pkg, path, around);
  const imageOf: ChartImageResolver = (relId) => {
    const rel = pkg.getPartRelationships(path).find((r) => r.id === relId);
    const picture = rel && pkg.resolveRelatedPart(path, rel)?.data;
    return picture && resources.put(picture);
  };
  const chart = parseChart(chartXml, resolveColor, imageOf, textDefaults, host);
  if (!chart) return null;
  const read = withChartColorStyle(chart, pkg, path, resolveColor);
  return hasShapesOver(pkg, path)
    ? { ...read, undrawn: [...(read.undrawn ?? []), 'shapes'] }
    : read;
}

/**
 * Whether shapes are drawn over the chart: its `c:userShapes` names a part of
 * its own that anchors each of them to a share of the chart's frame.
 */
function hasShapesOver(pkg: OpcPackage, path: string): boolean {
  const rel = pkg.getPartRelationships(path).find((r) => isOoxmlRel(r.type, 'chartUserShapes'));
  const part = rel && pkg.resolveRelatedPart(path, rel)?.data;
  return part !== undefined && /<(?:\w+:)?(?:rel|abs)SizeAnchor[\s>]/.test(decoder.decode(part));
}

/**
 * §20.1.6.12 `a:themeOverride` — a chart pasted with its source formatting keeps
 * the colours, the fonts and the line styles it was made in, in a part of its own.
 * What the override does not state is the file's: tdf149985.pptx's columns are the
 * greens of the deck they came from, not the blues of the one they are in.
 */
function underItsOwnTheme(
  pkg: OpcPackage,
  path: string,
  around: ChartSurroundings,
): ChartSurroundings {
  const rel = pkg.getPartRelationships(path).find((r) => isOoxmlRel(r.type, 'themeOverride'));
  const theme = rel && pkg.resolveRelatedPart(path, rel)?.data;
  if (!theme) return around;
  const colors = parseTheme(theme);
  const fonts = parseThemeFonts(theme);
  const widths = parseThemeLineWidths(theme);
  return {
    resolveColor:
      colors.size > 0
        ? makeColorResolver(new Map([...DEFAULT_THEME_PALETTE, ...colors]))
        : around.resolveColor,
    textDefaults: fonts.minor.latin
      ? { ...around.textDefaults, themeFonts: fonts, family: fonts.minor.latin }
      : around.textDefaults,
    host: widths.length > 0 ? { ...around.host, themeLineWidths: widths } : around.host,
  };
}
