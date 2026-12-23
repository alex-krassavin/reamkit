// A chart part as a file's reader meets it: read in the theme it is under, with the
// series colours its colour part states. The three readers — .docx, .xlsx, .pptx —
// go through here, so that none of them reads a chart otherwise than the others.

import type { Chart, ChartShape } from '@/core/document-model';
import type { ColorResolver } from '@/core/drawingml/colors';
import type { ChartImageResolver } from '@/core/drawingml/chart-fill';
import type { ChartHost } from '@/core/drawingml/chart-parser';
import type { ChartTextDefaults } from '@/core/drawingml/chart-text';
import type { ResourceStore } from '@/core/ir';
import type { OpcPackage } from '@/core/opc';
import type { PoNode } from '@/core/po-helpers';
import type { ThemeFonts } from '@/core/drawingml/theme-parser';
import { parseChart, withChartColorStyle } from '@/core/drawingml/chart-parser';
import { DEFAULT_THEME_PALETTE, makeColorResolver } from '@/core/drawingml/colors';
import {
  parseTheme,
  parseThemeEffectStyles,
  parseThemeFillStyles,
  parseThemeFonts,
  parseThemeLineWidths,
} from '@/core/drawingml/theme-parser';
import { isOoxmlRel } from '@/core/opc';

/** What a chart takes from the file around it. */
export interface ChartSurroundings {
  /** Maps a DrawingML colour reference to RRGGBB, through the file's theme. */
  readonly resolveColor: ColorResolver;
  /** The file's defaults for chart text. */
  readonly textDefaults: ChartTextDefaults;
  /** What the file says of the rules a chart leaves automatic. */
  readonly host: ChartHost;
  /** The theme's fills and effects, which a shape over a chart names by number. */
  readonly styles?: ShapeStyles;
  /** Reads the shapes an author drew over a chart: the reader of a sheet's. */
  readonly readShapes: (source: ChartShapesSource) => ChartShapesRead;
}

/** §20.1.4.1.13 `a:fillStyleLst` and §20.1.4.1.11 `a:effectStyleLst` of a theme. */
export interface ShapeStyles {
  readonly fills: ReadonlyArray<PoNode>;
  readonly effects: ReadonlyArray<PoNode>;
}

/** The part that holds the shapes drawn over a chart, and what they are read with. */
export interface ChartShapesSource extends ShapeStyles {
  readonly xml: Uint8Array;
  readonly resolveColor: ColorResolver;
  readonly themeFonts?: ThemeFonts;
  /** The theme's `a:lnStyleLst` widths, in points. */
  readonly lineWidths: ReadonlyArray<number>;
  /** A relationship id of the part → the picture it names. */
  readonly resolveImage: ChartImageResolver;
}

/** The shapes over a chart, and whether they are all its part shows. */
export interface ChartShapesRead {
  readonly shapes: ReadonlyArray<ChartShape>;
  readonly whole: boolean;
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
  const own = underItsOwnTheme(pkg, path, around);
  const { resolveColor, textDefaults, host } = own;
  const chart = parseChart(
    chartXml,
    resolveColor,
    picturesOf(pkg, path, resources),
    textDefaults,
    host,
  );
  if (!chart) return null;
  const read = withChartColorStyle(chart, pkg, path, resolveColor);
  const over = shapesOver(pkg, path, own, resources);
  if (!over) return read;
  return {
    ...read,
    ...(over.shapes.length > 0 ? { shapesOver: over.shapes } : {}),
    ...(over.whole ? {} : { undrawn: [...(read.undrawn ?? []), 'shapes'] }),
  };
}

/** The pictures a part names through its own relationships. */
function picturesOf(pkg: OpcPackage, path: string, resources: ResourceStore): ChartImageResolver {
  return (relId) => {
    const rel = pkg.getPartRelationships(path).find((r) => r.id === relId);
    const picture = rel && pkg.resolveRelatedPart(path, rel)?.data;
    return picture && resources.put(picture);
  };
}

/** The shapes drawn over the chart, which its `c:userShapes` names a part of its own for. */
function shapesOver(
  pkg: OpcPackage,
  path: string,
  { resolveColor, textDefaults, host, styles, readShapes }: ChartSurroundings,
  resources: ResourceStore,
): ChartShapesRead | undefined {
  const rel = pkg.getPartRelationships(path).find((r) => isOoxmlRel(r.type, 'chartUserShapes'));
  const part = rel && pkg.resolveRelatedPart(path, rel);
  if (!part) return undefined;
  return readShapes({
    xml: part.data,
    resolveColor,
    ...(textDefaults.themeFonts ? { themeFonts: textDefaults.themeFonts } : {}),
    lineWidths: host.themeLineWidths ?? [],
    fills: styles?.fills ?? [],
    effects: styles?.effects ?? [],
    resolveImage: picturesOf(pkg, part.path, resources),
  });
}

/**
 * §20.1.6.12 `a:themeOverride` — a chart pasted with its source formatting keeps
 * the colours, the fonts and the line, fill and effect styles it was made in, in a
 * part of its own.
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
  const fills = parseThemeFillStyles(theme);
  return {
    ...around,
    resolveColor:
      colors.size > 0
        ? makeColorResolver(new Map([...DEFAULT_THEME_PALETTE, ...colors]))
        : around.resolveColor,
    textDefaults: fonts.minor.latin
      ? { ...around.textDefaults, themeFonts: fonts, family: fonts.minor.latin }
      : around.textDefaults,
    host: {
      ...around.host,
      ownTheme: true,
      ...(widths.length > 0 ? { themeLineWidths: widths } : {}),
    },
    ...(fills.length > 0 ? { styles: { fills, effects: parseThemeEffectStyles(theme) } } : {}),
  };
}
