// A workbook as images of its sheets — what the SVG target draws: each sheet
// whole on a page of its own, laid out as its window shows it and cut down to
// what is drawn on it, rather than the pages it prints on.

import type { FontRegistry } from '@/core/font';
import type { SheetDoc } from '@/core/ir/sheet';
import type { ProjectSheetOptions } from '@/excel/sheet-to-flow';
import type { LaidOutDocument } from '@/layout/page-doc';
import type { StyledRenderOptions } from '@/pdf';
import { flowRenderOptions, withExactFaces } from '@/core/converter/project';
import { createFontMeasure } from '@/core/font';
import { projectSheetDoc } from '@/excel/sheet-to-flow';
import { fitPagesToContent } from '@/layout/fit-pages';
import { layoutStyledDocument } from '@/layout/styled-layout';

/** The room kept past a sheet's content, as the layout keeps it before it. */
const SHEET_IMAGE_PAD_PT = 2;

/**
 * The point size Excel's column-width unit is quoted at — its default theme
 * font is 11 pt, and 8.43 of its digits are the documented 64 px column.
 */
const DEFAULT_WORKBOOK_FONT_PT = 11;

/**
 * §18.3.1.13 — the Maximum Digit Width a column is measured in, of the face a
 * workbook is about to be drawn in: the width of its `0` at the default 11 pt.
 * Measured in another face, every column is laid out to one font's digit and
 * filled with another's.
 *
 * @param registry The faces the workbook is drawn in.
 * @returns The digit's width, in points.
 */
export function workbookDigitWidthPt(registry: FontRegistry): number {
  return createFontMeasure(registry.resolveByStyle(false, false).parsed).textWidthPt(
    '0',
    DEFAULT_WORKBOOK_FONT_PT,
  );
}

/**
 * Lay a workbook out as images of its sheets: the screen projection, one page a
 * sheet with room for all of it, each page then cut to its content.
 *
 * @param sheet   The workbook.
 * @param faces   The faces the sheets are measured and drawn in: the registry,
 *                one per family where the document names several, and the
 *                faces a font provider answered for a family by name.
 * @param options The projection's other knobs (reference date, file name, the
 *                render face's digit width).
 * @param render  The caller's own layout options, over the document's.
 * @returns One page per visible sheet, each as large as what it holds.
 */
export function layoutSheetImages(
  sheet: SheetDoc,
  faces: Pick<StyledRenderOptions, 'registry' | 'registriesByFamily'> & {
    readonly exactFaces?: ReadonlyMap<string, FontRegistry>;
  },
  options: Omit<ProjectSheetOptions, 'screen' | 'wholeSheetPages'> = {},
  render: Partial<StyledRenderOptions> = {},
): LaidOutDocument {
  const { exactFaces, ...registries } = faces;
  const flow = projectSheetDoc(sheet, { ...options, screen: true, wholeSheetPages: true });
  return fitPagesToContent(
    layoutStyledDocument(flow.body, {
      ...registries,
      ...withExactFaces(flowRenderOptions(flow), exactFaces),
      ...render,
    }),
    SHEET_IMAGE_PAD_PT,
  );
}
