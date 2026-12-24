// The drawing of a written sheet and the parts it leads to: its charts, its
// pictures, those its shapes are filled with, and the addresses they are linked to.

import type { Chart, LinkTarget, ShapeBlock, ShapeFill } from '@/core/document-model';
import type { ChartCellSource } from '@/core/drawingml/chart-caches';
import type { DrawnTextLoss } from '@/core/drawingml/text-xml';
import type { Loss } from '@/core/ir';
import type { Sheet, SheetChartRef, SheetDoc, SheetImageRef } from '@/core/ir/sheet';
import type { PartCollection, Relationship } from '@/core/opc';
import type { DrawnObject } from '@/excel/writer/drawing-xml';
import type { MediaParts } from '@/excel/writer/media';
import type { StoredCharts } from '@/excel/writer/stored-charts';
import type { TellUndrawn } from '@/core/drawingml/shape-losses';

import { chartLosses } from '@/core/drawingml/chart-losses';
import { chartSpaceLosses, chartSpaceXml } from '@/core/drawingml/chart-serializer';
import { gradFillXml, srgbXml } from '@/core/drawingml/fill-xml';
import { tellOnce, tellUnwritten } from '@/core/drawingml/shape-losses';
import { pictureFillXml } from '@/core/drawingml/shape-xml';
import { drawnParagraphsXml } from '@/core/drawingml/text-xml';
import { FEATURES } from '@/core/ir';
import { keptHref } from '@/core/links';
import { leadTo } from '@/core/opc';
import { withValuesOf } from '@/excel/writer/chart-values';
import {
  chartFrameXml,
  drawingGrid,
  drawingXml,
  nameXml,
  pictureXml,
  shapeXml,
} from '@/excel/writer/drawing-xml';

const OFFICE_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const CT_DRAWING = 'application/vnd.openxmlformats-officedocument.drawing+xml';
const CT_CHART = 'application/vnd.openxmlformats-officedocument.drawingml.chart+xml';

/** What the drawings of all sheets share. */
export interface DrawingContext {
  readonly parts: PartCollection;
  readonly media: MediaParts;
  readonly losses: Array<Loss>;
  /** The workbook's cells, which its charts name. */
  readonly cells: ChartCellSource;
  /** Its charts as its file had them. */
  readonly charts: StoredCharts;
  /** Whether the workbook has the theme its charts were read with. */
  readonly keepsTheme: boolean;
}

/**
 * Put a sheet's drawing in, with the parts it leads to.
 *
 * @param sheet The sheet.
 * @param doc   Its workbook.
 * @param ctx   What the drawings of all sheets share. What is not written, or not
 *              as it is, is told to its `losses`.
 * @returns The place of the drawing's part; undefined for a sheet with nothing on it.
 */
export function writeSheetDrawing(
  sheet: Sheet,
  doc: SheetDoc,
  ctx: DrawingContext,
): string | undefined {
  const drawing = new SheetDrawing(sheet, doc, ctx);
  sheet.charts?.forEach((chart, i) => drawing.addChart(chart, i + 1));
  sheet.images?.forEach((image, i) => drawing.addPicture(image, i + 1));
  sheet.shapes?.forEach((shape, i) => drawing.addShape(shape, i));
  return drawing.write();
}

/** What a drawing leads to: a part by its place in the package, or an address. */
interface Target {
  readonly kind: 'chart' | 'image' | 'hyperlink';
  readonly target: string;
  readonly isOutside?: true;
}

class SheetDrawing {
  private readonly objects: Array<DrawnObject> = [];
  private readonly targets: Array<Target> = [];
  private readonly tellOnce: TellUndrawn;
  private refusedLinks = 0;
  private refusedPictures = 0;

  constructor(
    private readonly sheet: Sheet,
    private readonly doc: SheetDoc,
    private readonly ctx: DrawingContext,
  ) {
    this.tellOnce = tellOnce(ctx.losses, `sheet "${sheet.name}"`);
  }

  addChart(ref: SheetChartRef, n: number): void {
    const chart = this.doc.chartData?.get(ref.chartPartPath);
    if (!chart) {
      this.lose('dropped', FEATURES.charts, 'a chart frame had no resolved data and was dropped');
      return;
    }
    const stored = this.ctx.charts.chartAt(ref.chartPartPath, chart);
    const target = stored ? this.ctx.parts.place(stored.part) : this.chartAnew(ref, chart);
    if (stored?.lacksCopies) {
      const detail =
        'cells have changed and a chart may plot them, by a name that is not worked out here: ' +
        'it is written without a copy of them, for a spreadsheet program to work out';
      this.lose('degraded', FEATURES.charts, detail);
    }
    const relId = this.lead({ kind: 'chart', target });
    const linkId = this.linkId(ref.link);
    this.objects.push({
      place: ref,
      xml: (id) => chartFrameXml(ref, nameXml(id, `Chart ${n}`, ref.altText, linkId), relId),
    });
  }

  // A chart from the tree, and what is not in it told.
  private chartAnew(ref: SheetChartRef, chart: Chart): string {
    const { cells, charts, parts, keepsTheme } = this.ctx;
    const unread = chart.type === 'unknown' ? [] : chartLosses(chart);
    for (const { severity, detail } of [...unread, ...chartSpaceLosses(chart, cells)]) {
      this.lose(severity, FEATURES.charts, detail);
    }
    const xml = chartSpaceXml(withValuesOf(chart, cells), cells, keepsTheme);
    const left = charts.leftOf(ref.chartPartPath, xml);
    if (left.length > 0) {
      this.lose('degraded', FEATURES.charts, `a chart is written anew, without ${left.join(', ')}`);
    }
    return parts.add('xl/charts/chart1.xml', CT_CHART, xml);
  }

  addPicture(image: SheetImageRef, n: number): void {
    const place = this.ctx.media.placeOf(image.resourceId);
    if (place === undefined) {
      this.refusedPictures++;
      return;
    }
    const relId = this.lead({ kind: 'image', target: place });
    const linkId = this.linkId(image.link);
    this.objects.push({
      place: image,
      xml: (id) => pictureXml(image, nameXml(id, `Picture ${n}`, image.altText, linkId), relId),
    });
  }

  addShape(shape: ShapeBlock, index: number): void {
    const { shapeOrder, shapeAnchors, screenOnlyShapes } = this.sheet;
    const { posH, posV } = shape.float ?? {};
    const { rotation60k } = shape.transform ?? {};
    const [order, anchor] = [shapeOrder?.[index], shapeAnchors?.[index]];
    const place: DrawnObject['place'] = {
      ...(posH?.offsetPt !== undefined ? { xPt: posH.offsetPt } : {}),
      ...(posV?.offsetPt !== undefined ? { yPt: posV.offsetPt } : {}),
      widthPt: shape.width,
      heightPt: shape.height,
      ...(rotation60k !== undefined ? { rotation60k } : {}),
      ...(screenOnlyShapes?.has(index) ? { screenOnly: true } : {}),
      ...(order !== undefined ? { order } : {}),
      ...(anchor ? { anchor } : {}),
    };
    tellUnwritten(shape, this.tellOnce);
    const linkId = this.linkId(shape.link);
    const fill = this.fillXml(shape.fill);
    const words = shape.text ? drawnParagraphsXml(shape.text.content, this.loseWords) : '';
    this.objects.push({
      place,
      xml: (id) =>
        shapeXml(
          shape,
          place,
          nameXml(id, `Shape ${index + 1}`, shape.altText, linkId),
          fill,
          words,
        ),
    });
  }

  private fillXml(fill: ShapeFill): string {
    if (fill.kind === 'picture') {
      const { imageResource } = fill;
      const place = imageResource && this.ctx.media.placeOf(imageResource);
      if (place === undefined) this.refusedPictures++;
      else return pictureFillXml(fill, this.lead({ kind: 'image', target: place }));
    }
    if (fill.kind === 'gradient' && fill.gradient) return gradFillXml(fill.gradient, fill.alpha);
    return fill.kind === 'solid' && fill.colorHex !== undefined
      ? `<a:solidFill>${srgbXml(fill.colorHex, fill.alpha)}</a:solidFill>`
      : '<a:noFill/>';
  }

  // A shape that says nothing the tree cannot hold loses nothing here.
  private readonly loseWords = (what: DrawnTextLoss): void => {
    const isGone = what === 'a drawing' || what === 'an equation' || what === 'a note';
    const severity = isGone ? 'dropped' : 'degraded';
    this.tellOnce(severity, FEATURES.shapes, `${what} in the text of a shape`);
  };

  /** The drawing's part, after all that is on it. */
  write(): string | undefined {
    if (this.refusedPictures > 0) {
      this.lose(
        'dropped',
        FEATURES.images,
        `${this.refusedPictures} picture(s) of a kind a workbook cannot hold are not written`,
      );
    }
    if (this.refusedLinks > 0) {
      this.lose(
        'degraded',
        FEATURES.hyperlinks,
        `${this.refusedLinks} drawing(s) are written without their link, whose target has a disallowed scheme`,
      );
    }
    if (this.objects.length === 0) return undefined;
    const { grid } = this.sheet;
    const tracks = drawingGrid(grid, this.doc.styles);
    const xml = drawingXml(this.objects, tracks, grid.chartSheet === true);
    const place = this.ctx.parts.add('xl/drawings/drawing1.xml', CT_DRAWING, xml);
    this.ctx.parts.relate(
      place,
      this.targets.map(({ kind, target, isOutside }, i): Relationship => {
        const [id, type] = [relationshipId(i), `${OFFICE_REL}/${kind}`];
        return kind === 'hyperlink'
          ? { id, type, target, targetMode: isOutside ? 'External' : 'Internal' }
          : leadTo(place, id, type, target);
      }),
    );
    return place;
  }

  // The id of what the drawing leads to; the same for the same.
  private lead(to: Target): string {
    const known = this.targets.findIndex((t) => t.kind === to.kind && t.target === to.target);
    return relationshipId(known < 0 ? this.targets.push(to) - 1 : known);
  }

  // A place in the workbook stands in the file as Excel writes it, `#Sheet2!A1`.
  private linkId({ href, anchor }: LinkTarget = {}): string | undefined {
    if (href === undefined) {
      return anchor && this.lead({ kind: 'hyperlink', target: `#${anchor}` });
    }
    if (keptHref(href) === undefined) {
      this.refusedLinks++;
      return undefined;
    }
    return this.lead({ kind: 'hyperlink', target: href, isOutside: true });
  }

  private lose(severity: Loss['severity'], feature: string, detail: string): void {
    this.ctx.losses.push({ severity, feature, detail, where: `sheet "${this.sheet.name}"` });
  }
}

const relationshipId = (index: number): string => `rId${index + 1}`;
