// ECMA-376 Part 1 §20.5 — what lies over the cells of a written sheet: each
// drawing or group of them in its anchor, one after another as they are painted.

import type {
  SheetCellAnchor,
  SheetCellPoint,
  SheetChartRef,
  SheetDoc,
  SheetImageRef,
} from '@/core/ir/sheet';
import type { ParsedWorksheet } from '@/core/spreadsheet-model';
import type { ShapeBlock } from '@/core/document-model';
import type { SheetBox } from '@/excel/drawing-group';

import { shadowXml } from '@/core/drawingml/fill-xml';
import { bodyPrXml, geomXml, lineXml, srcRectXml, turnAttrs } from '@/core/drawingml/shape-xml';
import { unanchored } from '@/excel/drawing-group';
import { columnUnitTwips } from '@/excel/print-model';
import { anchorBox, cellsUnder, makeColWidthPt, makeRowHeightPt } from '@/excel/sheet-drawing';
import { DRAWING_NS, R_NS, XML_DECL, escapeAttr } from '@/excel/writer/xml';

const EMU_PER_PT = 12700; // §20.1.2.1
const XDR_NS = 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing';
const CHART_NS = 'http://schemas.openxmlformats.org/drawingml/2006/chart';

/** The grid a drawing is anchored to: how wide each column is, how high each row. */
export interface DrawingGrid {
  readonly colWidthPt: (col: number) => number;
  readonly rowHeightPt: (row: number) => number;
}

/**
 * The grid of a sheet.
 *
 * @param sheet  The sheet.
 * @param styles The workbook's styles, whose Normal font its columns are measured in.
 * @returns Its columns and rows.
 */
export const drawingGrid = (sheet: ParsedWorksheet, styles: SheetDoc['styles']): DrawingGrid => ({
  colWidthPt: makeColWidthPt(sheet, columnUnitTwips(styles)),
  rowHeightPt: makeRowHeightPt(sheet),
});

/** Where a drawing stands: by its anchor or by its frame in points. */
type Place = Pick<
  SheetChartRef,
  'xPt' | 'yPt' | 'widthPt' | 'heightPt' | 'anchor' | 'screenOnly' | 'order'
> &
  Pick<SheetImageRef, 'rotation60k'>;

/** A drawing and what it is written as. */
export interface DrawnObject {
  /** Where it stands. The anchor of one in a group is the group's. */
  readonly place: Place;
  /** Its element, by the number it goes by in the drawing. */
  readonly xml: (id: number) => string;
}

/**
 * Write a sheet's drawing.
 *
 * @param objects      What it holds. Where each of them says its place among the
 *                     others they are written in that order, else as they are given;
 *                     those whose places are parts of one place are a group.
 * @param grid         The sheet's columns and rows.
 * @param onChartSheet Whether the sheet is nothing but its chart, which has no
 *                     cells to be held by.
 * @returns The part's XML.
 */
export function drawingXml(
  objects: ReadonlyArray<DrawnObject>,
  grid: DrawingGrid,
  onChartSheet: boolean,
): string {
  const isOrdered = objects.every(({ place }) => place.order !== undefined);
  const groups = new Map<number, Array<Numbered>>();
  const anchors: Array<{ readonly order: number; readonly xml: string }> = [];
  objects.forEach((object, i) => {
    const order = isOrdered ? object.place.order! : i;
    const numbered = { ...object, id: i + 2, order };
    const first = Math.floor(order);
    if (order !== first) groups.set(first, [...(groups.get(first) ?? []), numbered]);
    else
      anchors.push({
        order,
        xml: anchorXml(object.place, object.xml(i + 2), i, grid, onChartSheet),
      });
  });
  for (const [order, members] of groups) {
    const { place, xml } = groupOf(members, grid, objects.length + 2 + order);
    anchors.push({ order, xml: anchorXml(place, xml, 0, grid, onChartSheet) });
  }
  anchors.sort((a, b) => a.order - b.order);
  return (
    `${XML_DECL}<xdr:wsDr xmlns:xdr="${XDR_NS}" xmlns:a="${DRAWING_NS}" xmlns:r="${R_NS}">` +
    `${anchors.map(({ xml }) => xml).join('')}</xdr:wsDr>`
  );
}

type Numbered = DrawnObject & { readonly id: number; readonly order: number };

// §20.5.2.17 `xdr:grpSp` — the members of a group in the order they are painted. Their
// frames are written as they stand on the sheet: the space of the group is the box of
// it, and no group stands in another. One that is alone has cells of its own.
function groupOf(
  members: ReadonlyArray<Numbered>,
  { colWidthPt, rowHeightPt }: DrawingGrid,
  id: number,
): { readonly place: Place; readonly xml: string } {
  const inOrder = [...members].sort((a, b) => a.order - b.order);
  const xml = inOrder.map((member) => member.xml(member.id)).join('');
  const { anchor, ...alone } = inOrder[0]!.place;
  if (inOrder.length === 1) {
    return { place: anchor === 'absolute' ? { ...alone, anchor } : alone, xml };
  }
  const held = typeof anchor === 'object' ? anchorBox(anchor, colWidthPt, rowHeightPt) : undefined;
  const box = held ?? boxAround(inOrder.map(({ place }) => place));
  const at = (off: string, ext: string): string =>
    `<a:${off} x="${emu(box.xPt)}" y="${emu(box.yPt)}"/>` +
    `<a:${ext} cx="${emu(box.widthPt)}" cy="${emu(box.heightPt)}"/>`;
  return {
    place: {
      ...box,
      ...(anchor && (held || anchor === 'absolute') ? { anchor } : {}),
      ...(alone.screenOnly ? { screenOnly: true } : {}),
    },
    xml:
      `<xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id="${id}" name="Group ${id}"/><xdr:cNvGrpSpPr/>` +
      `</xdr:nvGrpSpPr><xdr:grpSpPr><a:xfrm>${at('off', 'ext')}${at('chOff', 'chExt')}</a:xfrm>` +
      `</xdr:grpSpPr>${xml}</xdr:grpSp>`,
  };
}

function boxAround(places: ReadonlyArray<Place>): SheetBox {
  const boxes = places.map(standingBox);
  const [xPt, yPt] = [Math.min(...boxes.map((b) => b.xPt)), Math.min(...boxes.map((b) => b.yPt))];
  return {
    xPt,
    yPt,
    widthPt: Math.max(...boxes.map((b) => b.xPt + b.widthPt)) - xPt,
    heightPt: Math.max(...boxes.map((b) => b.yPt + b.heightPt)) - yPt,
  };
}

// The box a drawing takes up as it stands, turned by the quarter nearest to its turn.
function standingBox({ xPt = 0, yPt = 0, widthPt, heightPt, rotation60k = 0 }: Place): SheetBox {
  return unanchored({ xPt, yPt, widthPt, heightPt }, { rotation60k });
}

const emu = (pt: number): number => Math.round(pt * EMU_PER_PT);
const emuOnSheet = (pt: number): number => Math.max(0, emu(pt));

// §20.5.2.1/.24/.33 — a drawing where it stands on the sheet: held by the cells
// it was anchored to, or by those under it where only its place is known. Written
// in points instead, the charts of our probe x9y stood a quarter too narrow in
// Excel for Mac and off their cells: its default column is wider than the 64
// pixels it is taken for here. One that says no place is anchored to the first
// column, below those before it.
function anchorXml(
  place: Place,
  content: string,
  index: number,
  { colWidthPt, rowHeightPt }: DrawingGrid,
  onChartSheet: boolean,
): string {
  const { xPt, yPt, screenOnly } = place;
  const isPlaced = xPt !== undefined && yPt !== undefined;
  const box = standingBox(place);
  const cells: SheetCellAnchor | undefined = onChartSheet
    ? undefined
    : typeof place.anchor === 'object'
      ? place.anchor
      : !isPlaced
        ? { from: { col: 0, colOffPt: 0, row: index * 16, rowOffPt: 0 } }
        : place.anchor === 'absolute'
          ? undefined
          : cellsUnder(box, colWidthPt, rowHeightPt);
  const point = (tag: 'from' | 'to', at: SheetCellPoint): string =>
    `<xdr:${tag}><xdr:col>${at.col}</xdr:col><xdr:colOff>${emuOnSheet(at.colOffPt)}</xdr:colOff>` +
    `<xdr:row>${at.row}</xdr:row><xdr:rowOff>${emuOnSheet(at.rowOffPt)}</xdr:rowOff></xdr:${tag}>`;
  const ext = `<xdr:ext cx="${emu(box.widthPt)}" cy="${emu(box.heightPt)}"/>`;
  const [name, held] = !cells
    ? ['absoluteAnchor', `<xdr:pos x="${emuOnSheet(box.xPt)}" y="${emuOnSheet(box.yPt)}"/>${ext}`]
    : cells.to
      ? ['twoCellAnchor', point('from', cells.from) + point('to', cells.to)]
      : ['oneCellAnchor', point('from', cells.from) + ext];
  const editAs = cells?.to && cells.editAs ? ` editAs="${cells.editAs}"` : '';
  return (
    `<xdr:${name}${editAs}>${held}${content}` +
    `<xdr:clientData${screenOnly ? ' fPrintsWithSheet="0"' : ''}/></xdr:${name}>`
  );
}

// §20.1.7.4 `a:off`, §20.1.7.3 `a:ext` — the frame of a drawing before it is turned. One
// in its own anchor is where that puts it, one of a group where this does.
const frameXml = ({
  xPt = 0,
  yPt = 0,
  widthPt,
  heightPt,
}: Pick<Place, 'xPt' | 'yPt' | 'widthPt' | 'heightPt'>): string =>
  `<a:off x="${emu(xPt)}" y="${emu(yPt)}"/><a:ext cx="${emu(widthPt)}" cy="${emu(heightPt)}"/>`;

/**
 * §20.5.2.16 `xdr:graphicFrame` — a chart's.
 *
 * @param chart The frame.
 * @param n     Which of the sheet's charts it is, from 1.
 * @param relId What the chart's part goes by in the drawing's relationships.
 * @param id    The number the frame goes by in the drawing.
 * @returns The element.
 */
export const chartFrameXml = (chart: SheetChartRef, n: number, relId: string, id: number): string =>
  '<xdr:graphicFrame macro="">' +
  `<xdr:nvGraphicFramePr><xdr:cNvPr id="${id}" name="Chart ${n}"/>` +
  '<xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>' +
  `<xdr:xfrm>${frameXml(chart)}</xdr:xfrm>` +
  `<a:graphic><a:graphicData uri="${CHART_NS}"><c:chart xmlns:c="${CHART_NS}" r:id="${relId}"/>` +
  '</a:graphicData></a:graphic></xdr:graphicFrame>';

/**
 * §20.1.2.2.8 `xdr:cNvPr` — the name of a picture or a shape, what it shows in
 * words, and where a click on it leads.
 *
 * @param id     The number it goes by in the drawing.
 * @param name   Its name.
 * @param words  What it shows.
 * @param linkId What the link's target goes by in the drawing's relationships.
 * @returns The element.
 */
export const nameXml = (
  id: number,
  name: string,
  words: string | undefined,
  linkId: string | undefined,
): string =>
  `<xdr:cNvPr id="${id}" name="${name}"${words ? ` descr="${escapeAttr(words)}"` : ''}` +
  (linkId === undefined ? '/>' : `><a:hlinkClick r:id="${linkId}"/></xdr:cNvPr>`);

/**
 * §20.5.2.25 `xdr:pic` — a picture, the part of it that is shown, and what is
 * painted behind it and ruled round it.
 *
 * @param image The picture.
 * @param name  Its `xdr:cNvPr`.
 * @param relId What its bytes go by in the drawing's relationships.
 * @returns The element.
 */
export function pictureXml(image: SheetImageRef, name: string, relId: string): string {
  const { crop, fillHex, outline } = image;
  const solid = (hex: string): string => `<a:solidFill><a:srgbClr val="${hex}"/></a:solidFill>`;
  return (
    `<xdr:pic><xdr:nvPicPr>${name}` +
    '<xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr></xdr:nvPicPr>' +
    `<xdr:blipFill><a:blip r:embed="${relId}"/>${srcRectXml(crop)}` +
    '<a:stretch><a:fillRect/></a:stretch></xdr:blipFill>' +
    `<xdr:spPr><a:xfrm${turnAttrs(image)}>${frameXml(image)}</a:xfrm>` +
    '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>' +
    (fillHex ? solid(fillHex) : '') +
    (outline ? `<a:ln w="${emu(outline.widthPt)}">${solid(outline.colorHex)}</a:ln>` : '') +
    '</xdr:spPr></xdr:pic>'
  );
}

/**
 * §20.5.2.29 `xdr:sp` — a shape with its words, or §20.5.2.13 `xdr:cxnSp`, a line that
 * is a connector.
 *
 * @param shape   The shape.
 * @param place   Where it stands.
 * @param name    Its `xdr:cNvPr`.
 * @param fill    What it is filled with.
 * @param words   The `a:p` elements of its words.
 * @returns The element.
 */
export function shapeXml(
  shape: ShapeBlock,
  place: Place,
  name: string,
  fill: string,
  words: string,
): string {
  const { transform, geometry, line, shadow, text } = shape;
  const look =
    `<xdr:spPr><a:xfrm${turnAttrs(transform)}>${frameXml(place)}</a:xfrm>${geomXml(geometry)}` +
    `${fill}${line ? lineXml(line) : ''}${shadowXml(shadow)}</xdr:spPr>`;
  if (!text && /Connector\d$/.test(geometry.preset ?? '')) {
    return `<xdr:cxnSp macro=""><xdr:nvCxnSpPr>${name}<xdr:cNvCxnSpPr/></xdr:nvCxnSpPr>${look}</xdr:cxnSp>`;
  }
  const box = text?.isFitted ? { ...text, autoFit: true } : text;
  return (
    `<xdr:sp macro="" textlink=""><xdr:nvSpPr>${name}<xdr:cNvSpPr/></xdr:nvSpPr>${look}` +
    (box ? `<xdr:txBody>${bodyPrXml(box, 'a:bodyPr')}<a:lstStyle/>${words}</xdr:txBody>` : '') +
    '</xdr:sp>'
  );
}
