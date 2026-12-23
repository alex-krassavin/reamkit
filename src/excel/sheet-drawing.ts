// Sheet drawings (ECMA-376 §20.5 SpreadsheetDrawingML): the worksheet's
// <drawing r:id> points at xl/drawings/drawingN.xml, whose anchors place
// graphic frames over the grid. v1 extracts CHART frames only (shapes and
// images on sheets stay out of scope) and renders each chart as a block after
// the sheet's table — in the order the drawing writes them, sized from the
// cell-range anchor.

import { XMLParser } from 'fast-xml-parser';
import type { OpcPackage } from '@/core/opc';
import type { PoNode } from '@/core/po-helpers';
import type { ParsedWorksheet } from '@/core/spreadsheet-model';
import type { ImageCrop, ShapeTransform } from '@/core/document-model';
import type { SheetCellAnchor, SheetCellPoint } from '@/core/ir/sheet';
import type { SheetBox } from '@/excel/drawing-group';
import type { DrawingName } from '@/excel/drawing-name';

import { isTurned, turnWithin } from '@/core/drawingml/group-turn';
import { emuToPt } from '@/core/ir';
import { percentValue, poChildren, poIsLocal, poTag } from '@/core/po-helpers';
import { parseXml } from '@/core/opc/part-xml';
import { srcRectCrop } from '@/core/drawingml/fill-parser';
import { drawingName } from '@/excel/drawing-name';
import { groupMembers, unanchored } from '@/excel/drawing-group';
import {
  DEFAULT_ROW_TWIPS,
  TWIPS_PER_EXCEL_CHAR,
  columnTwips,
  defaultColumnTwips,
} from '@/excel/print-model';

const CHART_URI = 'http://schemas.openxmlformats.org/drawingml/2006/chart';

/** §20.5 — a chart frame anchored over the grid, sized from its cell-range anchor. */
export interface SheetChartRef extends DrawingName {
  /**
   * The resolved chart part path (`'xl/charts/chart1.xml'`) — globally unique, used
   * as the FlowDoc charts key and the `ChartBlock.chartRelId`.
   */
  readonly chartPartPath: string;
  readonly widthPt: number;
  readonly heightPt: number;
  /**
   * Where the anchor puts the frame, in points from the grid's top-left. A
   * chart is anchored over the sheet like any other drawing; placed in the flow
   * instead it lands at the left margin, below everything, and on whatever page
   * that turns out to be.
   */
  readonly xPt: number;
  readonly yPt: number;
  /** What it is anchored to, or the group it is in. */
  readonly anchor?: SheetCellAnchor | 'absolute';
  /** Its anchor's place among the drawing's anchors — see {@link anchorOrder}. */
  readonly order: number;
  /**
   * §20.5.2.3 `<xdr:clientData fPrintsWithSheet="0">` — on the sheet, not on
   * its paper: the window shows it, a print leaves it out.
   */
  readonly screenOnly?: true;
}

/**
 * §20.5.2.1 `xdr:pic` — a picture anchored over the grid. The reader reads the
 * resolved media part's bytes into the SheetDoc resource store.
 */
export interface SheetPicture extends DrawingName {
  /** The resolved media part path; the reader loads its bytes into the resource store. */
  readonly imagePartPath: string;
  readonly widthPt: number;
  readonly heightPt: number;
  /** Where the anchor puts it, in points from the grid's top-left. */
  readonly xPt: number;
  readonly yPt: number;
  /** Its anchor's place among the drawing's anchors — see {@link anchorOrder}. */
  readonly order: number;
  /**
   * §20.5.2.3 `<xdr:clientData fPrintsWithSheet="0">` — on the sheet, not on
   * its paper: the window shows it, a print leaves it out.
   */
  readonly screenOnly?: true;
  /** §20.1.7.6 `a:xfrm @rot` — the picture's turn about its centre (1/60000°, clockwise). */
  readonly rotation60k?: number;
  /** §20.1.7.6 `a:xfrm @flipH/@flipV` — the picture drawn mirrored. */
  readonly flipH?: boolean;
  readonly flipV?: boolean;
  /** The part of the picture its frame shows. */
  readonly crop?: ImageCrop;
  /** What it is anchored to, or the group it is in. */
  readonly anchor?: SheetCellAnchor | 'absolute';
}

/** Both kinds of anchored frame the drawing yields, each in document order. */
export interface SheetDrawing {
  readonly charts: Array<SheetChartRef>;
  readonly pictures: Array<SheetPicture>;
  /** How many pictures the file only names a place for, outside of it (§20.1.8.13 `r:link`). */
  readonly linked: number;
}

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
  removeNSPrefix: true,
  parseTagValue: false,
});

// The part as it is written, elements in order and `mc:AlternateContent` whole,
// where `parseXml` leaves the fallback in its place.
const asWritten = new XMLParser({
  ignoreAttributes: false,
  attributeNamePrefix: '@_',
  preserveOrder: true,
  maxNestedTags: 1000,
});

const TWIPS_PER_PT = 20;

/** §20.5.2.1/.24/.33 — the three ways a drawing is anchored to the sheet. */
const ANCHOR_KINDS = ['twoCellAnchor', 'oneCellAnchor', 'absoluteAnchor'] as const;

/**
 * Whether a drawing's child is one of its anchors, under whatever prefix.
 *
 * @param node A child of `xdr:wsDr`.
 */
export function isSheetAnchor(node: PoNode): boolean {
  return ANCHOR_KINDS.some((kind) => poIsLocal(node, kind));
}

/**
 * §20.5.2.35 — where each of a drawing's anchors stands among them all, listed
 * by kind: the k-th `oneCellAnchor` is at `order.get('oneCellAnchor')[k]`.
 * Excel paints a drawing's objects in that order, whatever their kind and
 * whatever row they are anchored at: our probe x8f writes a shape, a picture,
 * a shape, a picture and a chart, each over the one before and each anchored
 * higher up, and Excel's PDF paints them in that order. Painted chart first,
 * then pictures, then shapes, each by its row, every overlap came out the
 * other way up.
 *
 * @param drawingXml The drawing part bytes.
 * @returns The anchors and their places, by local anchor name.
 */
function anchorOrder(drawingXml: Uint8Array): Map<string, Array<{ place: number; node: PoNode }>> {
  const order = new Map<string, Array<{ place: number; node: PoNode }>>();
  const wsDr = parseXml(drawingXml).find((n) => poIsLocal(n, 'wsDr'));
  let place = 0;
  for (const child of poChildren(wsDr)) {
    if (!isSheetAnchor(child)) continue;
    const kind = localName(child);
    order.set(kind, [...(order.get(kind) ?? []), { place: place++, node: child }]);
  }
  return order;
}

/**
 * Where the drawing part keeps the place of a legacy shape among its own: a
 * hidden `xdr:sp` that names it (`a14:compatExt spid`), as Excel writes one for
 * every embedded object and control. Its anchor mostly stands inside an
 * `mc:AlternateContent`, which {@link anchorOrder} passes over, so such a shape
 * is placed right under the next of the anchors that are counted.
 *
 * @param drawingXml The drawing part bytes.
 * @returns The places, by shape id without its `_x0000_s`.
 */
export function legacyShapePlaces(drawingXml: Uint8Array): ReadonlyMap<string, number> {
  const places = new Map<string, number>();
  const visit = (node: PoNode, place: number): void => {
    if (poIsLocal(node, 'compatExt')) {
      const spid = asRecord(node)['@_spid'];
      if (typeof spid === 'string') places.set(spid.replace(/^_x0000_s/, ''), place);
    }
    for (const child of poChildren(node)) visit(child, place);
  };
  const nodes = asWritten.parse(new TextDecoder().decode(drawingXml)) as Array<PoNode>;
  const wsDr = nodes.find((n) => poIsLocal(n, 'wsDr'));
  let place = 0;
  for (const child of poChildren(wsDr)) {
    if (isSheetAnchor(child)) visit(child, place++);
    // Over the last member of a group in the anchor before (see groupMembers).
    else visit(child, place - 1e-6);
  }
  return places;
}

/** An element's name without its prefix. */
function localName(node: PoNode): string {
  return (poTag(node) ?? '').split(':').pop()!;
}

/** An object of a group, in the form the anchors of this module are read in. */
function asRecord(node: PoNode): Record<string, unknown> {
  const out: Record<string, unknown> = {};
  for (const [name, value] of Object.entries((node[':@'] ?? {}) as Record<string, unknown>)) {
    out[`@_${name.replace(/^@_(?:[^:]*:)?/, '')}`] = value;
  }
  for (const child of poChildren(node)) {
    if (poTag(child) !== undefined) out[localName(child)] = asRecord(child);
  }
  return out;
}

/**
 * Parse a `xl/drawings/drawingN.xml` part (§20.5.2.35/.33/.1 — `xdr:twoCellAnchor`
 * / `oneCellAnchor` / `absoluteAnchor`) into the {@link SheetDrawing} it yields.
 * Each anchor frames either a chart (`graphicFrame`) or a picture (`xdr:pic`); both
 * are sized from the anchor and returned anchor-ordered.
 *
 * @param drawingXml      The drawing part bytes.
 * @param drawingPartPath The drawing part path, for resolving its relationships.
 * @param pkg             The OPC package, used to resolve relId → part path.
 * @param worksheet       The host worksheet, for the column/row track geometry.
 * @param colUnitTwips    The unit its columns are measured in (columnUnitTwips).
 */
export function parseSheetDrawing(
  drawingXml: Uint8Array,
  drawingPartPath: string,
  pkg: OpcPackage,
  worksheet: ParsedWorksheet,
  colUnitTwips?: number,
): SheetDrawing {
  const tree = parser.parse(new TextDecoder().decode(drawingXml)) as Record<string, unknown>;
  const root = tree['wsDr'];
  if (!root || typeof root !== 'object') return { charts: [], pictures: [], linked: 0 };
  const rootObj = root as Record<string, unknown>;
  const colWidthPt = makeColWidthPt(worksheet, colUnitTwips);
  const rowHeightPt = makeRowHeightPt(worksheet);
  const rels = pkg.getPartRelationships(drawingPartPath);
  const partPathOf = (relId: string): string | undefined => {
    const rel = rels.find((r) => r.id === relId);
    return rel ? pkg.resolveRelatedPart(drawingPartPath, rel)?.path : undefined;
  };

  const charts: Array<SheetChartRef> = [];
  const pictures: Array<SheetPicture> = [];
  let linked = 0;
  const places = anchorOrder(drawingXml);
  // One chart or picture, in the box it stands in; anything else is not ours.
  const place = (
    holder: Record<string, unknown>,
    box: SheetBox,
    order: number,
    screenOnly: { readonly screenOnly?: true },
    node: PoNode | undefined,
    groupTurn?: ShapeTransform,
    anchor?: SheetCellAnchor | 'absolute',
  ): void => {
    if (!(box.widthPt > 0 && box.heightPt > 0)) return;
    const chartRelId = chartRelIdOf(holder);
    const picRelId = chartRelId ? undefined : picRelIdOf(holder);
    const relId = chartRelId ?? picRelId;
    // §20.1.2.2.8 `cNvPr@hidden` — the object says it is not to be shown.
    if (isHiddenDrawing(holder, chartRelId ? 'graphicFrame' : 'pic')) return;
    if (relId === undefined) {
      if (blipFillChild(holder, 'blip')?.['@_link']) linked++;
      return;
    }
    const path = partPathOf(relId);
    if (!path) return;
    if (chartRelId) {
      charts.push({
        chartPartPath: path,
        ...drawingName(node, rels),
        ...box,
        ...(anchor ? { anchor } : {}),
        order,
        ...screenOnly,
      });
      return;
    }
    // §20.1.7.6 — a turned picture stands in its anchor as a turned
    // shape does (sheet-shape-parser): about the anchor's centre, the
    // anchor being its frame turned back by the quarter its turn rounds
    // to. Excel's PDF of our probe x8e draws a picture turned 38° at its
    // full size in its anchor, one turned 90° along an anchor twice as
    // tall as wide, and a 180° turn and a flipH mirrored. Read for the
    // anchor alone, tdf169496_hidden_graphic.xlsx's airplane, turned 180°,
    // flew up the page where both references fly it down. A group's picture
    // has no anchor: its `a:xfrm` is the frame itself, before it is turned.
    const own = pictureTransform(holder);
    const crop = pictureCropOf(holder);
    pictures.push({
      imagePartPath: path,
      ...(crop ? { crop } : {}),
      ...drawingName(node, rels),
      ...(groupTurn ? box : unanchored(box, own)),
      ...(anchor ? { anchor } : {}),
      order,
      ...screenOnly,
      ...(groupTurn && isTurned(groupTurn) ? turnWithin(groupTurn, own) : own),
    });
  };
  for (const kind of ANCHOR_KINDS) {
    for (const [k, anchor] of asArray(rootObj[kind]).entries()) {
      if (!anchor || typeof anchor !== 'object') continue;
      const a = anchor as Record<string, unknown>;
      const from = cellMarker(a['from']);
      let widthPt = 0;
      let heightPt = 0;
      if (kind === 'twoCellAnchor') {
        const to = cellMarker(a['to']);
        if (!from || !to) continue;
        widthPt = spanPt(from.col, from.colOffPt, to.col, to.colOffPt, colWidthPt);
        heightPt = spanPt(from.row, from.rowOffPt, to.row, to.rowOffPt, rowHeightPt);
      } else {
        const ext = a['ext'];
        if (!ext || typeof ext !== 'object') continue;
        const e = ext as Record<string, unknown>;
        widthPt = emuToPt(num(e['@_cx']) ?? 0);
        heightPt = emuToPt(num(e['@_cy']) ?? 0);
      }
      if (widthPt <= 0 || heightPt <= 0) continue;
      const ordered = places.get(kind)?.[k];
      const order = ordered?.place ?? Number.MAX_SAFE_INTEGER;
      // The anchor's own origin: every track before it, plus its offset into
      // the one it starts in. §20.5.2.1 `absoluteAnchor` names no cell at all —
      // it carries the position outright, in EMU from the grid origin
      // (absolute-anchor-over-empty-sheet.xlsx puts its logo 351pt across and
      // 520pt down an otherwise empty sheet).
      const posRaw = kind === 'absoluteAnchor' ? a['pos'] : undefined;
      const posNode =
        posRaw && typeof posRaw === 'object' ? (posRaw as Record<string, unknown>) : undefined;
      const xPt = posNode
        ? emuToPt(num(posNode['@_x']) ?? 0)
        : from
          ? spanPt(0, 0, from.col, from.colOffPt, colWidthPt)
          : 0;
      const yPt = posNode
        ? emuToPt(num(posNode['@_y']) ?? 0)
        : from
          ? spanPt(0, 0, from.row, from.rowOffPt, rowHeightPt)
          : 0;
      if (!onTheSheet(xPt, yPt)) continue;
      const screenOnly = !printsWithSheet(a['clientData']) ? { screenOnly: true as const } : {};

      const box = { xPt, yPt, widthPt, heightPt };
      const drawing = poChildren(ordered?.node).find(
        (c) => poIsLocal(c, 'pic') || poIsLocal(c, 'graphicFrame'),
      );
      const held = cellAnchor(kind, a, from);
      place(a, box, order, screenOnly, drawing, undefined, held);
      // §20.5.2.17 — …and what the anchor's group holds, if it frames one.
      if (ordered) {
        for (const member of groupMembers(ordered.node, box, order)) {
          const node = { [localName(member.node)]: asRecord(member.node) };
          place(node, member.box, member.order, screenOnly, member.node, member.groupTurn, held);
        }
      }
    }
  }
  charts.sort((x, y) => x.order - y.order);
  pictures.sort((x, y) => x.order - y.order);
  return { charts, pictures, linked };
}

/**
 * §20.5.2.3 `<xdr:clientData fPrintsWithSheet>` — whether the drawing prints
 * with the sheet, which it does unless this says otherwise. A template's tip
 * for whoever fills it in says otherwise: simple-monthly-budget.xlsx keeps a
 * "Need to add more entries?" box under its table for the window only, and
 * printed it ran past the bottom margin of a page LibreOffice prints without.
 *
 * @param clientData The anchor's parsed `<xdr:clientData>`, if any.
 */
export function printsWithSheet(clientData: unknown): boolean {
  if (!clientData || typeof clientData !== 'object') return true;
  const flag = (clientData as Record<string, unknown>)['@_fPrintsWithSheet'];
  return flag !== '0' && flag !== 'false';
}

// §20.1.2.2.8 `<xdr:cNvPr hidden="1"/>` — "Specifies whether this DrawingML
// object shall be displayed", default false. Reached through whichever
// non-visual wrapper the object carries (xdr:nvPicPr / xdr:nvGraphicFramePr),
// which removeNSPrefix flattens to nvPicPr / nvGraphicFramePr.
function isHiddenDrawing(anchor: Record<string, unknown>, kind: 'pic' | 'graphicFrame'): boolean {
  const node = anchor[kind];
  if (!node || typeof node !== 'object') return false;
  const nv = (node as Record<string, unknown>)[kind === 'pic' ? 'nvPicPr' : 'nvGraphicFramePr'];
  if (!nv || typeof nv !== 'object') return false;
  const cNvPr = (nv as Record<string, unknown>)['cNvPr'];
  if (!cNvPr || typeof cNvPr !== 'object') return false;
  const hidden = (cNvPr as Record<string, unknown>)['@_hidden'];
  return hidden === '1' || hidden === 'true' || hidden === true;
}

/**
 * `xdr:pic/xdr:spPr/a:xfrm` → the picture's turn and flips, what of them it states.
 *
 * @param anchor The parsed anchor holding the picture.
 */
function pictureTransform(
  anchor: Record<string, unknown>,
): Pick<SheetPicture, 'rotation60k' | 'flipH' | 'flipV'> {
  const pic = anchor['pic'];
  const spPr =
    pic && typeof pic === 'object' ? (pic as Record<string, unknown>)['spPr'] : undefined;
  const xfrm =
    spPr && typeof spPr === 'object' ? (spPr as Record<string, unknown>)['xfrm'] : undefined;
  if (!xfrm || typeof xfrm !== 'object') return {};
  const x = xfrm as Record<string, unknown>;
  const rot = num(x['@_rot']);
  const on = (v: unknown): boolean => v === '1' || v === 'true';
  return {
    ...(rot !== undefined && rot % 21600000 !== 0 ? { rotation60k: rot } : {}),
    ...(on(x['@_flipH']) ? { flipH: true as const } : {}),
    ...(on(x['@_flipV']) ? { flipV: true as const } : {}),
  };
}

// xdr:pic → xdr:blipFill → <kind> (removeNSPrefix → pic/blipFill/<kind>).
function blipFillChild(
  anchor: Record<string, unknown>,
  kind: 'blip' | 'srcRect',
): Record<string, unknown> | undefined {
  const pic = anchor['pic'];
  if (!pic || typeof pic !== 'object') return undefined;
  const blipFill = (pic as Record<string, unknown>)['blipFill'];
  if (!blipFill || typeof blipFill !== 'object') return undefined;
  const child = (blipFill as Record<string, unknown>)[kind];
  return child && typeof child === 'object' ? (child as Record<string, unknown>) : undefined;
}

// §20.1.8.55 `a:srcRect` — the part of the picture its frame shows.
// cell-anchored-hidden-shapes.xlsx shows the middle quarter of its file, and
// read without it the whole of it stood squeezed into the frame.
function pictureCropOf(anchor: Record<string, unknown>): ImageCrop | undefined {
  const rect = blipFillChild(anchor, 'srcRect');
  if (!rect) return undefined;
  return srcRectCrop((edge) => {
    const v = rect[`@_${edge}`];
    return typeof v === 'string' ? percentValue(v, 1000) : undefined;
  });
}

// r:embed → @_embed, mirroring chartRelIdOf's r:id → @_id.
function picRelIdOf(anchor: Record<string, unknown>): string | undefined {
  const blip = blipFillChild(anchor, 'blip');
  if (!blip) return undefined;
  const embed = blip['@_embed'];
  return typeof embed === 'string' && embed !== '' ? embed : undefined;
}

// xdr:graphicFrame → a:graphic → a:graphicData[uri=chart] → c:chart @r:id.
function chartRelIdOf(anchor: Record<string, unknown>): string | undefined {
  const frame = anchor['graphicFrame'];
  if (!frame || typeof frame !== 'object') return undefined;
  const graphic = (frame as Record<string, unknown>)['graphic'];
  if (!graphic || typeof graphic !== 'object') return undefined;
  const data = (graphic as Record<string, unknown>)['graphicData'];
  if (!data || typeof data !== 'object') return undefined;
  const d = data as Record<string, unknown>;
  if (d['@_uri'] !== CHART_URI) return undefined;
  const chart = d['chart'];
  if (!chart || typeof chart !== 'object') return undefined;
  const id = (chart as Record<string, unknown>)['@_id'];
  return typeof id === 'string' && id !== '' ? id : undefined;
}

// §20.5.2.24/.25 — <xdr:from>/<xdr:to>: col/colOff(EMU)/row/rowOff(EMU).
export function cellMarker(node: unknown): SheetCellPoint | undefined {
  if (!node || typeof node !== 'object') return undefined;
  const m = node as Record<string, unknown>;
  const col = num(m['col']);
  const row = num(m['row']);
  if (col === undefined || row === undefined) return undefined;
  return {
    col,
    row,
    colOffPt: emuToPt(num(m['colOff']) ?? 0),
    rowOffPt: emuToPt(num(m['rowOff']) ?? 0),
  };
}

/**
 * The box between an anchor's two corners.
 *
 * @param anchor      The cells it names; one without a far corner has no box.
 * @param colWidthPt  The width of each column (makeColWidthPt).
 * @param rowHeightPt The height of each row (makeRowHeightPt).
 * @returns The box in points from the sheet's corner, or undefined for an empty one.
 */
export function anchorBox(
  { from, to }: SheetCellAnchor,
  colWidthPt: (col: number) => number,
  rowHeightPt: (row: number) => number,
): SheetBox | undefined {
  if (!to) return undefined;
  const box = {
    xPt: spanPt(0, 0, from.col, from.colOffPt, colWidthPt),
    yPt: spanPt(0, 0, from.row, from.rowOffPt, rowHeightPt),
    widthPt: spanPt(from.col, from.colOffPt, to.col, to.colOffPt, colWidthPt),
    heightPt: spanPt(from.row, from.rowOffPt, to.row, to.rowOffPt, rowHeightPt),
  };
  return box.widthPt > 0 && box.heightPt > 0 && onTheSheet(box.xPt, box.yPt) ? box : undefined;
}

// The cells an anchor names, as it names them.
function cellAnchor(
  kind: (typeof ANCHOR_KINDS)[number],
  a: Record<string, unknown>,
  from: SheetCellPoint | undefined,
): SheetCellAnchor | 'absolute' | undefined {
  if (kind === 'absoluteAnchor') return 'absolute';
  if (!from) return undefined;
  const to = kind === 'twoCellAnchor' ? cellMarker(a['to']) : undefined;
  if (!to) return { from };
  return { from, to, ...editAsOf(a['@_editAs']) };
}

const EDIT_AS = ['twoCell', 'oneCell', 'absolute'] as const;

/**
 * §20.5.2.33 `twoCellAnchor@editAs` — whether a drawing moves and grows with its cells.
 *
 * @param value The attribute.
 * @returns What it says, ready to spread; nothing where it says nothing known.
 */
export function editAsOf(value: unknown): Pick<SheetCellAnchor, 'editAs'> {
  const editAs = EDIT_AS.find((v) => v === value);
  return editAs ? { editAs } : {};
}

/**
 * The cells under a box, which is anchored to them from corner to corner.
 *
 * @param box         The box, in points from the sheet's corner.
 * @param colWidthPt  The width of each column (makeColWidthPt).
 * @param rowHeightPt The height of each row (makeRowHeightPt).
 * @returns The anchor, or nothing where the box runs past the sheet's last cell.
 */
export function cellsUnder(
  box: SheetBox,
  colWidthPt: (col: number) => number,
  rowHeightPt: (row: number) => number,
): SheetCellAnchor | undefined {
  // How many tracks lie wholly before a point, and how far into the next it is.
  // A track of no room is passed over, as nothing stands in it.
  const reach = (
    pt: number,
    trackPt: (index: number) => number,
    count: number,
  ): readonly [number, number] | undefined => {
    let left = Math.max(0, pt);
    for (let i = 0; i < count; i++) {
      const track = trackPt(i);
      if (left < track) return [i, left];
      left -= track;
    }
    return undefined;
  };
  const x1 = reach(box.xPt, colWidthPt, MAX_COLUMNS);
  const x2 = reach(box.xPt + box.widthPt, colWidthPt, MAX_COLUMNS);
  const y1 = reach(box.yPt, rowHeightPt, MAX_ROWS);
  const y2 = reach(box.yPt + box.heightPt, rowHeightPt, MAX_ROWS);
  if (!x1 || !x2 || !y1 || !y2) return undefined;
  return {
    from: { col: x1[0], colOffPt: x1[1], row: y1[0], rowOffPt: y1[1] },
    to: { col: x2[0], colOffPt: x2[1], row: y2[0], rowOffPt: y2[1] },
  };
}

// The grid of a sheet: XFD1048576 is its last cell.
const MAX_COLUMNS = 16384;
const MAX_ROWS = 1048576;

// Distance between two cell markers along one axis: full tracks in
// [from..to) plus the offset difference.
function spanPt(
  from: number,
  fromOffPt: number,
  to: number,
  toOffPt: number,
  trackPt: (index: number) => number,
): number {
  let span = 0;
  for (let i = from; i < to; i++) span += trackPt(i);
  return span - fromOffPt + toOffPt;
}

/**
 * Whether a drawing anchored here starts ON the sheet. A cell offset cannot be
 * negative in anything Excel writes, and a drawing that begins before the
 * sheet's own corner is one LibreOffice does not import at all (its drawing
 * fragment keeps only an anchor rectangle at X ≥ 0, Y ≥ 0). tdf66668.xlsx is
 * LibreOffice's own export of a sheet that reads from the right: each of its
 * 24 notes left behind a white box the size of the whole sheet at a negative
 * offset, and drawn they buried every value under them.
 */
export function onTheSheet(xPt: number, yPt: number): boolean {
  return xPt >= 0 && yPt >= 0;
}

/**
 * Build a `col → width-in-points` accessor: a `<col>` override (Excel "chars")
 * where present, else the default — the same conversions the print model uses.
 * Exported so the sheet-shape parser (E-SHEET W2) sizes shape anchors with the same
 * track geometry.
 *
 * @param ws        The sheet.
 * @param unitTwips The unit its columns are measured in — the grid's own
 *                  (columnUnitTwips), or Excel's 7px digit.
 * @returns The accessor.
 */
export function makeColWidthPt(
  ws: ParsedWorksheet,
  unitTwips: number = TWIPS_PER_EXCEL_CHAR,
): (col: number) => number {
  // §18.3.1.13: a rendered column is `chars × MDW + 5px`, and the 5px is not
  // optional — the grid has always added it. Here it was dropped, so an anchor
  // drifted 3.75pt left for every explicitly-sized column before it, and the
  // drawing and the cell it is anchored to disagreed about where that column
  // starts. shape-macro-ext-ref.xlsx put its macro button 3pt short of the
  // column band its own anchor names.
  const widthPt = (chars: number): number => columnTwips(chars, unitTwips) / TWIPS_PER_PT;
  return (col: number): number => {
    for (const c of ws.columns) {
      if (col >= c.min - 1 && col <= c.max - 1) {
        // §18.3.1.13 `hidden` — a hidden column takes no room, so what is
        // anchored past it moves up to the column after, and what spans it
        // closes over it: Excel's probe draws a shape from B to E as wide as
        // B and D with C hidden between them. Counted at its width, every
        // drawing beyond stood a column's width right of its cells.
        return c.hidden ? 0 : widthPt(c.widthChars);
      }
    }
    // §18.3.1.81 — every column no `<col>` covers is the sheet's default, the
    // same one the grid draws: the anchor tracks have to agree with the grid's
    // columns or a drawing lands beside the cell it is anchored to. Hardcoding
    // Excel's 8.43 characters contradicted the file's own declaration, and
    // 47668.xlsx's picture came out 723pt wide where the file caches Excel's
    // own answer beside it: `<a:ext cx="9753600">` is 768.
    return defaultColumnTwips(ws, unitTwips) / TWIPS_PER_PT;
  };
}

/**
 * Build a `row → height-in-points` accessor: the explicit row height where present,
 * else the default. Pairs with {@link makeColWidthPt} for the anchor track geometry.
 */
export function makeRowHeightPt(ws: ParsedWorksheet): (row: number) => number {
  return (row: number): number => {
    for (const r of ws.rowHeights) {
      // …and a hidden row likewise, whatever height it keeps for when it shows.
      if (r.row === row) return r.hidden === true ? 0 : r.heightPt;
    }
    // §18.3.1.81 `defaultRowHeight` likewise: bnc762542.xlsx declares 12.75pt
    // and we measured its anchored box against 15, which alone made the shape
    // 18% too tall.
    return ws.defaultRowHeightPt ?? DEFAULT_ROW_TWIPS / TWIPS_PER_PT;
  };
}

function num(v: unknown): number | undefined {
  if (typeof v === 'number' && Number.isFinite(v)) return v;
  if (typeof v === 'string' && v !== '') {
    const n = Number(v);
    if (Number.isFinite(n)) return n;
  }
  return undefined;
}

function asArray(v: unknown): Array<unknown> {
  return Array.isArray(v) ? v : v !== undefined ? [v] : [];
}
