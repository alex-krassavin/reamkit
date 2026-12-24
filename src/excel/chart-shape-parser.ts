/**
 * The shapes an author draws over a chart: text boxes, arrows, pictures. They
 * stand in the chart's frame, on top of all it draws, and go where it goes.
 *
 * `c:userShapes` names a part of their own, a `cdr:` drawing. Each is anchored
 * there to shares of the chart's frame (`cdr:relSizeAnchor`), or by its corner
 * alone, in a size of its own (`cdr:absSizeAnchor`). What an anchor holds is
 * written as on a sheet, under another prefix, so the sheet's reader reads it.
 */

import type { ChartShape, ShapeTransform } from '@/core/document-model';
import type { ChartShapesRead, ChartShapesSource } from '@/core/drawingml/chart-part';
import type { PoNode } from '@/core/po-helpers';
import type { SheetBox } from '@/excel/drawing-group';

import { emuToPt } from '@/core/ir';
import { isHiddenObject } from '@/core/drawingml/hidden-object';
import { parseXml } from '@/core/opc/part-xml';
import { poChildren, poFirstChild, poIntAttr, poIs, poText } from '@/core/po-helpers';
import { quarterTurns } from '@/core/drawingml/shape-render';
import { buildShape } from '@/excel/sheet-shape-parser';
import { groupMembers, transformOf } from '@/excel/drawing-group';
import { parseXfrm } from '@/word/drawing-parser';

/** The frame of a chart whose shapes do not say how large it was: Excel's own first size. */
const FIRST_FRAME = { widthPt: 360, heightPt: 216 };

/** A corner of an anchor, in shares of the chart's frame from its top left. */
interface Corner {
  readonly x: number;
  readonly y: number;
}

/**
 * Read the shapes drawn over a chart.
 *
 * @param source The bytes of their part, and what they are read with.
 * @returns The shapes, in the order they are painted, and whether they are all
 *          the part shows: a diagram or a chart among them is not read.
 */
export function parseChartShapes(source: ChartShapesSource): ChartShapesRead {
  const root = parseXml(source.xml).find((node) => poIs(node, 'c:userShapes'));
  const anchors = poChildren(root).filter(
    (node) => poIs(node, 'cdr:relSizeAnchor') || poIs(node, 'cdr:absSizeAnchor'),
  );
  const frame = frameOf(anchors);
  const shapes: Array<ChartShape> = [];
  let whole = true;
  for (const anchor of anchors) {
    const node = objectOf(anchor);
    if (!node || isHiddenObject(node)) continue;
    const box = anchorBox(anchor, frame);
    if (!box) {
      whole = false;
      continue;
    }
    for (const { node: object, box: own, within } of objectsOf(node, anchor, box)) {
      const drawn = drawnAsShape(object);
      if (!drawn) {
        whole = false;
        continue;
      }
      const shape = buildShape(
        drawn,
        { ...own, anchorRow: 0 },
        within,
        'cdr',
        source.resolveColor,
        source.lineWidths.map((widthPt) => ({ widthPt })),
        source.fills,
        source.effects,
        source.themeFonts,
        source.resolveImage,
      );
      if (!shape) continue;
      const { float, ...rest } = shape;
      const left = float?.posH?.offsetPt ?? own.xPt;
      const top = float?.posV?.offsetPt ?? own.yPt;
      shapes.push({
        shape: rest,
        x: left / frame.widthPt,
        y: top / frame.heightPt,
        ...(poIs(anchor, 'cdr:relSizeAnchor')
          ? { width: shape.width / frame.widthPt, height: shape.height / frame.heightPt }
          : {}),
      });
    }
  }
  return { shapes, whole };
}

/** One object of an anchor: its node, its box in points and how the box holds it. */
interface Anchored {
  readonly node: PoNode;
  readonly box: SheetBox;
  readonly within: ShapeTransform | 'anchor';
}

const OBJECTS = ['cdr:sp', 'cdr:cxnSp', 'cdr:pic', 'cdr:graphicFrame', 'cdr:grpSp'];

/** What an anchor holds, if it holds anything. */
function objectOf(anchor: PoNode): PoNode | undefined {
  return poChildren(anchor).find((child) => OBJECTS.some((tag) => poIs(child, tag)));
}

/** The object of an anchor, or the members of a group each for themselves. */
function objectsOf(node: PoNode, anchor: PoNode, box: SheetBox): ReadonlyArray<Anchored> {
  if (!poIs(node, 'cdr:grpSp')) return [{ node, box, within: 'anchor' }];
  return groupMembers(anchor, box, 0).map((member) => ({
    node: member.node,
    box: member.box,
    within: member.groupTurn,
  }));
}

/** An object as the shape that draws it, a picture as the one it fills; undefined for a frame. */
function drawnAsShape(node: PoNode): PoNode | undefined {
  if (poIs(node, 'cdr:sp') || poIs(node, 'cdr:cxnSp')) return node;
  if (!poIs(node, 'cdr:pic')) return undefined;
  const picture = { 'a:blipFill': [...poChildren(poFirstChild(node, 'cdr:blipFill'))] };
  return {
    'cdr:sp': poChildren(node)
      .filter((child) => !poIs(child, 'cdr:blipFill'))
      .map((child) =>
        poIs(child, 'cdr:spPr') ? { 'cdr:spPr': [picture, ...poChildren(child)] } : child,
      ),
  };
}

/** The box of an anchor in a frame, in points; undefined for one that has none. */
function anchorBox(
  anchor: PoNode,
  frame: { readonly widthPt: number; readonly heightPt: number },
): SheetBox | undefined {
  const from = corner(poFirstChild(anchor, 'cdr:from'));
  if (!from) return undefined;
  const to = corner(poFirstChild(anchor, 'cdr:to'));
  const ext = poFirstChild(anchor, 'cdr:ext');
  const widthPt = to ? (to.x - from.x) * frame.widthPt : emuToPt(poIntAttr(ext, 'cx') ?? 0);
  const heightPt = to ? (to.y - from.y) * frame.heightPt : emuToPt(poIntAttr(ext, 'cy') ?? 0);
  // A line that lies or stands has no breadth.
  if (!(widthPt >= 0 && heightPt >= 0 && widthPt + heightPt > 0)) return undefined;
  return { xPt: from.x * frame.widthPt, yPt: from.y * frame.heightPt, widthPt, heightPt };
}

function corner(node: PoNode | undefined): Corner | undefined {
  const x = Number.parseFloat(poText(poFirstChild(node, 'cdr:x')));
  const y = Number.parseFloat(poText(poFirstChild(node, 'cdr:y')));
  return Number.isFinite(x) && Number.isFinite(y) ? { x, y } : undefined;
}

/**
 * How large the chart's frame was when the shapes were written: the size a shape
 * states for itself (`a:ext`) over the share of the frame it is anchored to, of
 * the shape that takes the largest. A turned shape and the space of a group need
 * the proportions of the frame, which shares do not have.
 */
function frameOf(anchors: ReadonlyArray<PoNode>): {
  readonly widthPt: number;
  readonly heightPt: number;
} {
  const wide = { share: 0, points: 0 };
  const tall = { share: 0, points: 0 };
  for (const anchor of anchors) {
    const from = corner(poFirstChild(anchor, 'cdr:from'));
    const to = corner(poFirstChild(anchor, 'cdr:to'));
    const xfrm = transformOf(objectOf(anchor));
    const ext = poFirstChild(xfrm, 'a:ext');
    if (!from || !to || !xfrm || !ext) continue;
    // The anchor of one turned nearer to a quarter holds it lying the other way.
    const turned = quarterTurns(parseXfrm(xfrm).rotation60k ?? 0) % 2 !== 0;
    const across = poIntAttr(ext, turned ? 'cy' : 'cx') ?? 0;
    const down = poIntAttr(ext, turned ? 'cx' : 'cy') ?? 0;
    if (across > 0 && to.x - from.x > wide.share) {
      Object.assign(wide, { share: to.x - from.x, points: emuToPt(across) });
    }
    if (down > 0 && to.y - from.y > tall.share) {
      Object.assign(tall, { share: to.y - from.y, points: emuToPt(down) });
    }
  }
  return {
    widthPt: wide.share > 0 ? wide.points / wide.share : FIRST_FRAME.widthPt,
    heightPt: tall.share > 0 ? tall.points / tall.share : FIRST_FRAME.heightPt,
  };
}
