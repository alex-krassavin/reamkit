// §20.4.2.10/§20.4.2.11 — where an anchored drawing stands on its page.
//
// One answer for every place a drawing can hang off: the body, a header, a
// footer, a table cell, a section whose text runs down the sheet. Each caller
// describes the boxes its anchor can name (a {@link FloatFrame}) and the rules
// below place the drawing in them. A header kept rules of its own once, and
// they knew no `relativeFrom` at all: #143's page-wide header picture, aligned
// right against the PAGE, was aligned right against the text instead and left
// a white strip as wide as the right margin down the side of the sheet.
//
// The rules are Word's, measured (Word for Mac 16, PDF export, our own probes:
// 48 pictures a page, every `relativeFrom` × every alignment and an offset, in
// the body, a header and a footer, on odd and even pages, with and without
// mirrored margins). Word places a header's drawing exactly as it places the
// body's; only the anchoring paragraph differs.

import type { FloatAnchor } from '@/core/document-model';
import type { OutlinePoint, OutlineRings, WrapOutline } from '@/layout/wrap-outline';

import { outlineAsPlaced, outlineBounds } from '@/layout/wrap-outline';

/**
 * §20.4.3.4 ST_RelFromH / §20.4.3.5 ST_RelFromV — the boxes an anchor's
 * `relativeFrom` names, in page coordinates (y-up). Normally they are the
 * page, its margins and the text column; for a drawing anchored inside a table
 * cell they are all that cell, which is what `@layoutInCell` asks for.
 */
export interface FloatFrame {
  /** The `page` box. */
  readonly pageLeft: number;
  readonly pageWidth: number;
  readonly pageTopYUp: number;
  readonly pageBottomYUp: number;
  /**
   * The `margin` box — the text area of THIS page. Where a band is taller
   * than its margin, the text area ends where the band begins, and so does
   * the box: under a 52pt footer on a page whose bottom margin is 43pt, Word
   * aligns a picture's foot to the bottom of the `margin` 52pt up the page.
   */
  readonly marginLeft: number;
  readonly contentWidth: number;
  readonly marginTopYUp: number;
  readonly marginBottomYUp: number;
  /** The `column` box. A header or footer has one column: its own text area. */
  readonly columnLeft: number;
  readonly columnWidth: number;
  /**
   * The anchoring paragraph's top, y-up — above its space before: Word hangs
   * a drawing 0pt below its `paragraph` 24pt above the paragraph's first line
   * when the paragraph has 24pt of space before it.
   */
  readonly anchorY: number;
  /**
   * The height of the line the anchor sits in, counted from `anchorY`, for the
   * `line` box an alignment is measured in. Absent ⇒ a line of no height.
   */
  readonly anchorLineHeightPt?: number;
  /**
   * Where the anchor character stands across the page, for `character`.
   * Absent ⇒ the column's left edge.
   */
  readonly anchorX?: number;
  /**
   * §20.4.3.1/§20.4.3.2 — whether the page is an EVEN one, where `inside`
   * means right (and bottom) and `outside` left (and top). It is the sheet's
   * own count: a section numbered from 1 on the second sheet still puts its
   * first page's `inside` picture on the right.
   */
  readonly evenPage?: boolean;
  /**
   * How far in from the page's top and bottom edges a picture aligned
   * `inside` or `outside` the PAGE (vertically) stands. See {@link floatTopYUpIn}.
   * Absent ⇒ 0, the edges themselves.
   */
  readonly pageInsetTopPt?: number;
  readonly pageInsetBottomPt?: number;
}

/**
 * How far in from the page's top and bottom edges a header's or footer's
 * picture aligned `inside` or `outside` the page (vertically) stands: 18pt,
 * whatever the band's own distance from the edge. Measured with the header
 * 5pt, 14.2pt, 36pt and 72pt from the edge, and the footer 10pt to 72pt:
 * 18pt each time. (The body's is half the band distance — see the frame.)
 */
export const BAND_PAGE_INSET_PT = 18;

/** How far one box reaches past another on each side; less than nothing where it stops short. */
export interface Reach {
  readonly leftPt: number;
  readonly topPt: number;
  readonly rightPt: number;
  readonly bottomPt: number;
}

/**
 * An anchor as the layout places it, with the boxes of its drawing where they
 * are not the extent (see {@link anchorOfDrawing}).
 */
export interface PlacedFloat extends FloatAnchor {
  /**
   * How far past the left edge of the box the anchor names, and past its right
   * one, the drawing may stand: a table's, which is placed by its cells' text or
   * by its rules (see tableFloat).
   */
  readonly past?: { readonly leftPt: number; readonly rightPt: number };
  /** The box that is aligned and held on the page, past the extent. */
  readonly box?: Reach;
  /** The box the text keeps clear of, past the extent; the stand-off goes round it. */
  readonly room?: Reach;
  /**
   * How far past its sides no other may stand that may not overlap it, or that
   * it may not: a table's (see clearOfPlaced).
   */
  readonly outer?: { readonly leftPt: number; readonly rightPt: number };
  /** What text that hugs the drawing goes round, from the extent's top left. */
  readonly outline?: WrapOutline;
  /** Where it holds words (see {@link AnchoredDrawing.frames}). */
  readonly frames?: ReadonlyArray<FrameArea>;
  /** How far from the place its offsets name the extent stands. */
  readonly shift?: { readonly leftPt: number; readonly topPt: number };
}

/** Where words stand in a drawing, from its extent's top left. */
export interface FrameArea {
  readonly leftPt: number;
  readonly topPt: number;
  readonly rightPt: number;
  readonly bottomPt: number;
}

/** The drawing an anchor holds: its extent, unturned, and how it is turned. */
export interface AnchoredDrawing {
  readonly widthPt: number;
  readonly heightPt: number;
  /** §20.1.7.6 — its turn about its centre, in degrees. */
  readonly turnDeg: number;
  /** §20.1.7.6 `@flipH`/`@flipV` — whether it is mirrored, before it is turned. */
  readonly flipH?: boolean;
  readonly flipV?: boolean;
  /**
   * What it draws, as rings in its extent, neither mirrored nor turned: LibreOffice
   * sets text that hugs a shape by it. Absent, it is the extent's rectangle.
   */
  readonly drawn?: () => OutlineRings;
  /**
   * The areas its words stand in, none for a drawing without. LibreOffice sets
   * them in frames over the drawing, and a table keeps clear of frames alone.
   * Absent, the drawing is one as a whole.
   */
  readonly frames?: () => ReadonlyArray<FrameArea> | undefined;
  /** Whether it is a picture; LibreOffice places one by rules of its own. */
  readonly picture?: boolean;
  /** Whether it is one in a line that throws a shadow, whose reach LibreOffice does read. */
  readonly shadowed?: boolean;
}

/** Whose rules place a drawing: [MS-DOCX] `compatibilityMode`, or LibreOffice's. */
export interface AnchorRules {
  readonly compatibilityMode?: number;
  readonly byLibreOffice?: boolean;
}

/**
 * §20.4.2.6 — an anchor with the boxes Word places its drawing by.
 *
 * Measured in Word for Mac in modes 12, 14 and 15, for pictures, shapes, groups
 * and VML (our probes rwf, rwg, rwh and rwi, 23.12), and for a .doc's (rwf15d, rwi15d):
 *
 * - The box is the extent about its centre; from mode 14 on, and in a .doc, one
 *   turned nearer to a quarter than to none (45° up to 135°, and the same past a
 *   half) is the extent on its side.
 * - `wp:effectExtent` is added to that box, whatever the turn really takes. A
 *   VML shape and a .doc's state none, and have what their turn takes past the
 *   box.
 * - The box is what is aligned, what is held on the page and what the text
 *   stands clear of. Text that hugs the drawing goes by its outline instead
 *   (see {@link outlineOf}).
 * - Offsets name the place of the EXTENT, not of the box. Up to mode 14 one of
 *   a drawing aligned the other way names the place of its reach.
 *
 * LibreOffice lays the extent of a shape on its side in every mode, aligns by
 * the turned bounds, never lets the text into their height, and takes no reach
 * from a picture that is not turned.
 *
 * @param f       The anchor.
 * @param drawing The drawing it holds.
 * @param rules   Whose rules hold.
 * @returns The anchor, with the boxes that are not the extent.
 */
export function anchorOfDrawing(
  f: FloatAnchor,
  drawing: AnchoredDrawing,
  rules: AnchorRules,
): PlacedFloat {
  const { widthPt: w, heightPt: h, turnDeg, picture, shadowed } = drawing;
  const { byLibreOffice = false, compatibilityMode = 0 } = rules;
  const halfTurn = ((turnDeg % 180) + 180) % 180;
  const outline = hugsOutline(f) ? outlineOf(f, drawing, byLibreOffice) : undefined;
  // LibreOffice reads a turned picture of a .docx as a drawing without words.
  const drawnPicture = picture === true && turnDeg % 360 !== 0 && f.boxTurns !== true;
  const words = drawnPicture ? [] : drawing.frames?.();
  const frames = byLibreOffice && words ? { frames: words } : {};
  if (halfTurn === 0 && f.effectExtent === undefined && !outline) return { ...f, ...frames };
  const cos = Math.abs(Math.cos((halfTurn * Math.PI) / 180));
  const sin = Math.abs(Math.sin((halfTurn * Math.PI) / 180));
  // How far the bounds of the turned drawing reach past the extent.
  const turnedX = (w * cos + h * sin - w) / 2;
  const turnedY = (w * sin + h * cos - h) / 2;
  const onSide =
    halfTurn >= 45 &&
    halfTurn < 135 &&
    (compatibilityMode >= 14 || f.boxTurns === true || (byLibreOffice && picture !== true));
  const sideX = onSide ? (h - w) / 2 : 0;
  const sideY = -sideX;
  const unread = byLibreOffice && picture === true && shadowed !== true && halfTurn === 0;
  const stated = unread ? undefined : f.effectExtent;
  const reach: Reach =
    stated === 'turned'
      ? evenReach(Math.max(0, turnedX - sideX), Math.max(0, turnedY - sideY))
      : (stated ?? evenReach(0, 0));
  const box: Reach = {
    leftPt: sideX + reach.leftPt,
    topPt: sideY + reach.topPt,
    rightPt: sideX + reach.rightPt,
    bottomPt: sideY + reach.bottomPt,
  };
  const turned = evenReach(turnedX, turnedY);
  const bounds = outline && outlineBounds(outline.rings);
  const hugged: Reach | undefined = bounds && {
    leftPt: -bounds.left,
    topPt: -bounds.top,
    rightPt: bounds.right - w,
    bottomPt: bounds.bottom - h,
  };
  const goesRound = outline ? { outline } : {};
  if (byLibreOffice) {
    const room = {
      ...box,
      topPt: Math.max(box.topPt, turnedY),
      bottomPt: Math.max(box.bottomPt, turnedY),
    };
    return { ...f, box: turned, room: hugged ?? room, ...goesRound, ...frames };
  }
  const alignedH = f.posH?.align !== undefined;
  const alignedV = f.posV?.align !== undefined && f.posV.relativeFrom !== 'paragraph';
  const shifts = compatibilityMode < 15 && alignedH !== alignedV;
  return {
    ...f,
    box,
    room: hugged ?? box,
    ...goesRound,
    ...(shifts ? { shift: { leftPt: reach.leftPt, topPt: reach.topPt } } : {}),
  };
}

/** §20.4.2.18, §20.4.2.19 — whether the text goes by the drawing's outline. */
function hugsOutline(f: FloatAnchor): boolean {
  return f.wrap === 'tight' || f.wrap === 'through';
}

/**
 * §20.4.2.16 — the outline that text hugging a drawing goes round.
 *
 * Word goes by the points stated, whatever the drawing shows and for a picture
 * as for a shape, also where they reach past the extent, and turns them with the
 * drawing (Word for Mac in modes 14 and 15, our probes tws14 and tws15, 72 cases
 * each, 23.12; tdf143219_ContourWrap_rotate.docx). One that states none is taken
 * by its extent.
 *
 * LibreOffice goes by what a shape draws, and by the points stated only of a
 * picture neither turned nor upside down, as far as they lie in it. Any other
 * picture is its extent, turned (our probes twl and twm). It rounds the stand-off
 * off (see {@link WrapOutline.rounded}).
 *
 * @param f             The anchor.
 * @param drawing       The drawing it holds.
 * @param byLibreOffice Whether LibreOffice sets the document.
 * @returns The outline, mirrored and turned as the drawing is.
 */
function outlineOf(f: FloatAnchor, drawing: AnchoredDrawing, byLibreOffice: boolean): WrapOutline {
  const { widthPt: w, heightPt: h, turnDeg, flipV } = drawing;
  const extent: OutlineRings = [
    [
      [0, 0],
      [w, 0],
      [w, h],
      [0, h],
    ],
  ];
  const points = f.wrapPolygon?.map(([x, y]): OutlinePoint => [(x / 21600) * w, (y / 21600) * h]);
  let rings = points ? [points] : extent;
  if (byLibreOffice) {
    if (drawing.picture !== true) rings = drawing.drawn?.() ?? extent;
    else rings = points && turnDeg % 360 === 0 && flipV !== true ? [within(points, w, h)] : extent;
  }
  return {
    rings: outlineAsPlaced(rings, w, h, drawing),
    ...(f.wrap === 'through' ? { through: true } : {}),
    ...(byLibreOffice ? { rounded: true } : {}),
  };
}

/** What of a ring lies in a box from 0, 0 to `w`, `h`: cut at each of its sides. */
function within(ring: ReadonlyArray<OutlinePoint>, w: number, h: number): Array<OutlinePoint> {
  const cuts: ReadonlyArray<readonly [axis: 0 | 1, at: number, keeps: 1 | -1]> = [
    [0, 0, 1],
    [0, w, -1],
    [1, 0, 1],
    [1, h, -1],
  ];
  let out = [...ring];
  for (const [axis, at, keeps] of cuts) {
    const inside = (p: OutlinePoint): boolean => (p[axis] - at) * keeps >= 0;
    out = out.flatMap((p, i): Array<OutlinePoint> => {
      const next = out[(i + 1) % out.length]!;
      const kept = inside(p) ? [p] : [];
      if (inside(p) === inside(next)) return kept;
      const t = (at - p[axis]) / (next[axis] - p[axis]);
      return [...kept, [p[0] + (next[0] - p[0]) * t, p[1] + (next[1] - p[1]) * t]];
    });
  }
  return out;
}

/**
 * How far past its extent the room reaches that a line keeps for a drawing
 * standing in it.
 *
 * Word for Mac in modes 14 and 15, and LibreOffice (our probes ila and ilb,
 * 23.12, for pictures, shapes and groups): the box an anchored drawing keeps the
 * text clear of. The extent lies on its side where the drawing is turned nearer
 * to a quarter than to none, and `wp:effectExtent` goes round it. Word lets a
 * drawing turned by less reach over the words beside it, where LibreOffice makes
 * the line as tall as it stands.
 *
 * @param drawing      The drawing.
 * @param effectExtent How far it says that its effects reach.
 * @param rules        Whose rules hold.
 * @returns The reach; less than nothing where the room stops short of the extent.
 */
export function reachInLine(
  drawing: AnchoredDrawing,
  effectExtent: FloatAnchor['effectExtent'],
  rules: AnchorRules,
): Reach {
  const anchor: FloatAnchor = { wrap: 'square', ...(effectExtent ? { effectExtent } : {}) };
  return anchorOfDrawing(anchor, drawing, rules).room ?? evenReach(0, 0);
}

/** The same reach on facing sides. */
function evenReach(acrossPt: number, downPt: number): Reach {
  return { leftPt: acrossPt, topPt: downPt, rightPt: acrossPt, bottomPt: downPt };
}

/**
 * What the text keeps clear of round a drawing, past its extent: its room and
 * the §20.4.2.3 `distT/B/L/R` stand-off the anchor asks for.
 *
 * @param f The anchor.
 * @returns How far that reaches past each edge.
 */
export function standOff(f: PlacedFloat): Reach {
  const { room, wrapDist } = f;
  return {
    leftPt: (room?.leftPt ?? 0) + (wrapDist?.leftPt ?? 0),
    topPt: (room?.topPt ?? 0) + (wrapDist?.topPt ?? 0),
    rightPt: (room?.rightPt ?? 0) + (wrapDist?.rightPt ?? 0),
    bottomPt: (room?.bottomPt ?? 0) + (wrapDist?.bottomPt ?? 0),
  };
}

/** A box across the page: its left edge and its width. */
type Span = readonly [left: number, width: number];

/**
 * §20.4.2.10 — the drawing's left edge on the page.
 *
 * - The box is the one `relativeFrom` names (§20.4.3.4). `leftMargin` and
 *   `rightMargin` are the BANDS between the page edge and the text area, which
 *   is where a marginal note is placed: tdf103573.docx centres one box in each.
 *   `insideMargin` is the left band on an odd page and the right one on an even
 *   page, `outsideMargin` the other way round — with or without mirrored
 *   margins. `character` is a box of no width where the anchor stands, so a
 *   picture aligned `center` to it straddles the anchor and one aligned `right`
 *   ends at it.
 * - §20.4.3.1 — `inside` is `left` on an odd page and `right` on an even one,
 *   `outside` the opposite; that too holds without mirrored margins.
 * - An offset is always measured from the box's LEFT edge, on even pages too.
 *
 * @param frame   The boxes the anchor can name.
 * @param f       The anchor.
 * @param widthPt The drawing's width.
 * @returns The left edge, in page points.
 */
export function floatXIn(frame: FloatFrame, f: PlacedFloat, widthPt: number): number {
  const h = f.posH;
  if (!h) return frame.columnLeft;
  const even = frame.evenPage === true;
  const textRight = frame.marginLeft + frame.contentWidth;
  const pageRight = frame.pageLeft + frame.pageWidth;
  const leftBand: Span = [frame.pageLeft, frame.marginLeft - frame.pageLeft];
  const rightBand: Span = [textRight, pageRight - textRight];
  const [boxLeft, boxWidth]: Span =
    h.relativeFrom === 'page'
      ? [frame.pageLeft, frame.pageWidth]
      : h.relativeFrom === 'column'
        ? [frame.columnLeft, frame.columnWidth]
        : h.relativeFrom === 'character'
          ? [frame.anchorX ?? frame.columnLeft, 0]
          : h.relativeFrom === 'leftMargin'
            ? leftBand
            : h.relativeFrom === 'rightMargin'
              ? rightBand
              : h.relativeFrom === 'insideMargin'
                ? even
                  ? rightBand
                  : leftBand
                : h.relativeFrom === 'outsideMargin'
                  ? even
                    ? leftBand
                    : rightBand
                  : [frame.marginLeft, frame.contentWidth];
  const [base, span]: Span = f.past
    ? [boxLeft - f.past.leftPt, boxWidth + f.past.leftPt + f.past.rightPt]
    : [boxLeft, boxWidth];
  const align =
    h.align === 'inside'
      ? even
        ? 'right'
        : 'left'
      : h.align === 'outside'
        ? even
          ? 'left'
          : 'right'
        : h.align;
  const { leftPt = 0, rightPt = 0 } = f.box ?? {};
  if (align === 'center') return base + (span - widthPt + leftPt - rightPt) / 2;
  if (align === 'right') return base + span - widthPt - rightPt;
  if (align === 'left') return base + leftPt;
  return base + (h.offsetPt ?? 0) + (f.shift?.leftPt ?? 0);
}

/**
 * §20.4.2.11 — the drawing's TOP on the page, y-up.
 *
 * - The box is the one `relativeFrom` names (§20.4.3.5). `topMargin` runs from
 *   the page's top edge to the text area, `bottomMargin` from the text area to
 *   the page's foot; `insideMargin` is the top one on an odd page and the
 *   bottom one on an even page, `outsideMargin` the other way round. `line` is
 *   the anchoring line, from the top of the paragraph's space before.
 * - §20.4.3.2 — `inside` is `top` on an odd page and `bottom` on an even one,
 *   `outside` the opposite.
 * - A `paragraph` anchor takes no alignment at all: top, centre, bottom,
 *   inside and outside all put the picture's top on the paragraph's.
 * - `inside`/`outside` of the PAGE itself stops short of the edge: in the body
 *   by half the header's distance from the top edge (7.1pt for a header 14.2pt
 *   down, 18pt for 36pt, 2.5pt for 5pt) and half the footer's from the bottom
 *   (14.2pt for 28.35pt, 22.5pt for 45pt); in a header or footer by
 *   {@link BAND_PAGE_INSET_PT}. The frame carries those insets.
 *
 * @param frame    The boxes the anchor can name.
 * @param f        The anchor.
 * @param heightPt The drawing's height.
 * @returns The top edge, y-up.
 */
export function floatTopYUpIn(frame: FloatFrame, f: PlacedFloat, heightPt = 0): number {
  const v = f.posV;
  if (!v) return frame.anchorY;
  const even = frame.evenPage === true;
  // [top, bottom], both y-up.
  const topBand = [frame.pageTopYUp, frame.marginTopYUp] as const;
  const bottomBand = [frame.marginBottomYUp, frame.pageBottomYUp] as const;
  const [top, bottom] =
    v.relativeFrom === 'page'
      ? [frame.pageTopYUp, frame.pageBottomYUp]
      : v.relativeFrom === 'margin'
        ? [frame.marginTopYUp, frame.marginBottomYUp]
        : v.relativeFrom === 'topMargin'
          ? topBand
          : v.relativeFrom === 'bottomMargin'
            ? bottomBand
            : v.relativeFrom === 'insideMargin'
              ? even
                ? bottomBand
                : topBand
              : v.relativeFrom === 'outsideMargin'
                ? even
                  ? topBand
                  : bottomBand
                : v.relativeFrom === 'line'
                  ? [frame.anchorY, frame.anchorY - (frame.anchorLineHeightPt ?? 0)]
                  : [frame.anchorY, frame.anchorY];
  if (v.align === undefined || v.relativeFrom === 'paragraph') {
    return top - (v.offsetPt ?? 0) - (f.shift?.topPt ?? 0);
  }
  const { topPt = 0, bottomPt = 0 } = f.box ?? {};
  const toTop = v.align === 'top' || v.align === (even ? 'outside' : 'inside');
  const toBottom = v.align === 'bottom' || v.align === (even ? 'inside' : 'outside');
  const edge = v.relativeFrom === 'page' && (v.align === 'inside' || v.align === 'outside');
  if (toTop) return top - topPt - (edge ? (frame.pageInsetTopPt ?? 0) : 0);
  if (toBottom) return bottom + heightPt + bottomPt + (edge ? (frame.pageInsetBottomPt ?? 0) : 0);
  return bottom + (top - bottom + heightPt + bottomPt - topPt) / 2;
}
