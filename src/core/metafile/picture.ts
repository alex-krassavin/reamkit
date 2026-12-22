// The shape a metafile is read INTO: a page of drawing primitives in the
// metafile's own logical units, plus the box those units span.
//
// EMF (MS-EMF) and WMF (MS-WMF) are two spellings of the same device
// interface — a device context with a pen, a brush, a font and a current
// point, and records that draw through it. So both readers build this, and
// everything downstream — the layout that scales it into a picture's box, the
// writers that draw it — sees one vocabulary.
//
// Text arrives as a STRING plus the font that was selected, not as glyphs: the
// metafile names a typeface and the caller owns the font machinery.

import type { StrokeStyle, VectorPath } from '@/core/vector';

/** A path drawn by the metafile: filled, stroked, or both. */
export interface PicturePath {
  readonly kind: 'path';
  readonly paths: ReadonlyArray<VectorPath>;
  /** 6-hex, no leading `#`. Absent when the path is not filled. */
  readonly fillColorHex?: string;
  readonly stroke?: StrokeStyle;
}

/**
 * The distances a record states from each character of a text to the next, which
 * are the original face's. The one after the last moves the pen and nothing
 * else, and MathType writes a filler there, so it is no measure of the letters.
 */
export interface TextRun {
  /** From where the first character begins to where the last does. */
  readonly lastAt: number;
  /** All of them: how far the pen goes, and what an alignment is counted from. */
  readonly advance: number;
}

/** The run a list of distances makes, or nothing where they say nothing. */
export function textRunOf(distances: ReadonlyArray<number>): TextRun | undefined {
  const advance = distances.reduce((sum, dx) => sum + dx, 0);
  return advance > 0 ? { lastAt: advance - distances.at(-1)!, advance } : undefined;
}

/** A run of text the metafile puts at a point, in its own logical units. */
export interface PictureText {
  readonly kind: 'text';
  readonly text: string;
  /** The reference point, in logical units (y DOWN, as the metafile has it). */
  readonly x: number;
  readonly y: number;
  /** Which corner of the text the point names (MS-WMF §2.1.2.4 TextAlignment). */
  readonly alignH: 'left' | 'center' | 'right';
  /** Whether `y` is the text's TOP (the default) or its baseline. */
  readonly alignBaseline: boolean;
  /** Em size in logical units — the height the font was created with. */
  readonly sizeLu: number;
  /**
   * How the text is spaced, where its record says how far each character stands
   * from the next (see {@link TextRun}), in the same units. Absent, the text is
   * as long as the face that draws it makes it.
   */
  readonly runLu?: TextRun;
  readonly colorHex: string;
  readonly fontFamily?: string;
  readonly bold?: boolean;
  readonly italic?: boolean;
  /** Tenths of a degree, counter-clockwise — the font's own escapement. */
  readonly escapement?: number;
}

/** A bitmap the metafile blits into a rectangle of its own logical frame. */
export interface PictureImage {
  readonly kind: 'image';
  /** The destination rectangle in logical units (y down). */
  readonly x: number;
  readonly y: number;
  readonly width: number;
  readonly height: number;
  /** The bitmap as a standalone file (PNG), ready for the resource store. */
  readonly png: Uint8Array;
}

export type PicturePrim = PicturePath | PictureText | PictureImage;

/**
 * One metafile, read: its primitives and the logical box they are drawn in,
 * which is the picture and not only what is drawn of it. Coordinates are the
 * metafile's own, with y running DOWN; the caller maps the box onto the
 * drawing's.
 */
export interface MetaPicture {
  readonly left: number;
  readonly top: number;
  readonly width: number;
  readonly height: number;
  readonly prims: ReadonlyArray<PicturePrim>;
  /** Records the reader knew of but did not draw, for a loss note. */
  readonly skipped: ReadonlyArray<string>;
}

/** A pen, a brush and a font, as the device context holds them. */
export interface MetaPen {
  readonly kind: 'pen';
  readonly colorHex: string;
  readonly widthLu: number;
  readonly style: 'solid' | 'dash' | 'dot' | 'dashdot' | 'dashdotdot' | 'none';
}

export interface MetaBrush {
  readonly kind: 'brush';
  readonly colorHex: string;
  /** `null` for BS_HOLLOW/BS_NULL — a brush that paints nothing. */
  readonly hollow: boolean;
}

export interface MetaFont {
  readonly kind: 'font';
  readonly heightLu: number;
  readonly family?: string;
  readonly bold?: boolean;
  readonly italic?: boolean;
  readonly escapement?: number;
}

/**
 * An object the reader does not model — a palette, a region, a pattern brush.
 * It still OCCUPIES a slot in the metafile's object table: handles are indices
 * into that table, so a creation the reader passed over silently shifted every
 * one that followed. 23884's chart selects its coloured pens by handle, and one
 * unrecorded palette put every selection one slot back — on the black pen the
 * pens had displaced.
 */
export interface MetaOther {
  readonly kind: 'other';
}

export type MetaObject = MetaPen | MetaBrush | MetaFont | MetaOther;

/** The device context: everything a record draws THROUGH. */
export interface DeviceContext {
  pen: MetaPen;
  brush: MetaBrush;
  font?: MetaFont;
  textColorHex: string;
  bkColorHex: string;
  /** MS-WMF §2.1.1.9 — TRANSPARENT leaves the background of text unpainted. */
  bkOpaque: boolean;
  alignH: 'left' | 'center' | 'right';
  alignBaseline: boolean;
  /**
   * TA_UPDATECP — a text stands where the pen is and carries it along; the point
   * its own record names is not read. MathType sets a formula so, every record
   * of it naming (0, 0).
   */
  alignCurrent: boolean;
  fillRule: 'nonzero' | 'evenodd';
  x: number;
  y: number;
  /** The world→page transform, as `[a, b, c, d, e, f]`. */
  transform: readonly [number, number, number, number, number, number];
  /**
   * MS-EMF §2.3.2 / MS-WMF §2.3.2 — the region drawing is limited to, in
   * logical units, when the metafile states a RECTANGULAR one. A primitive
   * that falls wholly outside it is not drawn: an embedded workbook's preview
   * clips its sheet to the used range, and unclipped we painted the whole
   * empty grid around it.
   */
  clip?: {
    readonly left: number;
    readonly top: number;
    readonly right: number;
    readonly bottom: number;
  };
}

export const DEFAULT_PEN: MetaPen = {
  kind: 'pen',
  colorHex: '000000',
  widthLu: 1,
  style: 'solid',
};
export const DEFAULT_BRUSH: MetaBrush = { kind: 'brush', colorHex: 'FFFFFF', hollow: false };

/** A device context in its documented initial state (MS-WMF §3.1.5). */
export function newDeviceContext(): DeviceContext {
  return {
    pen: DEFAULT_PEN,
    brush: DEFAULT_BRUSH,
    textColorHex: '000000',
    bkColorHex: 'FFFFFF',
    bkOpaque: true,
    alignH: 'left',
    alignBaseline: false,
    alignCurrent: false,
    fillRule: 'evenodd', // ALTERNATE is the documented default
    x: 0,
    y: 0,
    transform: [1, 0, 0, 1, 0, 0],
  };
}

/** Where the pen stands after a text set at it (see `DeviceContext.alignCurrent`). */
export function advancePen(dc: DeviceContext, advance = 0): void {
  if (!dc.alignCurrent || dc.alignH === 'center') return;
  dc.x += dc.alignH === 'right' ? -advance : advance;
}

export function cloneDc(dc: DeviceContext): DeviceContext {
  return { ...dc };
}

/**
 * Whether a primitive bounded by `box` is wholly outside the device context's
 * clip. Partial overlaps are kept whole — the reader discards what the clip
 * excludes rather than cutting geometry, which is a missing cut, never wrong
 * content.
 *
 * @param dc  The device context, for its clip.
 * @param box The primitive's bounds in logical units.
 * @returns `true` when nothing of it would be drawn.
 */
export function clippedAway(
  dc: DeviceContext,
  box: { left: number; top: number; right: number; bottom: number },
): boolean {
  const c = dc.clip;
  if (!c) return false;
  return box.right < c.left || box.left > c.right || box.bottom < c.top || box.top > c.bottom;
}

/** The intersection of a device context's clip with another rectangle. */
export function intersectClip(
  dc: DeviceContext,
  rect: { left: number; top: number; right: number; bottom: number },
): NonNullable<DeviceContext['clip']> {
  const c = dc.clip;
  if (!c) return rect;
  return {
    left: Math.max(c.left, rect.left),
    top: Math.max(c.top, rect.top),
    right: Math.min(c.right, rect.right),
    bottom: Math.min(c.bottom, rect.bottom),
  };
}

/**
 * A primitive's bounds in the units it is stored in, for the clip test.
 *
 * @param prim The primitive.
 * @returns Its bounding rectangle; a text run's is its reference point, since
 *          the box it fills is not known until it is measured.
 */
export function primBounds(prim: PicturePrim): {
  left: number;
  top: number;
  right: number;
  bottom: number;
} {
  if (prim.kind === 'text') {
    // A run's box is not known until it is measured; its reference point is.
    return { left: prim.x, top: prim.y, right: prim.x, bottom: prim.y };
  }
  if (prim.kind === 'image') {
    return {
      left: prim.x,
      top: prim.y,
      right: prim.x + prim.width,
      bottom: prim.y + prim.height,
    };
  }
  let left = Infinity;
  let top = Infinity;
  let right = -Infinity;
  let bottom = -Infinity;
  for (const path of prim.paths) {
    for (const sg of path.segments) {
      if (!('x' in sg)) continue;
      left = Math.min(left, sg.x);
      right = Math.max(right, sg.x);
      top = Math.min(top, sg.y);
      bottom = Math.max(bottom, sg.y);
    }
  }
  return Number.isFinite(left)
    ? { left, top, right, bottom }
    : { left: 0, top: 0, right: 0, bottom: 0 };
}

/** A COLORREF (`0x00bbggrr`) as the 6-hex this codebase's colours use. */
export function colorRef(v: number): string {
  const r = v & 0xff;
  const g = (v >>> 8) & 0xff;
  const b = (v >>> 16) & 0xff;
  return [r, g, b]
    .map((c) => c.toString(16).padStart(2, '0'))
    .join('')
    .toUpperCase();
}

/** Apply the world transform to a point. */
export function applyTransform(
  t: DeviceContext['transform'],
  x: number,
  y: number,
): { x: number; y: number } {
  return { x: t[0] * x + t[2] * y + t[4], y: t[1] * x + t[3] * y + t[5] };
}
