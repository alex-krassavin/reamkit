// Format-agnostic vector model (paths, strokes, shapes) — the shared
// vocabulary of every writer, plus the path-data/flip helpers every emitter
// of that vocabulary needs. The PDF operator emission lives in
// pdf/vector-graphics (oop-design §8, C9 — this move cut the svg→pdf model
// dependency).

/**
 * One drawing operator of a path, in the y-up local frame. The `op` discriminant
 * mirrors the PDF path operators noted on each arm (`m`/`l`/`c`/`h`).
 */
export type PathSegment =
  | { readonly op: 'move'; readonly x: number; readonly y: number } // m
  | { readonly op: 'line'; readonly x: number; readonly y: number } // l
  | {
      readonly op: 'cubic'; // c
      readonly x1: number;
      readonly y1: number;
      readonly x2: number;
      readonly y2: number;
      readonly x: number;
      readonly y: number;
    }
  | { readonly op: 'close' }; // h

/**
 * How a preset's path shades the shape's fill (DrawingML's `a:path` `fill`,
 * ST_PathFillMode): lighter or darker, a little or more, as the faces of a
 * cube or a bevel and the lid of a can are drawn; or not at all, a line only
 * stroked, as a smiley's mouth is.
 */
export type PathFillMode = 'none' | 'lighten' | 'lightenLess' | 'darken' | 'darkenLess';

/** A single subpath: a sequence of {@link PathSegment}s plus an optional fill rule. */
export interface VectorPath {
  readonly segments: ReadonlyArray<PathSegment>;
  /**
   * Winding rule for filling (§8.5.3.3). Defaults to nonzero. `evenodd` selects
   * the `*` painting variants (`f*`/`B*`).
   */
  readonly fillRule?: 'nonzero' | 'evenodd';
  /** How the path shades the shape's fill; absent, the fill as it is. */
  readonly fillMode?: PathFillMode;
  /** The shape's line does not follow the path. */
  readonly unstroked?: true;
  /**
   * Painted for itself, over the shape's paths before it. Paths without a word
   * of it are one outline, filled in one go, and its fill rule may cut one of
   * them out of another.
   */
  readonly apart?: true;
}

/** The paths of a shape its fill goes on. */
export function filledPaths(paths: ReadonlyArray<VectorPath>): ReadonlyArray<VectorPath> {
  return paths.some((p) => p.fillMode === 'none')
    ? paths.filter((p) => p.fillMode !== 'none')
    : paths;
}

/** The paths of a shape its line follows. */
export function strokedPaths(paths: ReadonlyArray<VectorPath>): ReadonlyArray<VectorPath> {
  return paths.some((p) => p.unstroked === true) ? paths.filter((p) => !p.unstroked) : paths;
}

/** A box in a shape's own frame, its y counted up. */
export interface PathBox {
  readonly minX: number;
  readonly minY: number;
  readonly maxX: number;
  readonly maxY: number;
}

/** A stroke description: colour, width, line cap/join and dash pattern. */
export interface StrokeStyle {
  /** Stroke colour as 6-hex, no leading `#`. */
  readonly colorHex: string; // 6-hex, no leading '#'
  readonly widthPt: number;
  readonly cap?: 'butt' | 'round' | 'square'; // §8.4.3.3 → 0|1|2 J
  readonly join?: 'miter' | 'round' | 'bevel'; // §8.4.3.4 → 0|1|2 j
  /** Dash pattern in points (§8.4.3.6). Empty/omitted = solid line. */
  readonly dash?: ReadonlyArray<number>;
  /** How opaque the line is, `0..1`, apart from the fill's; absent is opaque. */
  readonly alpha?: number;
  /**
   * The colour of the half of the line that lies on the shape's own fill, where
   * a see-through line is painted solid (PDF/A-1) and comes out in two.
   */
  readonly insideHex?: string;
  /**
   * The lines side by side that it is within its width, from the outside in: only until
   * `paintedParts` has made a stroke of each.
   */
  readonly compound?: 'dbl' | 'thickThin' | 'thinThick' | 'tri';
}

/**
 * §20.1.8.45 — a drop shadow: the silhouette of a shape, offset by
 * `(dxPt, dyPt)` in the page's own frame (y down), in `colorHex` at `alpha`. It
 * is cast by the shape's `paths`, filled, and by what else is stated here, each
 * as opaque as it is itself.
 */
export interface VectorShadow {
  readonly dxPt: number;
  readonly dyPt: number;
  /** How soft the edge is, as the file states it (`blurRad`). */
  readonly blurPt: number;
  readonly colorHex: string;
  readonly alpha: number;
  /**
   * Where the shadow lies before it is offset, when it is not the shape's own
   * size and upright: a map of the page, y down.
   */
  readonly warp?: readonly [number, number, number, number, number, number];
  /** How opaque what is filled is; 0 for a shape that is empty. Absent, it is solid. */
  readonly fillAlpha?: number;
  /** The gradient it is filled with, where that lets more through in one place than in another. */
  readonly fillFade?: ShapeGradient;
  /** The picture it is filled with, where that lets something through or leaves a part of it free. */
  readonly fillPicture?: ShadowPicture;
  /** The line round it, its opacity with it. */
  readonly line?: StrokeStyle;
  /** Where that line runs, when it is not round the `paths`. */
  readonly linePaths?: ReadonlyArray<VectorPath>;
  /** The heads the line ends in, as opaque as it is. */
  readonly heads?: ReadonlyArray<VectorPath>;
  /** The one colour it falls on, where that is known and the file may hold no transparency. */
  readonly groundHex?: string;
}

/** A picture that casts a shadow where there is something of it to see. */
export interface ShadowPicture {
  readonly resourceName: string;
  /** Where it lies: a map of the unit square, y down, into the frame of the shape's paths. */
  readonly map: readonly [number, number, number, number, number, number];
  /** It is laid side by side with itself both ways. */
  readonly repeats?: true;
  /** §20.1.8.58 `a:tile @flip` — which way every second copy of it is mirrored. */
  readonly flip?: 'x' | 'y' | 'xy';
  /** §20.1.8.55 `a:srcRect` — the part of it that is shown. */
  readonly crop?: {
    readonly left: number;
    readonly top: number;
    readonly right: number;
    readonly bottom: number;
  };
  /** How opaque it is drawn, `0..1`. */
  readonly alpha?: number;
}

/**
 * One stop of a {@link ShapeGradient}: a colour pinned at a fractional `offset`
 * along the gradient axis.
 */
export interface GradientStop {
  /** Position along the gradient axis, `0..1`. */
  readonly offset: number; // 0..1
  /** Stop colour as 6-hex, no leading `#`. */
  readonly colorHex: string; // 6-hex, no leading '#'
  /**
   * §20.1.2.3.1 `a:alpha` — how opaque THIS stop is, `0..1`; absent is opaque.
   * The colour beside it is the stop's own, not composited over the paper.
   */
  readonly alpha?: number;
}

/**
 * A gradient fill — the format-agnostic vocabulary shared by the shape model
 * (DrawingML `a:gradFill`) and the readers (PDF axial/radial shadings, EP16). A
 * linear gradient runs along `angle` (degrees clockwise, 0 = left→right); a
 * radial gradient runs centre→edge. Stops are sorted, offset `0..1`.
 */
export interface ShapeGradient {
  readonly kind: 'linear' | 'radial';
  /** Linear only: gradient direction in degrees clockwise (0 = left→right). */
  readonly angle?: number; // linear only: degrees clockwise, 0 = left→right
  /**
   * Linear only, §20.1.8.41 `@scaled`: the angle is that of the box pressed into
   * a square. Absent, it is the angle on the page, whatever the box measures.
   */
  readonly scaled?: true;
  /**
   * §20.1.8.33 `@rotWithShape="0"`: the gradient neither turns nor mirrors with
   * its shape, but is laid in the upright box the shape takes on its page. A
   * sweep that says so is drawn as if it turned.
   */
  readonly heldToPage?: true;
  /**
   * Radial only: where the first stop sits inside the box, as fractions of it
   * (`{x: 0, y: 0}` is the top-left corner). Absent means the middle, which is
   * where DrawingML's own `a:path` puts it; VML's `@focusposition` is a corner
   * unless it says otherwise, and fill.docx's page sweep starts in one. That of
   * a sweep in circles may lie outside of the box.
   */
  readonly center?: { readonly x: number; readonly y: number };
  /**
   * Radial only, §20.1.8.59 `a:tileRect`: the box whose corners a sweep in circles runs out
   * to, as how far in from each side of the shape's own it lies, in shares of that.
   */
  readonly tile?: {
    readonly left: number;
    readonly top: number;
    readonly right: number;
    readonly bottom: number;
  };
  /**
   * Radial only: the shape of the sweep's contours. Circles by default, which
   * is what DrawingML's `a:path path="circle"` draws, out to the box's corners;
   * VML's `gradientRadial` grows RECTANGLES out to the box instead, and so does
   * the page background of fill.docx, or in a round shape the box's own
   * ellipses. Both of those reach their last stop at the edge of the box on
   * every side, however near to one of them they start.
   */
  readonly sweep?: 'circle' | 'rect' | 'oval';
  /** Radial only: §20.1.8.46 `path="shape"` — in an ellipse the sweep is one of ellipses, not of {@link sweep}. */
  readonly byShape?: true;
  /** Radial only: every circle of the sweep has {@link center} in its middle, as LibreOffice draws them. */
  readonly aboutFocus?: true;
  /**
   * How the colours between two stops are mixed: evenly, channel by channel,
   * where nothing is said, and `'office'` along the curve Word, Excel and
   * PowerPoint mix two colours on. The stops stay the ones the file states; a
   * renderer draws what `drawnGradient` makes of them, which is mixed evenly.
   */
  readonly mix?: 'office';
  readonly stops: ReadonlyArray<GradientStop>;
}

/**
 * A drawable shape: one or more {@link VectorPath}s with a fill (solid or
 * gradient), an optional stroke, and the CTM that maps its local frame onto the
 * page.
 */
export interface VectorShape {
  readonly paths: ReadonlyArray<VectorPath>;
  /**
   * Non-stroking fill colour (6-hex). Omitted = no fill. When `fillGradient` is
   * present this carries its solid approximation (writers without gradient
   * support, e.g. the plain PDF emitter, paint this instead).
   */
  readonly fillColorHex?: string;
  /**
   * A gradient fill (EP16). Writers that support gradients (SVG) prefer this
   * over `fillColorHex`.
   */
  readonly fillGradient?: ShapeGradient;
  /**
   * The box the gradient is laid in, in the shape's own frame. Absent, it is the
   * box its paths take; a part of a shape states that of the whole.
   */
  readonly gradientBox?: PathBox;
  /**
   * §20.1.2.3.1 — the fill's opacity, `0..1`. Absent is opaque. Writers without
   * transparency paint `fillColorHex` at full strength.
   */
  readonly fillAlpha?: number;
  /** Stroke description. Omitted = no stroke. */
  readonly stroke?: StrokeStyle;
  /** §20.1.8.45 — the shadow drawn UNDER this shape. */
  readonly shadow?: VectorShadow;
  /**
   * CTM applied via `cm` (§8.3.4): maps the local frame onto the page. The
   * 6-tuple is `[a b c d e f]` of the matrix `[[a b 0][c d 0][e f 1]]`.
   */
  readonly transform: readonly [number, number, number, number, number, number];
}

/** Fluent builder so geometry modules read like the shape they describe. */
export class PathBuilder {
  private readonly segments: Array<PathSegment> = [];

  /** Begin a new subpath at `(x, y)`. */
  moveTo(x: number, y: number): this {
    this.segments.push({ op: 'move', x, y });
    return this;
  }

  /** Add a straight segment to `(x, y)`. */
  lineTo(x: number, y: number): this {
    this.segments.push({ op: 'line', x, y });
    return this;
  }

  /** Add a cubic Bézier to `(x, y)` with control points `(x1, y1)` and `(x2, y2)`. */
  cubicTo(x1: number, y1: number, x2: number, y2: number, x: number, y: number): this {
    this.segments.push({ op: 'cubic', x1, y1, x2, y2, x, y });
    return this;
  }

  /** Append already-built segments (e.g. an arc decomposed into cubics). */
  append(segments: ReadonlyArray<PathSegment>): this {
    for (const s of segments) this.segments.push(s);
    return this;
  }

  /** Close the current subpath back to its start. */
  close(): this {
    this.segments.push({ op: 'close' });
    return this;
  }

  /** Snapshot the accumulated segments as a {@link VectorPath}. */
  build(fillRule?: 'nonzero' | 'evenodd'): VectorPath {
    return { segments: this.segments.slice(), ...(fillRule ? { fillRule } : {}) };
  }
}

// Emit the content-stream operators for one shape as a list of lines. Fully
// self-contained inside its own q…Q so stroke/dash/colour state never leaks
// into a neighbouring pass.

/**
 * Compose the page flip with a local→page CTM built in the y-up frame, so the
 * stored transform targets the top-left frame the PageDoc schema froze on.
 * The flip is an involution: the PDF emitter applies the same operation to
 * recover the y-up matrix. Negating the linear part only flips sign bits
 * (exact in IEEE 754); the y-translation is the one component that re-rounds.
 *
 * @param m          The local→page CTM 6-tuple `[a b c d e f]`.
 * @param pageHeight The page height the y-translation flips about.
 */
export function flipTransform(
  m: readonly [number, number, number, number, number, number],
  pageHeight: number,
): [number, number, number, number, number, number] {
  return [m[0], -m[1], m[2], -m[3], m[4], pageHeight - m[5]];
}

/**
 * SVG path-data string from `segments`, in raw coordinates (the caller's
 * transform maps the local frame into the target one).
 *
 * @param fmt Number formatter applied to every coordinate.
 */
export function svgPathData(
  segments: ReadonlyArray<PathSegment>,
  fmt: (n: number) => string,
): string {
  const parts: Array<string> = [];
  for (const s of segments) {
    if (s.op === 'move') parts.push(`M ${fmt(s.x)} ${fmt(s.y)}`);
    else if (s.op === 'line') parts.push(`L ${fmt(s.x)} ${fmt(s.y)}`);
    else if (s.op === 'cubic')
      parts.push(`C ${fmt(s.x1)} ${fmt(s.y1)} ${fmt(s.x2)} ${fmt(s.y2)} ${fmt(s.x)} ${fmt(s.y)}`);
    else parts.push('Z');
  }
  return parts.join(' ');
}
