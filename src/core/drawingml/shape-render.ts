// Shape model → vector primitives (paths, stroke, placement matrix) — the
// format-agnostic half of shape rendering, shared by the layout engine (PDF /
// SVG via PageDoc) and the HTML writer (inline <svg>). Pure math: no fonts,
// no pagination.

import type { ShapeDash, ShapeGeometry, ShapeLine, ShapeShadow } from '@/core/document-model';
import type {
  PathBox,
  PathFillMode,
  PathSegment,
  ShapeGradient,
  StrokeStyle,
  VectorPath,
  VectorShape,
} from '@/core/vector';

import type { TextRectInsets } from '@/core/drawingml/preset-geometry';
import { filledPaths, flipTransform, strokedPaths } from '@/core/vector';
import { customPaths } from '@/core/drawingml/custom-paths';
import { formulaPaths, formulaTextRect } from '@/core/drawingml/shape-formulas';
import { gradientAxis, pathsBox } from '@/core/drawingml/gradient-axis';
import { castShadow, shadowParts } from '@/core/drawingml/shape-shadow';
import { presetPaths, presetTextRect, rectPath } from '@/core/drawingml/preset-geometry';

/** EMU per point: 1 inch = 914400 EMU = 72 pt, so 1 pt = 12700 EMU. */
export const EMU_PER_PT = 12700;

// a:ln default width when @w is absent (9525 EMU = 0.75pt).
const DEFAULT_LINE_WIDTH_EMU = 9525;

/** Word's default left/right text-box inset (§20.1.2.1) — 0.1", in points. */
export const DEFAULT_INSET_LR_PT = 91440 / EMU_PER_PT;
/** Word's default top/bottom text-box inset (§20.1.2.1) — 0.05", in points. */
export const DEFAULT_INSET_TB_PT = 45720 / EMU_PER_PT;

/**
 * Build the vector path(s) for a shape's geometry, sized `widthPt`×`heightPt`.
 * Dispatches preset geometries to {@link presetPaths} (falling back to the
 * bounding rectangle for unknown presets) and custom geometries to
 * {@link customPaths}.
 *
 * @param geometry The shape geometry (preset or custom).
 * @param widthPt  Box width in points.
 * @param heightPt Box height in points.
 * @returns The path(s) in the local y-up frame.
 */
export function buildShapePaths(
  geometry: ShapeGeometry,
  widthPt: number,
  heightPt: number,
): Array<VectorPath> {
  if (geometry.kind === 'preset') {
    const paths = presetPaths(
      geometry.preset ?? 'rect',
      widthPt,
      heightPt,
      geometry.adjust ?? new Map(),
    );
    return paths ?? [rectPath(widthPt, heightPt)];
  }
  if (geometry.custom) return customPaths(geometry.custom, widthPt, heightPt);
  if (geometry.formulas) return formulaPaths(geometry.formulas, widthPt, heightPt);
  return [rectPath(widthPt, heightPt)];
}

/**
 * Where a shape sets its text (§20.1.9.22), as insets from the edges of its box.
 *
 * @param geometry The shape geometry (preset or custom).
 * @param widthPt  Box width in points.
 * @param heightPt Box height in points.
 * @returns The insets, or `null` where the rectangle is the whole box.
 */
export function shapeTextRect(
  geometry: ShapeGeometry,
  widthPt: number,
  heightPt: number,
): TextRectInsets | null {
  if (geometry.formulas) return formulaTextRect(geometry.formulas, widthPt, heightPt);
  return geometry.kind === 'preset'
    ? presetTextRect(geometry.preset ?? '', widthPt, heightPt, geometry.adjust ?? new Map())
    : null;
}

/**
 * A shape as the plain ones it is painted as, in their order: its shadow, each of
 * its filled paths in its own shade, and its line round them all. Word and Excel
 * for Mac print a shape of several paths this way, fills first and lines last,
 * also where they are see-through and lie over each other (our probe cg2).
 *
 * @param shape The shape.
 * @returns The shapes to paint; the shape itself, where its paths are one outline.
 */
export function paintedParts(shape: VectorShape): ReadonlyArray<VectorShape> {
  const { paths, transform, shadow, stroke, ...fill } = shape;
  const isFilled = fill.fillColorHex !== undefined || fill.fillGradient !== undefined;
  const shadows = shadow ? shadowParts(shape, isFilled) : [];
  const inParts = paths.some(
    (p) => p.apart === true || p.fillMode !== undefined || p.unstroked === true,
  );
  if (!inParts) {
    if (!shadow) return [shape];
    const { shadow: _stated, ...plain } = shape;
    const [cast] = shadows;
    // One that lies as the shape does is drawn from the shape's own outline.
    return shadows.length === 1 && shadow.warp === undefined && cast?.shadow
      ? [{ ...plain, shadow: cast.shadow }]
      : [...shadows, plain];
  }
  // The faces of a preset cast one shadow and have one line round them, a file's
  // own paths one each.
  const apart = paths.some((p) => p.apart === true);
  const outlines = (of: ReadonlyArray<VectorPath>): Array<Array<VectorPath>> => {
    const plain = of.map(plainPath);
    return apart ? plain.map((path) => [path]) : plain.length > 0 ? [plain] : [];
  };
  const filled = filledPaths(paths);
  const out: Array<VectorShape> = [...shadows];
  if (isFilled) {
    const box = fill.fillGradient && pathsBox(filled);
    for (const path of filled) {
      const shaded = (hex: string): string => pathFillColor(hex, path.fillMode);
      out.push({
        ...fill,
        paths: [plainPath(path)],
        transform,
        ...(fill.fillColorHex !== undefined ? { fillColorHex: shaded(fill.fillColorHex) } : {}),
        ...(fill.fillGradient ? { fillGradient: shadedGradient(fill.fillGradient, shaded) } : {}),
        ...(box ? { gradientBox: box } : {}),
      });
    }
  }
  if (stroke) {
    const lines = outlines(strokedPaths(paths));
    out.push(...lines.map((outline) => ({ paths: outline, transform, stroke })));
  }
  return out;
}

/**
 * The shadow of a picture that is drawn by itself, not as a shape's fill: that of
 * its box, its frame with it.
 *
 * @param shadow  The shadow as the file states it.
 * @param box     The picture's box before it is turned, on a page whose y runs down.
 * @param picture How it is turned and mirrored, and its frame.
 * @returns A shape of nothing but the shadow.
 */
export function pictureShadow(
  shadow: ShapeShadow,
  box: {
    readonly x: number;
    readonly y: number;
    readonly width: number;
    readonly height: number;
  },
  picture: {
    readonly rotationDeg?: number;
    readonly flipH?: boolean;
    readonly flipV?: boolean;
    readonly outline?: Pick<StrokeStyle, 'colorHex' | 'widthPt'>;
  },
): VectorShape {
  const { x, y, width, height } = box;
  const { rotationDeg = 0, flipH = false, flipV = false, outline } = picture;
  const turn = { rotation60k: rotationDeg * 60000, flipH, flipV };
  // Laid out on a page as low as the box's foot, which the flip takes back.
  const foot = y + height;
  const shape = {
    paths: [rectPath(width, height)],
    transform: flipTransform(
      buildShapeTransform(x, 0, width, height, turn.rotation60k, flipH, flipV),
      foot,
    ),
    ...(outline ? { stroke: outline } : {}),
  };
  const cast = shadowParts({ ...shape, shadow: castShadow(shadow, shape, turn) }, true);
  return cast[0]!;
}

/** The outline of a path, without a word of how it is painted. */
function plainPath({ segments, fillRule }: VectorPath): VectorPath {
  return { segments, ...(fillRule ? { fillRule } : {}) };
}

/** A gradient with each of its colours in a shade. */
function shadedGradient(gradient: ShapeGradient, shaded: (hex: string) => string): ShapeGradient {
  const stops = gradient.stops.map((stop) => ({ ...stop, colorHex: shaded(stop.colorHex) }));
  return { ...gradient, stops };
}

// How much white or black each fill mode lays over the fill, out of 255.
const FILL_MODE_SHADE: Readonly<Record<Exclude<PathFillMode, 'none'>, readonly [number, number]>> =
  {
    lighten: [255, 102],
    lightenLess: [255, 50],
    darken: [0, 102],
    darkenLess: [0, 50],
  };

/**
 * The colour a preset's path fills in, from the shape's fill and the path's
 * fill mode, as Word for Mac shades it: white or black laid over each channel,
 * 102/255 of it to lighten or darken and 50/255 a little (our probes po oH–oL
 * and oM–oV, the cube, the can, the bevel in eleven fills, greys and colours:
 * every channel to the step; BFBFBF comes out 9A9A9A darkened a little,
 * 737373 darkened, CCCCCC and D9D9D9 lightened, where LibreOffice's 0.8 makes
 * the first 999999).
 *
 * @param colorHex The shape's fill, six hex digits.
 * @param mode     The path's fill mode, or `undefined` for the fill as it is.
 * @returns The colour, six upper-case hex digits; the fill itself for a path
 *   that is not filled.
 */
export function pathFillColor(colorHex: string, mode: PathFillMode | undefined): string {
  if (mode === undefined || mode === 'none') return colorHex;
  const [over, alpha] = FILL_MODE_SHADE[mode];
  const num = parseInt(colorHex, 16);
  if (Number.isNaN(num)) return colorHex;
  return [16, 8, 0]
    .map((shift) => {
      const c = (num >> shift) & 255;
      return Math.round(c + ((over - c) * alpha) / 255)
        .toString(16)
        .padStart(2, '0');
    })
    .join('')
    .toUpperCase();
}

/**
 * A gradient's solid approximation: the per-channel average of its stop colours
 * (EP16). Writers without gradient support (the plain PDF emitter) paint this.
 *
 * @param gradient The gradient fill.
 * @returns The averaged colour as uppercase RRGGBB (`'000000'` if no valid stops).
 */
export function gradientToSolid(gradient: ShapeGradient): string {
  let r = 0;
  let g = 0;
  let b = 0;
  let n = 0;
  for (const stop of gradient.stops) {
    const num = parseInt(stop.colorHex, 16);
    if (Number.isNaN(num)) continue;
    r += (num >> 16) & 255;
    g += (num >> 8) & 255;
    b += num & 255;
    n++;
  }
  if (n === 0) return '000000';
  const hx = (x: number): string =>
    Math.round(x / n)
      .toString(16)
      .padStart(2, '0');
  return (hx(r) + hx(g) + hx(b)).toUpperCase();
}

/**
 * An SVG `<linearGradient>` / `<radialGradient>` definition for a gradient fill
 * (EP16), shared by the SVG and HTML writers. Its line and its circles are laid
 * in the shape's own frame, as a PDF's shading is, and so are the same in all
 * three; a sweep in rectangles or ellipses, which SVG does not know, is drawn as
 * an ellipse of the box.
 *
 * @param id     The gradient element id (referenced by `fill="url(#id)"`).
 * @param g      The gradient fill.
 * @param box    The box it is laid in, in the shape's own frame, y up.
 * @param placed How that frame stands on the page.
 * @returns The `<linearGradient>` or `<radialGradient>` markup, nothing where
 *          there is no box.
 */
export function gradientSvgDef(
  id: string,
  g: ShapeGradient,
  box: PathBox | undefined,
  placed: VectorShape['transform'],
): string {
  if (!box) return '';
  const n = (x: number): string => String(Math.round(x * 1e4) / 1e4);
  const stops = g.stops
    .map((s) => {
      const alpha = s.alpha ?? 1;
      const seen = alpha < 1 ? ` stop-opacity="${n(alpha)}"` : '';
      return `<stop offset="${n(s.offset)}" stop-color="#${s.colorHex}"${seen}/>`;
    })
    .join('');
  const c = g.center ?? { x: 0.5, y: 0.5 };
  const [width, height] = [box.maxX - box.minX, box.maxY - box.minY];
  const units = 'gradientUnits="userSpaceOnUse"';
  if (g.kind === 'radial' && (g.sweep ?? 'circle') !== 'circle') {
    // Laid in a box of one by one, stretched to the shape's. The centre counts
    // down from the top, and this frame up: tdf114848.pptx lights its panel from
    // the top-left corner and we lit it from the bottom-left.
    const stretch = `matrix(${[width, 0, 0, height, box.minX, box.minY].map(n).join(' ')})`;
    const at = `cx="${n(c.x)}" cy="${n(1 - c.y)}" r="${n(g.center ? Math.SQRT2 / 2 : 0.5)}"`;
    return `<radialGradient id="${id}" ${units} gradientTransform="${stretch}" ${at}>${stops}</radialGradient>`;
  }
  if (g.kind === 'radial') {
    const at = `cx="${n(box.minX + c.x * width)}" cy="${n(box.maxY - c.y * height)}"`;
    const r = `r="${n(Math.hypot(width, height) / 2)}"`;
    return `<radialGradient id="${id}" ${units} ${at} ${r}>${stops}</radialGradient>`;
  }
  const { from, to } = gradientAxis(g, box, placed);
  return (
    `<linearGradient id="${id}" ${units} x1="${n(from.x)}" y1="${n(from.y)}" ` +
    `x2="${n(to.x)}" y2="${n(to.y)}">${stops}</linearGradient>`
  );
}

// §20.1.10.34/§20.1.10.35 — the three size steps an end decoration comes in,
// as multiples of the pen. A hairline arrow drawn at 3× a 0.75pt pen is a
// speck, so the pen is taken as at least a point: the head then lands near the
// 4-5pt Word draws, well short of LibreOffice's 9.
const LINE_END_STEPS: Record<'sm' | 'med' | 'lg', number> = { sm: 3, med: 4.5, lg: 6 };
const MIN_LINE_END_PEN_PT = 1;

/**
 * §20.1.8.24 / §20.1.8.42 — the arrowheads a line asks for at its ends, as
 * filled paths in the same local frame as the shape's own geometry. The head
 * rides the first point of the first subpath and the tail the last point of
 * the last one, each turned along the segment that reaches it.
 *
 * @param paths        The shape's geometry paths.
 * @param line         The parsed line (its `headEnd`/`tailEnd` are read).
 * @param strokeWidthPt The pen width the decorations are sized against.
 * @returns The decoration paths (empty when the line asks for none).
 */
export function lineEndPaths(
  paths: ReadonlyArray<VectorPath>,
  line: ShapeLine | undefined,
  strokeWidthPt: number,
): Array<VectorPath> {
  if (!line || (!line.headEnd && !line.tailEnd) || line.fill === 'none') return [];
  const pts = pathPoints(paths);
  if (pts.length < 2) return [];
  const out: Array<VectorPath> = [];
  const pen = Math.max(strokeWidthPt, MIN_LINE_END_PEN_PT);
  if (line.headEnd) {
    const p = pts[0]!;
    const q = pts[1]!;
    const path = endPath(line.headEnd, p, q, pen);
    if (path) out.push(path);
  }
  if (line.tailEnd) {
    const p = pts[pts.length - 1]!;
    const q = pts[pts.length - 2]!;
    const path = endPath(line.tailEnd, p, q, pen);
    if (path) out.push(path);
  }
  return out;
}

// The path's points in order, ignoring which operator produced them: enough to
// know where a line starts and ends and which way it is going there.
function pathPoints(paths: ReadonlyArray<VectorPath>): Array<{ x: number; y: number }> {
  const out: Array<{ x: number; y: number }> = [];
  for (const path of paths) {
    for (const seg of path.segments) {
      if (seg.op === 'close') continue;
      out.push({ x: seg.x, y: seg.y });
    }
  }
  return out;
}

// One decoration at `tip`, pointing away from `from`.
function endPath(
  end: NonNullable<ShapeLine['headEnd']>,
  tip: { x: number; y: number },
  from: { x: number; y: number },
  pen: number,
): VectorPath | undefined {
  const dx = tip.x - from.x;
  const dy = tip.y - from.y;
  const len = Math.hypot(dx, dy);
  if (len < 1e-6) return undefined;
  // Unit vector along the line (ux, uy) and its normal (nx, ny).
  const ux = dx / len;
  const uy = dy / len;
  const nx = -uy;
  const ny = ux;
  const L = LINE_END_STEPS[end.length ?? 'med'] * pen;
  const W = LINE_END_STEPS[end.width ?? 'med'] * pen;
  const at = (along: number, across: number): { x: number; y: number } => ({
    x: tip.x - ux * along + nx * across,
    y: tip.y - uy * along + ny * across,
  });
  const segments: Array<PathSegment> = [];
  const move = (p: { x: number; y: number }): void => {
    segments.push({ op: 'move', x: p.x, y: p.y });
  };
  const line2 = (p: { x: number; y: number }): void => {
    segments.push({ op: 'line', x: p.x, y: p.y });
  };
  if (end.type === 'diamond') {
    move(at(0, 0));
    line2(at(L / 2, W / 2));
    line2(at(L, 0));
    line2(at(L / 2, -W / 2));
  } else if (end.type === 'oval') {
    // A circle centred half a length back, drawn as four arcs' worth of
    // Béziers would be exact; the octagon below is within a pen width of it.
    const r = W / 2;
    const c = at(L / 2, 0);
    for (let i = 0; i < 8; i++) {
      const a = (i / 8) * 2 * Math.PI;
      const p = { x: c.x + r * Math.cos(a), y: c.y + r * Math.sin(a) };
      if (i === 0) move(p);
      else line2(p);
    }
  } else if (end.type === 'stealth') {
    // A triangle with its back notched forward — the concave arrowhead.
    move(at(0, 0));
    line2(at(L, W / 2));
    line2(at(L * 0.6, 0));
    line2(at(L, -W / 2));
  } else {
    // 'triangle' and 'arrow' both draw as a filled triangle; Word's open
    // `arrow` is two strokes, which at these sizes reads the same.
    move(at(0, 0));
    line2(at(L, W / 2));
    line2(at(L, -W / 2));
  }
  segments.push({ op: 'close' });
  return { segments };
}

/**
 * Build a {@link StrokeStyle} from a shape's `a:ln` line, resolving the default
 * width (0.75pt), dash pattern and line cap. Returns `undefined` for no line or
 * an explicit no-fill stroke.
 *
 * @param line The parsed line, or `undefined`.
 * @returns The stroke style, or `undefined` when nothing should be stroked.
 */
export function buildStroke(line: ShapeLine | undefined): StrokeStyle | undefined {
  if (!line || line.fill === 'none') return undefined;
  const widthPt = line.width ?? DEFAULT_LINE_WIDTH_EMU / EMU_PER_PT;
  // §20.1.8.21 — the author's own pattern states its lengths as multiples of
  // the line's width, and it wins over any preset beside it.
  const custom = line.customDash?.map((n) => Math.max(0.01, n * widthPt));
  const dash =
    custom ?? (line.dash && line.dash !== 'solid' ? dashPattern(line.dash, widthPt) : undefined);
  // DrawingML 'flat' cap is PDF butt; round/square map straight through.
  const cap: StrokeStyle['cap'] | undefined = line.cap === 'flat' ? 'butt' : line.cap;
  return {
    colorHex: line.colorHex ?? '000000',
    widthPt,
    ...(line.alpha !== undefined && line.alpha < 1 ? { alpha: Math.max(0, line.alpha) } : {}),
    ...(dash ? { dash } : {}),
    ...(cap ? { cap } : {}),
  };
}

/**
 * A 6-hex colour drawn at `alpha` over white, as the opaque colour it comes to:
 * for a mark that has no opacity of its own to be drawn with.
 */
export function overWhite(hex: string, alpha: number): string {
  const n = parseInt(hex, 16);
  if (Number.isNaN(n)) return hex;
  const a = Math.max(0, Math.min(1, alpha));
  return [16, 8, 0]
    .map((shift) =>
      Math.round(255 - (255 - ((n >> shift) & 255)) * a)
        .toString(16)
        .padStart(2, '0'),
    )
    .join('')
    .toUpperCase();
}

/**
 * §20.1.10.49 — the dashes Office draws for each preset, on and off from a
 * dash in widths of the line, as Excel's PDF of our probe x8d strokes them at
 * 1 pt and at 4 pt (`cap="flat"`), and as a table cell's rule takes them
 * (table-style.ts). A dot was one width on and two off where Office leaves
 * three, and the two dots and the system dash-dot had no pattern of their own.
 *
 * @param dash The preset.
 * @param w    The line's width, in points.
 * @returns The pattern in points, or `undefined` for a solid line.
 */
function dashPattern(dash: ShapeDash, w: number): Array<number> | undefined {
  const u = Math.max(w, 0.1);
  switch (dash) {
    case 'solid':
      return undefined;
    case 'dot':
      return [u, 3 * u];
    case 'dash':
      return [4 * u, 3 * u];
    case 'dashDot':
      return [4 * u, 3 * u, u, 3 * u];
    case 'lgDash':
      return [8 * u, 3 * u];
    case 'lgDashDot':
      return [8 * u, 3 * u, u, 3 * u];
    case 'lgDashDotDot':
      return [8 * u, 3 * u, u, 3 * u, u, 3 * u];
    case 'sysDash':
      return [3 * u, u];
    case 'sysDot':
      return [u, u];
    case 'sysDashDot':
      return [3 * u, u, u, u];
    case 'sysDashDotDot':
      return [3 * u, u, u, u, u, u];
  }
}

/**
 * Build the 2×3 affine placement matrix `[a, b, c, d, e, f]` that positions a
 * shape's local y-up box at `(pageX, pageY)`, applying rotation and h/v flips
 * about the box centre. DrawingML `rot` is clockwise in y-down space ⇒ a
 * negative angle in PDF y-up.
 *
 * @param pageX       Box left, in page points.
 * @param pageY       Box bottom, in page points.
 * @param widthPt     Box width in points.
 * @param heightPt    Box height in points.
 * @param rotation60k Rotation in 1/60000°, clockwise.
 * @param flipH       Mirror horizontally.
 * @param flipV       Mirror vertically.
 * @returns The affine matrix as `[a, b, c, d, e, f]`.
 */
export function buildShapeTransform(
  pageX: number,
  pageY: number,
  widthPt: number,
  heightPt: number,
  rotation60k: number,
  flipH: boolean,
  flipV: boolean,
): [number, number, number, number, number, number] {
  const theta = (-rotation60k / 60000) * (Math.PI / 180);
  const sx = flipH ? -1 : 1;
  const sy = flipV ? -1 : 1;
  const cos = Math.cos(theta);
  const sin = Math.sin(theta);
  const a = sx * cos;
  const b = sx * sin;
  const c = -sy * sin;
  const d = sy * cos;
  const cxL = widthPt / 2;
  const cyL = heightPt / 2;
  const centerX = pageX + cxL;
  const centerY = pageY + cyL;
  const e = centerX - (a * cxL + c * cyL);
  const f = centerY - (b * cxL + d * cyL);
  return [a, b, c, d, e, f];
}

/**
 * §20.1.7.6 — the quarter turn a shape's turn rounds to, the one Office takes
 * where it needs the shape's frame level: 0 below 45°, 1 from 45° to just short
 * of 135°, 2 to 225°, 3 to 315°, and 0 again. Excel reads a sheet's two-cell
 * anchor as the frame turned back by it, swapped about its centre for an odd
 * quarter (our probe xr1: 24 rectangles, 44° kept, 45° swapped, 134° swapped,
 * 135° kept, 224° kept, 225° swapped, 314° swapped, 315° kept), and Word and
 * Excel set upright text in the text rectangle turned by it (xr2, po xA–xH).
 *
 * @param rotation60k The turn, in 60000ths of a degree, clockwise.
 * @returns The number of clockwise quarter turns, 0 to 3.
 */
export function quarterTurns(rotation60k: number): 0 | 1 | 2 | 3 {
  const deg = (((rotation60k / 60000) % 360) + 360) % 360;
  return (Math.floor((deg + 45) / 90) % 4) as 0 | 1 | 2 | 3;
}
