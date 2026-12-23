// PDF vector emission (ISO 32000 §8.5): VectorShape → content-stream
// operators. The model itself is format-agnostic and lives in core/vector.

import type { PathSegment, StrokeStyle, VectorPath, VectorShape } from '@/core/vector';

// Re-export the model so existing '@/pdf/vector-graphics' imports keep
// working; new code should import the model from '@/core/vector'.
export type { PathSegment, StrokeStyle, VectorPath, VectorShape } from '@/core/vector';
export { PathBuilder } from '@/core/vector';

/** The operators that set a stroke's pen: its width, ends, corners, dashes and colour. */
function penOf(stroke: StrokeStyle): Array<string> {
  const [r, g, b] = hexToRgb01(stroke.colorHex);
  return [
    `${num(stroke.widthPt)} w`,
    ...(stroke.cap !== undefined ? [`${capCode(stroke.cap)} J`] : []),
    ...(stroke.join !== undefined ? [`${joinCode(stroke.join)} j`] : []),
    ...(stroke.dash && stroke.dash.length > 0 ? [`[${stroke.dash.map(num).join(' ')}] 0 d`] : []),
    `${num(r)} ${num(g)} ${num(b)} RG`,
  ];
}

/**
 * Emit a {@link VectorShape}, but for its shadow (see `ShadowDrawings`), as PDF
 * content-stream operators (ISO 32000 §8.5), wrapped in a `q`/`Q` save-restore with the shape's transform as the CTM. The
 * subpaths are painted together, so the winding rule is decided once (even-odd
 * if any subpath asks); a shape whose paths are painted one by one comes here as
 * its `paintedParts`.
 *
 * @param shape       The shape to draw.
 * @param patternName When set, the fill is this named shading pattern from the
 *   page's `/Pattern` resources (a gradient, EP16b) rather than a solid colour;
 *   only used if the shape actually carries a `fillGradient`.
 * @param fillAlphaStateName When set, the fill is drawn under this named
 *   `/ExtGState`, and the outline outside of it.
 * @param strokeAlphaStateName When set, the outline is drawn under this one.
 * @returns The content-stream operator lines.
 */
export function emitVectorShape(
  shape: VectorShape,
  patternName?: string,
  fillAlphaStateName?: string,
  strokeAlphaStateName?: string,
): Array<string> {
  const out: Array<string> = [];
  const [a, b, c, d, e, f] = shape.transform;
  out.push('q');
  // §20.1.2.3.1 — a fill the document made TRANSPARENT is drawn transparent,
  // not composited over the paper: what stands behind the shape shows through
  // it, which is the whole point of the fill saying so.
  // The state is the fill's alone. The outline has an opacity of its own, so it
  // is drawn outside of it: 42474-2.ppt draws a black line round a fill at 50%.
  // It is set before the shape's transform: a see-through gradient's is a soft
  // mask, which stands where the transform of that moment puts it.
  const stroke = shape.stroke;
  const matrix = `${num(a)} ${num(b)} ${num(c)} ${num(d)} ${num(e)} ${num(f)} cm`;
  const filledApart =
    stroke !== undefined &&
    (fillAlphaStateName !== undefined || strokeAlphaStateName !== undefined);
  if (filledApart) out.push('q');
  if (fillAlphaStateName !== undefined) out.push(`/${fillAlphaStateName} gs`);
  out.push(matrix);
  // Ends the fill where the outline is drawn apart from it, and sets the pen.
  const endFill = (): void => {
    if (!filledApart) return;
    out.push('Q');
    if (strokeAlphaStateName !== undefined) out.push(`/${strokeAlphaStateName} gs`);
    out.push(matrix, ...penOf(stroke));
  };
  if (stroke && !filledApart) out.push(...penOf(stroke));
  // A gradient (EP16b) is a shading pattern set as the non-stroking colour;
  // otherwise a solid colour. Either way the path is painted with the same fill
  // operator below.
  const usePattern = patternName !== undefined && shape.fillGradient !== undefined;
  if (usePattern) {
    out.push(`/Pattern cs /${patternName} scn`);
  } else if (shape.fillColorHex) {
    const [r, g, bl] = hexToRgb01(shape.fillColorHex);
    out.push(`${num(r)} ${num(g)} ${num(bl)} rg`);
  }

  // A single painting operator covers every subpath constructed since the last
  // paint, so the winding rule is decided once: evenodd if any subpath asks.
  const evenodd = shape.paths.some((path) => path.fillRule === 'evenodd');
  const outline = shape.paths.flatMap((path) => path.segments.map(emitSegment));
  const filled = usePattern || shape.fillColorHex !== undefined;
  if (filledApart) {
    if (filled) out.push(...outline, paintOp(true, false, evenodd));
    endFill();
    out.push(...outline, 'S');
  } else {
    out.push(...outline, paintOp(filled, stroke !== undefined, evenodd));
  }
  if (stroke?.insideHex !== undefined) {
    out.push(...outline, evenodd ? 'W* n' : 'W n');
    out.push(...penOf({ ...stroke, colorHex: stroke.insideHex }), ...outline, 'S');
  }
  out.push('Q');
  return out;
}

/**
 * The operators that make `paths` the current CLIP, under `transform` — the
 * same local→y-up-page matrix {@link emitVectorShape} takes. Emitted inside the
 * caller's own `q`…`Q`, and followed by the inverse matrix so what comes after
 * is back in page coordinates.
 *
 * @param paths     The clip outline, in the shape's local frame.
 * @param transform The local→page matrix.
 * @returns The operators: `cm`, the path, `W n`, and the inverse `cm`.
 */
export function emitClipPath(
  paths: ReadonlyArray<VectorPath>,
  transform: readonly [number, number, number, number, number, number],
): Array<string> {
  const [a, b, c, d, e, f] = transform;
  const det = a * d - b * c;
  if (det === 0) return [];
  const out: Array<string> = [`${num(a)} ${num(b)} ${num(c)} ${num(d)} ${num(e)} ${num(f)} cm`];
  let evenodd = false;
  for (const path of paths) {
    if (path.fillRule === 'evenodd') evenodd = true;
    for (const seg of path.segments) out.push(emitSegment(seg));
  }
  out.push(evenodd ? 'W* n' : 'W n');
  // …and back to page coordinates for whatever the caller draws next.
  const ia = d / det;
  const ib = -b / det;
  const ic = -c / det;
  const id = a / det;
  out.push(
    `${num(ia)} ${num(ib)} ${num(ic)} ${num(id)} ` +
      `${num(-(e * ia + f * ic))} ${num(-(e * ib + f * id))} cm`,
  );
  return out;
}

function emitSegment(seg: PathSegment): string {
  switch (seg.op) {
    case 'move':
      return `${num(seg.x)} ${num(seg.y)} m`;
    case 'line':
      return `${num(seg.x)} ${num(seg.y)} l`;
    case 'cubic':
      return (
        `${num(seg.x1)} ${num(seg.y1)} ${num(seg.x2)} ${num(seg.y2)} ` +
        `${num(seg.x)} ${num(seg.y)} c`
      );
    case 'close':
      return 'h';
  }
}

// ISO 32000-1 §8.5.3 — pick the path-painting operator.
//   fill+stroke → B/B*   fill → f/f*   stroke → S   neither → n (no-op)
function paintOp(fill: boolean, stroke: boolean, evenodd: boolean): string {
  if (fill && stroke) return evenodd ? 'B*' : 'B';
  if (fill) return evenodd ? 'f*' : 'f';
  if (stroke) return 'S';
  return 'n';
}

const capCode = (c: 'butt' | 'round' | 'square'): number =>
  c === 'round' ? 1 : c === 'square' ? 2 : 0;

const joinCode = (j: 'miter' | 'round' | 'bevel'): number =>
  j === 'round' ? 1 : j === 'bevel' ? 2 : 0;

// Content-stream number formatter: fixed-precision, trailing zeros trimmed.
// Six decimals keep rotation-matrix coefficients (cos/sin) accurate to well
// under a point over a full page. Guards non-finite values, which would make
// the serializer throw and produce an invalid stream.
function num(n: number): string {
  if (!Number.isFinite(n)) return '0';
  if (Number.isInteger(n)) return String(n);
  return n.toFixed(6).replace(/0+$/, '').replace(/\.$/, '');
}

function hexToRgb01(hex: string): readonly [number, number, number] {
  const r = parseInt(hex.slice(0, 2), 16) / 255;
  const g = parseInt(hex.slice(2, 4), 16) / 255;
  const b = parseInt(hex.slice(4, 6), 16) / 255;
  return [r, g, b];
}
