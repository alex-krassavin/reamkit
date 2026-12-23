// A shape's shadow as SVG, shared by the SVG and the HTML writer.

import type { StrokeStyle, VectorPath, VectorShape } from '@/core/vector';

import { SHADOW_REACH, inkBox, shadowSigma } from '@/core/drawingml/shape-shadow';
import { gradientBoxOf } from '@/core/drawingml/gradient-axis';
import { gradientSvgDef } from '@/core/drawingml/shape-render';
import { svgPathData } from '@/core/vector';

/**
 * The shadow of a shape as SVG, in the frame the shape's transform maps to: its
 * silhouette in one colour, softened as Word softens it. The pieces are grouped,
 * so that where they lie over each other they are no darker than one alone.
 *
 * @param shape The shape; only its shadow is drawn.
 * @param id    A name for what it defines, used nowhere else in the document.
 * @param fmt   How the writer writes a number.
 * @returns The markup, or an empty string where the shape casts no shadow.
 */
export function shadowSvg(shape: VectorShape, id: string, fmt: (n: number) => string): string {
  const { paths, shadow } = shape;
  if (!shadow) return '';
  const { colorHex, dxPt, dyPt, line, linePaths, heads, fillAlpha = 1, fillFade } = shadow;
  const [a, b, c, d, e, f] = shape.transform;
  const at: VectorShape['transform'] = [a, b, c, d, e + dxPt, f + dyPt];
  const sigma = shadowSigma(shadow.blurPt);
  const box =
    sigma > 0 ? inkBox({ paths: [...paths, ...(linePaths ?? []), ...(heads ?? [])] }, at) : null;
  let defs = '';
  let blur = '';
  if (box) {
    const pen = (line?.widthPt ?? 0) * Math.max(Math.hypot(a, b), Math.hypot(c, d));
    const out = SHADOW_REACH * sigma + pen;
    defs =
      `<filter id="${id}" filterUnits="userSpaceOnUse" x="${fmt(box.minX - out)}" ` +
      `y="${fmt(box.minY - out)}" width="${fmt(box.maxX - box.minX + 2 * out)}" ` +
      `height="${fmt(box.maxY - box.minY + 2 * out)}">` +
      `<feGaussianBlur stdDeviation="${fmt(sigma)}"/></filter>`;
    blur = ` filter="url(#${id})"`;
  }
  let fill = `#${colorHex}`;
  if (fillFade) {
    const stops = fillFade.stops.map((stop) => ({ ...stop, colorHex }));
    defs += gradientSvgDef(`${id}f`, { ...fillFade, stops }, gradientBoxOf(shape), at);
    fill = `url(#${id}f)`;
  }
  const seen = (what: string, alpha: number): string =>
    alpha < 1 ? ` ${what}-opacity="${fmt(alpha)}"` : '';
  const lineAlpha = line?.alpha ?? 1;
  const pen = line
    ? ` stroke="#${colorHex}"${strokeShapeSvg(line, fmt)}${seen('stroke', lineAlpha)}`
    : '';
  const drawn = (of: ReadonlyArray<VectorPath> | undefined, look: string): string =>
    (of ?? [])
      .map(
        (path) =>
          `<path d="${svgPathData(path.segments, fmt)}"${look}` +
          `${path.fillRule === 'evenodd' ? ' fill-rule="evenodd"' : ''} ` +
          `transform="matrix(${at.map(fmt).join(' ')})"/>`,
      )
      .join('');
  const filled = fillAlpha > 0 ? ` fill="${fill}"${seen('fill', fillAlpha)}` : ' fill="none"';
  return (
    `${defs}<g opacity="${fmt(shadow.alpha)}"${blur}>` +
    drawn(paths, filled + (linePaths ? '' : pen)) +
    drawn(linePaths, ` fill="none"${pen}`) +
    drawn(heads, ` fill="#${colorHex}"${seen('fill', lineAlpha)}`) +
    '</g>'
  );
}

/**
 * How a line is drawn, but for its colour and how opaque it is, as SVG attributes.
 *
 * @param line The line.
 * @param fmt  How the writer writes a number.
 */
export function strokeShapeSvg(line: StrokeStyle, fmt: (n: number) => string): string {
  const { widthPt, cap, join, dash } = line;
  return (
    ` stroke-width="${fmt(widthPt)}"` +
    (cap !== undefined ? ` stroke-linecap="${cap}"` : '') +
    (join !== undefined ? ` stroke-linejoin="${join}"` : '') +
    (dash && dash.length > 0 ? ` stroke-dasharray="${dash.map(fmt).join(' ')}"` : '')
  );
}
