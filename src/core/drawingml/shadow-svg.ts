// A shape's shadow as SVG, shared by the SVG and the HTML writer.

import type { PathBox, ShadowPicture, StrokeStyle, VectorPath, VectorShape } from '@/core/vector';

import { SHADOW_REACH, inkBox, shadowSigma } from '@/core/drawingml/shape-shadow';
import { gradientBoxOf } from '@/core/drawingml/gradient-axis';
import { gradientSvgDef } from '@/core/drawingml/shape-render';
import { svgPathData } from '@/core/vector';

/**
 * The shadow of a shape as SVG, in the frame the shape's transform maps to: its
 * silhouette in one colour, softened as Word softens it. The pieces are grouped,
 * so that where they lie over each other they are no darker than one alone.
 *
 * @param shape  The shape; only its shadow is drawn.
 * @param id     A name for what it defines, used nowhere else in the document.
 * @param fmt    How the writer writes a number.
 * @param hrefOf Where a picture that casts the shadow is to be had, by its name.
 * @returns The markup, or an empty string where the shape casts no shadow.
 */
export function shadowSvg(
  shape: VectorShape,
  id: string,
  fmt: (n: number) => string,
  hrefOf?: (resourceName: string) => string | undefined,
): string {
  const { paths, shadow } = shape;
  if (!shadow) return '';
  const { colorHex, dxPt, dyPt, line, linePaths, heads, fillAlpha = 1, fillFade } = shadow;
  const { fillPicture: picture } = shadow;
  const [a, b, c, d, e, f] = shape.transform;
  const at: VectorShape['transform'] = [a, b, c, d, e + dxPt, f + dyPt];
  const sigma = shadowSigma(shadow.blurPt);
  const box =
    sigma > 0 || picture
      ? inkBox({ paths: [...paths, ...(linePaths ?? []), ...(heads ?? [])] }, at)
      : null;
  let defs = '';
  let blur = '';
  if (box) {
    const pen = (line?.widthPt ?? 0) * Math.max(Math.hypot(a, b), Math.hypot(c, d));
    const out = SHADOW_REACH * sigma + pen;
    defs =
      `<filter id="${id}" filterUnits="userSpaceOnUse" x="${fmt(box.minX - out)}" ` +
      `y="${fmt(box.minY - out)}" width="${fmt(box.maxX - box.minX + 2 * out)}" ` +
      `height="${fmt(box.maxY - box.minY + 2 * out)}">` +
      (picture ? inOneColour(colorHex) : '') +
      (sigma > 0 ? `<feGaussianBlur stdDeviation="${fmt(sigma)}"/>` : '') +
      '</filter>';
    blur = ` filter="url(#${id})"`;
  }
  let fill = `#${colorHex}`;
  if (fillFade) {
    const stops = fillFade.stops.map((stop) => ({ ...stop, colorHex }));
    defs += gradientSvgDef(`${id}f`, { ...fillFade, stops }, gradientBoxOf(shape), at);
    fill = `url(#${id}f)`;
  }
  if (picture) {
    defs += pictureSvgDef(`${id}f`, picture, gradientBoxOf(shape), hrefOf);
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

/** The step of a filter that leaves of its colours only how opaque each is, in one colour. */
function inOneColour(hex: string): string {
  const channel = (at: number): string =>
    `0 0 0 0 ${String(Math.round((parseInt(hex.slice(at, at + 2), 16) / 255) * 1e4) / 1e4)}`;
  const rows = [channel(0), channel(2), channel(4), '0 0 0 1 0'].join(' ');
  return `<feColorMatrix color-interpolation-filters="sRGB" type="matrix" values="${rows}"/>`;
}

/**
 * A picture as a paint: once where it lies, or side by side with itself.
 *
 * @param id      The paint's name.
 * @param picture The picture and where it lies in the frame of the shape's paths.
 * @param box     The box of those paths, all of which one that lies once is to fill.
 * @param hrefOf  Where the picture is to be had.
 * @param filter  The name of the filter its colours go through, if they do.
 */
export function pictureSvgDef(
  id: string,
  { resourceName, map, repeats, flip, crop, alpha = 1 }: ShadowPicture,
  box: PathBox | undefined,
  hrefOf: ((resourceName: string) => string | undefined) | undefined,
  filter?: string,
): string {
  const href = hrefOf?.(resourceName);
  if (!href || !box) return '';
  const n = (x: number): string => String(Math.round(x * 1e4) / 1e4);
  const area = (x: number, y: number, w: number, h: number): string =>
    `x="${n(x)}" y="${n(y)}" width="${n(w)}" height="${n(h)}"`;
  // The picture upright at its own size, its top left corner at the origin.
  const [w, h] = [Math.abs(map[0]), Math.abs(map[3])];
  const [sx, sy] = [Math.sign(map[0]), Math.sign(map[3])];
  const xs = [box.minX, box.maxX].map((x) => (x - map[4]) * sx);
  const ys = [box.minY, box.maxY].map((y) => (y - map[5]) * sy);
  const [across, down] = [flip?.includes('x'), flip?.includes('y')];
  // The paint's cell: one picture, or one of each way it is mirrored; where it lies
  // once, the whole box. What a cell holds is counted from its corner, which is
  // therefore moved by the transform alone.
  const [x0, y0] = repeats ? [0, 0] : [Math.min(...xs), Math.min(...ys)];
  const cell = repeats
    ? area(0, 0, across ? 2 * w : w, down ? 2 * h : h)
    : area(0, 0, Math.max(...xs) - x0, Math.max(...ys) - y0);
  const corner = [map[4] + sx * x0, map[5] + sy * y0] as const;
  const { left, top, right, bottom } = crop ?? { left: 0, top: 0, right: 0, bottom: 0 };
  const [fullW, fullH] = [w / (1 - left - right), h / (1 - top - bottom)];
  const look =
    (filter ? ` filter="url(#${filter})"` : '') + (alpha < 1 ? ` opacity="${n(alpha)}"` : '');
  // A cell of tiles that are mirrored by turns holds one of each.
  const mirrored = (dx: number, dy: number): string => {
    const place = [dx, 0, 0, dy, dx < 0 ? 2 * w : 0, dy < 0 ? 2 * h : 0];
    return `<use href="#${id}t" transform="matrix(${place.map(n).join(' ')})"/>`;
  };
  return (
    `<pattern id="${id}" patternUnits="userSpaceOnUse" ${cell} ` +
    `patternTransform="matrix(${[sx, 0, 0, sy, ...corner].map(n).join(' ')})">` +
    `<svg${flip ? ` id="${id}t"` : ''} ${area(-x0, -y0, w, h)}>` +
    `<image ${area(-left * fullW, -top * fullH, fullW, fullH)} ` +
    `href="${href}" preserveAspectRatio="none"${look}/></svg>` +
    (across ? mirrored(-1, 1) : '') +
    (down ? mirrored(1, -1) : '') +
    (across && down ? mirrored(-1, -1) : '') +
    '</pattern>'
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
