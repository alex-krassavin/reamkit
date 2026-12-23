// What the parts of a chart are filled with in the SVG a page holds it in: a
// colour, or a gradient or a picture defined beside the part that refers to it.

import type { ChartRect } from '@/core/drawingml/chart-geometry';
import type { ShapeFill } from '@/core/document-model';
import type { ResourceId } from '@/core/ir';
import type { PathBox } from '@/core/vector';
import { hasFadingStops } from '@/core/drawingml/gradient-axis';
import { drawnGradient } from '@/core/drawingml/office-shade';
import { gradientSvgDef } from '@/core/drawingml/shape-render';
import { prepareImage } from '@/core/images';

/** The page a chart is written into, as far as its fills go. */
export interface FillPage {
  /** An id no other element of the page has. */
  readonly nextId: () => string;
  /** The picture's bytes, and them again as the address of an `image`. */
  readonly picture: (
    resource: ResourceId,
  ) => { readonly bytes: Uint8Array; readonly uri: string } | undefined;
}

/** What one area of a chart is painted with: see {@link ChartRect}. */
type Paint = Pick<ChartRect, 'fillHex' | 'fill'>;

const n = (x: number): string => String(Math.round(x * 1e4) / 1e4);

/**
 * The `fill` of one area of a chart.
 *
 * @param paint What it is painted with.
 * @param box   The box it takes, y up.
 * @param out   Takes the definition the fill refers to, which goes before it.
 * @param page  The page.
 * @returns The attributes, a space before them.
 */
export function areaFillAttrs(
  { fillHex, fill }: Paint,
  box: PathBox | undefined,
  out: Array<string>,
  page: FillPage,
): string {
  const opacity =
    fill?.alpha !== undefined && fill.alpha < 1 ? ` fill-opacity="${n(fill.alpha)}"` : '';
  if (fill?.kind === 'gradient' && fill.gradient && box) {
    const gradient = drawnGradient(fill.gradient);
    const id = page.nextId();
    out.push(`<defs>${gradientSvgDef(id, gradient, box, [1, 0, 0, -1, 0, 0])}</defs>`);
    return ` fill="url(#${id})"${hasFadingStops(gradient) ? '' : opacity}`;
  }
  const pattern = fill && box && picturePattern(fill, box, page);
  if (pattern) {
    out.push(`<defs>${pattern.def}</defs>`);
    return ` fill="url(#${pattern.id})"${opacity}`;
  }
  if (fill?.kind === 'solid' && fill.colorHex) return ` fill="#${fill.colorHex}"${opacity}`;
  return ` fill="${fillHex ? `#${fillHex}` : 'none'}"`;
}

/** A picture over the box it fills, or repeated from its top left corner, turned upright again. */
function picturePattern(
  fill: ShapeFill,
  box: PathBox,
  page: FillPage,
): { readonly id: string; readonly def: string } | undefined {
  const picture = fill.imageResource === undefined ? undefined : page.picture(fill.imageResource);
  if (!picture) return undefined;
  const [width, height] = [box.maxX - box.minX, box.maxY - box.minY];
  const tile = fill.tiled ? tileOf(fill, picture.bytes) : undefined;
  const { left, top, right, bottom } = fill.imageFillRect ?? NO_INSETS;
  const cut = fill.imageCrop ?? NO_INSETS;
  const w = tile?.width ?? width * (1 - left - right);
  const h = tile?.height ?? height * (1 - top - bottom);
  // The whole picture, of which its frame shows what the cut leaves.
  const [wide, high] = [w / (1 - cut.left - cut.right), h / (1 - cut.top - cut.bottom)];
  const image =
    `<svg x="${n(tile ? 0 : left * width)}" y="${n(tile ? 0 : top * height)}" ` +
    `width="${n(w)}" height="${n(h)}">` +
    `<image x="${n(-cut.left * wide)}" y="${n(-cut.top * high)}" width="${n(wide)}" ` +
    `height="${n(high)}" preserveAspectRatio="none" href="${picture.uri}"/></svg>`;
  const id = page.nextId();
  const size = `width="${n(tile ? w : width)}" height="${n(tile ? h : height)}"`;
  const place = `patternTransform="matrix(1 0 0 -1 ${n(box.minX)} ${n(box.maxY)})"`;
  return {
    id,
    def: `<pattern id="${id}" patternUnits="userSpaceOnUse" ${size} ${place}>${image}</pattern>`,
  };
}

const NO_INSETS = { left: 0, top: 0, right: 0, bottom: 0 };

/** The size one copy of a repeated picture has, in points: its pixels at its own resolution. */
export function tileOf(
  { tileSizePt, tileScale }: ShapeFill,
  bytes: Uint8Array,
): { readonly width: number; readonly height: number } | undefined {
  if (tileSizePt) return { width: tileSizePt.widthPt, height: tileSizePt.heightPt };
  try {
    const { widthPx, heightPx, dpiX = 96, dpiY = 96 } = prepareImage(bytes);
    const { sx, sy } = tileScale ?? { sx: 1, sy: 1 };
    return { width: ((widthPx * 72) / dpiX) * sx, height: ((heightPx * 72) / dpiY) * sy };
  } catch {
    // A picture that cannot be measured is stretched.
    return undefined;
  }
}
