// A fill's colour and its gradient, and a shadow, as DrawingML writes them, in a shape or in a chart.

import type { ShapeGradient } from '@/core/vector';
import type { ShapeShadow } from '@/core/document-model';
import { statedStops } from '@/core/drawingml/office-shade';

/**
 * §20.1.2.3.19 `a:srgbClr`, with the §20.1.2.3.1 `a:alpha` of a fill that is
 * seen through. The model carried the opacity and the writer dropped it:
 * bug1755507.pdf lays a card on a shadow painted at a fifth of full strength,
 * and the shadow came back as a solid black slab around the card.
 */
export function srgbXml(colorHex: string, alpha: number | undefined): string {
  if (alpha === undefined || !(alpha < 1)) return `<a:srgbClr val="${colorHex}"/>`;
  const val = Math.round(Math.max(0, alpha) * 100000);
  return `<a:srgbClr val="${colorHex}"><a:alpha val="${String(val)}"/></a:srgbClr>`;
}

/**
 * A gradient fill → a:gradFill (EP16): stops as a:gs (@pos in 1000ths of a
 * percent), direction as a:lin (@ang in 60000ths of a degree) or a:path (radial).
 */
export function gradFillXml(g: ShapeGradient, alpha?: number): string {
  const stops = statedStops(g)
    .map((s) => {
      const pos = Math.round(Math.max(0, Math.min(1, s.offset)) * 100000);
      return `<a:gs pos="${pos}">${srgbXml(s.colorHex, s.alpha ?? alpha)}</a:gs>`;
    })
    .join('');
  // §20.1.8.46 — a sweep's shape, and `a:fillToRect`, the point it starts from.
  const pct = (v: number): string => String(Math.round(v * 100000));
  const { center: c, tile } = g;
  const from = c
    ? `<a:fillToRect l="${pct(c.x)}" t="${pct(c.y)}" r="${pct(1 - c.x)}" b="${pct(1 - c.y)}"/>`
    : '';
  const dir =
    g.kind === 'radial'
      ? `<a:path path="${g.sweep === 'rect' ? 'rect' : 'circle'}">${from}</a:path>`
      : `<a:lin ang="${Math.round(((((g.angle ?? 0) % 360) + 360) % 360) * 60000)}" scaled="${g.scaled ? '1' : '0'}"/>`;
  // §20.1.8.59 — the box it runs out to.
  const out = tile
    ? `<a:tileRect l="${pct(tile.left)}" t="${pct(tile.top)}" r="${pct(tile.right)}" b="${pct(tile.bottom)}"/>`
    : '';
  return `<a:gradFill${g.heldToPage ? ' rotWithShape="0"' : ''}><a:gsLst>${stops}</a:gsLst>${dir}${out}</a:gradFill>`;
}

const EMU_PER_PT = 12700;

/**
 * §20.1.8.45 `a:outerShdw` — a drop shadow: how far off and which way (from due
 * east, clockwise), how soft, its colour, and how it is scaled and skewed. It is
 * measured on the page unless it turns with the drawing.
 */
export function shadowXml(s: ShapeShadow | undefined): string {
  if (!s) return '';
  const { blurRad, dist, dir, ...scaled } = shadowMeasures(s);
  return (
    `<a:effectLst><a:outerShdw${attrsXml('', { blurRad, dist, dir, ...(s.warp ? scaled : {}) })}` +
    ` rotWithShape="${s.turnsWithShape ? '1' : '0'}">` +
    `${srgbXml(s.colorHex, s.alpha)}</a:outerShdw></a:effectLst>`
  );
}

/**
 * [MS-DOCX] §2.6.1 `w14:shadow` — the same of the letters of a Word document, every
 * measure stated, as Word writes it. `w14:alpha` says how much shows through.
 */
export function letterShadowXml(s: ShapeShadow): string {
  const through = Math.round((1 - s.alpha) * 100000);
  return (
    `<w14:shadow${attrsXml('w14:', shadowMeasures(s))}><w14:srgbClr w14:val="${s.colorHex}">` +
    `${through > 0 ? `<w14:alpha w14:val="${String(through)}"/>` : ''}</w14:srgbClr></w14:shadow>`
  );
}

const attrsXml = (prefix: string, attrs: Record<string, string | number>): string =>
  Object.entries(attrs)
    .map(([name, value]) => ` ${prefix}${name}="${String(value)}"`)
    .join('');

/** The measures of a shadow in the units of a file, one not scaled about its top left. */
function shadowMeasures({ dxPt, dyPt, blurPt, warp }: ShapeShadow) {
  const deg = ((Math.atan2(dyPt, dxPt) * 180) / Math.PI + 360) % 360;
  const share = (v: number): number => Math.round(v * 100000);
  const angle = (v: number): number => Math.round(v * 60000);
  return {
    blurRad: Math.round(blurPt * EMU_PER_PT),
    dist: Math.round(Math.hypot(dxPt, dyPt) * EMU_PER_PT),
    dir: angle(deg) % 21600000,
    sx: share(warp?.scaleX ?? 1),
    sy: share(warp?.scaleY ?? 1),
    kx: angle(warp?.skewXDeg ?? 0),
    ky: angle(warp?.skewYDeg ?? 0),
    algn: warp?.align ?? 'tl',
  };
}
