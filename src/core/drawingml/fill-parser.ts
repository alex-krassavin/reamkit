// §20.1.8 — what a DrawingML shape, or a part of a chart, is filled with: a
// colour, a gradient, a pattern or a picture, read off its `spPr` or off the
// slot of a theme.

import type { ColorResolver } from '@/core/drawingml/colors';
import type { GradientStop, ShapeGradient } from '@/core/vector';
import type { ImageCrop, PictureTones, ShapeFill } from '@/core/document-model';
import type { PictureLook } from '@/core/drawingml/picture-colors';
import type { PoNode } from '@/core/po-helpers';
import type { ResourceId } from '@/core/ir';
import { blendHex, patternCoverage } from '@/core/drawingml/flat-fill';
import { emuToPt } from '@/core/ir';
import { cropInFrame, statedCrop } from '@/core/drawingml/picture-frame';
import { mixesOnCurve } from '@/core/drawingml/office-shade';
import {
  poAttr,
  poChildren,
  poFindDescendant,
  poIntAttr,
  poIs,
  poPercentAttr,
  poTag,
} from '@/core/po-helpers';
import { ownColorOfNode, readColorMods, resolveColorNode } from '@/core/drawingml/colors';

/**
 * Parse a shape's fill from its `a:spPr`: the first of `a:noFill`, `a:solidFill`
 * or `a:gradFill` wins. An unresolvable colour degrades to `{ kind: 'none' }`.
 *
 * @param spPr         The `wps:spPr` node.
 * @param resolveColor Resolver for theme/scheme colours.
 */
export function parseFill(
  spPr: PoNode,
  resolveColor: ColorResolver,
  resolveImage?: (relId: string) => ResourceId | undefined,
): ShapeFill {
  for (const child of poChildren(spPr)) {
    const own = fillFromNode(child, resolveColor, resolveImage);
    if (own) return own;
  }
  return { kind: 'none' };
}

/**
 * One fill ELEMENT — `a:noFill` / `a:solidFill` / `a:gradFill` / `a:blipFill` —
 * as a {@link ShapeFill}. The same reader serves a shape's own `a:spPr` and the
 * theme slot a `<a:fillRef>` names, which is a fill in its own right.
 *
 * @param child        The candidate node (anything else returns undefined).
 * @param resolveColor The colour resolver (with `phClr` bound, for a theme slot).
 * @param resolveImage Resolver for a picture fill's relationship.
 * @returns The fill, or undefined when the node is not one.
 */
export function fillFromNode(
  child: PoNode,
  resolveColor: ColorResolver,
  resolveImage?: (relId: string) => ResourceId | undefined,
): ShapeFill | undefined {
  {
    if (poIs(child, 'a:noFill')) return { kind: 'none' };
    // §20.1.8.14 — the shape is filled with a PICTURE. Unread, the shape fell
    // through to its gallery style's colour: crop-roundtrip.docx's photo came
    // out as a plain accent-orange rectangle.
    if (poIs(child, 'a:blipFill')) {
      const blip = poFindDescendant(child, 'a:blip');
      const relId = blip ? poAttr(blip, 'embed') : undefined;
      const resource = relId !== undefined ? resolveImage?.(relId) : undefined;
      if (resource === undefined) return { kind: 'none' };
      const own = cropInFrame(parseSrcRect(poFindDescendant(child, 'a:srcRect')));
      const crop = own.crop ?? fillRectCrop(child);
      const rect = fillRectBox(child) ?? own.part;
      const look = fillLook(blip, resolveColor);
      // §20.1.8.58 `a:tile` — the picture REPEATS at its own size instead of
      // being stretched over the box (§20.1.8.56 `a:stretch`).
      // NoFillAttrInImagedata.docx papers two text boxes with a texture that
      // way, and stretched it came out a brown blur.
      const tile = poChildren(child).find((c) => poIs(c, 'a:tile'));
      // §20.1.8.14 — the fill MODE is optional, and a `blipFill` that names
      // neither of them tiles rather than stretches. tdf128596 is a rounded
      // rectangle papered with a 32×32 tick and nothing else in its fill; read
      // as a stretch it came out as one tick blown up over the whole shape,
      // where both references paper it.
      const stretched = poChildren(child).some((c) => poIs(c, 'a:stretch'));
      const tiled = tile !== undefined || !stretched;
      // §20.1.8.58 `@sx` / `@sy` — the scale applied BEFORE the repeat, in
      // thousandths of a percent. Read as a plain repeat, a texture the file
      // halves tiles once where it should tile four times.
      const tileScale = tile ? tileScaleOf(tile) : undefined;
      return {
        kind: 'picture',
        imageResource: resource,
        ...(tiled ? { tiled: true } : {}),
        ...(tileScale ? { tileScale } : {}),
        ...(tile ? tileOriginOf(tile) : {}),
        ...(crop ? { imageCrop: crop } : {}),
        ...(rect ? { imageFillRect: rect } : {}),
        ...(/^(?:0|false)$/u.test(poAttr(child, 'rotWithShape') ?? '')
          ? { imageHeldToPage: true as const }
          : {}),
        ...look,
      };
    }
    if (poIs(child, 'a:solidFill')) {
      const hex = ownColorFromContainer(child, resolveColor);
      // §20.1.2.3.1 — the transparency is the fill's, not the colour's: read
      // off here it is drawn as transparency, and what is behind the shape
      // shows through. Left to the colour resolver it composites over white,
      // which is right only on white paper.
      const alpha = containerAlpha(child);
      return hex
        ? {
            kind: 'solid',
            colorHex: hex,
            ...(alpha !== undefined ? { alpha } : {}),
          }
        : { kind: 'none' };
    }
    // §20.1.8.47 `a:pattFill` — a hatch of the foreground colour over the
    // background one. Drawn as the two blended by how much ink the pattern
    // lays down: the tile itself is beyond a vector fill, and an unfilled
    // shape is further from either reference than a tint of the right colour.
    // dml-shape-fillpattern.docx rules twelve rectangles this way and we drew
    // twelve empty boxes; dkvert.docx's cover bar came out blank.
    if (poIs(child, 'a:pattFill')) {
      const fg = poChildren(child).find((c) => poIs(c, 'a:fgClr'));
      const bg = poChildren(child).find((c) => poIs(c, 'a:bgClr'));
      const fgHex = fg ? colorFromContainer(fg, resolveColor) : undefined;
      const bgHex = bg ? colorFromContainer(bg, resolveColor) : 'FFFFFF';
      if (!fgHex) return { kind: 'none' };
      return {
        kind: 'solid',
        colorHex: blendHex(fgHex, bgHex ?? 'FFFFFF', patternCoverage(poAttr(child, 'prst'))),
        ofPattern: true,
      };
    }
    if (poIs(child, 'a:gradFill')) {
      const gradient = parseGradient(child, resolveColor);
      if (!gradient) return { kind: 'none' };
      const alpha = gradientAlpha(gradient.stops);
      return { kind: 'gradient', gradient, ...(alpha !== undefined ? { alpha } : {}) };
    }
  }
  return undefined;
}

/**
 * §20.1.8.30 `a:stretch/a:fillRect` — where the picture's edges land relative
 * to the shape's box, in 1000ths of a percent of that box. A NEGATIVE inset
 * pushes the edge outside the box, which is how a fill zooms in: what remains
 * inside is the part the box shows, so the insets convert straight to the crop
 * fractions of the SOURCE. crop-roundtrip.docx frames the middle of its photo
 * that way and we drew the whole of it.
 *
 * @param blipFill The `a:blipFill` node.
 * @returns The crop, or `undefined` when the fill states no `a:fillRect`.
 */
export function fillRectCrop(blipFill: PoNode): ImageCrop | undefined {
  const stretch = poChildren(blipFill).find((c) => poIs(c, 'a:stretch'));
  const rect = stretch ? poChildren(stretch).find((c) => poIs(c, 'a:fillRect')) : undefined;
  if (!rect) return undefined;
  const side = (name: string): number => (poPercentAttr(rect, name, 1000) ?? 0) / 100000;
  const l = side('l');
  const t = side('t');
  const r = side('r');
  const b = side('b');
  if (l === 0 && t === 0 && r === 0 && b === 0) return undefined;
  const spanX = 1 - l - r;
  const spanY = 1 - t - b;
  if (spanX <= 0 || spanY <= 0) return undefined;
  const clamp = (v: number): number => Math.min(0.99, Math.max(0, v));
  return {
    left: clamp(-l / spanX),
    top: clamp(-t / spanY),
    right: clamp(-r / spanX),
    bottom: clamp(-b / spanY),
  };
}

/**
 * §20.1.8.55 `a:srcRect` — the picture's own edges, cut away before it is
 * fitted to its frame. Each is a percentage in thousandths (ST_Percentage), so
 * `l="14711"` drops the left 14.711%, and `b="-17647"` leaves that share of the
 * picture's height free below it: the thumbnail PowerPoint saved with
 * 54542_cropped_bitmap.pptx has its logos end above the foot of theirs.
 *
 * @param node The `a:srcRect` element, or `undefined` when the fill declares none.
 * @returns The crop, or `undefined` when nothing is cut away.
 */
export function parseSrcRect(node: PoNode | undefined): ImageCrop | undefined {
  return node && srcRectCrop((name) => poPercentAttr(node, name, 1000));
}

/**
 * {@link parseSrcRect} for a tree of another kind.
 *
 * @param stated What the element states on an edge (`l`, `t`, `r`, `b`), in thousandths of a percent.
 * @returns The crop, or `undefined` when nothing is cut away.
 */
export function srcRectCrop(stated: (edge: string) => number | undefined): ImageCrop | undefined {
  const edge = (name: string): number => (stated(name) ?? 0) / 100000;
  return statedCrop({ left: edge('l'), top: edge('t'), right: edge('r'), bottom: edge('b') });
}

/**
 * §20.1.8.42 `a:lum` — a picture made brighter or darker, as the wash the page
 * draws it with.
 *
 * The brightness and the contrast are the two numbers an old picture record
 * states: Word writes its washout as `bright` 70 % and `contrast` -70 % here,
 * and there as a gain of 0.3 and a black level of 0.35.
 */
function lumWash(blip: PoNode | undefined): { gain: number; black: number } | undefined {
  const lum = poChildren(blip).find((c) => poIs(c, 'a:lum'));
  if (!lum) return undefined;
  const pct = (name: string): number =>
    Math.max(-1, Math.min(1, (poPercentAttr(lum, name, 1000) ?? 0) / 100000));
  const contrast = Math.min(0.99, pct('contrast'));
  const black = pct('bright') / 2;
  return contrast === 0 && black === 0
    ? undefined
    : { gain: contrast > 0 ? 1 / (1 - contrast) : 1 + contrast, black };
}

/**
 * §20.1.8.13 `a:blip` — what is done to the picture's pixels before it is drawn: one colour
 * changed, brightness and contrast, two tones, and how opaque it is.
 *
 * @param blip         The `a:blip` node.
 * @param resolveColor The colour resolver.
 * @returns What the blip states of them.
 */
export function blipLook(blip: PoNode | undefined, resolveColor: ColorResolver): PictureLook {
  if (!blip) return {};
  const colorChange = colorChangeOf(blip, resolveColor);
  const duotone = duotoneOf(blip, resolveColor);
  const wash = lumWash(blip);
  // §20.1.8.6 `a:alphaModFix` — a layout that lays a photograph behind its title sets it
  // low (ArtisticEffectSample's cover shows one at 52 %).
  const fixed = poChildren(blip).find((c) => poIs(c, 'a:alphaModFix'));
  const amt = fixed ? poPercentAttr(fixed, 'amt', 1000) : undefined;
  const alpha = amt === undefined ? 1 : Math.min(1, Math.max(0, amt / 100000));
  return {
    ...(colorChange ? { colorChange } : {}),
    ...(duotone ? { duotone } : {}),
    ...(wash ? { wash } : {}),
    ...(alpha < 1 ? { alpha } : {}),
  };
}

/** The same of a picture that fills a shape, which has no place for a changed colour. */
export function fillLook(
  blip: PoNode | undefined,
  resolveColor: ColorResolver,
): Omit<PictureLook, 'colorChange'> {
  const { colorChange: _none, ...look } = blipLook(blip, resolveColor);
  return look;
}

/**
 * §20.1.8.16 `a:clrChange` — the colour a picture declares away, and what it
 * becomes. `useA` (default true) says the destination's alpha counts, so a
 * destination at zero alpha knocks the colour OUT rather than replacing it.
 *
 * @param blip         The `a:blip` node.
 * @param resolveColor The colour resolver.
 * @returns The change, or `undefined` when the blip declares none.
 */
function colorChangeOf(
  blip: PoNode,
  resolveColor: ColorResolver,
): { readonly fromHex: string; readonly toHex: string; readonly transparent: boolean } | undefined {
  const change = poChildren(blip).find((c) => poIs(c, 'a:clrChange'));
  if (!change) return undefined;
  const side = (tag: string): PoNode | undefined => poChildren(change).find((c) => poIs(c, tag));
  const from = side('a:clrFrom');
  const to = side('a:clrTo');
  const inner = (holder: PoNode | undefined): PoNode | undefined =>
    holder ? poChildren(holder).find((c) => poTag(c) !== undefined) : undefined;
  const fromNode = inner(from);
  const toNode = inner(to);
  const fromHex = fromNode ? resolveColorNode(fromNode, resolveColor) : undefined;
  if (fromHex === undefined) return undefined;
  const toHex = (toNode ? resolveColorNode(toNode, resolveColor) : undefined) ?? fromHex;
  const useA = poAttr(change, 'useA') !== '0';
  const alpha = toNode ? nodeAlpha(toNode) : undefined;
  return { fromHex, toHex, transparent: useA && alpha !== undefined && alpha <= 0.001 };
}

/** §20.1.2.3.1 — a colour node's own `a:alpha`, as a fraction. */
function nodeAlpha(color: PoNode): number | undefined {
  const alpha = poChildren(color).find((c) => poIs(c, 'a:alpha'));
  const val = alpha ? poIntAttr(alpha, 'val') : undefined;
  return val === undefined ? undefined : val / 100000;
}

/**
 * §20.1.8.23 `a:duotone` — the two colours a picture is recoloured between,
 * dark end first. Both are ordinary colour containers, so a theme's `phClr`
 * resolves through whatever resolver the caller bound.
 *
 * @param blip         The `a:blip` node.
 * @param resolveColor The colour resolver.
 * @returns The pair, or `undefined` when the blip states no duotone.
 */
function duotoneOf(blip: PoNode, resolveColor: ColorResolver): PictureTones | undefined {
  // §20.1.8.11 — black and white alone, the lighter half being what is as light as
  // `thresh` says (tdf89928's two greys, 74 % and 76 % light, at 75 %).
  const level = poChildren(blip).find((c) => poIs(c, 'a:biLevel'));
  if (level) {
    const threshold = (poPercentAttr(level, 'thresh', 1000) ?? 50000) / 100000;
    return { shadowHex: '000000', highlightHex: 'FFFFFF', threshold };
  }
  // §20.1.8.34 `a:grayscl` — the picture drawn in shades of grey. That is what
  // a duotone from black to white already is, so it is read as one rather than
  // grown a channel of its own: tdf112209's photographed chevron is a colour
  // photograph in the file and grey in every reader.
  if (poChildren(blip).some((c) => poIs(c, 'a:grayscl'))) {
    return { shadowHex: '000000', highlightHex: 'FFFFFF' };
  }
  const duotone = poChildren(blip).find((c) => poIs(c, 'a:duotone'));
  if (!duotone) return undefined;
  const colors = poChildren(duotone)
    .map((c) => resolveColorNode(c, resolveColor))
    .filter((hex): hex is string => hex !== undefined);
  const [shadowHex, highlightHex] = colors;
  return shadowHex !== undefined && highlightHex !== undefined
    ? { shadowHex, highlightHex }
    : undefined;
}

// §20.1.8.58 `a:tile @sx @sy` — the scale a tile is drawn at, in thousandths of
// a percent, before it is repeated. Absent or 100 % means the picture's own size.
function tileScaleOf(tile: PoNode): ShapeFill['tileScale'] {
  const pct = (name: string): number => {
    const v = poPercentAttr(tile, name, 1000);
    return v === undefined || v <= 0 ? 1 : v / 100000;
  };
  const sx = pct('sx');
  const sy = pct('sy');
  return sx === 1 && sy === 1 ? undefined : { sx, sy };
}

/** §20.1.10.53 ST_RectAlignment — where a first tile stands, as fractions of the box; the corner is left out. */
const TILE_ANCHORS: Readonly<Record<string, NonNullable<ShapeFill['tileAnchor']>>> = {
  t: { x: 0.5, y: 0 },
  tr: { x: 1, y: 0 },
  l: { x: 0, y: 0.5 },
  r: { x: 1, y: 0.5 },
  bl: { x: 0, y: 1 },
  b: { x: 0.5, y: 1 },
  br: { x: 1, y: 1 },
};

/** §20.1.8.58 `@algn`, `@tx`, `@ty`, `@flip` — where the grid of tiles is anchored, and which are mirrored. */
function tileOriginOf(
  tile: PoNode,
): Pick<ShapeFill, 'tileFromCentre' | 'tileAnchor' | 'tileOffsetPt' | 'tileFlip'> {
  const algn = poAttr(tile, 'algn') ?? 'tl';
  const anchor = TILE_ANCHORS[algn];
  const x = emuToPt(poIntAttr(tile, 'tx') ?? 0);
  const y = emuToPt(poIntAttr(tile, 'ty') ?? 0);
  const flip = poAttr(tile, 'flip');
  return {
    ...(algn === 'ctr' ? { tileFromCentre: true } : {}),
    ...(anchor ? { tileAnchor: anchor } : {}),
    ...(x !== 0 || y !== 0 ? { tileOffsetPt: { x, y } } : {}),
    ...(flip === 'x' || flip === 'y' || flip === 'xy' ? { tileFlip: flip } : {}),
  };
}

/**
 * §20.1.8.30 `a:stretch/a:fillRect` with POSITIVE insets — the part of the box
 * the picture is stretched INTO. The negative case is the zoom {@link
 * fillRectCrop} reads; this is the other one, and unread it drew a background
 * picture inset into the corner of a slide across the whole of it
 * (tdf153466.pptx: a triangle five times its size).
 *
 * @param blipFill The `a:blipFill` node.
 * @returns The rect as fractions of the box, or `undefined` when every inset
 *          is zero or negative.
 */
export function fillRectBox(blipFill: PoNode): ShapeFill['imageFillRect'] {
  const stretch = poChildren(blipFill).find((c) => poIs(c, 'a:stretch'));
  const rect = stretch ? poChildren(stretch).find((c) => poIs(c, 'a:fillRect')) : undefined;
  if (!rect) return undefined;
  const side = (name: string): number =>
    Math.max(0, (poPercentAttr(rect, name, 1000) ?? 0) / 100000);
  const [left, top, right, bottom] = [side('l'), side('t'), side('r'), side('b')];
  if (left + top + right + bottom === 0) return undefined;
  if (left + right >= 1 || top + bottom >= 1) return undefined;
  return { left, top, right, bottom };
}

// §20.1.2.3.1 — the `a:alpha` on the colour a fill container wraps, as 0..1.
export function containerAlpha(parent: PoNode): number | undefined {
  for (const c of poChildren(parent)) {
    const mod = readColorMods(c).find((m) => m.kind === 'alpha');
    if (mod) return Math.max(0, Math.min(1, mod.val));
  }
  return undefined;
}

/** The first colour a container holds, resolved, its transforms applied. */
export function colorFromContainer(
  parent: PoNode,
  resolveColor: ColorResolver,
): string | undefined {
  for (const c of poChildren(parent)) {
    const hex = resolveColorNode(c, resolveColor);
    if (hex) return hex;
  }
  return undefined;
}

/** The same without its opacity, for who draws that ({@link ownColorOfNode}). */
export function ownColorFromContainer(
  parent: PoNode,
  resolveColor: ColorResolver,
): string | undefined {
  for (const c of poChildren(parent)) {
    const hex = ownColorOfNode(c, resolveColor);
    if (hex) return hex;
  }
  return undefined;
}

/** The one transparency a gradient can be drawn at, by a writer that has no soft mask. */
function gradientAlpha(stops: ReadonlyArray<GradientStop>): number | undefined {
  const strongest = Math.max(...stops.map((s) => s.alpha ?? 1));
  return strongest < 1 ? strongest : undefined;
}

// a:gradFill → a gradient fill (EP16). Reads the a:gsLst/a:gs stops (each with a
// @pos in 1000ths of a percent and a colour child), and the direction from a:lin
// (@ang in 60000ths of a degree, clockwise) or a:path (a radial/path gradient).
export function parseGradient(
  grad: PoNode,
  resolveColor: ColorResolver,
): ShapeGradient | undefined {
  const gsLst = poChildren(grad).find((c) => poIs(c, 'a:gsLst'));
  if (!gsLst) return undefined;
  const stops: Array<GradientStop> = [];
  for (const gs of poChildren(gsLst)) {
    if (!poIs(gs, 'a:gs')) continue;
    // §20.1.2.3.1 — each stop keeps its colour and its opacity apart: the stops
    // become a soft mask of the same sweep (§11.6.5.2, `buildGradientAlphaMask`),
    // which decides what shows through.
    const hex = ownColorFromContainer(gs, resolveColor);
    if (!hex) continue;
    const pos = poPercentAttr(gs, 'pos', 1000);
    const offset = pos !== undefined ? clampUnit(pos / 100000) : stops.length === 0 ? 0 : 1;
    const alpha = containerAlpha(gs);
    stops.push({ offset, colorHex: hex, ...(alpha !== undefined ? { alpha } : {}) });
  }
  if (stops.length === 0) return undefined;
  stops.sort((a, b) => a.offset - b.offset);
  const manner = {
    ...(mixesOnCurve(stops) ? { mix: 'office' as const } : {}),
    // §20.1.8.33 `@rotWithShape` — left out, Word and Excel turn it (grd18).
    ...(/^(?:0|false)$/u.test(poAttr(grad, 'rotWithShape') ?? '')
      ? { heldToPage: true as const }
      : {}),
  };
  // §20.1.8.46 `a:path` — a radial sweep, and it says both WHAT SHAPE its
  // contours are (`circle` / `rect` / `shape`) and WHERE it starts: the
  // `a:fillToRect` is the rectangle the FIRST stop fills, in the box's own
  // hundred-thousandths. The standard theme's background sweep starts a fifth
  // in from the left and halfway down, and centred it lit the wrong quarter of
  // fdo78957.docx's cover.
  const path = poChildren(grad).find((c) => poIs(c, 'a:path'));
  if (path) {
    const focus = sidesOf(poChildren(path).find((c) => poIs(c, 'a:fillToRect')));
    const inCircles = poAttr(path, 'path') !== 'rect' && poAttr(path, 'path') !== 'shape';
    // One in circles may start outside of the box, as those of most themes do.
    const within = inCircles ? (v: number): number => v : clampUnit;
    const center = focus && {
      x: within((focus.left + 1 - focus.right) / 2),
      y: within((focus.top + 1 - focus.bottom) / 2),
    };
    const tile = inCircles
      ? sidesOf(poChildren(grad).find((c) => poIs(c, 'a:tileRect')))
      : undefined;
    return {
      kind: 'radial',
      ...manner,
      stops,
      // §20.1.8.46 `@path` — `circle` sweeps in circles, `rect` in rectangles,
      // and `shape` follows the SHAPE's own outline, which for the rectangle a
      // background or a plain box is means rectangles again. Swept as a circle
      // instead, the contours run out to the corners at a different rate than
      // to the sides: tdf114848's centred glow came out as a band across the
      // middle of the slide.
      ...(inCircles ? {} : { sweep: 'rect' as const }),
      ...(poAttr(path, 'path') === 'shape' ? { byShape: true as const } : {}),
      ...(center ? { center } : {}),
      ...(tile ? { tile } : {}),
    };
  }
  const lin = poChildren(grad).find((c) => poIs(c, 'a:lin'));
  const ang = lin ? poIntAttr(lin, 'ang') : undefined;
  const angle = ang !== undefined ? (ang / 60000) % 360 : 0;
  return { kind: 'linear', angle, ...(lin ? scaledOf(lin) : {}), ...manner, stops };
}

/** The sides of an `a:fillToRect` or an `a:tileRect`, in shares of the box; `undefined` where it states none. */
function sidesOf(rect: PoNode | undefined): ShapeGradient['tile'] {
  const [left, top, right, bottom] = ['l', 't', 'r', 'b'].map((name) =>
    poPercentAttr(rect, name, 1000),
  );
  if ([left, top, right, bottom].every((v) => v === undefined)) return undefined;
  const share = (v = 0): number => v / 100000;
  return { left: share(left), top: share(top), right: share(right), bottom: share(bottom) };
}

/** §20.1.8.41 `a:lin/@scaled` — whether the angle goes by the proportions of the shape. */
export const scaledOf = (lin: PoNode): Pick<ShapeGradient, 'scaled'> =>
  /^(?:1|true|on)$/u.test(poAttr(lin, 'scaled') ?? '') ? { scaled: true } : {};

function clampUnit(x: number): number {
  return x < 0 ? 0 : x > 1 ? 1 : x;
}
