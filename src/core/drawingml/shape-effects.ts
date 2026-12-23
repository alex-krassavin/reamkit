// §20.1.8.25 `a:effectLst` and its neighbours — the effects a shape has: those
// it states itself, or else those its gallery style names in the theme.

import type { ShadowWarp, ShapeBlock, ShapeShadow, UndrawnEffect } from '@/core/document-model';
import type { ColorResolver } from '@/core/drawingml/colors';
import type { PoNode } from '@/core/po-helpers';

import {
  placeholderColors,
  readColorMods,
  resolveColorNode,
  unblendWhite,
} from '@/core/drawingml/colors';
import { FULL_TURN_60K } from '@/core/drawingml/group-turn';
import { emuToPt } from '@/core/ir';
import { poAttr, poChildren, poIntAttr, poIs, poTag } from '@/core/po-helpers';

/** A shape's shadow, and what else it asks for that is not drawn. */
export type ShapeEffects = Pick<ShapeBlock, 'shadow' | 'undrawnEffects'>;

const childOf = (node: PoNode | undefined, tag: string): PoNode | undefined =>
  node ? poChildren(node).find((c) => poIs(c, tag)) : undefined;

/**
 * Whether a shape's properties say which effects it has. A list with nothing in
 * it does: it has none, whatever its style or its prototype would give it.
 *
 * @param spPr The shape's `spPr` node.
 */
export const statesEffects = (spPr: PoNode): boolean =>
  poChildren(spPr).some((c) => poIs(c, 'a:effectLst') || poIs(c, 'a:effectDag'));

/**
 * The effects of a shape.
 *
 * @param spPr         The shape's `spPr`, if it has one.
 * @param style        Its style node (`p:style`, `wps:style`, `xdr:style`), if it has one.
 * @param colors       The colours the names of a scheme stand for.
 * @param themeEffects The theme's `a:effectStyle` nodes, in list order.
 * @param lent         The `spPr` of the prototype it inherits its effects from.
 * @returns What it says itself, else what its style names, else what is lent.
 */
export function shapeEffects(
  spPr: PoNode | undefined,
  style: PoNode | undefined,
  colors: ColorResolver,
  themeEffects?: ReadonlyArray<PoNode>,
  lent?: PoNode,
): ShapeEffects {
  const named = style && effectStyle(style, colors, themeEffects);
  const from =
    spPr && statesEffects(spPr) ? { node: spPr, colors } : (named ?? lentFrom(lent, colors));
  const list = childOf(from?.node, 'a:effectLst');
  const cast = childOf(list, 'a:outerShdw');
  const shadow = from && cast ? shadowOf(cast, from.colors) : undefined;
  const has3d = spPr && poChildren(spPr).some((c) => poIs(c, 'a:sp3d') || poIs(c, 'a:scene3d'));
  const undrawnEffects = [
    ...undrawnIn(list ?? childOf(from?.node, 'a:effectDag'), from?.colors ?? colors),
    ...undrawn3d(has3d ? spPr : named?.node),
  ];
  return {
    ...(shadow ? { shadow } : {}),
    ...(undrawnEffects.length > 0 ? { undrawnEffects } : {}),
  };
}

interface EffectSource {
  /** Holds the `a:effectLst`, and an `a:scene3d` and `a:sp3d` beside it. */
  readonly node: PoNode;
  readonly colors: ColorResolver;
}

const lentFrom = (node: PoNode | undefined, colors: ColorResolver): EffectSource | undefined =>
  node ? { node, colors } : undefined;

// §20.1.4.2.8 `a:effectRef` — a place in the theme's `a:effectStyleLst`, counted
// from 1, and the colour to put where that style says `phClr`.
function effectStyle(
  style: PoNode,
  colors: ColorResolver,
  themeEffects: ReadonlyArray<PoNode> | undefined,
): EffectSource | undefined {
  const ref = childOf(style, 'a:effectRef');
  const idx = ref ? (poIntAttr(ref, 'idx') ?? 0) : 0;
  const node = idx >= 1 ? themeEffects?.[idx - 1] : undefined;
  if (!ref || !node) return undefined;
  const named = poChildren(ref).find((c) => poTag(c) !== undefined);
  const hex = named ? resolveColorNode(named, colors) : undefined;
  return { node, colors: hex ? placeholderColors(colors, hex) : colors };
}

const UNDRAWN: ReadonlyArray<readonly [tag: string, effect: UndrawnEffect]> = [
  ['a:glow', 'glow'],
  ['a:reflection', 'reflection'],
  ['a:softEdge', 'soft edge'],
  ['a:innerShdw', 'inner shadow'],
  ['a:prstShdw', 'preset shadow'],
  ['a:blur', 'blur'],
  ['a:fillOverlay', 'fill overlay'],
];

function undrawnIn(list: PoNode | undefined, colors: ColorResolver): Array<UndrawnEffect> {
  return UNDRAWN.filter(([tag]) => {
    const effect = childOf(list, tag);
    return effect !== undefined && isSeen(effect, colors);
  }).map(([, effect]) => effect);
}

// A glow, a soft edge or a blur of no size and a colour that is clear leave the
// shape as it is: croppedTo0.pptx states several of them.
function isSeen(effect: PoNode, colors: ColorResolver): boolean {
  if (['a:glow', 'a:softEdge', 'a:blur'].some((tag) => poIs(effect, tag))) {
    if ((poIntAttr(effect, 'rad') ?? 0) <= 0) return false;
  }
  const color = poChildren(effect).find((c) => resolveColorNode(c, colors) !== undefined);
  const alpha = color && readColorMods(color).find((m) => m.kind === 'alpha');
  return alpha === undefined || alpha.val > 0;
}

/**
 * What a run's `a:effectLst` asks of its letters, none of which is drawn.
 *
 * @param rPr    The run's properties, `a:rPr` or a level's `a:defRPr`.
 * @param colors The colours the names of a scheme stand for.
 * @returns The effects, none where the list is empty; `undefined` where there is no list.
 */
export function effectsOfWords(
  rPr: PoNode,
  colors: ColorResolver,
): ReadonlyArray<UndrawnEffect> | undefined {
  const list = childOf(rPr, 'a:effectLst') ?? childOf(rPr, 'a:effectDag');
  if (!list) return undefined;
  const cast = childOf(list, 'a:outerShdw');
  return [...(cast && isSeen(cast, colors) ? ['shadow' as const] : []), ...undrawnIn(list, colors)];
}

const isAskew = (rot: PoNode | undefined): boolean =>
  rot !== undefined && ['lat', 'lon', 'rev'].some((axis) => (poIntAttr(rot, axis) ?? 0) !== 0);

/**
 * §20.1.5.5 `a:camera` — how far a camera that looks straight at a shape's words
 * turns them, clockwise. The file has `a:rot @rev` the other way round, as the
 * camera turns.
 *
 * @param node What holds the `a:scene3d`.
 * @returns The turn in 60000ths of a degree; `undefined` for a camera that looks
 *          from the side, and for none.
 */
export function cameraTurn(node: PoNode | undefined): number | undefined {
  const camera = childOf(childOf(node, 'a:scene3d'), 'a:camera');
  const rot = childOf(camera, 'a:rot');
  if (!rot || poAttr(camera, 'prst') !== 'orthographicFront') return undefined;
  if ((poIntAttr(rot, 'lat') ?? 0) !== 0 || (poIntAttr(rot, 'lon') ?? 0) !== 0) return undefined;
  const turn = -(poIntAttr(rot, 'rev') ?? 0) % FULL_TURN_60K;
  return turn < 0 ? turn + FULL_TURN_60K : turn;
}

// §20.1.5.12 `a:sp3d`, §20.1.5.5 `a:camera` — a shape with a depth, a bevel or an
// edge of its own, and one looked at from the side.
export function undrawn3d(node: PoNode | undefined): Array<UndrawnEffect> {
  const solid = childOf(node, 'a:sp3d');
  const isDeep = ['extrusionH', 'contourW'].some((key) => (solid ? poIntAttr(solid, key) : 0));
  const isBevelled = ['a:bevelT', 'a:bevelB'].some((tag) => {
    const bevel = childOf(solid, tag);
    // Both sides are 76200 EMU where the file states none.
    return bevel && poIntAttr(bevel, 'w') !== 0 && poIntAttr(bevel, 'h') !== 0;
  });
  const camera = childOf(childOf(node, 'a:scene3d'), 'a:camera');
  const isTurned =
    camera !== undefined &&
    (poAttr(camera, 'prst') !== 'orthographicFront' || isAskew(childOf(camera, 'a:rot')));
  return [
    ...(isDeep || isBevelled ? ['bevel' as const] : []),
    ...(isTurned ? ['3-D camera' as const] : []),
  ];
}

/**
 * §20.1.8.45 `a:outerShdw` — a drop shadow.
 *
 * The spec states the displacement in polar form: `dist` in EMU and `dir` in
 * 60 000ths of a degree, measured clockwise from due east in a frame whose y
 * grows DOWNWARD — so the standard 2 700 000 (45°) puts the shadow down and to
 * the right, which is where every reader draws it.
 *
 * @returns The shadow, or undefined when its colour will not resolve.
 */
function shadowOf(shdw: PoNode, resolveColor: ColorResolver): ShapeShadow | undefined {
  const colorNode = poChildren(shdw).find((c) => resolveColorNode(c, resolveColor) !== undefined);
  const colorHex = colorNode ? resolveColorNode(colorNode, resolveColor) : undefined;
  if (!colorHex) return undefined;
  const alphaMod = colorNode ? readColorMods(colorNode).find((m) => m.kind === 'alpha') : undefined;
  const alpha = alphaMod ? alphaMod.val : 1;
  const dist = emuToPt(poIntAttr(shdw, 'dist') ?? 0);
  // §20.1.10.13 ST_PositiveFixedAngle — 60 000ths of a degree.
  const dirDeg = (poIntAttr(shdw, 'dir') ?? 0) / 60000;
  const rad = (dirDeg * Math.PI) / 180;
  const warp = shadowWarp(shdw);
  return {
    dxPt: dist * Math.cos(rad),
    dyPt: dist * Math.sin(rad),
    blurPt: emuToPt(poIntAttr(shdw, 'blurRad') ?? 0),
    // §20.1.2.3.1 — the resolver has already composited the transparency over
    // the paper, and the shadow carries it a second time when it paints: black
    // at 40 % came out as 40 % of a grey that was already 60 % white, a fringe
    // barely darker than the page. The colour the shadow wants is the one
    // BEFORE that wash (tdf104015's master casts exactly this).
    colorHex: alpha < 1 ? unblendWhite(colorHex, alpha) : colorHex,
    alpha,
    ...(isHeldToPage(shdw) ? {} : { turnsWithShape: true as const }),
    ...(warp ? { warp } : {}),
  };
}

// `@rotWithShape` — a shadow turns with its shape unless the file says not to.
const isHeldToPage = (shdw: PoNode): boolean =>
  ['0', 'false', 'off'].includes(poAttr(shdw, 'rotWithShape') ?? '');

// §20.1.10.53 ST_RectAlignment.
const RECT_ALIGNMENTS: ReadonlySet<string> = new Set([
  'tl',
  't',
  'tr',
  'l',
  'ctr',
  'r',
  'bl',
  'b',
  'br',
] satisfies Array<ShadowWarp['align']>);

/** How a shadow is scaled and skewed, or `undefined` for one of the shape's own size. */
function shadowWarp(shdw: PoNode): ShadowWarp | undefined {
  const share = (name: string): number => (poIntAttr(shdw, name) ?? 100000) / 100000;
  const angle = (name: string): number => (poIntAttr(shdw, name) ?? 0) / 60000;
  const [scaleX, scaleY] = [share('sx'), share('sy')];
  const [skewXDeg, skewYDeg] = [angle('kx'), angle('ky')];
  if (scaleX === 1 && scaleY === 1 && skewXDeg === 0 && skewYDeg === 0) return undefined;
  const align = poAttr(shdw, 'algn') ?? '';
  // Excel and Word scale one that names no point about the middle of its foot.
  return {
    scaleX,
    scaleY,
    skewXDeg,
    skewYDeg,
    align: RECT_ALIGNMENTS.has(align) ? (align as ShadowWarp['align']) : 'b',
  };
}
