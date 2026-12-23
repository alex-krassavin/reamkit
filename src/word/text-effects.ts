// [MS-DOCX] §2.6.1 — the text effects Word 2010 added to a run: the fill of its
// letters (`w14:textFill`) and the line round them (`w14:textOutline`).

import type { TextOutline } from '@/core/document-model';
import type { ColorMod, ColorResolver, RawColor } from '@/core/drawingml/colors';
import { meanOfStops } from '@/core/drawingml/flat-fill';
import { emuToPt, pt } from '@/core/ir';
import { asElement } from '@/word/xml-helpers';

/** What the letters of a run are filled with, as far as the element says. */
export interface TextFill {
  /** The colour, where the fill has one; a gradient's is its mean. */
  readonly colorHex?: string;
  /** How opaque it is, 0..1: 0 where there is no fill. Absent, it is solid. */
  readonly alpha?: number;
}

type Flat = Record<string, unknown>;

const MODS = ['lumMod', 'lumOff', 'shade', 'tint', 'satMod', 'satOff', 'hueMod'] as const;

/**
 * Read `w14:textFill`. Word for Mac prints it over the run's `w:color`, in every
 * compatibility mode (our probes tof15, tof14 and tof12).
 *
 * @param node         The element, as a flat tree.
 * @param resolveColor The document's theme colours.
 * @returns The fill, or `undefined` where it says nothing that is read.
 */
export function readTextFill(node: unknown, resolveColor: ColorResolver): TextFill | undefined {
  const el = asElement(node);
  if (!el) return undefined;
  if ('w14:noFill' in el) return { alpha: 0 };
  const solid = asElement(el['w14:solidFill']);
  if (solid) {
    const color = colorOf(solid);
    const colorHex = color && resolveColor(color.raw);
    if (!color || colorHex === undefined) return undefined;
    return color.opacity < 1 ? { colorHex, alpha: color.opacity } : { colorHex };
  }
  const colorHex = gradientMean(el['w14:gradFill'], resolveColor);
  return colorHex !== undefined ? { colorHex } : undefined;
}

/**
 * Read `w14:textOutline`. Word draws none of a width of 0, of no width at all or
 * of `w14:noFill`, and one with no fill named in black (tof 10 to 13).
 *
 * @param node         The element, as a flat tree.
 * @param resolveColor The document's theme colours.
 * @returns The line, 0 wide where the run is to have none; `undefined` where
 *   there is no such element.
 */
export function readTextOutline(
  node: unknown,
  resolveColor: ColorResolver,
): TextOutline | undefined {
  const el = asElement(node);
  if (!el) return undefined;
  const width = Number(el['@_w14:w'] ?? 0);
  if ('w14:noFill' in el || !(width > 0)) return { colorHex: '000000', widthPt: pt(0) };
  const solid = asElement(el['w14:solidFill']);
  const color = solid ? colorOf(solid) : undefined;
  return {
    colorHex:
      (color ? resolveColor(overWhite(color)) : gradientMean(el['w14:gradFill'], resolveColor)) ??
      '000000',
    widthPt: emuToPt(width),
  };
}

/**
 * The edge of white letters that show by their `w14:shadow` or `w14:glow` alone,
 * neither of which Ream draws: a thin line in its colour. Word prints white
 * letters with a grey shadow so, or in a glow's blue, and white ones without
 * either not to be seen, as they are on white here (our probe tofs15). The note
 * of fdo79062.docx has a word like that.
 *
 * @param rPr          The run's properties, as a flat tree.
 * @param fill         What {@link readTextFill} read of them.
 * @param outline      What {@link readTextOutline} did.
 * @param resolveColor The document's theme colours.
 * @returns The line, or `undefined` where the letters are seen without it.
 */
export function readShadowEdge(
  rPr: Flat,
  fill: TextFill | undefined,
  outline: TextOutline | undefined,
  resolveColor: ColorResolver,
): TextOutline | undefined {
  if (fill?.colorHex === undefined || !isPale(fill.colorHex)) return undefined;
  if (outline && outline.widthPt > 0 && !isPale(outline.colorHex)) return undefined;
  const effect = asElement(rPr['w14:shadow']) ?? asElement(rPr['w14:glow']);
  const color = effect && colorOf(effect);
  const colorHex = color && resolveColor(overWhite(color));
  return colorHex !== undefined ? { colorHex, widthPt: EDGE_PT } : undefined;
}

// Ream's own, not a measure of Word's blurred edge: thin enough to leave the
// letters of a line of text white.
const EDGE_PT = pt(0.4);

/** Whether a colour is white, or so near it that it is not to be read on white. */
function isPale(hex: string): boolean {
  return [0, 2, 4].every((at) => parseInt(hex.slice(at, at + 2), 16) >= 0xf0);
}

interface EffectColor {
  readonly raw: RawColor;
  readonly opacity: number;
}

// `w14:srgbClr` or `w14:schemeClr`, with DrawingML's transforms under Word's own
// prefix. `w14:alpha` alone is another thing here: how much shows THROUGH.
function colorOf(holder: Flat): EffectColor | undefined {
  const srgb = asElement(holder['w14:srgbClr']);
  const el = srgb ?? asElement(holder['w14:schemeClr']);
  const val = el?.['@_w14:val'];
  if (!el || typeof val !== 'string') return undefined;
  if (srgb && !/^[0-9a-f]{6}$/iu.test(val)) return undefined;
  const mods: Array<ColorMod> = [];
  let opacity = 1;
  // In the order they stand: each works on what the one before it left.
  for (const [key, child] of Object.entries(el)) {
    const share = Number(asElement(child)?.['@_w14:val']) / 100000;
    if (!Number.isFinite(share)) continue;
    const kind = MODS.find((k) => key === `w14:${k}`);
    if (kind) mods.push({ kind, val: share });
    else if (key === 'w14:alpha') opacity = Math.min(1, Math.max(0, 1 - share));
  }
  return { raw: srgb ? { srgb: val, mods } : { scheme: val, mods }, opacity };
}

// A colour the page shows through, where there is one colour to give it in.
function overWhite({ raw, opacity }: EffectColor): RawColor {
  return opacity < 1
    ? { ...raw, mods: [...(raw.mods ?? []), { kind: 'alpha', val: opacity }] }
    : raw;
}

function gradientMean(node: unknown, resolveColor: ColorResolver): string | undefined {
  const list = asElement(asElement(node)?.['w14:gsLst'])?.['w14:gs'];
  const stops = (Array.isArray(list) ? (list as Array<unknown>) : [list]).flatMap((stop) => {
    const el = asElement(stop);
    const color = el && colorOf(el);
    const colorHex = color && resolveColor(overWhite(color));
    const at = Number(el?.['@_w14:pos'] ?? 0) / 100000;
    return colorHex !== undefined && Number.isFinite(at) ? [{ at, colorHex }] : [];
  });
  return meanOfStops(stops);
}
