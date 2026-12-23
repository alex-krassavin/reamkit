// The colours of a picture that is drawn in others than its own, for a picture
// made of lines and words: each of them goes the way the pixels of a photograph do.
import type { ImageBlock, PictureTones } from '@/core/document-model';

/** The contrast and brightness a picture is drawn through (§14.1.2.10, §20.1.8.42). */
export interface PictureWash {
  /** `@gain` — the contrast: 1 leaves the picture as it is. */
  readonly gain: number;
  /** `@blacklevel` — half the brightness: 0 leaves the picture as it is. */
  readonly black: number;
}

/**
 * §14.1.2.10 / §20.1.8.42 — a wash as the straight line it puts each channel
 * through, cut off at 0 and 1. Half the brightness goes on before the contrast
 * and half after: `out = (in - 0.5 + black) * gain + 0.5 + black`. Word for Mac
 * prints a grey ramp so at 25 pairs of the two, and LibreOffice does for an
 * `a:lum` (our probe wash15).
 *
 * @param wash The picture's wash.
 * @returns The line: `out = in * slope + offset`.
 */
export function washLine(wash: PictureWash): { slope: number; offset: number } {
  return { slope: wash.gain, offset: 0.5 * (1 - wash.gain) + wash.black * (1 + wash.gain) };
}

/** What a picture's colours go through, in this order. */
export type PictureColors = Pick<ImageBlock, 'colorChange' | 'wash' | 'duotone'>;

/**
 * A picture's look as a page draws it. LibreOffice reads neither the greys VML and a .doc
 * state nor how opaque a Word document's picture is (our probes vmlgrey, bf and blips); that
 * of a group's, which fills a shape, it does.
 *
 * @param of            The picture.
 * @param byLibreOffice Whether the page is LibreOffice's.
 * @param isOfWord      Whether it is a picture of a Word document, and not one that fills a shape.
 * @returns What of its look is drawn.
 */
export function drawnLook(of: PictureLook, byLibreOffice: boolean, isOfWord = false): PictureLook {
  const { duotone, alpha, ...look } = pictureLook(of);
  return {
    ...look,
    ...(duotone && !(byLibreOffice && duotone.byOfficeOnly) ? { duotone } : {}),
    ...(alpha !== undefined && alpha < 1 && !(byLibreOffice && isOfWord) ? { alpha } : {}),
  };
}

/**
 * A picture in greys (§20.1.8.34), or in black and white by which half of the way between
 * the two each colour is on (§20.1.8.11), as the switches of VML and of a binary file say:
 * one that is both is black and white.
 */
export function blackAndWhite(isGray: boolean, isTwoColor: boolean): PictureTones | undefined {
  if (!isGray && !isTwoColor) return undefined;
  const tones = { shadowHex: '000000', highlightHex: 'FFFFFF' };
  return isTwoColor ? { ...tones, threshold: 0.5 } : tones;
}

/** What the document does to a picture's own pixels: its colours, and how opaque it is drawn. */
export type PictureLook = PictureColors & Pick<ImageBlock, 'alpha'>;

/**
 * The part of a picture that is its look, to spread into another: only what is stated.
 *
 * @param of The picture.
 * @returns Its look.
 */
export function pictureLook(of: PictureLook): PictureLook {
  const { colorChange, wash, duotone, alpha } = of;
  return {
    ...(colorChange ? { colorChange } : {}),
    ...(wash ? { wash } : {}),
    ...(duotone ? { duotone } : {}),
    ...(alpha !== undefined ? { alpha } : {}),
  };
}

/**
 * §20.1.8.16 `a:clrChange`, §20.1.8.42 `a:lum`, §20.1.8.23 `a:duotone` — the
 * colour one of a picture's is drawn in.
 *
 * @param hex    The picture's own, 6-hex.
 * @param colors What its colours go through.
 * @returns The colour, or `null` where the picture lets the page through instead:
 *          that is how tdf113163.pptx's white ground goes.
 */
export function drawnColor(hex: string, colors: PictureColors): string | null {
  const { colorChange, wash, duotone } = colors;
  let drawn = hex;
  if (colorChange && hex.toUpperCase() === colorChange.fromHex.toUpperCase()) {
    if (colorChange.transparent) return null;
    drawn = colorChange.toHex;
  }
  if (!wash && !duotone) return drawn;
  let rgb = rgbOf(drawn);
  if (wash) {
    const { slope, offset } = washLine(wash);
    rgb = rgb.map((v) => within(v * slope + offset * 255));
  }
  if (duotone) {
    // ISO 32000-1 §10.3.2 — the grey of a colour.
    const grey = (0.3 * rgb[0]! + 0.59 * rgb[1]! + 0.11 * rgb[2]!) / 255;
    const { threshold } = duotone;
    const light = threshold === undefined ? grey : grey >= threshold ? 1 : 0;
    const [dark, bright] = [rgbOf(duotone.shadowHex), rgbOf(duotone.highlightHex)];
    rgb = dark.map((v, i) => v + (bright[i]! - v) * light);
  }
  return rgb.map((v) => Math.round(v).toString(16).padStart(2, '0').toUpperCase()).join('');
}

const within = (v: number): number => Math.max(0, Math.min(255, v));

const rgbOf = (hex: string): Array<number> =>
  [0, 2, 4].map((at) => parseInt(hex.slice(at, at + 2), 16));
