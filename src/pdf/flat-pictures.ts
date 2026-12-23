// Pictures for a file that may hold no transparency (PDF/A-1): their colours
// mixed with the one they stand on, or dots of them left out.

import { unzlibSync, zlibSync } from 'fflate';
import type { ColourStep, PreparedImage } from '@/core/images';
import type { PictureTones } from '@/core/document-model';
import type { PictureWash } from '@/core/drawingml/picture-colors';
import type { PictureLook, Rgb } from '@/pdf/page-ground';

import { DOT_PT, dotMask } from '@/pdf/dot-screen';
import { decodeJpeg } from '@/core/jpeg';
import { washLine } from '@/core/drawingml/picture-colors';
import { rgbOf } from '@/pdf/page-ground';

/** The step a wash is (§14.1.2.10, §20.1.8.42): one straight line for every channel. */
export function washStep(wash: PictureWash): ColourStep {
  const { slope, offset } = washLine(wash);
  return [
    [slope, 0, 0, offset],
    [0, slope, 0, offset],
    [0, 0, slope, offset],
  ];
}

/**
 * The steps a picture in two tones goes through (§20.1.8.23): from one colour to
 * the other by how light it is, or to the one of them its side of the threshold
 * has (§20.1.8.11). A line as steep as that one is cut off at black and white.
 */
export function toneSteps(tones: PictureTones): Array<ColourStep> {
  const { shadowHex, highlightHex, threshold } = tones;
  const last = duotoneStep(rgbOf(shadowHex), rgbOf(highlightHex));
  if (threshold === undefined) return [last];
  const grey = [0.3 * STEEP, 0.59 * STEEP, 0.11 * STEEP, 0.5 - threshold * STEEP] as const;
  return [[grey, grey, grey], last];
}

/** Two greys next to each other, 1/255 apart, come out black and white. */
const STEEP = 1000;

/** The step a duotone is: from one colour to the other by how light the picture is. */
function duotoneStep(dark: Rgb, light: Rgb): ColourStep {
  const row = (i: 0 | 1 | 2): readonly [number, number, number, number] => {
    const span = (light[i] - dark[i]) / 255;
    // ISO 32000-1 §10.3.2 — the grey of a colour.
    return [0.3 * span, 0.59 * span, 0.11 * span, dark[i] / 255];
  };
  return [row(0), row(1), row(2)];
}

/** The step a see-through picture is over one colour. */
function mixStep(alpha: number, ground: Rgb): ColourStep {
  const rest = (i: 0 | 1 | 2): number => (ground[i] / 255) * (1 - alpha);
  return [
    [alpha, 0, 0, rest(0)],
    [0, alpha, 0, rest(1)],
    [0, 0, alpha, rest(2)],
  ];
}

/**
 * A JPEG as samples, for a file whose colour spaces may not state what its colours go
 * through.
 *
 * @param picture The picture.
 * @returns It, or nothing where it is no JPEG or one of four inks.
 */
export function unpackedJpeg(picture: PreparedImage): PreparedImage | undefined {
  const decoded = picture.filter === 'DCTDecode' ? decodeJpeg(picture.data) : undefined;
  if (!decoded || decoded.components === 4) return undefined;
  return {
    ...picture,
    filter: 'FlateDecode',
    bitsPerComponent: 8,
    colorSpace: decoded.components === 1 ? 'DeviceGray' : 'DeviceRGB',
    data: zlibSync(decoded.samples),
  };
}

/**
 * A picture whose colours have gone through some steps: its samples where they
 * can be read, and else its colour space, which states the steps.
 *
 * @param picture The picture.
 * @param steps   What its colours go through.
 * @returns The picture, its soft mask as it was.
 */
export function withSteps(picture: PreparedImage, steps: ReadonlyArray<ColourStep>): PreparedImage {
  if (steps.length === 0) return picture;
  if (picture.filter !== 'FlateDecode' || picture.bitsPerComponent !== 8) {
    return { ...picture, steps: [...(picture.steps ?? []), ...steps] };
  }
  const samples = unzlibSync(picture.data);
  const count = picture.widthPx * picture.heightPx;
  const out = new Uint8Array(count * 3);
  const colourAt = coloursOf(picture, samples, steps);
  for (let i = 0; i < count; i++) out.set(colourAt(i).map(Math.round), i * 3);
  return { ...picture, colorSpace: 'DeviceRGB', data: zlibSync(out) };
}

/** Reads the colour of a pixel, by its number, and puts it through the steps. */
function coloursOf(
  picture: PreparedImage,
  samples: Uint8Array,
  steps: ReadonlyArray<ColourStep>,
): (pixel: number) => Rgb {
  const grey = picture.colorSpace === 'DeviceGray';
  return (i) => {
    const at = grey ? i : i * 3;
    const [r, g, b] = grey ? [at, at, at] : [at, at + 1, at + 2];
    return steps.reduce<Rgb>(through, [samples[r]!, samples[g]!, samples[b]!]);
  };
}

/**
 * A picture as it looks over one colour.
 *
 * @param picture The picture.
 * @param steps   What its colours go through first.
 * @param alpha   How opaque it is drawn, 0…1, beside its own soft mask.
 * @param ground  The colour it stands on.
 * @returns The picture, nothing of it see-through.
 */
export function pictureOnGround(
  picture: PreparedImage,
  steps: ReadonlyArray<ColourStep>,
  alpha: number,
  ground: Rgb,
): PreparedImage {
  if (!picture.smaskData) {
    return withSteps(picture, alpha < 1 ? [...steps, mixStep(alpha, ground)] : steps);
  }
  const { smaskData, ...rest } = picture;
  const own = unzlibSync(smaskData);
  const samples = unzlibSync(picture.data);
  const colourAt = coloursOf(picture, samples, steps);
  const out = new Uint8Array(own.length * 3);
  for (let i = 0; i < own.length; i++) {
    const a = (own[i]! / 255) * alpha;
    const rgb = colourAt(i);
    for (const c of [0, 1, 2] as const) {
      out[i * 3 + c] = Math.round(rgb[c] * a + ground[c] * (1 - a));
    }
  }
  return { ...rest, colorSpace: 'DeviceRGB', bitsPerComponent: 8, data: zlibSync(out) };
}

const looks = new WeakMap<PreparedImage, PictureLook | null>();

/**
 * Reads what a picture looks like from place to place.
 *
 * @param picture The picture.
 * @returns Its colours and its own opacity, or `undefined` when its samples
 *   cannot be read (a progressive JPEG, a JPEG 2000).
 */
export function lookOf(picture: PreparedImage): PictureLook | undefined {
  const known = looks.get(picture);
  if (known !== undefined) return known ?? undefined;
  const made = readLook(picture);
  looks.set(picture, made ?? null);
  return made;
}

function readLook(picture: PreparedImage): PictureLook | undefined {
  const { widthPx: w, heightPx: h } = picture;
  let samples: Uint8Array | undefined;
  let channels = picture.colorSpace === 'DeviceGray' ? 1 : 3;
  if (picture.filter === 'DCTDecode') {
    const decoded = decodeJpeg(picture.data);
    if (!decoded || decoded.components === 4) return undefined;
    ({ samples, components: channels } = decoded);
  } else if (picture.filter === 'FlateDecode' && picture.bitsPerComponent === 8) {
    samples = unzlibSync(picture.data);
  }
  if (!samples || samples.length < w * h * channels) return undefined;
  const own = picture.smaskData ? unzlibSync(picture.smaskData) : undefined;
  const read = samples;
  return (u, v) => {
    const px = Math.max(0, Math.min(w - 1, Math.floor(u * w)));
    const py = Math.max(0, Math.min(h - 1, Math.floor(v * h)));
    const i = py * w + px;
    const alpha = own ? own[i]! / 255 : 1;
    if (alpha === 0) return undefined;
    const [r, g, b] = channels === 1 ? [i, i, i] : [i * 3, i * 3 + 1, i * 3 + 2];
    return { rgb: [read[r]!, read[g]!, read[b]!], alpha };
  };
}

/**
 * A picture's look after some steps, and see-through.
 *
 * @param look  The look it has by itself.
 * @param steps What its colours go through.
 * @param alpha How opaque it is drawn, 0…1.
 * @returns The look it has then.
 */
export function lookThrough(
  look: PictureLook,
  steps: ReadonlyArray<ColourStep>,
  alpha: number,
): PictureLook {
  return (u, v) => {
    const seen = look(u, v);
    return seen && { rgb: steps.reduce<Rgb>(through, seen.rgb), alpha: seen.alpha * alpha };
  };
}

/** A colour of 0…255 put through a step. */
function through(rgb: Rgb, step: ColourStep): Rgb {
  const channel = (i: 0 | 1 | 2): number => {
    const [r, g, b, k] = step[i];
    return Math.max(0, Math.min(255, r * rgb[0] + g * rgb[1] + b * rgb[2] + k * 255));
  };
  return [channel(0), channel(1), channel(2)];
}

const edges = new WeakMap<PreparedImage, 'none' | 'cut' | 'soft'>();

/**
 * How a picture ends by its own soft mask.
 *
 * @param picture The picture.
 * @returns `none` where all of it is there, `cut` where each pixel is there or
 *   is not, `soft` where some are there in part.
 */
export function edgeOf(picture: PreparedImage): 'none' | 'cut' | 'soft' {
  if (!picture.smaskData) return 'none';
  let edge = edges.get(picture);
  if (!edge) {
    const mask = unzlibSync(picture.smaskData);
    edge = mask.some((a) => a > 0 && a < 255) ? 'soft' : mask.includes(0) ? 'cut' : 'none';
    edges.set(picture, edge);
  }
  return edge;
}

/**
 * A see-through picture as dots, what is under it showing between them: the
 * picture whole, and a one-bit mask (ISO 32000-1 §8.9.6.3) that leaves some of
 * it out.
 *
 * @param picture The picture.
 * @param steps   What its colours go through first.
 * @param alpha   How opaque it is drawn, 0…1, beside its own soft mask.
 * @param size    The size it is drawn at, in points.
 * @param pattern Which of the two patterns of dots (see {@link dotMask}).
 * @returns The picture with its mask.
 */
export function pictureAsDots(
  picture: PreparedImage,
  steps: ReadonlyArray<ColourStep>,
  alpha: number,
  size: { readonly widthPt: number; readonly heightPt: number },
  pattern: 0 | 1,
): PreparedImage {
  const { smaskData, ...rest } = picture;
  const own = smaskData ? unzlibSync(smaskData) : undefined;
  const { widthPx: w, heightPx: h } = picture;
  // As fine as the page's other screens; and as fine as the picture, where it
  // has an outline of its own.
  const dots = (lengthPt: number, px: number): number =>
    Math.max(8, Math.min(8192, Math.max(Math.round(lengthPt / DOT_PT), own ? px : 0)));
  const [across, down] = [dots(size.widthPt, w), dots(size.heightPt, h)];
  const alphaAt = (x: number, y: number): number => {
    if (!own) return alpha;
    const px = Math.min(w - 1, Math.floor(((x + 0.5) * w) / across));
    const py = Math.min(h - 1, Math.floor(((y + 0.5) * h) / down));
    return (own[py * w + px]! / 255) * alpha;
  };
  const data = dotMask(across, down, alphaAt, pattern);
  return { ...withSteps(rest, steps), stencil: { widthPx: across, heightPx: down, data } };
}
