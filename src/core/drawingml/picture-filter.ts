// The colours a document gives a picture, as an SVG filter over it: what `drawnColor` is to
// a picture of lines and words, and what the PDF writer's steps are to the pixels.

import type { PictureColors } from '@/core/drawingml/picture-colors';
import { washLine } from '@/core/drawingml/picture-colors';

/**
 * The filter that draws a picture in the colours a document gives it: brighter or of less
 * contrast (§20.1.8.42), then in two tones by how light it is (§20.1.8.23), or in one of
 * them, by its side of a threshold (§20.1.8.11).
 *
 * @param id     The filter's name.
 * @param colors What the picture's colours go through; one declared away is not among it.
 * @returns The `<filter>`, or nothing where they stay as they are.
 */
export function pictureFilter(
  id: string,
  { wash, duotone }: Pick<PictureColors, 'wash' | 'duotone'>,
): string {
  const steps: Array<string> = [];
  if (wash) {
    const { slope, offset } = washLine(wash);
    steps.push(lineStep(slope, offset));
  }
  if (duotone) {
    // ISO 32000-1 §10.3.2 — the grey of a colour.
    const grey = '0.3 0.59 0.11 0 0';
    steps.push(`<feColorMatrix type="matrix" values="${grey} ${grey} ${grey} 0 0 0 1 0"/>`);
    // Two greys next to each other are 1/255 apart.
    if (duotone.threshold !== undefined) steps.push(lineStep(1000, 0.5 - duotone.threshold * 1000));
    const { shadowHex: dark, highlightHex: light } = duotone;
    const ends = (at: number): string => `${share(channel(dark, at))} ${share(channel(light, at))}`;
    steps.push(transfer((i) => `type="table" tableValues="${ends(2 * i)}"`));
  }
  if (steps.length === 0) return '';
  return (
    `<filter id="${id}" x="0" y="0" width="1" height="1" color-interpolation-filters="sRGB">` +
    `${steps.join('')}</filter>`
  );
}

/** Each channel put through one straight line, cut off at 0 and 1. */
const lineStep = (slope: number, offset: number): string =>
  transfer(() => `type="linear" slope="${share(slope)}" intercept="${share(offset)}"`);

const transfer = (of: (channel: number) => string): string =>
  `<feComponentTransfer><feFuncR ${of(0)}/><feFuncG ${of(1)}/><feFuncB ${of(2)}/></feComponentTransfer>`;

const channel = (hex: string, at: number): number => parseInt(hex.slice(at, at + 2), 16) / 255;

const share = (n: number): string => String(Math.round(n * 1e4) / 1e4);
