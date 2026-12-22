// PDF Image XObjects (ISO 32000-1 §8.9.5).
//
// The prepare/add split (oop-design §3.1): `prepareImage` (now in
// core/images — pure decode/validate, no PdfDocument) produces the
// ready-to-emit stream bytes; `addImage` here only creates the PDF objects.
// Layout probes with prepareImage, the emit phase replays the prepared
// result, and other writers (SVG) reuse the mime/dimensions.

import type { PdfRef, PdfValue } from '@/pdf/objects';
import type { PdfDocument } from '@/pdf/writer';
import type { ColourStep, PreparedImage } from '@/core/images';
import { name, stream } from '@/pdf/objects';
import { prepareImage } from '@/core/images';

// Compatibility re-exports — the decode experts moved to core/images.
export { detectImageFormat, prepareImage } from '@/core/images';
export type { ImageFormat, PreparedImage } from '@/core/images';

/** A reference to an embedded image XObject plus its pixel dimensions. */
export interface EmbeddedImage {
  /** Indirect reference to the image XObject, for a page's `/XObject` resources. */
  readonly ref: PdfRef;
  readonly widthPx: number;
  readonly heightPx: number;
}

/**
 * Create the PDF image-XObject objects from an already-prepared image (ISO
 * 32000-1 §8.9.5), emitting an `/SMask` soft-mask object first when present.
 * The decode/validate work happens earlier in `prepareImage`; this only writes
 * the objects.
 *
 * @param prepared The decoded, ready-to-emit image stream.
 * @returns The image reference and its pixel dimensions.
 */
export function addImage(doc: PdfDocument, prepared: PreparedImage): EmbeddedImage {
  // The soft mask object precedes the color image — the order the pre-split
  // embed produced.
  let smaskRef: PdfRef | undefined;
  if (prepared.smaskData) {
    smaskRef = doc.add(
      stream(
        {
          Type: name('XObject'),
          Subtype: name('Image'),
          Width: prepared.widthPx,
          Height: prepared.heightPx,
          ColorSpace: name('DeviceGray'),
          BitsPerComponent: 8,
          Filter: name('FlateDecode'),
        },
        prepared.smaskData,
      ),
    );
  }
  const { stencil } = prepared;
  const stencilRef = stencil
    ? doc.add(
        stream(
          {
            Type: name('XObject'),
            Subtype: name('Image'),
            ImageMask: true,
            Width: stencil.widthPx,
            Height: stencil.heightPx,
            BitsPerComponent: 1,
            Filter: name('FlateDecode'),
          },
          stencil.data,
        ),
      )
    : undefined;
  const entries: Record<string, unknown> = {
    Type: name('XObject'),
    Subtype: name('Image'),
    Width: prepared.widthPx,
    Height: prepared.heightPx,
    ...(prepared.colorSpace
      ? {
          ColorSpace: prepared.line
            ? lineColorSpace(doc, prepared.colorSpace, prepared.line)
            : prepared.steps
              ? stepsColorSpace(doc, prepared.colorSpace, prepared.steps)
              : name(prepared.colorSpace),
        }
      : {}),
    ...(prepared.bitsPerComponent !== undefined
      ? { BitsPerComponent: prepared.bitsPerComponent }
      : {}),
    Filter: name(prepared.filter),
  };
  if (smaskRef) entries['SMask'] = smaskRef;
  if (stencilRef) entries['Mask'] = stencilRef;
  const ref = doc.add(stream(entries as Parameters<typeof stream>[0], prepared.data));
  return { ref, widthPx: prepared.widthPx, heightPx: prepared.heightPx };
}

/**
 * The colour space that draws an image's samples through a straight line (ISO
 * 32000-1 §8.6.6.5): its own channels, and a calculator function that turns
 * them into the device's, cut off at 0 and 1 by its `/Range`.
 *
 * A `/Decode` array states the same line in two numbers a channel, but Apple's
 * Quartz (Preview, Safari) puts the samples through its inverse, and drew a
 * washed-out picture nearly black.
 *
 * @param doc   The document, for the function's object.
 * @param space The space the samples are in.
 * @param line  The line.
 * @returns The `/ColorSpace` value.
 */
function lineColorSpace(
  doc: PdfDocument,
  space: 'DeviceGray' | 'DeviceRGB',
  line: { readonly slope: number; readonly offset: number },
): Array<PdfValue> {
  const channels = space === 'DeviceGray' ? ['Gray'] : ['Red', 'Green', 'Blue'];
  const number = (n: number): string => String(Math.round(n * 10000) / 10000);
  const one = `${number(line.slope)} mul ${number(line.offset)} add`;
  const unit = channels.flatMap(() => [0, 1]);
  const program = channels.length === 1 ? one : channels.map(() => `${one} 3 1 roll`).join(' ');
  const fn = doc.add(
    stream(
      { FunctionType: 4, Domain: unit, Range: unit },
      new TextEncoder().encode(`{ ${program} }`),
    ),
  );
  const names = channels.map((c) => name(`Ream${c}`));
  return [name('DeviceN'), names, name(space), fn];
}

/**
 * The colour space that puts an image's samples through steps (see
 * {@link ColourStep}): its own channels, and a calculator function (ISO 32000-1
 * §7.10.5) that turns them into red, green and blue.
 *
 * @param doc   The document, for the function's object.
 * @param space The space the samples are in.
 * @param steps The steps, one after the other.
 * @returns The `/ColorSpace` value.
 */
function stepsColorSpace(
  doc: PdfDocument,
  space: 'DeviceGray' | 'DeviceRGB',
  steps: ReadonlyArray<ColourStep>,
): Array<PdfValue> {
  const channels = space === 'DeviceGray' ? ['Gray'] : ['Red', 'Green', 'Blue'];
  const number = (n: number): string => String(Math.round(n * 10000) / 10000);
  // On the stack: red, green and blue, and above them the channels made so far.
  const channel = ([r, g, b, k]: ColourStep[number], made: number): string =>
    `${String(2 + made)} index ${number(r)} mul ` +
    `${String(2 + made)} index ${number(g)} mul add ` +
    `${String(1 + made)} index ${number(b)} mul add ${number(k)} add ` +
    'dup 0 lt { pop 0 } if dup 1 gt { pop 1 } if';
  const program = [
    ...(channels.length === 1 ? ['dup dup'] : []),
    ...steps.map((step) => `${step.map(channel).join(' ')} 6 3 roll pop pop pop`),
  ].join(' ');
  const fn = doc.add(
    stream(
      { FunctionType: 4, Domain: channels.flatMap(() => [0, 1]), Range: [0, 1, 0, 1, 0, 1] },
      new TextEncoder().encode(`{ ${program} }`),
    ),
  );
  return [name('DeviceN'), channels.map((c) => name(`Ream${c}`)), name('DeviceRGB'), fn];
}

/**
 * Decode raw image `bytes` and embed them in one step — a convenience over
 * `prepareImage` + {@link addImage}.
 *
 * @param bytes The raw image file bytes (PNG/JPEG/…).
 * @returns The image reference and its pixel dimensions.
 */
export function embedImage(doc: PdfDocument, bytes: Uint8Array): EmbeddedImage {
  return addImage(doc, prepareImage(bytes));
}
