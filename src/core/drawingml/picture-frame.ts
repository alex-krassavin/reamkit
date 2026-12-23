// Where a picture stands that fills a part of a frame, turned and mirrored with
// that frame.
import type { ImageCrop, ShapeFill, ShapeTransform } from '@/core/document-model';

/** The part of a frame a picture fills: what is left free on each side, in fractions of the frame. */
export type PartOfFrame = NonNullable<ShapeFill['imageFillRect']>;

interface Box {
  readonly x: number;
  readonly y: number;
  readonly width: number;
  readonly height: number;
}

/**
 * The box of a picture in a frame, both as they stand before they are turned: a
 * picture turns about its own middle as far as its frame does about the frame's.
 *
 * @param frame The frame, y running down.
 * @param part  The part of it the picture fills, as the frame has it unturned
 *              and not mirrored; all of it when absent.
 * @param turn  How the frame is turned and mirrored about its middle.
 * @returns The picture's box.
 */
export function pictureInFrame(
  frame: Box,
  part: PartOfFrame | undefined,
  turn: Pick<ShapeTransform, 'rotation60k' | 'flipH' | 'flipV'>,
): Box {
  if (!part) return frame;
  const width = frame.width * (1 - part.left - part.right);
  const height = frame.height * (1 - part.top - part.bottom);
  const dx = ((part.left - part.right) / 2) * frame.width * (turn.flipH ? -1 : 1);
  const dy = ((part.top - part.bottom) / 2) * frame.height * (turn.flipV ? -1 : 1);
  const rad = (((turn.rotation60k ?? 0) / 60000) * Math.PI) / 180;
  const [cos, sin] = [Math.cos(rad), Math.sin(rad)];
  return {
    x: frame.x + frame.width / 2 + dx * cos - dy * sin - width / 2,
    y: frame.y + frame.height / 2 + dx * sin + dy * cos - height / 2,
    width,
    height,
  };
}

/**
 * §20.1.8.55 `a:srcRect`, [MS-ODRAW] §2.3.23 `cropFrom*` — the part of its frame a
 * picture fills whose crop goes past its own edges: the frame shows more than
 * there is of the picture, and nothing of it stands in the rest.
 *
 * @param crop The crop in fractions of the picture, below nought where it goes past.
 * @returns The part, or `undefined` where the picture fills the frame.
 */
export function partPastCrop(crop: ImageCrop): PartOfFrame | undefined {
  const { left, top, right, bottom } = crop;
  const [across, down] = [1 - left - right, 1 - top - bottom];
  if (across <= 0 || down <= 0) return undefined;
  const past = (edge: number, whole: number): number => Math.max(0, -edge) / whole;
  const part = {
    left: past(left, across),
    top: past(top, down),
    right: past(right, across),
    bottom: past(bottom, down),
  };
  return Object.values(part).some((share) => share > 0.0005) ? part : undefined;
}

/**
 * The part of a box a picture fills whose own frame stands inside that box.
 *
 * @param width  The box's width.
 * @param height The box's height.
 * @param inset  How far in from each side of the box the frame stands.
 * @param part   The part of the frame the picture fills; all of it when absent.
 * @returns The part of the box.
 */
export function partWithin(
  width: number,
  height: number,
  inset: number,
  part: PartOfFrame | undefined,
): PartOfFrame {
  const share = (free: number | undefined, whole: number): number =>
    (inset + (free ?? 0) * (whole - 2 * inset)) / whole;
  return {
    left: share(part?.left, width),
    top: share(part?.top, height),
    right: share(part?.right, width),
    bottom: share(part?.bottom, height),
  };
}
