import type { BodyElement, ImageBlock, ShapeBlock } from '@/core/document-model';
import type { FlowDoc } from '@/core/ir/flow';
import type { Loss, ResourceId } from '@/core/ir';
import { FEATURES } from '@/core/ir';
import { isEmf } from '@/core/metafile/emf';
import { isWmf } from '@/core/metafile/wmf';
import { isKnownPreset } from '@/core/drawingml/preset-geometry';
import { buildStroke } from '@/core/drawingml/shape-render';
import { forEachElementInFlow } from '@/core/ir/walk-flow';

type Pictured = Pick<ImageBlock, 'resource' | 'colorChange' | 'flipH' | 'flipV'>;

/** Told of a picture that would have one of its colours changed (§20.1.8.16). */
export const KEPT_COLOUR = 'a photograph keeps the colour the file changes in it';

/** Tells of something a file asks of its drawings that is not drawn as asked, in plain words. */
export type TellUndrawn = (severity: Loss['severity'], feature: string, detail: string) => void;

/**
 * Tells each thing once, however many shapes ask for it.
 *
 * @param losses Where what is told is kept.
 * @param where  The place told with it.
 */
export const tellOnce =
  (losses: Array<Loss>, where?: string): TellUndrawn =>
  (severity, feature, detail) => {
    if (losses.some((loss) => loss.detail === detail)) return;
    losses.push({ severity, feature, detail, ...(where !== undefined ? { where } : {}) });
  };

/**
 * What of a document's shapes is not drawn as the file has it: an outline that
 * goes by a name §20.1.10.55 does not have is drawn as the box it fills, and the
 * shadow words cast where the shape has neither a fill nor a line is left out, as
 * are the effects Ream does not draw; a hatch, a gradient line and a line of
 * several are drawn in one colour and as one.
 *
 * @param flow The parsed document.
 * @returns One loss for each such name, effect and manner of drawing.
 */
export function shapeLosses(flow: FlowDoc): ReadonlyArray<Loss> {
  const names = new Set<string>();
  const losses: Array<Loss> = [];
  const tell = tellOnce(losses);
  const isMetafile = (id: ResourceId | undefined): boolean => {
    const bytes = id !== undefined ? flow.resources.get(id) : undefined;
    return bytes !== undefined && (isEmf(bytes) || isWmf(bytes));
  };
  const pictured = ({ resource, colorChange, flipH, flipV }: Pictured): void => {
    const isDrawing = isMetafile(resource);
    if (colorChange && resource !== undefined && !isDrawing) {
      tell('degraded', FEATURES.images, KEPT_COLOUR);
    }
    if (isDrawing && (flipH || flipV)) {
      tell('degraded', FEATURES.images, 'a mirrored EMF or WMF picture is drawn as it is');
    }
  };
  const seen = (element: BodyElement): void => {
    if (element.kind === 'image') pictured(element.image);
    if (element.kind === 'paragraph') {
      for (const run of element.paragraph.runs) if (run.inlineImage) pictured(run.inlineImage);
    }
    if (element.kind !== 'shape') return;
    const { shape } = element;
    const { behindPicture } = shape;
    if (shape.shadow && shape.fill.kind === 'none' && isMetafile(behindPicture?.resource)) {
      tell('dropped', FEATURES.images, 'the shadow of an EMF or WMF picture');
    }
    const { preset } = shape.geometry;
    if (preset !== undefined) names.add(preset);
    for (const effect of shape.undrawnEffects ?? []) {
      tell('dropped', FEATURES.shapes, `the ${effect} of a shape`);
    }
    if (wordsCastShadow(shape)) {
      const words = 'the shadow the words of a shape cast that has no fill and no line';
      tell('dropped', FEATURES.shapes, words);
    }
    if (shape.fill.ofPattern) {
      tell('degraded', FEATURES.shapes, 'a hatch in a shape is drawn as the tint it comes to');
    }
    const { line } = shape;
    const stroke = buildStroke(line);
    if (!line || line.alpha === 0 || !stroke) return;
    if (line.painted) {
      const detail = `a line painted with a ${line.painted} is drawn in one colour`;
      tell('degraded', FEATURES.shapes, detail);
    }
    if (line.compound && line.compound !== 'sng' && !stroke.compound) {
      tell('degraded', FEATURES.shapes, 'a broken line of several side by side is drawn as one');
    }
  };
  forEachElementInFlow(flow, seen);
  const unknown = [...names].filter((name) => !isKnownPreset(name));
  return [
    ...unknown.map((name) => ({
      severity: 'degraded' as const,
      feature: FEATURES.shapes,
      detail: `a shape named "${name}" is not one we know: it is drawn as its box`,
    })),
    ...losses,
  ];
}

/**
 * What of a shape a file written from the tree lacks, the tree having none of it or
 * only what it comes to.
 *
 * @param shape The shape.
 * @param tell  Told each thing.
 */
export function tellUnwritten(
  { geometry, undrawnEffects, fill, line }: ShapeBlock,
  tell: TellUndrawn,
): void {
  const { preset } = geometry;
  if (preset !== undefined && !isKnownPreset(preset)) {
    const detail = `a shape named "${preset}" is not one we know: it is written as its box`;
    tell('degraded', FEATURES.shapes, detail);
  }
  for (const effect of undrawnEffects ?? []) {
    tell('dropped', FEATURES.shapes, `the ${effect} of a shape`);
  }
  if (fill.ofPattern) {
    tell('degraded', FEATURES.shapes, 'a hatch in a shape is written as the tint it comes to');
  }
  if (line?.painted) {
    const detail = `a line painted with a ${line.painted} is written in one colour`;
    tell('degraded', FEATURES.shapes, detail);
  }
}

// §20.1.8.45 — with nothing else of the shape to be seen, its words cast the shadow.
function wordsCastShadow({ shadow, fill, line, text, children }: ShapeBlock): boolean {
  if (!shadow || shadow.alpha <= 0 || children !== undefined) return false;
  if (fill.kind !== 'none' || (line && buildStroke(line))) return false;
  return text?.content.some(hasWords) === true;
}

const hasWords = (element: BodyElement): boolean =>
  element.kind === 'paragraph' &&
  element.paragraph.runs.some((run) => 'text' in run && String(run.text).trim() !== '');
