// A slide of a deck as a section of its page, on the ground it has: in HTML the ground stands
// behind the words however far they go, and not over them as a drawing of its own.

import type { BodyElement, ShapeBlock } from '@/core/document-model/types';

/** A slide: what is on it, and its ground, if it states one. */
export interface Slide {
  readonly ground?: ShapeBlock;
  readonly content: ReadonlyArray<BodyElement>;
}

/** The slides of a deck's body: a paragraph that begins a page begins each but the first. */
export function slidesOf(body: ReadonlyArray<BodyElement>): ReadonlyArray<Slide> {
  const slides: Array<{ ground?: ShapeBlock; content: Array<BodyElement> }> = [{ content: [] }];
  for (const el of body) {
    if (el.kind === 'paragraph' && el.paragraph.properties.pageBreakBefore === true) {
      slides.push({ content: [] });
    }
    const slide = slides.at(-1)!;
    if (el.kind === 'shape' && el.shape.isSlideGround === true) slide.ground = el.shape;
    else slide.content.push(el);
  }
  return slides.filter(({ ground, content }) => ground !== undefined || content.length > 0);
}

/**
 * The style of a section with this ground. A colour fills it. Anything else is seen whole, and
 * where the section is higher than the slide, drawn as far down: its sides stay where the words
 * keep clear of them.
 *
 * @param ground The ground.
 * @param draw   Draws a shape as an `<svg>` that fills whatever it stands in.
 */
export function groundCss(ground: ShapeBlock, draw: (shape: ShapeBlock) => string): string {
  const { fill } = ground;
  if (fill.kind === 'none') return '';
  if (fill.kind === 'solid') {
    const { colorHex = 'FFFFFF', alpha = 1 } = fill;
    const seen =
      alpha < 1
        ? Math.round(alpha * 255)
            .toString(16)
            .padStart(2, '0')
        : '';
    return `background-color:#${colorHex}${seen}`;
  }
  // What says how the drawing fits its place in the page has no place here.
  const drawn = draw(ground)
    .replace(/ style="[^"]*"/u, '')
    .replace(/[%#<>"'&\n]/gu, (ch) => `%${ch.charCodeAt(0).toString(16).padStart(2, '0')}`);
  const slide = `${String(ground.width)}/${String(ground.height)}`;
  return `background:url('data:image/svg+xml,${drawn}') 0 0/100% 100%;aspect-ratio:${slide}`;
}
