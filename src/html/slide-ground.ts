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

/**
 * Whether a ground can be told from a white page: what stands on such a slide keeps its
 * distance from the left, clear of what the ground has there. On a white one all begins at
 * the edge, and reads as text does.
 */
export function standsOut(ground: ShapeBlock | undefined): boolean {
  if (!ground || ground.fill.kind === 'none') return false;
  return ground.fill.kind !== 'solid' || (ground.fill.colorHex ?? 'FFFFFF') !== 'FFFFFF';
}

/**
 * How far from the left of its slide a block stands, as a share of the slide's width: no
 * farther than leaves it room on the right.
 */
export function leftShare(el: BodyElement, slidePt: number): number {
  if (el.kind === 'paragraph') return 0;
  const at = acrossOf(el);
  if (at.fromPt === undefined || slidePt <= 0) return 0;
  const angle = ((at.turn60k ?? 0) / 60_000) * (Math.PI / 180);
  // A turned one reaches over another width than its own, about the same middle.
  const reachPt =
    Math.abs(at.widePt * Math.cos(angle)) + Math.abs((at.highPt ?? 0) * Math.sin(angle));
  const leftPt = Math.min(at.fromPt + (at.widePt - reachPt) / 2, slidePt - reachPt);
  return Math.max(0, leftPt / slidePt);
}

interface Across {
  readonly fromPt: number | undefined;
  readonly widePt: number;
  readonly highPt?: number;
  readonly turn60k?: number | undefined;
}

function acrossOf(el: Exclude<BodyElement, { readonly kind: 'paragraph' }>): Across {
  switch (el.kind) {
    case 'table': {
      const { properties, grid } = el.table;
      return {
        fromPt: properties.float?.posH?.offsetPt,
        widePt: grid.reduce<number>((sum, w) => sum + w, 0),
      };
    }
    case 'chart':
      return { fromPt: el.chart.float?.posH?.offsetPt, widePt: el.chart.width };
    default: {
      const block = el.kind === 'image' ? el.image : el.shape;
      const turn60k = el.kind === 'image' ? el.image.rotation60k : el.shape.transform?.rotation60k;
      const fromPt = block.float?.posH?.offsetPt;
      return { fromPt, widePt: block.width, highPt: block.height, turn60k };
    }
  }
}
