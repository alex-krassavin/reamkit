// A drawing that is a link (`a:hlinkClick` of its name, §21.1.2.3.5): what of the page a click follows.

import type { BodyElement, LinkTarget } from '@/core/document-model';
import type { PageItem, PageWindow } from '@/layout/page-doc';
import { forEachElement } from '@/core/ir/walk-flow';

/** Where a drawing leads, and what a reader who does not see it is told of it. */
export interface DrawingLink {
  readonly target: LinkTarget;
  readonly text: string;
}

/**
 * The link of a drawing.
 *
 * @param drawing The drawing; its own words tell of it where it has no other description.
 * @returns The link, or nothing for a drawing without one.
 */
export function drawingLink(drawing: {
  readonly link?: LinkTarget;
  readonly altText?: string;
  readonly text?: { readonly content: ReadonlyArray<BodyElement> };
}): { readonly link?: DrawingLink } {
  const { link: target, altText, text } = drawing;
  if (!target) return {};
  const words: Array<string> = [];
  forEachElement(text?.content ?? [], (el) => {
    if (el.kind === 'paragraph') words.push(el.paragraph.runs.map((run) => run.text).join(''));
  });
  return { link: { target, text: altText ?? words.join(' ').trim() } };
}

/**
 * A sink for the items of a drawing that is a link: the first of them carries it.
 * What draws nothing leads nowhere.
 *
 * @param sink Where the items go.
 * @param link The link, if any.
 * @param box  The drawing's box on the page.
 * @returns The sink to draw into.
 */
export function clickableSink(
  sink: Array<PageItem>,
  link: DrawingLink | undefined,
  box: PageWindow & { readonly turnDeg?: number },
): Array<PageItem> {
  if (!link) return sink;
  let area: PageItem['link'] = { ...link, box };
  const push = (...items: Array<PageItem>): number => {
    const [first, ...rest] = items;
    if (!first || !area) return sink.push(...items);
    const led = { ...first, link: area };
    area = undefined;
    return sink.push(led, ...rest);
  };
  return { push } as unknown as Array<PageItem>;
}
