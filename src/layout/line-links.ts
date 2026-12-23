// The links of a page's words: what of the page a click on each follows, for every writer that
// lays an area over the page (the PDF's annotations, the SVG's <a>).

import type { LinkTarget } from '@/core/document-model';
import type { Loss } from '@/core/ir';
import type { LaidOutPage, Line, LinkArea, PageItem, TextLineItem } from '@/layout/page-doc';
import { FEATURES, pt } from '@/core/ir';
import { REFUSED_LINK, sanitizeHref } from '@/core/links';
import { clipBounds, lineBand } from '@/layout/page-doc';
import {
  computeJustifyExtra,
  lineReorders,
  lineVisualOrder,
  tokenPlaces,
} from '@/layout/line-paint';

/** The words of a line that lead to one place, and how far along the line they stand. */
interface LineLink {
  readonly target: LinkTarget;
  /** The place in the line, as it is written, of the first of its tokens. */
  readonly at: number;
  readonly text: string;
  /** Its left and right ends, right of the line's origin. */
  readonly x0: number;
  readonly x1: number;
}

/**
 * The links of a line in the order they are written. Neighbours on the page that lead to
 * one place are one link: on a line set from the right it is the stretch that is drawn,
 * while its text is what was written, in the order it was written.
 */
function lineLinks(line: Line): ReadonlyArray<LineLink> {
  const places = tokenPlaces(line);
  const extraPerSpace = computeJustifyExtra(line);
  const order = lineReorders(line) ? lineVisualOrder(line) : [...line.tokens.keys()];
  const links: Array<LineLink> = [];
  let pieces: Array<{ readonly at: number; readonly text: string }> = [];
  let open: { readonly target: LinkTarget; readonly x0: number; x1: number } | undefined;
  const close = (): void => {
    if (!open) return;
    pieces.sort((a, b) => a.at - b.at);
    const text = pieces
      .map((piece) => piece.text)
      .join('')
      .trim();
    links.push({ ...open, at: pieces[0]!.at, text });
    open = undefined;
    pieces = [];
  };
  for (const at of order) {
    const tok = line.tokens[at]!;
    const { href, anchor } = tok.kind === 'text' ? tok : {};
    if (open && (open.target.href !== href || open.target.anchor !== anchor)) close();
    if (tok.kind !== 'text' || (href === undefined && anchor === undefined)) continue;
    const x0 = places[at]!;
    const x1 = x0 + tok.widthPt + (tok.isSpace ? extraPerSpace : 0);
    const target = {
      ...(href !== undefined ? { href } : {}),
      ...(anchor !== undefined ? { anchor } : {}),
    };
    open ??= { target, x0, x1 };
    open.x1 = x1;
    pieces.push({ at, text: tok.text });
  }
  close();
  return links.sort((a, b) => a.at - b.at);
}

/**
 * What of the page a drawing's own link is followed from. A page shows a part of a sheet's
 * drawing at times, and only that is clicked.
 *
 * @param item Any item of a page.
 * @returns Its link, or none.
 */
export function drawingLinks({ link, window }: PageItem): ReadonlyArray<LinkArea> {
  if (!link || !window) return link ? [link] : [];
  const box = clipBounds(link.box);
  const seen = clipBounds(window);
  const [x0, y0] = [Math.max(box.x0, seen.x0), Math.max(box.y0, seen.y0)];
  const [x1, y1] = [Math.min(box.x1, seen.x1), Math.min(box.y1, seen.y1)];
  if (x1 <= x0 || y1 <= y0) return [];
  return [{ ...link, box: { x: pt(x0), y: pt(y0), width: pt(x1 - x0), height: pt(y1 - y0) } }];
}

/**
 * What of the page the links in a line's words are followed from: a box as high as the
 * line's (see `lineBand`), for each stretch of words with a link. A turned line's boxes turn with it. A
 * line set along a path has none.
 *
 * @param item The line, as the layout placed it.
 * @returns The areas in the order the links are written, their targets as the file has them.
 */
export function lineLinkAreas(item: TextLineItem): ReadonlyArray<LinkArea> {
  const { line, originX, baselineY, rotationDeg = 0, warp } = item;
  if (warp) return [];
  const { above: ascent, below: descent } = lineBand(line);
  // About the line's own origin, and up the page is against the box's downward axis.
  const turn = (rotationDeg * Math.PI) / 180;
  const [cos, sin] = [Math.cos(turn), Math.sin(turn)];
  return lineLinks(line).map(({ target, text, x0, x1 }) => {
    const [width, height] = [x1 - x0, ascent + descent];
    const [along, down] = [(x0 + x1) / 2, (descent - ascent) / 2];
    const cx = originX + along * cos + down * sin;
    const cy = baselineY - along * sin + down * cos;
    return {
      target,
      text,
      box: {
        x: pt(cx - width / 2),
        y: pt(cy - height / 2),
        width: pt(width),
        height: pt(height),
        ...(rotationDeg !== 0 ? { turnDeg: rotationDeg } : {}),
      },
    };
  });
}

/** Where the links of an item lead, as the file has it. */
const targetsOf = (item: PageItem): ReadonlyArray<LinkTarget> => [
  ...(item.link ? [item.link.target] : []),
  ...(item.type === 'line' ? item.line.tokens.flatMap((t) => (t.kind === 'text' ? [t] : [])) : []),
];

/**
 * What is told of the links no reader is led by, their address outside the allowlist (see
 * {@link sanitizeHref}): once for all of a document, as the HTML writer says it.
 *
 * @param pages The laid-out pages.
 * @returns The loss, or nothing where every address may be followed.
 */
export function refusedLinks(pages: ReadonlyArray<LaidOutPage>): ReadonlyArray<Loss> {
  const isRefused = ({ href, anchor }: LinkTarget): boolean =>
    href !== undefined && anchor === undefined && sanitizeHref(href) === undefined;
  if (!pages.some(({ commands }) => commands.some((c) => targetsOf(c).some(isRefused)))) return [];
  return [{ severity: 'degraded', feature: FEATURES.hyperlinks, detail: REFUSED_LINK }];
}
