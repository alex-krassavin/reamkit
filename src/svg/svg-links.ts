// The links of a page of SVG: what of it a click follows, and where a jump arrives.
//
// They lie over all the page draws. A link round the letters alone is out of reach: a click falls
// between their strokes, or on the unseen text that is laid over a line to be found and copied.

import type { LaidOutDocument, LaidOutPage, LinkArea } from '@/layout/page-doc';
import { sanitizeHref } from '@/core/links';
import { drawingLinks, lineLinkAreas } from '@/layout/line-links';
import { escapeXml, fmt, windowSvg } from '@/svg/svg-text';

/** A bookmark's id, as the HTML writer names one. */
const idOf = (name: string): string => `bm-${encodeURIComponent(name)}`;

/** The links of a document's pages, and the bookmarks they lead to. */
export class SvgLinks {
  private readonly followed = new Set<string>();

  constructor(private readonly bookmarks: LaidOutDocument['bookmarks']) {}

  /**
   * The links of a page. A browser gives a click to the last of what lies over each other,
   * so a drawing's come first and the words' own over them, as in a PDF.
   *
   * @param page The page.
   * @returns An `<a>` for each, in the page's own frame.
   */
  onPage({ commands }: LaidOutPage): ReadonlyArray<string> {
    const drawings = commands.flatMap(drawingLinks);
    const words = commands.flatMap((item) => (item.type === 'line' ? lineLinkAreas(item) : []));
    return [...drawings, ...words].flatMap((area) => this.area(area));
  }

  /**
   * Where the links seen so far arrive on a page, for a browser to bring into view.
   *
   * @param pageIdx The page, the first 0.
   * @param page    The page itself.
   * @returns An element with the bookmark's id for each, in the page's own frame.
   */
  arrivals(pageIdx: number, page: LaidOutPage): ReadonlyArray<string> {
    return [...this.followed].flatMap((name) => {
      const at = this.bookmarks?.get(name);
      if (at?.pageIdx !== pageIdx) return [];
      const y = fmt(page.height - at.yTopPt);
      return `<rect id="${idOf(name)}" x="0" y="${y}" width="${fmt(page.width)}" height="1" fill="none"/>`;
    });
  }

  private area({ target: { href, anchor }, text, box }: LinkArea): ReadonlyArray<string> {
    // Documents are untrusted: an address passes the allowlist (core/links), as in every writer.
    let to = href === undefined ? undefined : sanitizeHref(href);
    if (to === undefined && anchor !== undefined && this.bookmarks?.has(anchor) === true) {
      this.followed.add(anchor);
      to = `#${idOf(anchor)}`;
    }
    if (to === undefined) return [];
    const label = escapeXml(text !== '' ? text : to);
    return [
      `<a href="${escapeXml(to)}" aria-label="${label}" fill="none" pointer-events="all">` +
        `${windowSvg(box)}</a>`,
    ];
  }
}
