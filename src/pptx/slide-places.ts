// The slides of a deck as the places its links jump to.

/** Where a click leads: outside by its URL, or to a slide by the bookmark it stands under. */
export interface LinkTarget {
  /** An external URL. */
  readonly href?: string;
  /** The bookmark of a slide of this deck. */
  readonly anchor?: string;
}

/**
 * Finds where an `a:hlinkClick` leads.
 *
 * @param relId  Its `r:id`, which an action may leave empty.
 * @param action Its `action`.
 * @returns The target, or `undefined` for a link that leads nowhere in a document.
 */
export type LinkResolver = (relId: string, action?: string) => LinkTarget | undefined;

/** A jump that names no slide but the way to one. */
export type SlideJump = 'first' | 'last' | 'next' | 'previous';

/**
 * The slides a document shows, in their order. It keeps the ones that something
 * leads to, so that only those get a bookmark, and a deck without jumps none.
 *
 * @typeParam TName What the deck's own links name a slide by.
 */
export class SlidePlaces<TName> {
  readonly #shown: ReadonlyArray<TName>;
  readonly #sought = new Set<number>();

  /** @param shown The names of the slides the document shows, the hidden ones not among them. */
  constructor(shown: ReadonlyArray<TName>) {
    this.#shown = shown;
  }

  /**
   * The way to a slide.
   *
   * @param slide The slide's name.
   * @returns Its bookmark, or `undefined` where the document does not show it.
   */
  to(slide: TName): LinkTarget | undefined {
    return this.#at(this.#shown.indexOf(slide));
  }

  /**
   * The way a jump leads from a slide.
   *
   * @param jump The jump.
   * @param from The place of the slide it stands on, the first 0.
   * @returns A slide's bookmark, or `undefined` before the first and after the last.
   */
  jump(jump: SlideJump, from: number): LinkTarget | undefined {
    const last = this.#shown.length - 1;
    return this.#at({ first: 0, last, next: from + 1, previous: from - 1 }[jump]);
  }

  /**
   * The bookmarks a slide begins with.
   *
   * @param index The slide's place among those shown, the first 0.
   * @returns Its own when some link leads to it, else none.
   */
  bookmarksOf(index: number): { readonly bookmarks?: ReadonlyArray<string> } {
    return this.#sought.has(index) ? { bookmarks: [bookmarkOf(index)] } : {};
  }

  #at(index: number): LinkTarget | undefined {
    if (index < 0 || index >= this.#shown.length) return undefined;
    this.#sought.add(index);
    return { anchor: bookmarkOf(index) };
  }
}

const bookmarkOf = (index: number): string => `slide${String(index + 1)}`;
