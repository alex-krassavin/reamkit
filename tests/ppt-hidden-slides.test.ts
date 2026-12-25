// The slides a .ppt hides: [MS-PPT] §2.6.6 SlideShowSlideInfoAtom, its fHidden. They
// were pages like the rest; a .pptx leaves its own out (`p:sld @show="0"`), as
// PowerPoint does in what it prints and exports.

import { describe, expect, it } from 'vitest';

import { ARIMO } from './fixtures/arimo';
import { buildPpt } from './fixtures/build-ppt';
import type { PptSlideInput } from './fixtures/build-ppt';
import { Ream, createConverter } from '@/index';
import { extractPptContent, paragraphText } from '@/pptx/ppt/ppt-text';

const HIDDEN = { showFlags: 0x04 };
const anchor = { x: 50, y: 50, w: 300, h: 30 };
const slide = (text: string, more: PptSlideInput = {}): PptSlideInput => ({
  boxes: [{ anchor, text, fields: [{ type: 0x0fd8, at: text.indexOf('*') }] }],
  ...more,
});
const wordsOf = (deck: Uint8Array): ReadonlyArray<string> =>
  extractPptContent(deck).slides.map((s) =>
    s.shapes
      .flatMap((sh) => sh.paragraphs ?? [])
      .map(paragraphText)
      .join(),
  );

describe('a hidden slide of a .ppt', () => {
  it('is not a page, and counts in the numbers of the slides after it', () => {
    const slides = [slide('a*'), slide('b*', HIDDEN), slide('c*')];
    expect(wordsOf(buildPpt(slides))).toEqual(['a1', 'c3']);
    expect(wordsOf(buildPpt(slides, { firstSlideNumber: 7 }))).toEqual(['a7', 'c9']);
  });

  it('is told of', async () => {
    const { losses } = await createConverter().convert(
      buildPpt([slide('a*'), slide('b*', HIDDEN), slide('c*', HIDDEN)]),
      { to: 'pdf', fonts: ARIMO },
    );
    expect(losses).toContainEqual(expect.objectContaining({ detail: '2 hidden slide(s) omitted' }));
  });

  it('keeps its outline from the slide after it', () => {
    const outlined = (text: string, more: PptSlideInput = {}): PptSlideInput => ({
      outlineTexts: [{ textType: 1, text }],
      boxes: [{ anchor, outlineRef: 0 }],
      ...more,
    });
    expect(wordsOf(buildPpt([outlined('one', HIDDEN), outlined('two')]))).toEqual(['two']);
  });

  it('is passed over by a jump to the next slide', () => {
    const jump = {
      boxes: [{ anchor, text: 'go', links: [{ from: 0, to: 2, action: 3, jump: 1 }] }],
    };
    const { body } = Ream.parse(buildPpt([jump, slide('b*', HIDDEN), slide('c*')])).flow;
    const links = body.flatMap((el) =>
      el.kind === 'shape'
        ? (el.shape.text?.content ?? []).flatMap((p) =>
            p.kind === 'paragraph' ? p.paragraph.runs.flatMap((run) => run.anchor ?? []) : [],
          )
        : [],
    );
    const marked = body.flatMap((el) =>
      el.kind === 'paragraph' ? (el.paragraph.bookmarks ?? []) : [],
    );
    expect(links).toEqual(marked);
    expect(marked).toHaveLength(1);
  });

  it('leaves no page of its words where all are hidden', () => {
    expect(wordsOf(buildPpt([slide('a*', HIDDEN), slide('b*', HIDDEN)]))).toEqual([]);
  });

  it('is told from one that waits for a click, or has no such record', () => {
    const slides = [
      slide('a*', { showFlags: 0x01 }),
      slide('b*', { showFlags: 0x02 }),
      slide('c*'),
    ];
    expect(wordsOf(buildPpt(slides))).toEqual(['a1', 'b2', 'c3']);
  });
});
