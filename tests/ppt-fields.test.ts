// The fields of a .ppt's text: a slide's number, the deck's date and its footer. The
// file keeps a "*" where each stands, and an atom after the text that says what it is.

import { describe, expect, it } from 'vitest';

import { buildPpt } from './fixtures/build-ppt';
import type { BuildPptOptions, PptBoxInput, PptSlideInput } from './fixtures/build-ppt';

import { extractPptContent, paragraphText } from '@/pptx/ppt/ppt-text';

const SLIDE_NUMBER = 0x0fd8;
const DATE_TIME = 0x0ff7;
const GENERIC_DATE = 0x0ff8;
const HEADER = 0x0ff9;
const FOOTER = 0x0ffa;
const RTF_DATE_TIME = 0x1015;
const DATE_BOX = 7;
const NUMBER_BOX = 8;
const SCHEME = ['FFFFFF', '40458C', '000000', '000000', '000000', '000000', '000000', '000000'];
// §2.4.15.2 — the flags of the deck's headers and footers.
const SHOWS = { date: 0x01, today: 0x02, stated: 0x04, number: 0x08, footer: 0x20 };

const anchor = { x: 500, y: 500, w: 150, h: 30 };
const box = (text: string, ...fields: ReadonlyArray<readonly [number, number]>): PptBoxInput => ({
  anchor,
  text,
  fields: fields.map(([type, at]) => ({ type, at })),
});

// The words on each slide of a deck whose master has these boxes.
function slidesOf(
  boxes: ReadonlyArray<PptBoxInput>,
  opts: Omit<BuildPptOptions, 'masters'> = {},
  slides: ReadonlyArray<PptSlideInput> = [{}],
): Array<Array<string>> {
  const deck = buildPpt(
    slides.map((s) => ({ masterIndex: 0, followMasterObjects: true, ...s })),
    { ...opts, masters: [{ colorScheme: SCHEME, boxes }] },
  );
  return extractPptContent(deck).slides.map((s) =>
    s.shapes.flatMap((sh) => sh.paragraphs ?? []).map((p) => paragraphText(p)),
  );
}

describe('a field in the text of a .ppt', () => {
  it('shows the number of each slide, from the first the deck states', () => {
    const page = box('Page *', [SLIDE_NUMBER, 5]);
    expect(slidesOf([page], {}, [{}, {}])).toEqual([['Page 1'], ['Page 2']]);
    expect(slidesOf([page], { firstSlideNumber: 7 }, [{}, {}])).toEqual([['Page 7'], ['Page 8']]);
  });

  it('shows the date and the footer the deck states', () => {
    const headersFooters = {
      mask: SHOWS.stated | SHOWS.footer,
      userDate: '26 August 2004',
      footer: 'Signed',
    };
    const both = box('*: *', [GENERIC_DATE, 0], [FOOTER, 3]);
    expect(slidesOf([both], { headersFooters })).toEqual([['26 August 2004: Signed']]);
  });

  it('leaves the day the file is opened empty, as it is not in the file', () => {
    const headersFooters = { mask: SHOWS.date | SHOWS.today, userDate: '26 August 2004' };
    const dates = box(
      'a*b*c*d*e',
      [DATE_TIME, 1],
      [RTF_DATE_TIME, 3],
      [GENERIC_DATE, 5],
      [HEADER, 7],
    );
    expect(slidesOf([dates], { headersFooters })).toEqual([['abcde']]);
  });

  it('is told from an asterisk by its atom', () => {
    const stars = box('* 6 nsec*\r*', [SLIDE_NUMBER, 0]);
    expect(slidesOf([stars])).toEqual([['1 6 nsec*', '*']]);
  });

  it('is read on a slide itself', () => {
    const own: PptSlideInput = { boxes: [box('Slide *', [SLIDE_NUMBER, 6])] };
    expect(slidesOf([], {}, [{}, own])).toEqual([[], ['Slide 2']]);
  });
});

describe('the number, date and footer boxes of a master', () => {
  const page = { ...box('Page *', [SLIDE_NUMBER, 5]), placeholderId: NUMBER_BOX };

  it('keep the words round their field', () => {
    expect(slidesOf([page], { headersFooters: { mask: SHOWS.number } })).toEqual([['Page 1']]);
  });

  it('stand in the colour of the scheme where they state none', () => {
    const deck = buildPpt([{ masterIndex: 0, followMasterObjects: true }], {
      headersFooters: { mask: SHOWS.number },
      masters: [{ colorScheme: SCHEME, boxes: [page] }],
    });
    const [shape] = extractPptContent(deck).slides[0]!.shapes;
    expect(shape?.paragraphs?.[0]?.runs[0]).toMatchObject({ text: 'Page 1', colorHex: '40458C' });
  });

  it('are drawn only where the deck shows them', () => {
    expect(slidesOf([page], { headersFooters: { mask: SHOWS.footer } })).toEqual([[]]);
    const date = { ...box('*', [GENERIC_DATE, 0]), placeholderId: DATE_BOX };
    const mask = SHOWS.date | SHOWS.today;
    expect(slidesOf([date], { headersFooters: { mask } })).toEqual([[]]);
  });

  it('stay off a title slide when the deck says so, where a plain box does not', () => {
    const boxes = [page, box('*', [SLIDE_NUMBER, 0])];
    const slides = [{ layout: 0 }, { layout: 1 }];
    const headersFooters = { mask: SHOWS.number };
    expect(slidesOf(boxes, { headersFooters, omitOnTitleSlide: true }, slides)).toEqual([
      ['1'],
      ['Page 2', '2'],
    ]);
    expect(slidesOf(boxes, { headersFooters }, slides)).toEqual([
      ['Page 1', '1'],
      ['Page 2', '2'],
    ]);
  });
});
