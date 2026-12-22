// The fields of a .ppt's text: a slide's number, the deck's date and its footer. The
// file keeps a "*" where each stands, and an atom after the text that says what it is.

import { describe, expect, it } from 'vitest';

import { buildPpt } from './fixtures/build-ppt';
import type { BuildPptOptions, PptBoxInput, PptSlideInput } from './fixtures/build-ppt';

import { Ream, createConverter } from '@/index';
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
    expect(slidesOf([date], { headersFooters: { mask: SHOWS.today } })).toEqual([[]]);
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

describe('a date that follows the day a .ppt is opened', () => {
  const US = { lang: 0x0409 };
  const now = new Date(Date.UTC(2007, 9, 12, 16, 28, 34));
  const today = (format: number): PptBoxInput => ({
    anchor,
    text: '*',
    fields: [{ type: DATE_TIME, at: 0, format }],
  });
  const deckOf = (dated: PptBoxInput, opts: BuildPptOptions = { languages: US }): Uint8Array =>
    buildPpt([{ boxes: [dated] }], opts);
  const shown = (deck: Uint8Array, day?: Date): Array<string> =>
    extractPptContent(deck, day).slides.flatMap((s) =>
      s.shapes.flatMap((sh) => sh.paragraphs ?? []).map((p) => paragraphText(p)),
    );

  it('is told from the day the caller gives, in the format of its number', () => {
    // The examples a:fld gives for datetime1 to datetime13 (§21.1.2.2.4).
    const told = [
      '10/12/2007',
      'Friday, October 12, 2007',
      '12 October 2007',
      'October 12, 2007',
      '12-Oct-07',
      'October 07',
      'Oct-07',
      '10/12/2007 4:28 PM',
      '10/12/2007 4:28:34 PM',
      '16:28',
      '16:28:34',
      '4:28 PM',
      '4:28:34 PM',
    ];
    expect(told.map((_, format) => shown(deckOf(today(format)), now)[0])).toEqual(told);
  });

  it('is left empty in a language whose formats are not known', () => {
    const british = { languages: { lang: 0x0809 } };
    expect(shown(deckOf(today(3), british), now)).toEqual(['']);
    expect(shown(deckOf(today(3), {}), now)).toEqual(['']);
    // A run states its own.
    const american = { ...today(3), langRuns: [{ length: 1, ...US }] };
    expect(shown(deckOf(american, british), now)).toEqual(['October 12, 2007']);
    // So is one that states a picture of the date.
    const pictured = { ...today(3), fields: [{ type: RTF_DATE_TIME, at: 0 }] };
    expect(shown(deckOf(pictured), now)).toEqual(['']);
  });

  it('is the date of the deck, and of its box, where the deck says so', () => {
    const headersFooters = { mask: SHOWS.date | SHOWS.today, dateFormat: 3 };
    const plain = { anchor, text: '*', fields: [{ type: GENERIC_DATE, at: 0 }] };
    const deck = buildPpt([{ masterIndex: 0, followMasterObjects: true }], {
      headersFooters,
      languages: US,
      masters: [{ colorScheme: SCHEME, boxes: [plain, { ...plain, placeholderId: DATE_BOX }] }],
    });
    expect(shown(deck, now)).toEqual(['October 12, 2007', 'October 12, 2007']);
    expect(shown(deck)).toEqual(['', '']);
  });

  it('is reported where it is left empty', async () => {
    const deck = deckOf({ ...today(3), text: '* is the day' });
    const dates = (losses: ReadonlyArray<{ readonly detail: string }>): number =>
      losses.filter((l) => l.detail.startsWith('a date that follows the day')).length;
    const text = (bytes: Uint8Array): string => new TextDecoder().decode(bytes);
    const ream = Ream.parse(deck);
    expect(dates(ream.losses)).toBe(1);
    const converter = createConverter();
    for (const to of ['md', 'html'] as const) {
      const undated = [await ream.convertWithReport(to), await converter.convert(deck, { to })];
      const dated = [
        await ream.convertWithReport(to, { now }),
        await converter.convert(deck, { to, now }),
      ];
      expect(undated.map((r) => dates(r.losses))).toEqual([1, 1]);
      expect(dated.map((r) => dates(r.losses))).toEqual([0, 0]);
      for (const r of undated) expect(text(r.bytes)).not.toContain('October');
      for (const r of dated) expect(text(r.bytes)).toContain('October 12, 2007 is the day');
    }
    // Alone in its box too, with the box's ground still drawn.
    expect(dates(Ream.parse(deckOf(today(3))).losses)).toBe(1);
    // A deck without such a date says nothing of one.
    expect(dates(Ream.parse(deckOf({ anchor, text: 'words' })).losses)).toBe(0);
  });
});
