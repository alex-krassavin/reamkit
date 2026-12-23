// A list of a list style: its definition holds no levels, only the style's name (§17.9.22
// `w:numStyleLink`), and the levels are with the definition that says it is the style's
// (§17.9.28 `w:styleLink`). The numbers expected are the ones Word for Mac printed for our
// probe num1 (22.12), which holds these definitions and these items.

import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import type { FlowDoc } from '@/core/ir/flow';
import { readDocx } from '@/word/docx-reader';
import { writeDocx } from '@/word/docx-writer';

const lvl = (i: number, text: string, fmt = 'decimal') =>
  `<w:lvl w:ilvl="${i}"><w:start w:val="1"/><w:numFmt w:val="${fmt}"/><w:lvlText w:val="${text}"/></w:lvl>`;
const levels = (c: string) => lvl(0, `${c}%1.`) + lvl(1, `${c}%1.%2.`);
const abstractNum = (id: number, inside: string) =>
  `<w:abstractNum w:abstractNumId="${id}">${inside}</w:abstractNum>`;
const base = (id: number, style: string | undefined, c: string) =>
  abstractNum(id, (style === undefined ? '' : `<w:styleLink w:val="${style}"/>`) + levels(c));
const link = (id: number, style: string, own = '') =>
  abstractNum(id, `<w:numStyleLink w:val="${style}"/>${own}`);
const num = (id: number, definition: number, overrides = '') =>
  `<w:num w:numId="${id}"><w:abstractNumId w:val="${definition}"/>${overrides}</w:num>`;
const startAt = (i: number, n: number) =>
  `<w:lvlOverride w:ilvl="${i}"><w:startOverride w:val="${n}"/></w:lvlOverride>`;
const redefined = (i: number, level: string) =>
  `<w:lvlOverride w:ilvl="${i}">${level}</w:lvlOverride>`;
const style = (id: string, numId?: number) =>
  `<w:style w:type="numbering" w:styleId="${id}"><w:name w:val="${id}"/>` +
  (numId === undefined ? '' : `<w:pPr><w:numPr><w:numId w:val="${numId}"/></w:numPr></w:pPr>`) +
  '</w:style>';

type Item = number | readonly [numId: number, ilvl: number];
interface ListCase {
  readonly lists: string;
  readonly styles?: string;
  readonly items: ReadonlyArray<Item>;
}

function read({ lists, styles, items }: ListCase): FlowDoc {
  const body = items
    .map((item) => (typeof item === 'number' ? ([item, 0] as const) : item))
    .map(
      ([numId, ilvl]) =>
        `<w:p><w:pPr><w:numPr><w:ilvl w:val="${ilvl}"/><w:numId w:val="${numId}"/></w:numPr></w:pPr>` +
        '<w:r><w:t>item</w:t></w:r></w:p>',
    )
    .join('');
  return readDocx(
    buildDocxFromBody(body, {
      numberingXml: lists,
      stylesXml: styles ?? '',
    }),
  ).doc;
}

/** The marker of each item, "" where it has none. */
const markers = (doc: FlowDoc): Array<string> =>
  doc.body.map((el) =>
    el.kind === 'paragraph'
      ? (el.paragraph.runs.find((run) => run.listMarker)?.text.trim() ?? '')
      : '?',
  );

const CASES: Record<string, ListCase & { readonly word: string }> = {
  'counts its nums on together, and apart from the style’s and from another definition of it': {
    lists:
      base(1, 'La', 'a') +
      link(2, 'La') +
      link(3, 'La') +
      num(1, 1) +
      num(2, 2) +
      num(3, 2) +
      num(4, 3),
    styles: style('La', 1),
    items: [2, 2, 3, 3, 4, 4, 1, 1, 2, 4],
    word: 'a1. a2. a3. a4. a1. a2. a1. a2. a5. a3.',
  },
  'starts again where a num of it says so': {
    lists: base(1, 'La', 'b') + link(2, 'La') + num(1, 1) + num(2, 2) + num(3, 2, startAt(0, 5)),
    styles: style('La', 1),
    items: [2, 2, 3, 3, 2],
    word: 'b1. b2. b5. b6. b7.',
  },
  'takes the level a num of it redefines': {
    lists:
      base(1, 'La', 'c') +
      link(2, 'La') +
      num(1, 1) +
      num(2, 2) +
      num(3, 2, redefined(0, lvl(0, 'C%1.', 'upperLetter'))),
    styles: style('La', 1),
    items: [2, 2, 3, 3, 2],
    word: 'c1. c2. CC. CD. c5.',
  },
  'takes nothing of what the style’s num redefines or starts': {
    lists:
      base(1, 'La', 'd') +
      link(2, 'La') +
      num(1, 1, redefined(0, lvl(0, 'D%1.', 'lowerRoman')) + startAt(1, 4)) +
      num(2, 2),
    styles: style('La', 1),
    items: [2, 2, [2, 1], [2, 1], 2],
    word: 'd1. d2. d2.1. d2.2. d3.',
  },
  'takes the levels of the style over any of its own': {
    lists: base(1, 'La', 'f') + link(2, 'La', levels('own')) + num(1, 1) + num(2, 2),
    styles: style('La', 1),
    items: [2, 2, [2, 1], 1],
    word: 'f1. f2. f2.1. f1.',
  },
  'needs no style in the document': {
    lists: base(1, 'La', 'g') + link(2, 'La') + num(2, 2),
    items: [2, 2, [2, 1]],
    word: 'g1. g2. g2.1.',
  },
  'goes by the definition that names the style, not by the one the style names': {
    lists: base(1, undefined, 'x') + base(2, 'La', 'y') + link(3, 'La') + num(1, 1) + num(2, 3),
    styles: style('La', 1),
    items: [2, 2, 1],
    word: 'y1. y2. x1.',
  },
};

describe('a list that links to a list style', () => {
  for (const [what, of] of Object.entries(CASES)) {
    it(what, () => {
      expect(markers(read(of)).join(' ')).toBe(of.word);
    });
  }

  it('has no numbers where no definition is the style’s', () => {
    // The style names a list, but one that only links on; and no style at all.
    const lists =
      base(1, 'La', 'k') +
      link(2, 'La') +
      link(3, 'Lb') +
      link(4, 'Lc') +
      num(1, 2) +
      num(2, 3) +
      num(3, 4);
    const styles = style('Lb', 1);
    expect(markers(read({ lists, styles, items: [2, 1, 2, 3] }))).toEqual(['', 'k1.', '', '']);
  });

  it('ends where the link leads back to itself', () => {
    const itself = (own: string) =>
      abstractNum(1, `<w:styleLink w:val="La"/><w:numStyleLink w:val="La"/>${own}`) + num(1, 1);
    const styles = style('La', 1);
    expect(markers(read({ lists: itself(''), styles, items: [1, 1] }))).toEqual(['', '']);
    expect(markers(read({ lists: itself(levels('s')), styles, items: [1, 1] }))).toEqual([
      's1.',
      's2.',
    ]);
  });

  it('keeps its numbers in a written .docx', () => {
    for (const [what, of] of Object.entries(CASES)) {
      const again = readDocx(writeDocx(read(of)).bytes).doc;
      expect(markers(again).join(' '), what).toBe(of.word);
    }
  });
});
