// When a level of a list starts again (§17.9.11 `w:lvlRestart`, a .doc's LVLF.fNoRestart and
// ilvlRestartLim). The numbers expected are the ones Word for Mac printed for our probe num2
// (22.12), which holds these lists and these items; a .doc's are the same rule's.

import { describe, expect, it } from 'vitest';

import { buildDoc } from './fixtures/build-doc';
import { buildDocxFromBody } from './fixtures/build-docx';
import type { DocListLevel } from './fixtures/build-doc';
import type { FlowDoc } from '@/core/ir/flow';
import { OpcPackage } from '@/core/opc';
import { readDocx } from '@/word/docx-reader';
import { writeDocx } from '@/word/docx-writer';
import { readDoc } from '@/word/doc/doc-reader';

/** The markers of a document's items. */
const markers = (doc: FlowDoc): string =>
  doc.body
    .map((el) =>
      el.kind === 'paragraph'
        ? (el.paragraph.runs.find((run) => run.listMarker)?.text.trim() ?? '')
        : '?',
    )
    .join(' ');

const viaDocx = (doc: FlowDoc): { readonly again: string; readonly numberingXml: string } => {
  const { bytes } = writeDocx(doc);
  const part = OpcPackage.open(bytes).getPart('word/numbering.xml')!;
  return { again: markers(readDocx(bytes).doc), numberingXml: new TextDecoder().decode(part) };
};

const lvl = (i: number, text: string, restart?: number) =>
  `<w:lvl w:ilvl="${i}"><w:start w:val="1"/><w:numFmt w:val="decimal"/>` +
  (restart === undefined ? '' : `<w:lvlRestart w:val="${restart}"/>`) +
  `<w:lvlText w:val="${text}"/></w:lvl>`;
/** A list whose first `w:num` is 1, its second and third level saying when they start again. */
const list = (second?: number, third?: number) =>
  `<w:abstractNum w:abstractNumId="1">${lvl(0, '%1')}${lvl(1, '%1.%2', second)}${lvl(2, '%1.%2.%3', third)}</w:abstractNum>`;
const num = (id: number, overrides = '') =>
  `<w:num w:numId="${id}"><w:abstractNumId w:val="1"/>${overrides}</w:num>`;
const override = (i: number, what: string) =>
  `<w:lvlOverride w:ilvl="${i}">${what}</w:lvlOverride>`;

type Item = readonly [numId: number, ilvl: number];
const read = (lists: string, items: ReadonlyArray<Item>): FlowDoc =>
  readDocx(
    buildDocxFromBody(
      items
        .map(
          ([numId, ilvl]) =>
            `<w:p><w:pPr><w:numPr><w:ilvl w:val="${ilvl}"/><w:numId w:val="${numId}"/></w:numPr></w:pPr>` +
            '<w:r><w:t>item</w:t></w:r></w:p>',
        )
        .join(''),
      { numberingXml: lists },
    ),
  ).doc;

// The levels of the items of each walk, the first level 0.
const WALK = [0, 1, 2, 2, 1, 2, 0, 1, 2, 0, 2, 2];
const walk = (lists: string): FlowDoc =>
  read(
    lists + num(1),
    WALK.map((i) => [1, i]),
  );

// What the second and the third level say, and what Word numbers the walk.
const RULES: ReadonlyArray<
  readonly [what: string, second: number | undefined, third: number | undefined, word: string]
> = [
  [
    'nothing: after every level further out',
    undefined,
    undefined,
    '1 1.1 1.1.1 1.1.2 1.2 1.2.1 2 2.1 2.1.1 3 3.1.1 3.1.2',
  ],
  ['the second, 0: never', 0, undefined, '1 1.1 1.1.1 1.1.2 1.2 1.2.1 2 2.3 2.3.1 3 3.3.1 3.3.2'],
  ['the third, 0: never', undefined, 0, '1 1.1 1.1.1 1.1.2 1.2 1.2.3 2 2.1 2.1.4 3 3.1.5 3.1.6'],
  [
    'the third, 1: after the first level alone',
    undefined,
    1,
    '1 1.1 1.1.1 1.1.2 1.2 1.2.3 2 2.1 2.1.1 3 3.1.1 3.1.2',
  ],
  ['both', 0, 1, '1 1.1 1.1.1 1.1.2 1.2 1.2.3 2 2.3 2.3.1 3 3.3.1 3.3.2'],
];

describe('when a level of a list starts again', () => {
  for (const [what, second, third, word] of RULES) {
    it(what, () => {
      const doc = walk(list(second, third));
      expect(markers(doc)).toBe(word);
      expect(viaDocx(doc).again).toBe(word);
    });
  }

  it('goes by the definition, not by the level a num of it redefines', () => {
    const items: ReadonlyArray<Item> = [
      [1, 0],
      [1, 1],
      [1, 1],
      [2, 0],
      [2, 1],
      [2, 0],
      [2, 1],
      [1, 0],
      [1, 1],
    ];
    // The num says nothing of a level that counts on: it still does.
    const silent = list(0) + num(1) + num(2, override(1, lvl(1, 'K%1.%2')));
    expect(markers(read(silent, items))).toBe('1 1.1 1.2 2 K2.3 3 K3.4 4 4.5');
    // The num says that a level counts on that does not: it still starts again.
    const says = list() + num(1, override(1, lvl(1, 'H%1.%2', 0)));
    expect(
      markers(
        read(says, [
          [1, 0],
          [1, 1],
          [1, 1],
          [1, 0],
          [1, 1],
        ]),
      ),
    ).toBe('1 H1.1 H1.2 2 H2.1');
  });

  it('counts on from where a num of it starts the level', () => {
    const lists = list(0) + num(1) + num(2, override(1, '<w:startOverride w:val="5"/>'));
    const doc = read(lists, [
      [1, 0],
      [1, 1],
      [1, 1],
      [2, 0],
      [2, 1],
      [2, 1],
      [1, 0],
      [1, 1],
    ]);
    expect(markers(doc)).toBe('1 1.1 1.2 2 2.5 2.6 3 3.7');
    expect(viaDocx(doc).again).toBe(markers(doc));
  });

  it('takes a number past the levels further out for none', () => {
    // Word prints no number at all at such a level; ours differs on purpose.
    for (const third of [2, 3, 5]) expect(markers(walk(list(undefined, third)))).toBe(RULES[0]![3]);
  });

  it('reads a .doc’s LVLF.fNoRestart and ilvlRestartLim, and writes them to a .docx', () => {
    const dot = 0x2e;
    const levels = (second?: number, third?: number): ReadonlyArray<DocListLevel> => [
      { nfc: 0, xst: [0] },
      { nfc: 0, xst: [0, dot, 1], ...(second !== undefined ? { restartLim: second } : {}) },
      { nfc: 0, xst: [0, dot, 1, dot, 2], ...(third !== undefined ? { restartLim: third } : {}) },
    ];
    for (const [what, second, third, word] of RULES) {
      const { doc } = readDoc(
        buildDoc([{ text: 'a\r'.repeat(WALK.length), compressed: false }], {
          paraRuns: WALK.map((listIlvl) => ({ length: 2, listIlfo: 1, listIlvl })),
          lists: { lfos: [7], lstfs: [{ lsid: 7, levels: levels(second, third) }] },
        }),
      );
      expect(markers(doc), what).toBe(word);
      const { again, numberingXml } = viaDocx(doc);
      expect(again, what).toBe(word);
      // The levels the fixture leaves out repeat its last one.
      expect([...new Set(numberingXml.match(/<w:lvlRestart w:val="\d"\/>/g))], what).toEqual(
        [second, third]
          .filter((n) => n !== undefined)
          .map((n) => `<w:lvlRestart w:val="${String(n)}"/>`),
      );
    }
  });
});
