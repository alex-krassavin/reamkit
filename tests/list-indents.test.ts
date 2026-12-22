// ECMA-376 Part 1 §17.9.22, §17.3.1.12 — the indents of a list paragraph, between
// its list level's, its styles' and its own. Every expected value is where Word for
// Mac set the number, the text and the second line of the same case, in modes 14
// and 15 alike (probes lni, lnj and lnm, 23.12).

import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import type { Paragraph } from '@/core/document-model';
import type { TextLineItem } from '@/layout/page-doc';
import { flowRenderOptions } from '@/core/converter/project';
import { FontRegistry } from '@/core/font';
import { layoutStyledDocument } from '@/layout/styled-layout';
import { readDocx } from '@/word/docx-reader';
import { writeDocx } from '@/word/docx-writer';

const ind = (attrs: string): string => `<w:ind ${attrs}/>`;
/** `list` is a shared list's id, or `#` for one of the case's own. */
const num = (list: string, level?: number): string =>
  `<w:numPr>${level === undefined ? '' : `<w:ilvl w:val="${level}"/>`}<w:numId w:val="${list}"/></w:numPr>`;
const OWN = num('#');
const NO_LIST = num('0');
const SECOND = '<w:numPr><w:ilvl w:val="1"/></w:numPr>';
/** A style's or a paragraph's own 36 pt and no first-line indent. */
const AT_36 = ind('w:left="720" w:firstLine="0"');

const level = (at: number, props: string): string =>
  `<w:lvl w:ilvl="${at}"><w:start w:val="1"/><w:numFmt w:val="decimal"/>` +
  `<w:lvlText w:val="%${at + 1}."/><w:pPr>${props}</w:pPr></w:lvl>`;
const HANGS = 'w:hanging="360"';
/** Lists of a shape of their own: further in, with a right indent, with none, with the left one alone. */
const FAR = '901';
const RIGHT = '902';
const BARE = '903';
const LEFT = '904';
const SHARED: Readonly<Record<string, string>> = {
  [FAR]: level(0, ind(`w:left="2880" ${HANGS}`)),
  [RIGHT]: level(0, ind(`w:left="1440" w:right="1440" ${HANGS}`)),
  [BARE]: level(0, ''),
  [LEFT]: level(0, ind('w:left="1440"')),
};

interface Case {
  readonly what: string;
  /** The paragraph's styles, the base first: what each states. */
  readonly styles: ReadonlyArray<string>;
  /** What the paragraph itself states. */
  readonly own?: string;
  /** Left, first-line and right indent in points. */
  readonly stands: readonly [number, number, number];
}

// The case's own list stands at 72 pt with 18 hanging, its second level at 108 pt.
const LISTED: ReadonlyArray<Case> = [
  { what: "the list's, where the style states none", styles: [OWN], stands: [72, -18, 0] },
  { what: "the style's own over its list's", styles: [OWN + AT_36], stands: [36, 0, 0] },
  {
    what: "a derived style's over its base's list",
    styles: [OWN, ind('w:left="720" w:hanging="200"')],
    stands: [36, -10, 0],
  },
  { what: "the list's over the base's own", styles: [AT_36, OWN], stands: [72, -18, 0] },
  { what: "the base's list and own", styles: [OWN + AT_36, ''], stands: [36, 0, 0] },
  { what: 'the list named again', styles: [OWN + AT_36, OWN], stands: [72, -18, 0] },
  { what: 'another list named', styles: [OWN + AT_36, num(FAR)], stands: [144, -18, 0] },
  { what: 'the left side alone', styles: [OWN + ind('w:left="720"')], stands: [36, -18, 0] },
  { what: 'the first line alone', styles: [OWN + ind('w:firstLine="200"')], stands: [72, 10, 0] },
  { what: 'the right side alone', styles: [OWN + ind('w:right="1440"')], stands: [72, -18, 72] },
  {
    what: "a right side over the level's",
    styles: [num(RIGHT) + ind('w:right="0"')],
    stands: [72, -18, 0],
  },
  {
    what: "a derived style's left side over its base's own",
    styles: [OWN + AT_36, ind('w:left="1000"')],
    stands: [50, 0, 0],
  },
  {
    what: 'a first line over the list, the list over the base',
    styles: [AT_36, OWN, ind('w:firstLine="300"')],
    stands: [72, 15, 0],
  },
  {
    what: "a left side beside the list, over the base's",
    styles: [AT_36, OWN + ind('w:left="1000"')],
    stands: [50, -18, 0],
  },
  {
    what: "the base's right side, where the level states none",
    styles: [ind('w:left="720" w:right="1440"'), OWN],
    stands: [72, -18, 72],
  },
  {
    what: "the base's, where the level states none at all",
    styles: [ind('w:left="720" w:firstLine="300"'), num(BARE)],
    stands: [36, 15, 0],
  },
  {
    what: "the base's first line beside the level's left side",
    styles: [ind('w:left="720" w:hanging="200"'), num(LEFT)],
    stands: [72, -10, 0],
  },
];

const OF_PARAGRAPH: ReadonlyArray<Case> = [
  { what: "a list over the style's own", styles: [AT_36], own: num('#', 0), stands: [72, -18, 0] },
  {
    what: "the style's list named again",
    styles: [OWN + AT_36],
    own: num('#', 0),
    stands: [72, -18, 0],
  },
  {
    what: 'another level of it',
    styles: [OWN + AT_36],
    own: num('#', 1),
    stands: [108, -18, 0],
  },
  { what: 'a level alone', styles: [OWN], own: SECOND, stands: [108, -18, 0] },
  {
    what: 'another list, with a right side',
    styles: [OWN + AT_36],
    own: num(RIGHT, 0),
    stands: [72, -18, 72],
  },
  {
    what: "a left side over the style's list",
    styles: [OWN],
    own: ind('w:left="720"'),
    stands: [36, -18, 0],
  },
  {
    what: "a first line over the style's list and own",
    styles: [OWN + AT_36],
    own: ind('w:firstLine="100"'),
    stands: [36, 5, 0],
  },
  {
    what: 'a list where a style above the base had taken it away',
    styles: [ind('w:left="720" w:firstLine="200"'), NO_LIST],
    own: num('#', 0),
    stands: [72, -18, 0],
  },
];

const TAKEN_AWAY: ReadonlyArray<Case> = [
  { what: 'by the paragraph', styles: [OWN], own: NO_LIST, stands: [0, 0, 0] },
  { what: "with the style's own", styles: [OWN + AT_36], own: NO_LIST, stands: [0, 0, 0] },
  { what: 'by a style', styles: [OWN + AT_36, NO_LIST], stands: [0, 0, 0] },
  {
    what: 'where there was none, the right side left',
    styles: [ind('w:left="720" w:firstLine="200" w:right="1440"')],
    own: NO_LIST,
    stands: [0, 0, 72],
  },
  {
    what: "with the style's right side left",
    styles: [OWN + ind('w:left="720" w:right="1440"')],
    own: NO_LIST,
    stands: [0, 0, 72],
  },
  {
    what: "the paragraph's own indent beside it",
    styles: [OWN + AT_36],
    own: NO_LIST + ind('w:left="500"'),
    stands: [25, 0, 0],
  },
  {
    what: "the style's own indent beside it",
    styles: [OWN + AT_36, NO_LIST + ind('w:left="500"')],
    stands: [25, 0, 0],
  },
  {
    what: "a derived style's first line after it",
    styles: [OWN + AT_36, NO_LIST, ind('w:firstLine="200"')],
    stands: [0, 10, 0],
  },
];

const LEVEL_ALONE: ReadonlyArray<Case> = [
  { what: "over the base's own", styles: [OWN + AT_36, SECOND], stands: [108, -18, 0] },
  { what: 'over a list and no indents', styles: [OWN, SECOND], stands: [108, -18, 0] },
  { what: 'over the list named again', styles: [OWN + AT_36, OWN, SECOND], stands: [108, -18, 0] },
  {
    what: 'over the indents of a style between',
    styles: [OWN, AT_36, SECOND],
    stands: [108, -18, 0],
  },
  {
    what: 'the right side of a style between, which the level leaves',
    styles: [OWN, ind('w:right="1440"'), SECOND],
    stands: [108, -18, 72],
  },
  {
    what: "a left side of the style's own over it",
    styles: [OWN + AT_36, SECOND + ind('w:left="1000"')],
    stands: [50, -18, 0],
  },
  { what: 'of the list named last', styles: [num(FAR), OWN, SECOND], stands: [108, -18, 0] },
  { what: "the paragraph's", styles: [OWN + AT_36], own: SECOND, stands: [108, -18, 0] },
  { what: 'with no list under it', styles: [AT_36, SECOND], stands: [36, 0, 0] },
];

const file = (cases: ReadonlyArray<Case>): Uint8Array => {
  const styleId = (at: number, i: number): string => `C${at}S${i}`;
  const ofCase = (at: number, xml: string): string => xml.replaceAll('"#"', `"${at + 1}"`);
  const styles = cases.flatMap((c, at) =>
    c.styles.map(
      (pPr, i) =>
        `<w:style w:type="paragraph" w:styleId="${styleId(at, i)}"><w:name w:val="${styleId(at, i)}"/>` +
        (i > 0 ? `<w:basedOn w:val="${styleId(at, i - 1)}"/>` : '') +
        `<w:pPr>${ofCase(at, pPr)}</w:pPr></w:style>`,
    ),
  );
  const lists: Array<readonly [string, string]> = [
    ...cases.map((_c, at): readonly [string, string] => [
      String(at + 1),
      level(0, ind(`w:left="1440" ${HANGS}`)) + level(1, ind(`w:left="2160" ${HANGS}`)),
    ]),
    ...Object.entries(SHARED),
  ];
  return buildDocxFromBody(
    cases
      .map(
        (c, at) =>
          `<w:p><w:pPr><w:pStyle w:val="${styleId(at, c.styles.length - 1)}"/>${ofCase(at, c.own ?? '')}</w:pPr>` +
          `<w:r><w:t>case ${at}</w:t></w:r></w:p>`,
      )
      .join(''),
    {
      stylesXml: styles.join(''),
      numberingXml:
        lists
          .map(([id, levels]) => `<w:abstractNum w:abstractNumId="${id}">${levels}</w:abstractNum>`)
          .join('') +
        lists
          .map(([id]) => `<w:num w:numId="${id}"><w:abstractNumId w:val="${id}"/></w:num>`)
          .join(''),
    },
  );
};

const indentsOf = (docx: Uint8Array): Array<Array<number | undefined>> =>
  readDocx(docx)
    .doc.body.filter((el) => el.kind === 'paragraph')
    .map((el: { readonly paragraph: Paragraph }) => {
      const p = el.paragraph.properties;
      return [p.indentLeft, p.indentFirstLine, p.indentRight];
    });

describe.each([
  ['a list a style names', LISTED],
  ['a list or an indent the paragraph states', OF_PARAGRAPH],
  ['a list taken away (numId 0)', TAKEN_AWAY],
  ['a style that names a level and no list', LEVEL_ALONE],
])('the indents of %s', (_what, cases) => {
  const read = indentsOf(file(cases));
  it.each(cases.map((c, at) => [c.what, at] as const))('%s', (_case, at) => {
    expect(read[at]).toEqual([...cases[at]!.stands]);
  });

  it('come back from a written .docx', () => {
    expect(indentsOf(writeDocx(readDocx(file(cases)).doc).bytes)).toEqual(
      cases.map((c) => [...c.stands]),
    );
  });
});

it("gives a paragraph of no style the default style's list", () => {
  const docx = buildDocxFromBody('<w:p><w:r><w:t>plain</w:t></w:r></w:p>', {
    stylesXml:
      '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/>' +
      `<w:pPr>${num(FAR)}</w:pPr></w:style>`,
    numberingXml:
      `<w:abstractNum w:abstractNumId="${FAR}">${SHARED[FAR]}</w:abstractNum>` +
      `<w:num w:numId="${FAR}"><w:abstractNumId w:val="${FAR}"/></w:num>`,
  });
  expect(indentsOf(docx)).toEqual([[144, -18, 0]]);
});

describe('a list number at an indent past the margin', () => {
  // The text area is 468 pt wide. Word sets "5." of an item 500 pt in whole, on
  // the line of its text, and gives an empty item off the paper one line (probe
  // lnk f and a); cut like a word too wide, the number came one character a line.
  const lines = (left: number, text: string): Array<string> => {
    const { doc } = readDocx(
      buildDocxFromBody(
        `<w:p><w:pPr>${num('1', 0)}${ind(`w:left="${left}" ${HANGS}`)}</w:pPr>` +
          (text === '' ? '' : `<w:r><w:t>${text}</w:t></w:r>`) +
          '</w:p>',
        {
          numberingXml:
            `<w:abstractNum w:abstractNumId="1">${level(0, '')}</w:abstractNum>` +
            '<w:num w:numId="1"><w:abstractNumId w:val="1"/></w:num>',
        },
      ),
    );
    const { pages } = layoutStyledDocument(doc.body, {
      ...flowRenderOptions(doc),
      registry: FontRegistry.fromBytes({
        regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
      }),
      layoutProfile: 'word',
    });
    const byBaseline = new Map<number, string>();
    for (const item of pages.flatMap((p) => p.commands)) {
      if (item.type !== 'line') continue;
      const { line, baselineY }: TextLineItem = item;
      const words = line.tokens.map((tok) => (tok.kind === 'text' ? tok.text : '')).join('');
      byBaseline.set(baselineY, (byBaseline.get(baselineY) ?? '') + words);
    }
    return [...byBaseline.values()].map((l) => l.trim());
  };

  it('is not cut', () => {
    expect(lines(10000, 'ab')[0]).toMatch(/^1\./u);
    expect(lines(13260, '')).toEqual(['1.']);
  });
});
