import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildDoc } from './fixtures/build-doc';
import { buildDocxFromBody } from './fixtures/build-docx';
import type { FrameProperties } from '@/core/document-model';
import type { FlowDoc } from '@/core/ir/flow';
import type { LayoutProfile } from '@/layout/styled-layout';
import { flowRenderOptions } from '@/core/converter/project';
import { Ream } from '@/core/converter/ream';
import { FontRegistry } from '@/core/font';
import { pt } from '@/core/ir';
import { isTextFrame } from '@/core/style-cascade/text-frame';
import { withFramedTables } from '@/layout/framed-tables';
import { layoutStyledDocument } from '@/layout/styled-layout';

// §17.3.1.11 `w:framePr` on the paragraphs of a table, and what makes a frame of
// any paragraph. The places are those of Word for Mac's own print of our probes
// tfr, tfs, tfu, tfv, tfw, tey and tez, and of LibreOffice's of the same files
// (23.12): a page of 450 by 420 pt, its text 36 to 414 across and from 36 down,
// tables of two columns of 60 pt with rules of half a point. Here every line is
// 20 pt high to the point, so the lines' baselines stand at 52, 72, 92 …

const FONTS = {
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
};
const LINE = '<w:spacing w:before="0" w:after="0" w:line="400" w:lineRule="exact"/>';
const frame = (attrs: string): string => `<w:framePr ${attrs}/>`;
const p = (text: string, pPr = '', jc = ''): string =>
  `<w:p><w:pPr>${pPr}${LINE}${jc}</w:pPr><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;

const MARGINS =
  '<w:tblCellMar><w:left w:w="108" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar>';
interface TableHow {
  readonly tblPr?: string;
  readonly ind?: string;
  readonly margins?: boolean;
  /** Of each cell, by row. */
  readonly tcPr?: ReadonlyArray<ReadonlyArray<string>>;
}
/** A table of the cells' words and what their paragraphs state, by row. */
const table = (
  rows: ReadonlyArray<ReadonlyArray<readonly [string, string?]>>,
  { tblPr = '', ind = '', margins = false, tcPr }: TableHow = {},
): string =>
  `<w:tbl><w:tblPr>${tblPr}<w:tblW w:w="2400" w:type="dxa"/>${ind}<w:tblBorders>` +
  ['top', 'left', 'bottom', 'right', 'insideH', 'insideV']
    .map((s) => `<w:${s} w:val="single" w:sz="4" w:space="0" w:color="auto"/>`)
    .join('') +
  `</w:tblBorders><w:tblLayout w:type="fixed"/>${margins ? MARGINS : ''}</w:tblPr>` +
  '<w:tblGrid><w:gridCol w:w="1200"/><w:gridCol w:w="1200"/></w:tblGrid>' +
  rows
    .map(
      (cells, r) =>
        `<w:tr>${cells
          .map(
            ([text, pPr], c) =>
              `<w:tc><w:tcPr><w:tcW w:w="1200" w:type="dxa"/>${tcPr?.[r]?.[c] ?? ''}</w:tcPr>${p(text, pPr)}</w:tc>`,
          )
          .join('')}</w:tr>`,
    )
    .join('') +
  '</w:tbl>';
/** Two rows of two cells, `c1` to `c4`, each stating the same. */
const all = (pPr: string, how?: TableHow): string =>
  table(
    [
      [
        ['c1', pPr],
        ['c2', pPr],
      ],
      [
        ['c3', pPr],
        ['c4', pPr],
      ],
    ],
    how,
  );
const words = (jc = ''): string => p(Array.from({ length: 200 }, () => 'i').join(' '), '', jc);

const sectionOf = (columnPt: number, columns = ''): string =>
  '<w:pgSz w:w="9000" w:h="8400"/><w:pgMar w:top="720" w:bottom="720" w:left="720" ' +
  `w:right="${String(8280 - columnPt * 20)}" w:header="200" w:footer="200" w:gutter="0"/>${columns}`;
const SECTION = sectionOf(378);
interface How {
  readonly mode?: number;
  /** How wide the text is; to the right margin unless stated. */
  readonly column?: number;
  /** The section's `w:cols`. */
  readonly columns?: string;
  readonly profile?: LayoutProfile;
  readonly stylesXml?: string;
  readonly header?: string;
}
interface Placed {
  readonly text: string;
  readonly x: number;
  readonly end: number;
  readonly y: number;
}
const lay = (flow: FlowDoc, profile: LayoutProfile): ReadonlyArray<ReadonlyArray<Placed>> =>
  layoutStyledDocument(flow.body, {
    registry: FontRegistry.fromBytes(FONTS),
    ...flowRenderOptions(flow),
    layoutProfile: profile,
  }).pages.map((page) =>
    page.commands.flatMap((c) =>
      c.type === 'line'
        ? [
            {
              text: c.line.tokens.map((t) => (t.kind === 'text' ? t.text : '')).join(''),
              x: c.originX,
              end: c.originX + c.line.contentWidthPt,
              y: c.baselineY,
            },
          ]
        : [],
    ),
  );
const parse = (
  body: string,
  { mode = 14, column = 378, columns, stylesXml, header }: How = {},
): FlowDoc =>
  Ream.parse(
    buildDocxFromBody(
      `${body}<w:sectPr>${header ? HEADER_REF : ''}${sectionOf(column, columns)}</w:sectPr>`,
      {
        settingsXml:
          '<w:compat><w:compatSetting w:name="compatibilityMode" ' +
          `w:uri="http://schemas.microsoft.com/office/word" w:val="${String(mode)}"/></w:compat>`,
        ...(stylesXml ? { stylesXml } : {}),
        ...(header ? { headerXml: header } : {}),
      },
    ),
  ).flow;
const HEADER_REF = '<w:headerReference w:type="default" r:id="rId10"/>';
const pagesOf = (body: string, how: How = {}): ReadonlyArray<ReadonlyArray<Placed>> =>
  lay(parse(body, how), how.profile ?? 'word');
/** Where the named words stand on the first page: `c1@295,72`. */
const at = (names: string, body: string, how: How = {}): string => {
  const page = pagesOf(body, how)[0]!;
  return names
    .split(' ')
    .map((name) => {
      const word = page.find((w) => w.text.trim() === name);
      return word ? `${name}@${word.x.toFixed(0)},${word.y.toFixed(0)}` : `no ${name}`;
    })
    .join(' ');
};
/** How far the words left of a frame come, and where those right of it begin, on the line at `y`. */
const beside = (body: string, how: How = {}, y = 72): [number | undefined, number | undefined] => {
  const line = pagesOf(body, how)[0]!.filter(
    (w) => /^(i )*i ?$/.test(w.text) && Math.abs(w.y - y) < 1,
  );
  const [first, last] = [line[0], line.at(-1)];
  const round = (v: number): number => Math.round(v * 100) / 100;
  return line.length > 1
    ? [round(first!.end), round(last!.x)]
    : first && first.x < 100
      ? [round(first.end), undefined]
      : [undefined, first && round(first.x)];
};

const RIGHT = frame('w:wrap="around" w:hAnchor="margin" w:vAnchor="text" w:xAlign="right" w:y="1"');
const PAGE = frame('w:wrap="around" w:hAnchor="page" w:vAnchor="page" w:x="4001" w:y="3001"');
const X100 = frame('w:x="2001" w:vAnchor="text" w:y="1"');

describe('a table whose paragraphs are framed (§17.3.1.11 w:framePr)', () => {
  it('floats where the frame says, and the text goes round it', () => {
    for (const mode of [12, 14, 15]) {
      expect(at('b1 c1 c4 q1', p('b1') + all(PAGE) + p('q1'), { mode })).toMatch(
        /^b1@36,52 c1@201,167 c4@261,187 q1@36,72$/,
      );
      const [left] = beside(p('b1') + all(RIGHT) + words(), { mode });
      expect(left).toBeLessThan(294);
    }
  });

  it("goes row by row, by the first paragraph of the row's first cell", () => {
    const [plain, framed] = ['', RIGHT];
    const by = (f1: string, f2: string, f3: string, f4: string): string =>
      at(
        'c1 c3 q1',
        p('b1') +
          table([
            [
              ['c1', f1],
              ['c2', f2],
            ],
            [
              ['c3', f3],
              ['c4', f4],
            ],
          ]) +
          p('q1'),
      );
    // The first row out of the text, the second in it, and the other way round.
    expect(by(framed, plain, plain, plain)).toBe('c1@295,73 c3@37,73 q1@36,93');
    expect(by(plain, plain, framed, framed)).toBe('c1@37,73 c3@295,94 q1@36,93');
    // The other cells count for nothing.
    expect(by(plain, framed, plain, framed)).toBe('c1@37,73 c3@37,93 q1@36,114');
    expect(by(framed, plain, framed, plain)).toBe('c1@295,73 c3@295,93 q1@36,72');
    // Where the first cell begins with another table, the first paragraph is that one's.
    const nested = (inner: string, own: string): string =>
      at(
        'n1 c1 q1',
        p('b1') +
          table([[['c1', own], ['c2']]]).replace(
            '<w:p>',
            `${table([[['n1', inner], ['n2']]])}<w:p>`,
          ) +
          p('q1'),
      );
    expect(nested(plain, framed)).toMatch(/^n1@37,7\d c1@37,9\d q1@36,11\d$/);
    expect(nested(framed, plain)).toMatch(/^n1@29\d,7\d c1@29\d,9\d q1@36,72$/);
    // A table that runs from the right begins there.
    const rtl = (f1: string, f2: string): string =>
      at(
        'c1',
        p('b1') +
          table(
            [
              [
                ['c1', f1],
                ['c2', f2],
              ],
            ],
            { tblPr: '<w:bidiVisual/>' },
          ) +
          p('q1'),
      ).replace(/^.*,/, '');
    expect([rtl(PAGE, plain), rtl(plain, PAGE)]).toEqual(['167', '73']);
    // Two frames are two, each at its place.
    expect(by(framed, plain, PAGE, plain)).toBe('c1@295,73 c3@201,167 q1@36,72');
  });

  it('stays where a w:tblpPr puts it, or the cell it is nested in', () => {
    const placed =
      '<w:tblpPr w:vertAnchor="page" w:horzAnchor="page" w:tblpX="1501" w:tblpY="4001"/>';
    expect(at('c1 q1', p('b1') + all(RIGHT, { tblPr: placed }) + p('q1'))).toBe(
      'c1@75,217 q1@36,72',
    );
    const nested = `<w:tbl><w:tblPr><w:tblW w:w="5000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="5000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="5000" w:type="dxa"/></w:tcPr>${p('d1')}${all(RIGHT)}${p('e1')}</w:tc></w:tr></w:tbl>`;
    expect(at('d1 c1 e1 q1', p('b1') + nested + p('q1'))).toMatch(
      /^d1@37,72 c1@37,93 e1@37,134 q1@36,154$/,
    );
  });

  it('keeps the merged cells and the sections of what it is parted into', () => {
    const merge = ['<w:vMerge w:val="restart"/>', '<w:vMerge/>'];
    const parted = table(
      [
        [['c1', RIGHT], ['c2']],
        [['c3'], ['c4']],
        [['c5'], ['c6']],
        [['c5'], ['d6']],
        [['c7', RIGHT], ['c8']],
        [['c9', RIGHT], ['c0']],
      ],
      { tcPr: [[merge[0]!], ...Array.from({ length: 5 }, () => [merge[1]!])] },
    );
    // Each part of the merged cell shows the words of its first row, and those alone.
    expect(at('c1 c2 c3 c4 c5 c6 c7 c8 c9 c0 q1', p('b1') + parted + p('q1'))).toBe(
      'c1@295,73 c2@355,73 c3@37,73 c4@97,73 no c5 c6@97,93 ' +
        'c7@295,135 c8@355,135 no c9 c0@355,155 q1@36,134',
    );
    const merges = withFramedTables(parse(parted).body, [], false).body.flatMap((el) =>
      el.kind === 'table' ? [el.table.rows.map((r) => r.cells[0]!.properties.merge)] : [],
    );
    expect(merges).toEqual([[undefined], ['start', 'middle', 'end'], ['start', 'end']]);
    const end = `<w:p><w:pPr>${LINE}<w:sectPr>${SECTION}</w:sectPr></w:pPr><w:r><w:t>z1</w:t></w:r></w:p>`;
    const three = table([[['c1', RIGHT]], [['c2']], [['c3', RIGHT]]]);
    const pages = pagesOf(three + end + p('n1') + end + p('n2')).map((page) =>
      page
        .map((w) => w.text)
        .sort()
        .join(' '),
    );
    expect(pages).toEqual(['c1 c2 c3 z1', 'n1 z1', 'n2']);
  });

  it('stands in the frame as a table does in the text, and keeps the text half a point off', () => {
    const how = { margins: true };
    const [gap, text] = [[14, 15], words()];
    const seen = (table: string, mode: number): Array<number | undefined> => {
      const body = p('b1') + table;
      const c1 = pagesOf(body + text, { mode })[0]!.find((w) => w.text === 'c1')!;
      const [, right] = beside(body + text, { mode });
      const [left] = beside(body + words('<w:jc w:val="right"/>'), { mode });
      return [Math.round(c1.x * 100) / 100, left, right];
    };
    // Its cells' text, how far the words left of it come, where those right of
    // it begin: with margins of 5.4 pt, and with none stated.
    expect(gap.map((mode) => seen(all(X100, how), mode))).toEqual([
      [141.4, 129.85, 256.75],
      [141.65, 135.5, 257],
    ]);
    expect(gap.map((mode) => seen(all(X100), mode))).toEqual([
      [136.5, 134.75, 256.75],
      [136.75, 135.5, 257],
    ]);
    // A stated width is the frame's, and w:hSpace is instead of the half point.
    const wide = frame('w:w="1601" w:x="2001" w:vAnchor="text" w:y="1"');
    expect(gap.map((mode) => seen(all(wide, how), mode)[2])).toEqual([222.2, 216.55]);
    const far = frame('w:hSpace="200" w:x="2001" w:vAnchor="text" w:y="1"');
    expect(gap.map((mode) => seen(all(far, how), mode))).toEqual([
      [141.4, 120.35, 266.25],
      [141.65, 126, 266.5],
    ]);
    const indented = { ...how, ind: '<w:tblInd w:w="400" w:type="dxa"/>' };
    expect(gap.map((mode) => seen(all(X100, indented), mode))).toEqual([
      [156, 129.85, 271.35],
      [161.65, 135.5, 277],
    ]);
  });

  it('keeps the text as far off where it floats by w:tblpPr', () => {
    // From its outer rules' own outer edges, half a point or the distance stated.
    const seen = (off: string, mode: number, sz = '4', margins = true): ReadonlyArray<number> => {
      const tblPr = `<w:tblpPr ${off} w:vertAnchor="text" w:horzAnchor="text" w:tblpX="2001" w:tblpY="1"/>`;
      const table = all('', { tblPr, margins }).replaceAll('w:sz="4"', `w:sz="${sz}"`);
      const [, right] = beside(p('b1') + table + words(), { mode });
      const [left] = beside(p('b1') + table + words('<w:jc w:val="right"/>'), { mode });
      return [left!, right!];
    };
    const far = 'w:leftFromText="200" w:rightFromText="200"';
    const near = 'w:leftFromText="4" w:rightFromText="4"';
    const by = (mode: number): ReadonlyArray<ReadonlyArray<number>> => [
      seen('', mode, '4', false),
      seen('', mode),
      seen(near, mode),
      seen(far, mode),
      seen('', mode, '24'),
    ];
    // Up to mode 14 its cells' text stands in the box, from mode 15 its rules.
    expect(by(14)).toEqual([
      [134.75, 256.25],
      [129.85, 251.35],
      [129.85, 251.35],
      [120.35, 260.85],
      [128.6, 252.6],
    ]);
    expect(by(15)).toEqual([
      [135.5, 257],
      [135.5, 257],
      [135.5, 257],
      [126, 266.5],
      [135.5, 259.5],
    ]);
  });

  it('is aligned with its frame, as wide as the table less a margin up to mode 14', () => {
    const x = (align: string, mode: number): number =>
      pagesOf(
        p('b1') + all(frame(`w:xAlign="${align}" w:vAnchor="text" w:y="1"`), { margins: true }),
        { mode },
      )[0]!.find((w) => w.text === 'c1')!.x;
    expect([x('right', 14), x('right', 15)]).toEqual([
      expect.closeTo(304.8, 2),
      expect.closeTo(299.15, 2),
    ]);
    expect([x('center', 14), x('center', 15)]).toEqual([
      expect.closeTo(173.1, 2),
      expect.closeTo(170.4, 2),
    ]);
  });

  it('is aligned, and indented, in a frame of a stated width alone', () => {
    const x = (attrs: string, table: TableHow, mode: number): number =>
      pagesOf(p('b1') + all(frame(attrs), table), { mode })[0]!.find((w) => w.text === 'c1')!.x;
    const wide = 'w:w="3200" w:x="2001" w:vAnchor="text" w:y="1"';
    const right = { margins: true, ind: '<w:jc w:val="right"/>' };
    expect([x(wide, right, 14), x(wide, right, 15)]).toEqual([
      expect.closeTo(186.7, 0),
      expect.closeTo(181.2, 0),
    ]);
    const indented = { margins: true, ind: '<w:tblInd w:w="400" w:type="dxa"/>' };
    expect([x(wide, indented, 14), x(wide, indented, 15)]).toEqual([
      expect.closeTo(156, 0),
      expect.closeTo(161.5, 0),
    ]);
    const centre = { ind: '<w:jc w:val="center"/>' };
    expect(x('w:hAnchor="margin" w:vAnchor="text" w:y="1"', centre, 14)).toBeCloseTo(36.3, 0);
  });

  it('is as tall as its frame at the least, and goes on over the foot of the page', () => {
    // The lines left of it: as many as reach into the frame.
    const beside = (height: string): number => {
      const body = p('b1') + all(RIGHT.replace('w:wrap', `${height} w:wrap`)) + words() + words();
      const lines = pagesOf(body)[0]!.filter((w) => w.text.startsWith('i i'));
      return lines.findIndex((w) => w.end > 295);
    };
    expect([beside(''), beside('w:h="1980"')]).toEqual([3, 5]);
    const long = table(Array.from({ length: 30 }, (_, i) => [[`r${String(i + 1)}`, X100]]));
    const pages = pagesOf(p('b1') + long + p('q1')).map((page) => page.map((w) => w.text));
    expect(pages.map((page) => page.filter((text) => text.startsWith('r')).length)).toEqual([
      15, 15,
    ]);
  });

  it('is cut at a stated width, and at a height stated exactly', () => {
    const sized = frame('w:w="1600" w:h="400" w:hRule="exact" w:x="2001" w:vAnchor="text" w:y="1"');
    const flow = parse(p('b1') + all(sized));
    const page = layoutStyledDocument(flow.body, {
      registry: FontRegistry.fromBytes(FONTS),
      ...flowRenderOptions(flow),
      layoutProfile: 'word',
    }).pages[0]!;
    const clips = JSON.stringify(page.commands).match(/"clip[^{]*\{[^}]*\}/g) ?? [];
    expect(clips.length).toBeGreaterThan(0);
  });

  it('shares its frame with the paragraphs of the same one', () => {
    const [d, body] = [p('d1', RIGHT), all(RIGHT, { margins: true })];
    // Under a paragraph the frame is as wide as the column; else as the table.
    expect(at('d1 c1 c3', p('b1') + d + body + words())).toBe('d1@36,72 c1@41,93 c3@41,113');
    expect(at('c1 c3 d1', p('b1') + body + d + words())).toBe('c1@305,73 c3@305,93 d1@299,114');
    const w160 = RIGHT.replace('w:wrap', 'w:w="3200" w:wrap');
    expect(at('d1 c1', p('b1') + p('d1', w160) + all(w160, { margins: true }))).toBe(
      'd1@254,72 c1@259,93',
    );
    // One stated otherwise is another.
    const other = RIGHT.replace('w:wrap', 'w:hSpace="1" w:wrap');
    expect(at('c1 d1', p('b1') + body + p('d1', other))).toMatch(/^c1@305,73 d1@\d+,72$/);
  });

  it('floats in a header too', () => {
    const header = p('h1') + all(PAGE) + p('h2');
    expect(at('h1 c1 h2', p('b1'), { header })).toBe('h1@36,26 c1@201,167 h2@36,46');
  });

  it('stays in the text by LibreOffice, and so do its neighbours of the same frame', () => {
    const how = { profile: 'libreoffice' } as const;
    const d = p('d1', RIGHT);
    expect(at('b1 c1 q1', p('b1') + all(PAGE) + p('q1'), how)).toMatch(
      /^b1@36,53 c1@3\d,7\d q1@36,11\d$/,
    );
    expect(at('d1 c1 e1', d + all(RIGHT) + p('e1', RIGHT) + p('q1'), how)).toMatch(
      /^d1@36,53 c1@3\d,7\d e1@36,11\d$/,
    );
    expect(at('d1', d + p('q1') + all(RIGHT), how)).toMatch(/^d1@40\d,53$/);
  });

  it('floats in a .doc, where Word 97 wrote its place on its paragraphs', () => {
    // sprmPPc 0x60 (margin, text), XAS −8: right.
    const framed = { inTable: true, frame: { pc: 0x60, xas: -8, wr: 2 } };
    const { flow } = Ream.parse(
      buildDoc([{ text: 'b1\rc1\x07c2\x07\x07q1\r', compressed: true }], {
        paraRuns: [
          { length: 3 },
          { length: 3, ...framed },
          { length: 3, ...framed },
          { length: 1, ...framed, rowEnd: true, cellEdgesTwips: [0, 1200, 2400] },
          { length: 3 },
        ],
      }),
    );
    const [page] = lay(flow, 'word');
    const y = (text: string): number => page!.find((w) => w.text === text)!.y;
    const x = (text: string): number => page!.find((w) => w.text === text)!.x;
    expect(Math.abs(y('c1') - y('q1'))).toBeLessThan(2);
    expect(x('c1') - x('q1')).toBeGreaterThan(200);
  });
});

describe('what a w:framePr makes a frame of', () => {
  it('is anything that is not a paragraph’s own, by Word', () => {
    const frames: ReadonlyArray<FrameProperties> = [
      { widthPt: pt(60) },
      { heightPt: pt(30) },
      { xPt: pt(100) },
      { yPt: pt(30) },
      { xAlign: 'right' },
      { yAlign: 'top' },
      { wrap: 'around' },
      { wrap: 'none' },
      { wrap: 'tight' },
      { hAnchor: 'page' },
      { hAnchor: 'margin' },
      { vAnchor: 'text' },
      { widthPt: pt(60), yAlign: 'inline' },
      { dropCap: 'drop' },
    ];
    const none: ReadonlyArray<FrameProperties> = [
      {},
      { xAlign: 'left' },
      { yAlign: 'inline' },
      { wrap: 'auto' },
      { vAnchor: 'page' },
      { vAnchor: 'margin' },
      { hAnchor: 'text' },
      { hSpacePt: pt(10) },
      { xPt: pt(0), yPt: pt(0) },
      { widthPt: pt(0), heightPt: pt(0), heightRule: 'exact' },
      { wrap: 'auto', hAnchor: 'text', xAlign: 'left', yAlign: 'inline' },
    ];
    expect(frames.filter((frame) => !isTextFrame(frame))).toEqual([]);
    expect(none.filter((frame) => isTextFrame(frame))).toEqual([]);
  });

  it('is as wide as its words where it states no width, or 0', () => {
    const right = (attrs: string): string =>
      at('d1', p('b1') + p('d1', frame(`${attrs} w:xAlign="right" w:vAnchor="text" w:y="1"`)));
    expect(right('w:w="0"')).toBe(right(''));
    expect(right('w:w="0"')).toMatch(/^d1@40\d,72$/);
  });

  it('is no inline one by LibreOffice, but any vertical anchor and w:wrap="auto"', () => {
    const lone = (attrs: string, profile: LayoutProfile): string =>
      at('d1 q1', p('b1') + p('d1', frame(attrs)) + p('q1'), { profile });
    expect(lone('w:vAnchor="page"', 'libreoffice')).toBe('d1@36,17 q1@36,73');
    expect(lone('w:vAnchor="page"', 'word')).toBe('d1@36,72 q1@36,92');
    expect(isTextFrame({ widthPt: pt(60), yAlign: 'inline' }, true)).toBe(false);
    expect(isTextFrame({ widthPt: pt(60), fromStyle: true }, true)).toBe(false);
    const more: ReadonlyArray<FrameProperties> = [
      { wrap: 'auto' },
      { vAnchor: 'page' },
      { vAnchor: 'margin' },
    ];
    expect(more.filter((frame) => !isTextFrame(frame, true))).toEqual([]);
    expect(isTextFrame({ hSpacePt: pt(10) }, true)).toBe(false);
  });

  it('is what the style states and the paragraph over it, attribute by attribute', () => {
    const styled = frame(
      'w:w="1200" w:hSpace="200" w:wrap="around" w:vAnchor="text" w:hAnchor="page" w:x="4001" w:y="1"',
    );
    const stylesXml =
      `<w:style w:type="paragraph" w:styleId="F2"><w:name w:val="F2"/><w:pPr>${styled}</w:pPr></w:style>` +
      `<w:style w:type="paragraph" w:styleId="T"><w:name w:val="T"/><w:pPr>${frame('w:wrap="around" w:hAnchor="page" w:xAlign="center" w:yAlign="top"')}</w:pPr></w:style>` +
      `<w:style w:type="paragraph" w:styleId="H"><w:name w:val="H"/><w:pPr>${frame('w:h="400" w:hRule="exact" w:hSpace="20"')}</w:pPr></w:style>`;
    const of = (own: string | undefined, style = 'F2'): FrameProperties | undefined => {
      const pPr = `<w:pStyle w:val="${style}"/>${own === undefined ? '' : frame(own)}`;
      const [first] = parse(p('d1', pPr), { stylesXml }).body;
      return first?.kind === 'paragraph' ? first.paragraph.properties.frame : undefined;
    };
    const base = {
      widthPt: 60,
      hSpacePt: 10,
      wrap: 'around',
      vAnchor: 'text',
      hAnchor: 'page',
      xPt: 200.05,
      yPt: 0.05,
    };
    const { xPt: _x, ...across } = base;
    const { yPt: _y, ...down } = base;
    expect(of(undefined)).toEqual({ ...base, fromStyle: true });
    expect(of('')).toEqual(base);
    expect(of('w:w="2000"')).toEqual({ ...base, widthPt: 100 });
    expect(of('w:xAlign="right"')).toEqual({ ...across, xAlign: 'right' });
    expect(of('w:yAlign="inline"')).toEqual({ ...down, yAlign: 'inline' });
    expect(of('w:h="600"', 'H')).toEqual({ heightPt: 30, hSpacePt: 1 });
    expect(of('w:hSpace="40"', 'H')).toEqual({ heightPt: 20, heightRule: 'exact', hSpacePt: 2 });
    expect(of('w:x="0"', 'T')).toMatchObject({ xPt: 0, yAlign: 'top' });
    expect(of('w:x="0"', 'T')).not.toHaveProperty('xAlign');
    expect(of('w:y="600"', 'T')).toMatchObject({ yPt: 30, xAlign: 'center' });
    expect(of('w:y="600"', 'T')).not.toHaveProperty('yAlign');
    // n780853.docx undoes its style's so.
    const undone = 'w:wrap="auto" w:hAnchor="text" w:xAlign="left" w:yAlign="inline"';
    expect(of(undone, 'T')).toBeUndefined();
    // LibreOffice frames no paragraph for its style's alone.
    const how = { stylesXml, profile: 'libreoffice' } as const;
    const d1 = (own: string): string => p('b1') + p('d1', `<w:pStyle w:val="F2"/>${own}`);
    expect(at('d1', d1(''), how)).toBe('d1@36,73');
    expect(at('d1', d1('<w:framePr/>'), how)).toBe('d1@200,73');
  });
});

describe('where a frame stands that states no w:y (§17.3.1.11)', () => {
  const place = (attrs: string, how: How): string =>
    at('b1 d1', p('b1') + p('d1', frame(attrs)) + p('q1'), how);

  it('is at its own place up to mode 14, and at the top of its anchor from mode 15', () => {
    const from14 = { mode: 14 };
    for (const anchor of ['', 'w:vAnchor="margin"', 'w:vAnchor="page"', 'w:vAnchor="text"']) {
      expect(place(`w:w="1200" w:x="2001" ${anchor}`, from14)).toBe('b1@36,52 d1@136,72');
    }
    expect(place('w:w="1200" w:x="2001"', {})).toBe('b1@36,52 d1@136,72');
    const from15 = { mode: 15 };
    expect(place('w:w="1200" w:x="2001"', from15)).toBe('b1@36,52 d1@136,52');
    expect(place('w:w="1200" w:x="2001" w:vAnchor="page"', from15)).toBe('b1@36,52 d1@136,16');
    expect(place('w:w="1200" w:x="2001" w:vAnchor="text"', from15)).toBe('b1@36,52 d1@136,72');
    // One stated, or an alignment, is from the margin in both.
    for (const mode of [14, 15]) {
      expect(place('w:w="1200" w:x="2001" w:y="601"', { mode })).toBe('b1@36,52 d1@136,82');
      expect(place('w:xAlign="right" w:yAlign="top"', { mode })).toMatch(/^b1@36,52 d1@40\d,52$/);
    }
  });

  it('is by LibreOffice at its own place where it names no anchor', () => {
    const how = { mode: 15, profile: 'libreoffice' } as const;
    expect(place('w:w="1200" w:wrap="around" w:x="2001"', how)).toBe('b1@36,53 d1@136,73');
    expect(place('w:w="1200" w:wrap="around" w:x="2001" w:vAnchor="margin"', how)).toBe(
      'b1@36,53 d1@136,53',
    );
  });

  it('moves the lines set before it, wherever it is anchored', () => {
    for (const mode of [14, 15]) {
      const top = (wrap: string): string =>
        at(
          'd1 b1 q1',
          p('b1') +
            p('d1', frame(`w:wrap="${wrap}" w:hAnchor="margin" w:w="1200" w:yAlign="top"`)) +
            p('q1'),
          { mode },
        );
      expect(top('around')).toBe('d1@36,52 b1@96,52 q1@36,72');
      expect(top('notBeside')).toBe('d1@36,52 b1@36,72 q1@36,92');
    }
  });
});

describe('the least room beside a frame (§17.3.1.11)', () => {
  it('is on both sides by Word, and by LibreOffice as its wrap says', () => {
    const at100 = (
      wrap: string,
      profile: LayoutProfile,
    ): [number | undefined, number | undefined] =>
      beside(
        p('b1') +
          p('d1', frame(`w:w="1200" ${wrap} w:x="2001" w:vAnchor="text" w:y="1"`)) +
          words(),
        { mode: 15, profile },
        profile === 'word' ? 72 : 72.6,
      );
    const right = expect.closeTo(196, 0) as number;
    const left = expect.closeTo(133, -1) as number;
    for (const wrap of ['', 'w:wrap="around"', 'w:wrap="auto"', 'w:wrap="tight"'])
      expect(at100(wrap, 'word')).toEqual([left, right]);
    expect(at100('w:wrap="around"', 'libreoffice')).toEqual([left, right]);
    expect(at100('w:wrap="auto"', 'libreoffice')).toEqual([undefined, right]);
    for (const wrap of ['', 'w:wrap="tight"', 'w:wrap="through"'])
      expect(at100(wrap, 'libreoffice')).toEqual([undefined, undefined]);
  });

  it('is a quarter inch beside a drop cap in every mode', () => {
    const cap = frame(
      'w:dropCap="drop" w:lines="2" w:wrap="around" w:vAnchor="text" w:hAnchor="text"',
    );
    for (const mode of [14, 15]) {
      const page = pagesOf(p('D', cap) + words(), { mode, column: 70 })[0]!;
      const first = page.find((w) => w.text.startsWith('i'))!;
      expect([page.find((w) => w.text === 'D')!.x, first.y]).toEqual([36, expect.closeTo(52, 0)]);
      expect(first.x).toBeGreaterThan(40);
    }
  });

  it('is an inch up to mode 14, whatever wrap it states, and over a quarter from mode 15', () => {
    const left = (room: number, mode: number, wrap = ''): number | undefined =>
      beside(
        p('b1') +
          p(
            'd1',
            frame(`w:w="1200" ${wrap} w:vAnchor="text" w:x="${String(room * 20 + 1)}" w:y="1"`),
          ) +
          words(),
        { mode },
      )[0];
    for (const wrap of ['', 'w:wrap="around"', 'w:wrap="tight"']) {
      expect(left(71, 14, wrap)).toBeUndefined();
      expect(left(73, 14, wrap)).toBeGreaterThan(36);
      expect(left(20, 15, wrap)).toBeGreaterThan(36);
      expect(left(18, 15, wrap)).toBeGreaterThan(36);
      expect(left(17, 15, wrap)).toBeUndefined();
    }
  });
});

describe('the text after a frame that leaves it no room (§17.3.1.11, probes tga, tgc, tgf)', () => {
  // The page holds 17 lines, 348 pt; a frame of 320 leaves one, of 300 two.
  const high = (h: number, attrs = ''): string =>
    frame(
      `w:w="7560" w:h="${String(h * 20)}" w:hRule="exact" w:x="1" ${
        attrs || 'w:wrap="notBeside" w:vAnchor="page" w:hAnchor="margin" w:y="721"'
      }`,
    );
  const lines = (names: string, pPr = ''): string =>
    p(names.split(' ').join('</w:t><w:br/><w:t>'), `${pPr}<w:widowControl/>`);
  /** The first words of the lines of each page, top down and column by column. */
  const flow = (body: string, how: How = {}): string =>
    pagesOf(body, how)
      .map((page) =>
        [...page]
          .sort((a, b) => Math.round(a.x / 100) - Math.round(b.x / 100) || a.y - b.y)
          .map((w) => w.text)
          .join(' '),
      )
      .join(' | ');
  const row = (pPr: string, h: number, tblPr = ''): string =>
    table([[['c1', pPr]]], { tblPr }).replace(
      '<w:tr>',
      `<w:tr><w:trPr><w:trHeight w:val="${String(h * 20)}" w:hRule="exact"/></w:trPr>`,
    );
  const BESIDE = 'w:wrap="notBeside" w:hAnchor="margin"';
  const KEPT = '<w:keepLines/>';
  const TBLP =
    '<w:tblpPr w:vertAnchor="page" w:horzAnchor="margin" w:tblpX="1" w:tblpY="721"/>' +
    '<w:tblW w:w="7560" w:type="dxa"/>';
  const PROFILES = [{ mode: 14 }, { mode: 15 }, { profile: 'libreoffice' }] as const;

  it('goes on to the next page, whole', () => {
    for (const how of PROFILES) {
      for (const attrs of [
        '',
        `${BESIDE} w:vAnchor="text" w:y="1"`,
        `${BESIDE} w:vAnchor="margin" w:y="1"`,
        'w:wrap="around" w:vAnchor="page" w:hAnchor="margin" w:y="721"',
      ]) {
        expect(flow(p('d1', high(344, attrs)) + lines('q1 q2'), how)).toBe('d1 | q1 q2');
      }
      expect(flow(row('', 340, TBLP) + lines('q1 q2'), how)).toBe('c1 | q1 q2');
      expect(flow(p('d1', high(344)) + row('', 20) + p('q1'), how)).toBe('d1 | c1 q1');
      // One line goes, the rest stays where there is room.
      expect(flow(p('d1', high(300)) + p('q1') + p('q2') + p('q3'), how)).toBe('d1 q1 q2 | q3');
      // Text over it needs none.
      const over = 'w:wrap="none" w:vAnchor="page" w:hAnchor="margin" w:y="721"';
      expect(pagesOf(p('d1', high(344, over)) + lines('q1 q2'), how)).toHaveLength(1);
    }
    for (const mode of [14, 15]) {
      const framed = frame(
        'w:wrap="notBeside" w:vAnchor="page" w:hAnchor="margin" w:x="1" w:y="721"',
      );
      expect(flow(row(framed, 340) + lines('q1 q2'), { mode })).toBe('c1 | q1 q2');
    }
  });

  it('goes on to the next column, where the frame leaves that one free', () => {
    const columns = '<w:cols w:num="2" w:space="400"/>';
    const wide = p('d1', high(344)) + lines('q1 q2');
    const narrow = wide.replace('w:w="7560"', 'w:w="3400"');
    for (const how of PROFILES) {
      const at2 = pagesOf(narrow, { ...how, columns });
      expect([at2.length, Math.round(at2[0]!.find((w) => w.text === 'q1')!.x)]).toEqual([1, 235]);
      const next = pagesOf(wide, { ...how, columns });
      expect(next.map((page) => page.map((w) => w.text).join(' '))).toEqual(['d1', 'q1 q2']);
      expect(next[1]![0]!.x).toBe(36);
      const one = pagesOf(p('d1', high(344)) + p('q1'), { ...how, columns });
      expect(one.map((page) => page.map((w) => w.text).join(' '))).toEqual(['d1', 'q1']);
    }
    // Lines kept together that no column holds stand beside one of the other column.
    const tall = lines(Array.from({ length: 19 }, (_, i) => `a${String(i)}`).join(' '), KEPT);
    for (const [x, column] of [
      ['w:x="1"', 235],
      ['w:x="4001"', 36],
    ] as const) {
      const at1 = high(344, 'w:wrap="around" w:vAnchor="page" w:hAnchor="margin" w:y="721"');
      const body = p('d1', at1.replace('w:w="7560"', 'w:w="3400"').replace('w:x="1"', x));
      const [first] = pagesOf(body + tall, { mode: 15, columns });
      expect(Math.round(first!.find((w) => w.text === 'a0')!.x)).toBe(column);
      // So does a line no column holds.
      const seen = pagesOf(body + p('q1').replace('w:line="400"', 'w:line="8000"'), {
        mode: 15,
        columns,
      });
      expect(
        seen.map((page) =>
          page
            .map((w) => w.text)
            .sort()
            .join(' '),
        ),
      ).toEqual(['d1 q1']);
      expect(Math.round(seen[0]!.find((w) => w.text === 'q1')!.x)).toBe(column);
    }
  });

  it('leaves the line before the frame, which that one was set round', () => {
    const body = p('b1') + p('d1', high(320, `${BESIDE} w:vAnchor="page" w:y="1141"`));
    for (const how of PROFILES) expect(flow(body + lines('q1 q2'), how)).toBe('b1 d1 | q1 q2');
  });

  it('goes round it with the lines before it, or both go on without them (probe tgg)', () => {
    const b = (n: number): string =>
      Array.from({ length: n }, (_, i) => p(`b${String(i + 1)}`)).join('');
    const at1 = (h: number, y = 721, wrap = 'notBeside'): string =>
      high(h, `w:wrap="${wrap}" w:vAnchor="page" w:hAnchor="margin" w:y="${String(y)}"`);
    const page1 = frame('w:wrap="notBeside" w:vAnchor="page" w:hAnchor="margin" w:x="1" w:y="721"');
    for (const how of PROFILES) {
      const seen = (before: string, h: string): string =>
        flow(before + p('d1', h) + lines('q1 q2'), how);
      expect(seen(b(2), at1(300))).toBe('d1 b1 b2 | q1 q2');
      // No room for the third: the frame leaves them all, and takes the text along.
      expect(seen(b(3), at1(300))).toBe('b1 b2 b3 | d1 q1 q2');
      expect(seen(lines('b1 b2 b3'), at1(300))).toBe('b1 b2 b3 | d1 q1 q2');
      expect(seen(b(16), at1(200))).toMatch(/b16 \| d1 q1 q2$/);
      // One with a line over it and a line under it holds two, not three.
      expect(seen(b(3), at1(300, 1201))).toBe('b1 b2 b3 | q1 d1 q2');
      expect(seen(b(1), at1(344))).toBe('b1 | d1 | q1 q2');
      expect(seen(b(1), at1(344, 721, 'around'))).toBe('b1 | d1 | q1 q2');
      expect(seen(b(1), high(300, 'w:wrap="notBeside" w:vAnchor="margin" w:y="1"'))).toBe(
        'd1 b1 | q1 q2',
      );
      // Beside a narrow one there is room for all.
      const narrow = at1(344, 721, 'around').replace('w:w="7560"', 'w:w="2000"');
      expect(pagesOf(b(3) + p('d1', narrow) + p('q1'), how)).toHaveLength(1);
      // Of two the last goes on.
      const two = p('d1', at1(170)) + p('d2', at1(172, 4161));
      expect(flow(b(1) + two + lines('q1 q2'), how)).toBe('d1 b1 | q1 q2 d2');
    }
    for (const mode of [14, 15])
      expect(flow(b(1) + row(page1, 340) + p('q1'), { mode })).toBe('b1 | c1 | q1');
    // Page after page of them, each found out by a pass of its own.
    const twelve = (what: string): Array<string> => Array.from({ length: 12 }, () => what);
    const many = twelve(b(5) + p('d1', at1(300))).join('');
    const over = 'b1 b2 b3 b4 b5 | d1 b1 b2 | b3 b4 b5';
    expect(flow(many)).toBe([over, ...twelve('d1 b1 b2 | b3 b4 b5').slice(2), 'd1'].join(' | '));
    // A line that no page holds has no other page to go on to, with a frame or without.
    const tall = p('b1').replace('w:line="400"', 'w:line="8000"');
    expect(flow(tall + p('d1', at1(100)) + p('q1'))).toBe('d1 b1 | q1');
  });

  it('leaves no line alone under it', () => {
    for (const how of PROFILES) {
      expect(flow(p('d1', high(320)) + lines('a1 a2 a3'), how)).toBe('d1 | a1 a2 a3');
      expect(flow(p('d1', high(300)) + lines('a1 a2 a3'), how)).toBe('d1 | a1 a2 a3');
      expect(flow(p('d1', high(300)) + lines('a1 a2 a3 a4'), how)).toBe('d1 a1 a2 | a3 a4');
      expect(flow(row('', 300, TBLP) + lines('a1 a2 a3'), how)).toBe('c1 | a1 a2 a3');
    }
  });

  it('keeps a paragraph with the next, and its lines together, from mode 15 on', () => {
    const next = `${lines('k1', '<w:keepNext/>')}${lines('a1 a2 a3')}`;
    const whole = lines('a1 a2 a3 a4', KEPT);
    for (const [how, moves] of [
      [{ mode: 14 }, false],
      [{ mode: 15 }, true],
      [{ mode: 15, profile: 'libreoffice' }, false],
    ] as const) {
      const under = [next, whole].map((text) => flow(p('d1', high(300)) + text, how));
      expect(under).toEqual(
        moves ? ['d1 | k1 a1 a2 a3', 'd1 | a1 a2 a3 a4'] : ['d1 k1 | a1 a2 a3', 'd1 a1 a2 | a3 a4'],
      );
    }
    // Under text it does in every mode, a frame or none between.
    const b1 = p('b1') + p('d1', high(280, `${BESIDE} w:vAnchor="page" w:y="1141"`));
    for (const mode of [14, 15]) {
      expect(flow(b1 + next, { mode })).toBe('b1 d1 | k1 a1 a2 a3');
      expect(flow(b1 + whole, { mode })).toBe('b1 d1 | a1 a2 a3 a4');
    }
    // By LibreOffice a floating table moves neither.
    const table = p('b1') + row('', 280, TBLP.replace('721', '1141'));
    const byLibreOffice = { mode: 15, profile: 'libreoffice' } as const;
    expect(flow(table + next, byLibreOffice)).toBe('b1 c1 k1 | a1 a2 a3');
    expect(flow(table + next, { mode: 15 })).toBe('b1 c1 | k1 a1 a2 a3');
    // …and what there is room for stays.
    expect(flow(p('d1', high(300)) + lines('k1', '<w:keepNext/>') + p('a1'), { mode: 15 })).toBe(
      'd1 k1 a1',
    );
  });

  it('stands over one in the header', () => {
    const header = p('h1', high(344)) + p('h2');
    const pages = pagesOf(lines('q1 q2'), { header });
    expect(pages).toHaveLength(1);
    expect(pages[0]!.map((w) => w.text)).toEqual(expect.arrayContaining(['q1', 'q2']));
    // Nor does a line leave a column for one that leaves it less than it takes.
    const most = pagesOf(p('q1') + p('q2'), { header: header.replace(high(344), high(330)) });
    expect(most.length).toBeLessThan(3);
    // One that leaves four lines of each page leaves them to lines kept together.
    const lower = header.replace(high(344), high(260));
    const kept = pagesOf(lines('a1 a2 a3 a4 a5 a6', KEPT), { header: lower, mode: 15 });
    const seen = kept.map((page) => page.map((w) => w.text).filter((w) => w.startsWith('a')));
    expect(seen).toEqual([
      ['a1', 'a2', 'a3', 'a4'],
      ['a5', 'a6'],
    ]);
  });
});
