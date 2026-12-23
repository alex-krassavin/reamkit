// §18.3.1.55 — a merged range leaves each of its cells its own format, and Excel
// draws on the range's outline what each cell there states for the side it has
// on it. The cases and their rules are those of our probe mrg1 in Excel for Mac.

import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildXlsx } from './fixtures/build-xlsx';
import type { XlsxCellSpec } from './fixtures/build-xlsx';
import type { BorderItem } from '@/layout/page-doc';
import { flowRenderOptions } from '@/core/converter/project';
import { Ream } from '@/core/converter/ream';
import { FontRegistry } from '@/core/font';
import { layoutStyledDocument } from '@/layout/styled-layout';

const FONTS = {
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Arimo-Regular.ttf')),
};
// The styles, by what they draw: a box or some sides of one, each in one colour.
const COLOURS = { red: 'C00000', green: '00B050', blue: '0070C0', grey: '7F7F7F' };
const BOX = ['left', 'right', 'top', 'bottom'];
const STATED: ReadonlyArray<readonly [colour: keyof typeof COLOURS, sides: ReadonlyArray<string>]> =
  [
    ['red', []],
    ['red', BOX],
    ['green', BOX],
    ['blue', BOX],
    ['grey', BOX],
    ['red', ['left', 'top']],
    ['green', ['right']],
    ['blue', ['right']],
    ['green', ['bottom']],
    ['green', ['right', 'bottom']],
    ['red', ['top']],
    ['blue', ['top', 'bottom']],
  ];
const styleOf = (colour: keyof typeof COLOURS, ...sides: ReadonlyArray<string>): number =>
  STATED.findIndex(([c, s]) => c === colour && s.join() === (sides.length ? sides : BOX).join());
const NONE = 0;
const border = ([colour, sides]: (typeof STATED)[number]): string =>
  BOX.filter((s) => sides.includes(s))
    .map((s) => `<${s} style="thin"><color rgb="FF${COLOURS[colour]}"/></${s}>`)
    .join('');
const STYLES =
  '<fonts count="1"><font><sz val="11"/><name val="Arial"/></font></fonts>' +
  '<fills count="1"><fill/></fills>' +
  `<borders count="${STATED.length}">${STATED.map((s) => `<border>${border(s)}</border>`).join('')}</borders>` +
  `<cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="${STATED.length}">` +
  `${STATED.map((_, i) => `<xf borderId="${i}" applyBorder="1"/>`).join('')}</cellXfs>`;

const ROW_PT = 30;

/** A sheet of rows of 30 points, its cells told by their styles. */
function book(styles: ReadonlyArray<ReadonlyArray<number>>, merge: string, sheet: object = {}) {
  const rows = styles.map((row) =>
    row.map((styleIndex, c): XlsxCellSpec => ({ value: c === 0 ? 'x' : null, styleIndex })),
  );
  return Ream.parse(
    buildXlsx({
      sheets: [
        {
          name: 'S',
          rows,
          columns: [{ min: 1, max: 4, widthChars: 13 }],
          rowHeights: rows.map((_, i) => ({ row: i, heightPt: ROW_PT })),
          mergeRefs: [merge],
          ...sheet,
        },
      ],
      stylesXml: STYLES,
    }),
  );
}

/**
 * The rules drawn on each page: a side, its colour, and the columns a rule
 * across runs over or the row an upright one stands beside, counted from 1.
 */
function rulesOf(...args: Parameters<typeof book>): Array<Array<string>> {
  return drawn(book(...args).flow);
}

function drawn(flow: ReturnType<typeof book>['flow']): Array<Array<string>> {
  const { pages } = layoutStyledDocument(flow.body, {
    ...flowRenderOptions(flow),
    registry: FontRegistry.fromBytes(FONTS),
  });
  const table = flow.body.find((el) => el.kind === 'table')!.table;
  const colPt = table.grid[0]!;
  const rowPt = Number(table.rows[0]!.properties.height);
  return pages.map((page) => {
    const rules = page.commands.filter((c): c is BorderItem => c.type === 'border');
    const [x0, y0] = [flow.section!.margins!.left, flow.section!.margins!.top];
    return rules
      .map((rule) => {
        const colour = Object.entries(COLOURS).find(([, hex]) => hex === rule.borderColorHex)![0];
        const from = Math.round((rule.x - x0) / colPt) + 1;
        const to = Math.round((rule.x + rule.width - x0) / colPt);
        const isAcross = rule.side === 'top' || rule.side === 'bottom';
        const at = isAcross
          ? from === to
            ? `${from}`
            : `${from}-${to}`
          : `row ${Math.round((rule.y - y0) / rowPt) + 1}`;
        return `${rule.side} ${colour} ${at}`;
      })
      .sort();
  });
}

const [red, green, blue, grey] = [
  styleOf('red'),
  styleOf('green'),
  styleOf('blue'),
  styleOf('grey'),
];
const redCorner = styleOf('red', 'left', 'top');
const greenRight = styleOf('green', 'right');
const blueRight = styleOf('blue', 'right');
const greenFoot = styleOf('green', 'bottom');
const greenCorner = styleOf('green', 'right', 'bottom');
const redTop = styleOf('red', 'top');
const blueRules = styleOf('blue', 'top', 'bottom');

describe('the outline of a merged range', () => {
  it.each([
    [
      'is a corner where only its first cell has a box',
      [
        [red, NONE, NONE],
        [NONE, NONE, NONE],
      ],
      ['left red row 1', 'top red 1'],
    ],
    [
      'has the right side the last cells of its rows state, each its own',
      [
        [red, NONE, blueRight],
        [NONE, NONE, greenRight],
      ],
      ['left red row 1', 'right blue row 1', 'right green row 2', 'top red 1'],
    ],
    [
      'has the foot the cells of its last row state',
      [
        [red, NONE, NONE],
        [greenFoot, greenFoot, greenFoot],
      ],
      ['bottom green 1-3', 'left red row 1', 'top red 1'],
    ],
    [
      'has the two sides its last cell alone states',
      [
        [redCorner, NONE, NONE],
        [NONE, NONE, greenCorner],
      ],
      ['bottom green 3', 'left red row 1', 'right green row 2', 'top red 1'],
    ],
    [
      'has of each cell’s box the sides that stand on it',
      [
        [red, grey, blue],
        [grey, grey, blue],
        [blue, blue, green],
      ],
      [
        'bottom blue 1-2',
        'bottom green 3',
        'left blue row 3',
        'left grey row 2',
        'left red row 1',
        'right blue row 1',
        'right blue row 2',
        'right green row 3',
        'top blue 3',
        'top grey 2',
        'top red 1',
      ],
    ],
    [
      'has nothing of the rules inside it',
      [
        [redTop, blueRules, NONE],
        [NONE, blueRules, NONE],
        [NONE, NONE, NONE],
      ],
      ['top blue 2', 'top red 1'],
    ],
  ])('%s', (_name, cells, rules) => {
    expect(rulesOf(cells, `A1:C${cells.length}`)).toEqual([rules]);
  });

  it('is told by its own cells in a range one row high', () => {
    expect(rulesOf([[redTop, NONE, greenCorner]], 'A1:C1')).toEqual([
      ['bottom green 3', 'right green row 1', 'top red 1'],
    ]);
  });

  it('leaves the cells under it the rule over each of them', () => {
    const under = [
      [red, greenFoot, NONE],
      [NONE, NONE, NONE],
    ];
    // Drawn by the row under it, as any rule between two rows is.
    expect(rulesOf(under, 'A1:C1')).toEqual([
      ['left red row 1', 'top green 2', 'top red 1', 'top red 1'],
    ]);
  });

  it('is on the other side of a sheet that reads from the right', () => {
    const [page] = rulesOf([[redCorner, NONE, greenCorner]], 'A1:C1', { rightToLeft: true });
    expect(page!.map((rule) => rule.split(' ').slice(0, 2).join(' '))).toEqual([
      'bottom green',
      'left green',
      'right red',
      'top red',
    ]);
    const at = (name: string) => Number(page!.find((rule) => rule.startsWith(name))!.split(' ')[2]);
    expect(at('top red') - at('bottom green')).toBe(2);
  });

  it('is closed by each cell’s own rule where the range ends a page', () => {
    const cells = [
      [redTop, greenFoot, NONE],
      [NONE, NONE, NONE],
    ];
    const pages = rulesOf(cells, 'A1:C1', { rowBreaks: [1] });
    expect(pages[0]).toEqual(['bottom green 2', 'top red 1']);
  });

  it('is so on each page under the titles it is one of', () => {
    const { flow } = Ream.parse(
      buildXlsx({
        sheets: [
          {
            name: 'S',
            rows: Array.from({ length: 3 }, (_, r) =>
              [redTop, greenFoot, NONE].map(
                (style): XlsxCellSpec => ({
                  value: 'x',
                  styleIndex: r === 0 ? style : NONE,
                }),
              ),
            ),
            columns: [{ min: 1, max: 3, widthChars: 13 }],
            mergeRefs: ['A1:C1'],
            rowBreaks: [2],
          },
        ],
        definedNames: [{ name: '_xlnm.Print_Titles', localSheetId: 0, value: 'S!$1:$1' }],
        stylesXml: STYLES,
      }),
    );
    expect(drawn(flow)).toEqual([
      ['top green 2', 'top red 1'],
      ['top green 2', 'top red 1'],
    ]);
  });

  it('is as thin as the sheet is printed small', () => {
    const { flow } = book([[red, NONE, greenCorner]], 'A1:C1', { pageSetup: { scale: 50 } });
    const { pages } = layoutStyledDocument(flow.body, {
      ...flowRenderOptions(flow),
      registry: FontRegistry.fromBytes(FONTS),
    });
    const rules = pages[0]!.commands.filter((c): c is BorderItem => c.type === 'border');
    expect(new Set(rules.map((rule) => rule.borderSizePt))).toEqual(new Set([0.375]));
  });

  it('does not count a hidden column among those it covers', () => {
    const hidden = {
      columns: [
        { min: 1, max: 1, widthChars: 13 },
        { min: 2, max: 2, widthChars: 13, hidden: true },
        { min: 3, max: 4, widthChars: 13 },
      ],
    };
    const cells = [
      [red, grey, blue, NONE],
      [blue, grey, green, greenCorner],
    ];
    expect(rulesOf(cells, 'A1:C2', hidden)).toEqual([
      [
        'bottom blue 1',
        'bottom green 2',
        'bottom green 3',
        'left blue row 1',
        'left blue row 2',
        'left green row 2',
        'left red row 1',
        'right green row 2',
        'top blue 2',
        'top red 1',
      ],
    ]);
  });
});
