import { readFileSync } from 'node:fs';

import { beforeAll, describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import { buildTinyPng } from './fixtures/build-png';
import { flowRenderOptions } from '@/core/converter/project';
import { Ream } from '@/core/converter/ream';
import { FontRegistry } from '@/core/font';
import { OpcPackage } from '@/core/opc';
import { layoutStyledDocument } from '@/layout/styled-layout';
import { readDocx } from '@/word/docx-reader';
import { writeDocx } from '@/word/docx-writer';

// §20.4.2.20 `wp:wrapTopAndBottom` — a drawing no text may stand beside, as
// Word for Mac and LibreOffice set it (probes tab, tac, tad and tae in
// .git/wip-wsym/tab, 56 cases in compatibility modes 14 and 15, and sqa and sqg
// in .git/wip-wsym/sqw), and what one wrapped at its sides (§20.4.2.17/18) has
// in common with it (sqa, sqm, sqn and sqp). Here the lines are exact 20 pt on a Letter page with 1-inch margins: the column runs from x 72
// to 540, the text from y 72 to 720, 32 lines to the page.

const FONTS = {
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
  bold: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Bold.ttf')),
};
const PNG = {
  contentType: 'image/png',
  bytes: buildTinyPng(4, 4, [48, 112, 208, 255]),
  extension: 'png' as const,
};
const PAGE =
  '<w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>';
const emu = (n: number): string => String(Math.round(n * 12700));

interface Picture {
  readonly w?: number;
  readonly h?: number;
  /** Across: an offset or an alignment, and what from. */
  readonly x?: number | 'left' | 'center' | 'right';
  readonly xFrom?: string;
  readonly y?: number;
  readonly yFrom?: string;
  /** The stand-off above and below. */
  readonly off?: number;
  readonly wrap?: 'TopAndBottom' | 'None' | 'Square' | 'Tight';
}
const picture = (f: Picture = {}): string => {
  const { w = 80, h = 40, x = 0, xFrom = 'column', y = 0, yFrom = 'paragraph', off = 0 } = f;
  const { wrap = 'TopAndBottom' } = f;
  const across =
    typeof x === 'number' ? `<wp:posOffset>${emu(x)}</wp:posOffset>` : `<wp:align>${x}</wp:align>`;
  return (
    `<w:r><w:drawing><wp:anchor distT="${emu(off)}" distB="${emu(off)}" distL="0" distR="0" simplePos="0" relativeHeight="1" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">` +
    `<wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="${xFrom}">${across}</wp:positionH>` +
    `<wp:positionV relativeFrom="${yFrom}"><wp:posOffset>${emu(y)}</wp:posOffset></wp:positionV>` +
    `<wp:extent cx="${emu(w)}" cy="${emu(h)}"/><wp:wrap${wrap}${wrap === 'Square' || wrap === 'Tight' ? ' wrapText="bothSides"' : ''}/><wp:docPr id="1" name="P1"/>` +
    '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic>' +
    '<pic:nvPicPr><pic:cNvPr id="1" name="p.png"/><pic:cNvPicPr/></pic:nvPicPr>' +
    '<pic:blipFill><a:blip r:embed="rIdP"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>' +
    `<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${emu(w)}" cy="${emu(h)}"/></a:xfrm><a:prstGeom prst="rect"/></pic:spPr>` +
    '</pic:pic></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>'
  );
};
const t = (text: string): string => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const p = (inner: string, pPr = '', before = 0, after = 0): string =>
  `<w:p><w:pPr>${pPr}<w:spacing w:before="${String(before * 20)}" w:after="${String(after * 20)}" w:line="400" w:lineRule="exact"/></w:pPr>${inner}</w:p>`;
const lines = (key: string, n: number): string =>
  Array.from({ length: n }, (_, i) => p(t(`${key}${String(i + 1)}`))).join('');
const table = (...rows: ReadonlyArray<string>): string =>
  '<w:tbl><w:tblPr><w:tblW w:w="4000" w:type="dxa"/><w:tblLayout w:type="fixed"/><w:tblCellMar><w:left w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid>' +
  rows
    .map((r) => `<w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${r}</w:tc></w:tr>`)
    .join('') +
  '</w:tbl>';

/** How far under a line's top its baseline is: a plain line's at the page's top, 72 down. */
const BASELINE = { word: 0, libreoffice: 0 };
beforeAll(() => {
  for (const profile of ['word', 'libreoffice'] as const) {
    const [page] = pagesOf(p(t('a')), undefined, undefined, profile);
    BASELINE[profile] = Number(/\S+$/.exec(page![0]!)![0]) - 72;
  }
});

/** By the top of each, the lines as {@link pagesOf} gives them. */
const byTop = (a: string, b: string): number => topOf(a) - topOf(b);
const topOf = (row: string): number =>
  Number(
    row
      .replace(/ >\d+$/, '')
      .split(' ')
      .at(-1),
  );

const modeXml = (mode: 14 | 15): string =>
  `<w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="${String(mode)}"/></w:compat>`;

/** A body as a document of a mode, laid out. */
function laidOut(
  body: string,
  mode?: 14 | 15,
  layoutProfile: 'libreoffice' | 'word' = 'libreoffice',
  header?: string,
): ReturnType<typeof layoutStyledDocument> {
  const flow = Ream.parse(
    buildDocxFromBody(
      `${body}<w:sectPr>${header ? '<w:headerReference w:type="default" r:id="rId10"/>' : ''}${PAGE}</w:sectPr>`,
      {
        images: { rIdP: PNG },
        ...(header ? { headerXml: header, headerImages: { rIdP: PNG } } : {}),
        ...(mode ? { settingsXml: modeXml(mode) } : {}),
      },
    ),
  ).flow;
  return layoutStyledDocument(flow.body, {
    registry: FontRegistry.fromBytes(FONTS),
    ...flowRenderOptions(flow),
    layoutProfile,
  });
}

/**
 * What each page shows: a line as its text at its top, and where it starts if
 * not at the margin; a picture as `[pic]` at its left and top.
 */
function pagesOf(
  body: string,
  header?: string,
  mode?: 14 | 15,
  layoutProfile: 'libreoffice' | 'word' = 'libreoffice',
): Array<Array<string>> {
  const laid = laidOut(body, mode, layoutProfile, header);
  return laid.pages.map((page) =>
    page.commands
      .flatMap((c) => {
        const item = c as unknown as {
          type: string;
          line: { tokens: ReadonlyArray<{ kind: string; text?: string }> };
          originX: number;
          baselineY: number;
          x: number;
          y: number;
        };
        if (item.type === 'image') {
          return [
            { y: item.y, s: `[pic] ${String(Math.round(item.x))} ${String(Math.round(item.y))}` },
          ];
        }
        if (item.type !== 'line') return [];
        // In a cell the picture is a line of its own.
        if (item.line.tokens.some((k) => k.kind === 'image')) {
          return [{ y: item.baselineY - 40, s: `[pic] ${String(Math.round(item.originX))}` }];
        }
        const text = item.line.tokens
          .map((k) => k.text ?? '')
          .join('')
          .trim();
        const top = item.baselineY - BASELINE[layoutProfile];
        const across = item.originX > 73 ? ` >${String(Math.round(item.originX))}` : '';
        return text ? [{ y: top, s: `${text} ${String(Math.round(top * 10) / 10)}${across}` }] : [];
      })
      .sort((a, b) => a.y - b.y)
      .map((r) => r.s),
  );
}

describe('a drawing wrapped top and bottom (§20.4.2.20)', () => {
  it('stands where its anchor says across the column, the text below it', () => {
    expect(pagesOf(p(picture({ x: 200 }) + t('a')) + p(t('b')))).toEqual([
      ['[pic] 272 72', 'a 112', 'b 132'],
    ]);
    expect(pagesOf(p(picture({ x: 'right' }) + t('a')))).toEqual([['[pic] 460 72', 'a 112']]);
    expect(pagesOf(p(picture({ x: 100, xFrom: 'page' }) + t('a')))).toEqual([
      ['[pic] 100 72', 'a 112'],
    ]);
  });

  it('leaves the lines above it where they are, and sends one that would touch it below', () => {
    const body = p(picture({ y: 30 }) + t('a')) + lines('b', 3);
    expect(pagesOf(body)).toEqual([['a 72', '[pic] 72 102', 'b1 142', 'b2 162', 'b3 182']]);
    // Its stand-off counts: 10 pt above and below.
    const off = p(picture({ y: 30, off: 10 }) + t('a')) + lines('b', 2);
    expect(pagesOf(off)).toEqual([['a 72', '[pic] 72 102', 'b1 152', 'b2 172']]);
  });

  it('keeps the space before a paragraph it moves, under it', () => {
    const body = p(picture({ y: 25 }) + t('a')) + p(t('b'), '', 12);
    expect(pagesOf(body)).toEqual([['a 72', '[pic] 72 97', 'b 149']]);
  });

  it('moves nothing where it stands off the column', () => {
    const body = p(picture({ w: 40, x: 10, xFrom: 'page' }) + t('a'));
    expect(pagesOf(body)).toEqual([['[pic] 10 72', 'a 72']]);
  });

  it('moves the lines set before its paragraph that it reaches up to', () => {
    const body = lines('a', 2) + p(picture({ y: -15 }) + t('b')) + p(t('c'));
    expect(pagesOf(body)).toEqual([['a1 72', '[pic] 72 97', 'a2 137', 'b 157', 'c 177']]);
  });

  it('goes on to the next page with a paragraph that finds no room under it', () => {
    const body = lines('a', 30) + p(picture() + t('b')) + p(t('c'));
    expect(pagesOf(body)[1]).toEqual(['[pic] 72 72', 'b 112', 'c 132']);
    // Under a line of its paragraph it stays, and the text goes on overleaf.
    const under = lines('a', 30) + p(picture({ y: 20 }) + t('b')) + p(t('c'));
    const [first, second] = pagesOf(under);
    expect(first!.slice(-2)).toEqual(['b 672', '[pic] 72 692']);
    expect(second).toEqual(['c 72']);
  });

  it('leaves no line of its paragraph alone above it at the foot of a page', () => {
    // Three lines, the first of which has room above the picture.
    const three = Array.from({ length: 3 }, () => 'word '.repeat(17).trim()).join(' ');
    const words = (page: ReadonlyArray<string>): number =>
      page.filter((s) => s.startsWith('word')).length;
    const at = (pPr: string): Array<Array<string>> =>
      pagesOf(lines('a', 30) + p(picture({ y: 20 }) + t(three), pPr));
    expect(at('').map(words)).toEqual([0, 3]);
    expect(at('')[1]!.map((s) => s.replace(/word /g, ''))).toEqual([
      '72',
      '[pic] 72 92',
      '132',
      '152',
    ]);
    expect(at('<w:widowControl w:val="0"/>').map(words)).toEqual([1, 2]);
  });

  it('stays between the margins in mode 15, where the text places it and wraps around it', () => {
    const up = (f: Picture): string => p(t('a')) + p(picture({ y: -60, ...f }) + t('b'));
    expect(pagesOf(up({}), undefined, 14)).toEqual([['[pic] 72 32', 'a 72', 'b 92']]);
    expect(pagesOf(up({}), undefined, 15)).toEqual([['[pic] 72 72', 'a 112', 'b 132']]);
    expect(pagesOf(up({ yFrom: 'line' }), undefined, 15)[0]![0]).toBe('[pic] 72 72');
    expect(pagesOf(up({ wrap: 'Square', x: 300 }), undefined, 15)[0]).toContain('[pic] 372 72');
    // …not one the text runs through, nor one placed from the page or its margins.
    expect(pagesOf(up({ wrap: 'None' }), undefined, 15)[0]![0]).toBe('[pic] 72 32');
    expect(pagesOf(up({ yFrom: 'margin' }), undefined, 15)[0]![0]).toBe('[pic] 72 12');
    // At the foot of the page it ends on the bottom margin: 720.
    const down = lines('a', 28) + p(picture({ y: 80 }) + t('b'));
    expect(pagesOf(down, undefined, 14)[0]!.at(-1)).toBe('[pic] 72 712');
    expect(pagesOf(down, undefined, 15)[0]!.at(-1)).toBe('[pic] 72 680');
  });

  it('stands over a whole table, not between its rows', () => {
    const body =
      p(picture({ y: 45 }) + t('a')) + table(...['r', 's', 'u'].map((k) => p(t(k)))) + p(t('z'));
    expect(pagesOf(body)).toEqual([['a 72', '[pic] 72 117', 'r 157', 's 177', 'u 197', 'z 217']]);
  });

  it('stands across a table cell as its anchor says', () => {
    const at = (x: number | 'right'): string | undefined =>
      pagesOf(table(p(picture({ w: 40, x }) + t('a'))))[0]![0];
    expect(at(30)).toBe('[pic] 102');
    // A cell 200 pt wide.
    expect(at('right')).toBe('[pic] 232');
  });

  it('sends the text of a header below it', () => {
    const [page] = pagesOf(p(t('body')), p(picture({ x: 200 }) + t('h')));
    expect(page!.slice(0, 2)).toEqual(['[pic] 272 36', 'h 76']);
  });

  it('leaves the page break of the cell paragraph it is anchored in standing', () => {
    const body =
      p(t('a')) + table(p(picture({ w: 40 }) + t('b'), '<w:pageBreakBefore/>')) + p(t('c'));
    expect(pagesOf(body)).toEqual([['a 72'], ['[pic] 72', 'b 112', 'c 132']]);
  });
});

describe('a drawing wrapped top and bottom in Word (probes tab, tac, tad, sqa and sqg)', () => {
  const word = (body: string, mode: 14 | 15): Array<Array<string>> =>
    pagesOf(body, undefined, mode, 'word');

  it('keeps the space before under it at the top of a page, which mode 15 drops', () => {
    const top = (inner: string): string =>
      p(t('a')) + p(inner + t('b'), '<w:pageBreakBefore/>', 12) + p(t('c'));
    expect(word(top(''), 15)[1]).toEqual(['b 72', 'c 92']);
    expect(word(top(picture()), 15)[1]).toEqual(['[pic] 72 72', 'b 124', 'c 144']);
    // Not in LibreOffice.
    expect(pagesOf(top(picture()), undefined, 15)[1]).toEqual(['[pic] 72 72', 'b 112', 'c 132']);
  });

  it('moves a line whose space after it reaches up to mode 14, not in mode 15', () => {
    const over = p(t('a'), '', 0, 12) + p(picture({ y: -8 }) + t('b'));
    expect(word(over, 14)).toEqual([['[pic] 72 96', 'a 136', 'b 168']]);
    expect(word(over, 15)).toEqual([['a 72', '[pic] 72 96', 'b 136']]);
    // Its own paragraph's too.
    const own = p(picture({ y: 25 }) + t('a'), '', 0, 12) + p(t('b'));
    expect(word(own, 14)).toEqual([['[pic] 72 97', 'a 137', 'b 169']]);
    expect(word(own, 15)).toEqual([['a 72', '[pic] 72 97', 'b 137']]);
  });

  it('stands on a whole twip up to mode 14, and reaches into a line that ends a little below one', () => {
    // Lines of 20.02 pt, 400.4 twips, and of 20.03, 400.6: the drawing under
    // the first stands on 400, over its foot, and under the second on 401.
    const line = (multiple: number): string =>
      `<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="${String(multiple)}" w:lineRule="auto"/></w:pPr>${t('a')}</w:p>`;
    const moved = (mode: 14 | 15): Array<boolean> =>
      Array.from({ length: 24 }, (_, i) => {
        const [page] = word(line(240 + i) + p(picture() + t('b')), mode);
        return page![0]!.startsWith('[pic]');
      });
    expect(new Set(moved(14))).toEqual(new Set([true, false]));
    expect(new Set(moved(15))).toEqual(new Set([false]));
  });

  const three = [t('word'), t('word'), t('word')].join('<w:r><w:br/></w:r>');
  const words = (page: ReadonlyArray<string>): number =>
    page.filter((s) => s.startsWith('word')).length;

  it('leaves a line of its paragraph alone above it at the foot of a page up to mode 14', () => {
    const at = (y: number, pPr = ''): string => lines('a', 29) + p(picture({ y }) + three, pPr);
    expect(word(at(20), 14).map(words)).toEqual([1, 2]);
    expect(word(at(20), 15).map(words)).toEqual([0, 3]);
    // …but not of one that keeps its lines together.
    expect(word(at(20, '<w:keepLines/>'), 14).map(words)).toEqual([0, 3]);
  });

  it('takes the heading kept with its paragraph to the next page with it in mode 15', () => {
    const at = (inner: string): string =>
      lines('a', 28) + p(t('h'), '<w:keepNext/>') + p(inner + three);
    const headingOn = (pages: ReadonlyArray<ReadonlyArray<string>>): number =>
      pages.findIndex((page) => page.some((s) => s.startsWith('h ')));
    expect(headingOn(word(at(picture({ y: 20 })), 15))).toBe(1);
    expect(headingOn(word(at(picture({ y: 20 })), 14))).toBe(0);
    expect(headingOn(pagesOf(at(picture({ y: 20 })), undefined, 15))).toBe(0);
  });

  it('is passed by a table row by row up to mode 14, whole in mode 15', () => {
    const body =
      p(picture({ y: 65 }) + t('a')) + table(p(t('r')), p(t('s')), p(t('u'))) + p(t('b'));
    expect(word(body, 14)).toEqual([['a 72', 'r 92', 's 112', '[pic] 72 137', 'u 177', 'b 197']]);
    expect(word(body, 15)).toEqual([['a 72', '[pic] 72 137', 'r 177', 's 197', 'u 217', 'b 237']]);
  });
});

describe('a heading kept with a paragraph that a drawing is anchored in (§17.3.1.14)', () => {
  it('goes with it to the next page, wherever the drawing stands', () => {
    for (const profile of ['word', 'libreoffice'] as const) {
      const body =
        lines('a', 31) + p(t('h'), '<w:keepNext/>') + p(picture({ wrap: 'None', x: 300 }) + t('b'));
      const [, second] = pagesOf(body, undefined, 15, profile);
      expect(second!.filter((s) => !s.startsWith('[pic]'))).toEqual(['h 72', 'b 92']);
    }
  });
});

describe('lines set before a drawing the text wraps at its sides (§20.4.2.17, probes sqa, sqp)', () => {
  const beside = (f: Picture = {}): string => picture({ wrap: 'Square', ...f });

  it('stand beside it where it reaches them, and it stays where it stood', () => {
    // One line over it reached, and two; the one above them is not.
    const body = (y: number): string =>
      p(t('a')) + p(t('b')) + p(t('c')) + p(beside({ y }) + t('d')) + p(t('e'));
    for (const profile of ['word', 'libreoffice'] as const) {
      expect(pagesOf(body(-10), undefined, 15, profile)).toEqual([
        ['a 72', 'b 92', '[pic] 72 122', 'c 112 >152', 'd 132 >152', 'e 152 >152'].sort(byTop),
      ]);
      expect(pagesOf(body(-30), undefined, 15, profile)).toEqual([
        ['a 72', 'b 92 >152', '[pic] 72 102', 'c 112 >152', 'd 132 >152', 'e 152'].sort(byTop),
      ]);
    }
  });

  it('are reached by its stand-off as by itself', () => {
    const body = p(t('a')) + p(beside({ off: 9 }) + t('b')) + p(t('c'));
    expect(pagesOf(body, undefined, 15, 'word')).toEqual([
      ['a 72 >152', 'b 92 >152', '[pic] 72 92', 'c 112 >152'],
    ]);
  });

  it('are broken anew to the room they have, and push its paragraph down, not it', () => {
    // A line of 460 pt in 468: beside the picture it takes a second.
    const long = 'word '.repeat(17).trim();
    const [page] = pagesOf(p(t(long)) + p(beside({ y: -10, h: 60 }) + t('b')), undefined, 15);
    const rows = page!.map((r) => r.replace(/^(word ?)+/, 'words '));
    expect(rows).toEqual(['words 72 >152', '[pic] 72 82', 'words 92 >152', 'b 112 >152']);
  });

  it('have the space after a paragraph of them up to mode 14, but beside a tight one', () => {
    const body = (wrap: 'Square' | 'Tight'): string =>
      p(t('a'), '', 0, 12) + p(beside({ y: -8, wrap }) + t('b'));
    const first = (wrap: 'Square' | 'Tight', mode: 14 | 15): string =>
      pagesOf(body(wrap), undefined, mode, 'word')[0]!.find((r) => r.startsWith('a'))!;
    expect(first('Square', 14)).toBe('a 72 >152');
    expect(first('Square', 15)).toBe('a 72');
    expect(first('Tight', 14)).toBe('a 72');
  });

  it('stand beside one on every page, however many pages have one', () => {
    // More of them than the pagination runs again: each page has its own pin.
    const body = Array.from({ length: 20 }, (_, i) => {
      const k = String(i);
      return (
        p(t(`a${k}`), i > 0 ? '<w:pageBreakBefore/>' : '') + p(beside({ y: -10 }) + t(`b${k}`))
      );
    }).join('');
    expect(pagesOf(body, undefined, 15, 'word')).toEqual(
      Array.from({ length: 20 }, (_, i) => [
        `a${String(i)} 72 >152`,
        '[pic] 72 82',
        `b${String(i)} 92 >152`,
      ]),
    );
  });

  it('move the pages after them, whose own drawings are set again where they come', () => {
    // Beside the first picture the paragraph over it takes a line more, and one
    // line goes on to the second page: the second picture stands a line lower.
    const long = 'word '.repeat(15).trim();
    const second = (before: string): ReadonlyArray<string> =>
      pagesOf(
        p(t(long)) +
          p(before + t('b')) +
          lines('c', 30) +
          p(t('d')) +
          p(beside({ y: -10 }) + t('e')) +
          p(t('f')),
        undefined,
        15,
        'word',
      )[1]!;
    expect(second('')).toEqual(['d 72 >152', '[pic] 72 82', 'e 92 >152', 'f 112 >152']);
    expect(second(beside({ y: -10, h: 30 }))).toEqual([
      'c30 72',
      'd 92 >152',
      '[pic] 72 102',
      'e 112 >152',
      'f 132 >152',
    ]);
  });
});

describe('drawings with text at their sides, at a page’s foot and beside each other (probes sqr, sqs)', () => {
  const beside = (f: Picture = {}): string => picture({ wrap: 'Square', ...f });
  /** Each page's rows, those of `lines` left out. */
  const rest = (pages: ReadonlyArray<ReadonlyArray<string>>): Array<Array<string>> =>
    pages.map((page) => page.filter((r) => !/^x\d+ /.test(r)));

  it('take their paragraph to the next page where they would rise over lines in mode 15', () => {
    // 30 lines to y 672, a picture 100 pt tall on the 31st: it passes 720.
    const body = lines('x', 30) + p(beside({ h: 100 }) + t('a')) + p(t('b'));
    const [first, second] = pagesOf(body, undefined, 15, 'word');
    expect(first).toHaveLength(30);
    expect(second).toEqual(['a 72 >152', '[pic] 72 72', 'b 92 >152']);
    // LibreOffice holds it on the page, over the lines, …
    const held = pagesOf(body, undefined, 15);
    expect(rest(held)).toEqual([['[pic] 72 620', 'a 672 >152', 'b 692 >152']]);
    expect(held[0]!.filter((r) => r.startsWith('x') && r.endsWith('>152'))).toHaveLength(3);
    // …unless they have no room beside it.
    const wide = lines('x', 30) + p(beside({ w: 464, h: 100 }) + t('a'));
    for (const profile of ['word', 'libreoffice'] as const) {
      expect(rest(pagesOf(wide, undefined, 15, profile))).toEqual([[], ['[pic] 72 72', 'a 172']]);
    }
    // Up to mode 14 it hangs off the text area.
    expect(rest(pagesOf(body, undefined, 14, 'word'))).toEqual([
      ['a 672 >152', '[pic] 72 672', 'b 692 >152'],
    ]);
  });

  it('take it along in LibreOffice too where it has four drawings, one behind the text', () => {
    // tdf115719.docx: two boxes with 100 pt between them, and two shapes more.
    const two = beside({ w: 150, h: 100 }) + beside({ w: 218, x: 250, h: 100 });
    const more = picture({ wrap: 'None', x: 10 }).replace('behindDoc="0"', 'behindDoc="1"');
    const wide = two.replaceAll('distL="0" distR="0"', `distL="${emu(25)}" distR="${emu(25)}"`);
    const pages = (inner: string): number =>
      pagesOf(lines('x', 30) + p(inner + t('a')), undefined, 15).length;
    expect(pages(wide)).toBe(1);
    expect(pages(wide + picture({ wrap: 'None', x: 20 }) + more)).toBe(2);
  });

  it('hang below the margin up to mode 14 with a word in the 21 pt between two of them', () => {
    // Our probe sqt, case 1: the paragraph went overleaf with both.
    const two = beside({ w: 215, h: 100 }) + beside({ w: 232, x: 236, h: 100 });
    const [first, second] = pagesOf(lines('x', 30) + p(two + t('a')), undefined, 14, 'word');
    expect(first).toContain('a 672 >287');
    expect(first).toContain('[pic] 72 672');
    expect(second).toBeUndefined();
  });

  it('are held on the page where they stand clear of the lines before, by mode', () => {
    const body = lines('x', 5) + p(beside({ h: 100, y: 700 }) + t('a')) + p(t('b'));
    for (const profile of ['word', 'libreoffice'] as const) {
      // In mode 15 over the bottom margin; before that on the paper.
      expect(rest(pagesOf(body, undefined, 15, profile))).toEqual([
        ['a 172', 'b 192', '[pic] 72 620'],
      ]);
      expect(rest(pagesOf(body, undefined, 14, profile))).toEqual([
        ['a 172', 'b 192', '[pic] 72 692'],
      ]);
    }
  });

  it('leave a line the room between two of them', () => {
    const two = (gap: number): string =>
      p(beside({ w: 150 }) + beside({ w: 318 - gap, x: 150 + gap }) + t('a')) + p(t('b'));
    expect(pagesOf(two(100), undefined, 15, 'word')).toEqual([
      ['a 72 >222', '[pic] 72 72', '[pic] 322 72', 'b 92 >222'],
    ]);
    // None is left between these.
    expect(pagesOf(two(10), undefined, 15, 'word')).toEqual([
      ['[pic] 72 72', '[pic] 232 72', 'a 112', 'b 132'],
    ]);
  });

  describe('and a room too narrow for a word (probes sqh, sqi, sqj, sqk, sqr and sqs)', () => {
    /** The paragraph's lines beside a drawing 60 pt tall that leaves `room` at its right. */
    const at = (
      room: number,
      words: string,
      mode: 14 | 15,
      {
        profile = 'word',
        wrap = 'Square',
        x = 0,
      }: {
        profile?: 'word' | 'libreoffice';
        wrap?: 'Square' | 'Tight';
        x?: number;
      } = {},
    ): ReadonlyArray<string> =>
      pagesOf(
        p(picture({ wrap, x, w: 468 - x - room, h: 60 }) + t(words)),
        undefined,
        mode,
        profile,
      )[0]!.filter((r) => !r.startsWith('[pic]'));

    it('take a word that fits in it, down to a quarter of an inch', () => {
      expect(at(28, 'ab cd', 15)).toEqual(['ab 72 >512', 'cd 92 >512']);
      expect(at(18.1, 'i i i i i i i', 15)).toEqual([
        'i i i 72 >522',
        'i i i 92 >522',
        'i 112 >522',
      ]);
      expect(at(17.9, 'i i i i i i i', 15)).toEqual(['i i i i i i i 132']);
      // Up to mode 14 less beside one the text hugs, in LibreOffice in all.
      expect(at(12, 'i i', 14, { wrap: 'Tight' })).toEqual(['i i 72 >528']);
      expect(at(12, 'i i', 15, { wrap: 'Tight' })).toEqual(['i i 132']);
      expect(at(12, 'i i', 15, { profile: 'libreoffice' })).toEqual(['i i 72 >528']);
    });

    it('leave one that does not to the lines below the drawing, with all after it', () => {
      for (const profile of ['word', 'libreoffice'] as const) {
        expect(at(28, 'ab longer cd', 15, { profile })).toEqual(['ab 72 >512', 'longer cd 132']);
      }
      // Past one the text hugs by whole lines: 20 pt each here.
      expect(at(28, 'longer cd', 14, { wrap: 'Tight' })).toEqual(['longer cd 132']);
    });

    it('break it by letters up to mode 14, and go on beside its last ones', () => {
      expect(at(28, 'ab abcdefghijkl i cd', 14)).toEqual([
        'ab 72 >512',
        'abcd 92 >512',
        'efghi 112 >512',
        'jkl i cd 132',
      ]);
      // One that has a line to itself below is not broken there.
      expect(at(28, 'ab ab ab longer', 14).slice(2)).toEqual(['ab 112 >512', 'longer 132']);
      expect(at(28, 'ab abcdefghijkl', 14, { profile: 'libreoffice' })).toEqual([
        'ab 72 >512',
        'abcdefghijkl 132',
      ]);
    });

    it('take the one at the other side of the drawing, and leave this one blank', () => {
      for (const mode of [14, 15] as const) {
        expect(at(200, 'longer words', mode, { x: 25 })).toEqual(['longer words 72 >340']);
      }
      // None of the two holds it: not broken up to mode 14 either.
      expect(at(28, 'abcdefghijkl', 14, { x: 28 })).toEqual(['abcdefghijkl 132']);
      expect(at(28, 'abcdefghijkl', 15, { x: 28 })).toEqual(['abcdefghijkl 132']);
    });
  });

  it('narrow no line of their paragraph on the next page', () => {
    const words = 'word '.repeat(80).trim();
    const [, second] = pagesOf(
      lines('x', 30) + p(beside({ w: 300, h: 48 }) + t(words), '<w:widowControl w:val="0"/>'),
      undefined,
      15,
      'word',
    );
    // 468 pt hold at least 15 of them, the 168 beside the picture 6 at most.
    expect(second![0]!.match(/word/g)!.length).toBeGreaterThanOrEqual(15);
  });
});

// §17.3.1.12 — our probe sqh, 27 cases printed by Word for Mac in modes 14 and
// 15 and by LibreOffice. The picture is 150 pt wide at the column's left edge,
// so its room begins at 222; the lines are 20 pt.
describe('an indent of lines beside a drawing', () => {
  /** Where the first two lines beside the picture begin. */
  const starts = (
    ind: string,
    mode: 14 | 15,
    profile: 'word' | 'libreoffice' = 'word',
  ): Array<number> => {
    const body = p(
      picture({ wrap: 'Square', w: 150, h: 60 }) + t('word '.repeat(60)),
      `<w:ind ${ind}/>`,
    );
    return pagesOf(body, undefined, mode, profile)[0]!
      .filter((r) => r.startsWith('word'))
      .slice(0, 2)
      .map((r) => Number(/>(\d+)$/.exec(r)?.[1] ?? 72));
  };

  it('counts from the column’s edge in Word: only what passes the drawing shows', () => {
    for (const mode of [14, 15] as const) {
      expect(starts('w:left="400"', mode)).toEqual([222, 222]);
      expect(starts('w:left="4000"', mode)).toEqual([272, 272]);
      expect(starts('w:left="-400"', mode)).toEqual([222, 222]);
      // A first line's own comes on top.
      expect(starts('w:left="720" w:firstLine="360"', mode)).toEqual([240, 222]);
    }
  });

  it('hangs out from the left indent, up to mode 14 from where the room begins', () => {
    expect(starts('w:left="720" w:hanging="360"', 15)).toEqual([222, 222]);
    expect(starts('w:left="4000" w:hanging="360"', 15)).toEqual([254, 272]);
    expect(starts('w:left="720" w:hanging="360"', 14)).toEqual([240, 222]);
    expect(starts('w:left="4000" w:hanging="2000"', 14)).toEqual([322, 272]);
  });

  it('moves over by the drawing in LibreOffice, where the paragraph begins before its end', () => {
    for (const mode of [14, 15] as const) {
      expect(starts('w:left="400"', mode, 'libreoffice')).toEqual([242, 242]);
      expect(starts('w:left="720" w:hanging="360"', mode, 'libreoffice')).toEqual([240, 258]);
      expect(starts('w:left="4000" w:hanging="2000"', mode, 'libreoffice')).toEqual([322, 422]);
      expect(starts('w:left="4000" w:hanging="360"', mode, 'libreoffice')).toEqual([254, 272]);
      expect(starts('w:left="-400"', mode, 'libreoffice')).toEqual([222, 222]);
    }
  });

  it('has the tab after a hanging mark go to a stop counted from the same place', () => {
    const at = (ind: string, mode: 14 | 15, profile: 'word' | 'libreoffice' = 'word'): number => {
      const body = p(
        `${picture({ wrap: 'Square', w: 150, h: 60 })}${t('-')}<w:r><w:tab/></w:r>${t('x')}`,
        `<w:ind ${ind}/>`,
      );
      const line = laidOut(body, mode, profile)
        .pages[0]!.commands.flatMap((c) => (c.type === 'line' ? [c] : []))
        .find((c) => c.line.tokens.some((token) => token.kind === 'text' && token.tab));
      const tab = line!.line.tokens.findIndex((token) => token.kind === 'text' && token.tab);
      const before = line!.line.tokens.slice(0, tab + 1).reduce((w, token) => w + token.widthPt, 0);
      return Math.round(line!.originX + before);
    };
    // The grid of 36 pt from the column's edge, 72, or from the room's, 222.
    expect(at('w:left="720" w:hanging="360"', 15)).toBe(252);
    expect(at('w:left="720" w:hanging="360"', 14)).toBe(258);
    expect(at('w:left="720" w:hanging="360"', 14, 'libreoffice')).toBe(258);
    // The left indent is a stop where the mark stands before it.
    expect(at('w:left="4000" w:hanging="360"', 15)).toBe(272);
    expect(at('w:left="4000" w:hanging="360"', 14)).toBe(438);
  });
});

// §17.3.3.1 `w:br @w:clear` — our probes clr and cls, printed by Word for Mac
// and by LibreOffice. The lines here are 20 pt, the column 468.
describe('a line break that goes on below the drawings beside its line', () => {
  const br = (clear?: string): string =>
    `<w:r><w:br${clear === undefined ? '' : ` w:type="textWrapping" w:clear="${clear}"`}/></w:r>`;
  const left = (h = 60): string => picture({ wrap: 'Square', w: 100, h });
  const right = (h = 60): string => picture({ wrap: 'Square', w: 100, h, x: 368 });
  const middle = picture({ wrap: 'Square', w: 100, h: 60, x: 184 });
  /** Where the line after the break stands, and the paragraph after it. */
  const after = (
    pictures: string,
    clear?: string,
    mode: 14 | 15 = 15,
    profile: 'word' | 'libreoffice' = 'word',
  ): Array<string> => {
    const body = p(pictures + t('a') + br(clear) + t('b')) + p(t('z'));
    return pagesOf(body, undefined, mode, profile)[0]!.filter((r) => /^[bz] /.test(r));
  };

  it('clears the side it names, or both', () => {
    for (const profile of ['word', 'libreoffice'] as const) {
      const to = (pictures: string, clear?: string) => after(pictures, clear, 15, profile);
      expect(to(left(), 'left')).toEqual(['b 132', 'z 152']);
      expect(to(left(), 'right')).toEqual(['b 92 >172', 'z 112 >172']);
      expect(to(left(), 'all')).toEqual(['b 132', 'z 152']);
      expect(to(left())).toEqual(['b 92 >172', 'z 112 >172']);
      expect(to(right(), 'left')).toEqual(['b 92', 'z 112']);
      expect(to(right(), 'right')).toEqual(['b 132', 'z 152']);
      expect(to(left() + right(100), 'left')).toEqual(['b 132', 'z 152']);
      expect(to(left() + right(100), 'right')).toEqual(['b 172', 'z 192']);
      expect(to(left(100) + right(), 'right')).toEqual(['b 132 >172', 'z 152 >172']);
      expect(to(left() + right(100), 'all')).toEqual(['b 172', 'z 192']);
      expect(to(middle, 'right')).toEqual(['b 132', 'z 152']);
      expect(to('', 'all')).toEqual(['b 92', 'z 112']);
    }
  });

  it('goes on beyond a drawing in the middle in Word, on the next line in LibreOffice', () => {
    for (const clear of [undefined, 'left']) {
      expect(after(middle, clear)).toEqual(['b 72 >356', 'z 92']);
      expect(after(middle, clear, 15, 'libreoffice')).toEqual(['b 92', 'z 112']);
    }
  });

  it('goes down by whole lines past a drawing the text hugs, after mode 14', () => {
    const tight = picture({ wrap: 'Tight', w: 100, h: 50 });
    expect(after(tight, 'all', 15)).toEqual(['b 132', 'z 152']);
    expect(after(tight, 'all', 14)).toEqual(['b 122', 'z 142']);
  });

  it('leaves the line it opens empty where it ends its paragraph', () => {
    const body = p(left() + t('a') + br('all')) + p(t('z'));
    expect(pagesOf(body, undefined, 15, 'word')[0]).toContain('z 152');
  });

  it('is written back as it was read', () => {
    const read = readDocx(buildDocxFromBody(p(t('a') + br('left') + t('b') + br() + t('c'))));
    const [first] = read.doc.body;
    const runs = first?.kind === 'paragraph' ? first.paragraph.runs : [];
    expect(runs.map((r) => [r.text, r.clearBreak])).toEqual([
      ['a', undefined],
      ['\n', 'left'],
      ['b', undefined],
      ['\n', undefined],
      ['c', undefined],
    ]);
    const xml = new TextDecoder().decode(
      OpcPackage.open(writeDocx(read.doc).bytes).getPart('word/document.xml'),
    );
    expect(xml.match(/<w:br[^>]*>/g)).toEqual([
      '<w:br w:type="textWrapping" w:clear="left"/>',
      '<w:br/>',
    ]);
  });
});
