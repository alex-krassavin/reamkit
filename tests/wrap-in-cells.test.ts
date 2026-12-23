import { readFileSync } from 'node:fs';

import { beforeAll, describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import { buildTinyPng } from './fixtures/build-png';
import { flowRenderOptions } from '@/core/converter/project';
import { Ream } from '@/core/converter/ream';
import { FontRegistry } from '@/core/font';
import { layoutStyledDocument } from '@/layout/styled-layout';

// §20.4.2.17/18/20 — the text of a table's cell round the drawings anchored in it,
// as Word for Mac and LibreOffice set it (probes cwc, cwd and cwe in
// .git/wip-wsym/cw, 87 cases in compatibility modes 14 and 15). Lines are exact
// 20 pt here, a word of five letters is about 33 pt and a blank 3, and the table
// begins at the margins: x 72, y 72, its first cell 200 pt wide.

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
  readonly x?: number | 'right' | 'bottom' | 'top';
  readonly y?: number;
  readonly from?: 'column' | 'margin' | 'page';
  readonly wrap?: 'Square' | 'TopAndBottom' | 'None';
  /** The stand-off at the foot. */
  readonly under?: number;
  readonly inCell?: 0 | 1;
}
const picture = (f: Picture = {}): string => {
  const { w = 60, h = 50, x = 0, y = 0, from = 'column', wrap = 'Square', under = 0 } = f;
  const { inCell = 1 } = f;
  const across =
    typeof x === 'number' ? `<wp:posOffset>${emu(x)}</wp:posOffset>` : `<wp:align>${x}</wp:align>`;
  const down = from === 'column' ? 'paragraph' : from;
  return (
    `<w:r><w:drawing><wp:anchor distT="0" distB="${emu(under)}" distL="0" distR="0" simplePos="0" relativeHeight="1" behindDoc="0" locked="0" layoutInCell="${String(inCell)}" allowOverlap="1">` +
    `<wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="${from}">${across}</wp:positionH>` +
    `<wp:positionV relativeFrom="${down}"><wp:posOffset>${emu(y)}</wp:posOffset></wp:positionV>` +
    `<wp:extent cx="${emu(w)}" cy="${emu(h)}"/><wp:wrap${wrap}${wrap === 'Square' ? ' wrapText="bothSides"' : ''}/><wp:docPr id="1" name="P1"/>` +
    '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic>' +
    '<pic:nvPicPr><pic:cNvPr id="1" name="p.png"/><pic:cNvPicPr/></pic:nvPicPr>' +
    '<pic:blipFill><a:blip r:embed="rIdP"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>' +
    `<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${emu(w)}" cy="${emu(h)}"/></a:xfrm><a:prstGeom prst="rect"/></pic:spPr>` +
    '</pic:pic></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>'
  );
};
const t = (text: string): string => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const p = (inner: string, before = 0, after = 0): string =>
  `<w:p><w:pPr><w:spacing w:before="${String(before * 20)}" w:after="${String(after * 20)}" w:line="400" w:lineRule="exact"/></w:pPr>${inner}</w:p>`;
const lines = (key: string, n: number): string =>
  Array.from({ length: n }, (_, i) => p(t(`${key}${String(i + 1)}`))).join('');
const words = (n: number): string => Array.from({ length: n }, () => 'nnnnn').join(' ');

interface Row {
  readonly height?: number;
  readonly exact?: boolean;
  readonly align?: 'center' | 'bottom';
  readonly margin?: number;
}
/** A table of one row and two cells, 200 and 100 pt wide. */
const row = (first: string, second = p(t('two')), f: Row = {}): string => {
  const { height, exact = false, align, margin = 0 } = f;
  const mar = `<w:tblCellMar><w:left w:w="${String(margin * 20)}" w:type="dxa"/><w:right w:w="${String(margin * 20)}" w:type="dxa"/></w:tblCellMar>`;
  const cell = (w: number, content: string): string =>
    `<w:tc><w:tcPr><w:tcW w:w="${String(w * 20)}" w:type="dxa"/>${align ? `<w:vAlign w:val="${align}"/>` : ''}</w:tcPr>${content}</w:tc>`;
  const trPr =
    height === undefined
      ? ''
      : `<w:trPr><w:trHeight w:val="${String(height * 20)}" w:hRule="${exact ? 'exact' : 'atLeast'}"/></w:trPr>`;
  return (
    `<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/><w:tblInd w:w="0" w:type="dxa"/><w:tblLayout w:type="fixed"/>${mar}</w:tblPr><w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="2000"/></w:tblGrid>` +
    `<w:tr>${trPr}${cell(200, first)}${cell(100, second)}</w:tr></w:tbl>`
  );
};

type Profile = 'word' | 'libreoffice';
const modeXml = (mode: 14 | 15): string =>
  `<w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="${String(mode)}"/></w:compat>`;

const BASELINE: Record<Profile, number> = { word: 0, libreoffice: 0 };
beforeAll(() => {
  for (const profile of ['word', 'libreoffice'] as const) {
    BASELINE[profile] = topOf(pagesOf(p(t('a')), 15, profile)[0]![0]!) - 72;
  }
});
const topOf = (item: string): number => Number(item.split(' ').at(-1));

/** What each page shows, down it: `n*3 132 72` for three words at x and y, `[pic] 72 72`. */
function pagesOf(
  body: string,
  mode: 14 | 15 = 15,
  layoutProfile: Profile = 'word',
  { header, right = 72 }: { readonly header?: string; readonly right?: number } = {},
) {
  const refs = header ? '<w:headerReference w:type="default" r:id="rId10"/>' : '';
  const size = PAGE.replace('w:right="1440"', `w:right="${String(right * 20)}"`);
  const { flow } = Ream.parse(
    buildDocxFromBody(`${body}<w:sectPr>${refs}${size}</w:sectPr>`, {
      images: { rIdP: PNG },
      settingsXml: modeXml(mode),
      ...(header ? { headerXml: header, headerImages: { rIdP: PNG } } : {}),
    }),
  );
  const laid = layoutStyledDocument(flow.body, {
    registry: FontRegistry.fromBytes(FONTS),
    ...flowRenderOptions(flow),
    layoutProfile,
  });
  const at = (n: number): string => String(Math.round(n));
  return laid.pages.map((page) =>
    page.commands
      .flatMap((c): Array<{ x: number; y: number; s: string }> => {
        if (c.type === 'image') {
          return [{ x: c.x, y: c.y, s: `[pic] ${at(c.x)} ${at(c.y)}` }];
        }
        if (c.type !== 'line') return [];
        const text = c.line.tokens
          .map((k) => (k.kind === 'text' ? k.text : ''))
          .join('')
          .trim();
        if (!text) return [];
        const y = c.baselineY - BASELINE[layoutProfile];
        const n = text.split(' ').length;
        const said = /^(nnnnn ?)+$/.test(text) ? `n*${String(n)}` : text;
        return [{ x: c.originX, y, s: `${said} ${at(c.originX)} ${at(y)}` }];
      })
      .sort((a, b) => Math.round(a.y) - Math.round(b.y) || a.x - b.x)
      .map((r) => r.s),
  );
}
const page = (body: string, mode?: 14 | 15, profile?: Profile): Array<string> =>
  pagesOf(body, mode, profile)[0]!;
/** …without the row's second cell. */
const cell = (body: string, mode?: 14 | 15, profile?: Profile): Array<string> =>
  page(body, mode, profile).filter((s) => !s.startsWith('two'));

describe('the text of a cell beside a drawing of it', () => {
  it('goes round it at its sides, and across the cell again below it', () => {
    for (const profile of ['word', 'libreoffice'] as const) {
      for (const mode of [14, 15] as const) {
        const at = cell(row(p(picture({ w: 50 }) + t(words(16)))), mode, profile);
        expect(at).toEqual([
          '[pic] 72 72',
          'n*4 122 72',
          'n*4 122 92',
          'n*4 122 112',
          'n*4 72 132',
        ]);
      }
    }
  });

  it('stands on one baseline at both sides of one in the middle', () => {
    const at = cell(row(p(picture({ x: 70, h: 40 }) + t(words(12)))) + p(t('end')));
    expect(at).toEqual([
      'n*2 72 72',
      '[pic] 142 72',
      'n*2 202 72',
      'n*2 72 92',
      'n*2 202 92',
      'n*4 72 112',
      'end 72 132',
    ]);
  });

  it('stands as the same text does in a column as wide', () => {
    const square = (f: Picture = {}): string => picture({ w: 50, ...f });
    const under = (f: Picture = {}): string => picture({ wrap: 'TopAndBottom', ...f });
    const bodies = [
      p(t(words(8)), 0, 8) + p(square({ y: 10 }) + t(words(20)), 12, 6) + p(t(words(6)), 9),
      p(t('a')) + p(under({ y: 25 }) + t('b')) + p(t('c'), 12),
      p(under({ y: 25 }) + t('a'), 0, 5) + p(t('b'), 12) + p(t('c'), 3, 3),
      p(under({ y: 25 }) + t('a'), 0, 12) + p(t('b'), 5),
      p(t(words(12)), 0, 6) + p(under({ y: -25 }) + t('b'), 10),
      p(t(words(12)), 0, 6) + p(square({ y: -35, x: 70 }) + t(words(9)), 10),
      p(square() + t('a')) + p(square({ x: 100 }) + t(words(9))),
    ];
    for (const profile of ['word', 'libreoffice'] as const) {
      for (const mode of [14, 15] as const) {
        for (const body of bodies) {
          expect(cell(row(body), mode, profile)).toEqual(
            pagesOf(body, mode, profile, { right: 340 })[0],
          );
        }
      }
    }
  });

  it('goes below one that leaves it no room, and one wrapped top and bottom', () => {
    expect(cell(row(p(picture({ w: 190 }) + t('a'))))).toEqual(['[pic] 72 72', 'a 72 122']);
    const under = p(t('a')) + p(picture({ wrap: 'TopAndBottom', x: 60, y: 10 }) + t('b'));
    // The line it stands clear of stays above it.
    expect(cell(row(under))).toEqual(['a 72 72', '[pic] 132 102', 'b 72 152']);
    const clear = p(t('a')) + p(picture({ wrap: 'TopAndBottom', x: 60, y: 20 }) + t('b'));
    expect(cell(row(clear))).toEqual(['a 72 72', 'b 72 92', '[pic] 132 112']);
  });

  it('is broken anew where a drawing of a later paragraph reaches up to it', () => {
    const body = p(t(words(6))) + p(picture({ x: 140, y: -20 }) + t('b'));
    // It hangs from the third line's place, beside the second.
    expect(cell(row(body))).toEqual(['n*5 72 72', 'n*1 72 92', '[pic] 212 92', 'b 72 112']);
    // One line, which gives a word up to the next beside it; and it stays.
    const more = p(t(words(5))) + p(picture({ x: 140, y: -20 }) + t('b'));
    expect(cell(row(more))).toEqual(['n*3 72 72', '[pic] 212 72', 'n*2 72 92', 'b 72 112']);
  });

  it('keeps the space before a paragraph over it, the drawing hanging from its top', () => {
    const body = p(t('a')) + p(picture({ h: 30 }) + t('b'), 10);
    expect(cell(row(body))).toEqual(['a 72 72', '[pic] 72 92', 'b 132 102']);
  });
});

describe('a drawing the text of a cell goes round', () => {
  it('is held in the cell: between its edges, and under its top', () => {
    const at = (f: Picture, margin = 0): string =>
      cell(row(p(picture(f) + t('a')), undefined, { margin })).find((s) => s.startsWith('[pic]'))!;
    expect(at({ x: -20 })).toBe('[pic] 72 72');
    expect(at({ x: 180 })).toBe('[pic] 212 72');
    expect(at({ x: -20 }, 10)).toBe('[pic] 72 72');
    expect(at({ x: -5 }, 10)).toBe('[pic] 77 72');
    expect(at({ x: 180 }, 10)).toBe('[pic] 212 72');
    expect(at({ y: -15 })).toBe('[pic] 72 72');
    expect(at({ x: 20, w: 230 })).toBe('[pic] 72 72');
    // One the text runs over stands where it says.
    expect(at({ x: -20, y: -15, wrap: 'None' })).toBe('[pic] 52 57');
  });

  it('counts from the whole cell for the page, and from its content for the margin', () => {
    const at = (from: 'column' | 'margin' | 'page'): string =>
      cell(row(p(picture({ from, x: 5 }) + t('a')), undefined, { margin: 10 })).find((s) =>
        s.startsWith('[pic]'),
      )!;
    expect(at('page')).toBe('[pic] 77 72');
    expect(at('margin')).toBe('[pic] 87 72');
    expect(at('column')).toBe('[pic] 87 72');
  });

  it('is what the row is as tall as, its stand-off below with it from mode 15 on', () => {
    const after = (f: Picture, mode: 14 | 15, profile?: Profile): number =>
      topOf(page(row(p(picture(f) + t('a'))) + p(t('end')), mode, profile).at(-1)!);
    expect(after({ h: 100 }, 14)).toBe(172);
    expect(after({ h: 100, under: 10 }, 14)).toBe(172);
    expect(after({ h: 100, under: 10 }, 15)).toBe(182);
    expect(after({ h: 100, under: 10 }, 15, 'libreoffice')).toBe(172);
    // One the text runs over is not held by the row.
    expect(after({ h: 100, wrap: 'None' }, 15)).toBe(92);
  });

  it('is set in the cell with the text, but at its top in LibreOffice', () => {
    const body = row(p(picture({ h: 40 }) + t('a')), undefined, { height: 100, align: 'center' });
    expect(cell(body)).toEqual(['[pic] 72 102', 'a 132 102']);
    expect(cell(body, 15, 'libreoffice')).toEqual(['[pic] 72 72', 'a 132 72']);
  });

  it('is drawn whole over a row of an exact height, which cuts the text beside it', () => {
    const body = row(p(picture({ h: 80 }) + t(words(12))), undefined, { height: 40, exact: true });
    const at = page(body + p(t('end')));
    expect(at).toContain('[pic] 72 72');
    // No text after the table goes round it.
    expect(at).toContain('end 72 112');
  });

  it('leaves a line it sends past the foot of such a row out of it', () => {
    const under = picture({ wrap: 'TopAndBottom' });
    const kept = (body: string): ReadonlyArray<string> => {
      const { flow } = Ream.parse(
        buildDocxFromBody(
          `${row(body, undefined, { height: 80, exact: true })}<w:sectPr>${PAGE}</w:sectPr>`,
          { images: { rIdP: PNG }, settingsXml: modeXml(15) },
        ),
      );
      const { rows } = flow.body.flatMap((el) => (el.kind === 'table' ? [el.table] : []))[0]!;
      expect(rows).toHaveLength(1);
      const laid = layoutStyledDocument(flow.body, {
        registry: FontRegistry.fromBytes(FONTS),
        ...flowRenderOptions(flow),
        layoutProfile: 'word',
      });
      return laid.pages[0]!.commands.flatMap((c) =>
        c.type === 'line' && c.clip === undefined && c.unseen !== true
          ? [c.line.tokens.map((k) => (k.kind === 'text' ? k.text : '')).join('')]
          : [],
      );
    };
    expect(kept(p(under + t('a')) + p(t('b')))).toEqual(['a', 'two']);
  });

  it('is drawn in a table of a header', () => {
    const header = row(p(picture({ x: 20 }) + t('h')));
    expect(pagesOf(p(t('body')), 15, 'word', { header })[0]).toContain('[pic] 92 36');
  });

  it('leaves the text after the table alone in a turned cell too', () => {
    const turned = row(p(picture({ h: 100 }) + t('a')), undefined, { height: 40 }).replace(
      '</w:tcPr>',
      '<w:textDirection w:val="btLr"/></w:tcPr>',
    );
    expect(page(turned + p(t('end')))).toContain('end 72 112');
  });

  it('stands in its cell whatever layoutInCell says from mode 15 on', () => {
    const body = lines('x', 2) + row(p(picture({ from: 'page', x: 10, inCell: 0 }) + t('a')));
    expect(page(body, 15)).toContain('[pic] 82 112');
    expect(page(body, 14)).toContain('[pic] 10 0');
    const over = body.replace(/<wp:wrapSquare[^>]*>/, '<wp:wrapNone/>');
    expect(page(over, 15)).toContain('[pic] 82 112');
    expect(page(over, 14)).toContain('[pic] 10 0');
  });

  it('sets a table in the cell to its right where that has room, or below', () => {
    const inner = (w: number): string =>
      `<w:tbl><w:tblPr><w:tblW w:w="${String(w * 20)}" w:type="dxa"/><w:tblInd w:w="0" w:type="dxa"/><w:tblLayout w:type="fixed"/><w:tblCellMar><w:left w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar></w:tblPr><w:tblGrid><w:gridCol w:w="${String(w * 20)}"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="${String(w * 20)}" w:type="dxa"/></w:tcPr>${p(t('in'))}</w:tc></w:tr></w:tbl>`;
    const body = (w: number): string => row(p(picture() + t('a')) + inner(w) + p(t('z')));
    expect(cell(body(120))).toEqual(['[pic] 72 72', 'a 132 72', 'in 132 92', 'z 132 112']);
    expect(cell(body(160))).toEqual(['[pic] 72 72', 'a 132 72', 'in 72 122', 'z 72 142']);
    expect(cell(body(120), 15, 'libreoffice')).toContain('in 72 122');
    // …and one before it that it reaches up to.
    const before = p(t('a')) + inner(120) + p(picture({ h: 30, y: -10 }) + t('z'));
    expect(cell(row(before))).toEqual(['a 72 72', 'in 132 92', '[pic] 72 102', 'z 132 112']);
  });
});

describe('a row a page break cuts beside a drawing', () => {
  it('takes the drawing with its paragraph', () => {
    // 32 lines to the page; the drawing hangs from the row's 34th.
    const body = row(lines('a', 33) + p(picture({ w: 50, h: 30 }) + t(words(9)), 6));
    const [, second] = pagesOf(body);
    expect(second).toEqual(['a33 72 72', '[pic] 72 92', 'n*4 122 98', 'n*4 122 118', 'n*1 72 138']);
  });

  it('breaks before one the page has no room for', () => {
    const body = row(lines('a', 30) + p(picture({ w: 50, h: 60 }) + t(words(20))) + p(t('z')));
    const [first, second] = pagesOf(body);
    expect(first!.at(-1)).toBe('a30 72 652');
    expect(second!.slice(0, 2)).toEqual(['[pic] 72 72', 'n*4 122 72']);
  });

  it('goes on whole where that is its first line', () => {
    const body = lines('x', 30) + row(p(picture({ w: 50, h: 60 }) + t(words(20))));
    expect(pagesOf(body)[1]!.slice(0, 2)).toEqual(['[pic] 72 72', 'n*4 122 72']);
    // …with the cell beside it, though that one's words have room.
    const two = row(p(picture({ w: 50, h: 60 }) + t('a')), lines('b', 6));
    const [first, second] = pagesOf(lines('x', 30) + two);
    expect(first!.at(-1)).toBe('x30 72 652');
    expect(second!.slice(0, 3)).toEqual(['[pic] 72 72', 'a 122 72', 'b1 272 72']);
  });

  it('begins the next page with the drawing, whatever stood over it', () => {
    const over = (f: Picture): string => p(picture({ ...f, h: 40 }) + t('b'));
    const second = (last: string, f: Picture): Array<string> =>
      pagesOf(row(lines('a', 31) + last + over(f)))[1]!;
    const spaced = p(t('last'), 0, 15);
    expect(second(spaced, {})).toEqual(['[pic] 72 72', 'b 132 72']);
    expect(second(spaced, { wrap: 'TopAndBottom' })).toEqual(['[pic] 72 72', 'b 72 112']);
    // It cannot reach up to the page before.
    expect(second(p(t('last')), { x: 140, y: -5 })).toEqual(['b 72 72', '[pic] 212 72']);
  });

  it('counts the two halves of a line as one for widow control', () => {
    // Two baselines have room, each parted in two, and the third does not.
    const body = row(lines('a', 30) + p(picture({ x: 70, h: 40 }) + t(words(11))));
    const [first, second] = pagesOf(body);
    expect(first!.at(-1)).toBe('a30 72 652');
    expect(second![0]).toBe('n*2 72 72');
  });

  it('is as tall on each page as the drawings there', () => {
    const body = row(lines('a', 33) + p(picture({ h: 90 }) + t('b'))) + p(t('end'));
    const [, second] = pagesOf(body);
    expect(second).toEqual(['a33 72 72', '[pic] 72 92', 'b 132 92', 'end 72 182']);
  });
});
