import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildPptx } from './fixtures/build-pptx';
import type { PageItem, ShapeItem } from '@/layout/page-doc';
import type { LayoutProfile } from '@/layout/styled-layout';
import { FontRegistry } from '@/core/font';
import { Ream } from '@/core/converter/ream';
import { paintPlan } from '@/layout/page-doc';
import { layoutStyledDocument } from '@/layout/styled-layout';

// §20.1.8.33 `a:gradFill` in a slide's table: in a cell, in a part of the table's
// style, on the ground of the style (`a:tblBg`) and on the table itself. By the
// thumbnail PowerPoint left in bnc480256.pptx, whose styles have a sweep of the theme
// for their ground, and by LibreOffice's pages of that deck and of two decks of ours.

const FONTS = { regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')) };
const EMU = 12700;
const STYLE = '{11111111-1111-1111-1111-111111111111}';
const solid = (hex: string, alpha = ''): string =>
  `<a:solidFill><a:srgbClr val="${hex}">${alpha}</a:srgbClr></a:solidFill>`;
/** A sweep, mixed evenly for its third stop, that runs down unless told otherwise. */
const sweep = (angle = 90): string =>
  '<a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="FF0000"/></a:gs>' +
  '<a:gs pos="50000"><a:srgbClr val="800080"/></a:gs>' +
  `<a:gs pos="100000"><a:srgbClr val="0000FF"/></a:gs></a:gsLst><a:lin ang="${angle * 60000}" scaled="0"/></a:gradFill>`;
const cell = (fill = '', attrs = ''): string =>
  `<a:tc ${attrs}><a:txBody><a:bodyPr/><a:lstStyle/><a:p/></a:txBody><a:tcPr>${fill}</a:tcPr></a:tc>`;

/** A table at 100, 50 pt whose cells are 100 pt wide and 40 pt high, with a style of these parts. */
function deck(
  rows: ReadonlyArray<ReadonlyArray<string>>,
  parts = '',
  own = '',
  themeFill = solid('00FF00'),
  themeEffects = '',
): Uint8Array {
  const columns = rows[0]!.map(() => `<a:gridCol w="${100 * EMU}"/>`).join('');
  const body = rows.map((cells) => `<a:tr h="${40 * EMU}">${cells.join('')}</a:tr>`).join('');
  const styles =
    '<a:tblStyleLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" def="">' +
    `<a:tblStyle styleId="${STYLE}" styleName="Ours">${parts}</a:tblStyle></a:tblStyleLst>`;
  return buildPptx(
    [
      '<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="4" name="T"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>' +
        `<p:xfrm><a:off x="${100 * EMU}" y="${50 * EMU}"/><a:ext cx="${200 * EMU}" cy="${80 * EMU}"/></p:xfrm>` +
        '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl>' +
        `<a:tblPr bandRow="1">${own}<a:tableStyleId>${STYLE}</a:tableStyleId></a:tblPr>` +
        `<a:tblGrid>${columns}</a:tblGrid>${body}</a:tbl></a:graphicData></a:graphic></p:graphicFrame>`,
    ],
    {
      presentationRels:
        '<Relationship Id="rIdTs" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/tableStyles" Target="tableStyles.xml"/>',
      media: { 'ppt/tableStyles.xml': new TextEncoder().encode(styles) },
      layoutMaster: {
        themeFmt: `<a:fillStyleLst>${solid('FFFFFF')}${themeFill}${solid('FFFFFF')}</a:fillStyleLst>${themeEffects}`,
      },
    },
  );
}
const ground = (fill: string): string => `<a:tblBg>${fill}</a:tblBg>`;
const part = (name: string, fill: string): string =>
  `<a:${name}><a:tcStyle><a:tcBdr/>${fill}</a:tcStyle></a:${name}>`;

async function itemsOf(
  file: Uint8Array,
  layoutProfile: LayoutProfile = 'word',
): Promise<ReadonlyArray<PageItem>> {
  const { flow } = Ream.parse(file);
  const registry = FontRegistry.fromBytes(FONTS);
  const { pages } = await layoutStyledDocument(flow.body, { ...flow, registry, layoutProfile });
  return pages[0]!.commands;
}
const sweptIn = (items: ReadonlyArray<PageItem>): ReadonlyArray<ShapeItem> =>
  items.filter((i): i is ShapeItem => i.type === 'shape' && i.shape.fillGradient !== undefined);

/** The box a sweep is laid in, on the page: left, top, right and foot. */
const laidIn = ({ shape }: ShapeItem): ReadonlyArray<number> => {
  const [a, , , d, e, f] = shape.transform;
  const { minX, minY, maxX, maxY } = shape.gradientBox!;
  return [a * minX + e, d * maxY + f, a * maxX + e, d * minY + f].map(
    (n) => Math.round(n * 10) / 10,
  );
};
const coloursOf = ({ shape }: ShapeItem): ReadonlyArray<string> =>
  shape.fillGradient!.stops.map((s) => s.colorHex);
const flatColours = (items: ReadonlyArray<PageItem>): ReadonlyArray<string> =>
  items.flatMap((i) => (i.type === 'fill' ? [i.fillColorHex] : []));

describe('a sweep of colours in a slide’s table', () => {
  it('runs over its cell, with every row and column the cell spans', async () => {
    const file = deck([
      [cell(sweep()), cell(sweep(0), 'rowSpan="2"')],
      [cell(solid('00FF00')), cell('', 'vMerge="1"')],
      [cell(sweep(), 'gridSpan="2"'), cell('', 'hMerge="1"')],
    ]);
    for (const profile of ['word', 'libreoffice'] as const) {
      const items = await itemsOf(file, profile);
      const swept = sweptIn(items);
      expect(swept.map(laidIn)).toEqual([
        [100, 50, 200, 90],
        [200, 50, 300, 130],
        [100, 130, 300, 170],
      ]);
      expect(swept.map((s) => s.shape.fillGradient!.angle)).toEqual([90, 0, 90]);
      expect(flatColours(items)).toEqual(['00FF00']);
    }
  });

  it('paints before the rules and the cells of one colour', async () => {
    const rule = `<a:lnB w="12700">${solid('000000')}</a:lnB>`;
    const plan = paintPlan(await itemsOf(deck([[cell(rule + sweep()), cell(solid('00FF00'))]])));
    expect(plan.behind.filter((i) => i.type === 'shape')).toHaveLength(1);
    expect(plan.fills).toHaveLength(1);
    expect(plan.borders).toHaveLength(1);
    expect([...plan.shapes, ...plan.ordered.flat()].some((i) => i.type === 'shape')).toBe(false);
  });

  it('runs over each cell where a part of the style has it', async () => {
    const file = deck([[cell(), cell()]], part('wholeTbl', `<a:fill>${sweep()}</a:fill>`));
    expect(sweptIn(await itemsOf(file)).map(laidIn)).toEqual([
      [100, 50, 200, 90],
      [200, 50, 300, 90],
    ]);
  });

  it('runs over the whole table on the ground of its style, seen through a band', async () => {
    const rows = [
      [cell(), cell()],
      [cell(), cell()],
    ];
    const half = '<a:alpha val="50000"/>';
    const file = deck(
      rows,
      ground(`<a:fill>${sweep()}</a:fill>`) +
        part('band1H', `<a:fill>${solid('FFFFFF', half)}</a:fill>`),
    );
    const swept = sweptIn(await itemsOf(file));
    expect(swept.map(laidIn)).toEqual(rows.flat().map(() => [100, 50, 300, 130]));
    expect(coloursOf(swept[0]!)).toEqual(['FF8080', 'C080C0', '8080FF']);
    expect(coloursOf(swept[2]!)).toEqual(['FF0000', '800080', '0000FF']);

    // LibreOffice paints the second of three colours, and the band over that.
    const flat = await itemsOf(file, 'libreoffice');
    expect(sweptIn(flat)).toEqual([]);
    expect(flatColours(flat)).toEqual(['C080C0', '800080']);
  });

  it('takes the ground’s sweep from the theme, in the colour the style names', async () => {
    const themes =
      '<a:gradFill><a:gsLst><a:gs pos="0"><a:schemeClr val="phClr"/></a:gs>' +
      '<a:gs pos="100000"><a:srgbClr val="FFFFFF"/></a:gs></a:gsLst><a:lin ang="16200000" scaled="0"/></a:gradFill>';
    const named = '<a:fillRef idx="2"><a:srgbClr val="FF0000"/></a:fillRef>';
    const file = deck([[cell(), cell('<a:noFill/>')]], ground(named), '', themes);
    const [swept, ...rest] = sweptIn(await itemsOf(file));
    expect(rest).toEqual([]);
    expect(laidIn(swept!)).toEqual([100, 50, 300, 90]);
    expect(coloursOf(swept!).at(0)).toBe('FF0000');
    expect(coloursOf(swept!).at(-1)).toBe('FFFFFF');
    // …of two colours, the first.
    expect(flatColours(await itemsOf(file, 'libreoffice'))).toEqual(['FF0000']);
  });

  it('runs over the whole table that is filled with it, but not in LibreOffice', async () => {
    const file = deck([[cell(), cell(solid('00FF00'))]], '', sweep(0));
    const items = await itemsOf(file);
    expect(sweptIn(items).map(laidIn)).toEqual([[100, 50, 300, 90]]);
    expect(flatColours(items)).toEqual(['00FF00']);
    const plain = await itemsOf(file, 'libreoffice');
    expect(sweptIn(plain)).toEqual([]);
    expect(flatColours(plain)).toEqual(['00FF00']);
  });

  it('tells of the shadow the style’s ground casts', () => {
    const effects =
      '<a:effectStyleLst><a:effectStyle><a:effectLst><a:outerShdw dist="20000" dir="5400000">' +
      '<a:srgbClr val="000000"/></a:outerShdw></a:effectLst></a:effectStyle></a:effectStyleLst>';
    const named = '<a:effectRef idx="1"><a:srgbClr val="FF0000"/></a:effectRef>';
    const file = deck([[cell()]], ground(named), '', solid('00FF00'), effects);
    expect(Ream.parse(file).losses.map((l) => l.detail)).toEqual(['the shadow of a table']);
    expect(Ream.parse(deck([[cell()]], ground(named))).losses).toEqual([]);
  });

  it('is a sweep in HTML, the colour it comes to in Word, and no loss', async () => {
    const file = deck([[cell(sweep()), cell('<a:pattFill prst="pct50"/>')]]);
    const read = Ream.parse(file);
    const html = new TextDecoder().decode(await read.convert('html', { fonts: FONTS }));
    expect(html).toContain('background-image:linear-gradient(180deg,#FF0000 0%,');
    expect(read.losses.map((l) => l.detail)).toEqual([
      'a hatch in a table’s cell is drawn as the tint it comes to',
    ]);
  });
});

// §21.1.3.16 `a:tc@rowSpan` — a merge down is one cell. By LibreOffice's pages of
// table_test2.pptx and tdf149785.pptx.
describe('a merge down in a slide’s banded table', () => {
  const band = (n: number, hex: string): string =>
    part(`band${String(n)}H`, `<a:fill>${solid(hex)}</a:fill>`);
  const bands = band(1, 'AA0000') + band(2, '0000BB');
  const NONE = '<a:noFill/>';
  const fills = (file: Uint8Array): ReadonlyArray<string> =>
    Ream.parse(file).flow.body.flatMap((el) =>
      el.kind === 'table'
        ? el.table.rows.map((row) =>
            row.cells.map(({ properties }) => properties.shading?.colorHex ?? '-').join(' '),
          )
        : [],
    );
  const merge = (first: string, under: string): Uint8Array =>
    deck(
      [
        [cell(first, 'rowSpan="3"'), cell()],
        [cell(under, 'vMerge="1"'), cell()],
        [cell('', 'vMerge="1"'), cell()],
        [cell(), cell()],
      ],
      bands,
    );

  it.each([
    ['of its band', '', '', 'AA0000'],
    ['of its own', solid('00CC00'), solid('123456'), '00CC00'],
    ['none, where it says so', NONE, solid('123456'), '-'],
  ])('is in the fill of the cell that opens it: %s', (_what, first, under, fill) => {
    expect(fills(merge(first, under))).toEqual([
      `${fill} AA0000`,
      `${fill} 0000BB`,
      `${fill} AA0000`,
      '0000BB 0000BB',
    ]);
  });

  it('has one across and down in one fill, and the cells beside it in their own', () => {
    const file = deck(
      [
        [cell('', 'rowSpan="2" gridSpan="2"'), cell('', 'hMerge="1"'), cell()],
        [cell('', 'gridSpan="2" vMerge="1"'), cell('', 'hMerge="1" vMerge="1"'), cell()],
      ],
      bands,
    );
    expect(fills(file)).toEqual(['AA0000 AA0000', 'AA0000 0000BB']);
  });

  it('is so on the page and in a written .docx', async () => {
    const boxes = (await itemsOf(merge('', ''))).flatMap((item) =>
      item.type === 'fill' && item.x === 100 ? [item.fillColorHex] : [],
    );
    expect(boxes).toEqual(['AA0000', 'AA0000', 'AA0000', '0000BB']);
    const docx = await Ream.parse(merge('', '')).convert('docx');
    expect(fills(docx).map((row) => row.split(' ')[0])).toEqual(boxes);
  });
});
