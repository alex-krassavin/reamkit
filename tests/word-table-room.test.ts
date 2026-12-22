import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import { flowRenderOptions } from '@/core/converter/project';
import { Ream } from '@/core/converter/ream';
import { FontRegistry } from '@/core/font';
import { layoutStyledDocument } from '@/layout/styled-layout';

// How wide Word lets a table be and where a floating one stands. The numbers
// are Word for Mac's own, as it printed our probes tca, tcc, tcd, tce and tcf in
// modes 14 and 15: every table's shading from its left edge to its right one, on
// a page whose text runs from 72 to 540, under Word's Normal Table (margins of
// 5.4 pt, an indent of 0).

const FONTS = {
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
};
type Profile = 'word' | 'libreoffice';
type Edges = readonly [left: number, right: number];

const NORMAL_TABLE =
  '<w:style w:type="table" w:default="1" w:styleId="TN"><w:name w:val="Normal Table"/><w:tblPr><w:tblInd w:w="0" w:type="dxa"/>' +
  '<w:tblCellMar><w:left w:w="108" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr></w:style>';
const p = (text = '', pPr = ''): string =>
  `<w:p><w:pPr>${pPr}</w:pPr>${text && `<w:r><w:t>${text}</w:t></w:r>`}</w:p>`;
const jc = (to: string): string => `<w:jc w:val="${to}"/>`;
const ind = (twips: number): string => `<w:tblInd w:w="${String(twips)}" w:type="dxa"/>`;
const at = (place: string): string =>
  `<w:tblpPr w:leftFromText="180" w:rightFromText="180" w:vertAnchor="text" ${place} w:tblpY="1"/>`;
const RULED = `<w:tblBorders>${['top', 'left', 'bottom', 'right', 'insideV'].map((s) => `<w:${s} w:val="single" w:sz="24" w:space="0" w:color="0000FF"/>`).join('')}</w:tblBorders>`;
const FILLS = ['F4B29B', 'CFE4F1'] as const;

interface T {
  /** The grid's width in twips, a third of it the first column. */
  readonly grid: number;
  /** What the cells state, or nothing for `auto`. */
  readonly tcW?: number;
  readonly before?: string;
  readonly place?: string;
  readonly rules?: string;
  readonly tblW?: readonly [type: string, w: number];
  readonly fixed?: boolean;
  readonly says?: string;
}
const table = (o: T): string => {
  const third = (w: number): Edges => [Math.round(w / 3), w - Math.round(w / 3)];
  const cells = third(o.tcW ?? 0).map(
    (w, i) =>
      `<w:tc><w:tcPr><w:tcW w:w="${String(w)}" w:type="${o.tcW ? 'dxa' : 'auto'}"/><w:shd w:val="clear" w:color="auto" w:fill="${FILLS[i]!}"/></w:tcPr>${p(i === 1 ? (o.says ?? 'R') : 'L')}</w:tc>`,
  );
  return (
    `<w:tbl><w:tblPr>${o.before ?? ''}<w:tblW w:w="${String(o.tblW?.[1] ?? 0)}" w:type="${o.tblW?.[0] ?? 'auto'}"/>${o.place ?? ''}${o.rules ?? ''}` +
    `${o.fixed ? '<w:tblLayout w:type="fixed"/>' : ''}</w:tblPr><w:tblGrid>${third(o.grid)
      .map((w) => `<w:gridCol w:w="${String(w)}"/>`)
      .join('')}</w:tblGrid><w:tr>${cells.join('')}</w:tr></w:tbl>`
  );
};
/** A cell of 250 pt holding `inner`, in a table of a fixed layout or an autofit one. */
const cell = (inner: string, fixed = true): string =>
  `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/>${fixed ? '<w:tblLayout w:type="fixed"/>' : ''}</w:tblPr><w:tblGrid><w:gridCol w:w="5000"/></w:tblGrid>` +
  `<w:tr><w:tc><w:tcPr><w:tcW w:w="5000" w:type="dxa"/></w:tcPr>${inner}${p()}</w:tc></w:tr></w:tbl>`;
const compat = (mode: number): string =>
  `<w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="${String(mode)}"/></w:compat>`;
const SECT =
  '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>';

/** From where the shaded columns begin to where they end. */
function edges(body: string, mode: number, layoutProfile: Profile = 'word'): Edges {
  const docx = buildDocxFromBody(p('before') + body + p('after') + SECT, {
    settingsXml: compat(mode),
    stylesXml: NORMAL_TABLE,
  });
  const flow = Ream.parse(docx).flow;
  const { commands } = layoutStyledDocument(flow.body, {
    ...flowRenderOptions(flow),
    registry: FontRegistry.fromBytes(FONTS),
    layoutProfile,
  }).pages[0]!;
  const fills = commands.flatMap((c) =>
    c.type === 'fill' && (FILLS as ReadonlyArray<string>).includes(c.fillColorHex)
      ? [[c.x, c.x + c.width] as const]
      : [],
  );
  return [Math.min(...fills.map((f) => f[0])), Math.max(...fills.map((f) => f[1]))];
}
/** Word's figures are read off its 300 dpi grid. */
const expectEdges = (got: Edges, [left, right]: Edges): void => {
  expect(Math.abs(got[0] - left), `left ${String(got[0])} for ${String(left)}`).toBeLessThan(0.6);
  expect(Math.abs(got[1] - right), `right ${String(got[1])} for ${String(right)}`).toBeLessThan(
    0.6,
  );
};

describe('an autofit table wider than its room', () => {
  const wide: T = { grid: 10160, tcW: 10160 }; // 508 pt on a column of 468

  it('stops at the column from where it begins, up to mode 14 at its last margin past it', () => {
    const cases: ReadonlyArray<readonly [T, Edges, Edges]> = [
      [{ ...wide, place: jc('center') }, [66.7, 545.3], [72, 540]], // tca 1
      [{ ...wide, place: jc('right') }, [66.7, 545.3], [72, 540]], // 2
      [{ ...wide, before: at('w:horzAnchor="margin"') }, [66.7, 545.3], [72, 540]], // 3
      [{ ...wide, place: ind(720) }, [102.7, 545.5], [108, 540]], // 4
      [{ ...wide, place: ind(-400) }, [46.6, 545.5], [52.1, 540]], // 5
    ];
    for (const [t, mode14, mode15] of cases) {
      expectEdges(edges(table(t), 14), mode14);
      expectEdges(edges(table(t), 15), mode15);
    }
  });

  it('counts its rules’ outer sides from mode 15 (tcd 18, 21)', () => {
    expectEdges(edges(table({ ...wide, rules: RULED }), 15), [73.5, 538.5]);
    expectEdges(edges(table({ ...wide, rules: RULED, place: ind(720) }), 15), [109.5, 538.5]);
  });

  it('keeps LibreOffice’s grid, as it does where the grid is no wider', () => {
    // The grid says 1:2 of 508 pt; LibreOffice lets it run past the margin.
    const [left, right] = edges(table(wide), 14, 'libreoffice');
    expect(right - left).toBeCloseTo(508, 1);
  });
});

describe('a table of 100 %', () => {
  const full: T = { grid: 6000, tcW: 6000, tblW: ['pct', 5000] };

  it('reaches past the column by both margins up to mode 14, however it stands (tcd 1-7)', () => {
    for (const t of [full, { ...full, place: jc('center') }, { ...full, place: jc('right') }]) {
      expectEdges(edges(table(t), 14), [66.7, 545.3]);
      expectEdges(edges(table(t), 15), [72, 540]);
    }
    // An indent moves it and takes nothing from its width.
    expectEdges(edges(table({ ...full, place: ind(720) }), 14), [102.7, 581.3]);
    expectEdges(edges(table({ ...full, place: ind(720) }), 15), [108, 576]);
  });

  it('is as wide as the cell’s text in every mode (tcd 12-15)', () => {
    expectEdges(edges(cell(table(full), false), 14), [72, 311.3]);
    expectEdges(edges(cell(table(full), false), 15), [77.4, 316.7]);
  });
});

describe('a table in a cell', () => {
  const long = 'words of a sentence that runs on and on past the end of the cell it stands in';

  it('is laid out as the table around it: in a fixed one by its cells, then its grid (tcc 1-4)', () => {
    expectEdges(edges(cell(table({ grid: 4000, tcW: 2000 })), 14), [72, 172.1]);
    expectEdges(edges(cell(table({ grid: 4000 })), 14), [72, 271.9]);
    expectEdges(edges(cell(table({ grid: 2000, says: long })), 14), [72, 172.1]);
    expectEdges(edges(cell(table({ grid: 5800, tcW: 5800, fixed: true })), 14), [72, 361.9]);
  });

  it('fits its text in an autofit one, within the cell, even where it says it is fixed (tcc 12-15)', () => {
    expectEdges(edges(cell(table({ grid: 2000, says: long }), false), 14), [72, 311.3]);
    const fixed = table({ grid: 5800, tcW: 5800, fixed: true });
    expectEdges(edges(cell(fixed, false), 14), [72, 311.3]);
    // One that states its width grows the cell instead.
    const stated = table({ grid: 5800, tcW: 5800, tblW: ['dxa', 5800] });
    expectEdges(edges(cell(stated, false), 14), [72, 361.9]);
  });
});

describe('where a floating table stands (§17.4.58)', () => {
  const small: T = { grid: 2000, tcW: 2000 };
  const float = (place: string, more: Partial<T> = {}): string =>
    table({ ...small, before: at(place), ...more });

  it('puts its cells’ text in the box it is placed by up to mode 14, then its rules', () => {
    const cases: ReadonlyArray<readonly [string, Edges, Edges]> = [
      ['w:horzAnchor="margin" w:tblpX="1000"', [116.6, 216.5], [121.9, 222]], // tce 1
      ['w:horzAnchor="page" w:tblpX="2000"', [94.6, 194.6], [99.8, 199.9]], // 2
      ['w:horzAnchor="margin" w:tblpXSpec="right"', [445.4, 545.3], [440, 540]], // 3
      ['w:horzAnchor="margin" w:tblpXSpec="center"', [256.1, 355.9], [255.8, 355.8]], // 4
      ['w:horzAnchor="margin" w:tblpXSpec="left"', [66.7, 166.6], [72, 172.1]], // 5
      ['w:horzAnchor="page" w:tblpXSpec="left"', [-5.3, 94.6], [0, 100.1]], // 12
    ];
    for (const [place, mode14, mode15] of cases) {
      expectEdges(edges(float(place), 14), mode14);
      expectEdges(edges(float(place), 15), mode15);
    }
  });

  it('stands a twip short of the offset written, and in LibreOffice at it (probe tfx)', () => {
    for (const from of ['margin', 'page', 'text']) {
      const left = (x: number, profile?: Profile): number =>
        edges(float(`w:horzAnchor="${from}" w:tblpX="${String(x)}"`), 15, profile)[0];
      expect(left(1)).toBeCloseTo(left(0), 6);
      expect(left(201)).toBeCloseTo(left(0) + 10, 6);
      expect(left(201, 'libreoffice')).toBeCloseTo(left(0, 'libreoffice') + 10.05, 6);
    }
  });

  it('is moved by an indent up to mode 14, where an offset places it (tce 17, 19)', () => {
    const offset = 'w:horzAnchor="margin" w:tblpX="1000"';
    expectEdges(edges(float(offset, { place: ind(720) }), 14), [152.6, 252.5]);
    expectEdges(edges(float(offset, { place: ind(720) }), 15), [121.9, 222]);
    const right = 'w:horzAnchor="margin" w:tblpXSpec="right"';
    expectEdges(edges(float(right, { place: ind(720) }), 14), [445.4, 545.3]);
  });

  it('goes by its own alignment to the middle or the right, whatever its place says (tce 18, tcf)', () => {
    const offset = 'w:horzAnchor="margin" w:tblpX="1000"';
    expectEdges(edges(float(offset, { place: jc('right') }), 14), [445.4, 545.3]);
    expectEdges(edges(float(offset, { place: jc('center') }), 14), [256.1, 355.9]);
    expectEdges(edges(float(offset, { place: jc('left') }), 14), [116.6, 216.5]);
    // LibreOffice goes by the place alone.
    const lo = edges(float(offset, { place: jc('right') }), 14, 'libreoffice');
    expect(lo[0]).toBeLessThan(130);
  });

  it('stands within the text of a cell, hanging out of nothing (tce 21-23)', () => {
    for (const mode of [14, 15]) {
      const by = mode === 15 ? 5.4 : 0;
      const offset = edges(cell(float('w:tblpX="500"')), mode);
      expectEdges(offset, [97 + by, 197 + by]);
      const right = edges(cell(float('w:horzAnchor="text" w:tblpXSpec="right"')), mode);
      expect(Math.abs(right[1] - (311.3 + by))).toBeLessThan(1);
    }
  });
});
