import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import { flowRenderOptions } from '@/core/converter/project';
import { Ream } from '@/core/converter/ream';
import { FontRegistry } from '@/core/font';
import { layoutStyledDocument } from '@/layout/styled-layout';
import { readDocx } from '@/word/docx-reader';
import { writeDocx } from '@/word/docx-writer';

// §17.4.28 `w:jc`, §17.4.51 `w:tblInd`, §17.4.1 `w:bidiVisual` — where Word for
// Mac stands a table on the page, in a text box and in a cell, by its mode
// (probes nst, nsb, nsc: 88 cases in modes 14 and 15 each), what a table wider
// than its room does (tbw, tbx), and the empty paragraph that closes a cell
// after one (nsd). Every table here is 100 pt wide in two columns, the first
// shaded F4B29B and the second CFE4F1; the page's text runs from 72 to 540.

const FONTS = {
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
};
type Profile = 'word' | 'libreoffice';

const t = (text: string): string => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const p = (inner: string, pPr = ''): string => `<w:p><w:pPr>${pPr}</w:pPr>${inner}</w:p>`;
const jc = (to: string): string => `<w:jc w:val="${to}"/>`;
const ind = (twips: number): string => `<w:tblInd w:w="${String(twips)}" w:type="dxa"/>`;
const rules = (sz: number): string =>
  `<w:tblBorders>${['top', 'left', 'bottom', 'right', 'insideH', 'insideV'].map((side) => `<w:${side} w:val="single" w:sz="${String(sz)}" w:space="0" w:color="0000FF"/>`).join('')}</w:tblBorders>`;
const margins = (twips: number): string =>
  `<w:tblCellMar><w:left w:w="${String(twips)}" w:type="dxa"/><w:right w:w="${String(twips)}" w:type="dxa"/></w:tblCellMar>`;
const BIDI = '<w:bidiVisual/>';

interface TableXml {
  readonly before?: string; // what tblPr states before tblW
  readonly place?: string; // jc and tblInd
  readonly rules?: string;
  readonly mar?: string;
  readonly w?: number;
}
const table = ({ before = '', place = '', rules: b = '', mar = '', w = 2000 }: TableXml): string =>
  `<w:tbl><w:tblPr>${before}<w:tblW w:w="${String(w)}" w:type="dxa"/>${place}${b}<w:tblLayout w:type="fixed"/>${mar}</w:tblPr>` +
  `<w:tblGrid><w:gridCol w:w="${String(w / 2)}"/><w:gridCol w:w="${String(w / 2)}"/></w:tblGrid><w:tr>` +
  ['F4B29B', 'CFE4F1']
    .map(
      (fill, i) =>
        `<w:tc><w:tcPr><w:tcW w:w="${String(w / 2)}" w:type="dxa"/><w:shd w:val="clear" w:color="auto" w:fill="${fill}"/></w:tcPr>${p(t(i === 0 ? 'L' : 'R'))}</w:tc>`,
    )
    .join('') +
  '</w:tr></w:tbl>';
/** A cell of 250 pt with no margins or rules, holding `inner`. */
const cell = (inner: string): string =>
  `<w:tbl><w:tblPr><w:tblW w:w="5000" w:type="dxa"/><w:tblLayout w:type="fixed"/>${margins(0)}</w:tblPr><w:tblGrid><w:gridCol w:w="5000"/></w:tblGrid>` +
  `<w:tr><w:tc><w:tcPr><w:tcW w:w="5000" w:type="dxa"/></w:tcPr>${inner}</w:tc></w:tr></w:tbl>`;
const EMU = 12700;
/** A text box of 250 pt at 122, with no insets and no outline. */
const box = (inner: string): string =>
  p(
    `<w:r><w:drawing><wp:anchor xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="1" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="page"><wp:posOffset>${String(122 * EMU)}</wp:posOffset></wp:positionH><wp:positionV relativeFrom="page"><wp:posOffset>${String(144 * EMU)}</wp:posOffset></wp:positionV><wp:extent cx="${String(250 * EMU)}" cy="${String(80 * EMU)}"/><wp:wrapNone/><wp:docPr id="1" name="b"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:cNvSpPr/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${String(250 * EMU)}" cy="${String(80 * EMU)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/><a:ln><a:noFill/></a:ln></wps:spPr><wps:txbx><w:txbxContent>${inner}${p('')}</w:txbxContent></wps:txbx><wps:bodyPr wrap="square" lIns="0" tIns="0" rIns="0" bIns="0" anchor="t"><a:noAutofit/></wps:bodyPr></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>`,
  );

interface Item {
  readonly type: string;
  readonly x: number;
  readonly y: number;
  readonly width: number;
  readonly fillColorHex?: string;
  readonly originX: number;
  readonly baselineY: number;
  readonly line: { readonly tokens: ReadonlyArray<{ kind: string; text?: string }> };
}
const compat = (mode: number): string =>
  `<w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="${String(mode)}"/></w:compat>`;
const SECT =
  '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>';

function pagesOf(
  body: string,
  mode = 15,
  profile: Profile = 'word',
): ReadonlyArray<ReadonlyArray<Item>> {
  const docx = buildDocxFromBody(body + SECT, { settingsXml: compat(mode) });
  const flow = Ream.parse(docx).flow;
  return layoutStyledDocument(flow.body, {
    registry: FontRegistry.fromBytes(FONTS),
    ...flowRenderOptions(flow),
    layoutProfile: profile,
  }).pages.map((page) => page.commands as unknown as ReadonlyArray<Item>);
}
const word = (item: Item): string => item.line.tokens.map((tok) => tok.text ?? '').join('');
const baseline = (items: ReadonlyArray<Item>, says: string): number =>
  items.find((c) => c.type === 'line' && word(c) === says)!.baselineY;
/** The left edges of the first column and of the second, as they are drawn. */
const columns = (body: string, mode = 15, profile: Profile = 'word'): [number, number] => {
  const items = pagesOf(body, mode, profile)[0]!;
  const at = (fill: string): number =>
    items.find((c) => c.type === 'fill' && c.fillColorHex === fill)!.x;
  return [at('F4B29B'), at('CFE4F1')];
};
const left = (body: string, mode = 15, profile: Profile = 'word'): number =>
  Math.min(...columns(body, mode, profile));

describe('where a table stands on the page of a Word document', () => {
  it('gives a centred or a right-aligned table no indent (nsb 4-6)', () => {
    for (const by of [400, -400]) {
      expect(left(table({ place: jc('center') + ind(by), mar: margins(0) }))).toBeCloseTo(256, 1);
      expect(left(table({ place: jc('right') + ind(by), mar: margins(0) }))).toBeCloseTo(440, 1);
    }
    expect(left(table({ place: ind(400), mar: margins(0) }))).toBeCloseTo(92, 1);
    expect(left(table({ place: ind(-400), mar: margins(0) }))).toBeCloseTo(52, 1);
  });

  it('hangs a right-aligned one out by its last margin up to mode 14 (nsb 15, nsc 3-7)', () => {
    const right = (mar: number, sz: number, mode: number): number =>
      left(table({ place: jc('right'), mar: margins(mar), rules: rules(sz) }), mode);
    expect(right(108, 12, 14)).toBeCloseTo(445.4, 1);
    expect(right(300, 48, 14)).toBeCloseTo(455, 1);
    // From mode 15 it moves in by half its last border instead.
    expect(right(108, 24, 15)).toBeCloseTo(438.5, 1);
    expect(right(300, 48, 15)).toBeCloseTo(437, 1);
    // LibreOffice stands it at the margin in both.
    expect(
      left(table({ place: jc('right'), mar: margins(300), rules: rules(48) }), 14, 'libreoffice'),
    ).toBeCloseTo(440, 1);
  });

  it('hangs a table of no default style out only where it states an indent (nsb 1-3, nsc 8, 9)', () => {
    expect(left(table({ mar: margins(108) }), 14)).toBeCloseTo(72, 1);
    expect(left(table({ place: ind(0), mar: margins(108) }), 14)).toBeCloseTo(66.6, 1);
    expect(left(table({ place: ind(400), mar: margins(108) }), 14)).toBeCloseTo(86.6, 1);
    expect(left(table({ place: ind(0), mar: margins(108) }), 15)).toBeCloseTo(72, 1);
  });

  it('begins a table that reads from right to left at the right (nsb 7-10, 13, nsc 1, 2, 5, 11, 13)', () => {
    const bidi = (o: TableXml, mode = 15): [number, number] =>
      columns(table({ before: BIDI, mar: margins(108), ...o }), mode);
    // Its first cell is the rightmost.
    expect(bidi({})[0]).toBeCloseTo(490, 1);
    expect(bidi({})[1]).toBeCloseTo(440, 1);
    expect(bidi({ place: jc('right') })[1]).toBeCloseTo(72, 1);
    expect(bidi({ place: ind(400) })[1]).toBeCloseTo(420, 1);
    expect(bidi({ place: jc('center') + ind(400) })[1]).toBeCloseTo(256, 1);
    // Up to mode 14 it hangs out at the right, where it states an indent.
    expect(bidi({}, 14)[1]).toBeCloseTo(440, 1);
    expect(bidi({ place: ind(0) }, 14)[1]).toBeCloseTo(445.4, 1);
    expect(bidi({ place: jc('right') }, 14)[1]).toBeCloseTo(66.6, 1);
    // From mode 15 it stands a whole border in, and at the left right on it.
    expect(bidi({ rules: rules(24) })[1]).toBeCloseTo(437, 1);
    expect(bidi({ rules: rules(48), place: ind(400) })[1]).toBeCloseTo(414, 1);
    expect(bidi({ rules: rules(48), place: jc('right') })[1]).toBeCloseTo(72, 1);
    // LibreOffice does not turn it round.
    expect(columns(table({ before: BIDI }), 15, 'libreoffice')[1]).toBeCloseTo(72, 1);
  });

  it('centres a table wider than the page on it, or hangs it out at the left (tbw 16)', () => {
    const wide = (place: string): number => left(table({ place, w: 12000, mar: margins(0) }));
    expect(wide(jc('center'))).toBeCloseTo(306 - 300, 1);
    expect(wide(jc('right'))).toBeCloseTo(540 - 600, 1);
    expect(wide('')).toBeCloseTo(72, 1);
  });

  it('holds one of no stated width to its room, whatever its grid (tbw 11)', () => {
    const auto = table({ w: 12000, mar: margins(0) })
      .replace('<w:tblW w:w="12000" w:type="dxa"/>', '<w:tblW w:w="0" w:type="auto"/>')
      .replace('<w:tblLayout w:type="fixed"/>', '');
    const [l, r] = columns(auto);
    expect(l).toBeCloseTo(72, 1);
    expect(r).toBeCloseTo(306, 0);
  });
});

describe('where a table stands in a text box (nsb 16-30, nsc 14-18)', () => {
  const inBox = (o: TableXml, mode = 15): number => left(box(table(o)), mode);

  it('stands as on the page, but at the right neither hangs out nor moves in', () => {
    const o = { mar: margins(108), rules: rules(48) };
    expect(inBox({ ...o, place: jc('right') }, 14)).toBeCloseTo(272, 1);
    expect(inBox({ ...o, place: jc('right') }, 15)).toBeCloseTo(272, 1);
    expect(inBox({ ...o, before: BIDI }, 14)).toBeCloseTo(272, 1);
    expect(inBox({ ...o, before: BIDI }, 15)).toBeCloseTo(269, 1);
    expect(inBox(o, 15)).toBeCloseTo(125, 1);
    expect(inBox({ ...o, place: ind(400) }, 14)).toBeCloseTo(136.6, 1);
  });
});

describe('where a table stands in a cell', () => {
  const inCell = (o: TableXml, mode = 15, profile: Profile = 'word'): number =>
    left(cell(p(t('a')) + table(o) + p('')), mode, profile);
  const bare = { mar: margins(0) };

  it('goes by its alignment, and by its indent where that points into the cell (nst 1-8)', () => {
    for (const mode of [14, 15]) {
      for (const profile of ['word', 'libreoffice'] as const) {
        const at = (place: string): number => inCell({ ...bare, place }, mode, profile);
        expect(at('')).toBeCloseTo(72, 1);
        expect(at(jc('center'))).toBeCloseTo(147, 1);
        expect(at(jc('right'))).toBeCloseTo(222, 1);
        expect(at(ind(400))).toBeCloseTo(92, 1);
        expect(at(ind(-400))).toBeCloseTo(72, 1);
        expect(at(jc('center') + ind(400))).toBeCloseTo(147, 1);
      }
    }
  });

  it('never hangs out, and moves in by half its border in every mode (nst 10, nsb 31-36, nsc 19-25)', () => {
    const o = { mar: margins(108), rules: rules(48) };
    for (const mode of [14, 15]) {
      expect(inCell(o, mode)).toBeCloseTo(75, 1);
      expect(inCell({ ...o, place: ind(0) }, mode)).toBeCloseTo(75, 1);
      expect(inCell({ ...o, place: jc('center') }, mode)).toBeCloseTo(147, 1);
      expect(inCell({ ...o, before: BIDI }, mode)).toBeCloseTo(219, 1);
    }
    // At the side it does not begin at, only from mode 15.
    expect(inCell({ ...o, place: jc('right') }, 14)).toBeCloseTo(222, 1);
    expect(inCell({ ...o, place: jc('right') }, 15)).toBeCloseTo(219, 1);
    expect(inCell({ ...o, before: BIDI, place: jc('right') }, 14)).toBeCloseTo(72, 1);
    expect(inCell({ ...o, before: BIDI, place: jc('right') }, 15)).toBeCloseTo(75, 1);
  });

  it('hangs out of it when it is wider (nst 20-23, tbx 8-10)', () => {
    const wide = (place: string): number => inCell({ ...bare, place, w: 6000 });
    expect(wide('')).toBeCloseTo(72, 1);
    expect(wide(jc('center'))).toBeCloseTo(47, 1);
    expect(wide(jc('right'))).toBeCloseTo(22, 1);
  });
});

describe('the empty paragraph that closes a cell after a table (nsd)', () => {
  const pitch = (profile: Profile): number => {
    const items = pagesOf(p(t('a')) + p(t('b')), 15, profile)[0]!;
    return baseline(items, 'b') - baseline(items, 'a');
  };
  /** From the inner table's words to those under the outer one, in lines. */
  const under = (end: string, profile: Profile = 'word'): number => {
    const items = pagesOf(cell(table({ mar: margins(0) }) + end) + p(t('z')), 15, profile)[0]!;
    return (baseline(items, 'z') - baseline(items, 'L')) / pitch(profile);
  };

  it('takes no height, whatever it states', () => {
    for (const pPr of [
      '',
      '<w:spacing w:before="400" w:after="400"/>',
      '<w:rPr><w:sz w:val="72"/></w:rPr>',
      '<w:shd w:val="clear" w:color="auto" w:fill="FFFF00"/>',
    ]) {
      expect(under(p('', pPr))).toBeCloseTo(1, 2);
      expect(under(p('', pPr), 'libreoffice')).toBeCloseTo(1, 2);
    }
  });

  it('has its line with anything in it, and after another empty one', () => {
    expect(under(p(t(' ')))).toBeCloseTo(2, 2);
    expect(under(p('') + p(''))).toBeCloseTo(3, 2);
  });

  it('has it on the page too, where it closes no cell', () => {
    const items = pagesOf(table({ mar: margins(0) }) + p('') + p(t('z')))[0]!;
    expect((baseline(items, 'z') - baseline(items, 'L')) / pitch('word')).toBeCloseTo(2, 2);
  });
});

describe('a page break before the paragraph a cell opens with, in a table that opens it', () => {
  const BREAK = '<w:pageBreakBefore/>';
  const inner = table({ mar: margins(0) }).replace('<w:p><w:pPr>', `<w:p><w:pPr>${BREAK}`);
  const row = (content: string): string =>
    `<w:tr><w:tc><w:tcPr><w:tcW w:w="5000" w:type="dxa"/></w:tcPr>${content}</w:tc></w:tr>`;
  const outer = (...rows: ReadonlyArray<string>): string =>
    cell('').replace(/<w:tr>.*<\/w:tr>/u, rows.map(row).join(''));

  it('takes the row to the next page (nst 25, 26, tbx 8-10)', () => {
    expect(pagesOf(p(t('a')) + outer(inner + p('')))).toHaveLength(2);
    expect(pagesOf(outer(p(t('a')), inner + p('')))).toHaveLength(2);
    // LibreOffice, only of a table's first row.
    expect(pagesOf(p(t('a')) + outer(inner + p('')), 15, 'libreoffice')).toHaveLength(2);
    expect(pagesOf(outer(p(t('a')), inner + p('')), 15, 'libreoffice')).toHaveLength(1);
  });

  it('breaks nothing in a table after a paragraph of the cell (nst 27)', () => {
    expect(pagesOf(outer(p(t('a')), p(t('b')) + inner + p('')))).toHaveLength(1);
  });
});

describe('a table that reads from right to left, written back', () => {
  it('keeps its direction, its cells in the order of the file', () => {
    const body = table({ before: BIDI, place: ind(400) }) + p('');
    const { doc } = readDocx(buildDocxFromBody(body + SECT));
    const again = readDocx(writeDocx(doc).bytes).doc;
    const tables = [doc, again].map((d) => d.body.find((el) => el.kind === 'table')!);
    const [was, is] = tables.map((el) => el.table);
    expect(is!.properties.rightToLeft).toBe(true);
    expect(is!.properties.indentPt).toBe(was!.properties.indentPt);
    const shades = (x: typeof was): Array<string | undefined> =>
      x!.rows[0]!.cells.map((c) => c.properties.shading?.colorHex);
    expect(shades(is)).toEqual(shades(was));
  });
});
