// ECMA-376 Part 1 §17.4.66 — the edge between two rows that a page break
// falls between. Each side of it draws only what that row states: the row
// that ends the page draws its own bottom under it, and the row carried onto
// the next page draws its own top over it, not the bottom of the row above
// it; under a header row repeated there, it meets the header's bottom
// instead. Measured in Word for Mac's PDFs of 2-column, 22-row tables of
// three-line cantSplit rows, broken between the 16th row and the 17th
// (between the 15th and the 16th under a header).

import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import type { BorderItem, PageItem, TextLineItem } from '@/layout/page-doc';
import { Ream } from '@/core/converter/ream';
import { FontRegistry } from '@/core/font';
import { flowRenderOptions } from '@/core/converter/project';
import { layoutStyledDocument } from '@/layout/styled-layout';

const FONTS = {
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
  bold: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Bold.ttf')),
};

const SECTION =
  '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/>' +
  '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr>';

const ROWS = 22;

// The probes' styles: 11pt text, no space after a paragraph, and Word's
// Normal Table margins.
const STYLES =
  '<w:docDefaults><w:rPrDefault><w:rPr><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr></w:rPrDefault>' +
  '<w:pPrDefault><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>' +
  '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>' +
  '<w:style w:type="table" w:default="1" w:styleId="TableNormal"><w:name w:val="Normal Table"/><w:tblPr>' +
  '<w:tblInd w:w="0" w:type="dxa"/><w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="108" w:type="dxa"/>' +
  '<w:bottom w:w="0" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr></w:style>';

const rule = (side: string, color = '000000', sz = 4): string =>
  `<w:${side} w:val="single" w:sz="${sz}" w:space="0" w:color="${color}"/>`;

const para = (text: string): string => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;

/**
 * A 2-column table of {@link ROWS} three-line rows that never break inside;
 * `tblBorders` is the table's own, `own(r)` each cell's tcBorders in row `r`,
 * and `header`, when given, the tcBorders of a one-line header row over them
 * that repeats on every page (w:tblHeader).
 */
function table(tblBorders: string, own: (r: number) => string, header?: string): string {
  let rows =
    header === undefined
      ? ''
      : '<w:tr><w:trPr><w:cantSplit/><w:tblHeader/></w:trPr>' +
        [1, 2]
          .map(
            (c) =>
              `<w:tc><w:tcPr><w:tcW w:w="4680" w:type="dxa"/><w:tcBorders>${header}</w:tcBorders>` +
              `</w:tcPr>${para(`H${c}`)}</w:tc>`,
          )
          .join('') +
        '</w:tr>';
  for (let r = 0; r < ROWS; r++) {
    const tc = (c: number): string =>
      `<w:tc><w:tcPr><w:tcW w:w="4680" w:type="dxa"/>` +
      (own(r) ? `<w:tcBorders>${own(r)}</w:tcBorders>` : '') +
      `</w:tcPr>${para(`R${r + 1}C${c}`)}${para('second line')}${para('third line')}</w:tc>`;
    rows += `<w:tr><w:trPr><w:cantSplit/></w:trPr>${tc(1)}${tc(2)}</w:tr>`;
  }
  return (
    '<w:tbl><w:tblPr><w:tblW w:w="9360" w:type="dxa"/>' +
    (tblBorders ? `<w:tblBorders>${tblBorders}</w:tblBorders>` : '') +
    '<w:tblLayout w:type="fixed"/></w:tblPr>' +
    '<w:tblGrid><w:gridCol w:w="4680"/><w:gridCol w:w="4680"/></w:tblGrid>' +
    rows +
    '</w:tbl>'
  );
}

const sides = (horizontal: string): string => rule('left') + rule('right') + horizontal;

/** Every row states only its bottom; the first one its top as well. */
const bottomOnly = table('', (r) => sides(rule('bottom') + (r === 0 ? rule('top') : '')));

/** Every row states only its top; the last one its bottom as well. */
const topOnly = table('', (r) => sides(rule('top') + (r === ROWS - 1 ? rule('bottom') : '')));

/** The table states every edge, the cells none. */
const inside = table(
  ['top', 'left', 'bottom', 'right', 'insideH', 'insideV'].map((side) => rule(side)).join(''),
  () => '',
);

function pages(tbl: string): ReadonlyArray<ReadonlyArray<PageItem>> {
  const flow = Ream.parse(
    buildDocxFromBody(para('Before the table.') + tbl + para('After the table.') + SECTION, {
      stylesXml: STYLES,
    }),
  ).flow;
  return layoutStyledDocument(flow.body, {
    registry: FontRegistry.fromBytes(FONTS),
    ...flowRenderOptions(flow),
  }).pages.map((p) => p.commands);
}

const textLines = (items: ReadonlyArray<PageItem>): Array<TextLineItem> =>
  items.filter((c): c is TextLineItem => c.type === 'line');

const horizontalRules = (items: ReadonlyArray<PageItem>): Array<BorderItem> =>
  items.filter(
    (c): c is BorderItem => c.type === 'border' && (c.side === 'top' || c.side === 'bottom'),
  );

/** Where a horizontal rule stands, down the page. */
const ruleY = (b: BorderItem): number => (b.side === 'top' ? b.y : b.y + b.height);

/** The text of a line. */
const words = (l: TextLineItem): string =>
  l.line.tokens.map((t) => (t.kind === 'text' ? t.text : '')).join('');

interface Seam {
  /** The row numbers the break falls between: the last on page 1, the first on page 2. */
  readonly rows: readonly [number, number];
  /** Horizontal rules under the last line of page 1. */
  readonly underPage1: number;
  /** Horizontal rules over the first line of page 2. */
  readonly overPage2: number;
  /** The baseline of the first line on page 2. */
  readonly firstBaseline: number;
}

function seam(tbl: string): Seam {
  const [one, two] = pages(tbl);
  if (!one || !two) throw new Error('the table did not break across pages');
  const lines1 = textLines(one);
  const lines2 = textLines(two);
  const last = Math.max(...lines1.map((l) => l.baselineY));
  const first = Math.min(...lines2.map((l) => l.baselineY));
  const rowNumbers = (lines: Array<TextLineItem>): Array<number> =>
    lines.flatMap((l) => /^R(\d+)C1$/.exec(words(l))?.slice(1).map(Number) ?? []);
  return {
    rows: [Math.max(...rowNumbers(lines1)), Math.min(...rowNumbers(lines2))],
    underPage1: horizontalRules(one).filter((b) => ruleY(b) > last).length,
    overPage2: horizontalRules(two).filter((b) => ruleY(b) < first).length,
    firstBaseline: first,
  };
}

describe('the edge a page break falls on (§17.4.66)', () => {
  it('is drawn once, under page 1, when only the row above states it', () => {
    // Word: the line under R16 on page 1, and none over R17 on page 2.
    const s = seam(bottomOnly);
    expect(s.rows[1]).toBe(s.rows[0] + 1);
    expect(s.underPage1).toBe(2);
    expect(s.overPage2).toBe(0);
  });

  it('is drawn once, over page 2, when only the row below states it', () => {
    // Word: page 1 left open under R16, the line over R17 on page 2.
    const s = seam(topOnly);
    expect(s.rows[1]).toBe(s.rows[0] + 1);
    expect(s.underPage1).toBe(0);
    expect(s.overPage2).toBe(2);
  });

  it("is drawn on both pages when it is the table's inside border", () => {
    // Word: insideH under R16 on page 1 and over R17 on page 2.
    const s = seam(inside);
    expect(s.rows[1]).toBe(s.rows[0] + 1);
    expect(s.underPage1).toBe(2);
    expect(s.overPage2).toBe(2);
  });

  it('gives a line it does not draw over page 2 no room', () => {
    // Word: R17's text stands 0.48pt higher on page 2 when no line is drawn
    // over it than when its own half-point top is.
    expect(seam(topOnly).firstBaseline - seam(bottomOnly).firstBaseline).toBeCloseTo(0.5, 2);
  });
});

describe('the edge under a header row repeated on the next page (§17.4.49, §17.4.66)', () => {
  // The header: a black top and sides, and the bottom each probe gives it.
  const header = (bottom: string): string => rule('top') + rule('left') + rule('right') + bottom;
  const red3 = rule('bottom', 'FF0000', 24);
  const red05 = rule('bottom', 'FF0000', 4);
  const blue1 = rule('bottom', '0000FF', 8);
  const green05 = rule('top', '00AA00', 4);
  const green3 = rule('top', '00AA00', 24);

  /** The rules between the repeated header and the first row under it on page 2. */
  function underHeader(tbl: string): { rules: Array<string>; firstBaseline: number } {
    const two = pages(tbl)[1];
    if (!two) throw new Error('the table did not break across pages');
    const lines = textLines(two);
    const at = (pick: (l: TextLineItem) => boolean): number => lines.find(pick)!.baselineY;
    const head = at((l) => words(l) === 'H1');
    const first = at((l) => /^R\d+C1$/.test(words(l)));
    return {
      rules: horizontalRules(two)
        .filter((b) => ruleY(b) > head && ruleY(b) < first)
        .map((b) => `${b.borderColorHex} ${b.borderSizePt}pt`),
      firstBaseline: first,
    };
  }

  it("is the header's bottom when the row states no top", () => {
    // Word: the header's 3pt red bottom, not the 1pt blue bottom of the row
    // the carried row followed on page 1.
    expect(underHeader(table('', () => sides(blue1), header(red3))).rules).toEqual([
      'FF0000 3pt',
      'FF0000 3pt',
    ]);
  });

  it("is the heavier of the header's bottom and the row's own top", () => {
    // Word: the 3pt red header bottom over a 0.5pt green top, and a 3pt
    // green top over a 0.5pt red header bottom.
    expect(underHeader(table('', () => sides(green05 + blue1), header(red3))).rules).toEqual([
      'FF0000 3pt',
      'FF0000 3pt',
    ]);
    expect(underHeader(table('', () => sides(green3 + blue1), header(red05))).rules).toEqual([
      '00AA00 3pt',
      '00AA00 3pt',
    ]);
  });

  it('is nothing under a header with no bottom, and takes no room', () => {
    // Word: no line, and the row's text 3.12pt higher than under the 3pt one.
    const bare = underHeader(table('', () => sides(blue1), header('')));
    expect(bare.rules).toEqual([]);
    const ruled = underHeader(table('', () => sides(blue1), header(red3)));
    expect(ruled.firstBaseline - bare.firstBaseline).toBeCloseTo(3, 2);
  });
});
