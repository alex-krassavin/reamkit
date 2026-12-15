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
 * that repeats on every page (w:tblHeader). Row `long`, when given, has sixty
 * lines instead and may break inside itself, and is at least `minPt` tall when
 * that is given (w:trHeight).
 */
function table(
  tblBorders: string,
  own: (r: number) => string,
  header?: string,
  long?: number,
  minPt?: number,
): string {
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
    const rest =
      r === long
        ? Array.from({ length: 59 }, (_, i) => para(`line ${i + 2}`)).join('')
        : para('second line') + para('third line');
    const tc = (c: number): string =>
      `<w:tc><w:tcPr><w:tcW w:w="4680" w:type="dxa"/>` +
      (own(r) ? `<w:tcBorders>${own(r)}</w:tcBorders>` : '') +
      `</w:tcPr>${para(`R${r + 1}C${c}`)}${rest}</w:tc>`;
    const trPr =
      r !== long
        ? '<w:trPr><w:cantSplit/></w:trPr>'
        : minPt !== undefined
          ? `<w:trPr><w:trHeight w:val="${minPt * 20}"/></w:trPr>`
          : '';
    rows += `<w:tr>${trPr}${tc(1)}${tc(2)}</w:tr>`;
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

/** The pages of the table, after a paragraph `beforePt` below the top margin. */
function pages(tbl: string, beforePt = 0): ReadonlyArray<ReadonlyArray<PageItem>> {
  const lead =
    `<w:p><w:pPr><w:spacing w:before="${Math.round(beforePt * 20)}"/></w:pPr>` +
    '<w:r><w:t>Before the table.</w:t></w:r></w:p>';
  const flow = Ream.parse(
    buildDocxFromBody(lead + tbl + para('After the table.') + SECTION, {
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
  /** The rules under the last line of page 1, as colour and width. */
  readonly closing: Array<string>;
  /** The rules over the first line of page 2, as colour and width. */
  readonly opening: Array<string>;
  /** How far down page 1 its lowest rule reaches. */
  readonly page1Foot: number;
  /** Where page 1's horizontal rules stand, down the page, each once. */
  readonly page1Rules: Array<number>;
}

const named = (b: BorderItem): string => `${b.borderColorHex} ${b.borderSizePt}pt`;

function seam(tbl: string, beforePt = 0): Seam {
  const [one, two] = pages(tbl, beforePt);
  if (!one || !two) throw new Error('the table did not break across pages');
  const lines1 = textLines(one);
  const lines2 = textLines(two);
  const last = Math.max(...lines1.map((l) => l.baselineY));
  const first = Math.min(...lines2.map((l) => l.baselineY));
  const rowNumbers = (lines: Array<TextLineItem>): Array<number> =>
    lines.flatMap((l) => /^R(\d+)C1$/.exec(words(l))?.slice(1).map(Number) ?? []);
  const under = horizontalRules(one).filter((b) => ruleY(b) > last);
  const over = horizontalRules(two).filter((b) => ruleY(b) < first);
  return {
    rows: [Math.max(...rowNumbers(lines1)), Math.min(...rowNumbers(lines2))],
    underPage1: under.length,
    overPage2: over.length,
    firstBaseline: first,
    closing: under.map(named),
    opening: over.map(named),
    page1Foot: Math.max(...horizontalRules(one).map((b) => ruleY(b) + b.borderSizePt / 2)),
    page1Rules: [...new Set(horizontalRules(one).map(ruleY))].sort((a, b) => a - b),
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

describe('the edges of a page break inside a row, and of the table on each page (§17.4.66)', () => {
  const green05 = rule('top', '00AA00', 4);
  const blue1 = rule('bottom', '0000FF', 8);
  // The table's own edges, each its own colour and width.
  const edges = (top: string): string =>
    top +
    rule('left') +
    rule('bottom', '800080', 18) +
    rule('right') +
    rule('insideH', 'FF0000', 12) +
    rule('insideV');
  /** Page 1's foot: the bottom margin, 72pt above the foot of the 792pt page. */
  const MARGIN = 720;

  it("draws the row's own bottom under page 1 and its own top over page 2", () => {
    // Word, on a row of sixty lines broken after its 47th: its 1pt blue
    // bottom under the piece on page 1, its 0.5pt green top over the piece on
    // page 2, and that piece's text 0.48pt lower than under no top.
    const ruled = seam(table('', () => sides(green05 + blue1), undefined, 1));
    // R2 starts on page 1 and R3 on page 2: the break is inside R2.
    expect(ruled.rows).toEqual([2, 3]);
    expect(ruled.closing).toEqual(['0000FF 1pt', '0000FF 1pt']);
    expect(ruled.opening).toEqual(['00AA00 0.5pt', '00AA00 0.5pt']);
    const bare = seam(table('', () => sides(blue1), undefined, 1));
    expect(bare.opening).toEqual([]);
    expect(ruled.firstBaseline - bare.firstBaseline).toBeCloseTo(0.5, 2);
    // Word: the line over the row on page 1 stands where it does over a row
    // that is not broken, in the middle of the room the row gives it.
    const whole = seam(table('', () => sides(green05 + blue1)));
    expect(ruled.page1Rules[1]).toBeCloseTo(whole.page1Rules[1]!, 2);
  });

  it("takes the table's own top and bottom, not its insideH, where the cell states none", () => {
    // Word, under a black 0.5pt top, a purple 2.25pt bottom and a red 1.5pt
    // insideH: page 1 closes on the purple line and page 2 opens on the black
    // one, whether the table breaks between rows or inside one.
    for (const long of [undefined, 1]) {
      const s = seam(table(edges(rule('top')), () => '', undefined, long));
      expect(s.closing).toEqual(['800080 2.25pt', '800080 2.25pt']);
      expect(s.opening).toEqual(['000000 0.5pt', '000000 0.5pt']);
      // …in room the page keeps for it.
      expect(s.page1Foot).toBeLessThanOrEqual(MARGIN + 1e-6);
    }
    // With no top on the table, page 2 opens on nothing.
    expect(seam(table(edges(''), () => '')).opening).toEqual([]);
  });

  it('moves a row to the next page when the room for the line it would close page 1 with is not left', () => {
    // Word: a row of 6pt bottoms that would end at 715.9pt, short of the
    // 720pt margin but not of its line, starts page 2.
    const blue6 = rule('bottom', '0000FF', 48);
    const tbl = table('', (r) => sides(blue6 + (r === 0 ? rule('top') : '')));
    const at0 = seam(tbl);
    // Where the last row on page 1 ends: a row on from where the row before
    // it does, which is 3pt over the middle of the 6pt line between them.
    const between = at0.page1Rules.slice(-3, -1);
    const pitch = between[1]! - between[0]!;
    const end = between[1]! - 3 + pitch;
    // Pushed down to end 3pt short of the margin, the row fits and its line does not.
    const pushed = seam(tbl, MARGIN - 3 - end);
    expect(pushed.rows).toEqual([at0.rows[0] - 1, at0.rows[0]]);
    expect(pushed.page1Foot).toBeLessThanOrEqual(MARGIN + 1e-6);
  });

  it('moves a row of a minimum height whole when the room left holds the minimum but not that line', () => {
    // Word: a row of at least 100pt (106pt with the 6pt line over it) that
    // may break, 109pt from the margin, starts page 2; 113.5pt from it, it
    // breaks after its 8th line.
    const blue6 = rule('bottom', '0000FF', 48);
    const LONG = 10;
    const tbl = table('', (r) => sides(blue6 + (r === 0 ? rule('top') : '')), undefined, LONG, 100);
    const pageOfRow = (beforePt: number): { page: number; topPt: number } => {
      const all = pages(tbl, beforePt);
      for (const [i, items] of all.entries()) {
        const line = textLines(items).find((l) => words(l) === `R${LONG + 1}C1`);
        if (!line) continue;
        // The row's top: the 6pt line over it stands in the 6pt band it opens with.
        const over = Math.max(
          ...horizontalRules(items)
            .map(ruleY)
            .filter((y) => y < line.baselineY),
        );
        return { page: i + 1, topPt: over - 3 };
      }
      throw new Error('the row is on no page');
    };
    const at0 = pageOfRow(0);
    expect(at0.page).toBe(1);
    // Pushed down to leave it 3pt more than its minimum and the line over it,
    // and 3pt less than that and the line it would close page 1 with.
    const beforePt = MARGIN - (106 + 3) - at0.topPt;
    expect(beforePt).toBeGreaterThan(0);
    expect(pageOfRow(beforePt).page).toBe(2);
  });
});
