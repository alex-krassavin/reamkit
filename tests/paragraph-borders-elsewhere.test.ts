import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { NORMAL_TABLE_STYLE, buildDocxFromBody } from './fixtures/build-docx';
import type { BuildDocxOptions } from './fixtures/build-docx';
import { flowRenderOptions } from '@/core/converter/project';
import { Ream } from '@/core/converter/ream';
import { FontRegistry } from '@/core/font';
import { layoutStyledDocument } from '@/layout/styled-layout';

// §17.3.1.24 w:pBdr — a bordered paragraph outside the body's pages: in a
// header, a footer, a note, a table cell and a text box, Word for Mac sets it as
// in the body (probes fn-bdr2 hG–hK, kA–kG, xA–xF, Arial 11; the body's are
// paragraph-borders.test.ts). The top rule stands where the paragraph begins
// and the text the rule's depth and its w:space below it; the bottom rule its
// w:space under the text and the next paragraph under the rule; the side rules
// 1.5 pt and their w:space out from the text, each cut to whole dots of Word's
// 300 dpi grid (1.44 and 9.84 for 10 pt). Paragraphs with the same rules
// make one box. In a cell the rules run out past the cell and the band stops at
// its edges; in a text box both run out past the box. And §20.1.9.22: a text
// box's text stands in its preset's text rectangle (yA–yF).

const FONTS = {
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
};

const sect = (refs = ''): string =>
  `<w:sectPr>${refs}<w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>`;
const HEADER_REF = '<w:headerReference w:type="default" r:id="rId10"/>';
const FOOTER_REF = '<w:footerReference w:type="default" r:id="rId11"/>';
const NO_SPACE = '<w:spacing w:before="0" w:after="0"/>';
const t = (text: string): string => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const p = (text: string, pPr = '', extra = ''): string =>
  `<w:p><w:pPr>${NO_SPACE}${pPr}</w:pPr>${extra}${text ? t(text) : ''}</w:p>`;
const SHD = '<w:shd w:val="clear" w:color="auto" w:fill="D9D9D9"/>';
const words = (tag: string, n: number): string =>
  Array.from({ length: n }, (_, i) => `${tag}${String(i + 1)} lorem ipsum dolor`).join(' ');
const side = (name: string, sz: number, space: number): string =>
  `<w:${name} w:val="single" w:sz="${String(sz)}" w:space="${String(space)}" w:color="000000"/>`;
/** Every side ruled 3 pt wide, 10 pt off the text: probe pB's box. */
const BOX =
  '<w:pBdr>' +
  ['top', 'left', 'bottom', 'right'].map((s) => side(s, 24, 10)).join('') +
  '</w:pBdr>';
/** Plain A, the bordered S (`n` groups of words), plain B: the probes' paragraphs. */
const ASB = (n = 6, pPr = BOX + SHD): string =>
  p(words('A', 2)) + p(words('S', n), pPr) + p(words('B', 2));
/** Plain A, the bordered S and T, plain B: one box of two paragraphs. */
const ASTB =
  p(words('A', 2)) + p(words('S', 3), BOX + SHD) + p(words('T', 3), BOX + SHD) + p(words('B', 2));

interface Item {
  readonly type: string;
  readonly x: number;
  readonly y: number;
  readonly width: number;
  readonly height: number;
  readonly side?: string;
  readonly borderColorHex?: string;
  readonly borderSizePt?: number;
  readonly borderStyle?: string;
  readonly fillColorHex?: string;
  readonly originX?: number;
  readonly baselineY?: number;
  readonly line?: { readonly tokens: ReadonlyArray<{ kind: string; text?: string }> };
}

function itemsOf(body: string, options: BuildDocxOptions = {}): ReadonlyArray<Item> {
  const flow = Ream.parse(buildDocxFromBody(body, options)).flow;
  const laid = layoutStyledDocument(flow.body, {
    registry: FontRegistry.fromBytes(FONTS),
    ...flowRenderOptions(flow),
  });
  return laid.pages[0]!.commands as unknown as ReadonlyArray<Item>;
}

const textOf = (c: Item): string =>
  (c.line?.tokens ?? []).map((tok) => (tok.kind === 'text' ? tok.text : '')).join('');
/** The lines of the paragraph whose words are tagged `tag`, in order. */
const paragraphLines = (items: ReadonlyArray<Item>, tag: string): Array<Item> => {
  const lines = items.filter((c) => c.type === 'line');
  const first = lines.findIndex((c) => textOf(c).startsWith(`${tag}1 `));
  const after = lines.findIndex(
    (c, i) => i > first && !/^[a-z]/u.test(textOf(c)) && !textOf(c).startsWith(tag),
  );
  return lines.slice(first, after < 0 ? undefined : after);
};
const bands = (items: ReadonlyArray<Item>): Array<Item> =>
  items.filter((c) => c.type === 'fill' && c.fillColorHex?.toUpperCase() === 'D9D9D9');
const rules = (items: ReadonlyArray<Item>, which: string): Array<Item> =>
  items.filter((c) => c.type === 'border' && c.side === which && c.borderColorHex === '000000');

// A line's pitch and where its baseline stands below its top, from the body.
const plain = paragraphLines(itemsOf(p(words('A', 40)) + sect()), 'A');
const LINE = plain[1]!.baselineY! - plain[0]!.baselineY!;
const ASCENT = plain[0]!.baselineY! - 72;
const topOf = (line: Item): number => line.baselineY! - ASCENT;
const footOf = (line: Item): number => topOf(line) + LINE;

/**
 * The side rules on `which` side, one piece for each paragraph of the box: that
 * they run unbroken from `top` to `foot`.
 */
function expectSide(items: ReadonlyArray<Item>, which: string, top: number, foot: number): void {
  const pieces = rules(items, which).sort((a, b) => a.y - b.y);
  expect(pieces.length).toBeGreaterThan(0);
  expect(pieces[0]!.y).toBeCloseTo(top, 6);
  for (const [i, piece] of pieces.entries()) {
    if (i > 0) expect(piece.y).toBeCloseTo(pieces[i - 1]!.y + pieces[i - 1]!.height, 6);
  }
  expect(pieces.at(-1)!.y + pieces.at(-1)!.height).toBeCloseTo(foot, 6);
}

/**
 * What every box of probe pB's rules keeps around paragraph S, plain A over it
 * and plain B under it: the room, the rules and the band, set from the text's
 * left and right edges; in a cell running from `cell[0]` to `cell[1]`, its
 * rules cut at the cell's sides.
 */
function expectBox(
  items: ReadonlyArray<Item>,
  left: number,
  right: number,
  cell: readonly [number, number] = [-Infinity, Infinity],
): void {
  const a = paragraphLines(items, 'A').at(-1)!;
  const s = paragraphLines(items, 'S');
  const b = paragraphLines(items, 'B')[0]!;
  // The text starts the top rule's 3 pt and its 10 pt under A…
  expect(topOf(s[0]!)).toBeCloseTo(footOf(a) + 13, 6);
  // …and B 10 pt and 3 pt under S's last line.
  const foot = footOf(s.at(-1)!);
  expect(topOf(b)).toBeCloseTo(foot + 13, 6);
  // The top rule over S, the bottom one under it, out to the side rules.
  const [top] = rules(items, 'top');
  const [bottom] = rules(items, 'bottom');
  expect(top!.y).toBeCloseTo(footOf(a) + 1.5, 6);
  expect(bottom!.y).toBeCloseTo(foot + 10 + 1.5, 6);
  for (const rule of [top!, bottom!]) {
    expect(rule.x).toBeCloseTo(Math.max(left - 14.28, cell[0]), 6);
    expect(rule.x + rule.width).toBeCloseTo(Math.min(right + 14.28, cell[1]), 6);
  }
  // The side rules 1.44 pt and 9.84 out from the text, between them, where
  // they stand inside the cell.
  const sides = [
    { rule: rules(items, 'left')[0], at: left - 12.78 },
    { rule: rules(items, 'right')[0], at: right + 12.78 },
  ];
  for (const { rule, at } of sides) {
    if (at + 1.5 <= cell[0] || at - 1.5 >= cell[1]) {
      expect(rule).toBeUndefined();
      continue;
    }
    expect(rule!.x).toBeCloseTo(at, 6);
    expect(rule!.y).toBeCloseTo(footOf(a) + 3, 6);
    expect(rule!.y + rule!.height).toBeCloseTo(foot + 10, 6);
  }
}

describe('a bordered paragraph in a header, a footer and a note', () => {
  it('keeps its box in a header as in the body (hG)', () => {
    const items = itemsOf(p('Body') + sect(HEADER_REF), { headerXml: ASB(4) });
    expectBox(items, 72, 540);
    // The band reaches the rules: 1.44 pt and the right rule's 9.84 past the text.
    const [band] = bands(items);
    expect(band!.x).toBeCloseTo(72 - 11.28, 6);
    expect(band!.x + band!.width).toBeCloseTo(540 + 11.28, 6);
  });

  it("grows a footer by the box's room, upwards from its foot (hI)", () => {
    const footer = (pPr: string): ReadonlyArray<Item> =>
      itemsOf(p('Body') + sect(FOOTER_REF), { footerXml: ASB(4, pPr) });
    const ruled = footer(BOX + SHD);
    const bare = footer(SHD);
    expectBox(ruled, 72, 540);
    // B stands where it did, at the footer's foot; A 13 pt twice higher.
    expect(paragraphLines(ruled, 'B')[0]!.baselineY).toBeCloseTo(
      paragraphLines(bare, 'B')[0]!.baselineY!,
      6,
    );
    expect(paragraphLines(ruled, 'A')[0]!.baselineY).toBeCloseTo(
      paragraphLines(bare, 'A')[0]!.baselineY! - 26,
      6,
    );
  });

  it('makes one box of two paragraphs with the same rules (hH)', () => {
    const items = itemsOf(p('Body') + sect(HEADER_REF), { headerXml: ASTB });
    const a = paragraphLines(items, 'A').at(-1)!;
    const s = paragraphLines(items, 'S');
    const tl = paragraphLines(items, 'T');
    // No room between S and T: T's first line under S's last.
    expect(topOf(tl[0]!)).toBeCloseTo(footOf(s.at(-1)!), 6);
    expect(rules(items, 'top')).toHaveLength(1);
    expect(rules(items, 'bottom')).toHaveLength(1);
    // The side rules run from the top rule to the bottom one, past both.
    for (const which of ['left', 'right']) {
      expectSide(items, which, footOf(a) + 3, footOf(tl.at(-1)!) + 10);
    }
  });

  it('keeps its box in a footnote (hK)', () => {
    const SEPS =
      '<w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>' +
      '<w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>';
    const items = itemsOf(p('Body', '', '<w:r><w:footnoteReference w:id="1"/></w:r>') + sect(), {
      // A plain paragraph first, which the note's number opens.
      footnotesXml: `${SEPS}<w:footnote w:id="1">${p('Note')}${ASB(4)}</w:footnote>`,
      settingsXml: '<w:footnotePr><w:footnote w:id="-1"/><w:footnote w:id="0"/></w:footnotePr>',
    });
    expectBox(items, 72, 540);
  });
});

/** A one-cell table 288 pt wide, ruled red, its cell holding `content`, under Word's Normal Table. */
const cell = (content: string, tcPr = ''): string =>
  p('Above') +
  '<w:tbl><w:tblPr><w:tblW w:w="5760" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr>' +
  '<w:tblGrid><w:gridCol w:w="5760"/></w:tblGrid>' +
  `<w:tr><w:tc><w:tcPr><w:tcW w:w="5760" w:type="dxa"/>${tcPr}</w:tcPr>${content}</w:tc></w:tr></w:tbl>` +
  p('Below') +
  sect();
// Word 2013 on, as the probes: no table stands out into the margin.
const MODE_15 =
  '<w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat>';
const inTable = (content: string, tcPr = ''): ReadonlyArray<Item> =>
  itemsOf(cell(content, tcPr), { stylesXml: NORMAL_TABLE_STYLE, settingsXml: MODE_15 });

describe('a bordered paragraph in a table cell', () => {
  it('keeps its box, its rules and band cut at the cell (kA)', () => {
    const items = inTable(ASB());
    // The cell runs from 72 pt, 288 pt wide; its text 5.4 pt in on each side,
    // and its side rules 13 pt out from that, past the cell, cut away.
    expectBox(items, 72 + 5.4, 360 - 5.4, [72, 360]);
    expect(rules(items, 'left')).toHaveLength(0);
    const [band] = bands(items);
    expect(band!.x).toBeCloseTo(72, 6);
    expect(band!.x + band!.width).toBeCloseTo(360, 6);
  });

  it('keeps the side rules of an indented one, inside the cell (kD)', () => {
    const items = inTable(ASB(6, '<w:ind w:left="360" w:right="720"/>' + BOX + SHD));
    expectBox(items, 72 + 5.4 + 18, 360 - 5.4 - 36, [72, 360]);
    expect(rules(items, 'left')).toHaveLength(1);
    expect(rules(items, 'right')).toHaveLength(1);
  });

  it('opens a cell with its top rule over its first line (kF)', () => {
    const items = inTable(p(words('S', 6), BOX + SHD) + p(words('B', 2)));
    const [top] = rules(items, 'top');
    const s = paragraphLines(items, 'S');
    expect(topOf(s[0]!)).toBeCloseTo(top!.y - 1.5 + 13, 6);
    expect(topOf(paragraphLines(items, 'B')[0]!)).toBeCloseTo(footOf(s.at(-1)!) + 13, 6);
  });

  it('makes one box of two paragraphs with the same rules (kE)', () => {
    const items = inTable(ASTB);
    const s = paragraphLines(items, 'S');
    const tl = paragraphLines(items, 'T');
    expect(topOf(tl[0]!)).toBeCloseTo(footOf(s.at(-1)!), 6);
    expect(rules(items, 'top')).toHaveLength(1);
    expect(rules(items, 'bottom')).toHaveLength(1);
    expect(rules(items, 'left')).toHaveLength(0);
    // The band runs on through both, cut at the cell.
    const band = bands(items).sort((x, y) => x.y - y.y);
    for (const [i, piece] of band.entries()) {
      if (i > 0) expect(piece.y).toBeCloseTo(band[i - 1]!.y + band[i - 1]!.height, 6);
      expect(piece.x).toBeCloseTo(72, 6);
    }
  });

  it('cuts a dashed or dotted side rule standing partly in it as a solid one (mA–mF)', () => {
    // 6 pt rules 2 pt off text 5.4 pt in: the outer 2.6 pt stands past the
    // cell. Word clips each at the cell's edge, its dashes as they were.
    const sides = (val: string): string =>
      '<w:pBdr>' +
      ['left', 'right']
        .map((s) => `<w:${s} w:val="${val}" w:sz="48" w:space="2" w:color="000000"/>`)
        .join('') +
      '</w:pBdr>' +
      SHD;
    const [single] = rules(inTable(ASB(6, sides('single'))), 'left');
    expect(single!.x - single!.borderSizePt! / 2).toBeCloseTo(72, 6);
    expect(single!.borderSizePt).toBeLessThan(6);
    for (const val of ['dashed', 'dotted', 'dotDash', 'dotDotDash', 'dashSmallGap']) {
      const items = inTable(ASB(6, sides(val)));
      for (const which of ['left', 'right']) {
        const [rule] = rules(items, which);
        expect(rule!.borderStyle, `${val} ${which}`).toBeDefined();
        expect(rule!.borderSizePt, `${val} ${which}`).toBeCloseTo(single!.borderSizePt!, 6);
        const [edge, end] =
          which === 'left'
            ? [72, rule!.x - rule!.borderSizePt! / 2]
            : [360, rule!.x + rule!.borderSizePt! / 2];
        expect(end, `${val} ${which}`).toBeCloseTo(edge, 6);
      }
    }
  });

  it('keeps the room in a cell with no margins, its rules cut at it (kG)', () => {
    const items = inTable(
      ASB(),
      '<w:tcMar><w:left w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tcMar>',
    );
    expectBox(items, 72, 360, [72, 360]);
  });
});

const EMU = 12700;
/** A floating text box at 108, 144 pt on the page, `w`×`h`, ruled 1 pt, holding `content`. */
const textBox = (
  content: string,
  o: {
    prst?: string;
    av?: string;
    w?: number;
    h?: number;
    ins?: number;
    anchor?: 't' | 'b' | 'ctr';
    xf?: string;
    auto?: boolean;
  } = {},
): string => {
  const { prst = 'rect', av = '', w = 288, h = 216, anchor = 't' } = o;
  const ins =
    o.ins === undefined
      ? ''
      : ` lIns="${String(o.ins)}" tIns="${String(o.ins)}" rIns="${String(o.ins)}" bIns="${String(o.ins)}"`;
  return `<w:p><w:r><w:drawing>
    <wp:anchor xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
        distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="1"
        behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">
      <wp:simplePos x="0" y="0"/>
      <wp:positionH relativeFrom="page"><wp:posOffset>${String(108 * EMU)}</wp:posOffset></wp:positionH>
      <wp:positionV relativeFrom="page"><wp:posOffset>${String(144 * EMU)}</wp:posOffset></wp:positionV>
      <wp:extent cx="${String(w * EMU)}" cy="${String(h * EMU)}"/>
      <wp:wrapNone/>
      <wp:docPr id="1" name="Box"/>
      <a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
        <a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">
          <wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">
            <wps:cNvSpPr/>
            <wps:spPr><a:xfrm${o.xf ?? ''}><a:off x="0" y="0"/><a:ext cx="${String(w * EMU)}" cy="${String(h * EMU)}"/></a:xfrm>
              <a:prstGeom prst="${prst}"><a:avLst>${av}</a:avLst></a:prstGeom><a:noFill/>
              <a:ln w="${String(EMU)}"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:ln>
            </wps:spPr>
            <wps:txbx><w:txbxContent>${content}</w:txbxContent></wps:txbx>
            <wps:bodyPr wrap="square"${ins} anchor="${anchor}">${o.auto === true ? '<a:spAutoFit/>' : '<a:noAutofit/>'}</wps:bodyPr>
          </wps:wsp>
        </a:graphicData>
      </a:graphic>
    </wp:anchor>
  </w:drawing></w:r></w:p>`;
};
const inBox = (content: string, o: Parameters<typeof textBox>[1] = {}): ReadonlyArray<Item> =>
  itemsOf(p('Body') + textBox(content, o) + sect());
// The text's left in a box at 108 pt: its 7.2 pt inset and half its 1 pt outline in.
const BOX_TEXT_LEFT = 108 + 7.2 + 0.5;
const BOX_TEXT_RIGHT = 108 + 288 - 7.2 - 0.5;

describe('a bordered paragraph in a text box', () => {
  it('keeps its box, band and rules out past the box (xA)', () => {
    const items = inBox(ASB());
    expectBox(items, BOX_TEXT_LEFT, BOX_TEXT_RIGHT);
    const [band] = bands(items);
    expect(band!.x).toBeCloseTo(BOX_TEXT_LEFT - 11.28, 6);
    expect(band!.x + band!.width).toBeCloseTo(BOX_TEXT_RIGHT + 11.28, 6);
  });

  it('keeps its room over the first line of the box (xE)', () => {
    const items = inBox(p(words('S', 6), BOX + SHD) + p(words('B', 2)));
    const s = paragraphLines(items, 'S');
    // The box's text starts 3.6 pt and half the outline under its top, the
    // rule there, the line 13 pt under that.
    const textTop = 144 + 3.6 + 0.5;
    expect(rules(items, 'top')[0]!.y).toBeCloseTo(textTop + 1.5, 6);
    expect(topOf(s[0]!)).toBeCloseTo(textTop + 13, 6);
    expect(topOf(paragraphLines(items, 'B')[0]!)).toBeCloseTo(footOf(s.at(-1)!) + 13, 6);
  });

  it('makes one box of two paragraphs with the same rules (xD)', () => {
    const items = inBox(ASTB);
    expect(topOf(paragraphLines(items, 'T')[0]!)).toBeCloseTo(
      footOf(paragraphLines(items, 'S').at(-1)!),
      6,
    );
    expect(rules(items, 'top')).toHaveLength(1);
    expect(rules(items, 'bottom')).toHaveLength(1);
  });
});

describe("a text box's text in its preset's text rectangle (§20.1.9.22)", () => {
  const firstLine = (items: ReadonlyArray<Item>): Item => paragraphLines(items, 'E')[0]!;
  const E = p(words('E', 14));

  it("sets an ellipse's text in the rectangle inscribed in it (yA, yE, yF)", () => {
    // 288×216: the rectangle stands 144·(1 − √½) in from the sides and
    // 108·(1 − √½) from the top.
    const k = 1 - Math.SQRT1_2;
    const wide = firstLine(inBox(E, { prst: 'ellipse' }));
    expect(wide.originX).toBeCloseTo(108 + 144 * k + 7.2 + 0.5, 6);
    expect(topOf(wide)).toBeCloseTo(144 + 108 * k + 3.6 + 0.5, 6);
    const bare = firstLine(inBox(E, { prst: 'ellipse', ins: 0 }));
    expect(bare.originX).toBeCloseTo(108 + 144 * k + 0.5, 6);
    const tall = firstLine(inBox(E, { prst: 'ellipse', w: 216, h: 288 }));
    expect(tall.originX).toBeCloseTo(108 + 108 * k + 7.2 + 0.5, 6);
    expect(topOf(tall)).toBeCloseTo(144 + 144 * k + 3.6 + 0.5, 6);
  });

  it("sets a rounded rectangle's text where its corners meet the diagonal (yC, yD)", () => {
    // The corners' radius is adj of the shorter side, 216 pt; the text stands
    // 0.29289 of it in.
    const at = (adj: number): number => 0.29289 * adj * 216;
    const plainCorners = firstLine(inBox(E, { prst: 'roundRect' }));
    expect(plainCorners.originX).toBeCloseTo(108 + at(0.16667) + 7.2 + 0.5, 6);
    expect(topOf(plainCorners)).toBeCloseTo(144 + at(0.16667) + 3.6 + 0.5, 6);
    const round = firstLine(
      inBox(E, { prst: 'roundRect', av: '<a:gd name="adj" fmla="val 40000"/>' }),
    );
    expect(round.originX).toBeCloseTo(108 + at(0.4) + 7.2 + 0.5, 6);
  });

  it('centres its text between the rectangle and the insets, not in the whole box (uA, uB)', () => {
    // A triangle's rectangle is the lower half of its box: two lines centred
    // in it stand 108 pt lower than in the box. The same in a right triangle.
    const two = p(words('E', 1)) + p(words('F', 1));
    const inner = (top: number, foot: number): number => {
      const from = 144 + top + 3.6 + 0.5;
      return from + (144 + 216 - foot - 3.6 - 0.5 - from - 2 * LINE) / 2;
    };
    for (const [prst, top, foot] of [
      ['triangle', 108, 0],
      ['rtTriangle', 126, 18],
    ] as const) {
      const first = firstLine(inBox(two, { prst, anchor: 'ctr' }));
      expect(topOf(first), prst).toBeCloseTo(inner(top, foot), 2);
    }
  });

  it('grows a box to its text by its rectangle at the height it states (qA–qG)', () => {
    // Three lines in a box stated 216 pt tall that grows to them: Word adds
    // the rectangle's insets at 216 pt, 108 for a diamond and for a triangle,
    // to the lines and the box's own insets, and then sets the lines in the
    // rectangle of the box it grew, a quarter of it down in a diamond and
    // half in a triangle.
    const three = p(words('G', 1)) + p(words('H', 1)) + p(words('K', 1));
    const grown = 3 * LINE + 2 * (3.6 + 0.5) + 108;
    const diamond = paragraphLines(inBox(three, { prst: 'diamond', auto: true }), 'G')[0]!;
    expect(topOf(diamond)).toBeCloseTo(144 + grown / 4 + 3.6 + 0.5, 2);
    expect(diamond.originX).toBeCloseTo(BOX_TEXT_LEFT + 72, 2);
    const triangle = paragraphLines(inBox(three, { prst: 'triangle', auto: true }), 'G')[0]!;
    expect(topOf(triangle)).toBeCloseTo(144 + grown / 2 + 3.6 + 0.5, 2);
    // A plain box has no rectangle to add: it grows to the lines alone.
    const plainBox = paragraphLines(inBox(three, { auto: true }), 'G')[0]!;
    expect(topOf(plainBox)).toBeCloseTo(144 + 3.6 + 0.5, 2);
  });

  it('mirrors the rectangle with a flipped box, before it turns the words (sA, sC)', () => {
    // A right triangle's rectangle stands 24 pt in at the left, 120 at the
    // right, 126 at the top and 18 at the foot. Flipped side to side, Word
    // sets the text 120 in at the left; turned a half and flipped top to
    // bottom, which leaves the words level, 18 in at the top.
    const one = p(words('E', 1));
    const sideways = firstLine(inBox(one, { prst: 'rtTriangle', xf: ' flipH="1"' }));
    expect(sideways.originX).toBeCloseTo(BOX_TEXT_LEFT + 120, 2);
    expect(topOf(sideways)).toBeCloseTo(144 + 126 + 3.6 + 0.5, 2);
    const back = firstLine(inBox(one, { prst: 'rtTriangle', xf: ' rot="10800000" flipV="1"' }));
    expect(back.originX).toBeCloseTo(BOX_TEXT_LEFT + 24, 2);
    expect(topOf(back)).toBeCloseTo(144 + 18 + 3.6 + 0.5, 2);
  });

  it("sets every other preset's text in its rectangle too, at its guides (pA–pP, rA–rI)", () => {
    // Word's text in a 288×216 box of each preset, at its default guides and
    // at others: the rectangle's left, top, right and bottom in from the box's,
    // as its guides give them. Word for Mac within 0.15 pt (its 1/300 inch).
    const gd = (av: string): string =>
      av
        .split(' ')
        .filter(Boolean)
        .map((g) => g.split('='))
        .map(([n, v]) => `<a:gd name="${n!}" fmla="val ${v!}"/>`)
        .join('');
    const cases: ReadonlyArray<[string, string, number, number, number, number]> = [
      ['triangle', '', 72, 108, 72, 0],
      ['rtTriangle', '', 24, 126, 120, 18],
      ['diamond', '', 72, 54, 72, 54],
      ['flowChartDecision', '', 72, 54, 72, 54],
      ['parallelogram', '', 46.5, 34.875, 46.5, 34.875],
      ['trapezoid', '', 36, 27, 36, 0],
      ['pentagon', '', 55.003, 50.991, 55.003, 0],
      ['hexagon', '', 42, 31.5, 42, 31.5],
      ['octagon', '', 31.632, 31.632, 31.632, 31.632],
      ['plaque', '', 25.456, 25.456, 25.456, 25.456],
      ['can', '', 0, 54, 0, 27],
      ['cube', '', 0, 54, 54, 0],
      ['flowChartTerminator', '', 13.573, 31.63, 13.573, 31.63],
      ['rightArrow', '', 0, 54, 54, 54],
      ['leftArrow', '', 54, 54, 0, 54],
      ['upArrow', '', 72, 54, 72, 0],
      ['downArrow', '', 72, 0, 72, 54],
      ['leftRightArrow', '', 54, 54, 54, 54],
      ['star5', '', 88.998, 82.505, 88.998, 50.992],
      ['triangle', 'adj=20000', 28.8, 108, 115.2, 0],
      ['rightArrow', 'adj1=30000 adj2=70000', 0, 75.6, 45.36, 75.6],
      // Past half its reach, the hexagon's rectangle takes its other branch.
      ['hexagon', 'adj=45000', 60.6, 45.45, 60.6, 45.45],
      ['can', 'adj=40000', 0, 86.4, 0, 43.2],
      ['parallelogram', 'adj=60000', 78, 58.5, 78, 58.5],
    ];
    // Two short paragraphs, so that even a star's narrow rectangle holds them.
    const E2 = p(words('E', 1));
    const R = p(words('R', 1), '<w:jc w:val="right"/>');
    for (const [prst, av, inL, inT, inR, inB] of cases) {
      const at = `${prst} ${av}`;
      const top = inBox(E2 + R, { prst, av: gd(av) });
      const first = firstLine(top);
      expect(first.originX, at).toBeCloseTo(BOX_TEXT_LEFT + inL, 2);
      expect(topOf(first), at).toBeCloseTo(144 + inT + 3.6 + 0.5, 2);
      const right = paragraphLines(top, 'R')[0]!;
      const rightEnd =
        right.originX! + (right.line as unknown as { contentWidthPt: number }).contentWidthPt;
      expect(rightEnd, at).toBeCloseTo(BOX_TEXT_RIGHT - inR, 2);
      const foot = paragraphLines(inBox(E2, { prst, av: gd(av), anchor: 'b' }), 'E').at(-1)!;
      expect(footOf(foot), at).toBeCloseTo(144 + 216 - inB - 3.6 - 0.5, 2);
    }
  });
});
