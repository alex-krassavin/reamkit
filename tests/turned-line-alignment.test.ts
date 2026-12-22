import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import type { PageItem, TextLineItem } from '@/layout/page-doc';
import { flowRenderOptions } from '@/core/converter/project';
import { Ream } from '@/core/converter/ream';
import { FontRegistry } from '@/core/font';
import { layoutStyledDocument } from '@/layout/styled-layout';

// §17.3.1.13, §17.3.1.12 — a line in a text box, or in a text box or table
// cell turned a quarter (§20.1.10.83 `vert`/`vert270`, §17.18.93 `btLr`/
// `tbRl`), is set as in the body: from its paragraph's start indent, its slack
// taken between the indents. Word for Mac does (probes al aA–aC, tA, tB: a
// right-aligned line indented 36 and 18 pt ends 18 pt short of the far edge,
// a left one with a first line of 18 starts 54 pt in). A level box took the
// slack across its whole width; a turned box or cell dropped the indents
// altogether. And a line turned to read DOWN faces its glyphs' heads to the
// right, where its stack begins, so its top is that edge (al aC, tB).

const FONTS = {
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
};

const SECT =
  '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>';
const p = (text: string, pPr = ''): string =>
  `<w:p><w:pPr><w:spacing w:before="0" w:after="0"/>${pPr}</w:pPr><w:r><w:t>${text}</w:t></w:r></w:p>`;
const IND = '<w:ind w:left="720" w:right="360"/>';
/** Edge (no indent), then Left, Centre and Right indented 36 and 18 pt; Left with a first line of 18. */
const PARAS =
  p('Edge') +
  p('Left', '<w:ind w:left="720" w:right="360" w:firstLine="360"/>') +
  p('Centre', `<w:jc w:val="center"/>${IND}`) +
  p('Right', `<w:jc w:val="right"/>${IND}`);

/** An inline text box 288 × 216 pt with no insets and no outline. */
const box = (vert: string): string => `<w:p><w:r><w:drawing>
  <wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing">
    <wp:extent cx="3657600" cy="2743200"/><wp:docPr id="1" name="B"/>
    <a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
      <a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">
        <wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">
          <wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="3657600" cy="2743200"/></a:xfrm>
            <a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/><a:ln><a:noFill/></a:ln></wps:spPr>
          <wps:txbx><w:txbxContent>${PARAS}</w:txbxContent></wps:txbx>
          <wps:bodyPr vert="${vert}" lIns="0" tIns="0" rIns="0" bIns="0" anchor="t"/>
        </wps:wsp>
      </a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>`;

/** A one-cell table 288 pt wide, its row exactly 216 pt, no margins and no rules, the cell turned `dir`. */
const cell = (dir: string): string =>
  '<w:tbl><w:tblPr><w:tblW w:w="5760" w:type="dxa"/><w:tblInd w:w="0" w:type="dxa"/><w:tblLayout w:type="fixed"/>' +
  '<w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="0" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar></w:tblPr>' +
  '<w:tblGrid><w:gridCol w:w="5760"/></w:tblGrid>' +
  `<w:tr><w:trPr><w:trHeight w:val="4320" w:hRule="exact"/></w:trPr><w:tc><w:tcPr><w:tcW w:w="5760" w:type="dxa"/><w:textDirection w:val="${dir}"/></w:tcPr>${PARAS}</w:tc></w:tr></w:tbl>` +
  p('');

function lay(body: string): ReadonlyArray<PageItem> {
  const flow = Ream.parse(buildDocxFromBody(body + SECT)).flow;
  return layoutStyledDocument(flow.body, {
    registry: FontRegistry.fromBytes(FONTS),
    ...flowRenderOptions(flow),
  }).pages[0]!.commands;
}

const line = (items: ReadonlyArray<PageItem>, word: string): TextLineItem =>
  items.find(
    (c): c is TextLineItem =>
      c.type === 'line' && c.line.tokens.some((t) => t.kind === 'text' && t.text === word),
  )!;

describe('an aligned, indented line in a level text box', () => {
  const items = lay(box('horz'));
  const left = line(items, 'Edge').originX;
  const end = (w: string): number => line(items, w).originX + line(items, w).line.contentWidthPt;

  it('starts a left line at its indents and ends a right one at its right indent', () => {
    expect(line(items, 'Left').originX).toBeCloseTo(left + 54, 6);
    expect(end('Right')).toBeCloseTo(left + 288 - 18, 6);
  });

  it('centres a line between its indents', () => {
    expect((line(items, 'Centre').originX + end('Centre')) / 2).toBeCloseTo(
      left + 36 + (288 - 54) / 2,
      6,
    );
  });
});

describe.each([
  ['a text box turned vert270', box('vert270'), -1],
  ['a text box turned vert', box('vert'), 1],
  ['a table cell turned btLr', cell('btLr'), -1],
  ['a table cell turned tbRl', cell('tbRl'), 1],
] as const)('an aligned, indented line in %s', (_name, body, down) => {
  const items = lay(body);
  // Where each line's text begins and ends along the 216 pt it runs, y down:
  // up the page for a line that reads up (down = −1), down it for one that
  // reads down.
  const edge = line(items, 'Edge').baselineY;
  const start = (w: string): number => line(items, w).baselineY;
  const end = (w: string): number => start(w) + down * line(items, w).line.contentWidthPt;

  it('starts a left line at its start indent and first line', () => {
    expect(start('Left')).toBeCloseTo(edge + down * 54, 6);
  });

  it('ends a right-aligned line at its end indent', () => {
    expect(end('Right')).toBeCloseTo(edge + down * (216 - 18), 6);
  });

  it('centres a line between its indents', () => {
    expect((start('Centre') + end('Centre')) / 2).toBeCloseTo(
      edge + down * (36 + (216 - 54) / 2),
      6,
    );
  });
});

describe('a line turned to read down', () => {
  // Reading up, the stack begins at the left and a line's top faces it;
  // reading down, at the right, and its top faces that. The first line's
  // baseline therefore stands as far in from the right as an upward one's
  // does from the left.
  it.each([
    ['a text box', box('vert270'), box('vert')],
    ['a table cell', cell('btLr'), cell('tbRl')],
  ])('stands its first line its top in from the right edge in %s', (_name, up, down) => {
    const fromLeft = line(lay(up), 'Edge').originX - 72;
    const fromRight = 72 + 288 - line(lay(down), 'Edge').originX;
    expect(fromRight).toBeCloseTo(fromLeft, 6);
    // …which is the line's top, not its foot: more than half its font size
    // (a foot stands only the descent in, under a quarter of it).
    expect(fromLeft).toBeGreaterThan(line(lay(up), 'Edge').line.maxFontSizePt / 2);
  });
});
