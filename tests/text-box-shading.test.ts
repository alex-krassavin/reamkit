import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import { flowRenderOptions } from '@/core/converter/project';
import { Ream } from '@/core/converter/ream';
import { FontRegistry } from '@/core/font';
import { layoutStyledDocument } from '@/layout/styled-layout';

// §17.3.1.31 w:shd in a text box, and a hanging first line anywhere — as Word
// for Mac sets them (probes fn-tbx tA–tZ, Arial 11, written by writeDocx). Word
// measures a box's insets from its outline's inner edge, half the line's width
// in from the box's, and the band past the text stops at that edge. A first
// line hanging out past the indent is inside the band, in a box, the body, a
// cell and a header alike.

const FONTS = {
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
};

const SECT =
  '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>';
const HEADED = SECT.replace(
  '<w:sectPr>',
  '<w:sectPr><w:headerReference w:type="default" r:id="rId10"/>',
);
const NO_SPACE = '<w:spacing w:before="0" w:after="0"/>';
const t = (text: string): string => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const p = (text: string, pPr = ''): string =>
  `<w:p><w:pPr>${NO_SPACE}${pPr}</w:pPr>${text ? t(text) : ''}</w:p>`;
const SHD = '<w:shd w:val="clear" w:color="auto" w:fill="D9D9D9"/>';
const HANG = '<w:ind w:left="720" w:hanging="720"/>';
const words = (tag: string, n: number): string =>
  Array.from({ length: n }, (_, i) => `${tag}${String(i + 1)} lorem ipsum dolor`).join(' ');
const EMU = 12700;

/** A 288 × 144 pt box at (108, 144) on the page, its outline `line` pt wide. */
function box(inner: string, line: number | undefined, insets?: number): string {
  const ins =
    insets === undefined
      ? ''
      : ['l', 't', 'r', 'b'].map((s) => ` ${s}Ins="${String(insets * EMU)}"`).join('');
  const ln =
    line === undefined
      ? '<a:ln><a:noFill/></a:ln>'
      : `<a:ln w="${String(line * EMU)}"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:ln>`;
  return `<w:p><w:r><w:drawing>
    <wp:anchor xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="1" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">
      <wp:simplePos x="0" y="0"/>
      <wp:positionH relativeFrom="page"><wp:posOffset>${String(108 * EMU)}</wp:posOffset></wp:positionH>
      <wp:positionV relativeFrom="page"><wp:posOffset>${String(144 * EMU)}</wp:posOffset></wp:positionV>
      <wp:extent cx="${String(288 * EMU)}" cy="${String(144 * EMU)}"/>
      <wp:wrapNone/><wp:docPr id="1" name="Box"/>
      <a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
        <a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">
          <wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">
            <wps:cNvSpPr txBox="1"/>
            <wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${String(288 * EMU)}" cy="${String(144 * EMU)}"/></a:xfrm>
              <a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/>${ln}</wps:spPr>
            <wps:txbx><w:txbxContent>${inner}</w:txbxContent></wps:txbx>
            <wps:bodyPr wrap="square"${ins} anchor="t"><a:noAutofit/></wps:bodyPr>
          </wps:wsp>
        </a:graphicData>
      </a:graphic>
    </wp:anchor></w:drawing></w:r></w:p>`;
}

interface Item {
  readonly type: string;
  readonly x: number;
  readonly y: number;
  readonly width: number;
  readonly height: number;
  readonly fillColorHex?: string;
  readonly originX?: number;
  readonly line?: { readonly tokens: ReadonlyArray<{ kind: string; text?: string }> };
}

function itemsOf(body: string, headerXml?: string): ReadonlyArray<Item> {
  const flow = Ream.parse(
    buildDocxFromBody(body + (headerXml ? HEADED : SECT), headerXml ? { headerXml } : {}),
  ).flow;
  const laid = layoutStyledDocument(flow.body, {
    registry: FontRegistry.fromBytes(FONTS),
    ...flowRenderOptions(flow),
  });
  return laid.pages[0]!.commands as unknown as ReadonlyArray<Item>;
}

const textOf = (c: Item): string =>
  (c.line?.tokens ?? []).map((tok) => (tok.kind === 'text' ? tok.text : '')).join('');
const firstLine = (items: ReadonlyArray<Item>, tag: string): Item =>
  items.find((c) => c.type === 'line' && textOf(c).startsWith(`${tag}1 `))!;
const band = (items: ReadonlyArray<Item>): Item => {
  const found = items.filter((c) => c.type === 'fill' && c.fillColorHex === 'D9D9D9');
  expect(found).toHaveLength(1);
  return found[0]!;
};
const shaded = (tag: string, pPr = '', n = 8): string => p(words(tag, n), pPr + SHD);

describe('a paragraph shaded in a text box', () => {
  it('stands half the outline in from the box, and so does its band (tI)', () => {
    const items = itemsOf(box(shaded('S'), 6) + p('Body'));
    // 108 + 7.2 inset + 3 (half of 6 pt).
    expect(firstLine(items, 'S').originX).toBeCloseTo(118.2, 1);
    const b = band(items);
    // The band 1.44 pt past the text: 1.5 cut to whole dots of Word's grid.
    expect(b.x).toBeCloseTo(118.2 - 1.44, 2);
    expect(b.x + b.width).toBeCloseTo(396 - 7.2 - 3 + 1.44, 2);
    // Its top is the first line's: 144 + 3.6 inset + 3.
    expect(b.y).toBeCloseTo(150.6, 1);
  });

  it('stops its band at the outline inside a box with no insets (tJ, tB)', () => {
    const thick = band(itemsOf(box(shaded('S'), 6, 0) + p('Body')));
    expect(thick.x).toBeCloseTo(111, 1);
    expect(thick.x + thick.width).toBeCloseTo(393, 1);
    const thin = band(itemsOf(box(shaded('S'), 1, 0) + p('Body')));
    expect(thin.x).toBeCloseTo(108.5, 1);
    expect(thin.y).toBeCloseTo(144.5, 1);
  });

  it('keeps the plain insets in a box with no outline (tF)', () => {
    const items = itemsOf(box(shaded('S'), undefined) + p('Body'));
    expect(firstLine(items, 'S').originX).toBeCloseTo(115.2, 1);
    expect(band(items).x).toBeCloseTo(113.76, 2);
  });

  it('takes its hanging first line into the band (tH)', () => {
    const items = itemsOf(box(shaded('S', HANG), 1) + p('Body'));
    expect(firstLine(items, 'S').originX).toBeCloseTo(115.7, 1);
    expect(band(items).x).toBeCloseTo(114.26, 2);
  });
});

describe('a shaded paragraph with a hanging first line', () => {
  it('is shaded from the first line in the body (tY)', () => {
    const b = band(itemsOf(p(words('A', 3)) + shaded('S', HANG, 20) + p('Body')));
    expect(b.x).toBeCloseTo(70.56, 2);
    expect(b.x + b.width).toBeCloseTo(541.44, 2);
  });

  it('is shaded out to the right where it reads right to left (tS)', () => {
    const b = band(itemsOf(p(words('A', 3)) + shaded('S', '<w:bidi/>' + HANG, 20) + p('Body')));
    expect(b.x).toBeCloseTo(70.56, 2);
    expect(b.x + b.width).toBeCloseTo(541.44, 2);
  });

  it('is shaded from the first line in a table cell (tQ)', () => {
    const cell =
      '<w:tbl><w:tblPr><w:tblW w:w="5760" w:type="dxa"/><w:tblInd w:w="1440" w:type="dxa"/>' +
      '<w:tblCellMar><w:left w:w="288" w:type="dxa"/><w:right w:w="288" w:type="dxa"/></w:tblCellMar>' +
      '<w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid><w:gridCol w:w="5760"/></w:tblGrid>' +
      `<w:tr><w:tc><w:tcPr><w:tcW w:w="5760" w:type="dxa"/></w:tcPr>${shaded('S', HANG)}</w:tc></w:tr></w:tbl>`;
    const items = itemsOf(p(words('A', 3)) + cell + p('Body'));
    const textLeft = firstLine(items, 'S').originX!;
    expect(band(items).x).toBeCloseTo(textLeft - 1.44, 2);
  });

  it('is shaded from the first line in a header (tR)', () => {
    const b = band(itemsOf(p('Body'), shaded('S', HANG, 12)));
    expect(b.x).toBeCloseTo(70.56, 2);
  });
});
